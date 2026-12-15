# -*- coding: utf-8 -*-
import csv
import random
from datetime import date, timedelta
from pathlib import Path

import pytest
from openpyxl import load_workbook

from anomaly_detector import (
    DataPoint,
    InputError,
    judge_points,
    load_data_points,
    main,
    run,
)


def _write_csv(path: Path, header: list[str], rows: list[tuple]) -> None:
    with path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        writer.writerows(rows)


def _make_weekday_stable_series(start: date, n_weeks: int, base_by_weekday: dict[int, float], seed: int) -> list[tuple]:
    rng = random.Random(seed)
    rows = []
    for i in range(n_weeks * 7):
        d = start + timedelta(days=i)
        base = base_by_weekday[d.weekday()]
        noise = rng.gauss(0, base * 0.03)
        rows.append((d.isoformat(), round(base + noise, 2)))
    return rows


# ---------------------------------------------------------------------------
# load_data_points: 入力検証
# ---------------------------------------------------------------------------


def test_load_data_points_auto_detects_japanese_columns(tmp_path):
    _write_csv(tmp_path / "in.csv", ["日付", "売上"], [("2026-01-01", "1000"), ("2026-01-02", "1100")])
    points = load_data_points(tmp_path / "in.csv", None, None)
    assert points == [
        DataPoint(row_no=2, day=date(2026, 1, 1), value=1000.0),
        DataPoint(row_no=3, day=date(2026, 1, 2), value=1100.0),
    ]


def test_load_data_points_auto_detects_english_columns(tmp_path):
    _write_csv(tmp_path / "in.csv", ["date", "count"], [("2026-01-01", "10"), ("2026-01-02", "20")])
    points = load_data_points(tmp_path / "in.csv", None, None)
    assert [p.value for p in points] == [10.0, 20.0]


def test_load_data_points_explicit_column_names(tmp_path):
    _write_csv(tmp_path / "in.csv", ["timestamp", "amount"], [("2026-01-01", "5"), ("2026-01-02", "6")])
    points = load_data_points(tmp_path / "in.csv", date_col="timestamp", value_col="amount")
    assert [p.value for p in points] == [5.0, 6.0]


def test_load_data_points_sorts_by_date(tmp_path):
    _write_csv(tmp_path / "in.csv", ["date", "value"], [("2026-01-03", "3"), ("2026-01-01", "1"), ("2026-01-02", "2")])
    points = load_data_points(tmp_path / "in.csv", None, None)
    assert [p.day.isoformat() for p in points] == ["2026-01-01", "2026-01-02", "2026-01-03"]


def test_load_data_points_reads_excel_cp932_csv(tmp_path):
    # 日本語版Excelの「CSV(コンマ区切り)」はcp932で保存される
    (tmp_path / "in.csv").write_bytes("日付,売上\r\n2026-01-01,1000\r\n2026-01-02,1100\r\n".encode("cp932"))
    points = load_data_points(tmp_path / "in.csv", None, None)
    assert [p.value for p in points] == [1000.0, 1100.0]


def test_load_data_points_rejects_undecodable_bytes(tmp_path):
    # UTF-8でもcp932でも読めない並び(0x81 0x20)は、Tracebackではなく分かるエラーにする
    (tmp_path / "in.csv").write_bytes(b"date,value\n2026-01-01,\x81\x20\n")
    with pytest.raises(InputError, match="文字コード"):
        load_data_points(tmp_path / "in.csv", None, None)


def test_load_data_points_keeps_newline_inside_quoted_cell(tmp_path):
    (tmp_path / "in.csv").write_bytes('date,value,memo\r\n2026-01-01,10,"a\r\nb"\r\n2026-01-02,20,c\r\n'.encode("utf-8"))
    points = load_data_points(tmp_path / "in.csv", None, None)
    assert [p.value for p in points] == [10.0, 20.0]


@pytest.mark.parametrize("v1,v2", [("¥1,000", "¥2,000"), ("￥1000", "￥2000"), ("1,000円", "2,000円"), ("１０００", "２０００")])
def test_load_data_points_accepts_yen_and_fullwidth_values(tmp_path, v1, v2):
    _write_csv(tmp_path / "in.csv", ["日付", "売上"], [("2026-01-01", v1), ("2026-01-02", v2)])
    points = load_data_points(tmp_path / "in.csv", None, None)
    assert [p.value for p in points] == [1000.0, 2000.0]


@pytest.mark.parametrize("d1,d2", [("2026年1月1日", "2026年1月2日"), ("2026.1.1", "2026.1.2"), ("２０２６/１/１", "２０２６/１/２")])
def test_load_data_points_accepts_more_date_formats(tmp_path, d1, d2):
    _write_csv(tmp_path / "in.csv", ["日付", "売上"], [(d1, "10"), (d2, "20")])
    points = load_data_points(tmp_path / "in.csv", None, None)
    assert [p.day for p in points] == [date(2026, 1, 1), date(2026, 1, 2)]


def test_load_data_points_blank_value_is_reported_with_row_number(tmp_path):
    # 空欄は黙って飛ばさず、何行目かを添えてエラーにする(異常検知が誤って「異常なし」にならないように)
    _write_csv(tmp_path / "in.csv", ["日付", "売上"], [("2026-01-01", "10"), ("2026-01-02", ""), ("2026-01-03", "30")])
    with pytest.raises(InputError, match="3行目: 値が空欄です"):
        load_data_points(tmp_path / "in.csv", None, None)


def test_load_data_points_unparsable_value_reports_row_number(tmp_path):
    _write_csv(tmp_path / "in.csv", ["日付", "売上"], [("2026-01-01", "10"), ("2026-01-02", "abc")])
    with pytest.raises(InputError, match="3行目: 数値として読み取れない"):
        load_data_points(tmp_path / "in.csv", None, None)


@pytest.mark.parametrize("bad", ["NaN", "nan", "inf", "-inf", "Infinity", "-Infinity", "ＮａＮ"])
def test_load_data_points_rejects_non_finite_value_with_row_number(tmp_path, bad):
    # float() はNaN・無限大を通してしまうため、黙って「異常なし」にならないよう行番号つきで拒否する
    _write_csv(tmp_path / "in.csv", ["日付", "売上"], [("2026-01-01", "10"), ("2026-01-02", "20"), ("2026-01-03", bad)])
    with pytest.raises(InputError, match="4行目: 有限の数値ではありません"):
        load_data_points(tmp_path / "in.csv", None, None)


def test_main_reports_non_finite_value_and_writes_no_report(tmp_path, capsys):
    csv_path = tmp_path / "in.csv"
    out_path = tmp_path / "out.xlsx"
    rows = [((date(2026, 1, 1) + timedelta(days=i)).isoformat(), "100") for i in range(30)]
    rows[9] = (rows[9][0], "NaN")
    _write_csv(csv_path, ["日付", "売上"], rows)
    assert main([str(csv_path), "-o", str(out_path)]) != 0
    assert "11行目" in capsys.readouterr().err
    assert not out_path.exists()


def test_load_data_points_handles_comma_thousand_separator(tmp_path):
    _write_csv(tmp_path / "in.csv", ["date", "value"], [("2026-01-01", "1,234"), ("2026-01-02", "5,678")])
    points = load_data_points(tmp_path / "in.csv", None, None)
    assert [p.value for p in points] == [1234.0, 5678.0]


def test_load_data_points_rejects_missing_date_column(tmp_path):
    _write_csv(tmp_path / "in.csv", ["foo", "value"], [("2026-01-01", "1")])
    with pytest.raises(InputError, match="日付の列が見つかりません"):
        load_data_points(tmp_path / "in.csv", None, None)


def test_load_data_points_rejects_missing_value_column(tmp_path):
    _write_csv(tmp_path / "in.csv", ["date", "foo"], [("2026-01-01", "1")])
    with pytest.raises(InputError, match="数値の列が見つかりません"):
        load_data_points(tmp_path / "in.csv", None, None)


def test_load_data_points_rejects_unparsable_date(tmp_path):
    _write_csv(tmp_path / "in.csv", ["date", "value"], [("not-a-date", "1"), ("2026-01-02", "2")])
    with pytest.raises(InputError, match="日付として読み取れない"):
        load_data_points(tmp_path / "in.csv", None, None)


def test_load_data_points_rejects_unparsable_value(tmp_path):
    _write_csv(tmp_path / "in.csv", ["date", "value"], [("2026-01-01", "N/A"), ("2026-01-02", "2")])
    with pytest.raises(InputError, match="数値として読み取れない"):
        load_data_points(tmp_path / "in.csv", None, None)


def test_load_data_points_rejects_duplicate_dates(tmp_path):
    _write_csv(tmp_path / "in.csv", ["date", "value"], [("2026-01-01", "1"), ("2026-01-01", "2")])
    with pytest.raises(InputError, match="日付が.*重複"):
        load_data_points(tmp_path / "in.csv", None, None)


def test_load_data_points_rejects_too_few_rows(tmp_path):
    _write_csv(tmp_path / "in.csv", ["date", "value"], [("2026-01-01", "1")])
    with pytest.raises(InputError, match="2件未満"):
        load_data_points(tmp_path / "in.csv", None, None)


def test_load_data_points_skips_blank_lines(tmp_path):
    path = tmp_path / "in.csv"
    path.write_text("date,value\n2026-01-01,1\n\n2026-01-02,2\n", encoding="utf-8")
    points = load_data_points(path, None, None)
    assert len(points) == 2


# ---------------------------------------------------------------------------
# judge_points: 検知ロジック
# ---------------------------------------------------------------------------


def test_detects_injected_spike_without_being_masked_by_other_outlier():
    """同じ曜日に2つの異常値を仕込んでも(互いが基準値を歪ませて)見逃さないことを確認する。
    (平均・標準偏差方式では、片方の異常値のせいでもう片方のZスコアが閾値未満になり
    見逃す「マスキング」が起きていたため、中央値・MAD方式に変更した経緯がある)
    """
    start = date(2025, 1, 5)  # 月曜始まり
    base_by_weekday = {i: 1000.0 for i in range(7)}
    rows = _make_weekday_stable_series(start, n_weeks=20, base_by_weekday=base_by_weekday, seed=1)

    # 月曜日(weekday=0)の行を2つ、大きく異なる方向に異常値へ差し替える
    monday_indices = [i for i, (d, _) in enumerate(rows) if date.fromisoformat(d).weekday() == 0]
    idx_a, idx_b = monday_indices[3], monday_indices[10]
    rows[idx_a] = (rows[idx_a][0], 50.0)  # 急落
    rows[idx_b] = (rows[idx_b][0], 9000.0)  # 急騰

    points = [DataPoint(row_no=i, day=date.fromisoformat(d), value=v) for i, (d, v) in enumerate(rows)]
    judged = judge_points(points)
    anomalous_days = {j.point.day.isoformat() for j in judged if j.is_anomaly}

    assert points[idx_a].day.isoformat() in anomalous_days
    assert points[idx_b].day.isoformat() in anomalous_days


def test_does_not_flag_stable_weekday_pattern_as_anomaly():
    """曜日ごとに水準が違うだけの安定したデータを、異常として誤検出しないことを確認する。"""
    start = date(2025, 1, 6)
    base_by_weekday = {0: 500, 1: 500, 2: 500, 3: 500, 4: 500, 5: 1500, 6: 1500}
    rows = _make_weekday_stable_series(start, n_weeks=15, base_by_weekday=base_by_weekday, seed=2)
    points = [DataPoint(row_no=i, day=date.fromisoformat(d), value=v) for i, (d, v) in enumerate(rows)]
    judged = judge_points(points)
    n_anomaly = sum(1 for j in judged if j.is_anomaly)
    # ノイズだけのデータでも稀に閾値を超える点は出得るが、ごく少数にとどまるはず
    assert n_anomaly <= 3


def test_falls_back_to_overall_when_weekday_history_is_short():
    start = date(2026, 1, 1)  # 木曜
    rows = [(start + timedelta(days=i)).isoformat() for i in range(10)]
    points = [DataPoint(row_no=i, day=date.fromisoformat(d), value=100.0 + i) for i, d in enumerate(rows)]
    judged = judge_points(points, min_group_size=4)
    # 10日分では同じ曜日の件数が min_group_size(4) に届かないため、全期間フォールバックになる
    assert all(j.method == "overall" for j in judged)


def test_group_excludes_the_point_itself():
    """比較基準(曜日別・全期間とも)の件数に対象日自身が含まれていないことを確認する
    (自分の値が自分の判定基準に混ざると、外れ値ほど「自分で自分を正常化」してしまうため)。
    """
    start = date(2025, 1, 6)
    base_by_weekday = {i: 1000.0 for i in range(7)}
    rows = _make_weekday_stable_series(start, n_weeks=10, base_by_weekday=base_by_weekday, seed=6)
    points = [DataPoint(row_no=i, day=date.fromisoformat(d), value=v) for i, (d, v) in enumerate(rows)]
    n_same_weekday = sum(1 for p in points if p.day.weekday() == points[0].day.weekday())

    judged = judge_points(points, min_group_size=4)
    target = next(j for j in judged if j.point.day == points[0].day)
    assert target.method == "weekday"
    assert target.group_size == n_same_weekday - 1


def test_uses_weekday_method_when_enough_history():
    start = date(2025, 1, 6)
    base_by_weekday = {i: 1000.0 for i in range(7)}
    rows = _make_weekday_stable_series(start, n_weeks=10, base_by_weekday=base_by_weekday, seed=3)
    points = [DataPoint(row_no=i, day=date.fromisoformat(d), value=v) for i, (d, v) in enumerate(rows)]
    judged = judge_points(points, min_group_size=4)
    assert all(j.method == "weekday" for j in judged)


def test_zero_mad_group_flags_any_deviation():
    """比較基準が完全に一定(MAD=0)のとき、少しでも違う値はZスコア算出不可のまま異常扱いになる。"""
    start = date(2025, 1, 6)
    rows = [(start + timedelta(days=7 * i)).isoformat() for i in range(6)]  # 全部月曜
    points = [DataPoint(row_no=i, day=date.fromisoformat(d), value=100.0) for i, d in enumerate(rows)]
    points[3] = DataPoint(row_no=3, day=points[3].day, value=105.0)
    judged = judge_points(points, min_group_size=4)
    target = next(j for j in judged if j.point.row_no == 3)
    assert target.z_score is None
    assert target.is_anomaly is True


# ---------------------------------------------------------------------------
# run / main: エンドツーエンド
# ---------------------------------------------------------------------------


def test_run_end_to_end_produces_excel_with_expected_sheets(tmp_path):
    start = date(2025, 1, 6)
    base_by_weekday = {i: 1000.0 for i in range(7)}
    rows = _make_weekday_stable_series(start, n_weeks=10, base_by_weekday=base_by_weekday, seed=4)
    rows[20] = (rows[20][0], 9999.0)
    csv_path = tmp_path / "in.csv"
    _write_csv(csv_path, ["date", "value"], rows)

    out_path = tmp_path / "out.xlsx"
    judged = run(csv_path, out_path)

    assert out_path.exists()
    wb = load_workbook(out_path)
    assert wb.sheetnames == ["サマリー", "検知結果一覧"]
    assert any(j.is_anomaly for j in judged)

    ws = wb["検知結果一覧"]
    header = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    assert header == ["日付", "曜日", "値", "判定方法", "比較基準の中央値", "比較基準のMAD", "比較基準の件数", "修正Zスコア", "判定"]


def test_main_cli_returns_zero_on_success(tmp_path, capsys):
    start = date(2025, 1, 6)
    base_by_weekday = {i: 1000.0 for i in range(7)}
    rows = _make_weekday_stable_series(start, n_weeks=6, base_by_weekday=base_by_weekday, seed=5)
    csv_path = tmp_path / "in.csv"
    _write_csv(csv_path, ["date", "value"], rows)
    out_path = tmp_path / "out.xlsx"

    code = main([str(csv_path), "-o", str(out_path)])
    assert code == 0
    assert out_path.exists()
    assert "検査完了" in capsys.readouterr().out


def test_main_cli_returns_one_on_input_error(tmp_path, capsys):
    csv_path = tmp_path / "in.csv"
    _write_csv(csv_path, ["foo", "bar"], [("2026-01-01", "1")])
    code = main([str(csv_path)])
    assert code == 1
    assert "入力エラー" in capsys.readouterr().err


def test_main_cli_returns_one_on_missing_file(tmp_path, capsys):
    code = main([str(tmp_path / "does_not_exist.csv")])
    assert code == 1
    assert "見つかりません" in capsys.readouterr().err


# ---------------------------------------------------------------------------
# 同梱サンプルデータそのものに対する回帰テスト(既知の仕込み異常を検出できるか)
# ---------------------------------------------------------------------------


def test_sample_sales_detects_all_injected_anomalies(tmp_path):
    sample = Path(__file__).parent / "sample_data" / "sample_sales.csv"
    if not sample.exists():
        pytest.skip("sample_data/sample_sales.csv が未生成です(generate_sample_data.pyを先に実行)")
    judged = run(sample, tmp_path / "out.xlsx")
    anomalous_days = {j.point.day.isoformat() for j in judged if j.is_anomaly}
    # generate_sample_data.py で仕込んだ3件の異常日
    for expected_day in ("2025-12-11", "2026-04-30", "2026-08-28"):
        assert expected_day in anomalous_days


def test_sample_access_detects_all_injected_anomalies(tmp_path):
    sample = Path(__file__).parent / "sample_data" / "sample_access.csv"
    if not sample.exists():
        pytest.skip("sample_data/sample_access.csv が未生成です(generate_sample_data.pyを先に実行)")
    judged = run(sample, tmp_path / "out.xlsx")
    anomalous_days = {j.point.day.isoformat() for j in judged if j.is_anomaly}
    for expected_day in ("2026-01-15", "2026-07-09"):
        assert expected_day in anomalous_days
