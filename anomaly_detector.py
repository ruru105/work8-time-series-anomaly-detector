# -*- coding: utf-8 -*-
"""
時系列データ異常検知ツール(Time Series Anomaly Detector)

売上・アクセス数・在庫数など「日付+数値」の時系列データから、
「いつもと違う動き」を自動で見つけるツールです。

単純な全体平均との比較ではなく、曜日ごとの過去の傾向(季節性)を踏まえて
判定します。例えば「土日は来客が少ない」飲食店のデータであれば、
日曜日の値は日曜日どうしで比較することで、曜日特有の変動を異常と
誤判定しないようにしています。

判定方法:
    対象日と同じ曜日の他のデータ(対象日自身は除く)から中央値(median)と
    MAD(median absolute deviation、中央値からの絶対偏差の中央値)を計算し、
    「修正Zスコア(modified Z-score)」を求めます。
    |修正Zスコア| が閾値(既定3.5。Iglewicz & Hoya (1993) が目安として
    挙げている値)を超えた日を「異常」として検出します。

    平均・標準偏差ではなく中央値・MADを使うのは、既に混じっている
    異常値そのものに基準値が引っ張られてしまう問題(他の異常値のせいで
    標準偏差が過大になり、本来検出すべき異常を見逃す)を避けるためです。
    実際、開発中にこのツールで平均・標準偏差方式を試したところ、
    同じ曜日に複数の異常が含まれるサンプルデータで見逃しが発生したため、
    中央値・MAD方式に変更した経緯があります。

    同じ曜日の過去データが少ない(既定4件未満)場合は、曜日別の統計が
    安定しないため、全期間の中央値・MADを使った判定にフォールバックし、
    どちらの方法で判定したかをレポートに明記します。

使い方:
    python anomaly_detector.py <入力CSV> [--date-col 日付の列名] [--value-col 数値の列名]
        [--threshold 修正Zスコアの閾値] [--min-group-size 曜日別統計に必要な最小件数]

入力CSV:
    1行目はヘッダー。日付列(YYYY-MM-DD等、pandasが解釈できる形式)と
    数値列を含む2列以上のCSV。列名は自動検出を試みますが、
    --date-col / --value-col で明示的に指定することもできます。

出力:
    anomaly_report.xlsx (サマリー / 検知結果一覧 の2シート、グラフつき)
"""

from __future__ import annotations

import argparse
import math
import statistics
import sys
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.marker import Marker
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

WEEKDAY_LABEL_JA = ["月", "火", "水", "木", "金", "土", "日"]

HEADER_FILL = PatternFill("solid", fgColor="305496")
HEADER_FONT = Font(color="FFFFFF", bold=True)
ANOMALY_FILL = PatternFill("solid", fgColor="F8696B")
FALLBACK_FILL = PatternFill("solid", fgColor="FFEB84")

DEFAULT_THRESHOLD = 3.5
DEFAULT_MIN_GROUP_SIZE = 4
# modified Z-score の定数。MADを正規分布の標準偏差相当に換算するための係数(Iglewicz & Hoya, 1993)。
MAD_SCALE_FACTOR = 0.6745

# 自動検出を試みる列名の候補(小文字化して比較)
DATE_COL_CANDIDATES = ["date", "日付", "年月日", "day"]
VALUE_COL_CANDIDATES = ["value", "値", "数値", "sales", "売上", "count", "件数", "access", "アクセス数"]


@dataclass
class DataPoint:
    row_no: int  # 元CSVの何行目か(ヘッダーを1行目として、1始まり)
    day: date
    value: float


@dataclass
class JudgedPoint:
    point: DataPoint
    method: str  # "weekday"(曜日別) or "overall"(全期間フォールバック)
    group_median: float
    group_mad: float
    group_size: int
    z_score: float | None  # 修正Zスコア。MADが0(大半の値が同じ)で計算不能な場合はNone
    is_anomaly: bool


class InputError(ValueError):
    """入力CSVの形式・内容に問題がある場合に送出する。"""


def _detect_column(header: list[str], candidates: list[str]) -> str | None:
    lowered = {h.strip().lower(): h for h in header}
    for cand in candidates:
        if cand.lower() in lowered:
            return lowered[cand.lower()]
    return None


def _parse_date(raw: str) -> date:
    raw = unicodedata.normalize("NFKC", raw).strip()  # 全角の数字・記号を半角にそろえる
    if raw == "":
        raise InputError("日付が空欄です")
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y%m%d", "%Y.%m.%d", "%Y年%m月%d日"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
    raise InputError(f"日付として読み取れない値です: {raw!r}")


def _parse_value(raw: str) -> float:
    # 全角を半角にそろえ、「¥」「円」と桁区切りのカンマを取り除いてから数値にする
    cleaned = unicodedata.normalize("NFKC", raw).strip()
    if cleaned == "":
        raise InputError("値が空欄です(空欄の行は、黙って飛ばさずエラーとして報告します)")
    cleaned = cleaned.replace(",", "").replace("¥", "").replace("円", "").strip()
    try:
        value = float(cleaned)
    except ValueError as exc:
        raise InputError(f"数値として読み取れない値です: {raw.strip()!r}") from exc
    # float() は "nan" "inf" "Infinity" も受け付けてしまう。NaNは比較が常に偽になり
    # 「異常なし」と誤判定され、無限大は中央値・MADを壊すため、行番号つきで拒否する
    if not math.isfinite(value):
        raise InputError(
            f"有限の数値ではありません(NaN・無限大は扱えません): {raw.strip()!r}"
        )
    return value


def load_data_points(csv_path: Path, date_col: str | None, value_col: str | None) -> list[DataPoint]:
    """CSVを読み込み、日付でソート済みのDataPoint一覧を返す。

    date_col / value_col が指定されない場合は、候補リストから自動検出する。
    どちらも検出できない場合、または必須の検査(日付の重複・数値の欠損等)に
    引っかかった場合は InputError を送出する。実務データは入力ミスを含み得る
    ため、読めない行はスキップせず、必ずエラーとして報告する(異常検知ツール
    自身が、壊れた入力を黙って無視して誤った「異常なし」を出さないため)。
    """
    import csv as csv_module
    import io

    # 日本語版Excelの「CSV(コンマ区切り)」はUTF-8ではなくcp932(Shift_JIS系)で保存される。
    # UTF-8で読めなければcp932で読み直し、どちらでも読めない場合は理由が分かるエラーにする。
    raw_bytes = csv_path.read_bytes()
    try:
        text = raw_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        try:
            text = raw_bytes.decode("cp932")
        except UnicodeDecodeError:
            raise InputError(
                "CSVの文字コードを判定できませんでした。UTF-8またはExcelの標準(Shift_JIS系)で保存し直してください"
            )

    with io.StringIO(text, newline="") as f:
        reader = csv_module.reader(f)
        try:
            header = next(reader)
        except StopIteration:
            raise InputError("CSVが空です(ヘッダー行がありません)")

        resolved_date_col = date_col or _detect_column(header, DATE_COL_CANDIDATES)
        resolved_value_col = value_col or _detect_column(header, VALUE_COL_CANDIDATES)
        if resolved_date_col is None or resolved_date_col not in header:
            raise InputError(
                f"日付の列が見つかりません。--date-col で列名を指定してください(見つかった列: {header})"
            )
        if resolved_value_col is None or resolved_value_col not in header:
            raise InputError(
                f"数値の列が見つかりません。--value-col で列名を指定してください(見つかった列: {header})"
            )
        if resolved_date_col == resolved_value_col:
            raise InputError("日付の列と数値の列が同じになっています")

        date_idx = header.index(resolved_date_col)
        value_idx = header.index(resolved_value_col)

        points: list[DataPoint] = []
        seen_days: dict[date, int] = {}
        for row_no, row in enumerate(reader, start=2):  # ヘッダーが1行目
            if not row or all(cell.strip() == "" for cell in row):
                continue  # 完全な空行はスキップ(読み取れない値ではないため)
            if len(row) <= max(date_idx, value_idx):
                raise InputError(f"{row_no}行目: 列数が足りません: {row}")
            try:
                day = _parse_date(row[date_idx])
                value = _parse_value(row[value_idx])
            except InputError as exc:
                raise InputError(f"{row_no}行目: {exc}") from exc
            if day in seen_days:
                raise InputError(
                    f"{row_no}行目: 日付が{seen_days[day]}行目と重複しています({day.isoformat()})。"
                    "1日1件を前提としています。集計してから入力してください。"
                )
            seen_days[day] = row_no
            points.append(DataPoint(row_no=row_no, day=day, value=value))

    if len(points) < 2:
        raise InputError("有効なデータが2件未満です。異常検知には最低でも数週間分のデータを用意してください。")

    points.sort(key=lambda p: p.day)
    return points


def judge_points(
    points: list[DataPoint],
    threshold: float = DEFAULT_THRESHOLD,
    min_group_size: int = DEFAULT_MIN_GROUP_SIZE,
) -> list[JudgedPoint]:
    """各データ点について、曜日別(優先)または全期間(フォールバック)で修正Zスコアを計算し判定する。

    「対象日自身は除いた」過去・未来を含む同曜日データから中央値・MADを
    求める(リーク防止: 対象日の値そのものが自分の基準値に影響しないように
    する。他の異常値は除外しない — 現実のデータでは何が異常かは判定前には
    分からないため)。全期間フォールバックも同様に対象日自身を除く。
    """
    by_weekday: dict[int, list[DataPoint]] = {i: [] for i in range(7)}
    for p in points:
        by_weekday[p.day.weekday()].append(p)

    all_values = [p.value for p in points]

    judged: list[JudgedPoint] = []
    for p in points:
        weekday_group = [q for q in by_weekday[p.day.weekday()] if q is not p]
        if len(weekday_group) >= min_group_size:
            method = "weekday"
            group_values = [q.value for q in weekday_group]
            group_size = len(weekday_group)
        else:
            method = "overall"
            group_values = [v for v, q in zip(all_values, points) if q is not p]
            group_size = len(group_values)

        group_median = statistics.median(group_values)
        abs_deviations = [abs(v - group_median) for v in group_values]
        group_mad = statistics.median(abs_deviations)

        if group_mad == 0:
            z_score = None
            is_anomaly = p.value != group_median  # ばらつきゼロの基準から外れたら異常扱い
        else:
            z_score = MAD_SCALE_FACTOR * (p.value - group_median) / group_mad
            is_anomaly = abs(z_score) > threshold

        judged.append(
            JudgedPoint(
                point=p,
                method=method,
                group_median=group_median,
                group_mad=group_mad,
                group_size=group_size,
                z_score=z_score,
                is_anomaly=is_anomaly,
            )
        )
    return judged


def _style_header_row(ws, row: int, n_cols: int) -> None:
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT


def build_report(
    judged: list[JudgedPoint],
    threshold: float,
    min_group_size: int,
    source_name: str,
) -> Workbook:
    wb = Workbook()

    # --- サマリーシート ---
    ws_summary = wb.active
    ws_summary.title = "サマリー"
    anomalies = [j for j in judged if j.is_anomaly]
    weekday_judged = [j for j in judged if j.method == "weekday"]
    overall_judged = [j for j in judged if j.method == "overall"]

    rows = [
        ("入力データ", source_name),
        ("検査日時", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("対象データ件数", len(judged)),
        ("期間", f"{judged[0].point.day.isoformat()} 〜 {judged[-1].point.day.isoformat()}" if judged else "-"),
        ("修正Zスコアの閾値", threshold),
        ("曜日別統計に必要な最小件数", min_group_size),
        ("曜日別統計で判定した件数", len(weekday_judged)),
        ("全期間統計で判定した件数(曜日別データ不足のため)", len(overall_judged)),
        ("検出した異常の件数", len(anomalies)),
    ]
    for i, (label, value) in enumerate(rows, start=1):
        ws_summary.cell(row=i, column=1, value=label).font = Font(bold=True)
        ws_summary.cell(row=i, column=2, value=value)
    ws_summary.column_dimensions["A"].width = 40
    ws_summary.column_dimensions["B"].width = 30

    note_row = len(rows) + 2
    ws_summary.cell(
        row=note_row,
        column=1,
        value=(
            "※ この結果は統計的な外れ値の検出であり、原因の特定や対応要否の判断は行っていません。"
            "検出された日については、実際に何があったかを確認してください。"
        ),
    )
    ws_summary.cell(row=note_row, column=1).font = Font(italic=True, size=9)

    # --- 検知結果一覧シート ---
    ws_detail = wb.create_sheet("検知結果一覧")
    headers = ["日付", "曜日", "値", "判定方法", "比較基準の中央値", "比較基準のMAD", "比較基準の件数", "修正Zスコア", "判定"]
    for col, h in enumerate(headers, start=1):
        ws_detail.cell(row=1, column=col, value=h)
    _style_header_row(ws_detail, 1, len(headers))

    for r, j in enumerate(judged, start=2):
        ws_detail.cell(row=r, column=1, value=j.point.day.isoformat())
        ws_detail.cell(row=r, column=2, value=WEEKDAY_LABEL_JA[j.point.day.weekday()])
        ws_detail.cell(row=r, column=3, value=j.point.value)
        ws_detail.cell(row=r, column=4, value="曜日別" if j.method == "weekday" else "全期間(曜日別データ不足)")
        ws_detail.cell(row=r, column=5, value=round(j.group_median, 3))
        ws_detail.cell(row=r, column=6, value=round(j.group_mad, 3))
        ws_detail.cell(row=r, column=7, value=j.group_size)
        ws_detail.cell(row=r, column=8, value=round(j.z_score, 3) if j.z_score is not None else "算出不可(ばらつき0)")
        ws_detail.cell(row=r, column=9, value="異常" if j.is_anomaly else "通常")
        if j.is_anomaly:
            for col in range(1, len(headers) + 1):
                ws_detail.cell(row=r, column=col).fill = ANOMALY_FILL
        elif j.method == "overall":
            for col in range(1, len(headers) + 1):
                ws_detail.cell(row=r, column=col).fill = FALLBACK_FILL

    for col in range(1, len(headers) + 1):
        ws_detail.column_dimensions[get_column_letter(col)].width = 22

    # --- グラフ(値の推移。見た目の確認用で、判定そのものには使わない) ---
    chart = LineChart()
    chart.title = "値の推移(赤背景行が異常検知)"
    chart.y_axis.title = "値"
    chart.x_axis.title = "日付"
    data_ref = Reference(ws_detail, min_col=3, min_row=1, max_row=1 + len(judged))
    cats_ref = Reference(ws_detail, min_col=1, min_row=2, max_row=1 + len(judged))
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    if chart.series:
        chart.series[0].marker = Marker(symbol="circle", size=4)
        chart.series[0].smooth = False
    chart.height = 10
    chart.width = 24
    ws_detail.add_chart(chart, f"{get_column_letter(len(headers) + 2)}2")

    return wb


def run(
    csv_path: Path,
    output_path: Path,
    date_col: str | None = None,
    value_col: str | None = None,
    threshold: float = DEFAULT_THRESHOLD,
    min_group_size: int = DEFAULT_MIN_GROUP_SIZE,
) -> list[JudgedPoint]:
    points = load_data_points(csv_path, date_col, value_col)
    judged = judge_points(points, threshold=threshold, min_group_size=min_group_size)
    wb = build_report(judged, threshold=threshold, min_group_size=min_group_size, source_name=csv_path.name)
    wb.save(output_path)
    return judged


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="時系列データ異常検知ツール")
    parser.add_argument("csv_path", type=Path, help="入力CSV(日付+数値の2列以上)")
    parser.add_argument("--date-col", default=None, help="日付の列名(省略時は自動検出)")
    parser.add_argument("--value-col", default=None, help="数値の列名(省略時は自動検出)")
    parser.add_argument("--threshold", type=float, default=DEFAULT_THRESHOLD, help=f"修正Zスコアの閾値(既定: {DEFAULT_THRESHOLD})")
    parser.add_argument(
        "--min-group-size",
        type=int,
        default=DEFAULT_MIN_GROUP_SIZE,
        help=f"曜日別統計に必要な最小件数(これ未満は全期間統計にフォールバック、既定: {DEFAULT_MIN_GROUP_SIZE})",
    )
    parser.add_argument("-o", "--output", type=Path, default=Path("anomaly_report.xlsx"), help="出力するExcelファイルのパス")
    args = parser.parse_args(argv)

    try:
        judged = run(
            args.csv_path,
            args.output,
            date_col=args.date_col,
            value_col=args.value_col,
            threshold=args.threshold,
            min_group_size=args.min_group_size,
        )
    except InputError as exc:
        print(f"入力エラー: {exc}", file=sys.stderr)
        return 1
    except FileNotFoundError:
        print(f"ファイルが見つかりません: {args.csv_path}", file=sys.stderr)
        return 1

    n_anomaly = sum(1 for j in judged if j.is_anomaly)
    print(f"検査完了: {len(judged)}件中 {n_anomaly}件を異常として検出しました。")
    print(f"レポートを出力しました: {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
