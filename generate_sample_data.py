# -*- coding: utf-8 -*-
"""
sample_data/ 配下の架空データを生成するスクリプト(デモ・テスト用、本体の一部ではない)。

実在の企業・店舗のデータは一切使用していません。乱数シードを固定しているため、
再実行しても同じデータが生成されます。
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

OUT_DIR = Path(__file__).parent / "sample_data"


def _write_csv(path: Path, header: list[str], rows: list[tuple]) -> None:
    with path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        writer.writerows(rows)


def generate_sales_sample() -> None:
    """架空の飲食店の日次売上データ(1年分)。土日は客数が増え、月1回のセールで跳ねる想定。
    意図的に3件の異常(機材トラブルでの急落2件、SNSでの急な話題化による急騰1件)を仕込む。
    """
    random.seed(20261026)
    start = date(2025, 11, 1)
    rows = []
    for i in range(365):
        d = start + timedelta(days=i)
        base = 120000
        if d.weekday() >= 5:  # 土日
            base = 190000
        noise = random.gauss(0, base * 0.06)
        value = round(base + noise)
        rows.append((d.isoformat(), value))

    # 意図的な異常を仕込む(日付・インデックスは既知としてテストで検証に使う)
    injected = {
        40: 15000,  # 通常の1割程度に急落(レジ機材トラブルを想定)
        180: 210000,  # 通常の日の2倍近くに急騰(SNSでの話題化を想定、ただし平日)
        300: 10000,  # 急落(臨時休業に近い状態を想定)
    }
    for idx, value in injected.items():
        day_str, _ = rows[idx]
        rows[idx] = (day_str, value)

    _write_csv(OUT_DIR / "sample_sales.csv", ["日付", "売上"], rows)
    print(f"sample_sales.csv を作成しました(仕込んだ異常のインデックス: {sorted(injected)})")


def generate_access_sample() -> None:
    """架空のコーポレートサイトの日次アクセス数データ(1年分)。平日に多く、週末は減る想定。
    意図的に2件の異常(メディア掲載による急騰、サーバー障害による急落)を仕込む。
    """
    random.seed(1026)
    start = date(2025, 11, 1)
    rows = []
    for i in range(365):
        d = start + timedelta(days=i)
        base = 3200
        if d.weekday() >= 5:  # 土日
            base = 1100
        noise = random.gauss(0, base * 0.08)
        value = max(0, round(base + noise))
        rows.append((d.isoformat(), value))

    injected = {
        75: 18000,  # メディア掲載による急騰
        250: 50,  # サーバー障害による急落
    }
    for idx, value in injected.items():
        day_str, _ = rows[idx]
        rows[idx] = (day_str, value)

    _write_csv(OUT_DIR / "sample_access.csv", ["date", "count"], rows)
    print(f"sample_access.csv を作成しました(仕込んだ異常のインデックス: {sorted(injected)})")


if __name__ == "__main__":
    OUT_DIR.mkdir(exist_ok=True)
    generate_sales_sample()
    generate_access_sample()
