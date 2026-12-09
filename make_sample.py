"""動作確認用のサンプルデータ（3店舗分の売上ファイル）を input フォルダに作ります。"""

import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

PRODUCTS = {"コーヒー豆 200g": 1200, "ドリップバッグ 10袋": 980, "マグカップ": 1500, "紅茶 50g": 800}
HEADER = ["日付", "商品名", "数量", "単価", "売上"]


def make_rows(seed: int, n: int = 20):
    rnd = random.Random(seed)
    start = date(2026, 11, 1)
    rows = []
    for _ in range(n):
        name, price = rnd.choice(list(PRODUCTS.items()))
        qty = rnd.randint(1, 10)
        rows.append([start + timedelta(days=rnd.randint(0, 29)), name, qty, price, qty * price])
    return sorted(rows, key=lambda r: r[0])


def main():
    out = Path("input")
    out.mkdir(exist_ok=True)
    for i, shop in enumerate(["東京店", "大阪店"]):
        wb = Workbook()
        ws = wb.active
        ws.title = "11月売上"
        ws.append(HEADER)
        for row in make_rows(i):
            ws.append(row)
        wb.save(out / f"{shop}_11月.xlsx")
    with (out / "名古屋店_11月.csv").open("w", encoding="cp932", newline="") as f:
        w = csv.writer(f)
        w.writerow(HEADER)
        for d, *rest in make_rows(2):
            w.writerow([d.strftime("%Y/%m/%d"), *rest])
    print("input フォルダにサンプルファイルを3つ作りました。")


if __name__ == "__main__":
    main()
