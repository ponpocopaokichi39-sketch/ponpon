"""複数の Excel / CSV ファイルを1つにまとめ、集計表を作るツール。

使い方:
    py merge_excel.py                          # input フォルダ内を全部まとめる
    py merge_excel.py --group-by 商品名         # 商品名ごとの集計シートも作る
    py merge_excel.py -i データ -o 結果.xlsx    # フォルダと出力先を指定
"""

from __future__ import annotations

import argparse
import csv
import sys
from collections import OrderedDict
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SOURCE_COL = "元ファイル"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ---------- 読み込み ----------

def to_number(value):
    """CSV の文字列を数値に変換できれば変換する（"1,200" も可）。"""
    if not isinstance(value, str):
        return value
    text = value.strip().replace(",", "")
    if text == "":
        return None
    try:
        return int(text)
    except ValueError:
        try:
            return float(text)
        except ValueError:
            pass
    for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return value.strip()


def read_csv(path: Path) -> list[dict]:
    for encoding in ("utf-8-sig", "cp932"):
        try:
            with path.open(encoding=encoding, newline="") as f:
                rows = list(csv.DictReader(f))
            return [{k.strip(): to_number(v) for k, v in row.items() if k} for row in rows]
        except UnicodeDecodeError:
            continue
    raise ValueError(f"文字コードを判別できませんでした: {path.name}")


def read_xlsx(path: Path) -> list[dict]:
    wb = load_workbook(path, read_only=True, data_only=True)
    rows: list[dict] = []
    for ws in wb.worksheets:
        it = ws.iter_rows(values_only=True)
        header = next(it, None)
        if not header:
            continue
        keys = [str(h).strip() if h is not None else "" for h in header]
        for values in it:
            if all(v is None for v in values):
                continue
            rows.append({k: v for k, v in zip(keys, values) if k})
    wb.close()
    return rows


def collect(input_dir: Path, output_path: Path) -> tuple[list[str], list[dict]]:
    files = sorted(
        p for p in input_dir.iterdir()
        if p.suffix.lower() in (".xlsx", ".xlsm", ".csv")
        and not p.name.startswith("~$")
        and p.resolve() != output_path.resolve()
    )
    if not files:
        raise SystemExit(f"[エラー] {input_dir} に Excel / CSV ファイルがありません。")

    columns: "OrderedDict[str, None]" = OrderedDict()
    all_rows: list[dict] = []
    for path in files:
        rows = read_csv(path) if path.suffix.lower() == ".csv" else read_xlsx(path)
        for row in rows:
            for key in row:
                columns.setdefault(key, None)
            row[SOURCE_COL] = path.name
        all_rows.extend(rows)
        print(f"  読み込み: {path.name}  ({len(rows)} 行)")

    return [SOURCE_COL, *columns], all_rows


# ---------- 集計 ----------

def is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def numeric_columns(columns: list[str], rows: list[dict], exclude: set[str]) -> list[str]:
    result = []
    for col in columns:
        if col in exclude:
            continue
        values = [r.get(col) for r in rows if r.get(col) is not None]
        if values and all(is_number(v) for v in values):
            result.append(col)
    return result


def summarize(rows: list[dict], key: str, sum_cols: list[str]):
    groups: "OrderedDict[object, dict]" = OrderedDict()
    for row in rows:
        k = row.get(key)
        g = groups.setdefault(k, {"件数": 0, **{c: 0 for c in sum_cols}})
        g["件数"] += 1
        for c in sum_cols:
            if is_number(row.get(c)):
                g[c] += row[c]
    return sorted(groups.items(), key=lambda kv: (kv[0] is None, str(kv[0])))


# ---------- 書き出し ----------

def style_sheet(ws, n_cols: int, numeric_idx: set[int]) -> None:
    for cell in ws[1]:
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=1, max_col=n_cols):
        for cell in row:
            cell.border = BORDER
            if cell.row > 1 and cell.column in numeric_idx:
                cell.number_format = "#,##0.##" if isinstance(cell.value, float) else "#,##0"
            elif isinstance(cell.value, (datetime, date)):
                cell.number_format = "yyyy/mm/dd"
    for i in range(1, n_cols + 1):
        letter = get_column_letter(i)
        width = max(
            sum(2 if ord(ch) > 255 else 1 for ch in str(c.value or ""))
            for c in ws[letter]
        )
        ws.column_dimensions[letter].width = min(max(width + 3, 8), 50)
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 22


def write_output(output: Path, columns, rows, group_by, sum_cols) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "結合データ"
    ws.append(columns)
    for row in rows:
        ws.append([row.get(c) for c in columns])
    num_idx = {columns.index(c) + 1 for c in sum_cols if c in columns}
    style_sheet(ws, len(columns), num_idx)
    ws.auto_filter.ref = ws.dimensions

    if group_by:
        ss = wb.create_sheet(f"{group_by}別集計")
        header = [group_by, "件数", *sum_cols]
        ss.append(header)
        for key, g in summarize(rows, group_by, sum_cols):
            ss.append([key, g["件数"], *(g[c] for c in sum_cols)])
        last = ss.max_row
        total = ["合計"] + [
            f"=SUM({get_column_letter(i)}2:{get_column_letter(i)}{last})"
            for i in range(2, len(header) + 1)
        ]
        ss.append(total)
        style_sheet(ss, len(header), set(range(2, len(header) + 1)))
        for cell in ss[ss.max_row]:
            cell.fill, cell.font = TOTAL_FILL, Font(bold=True)
            if cell.column > 1:
                cell.number_format = "#,##0"
        wb.move_sheet(ss, offset=-1)
        wb.active = 0

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


# ---------- メイン ----------

def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="複数の Excel / CSV を1つにまとめて集計します。")
    parser.add_argument("-i", "--input", default="input", help="読み込むフォルダ（既定: input）")
    parser.add_argument("-o", "--output", default="output/集計結果.xlsx", help="出力ファイル")
    parser.add_argument("-g", "--group-by", help="この列の値ごとに集計シートを作る（例: 商品名）")
    parser.add_argument("-s", "--sum", nargs="*", help="合計する列（省略時は数値の列を自動判定）")
    args = parser.parse_args(argv)

    input_dir, output = Path(args.input), Path(args.output)
    if not input_dir.is_dir():
        print(f"[エラー] フォルダが見つかりません: {input_dir}")
        return 1

    print(f"フォルダ「{input_dir}」を読み込んでいます...")
    columns, rows = collect(input_dir, output)

    if args.group_by and args.group_by not in columns:
        print(f"[エラー] 列「{args.group_by}」がありません。使える列: {', '.join(columns[1:])}")
        return 1

    exclude = {SOURCE_COL, args.group_by} if args.group_by else {SOURCE_COL}
    sum_cols = args.sum or numeric_columns(columns, rows, exclude)
    missing = [c for c in sum_cols if c not in columns]
    if missing:
        print(f"[エラー] 列が見つかりません: {', '.join(missing)}")
        return 1

    try:
        write_output(output, columns, rows, args.group_by, sum_cols)
    except PermissionError:
        print(f"[エラー] {output} を保存できません。Excel で開いている場合は閉じてください。")
        return 1

    print(f"\n完了: {len(rows)} 行を {output} に保存しました。")
    if args.group_by:
        print(f"      「{args.group_by}別集計」シートに集計結果があります（合計列: {', '.join(sum_cols)}）。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
