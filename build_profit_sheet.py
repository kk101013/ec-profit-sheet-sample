import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent
INPUT_CSV = BASE_DIR / "raw" / "products.csv"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_XLSX = OUTPUT_DIR / "ec_profit_calculator.xlsx"
REPORT_TXT = OUTPUT_DIR / "profit_sheet_report.txt"


SETTINGS = [
    ("為替レート（1元=円）", 25),
    ("Amazon手数料率", 0.10),
    ("楽天手数料率", 0.09),
    ("Shopify手数料率", 0.035),
    ("Yahoo手数料率", 0.08),
]


MASTER_HEADERS = [
    "SKU",
    "商品名",
    "重量(g)",
    "サイズ",
    "元価格(CNY)",
    "仕入れ数量",
    "国際送料合計",
    "検品料合計",
    "代行手数料合計",
    "梱包材/個",
    "同梱物/個",
    "関税合計",
    "消費税合計",
    "Amazon販売価格",
    "楽天販売価格",
    "Shopify販売価格",
    "Yahoo販売価格",
    "Amazon手数料率",
    "楽天手数料率",
    "Shopify手数料率",
    "Yahoo手数料率",
    "希望利益率",
    "未確認メモ",
]


CALC_HEADERS = [
    "SKU",
    "商品名",
    "重量(g)",
    "サイズ",
    "仕入単価(円)",
    "送料/個",
    "検品料/個",
    "代行手数料/個",
    "梱包材/個",
    "同梱物/個",
    "関税/個",
    "消費税/個",
    "1個あたり原価",
    "Amazon利益",
    "Amazon利益率",
    "楽天利益",
    "楽天利益率",
    "Shopify利益",
    "Shopify利益率",
    "Yahoo利益",
    "Yahoo利益率",
    "必要販売価格",
    "判定",
]


def read_products(path: Path) -> list[dict[str, str]]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def style_header(ws, row: int = 1) -> None:
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    for cell in ws[row]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center")


def style_input_cells(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    fill = PatternFill("solid", fgColor="FFF2CC")
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            cell.fill = fill


def autosize(ws) -> None:
    for column_cells in ws.columns:
        max_length = 0
        column = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))
        ws.column_dimensions[column].width = min(max_length + 2, 30)


def add_settings_sheet(wb: Workbook) -> None:
    ws = wb.active
    ws.title = "設定"
    ws.append(["項目", "値", "説明"])
    for label, value in SETTINGS:
        ws.append([label, value, "必要に応じて変更できます"])
    style_header(ws)
    style_input_cells(ws, 2, len(SETTINGS) + 1, 2, 2)
    for row in range(3, len(SETTINGS) + 2):
        ws.cell(row=row, column=2).number_format = "0.0%"
    autosize(ws)


def add_master_sheet(wb: Workbook, products: list[dict[str, str]]) -> None:
    ws = wb.create_sheet("商品マスター")
    ws.append(MASTER_HEADERS)
    for item in products:
        ws.append(
            [
                item["sku"],
                item["product_name"],
                float(item["product_weight_g"]),
                item["product_size_cm"],
                float(item["china_unit_price_cny"]),
                float(item["purchase_quantity"]),
                float(item["international_shipping_total"]),
                float(item["inspection_fee_total"]),
                float(item["proxy_fee_total"]),
                float(item["packaging_cost_per_item"]),
                float(item["bundled_item_cost_per_item"]),
                float(item["customs_total"]),
                float(item["consumption_tax_total"]),
                float(item["amazon_price"]),
                float(item["rakuten_price"]),
                float(item["shopify_price"]),
                float(item["yahoo_price"]),
                float(item["amazon_fee_rate"]),
                float(item["rakuten_fee_rate"]),
                float(item["shopify_fee_rate"]),
                float(item["yahoo_fee_rate"]),
                float(item["target_profit_rate"]),
                "",
            ]
        )
    style_header(ws)
    style_input_cells(ws, 2, len(products) + 1, 1, len(MASTER_HEADERS))
    for row in range(2, len(products) + 2):
        for col in [5, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
            ws.cell(row=row, column=col).number_format = '¥#,##0'
        for col in [18, 19, 20, 21, 22]:
            ws.cell(row=row, column=col).number_format = "0.0%"
    ws.freeze_panes = "A2"
    autosize(ws)


def add_calc_sheet(wb: Workbook, count: int) -> None:
    ws = wb.create_sheet("利益計算")
    ws.append(CALC_HEADERS)
    style_header(ws)

    for row in range(2, count + 2):
        master_row = row
        ws.cell(row=row, column=1, value=f"='商品マスター'!A{master_row}")
        ws.cell(row=row, column=2, value=f"='商品マスター'!B{master_row}")
        ws.cell(row=row, column=3, value=f"='商品マスター'!C{master_row}")
        ws.cell(row=row, column=4, value=f"='商品マスター'!D{master_row}")
        ws.cell(row=row, column=5, value=f"='商品マスター'!E{master_row}*設定!$B$2")
        ws.cell(row=row, column=6, value=f"='商品マスター'!G{master_row}/'商品マスター'!F{master_row}")
        ws.cell(row=row, column=7, value=f"='商品マスター'!H{master_row}/'商品マスター'!F{master_row}")
        ws.cell(row=row, column=8, value=f"='商品マスター'!I{master_row}/'商品マスター'!F{master_row}")
        ws.cell(row=row, column=9, value=f"='商品マスター'!J{master_row}")
        ws.cell(row=row, column=10, value=f"='商品マスター'!K{master_row}")
        ws.cell(row=row, column=11, value=f"='商品マスター'!L{master_row}/'商品マスター'!F{master_row}")
        ws.cell(row=row, column=12, value=f"='商品マスター'!M{master_row}/'商品マスター'!F{master_row}")
        ws.cell(row=row, column=13, value=f"=SUM(E{row}:L{row})")
        ws.cell(row=row, column=14, value=f"='商品マスター'!N{master_row}*(1-'商品マスター'!R{master_row})-M{row}")
        ws.cell(row=row, column=15, value=f"=IF('商品マスター'!N{master_row}=0,0,N{row}/'商品マスター'!N{master_row})")
        ws.cell(row=row, column=16, value=f"='商品マスター'!O{master_row}*(1-'商品マスター'!S{master_row})-M{row}")
        ws.cell(row=row, column=17, value=f"=IF('商品マスター'!O{master_row}=0,0,P{row}/'商品マスター'!O{master_row})")
        ws.cell(row=row, column=18, value=f"='商品マスター'!P{master_row}*(1-'商品マスター'!T{master_row})-M{row}")
        ws.cell(row=row, column=19, value=f"=IF('商品マスター'!P{master_row}=0,0,R{row}/'商品マスター'!P{master_row})")
        ws.cell(row=row, column=20, value=f"='商品マスター'!Q{master_row}*(1-'商品マスター'!U{master_row})-M{row}")
        ws.cell(row=row, column=21, value=f"=IF('商品マスター'!Q{master_row}=0,0,T{row}/'商品マスター'!Q{master_row})")
        ws.cell(row=row, column=22, value=f"=IF(1-'商品マスター'!V{master_row}-'商品マスター'!R{master_row}=0,0,M{row}/(1-'商品マスター'!V{master_row}-'商品マスター'!R{master_row}))")
        ws.cell(row=row, column=23, value=f'=IF(MIN(O{row},Q{row},S{row},U{row})<0,"要確認",IF(MAX(O{row},Q{row},S{row},U{row})<\'商品マスター\'!V{master_row},"要改善","OK"))')

    for row in range(2, count + 2):
        for col in [5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 22]:
            ws.cell(row=row, column=col).number_format = '¥#,##0'
        for col in [15, 17, 19, 21]:
            ws.cell(row=row, column=col).number_format = "0.0%"
    ws.freeze_panes = "A2"
    autosize(ws)


def add_summary_sheet(wb: Workbook, count: int) -> None:
    ws = wb.create_sheet("サマリー")
    ws.append(["項目", "値"])
    rows = [
        ("商品数", f"=COUNTA('商品マスター'!A2:A{count+1})"),
        ("平均1個あたり原価", f"=AVERAGE('利益計算'!M2:M{count+1})"),
        ("Amazon利益合計", f"=SUM('利益計算'!N2:N{count+1})"),
        ("楽天利益合計", f"=SUM('利益計算'!P2:P{count+1})"),
        ("Shopify利益合計", f"=SUM('利益計算'!R2:R{count+1})"),
        ("Yahoo利益合計", f"=SUM('利益計算'!T2:T{count+1})"),
        ("要確認商品数", f'=COUNTIF(\'利益計算\'!W2:W{count+1},"要確認")'),
        ("要改善商品数", f'=COUNTIF(\'利益計算\'!W2:W{count+1},"要改善")'),
    ]
    for item in rows:
        ws.append(item)
    style_header(ws)
    for row in range(3, 8):
        ws.cell(row=row, column=2).number_format = '¥#,##0'
    autosize(ws)


def add_guide_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet("使い方")
    rows = [
        ["目的", "中国工場の元価格、仕入れ数量、送料、検品料、代行手数料、関税、消費税、販売価格から利益を計算します。"],
        ["黄色セル", "手入力・変更する項目です。商品が増えた場合は商品マスターに行を追加します。"],
        ["設定", "為替レートは設定シートで変更できます。初期値は1元=25円です。"],
        ["モール別計算", "Amazon、楽天、Shopify、Yahooの販売価格と手数料率を分けて利益を計算します。"],
        ["必要販売価格", "希望利益率を満たすために必要な販売価格の目安です。"],
        ["未確認", "不明な項目は商品マスターの未確認メモに残して管理できます。"],
        ["Google Sheets化", "同じ列構成と数式をGoogleスプレッドシートへ移植できます。"],
    ]
    for row in rows:
        ws.append(row)
    autosize(ws)


def build_workbook(products: list[dict[str, str]]) -> Workbook:
    wb = Workbook()
    add_settings_sheet(wb)
    add_master_sheet(wb, products)
    add_calc_sheet(wb, len(products))
    add_summary_sheet(wb, len(products))
    add_guide_sheet(wb)
    return wb


def main() -> None:
    OUTPUT_DIR.mkdir(exist_ok=True)
    products = read_products(INPUT_CSV)
    wb = build_workbook(products)
    wb.save(OUTPUT_XLSX)

    REPORT_TXT.write_text(
        "\n".join(
            [
                "EC原価・利益計算表 作成レポート",
                "====================================",
                f"入力CSV: {INPUT_CSV.relative_to(BASE_DIR)}",
                f"商品数: {len(products)}",
                "為替レート: 1元 = 25円（設定シートで変更可能）",
                "対応チャネル: Amazon / 楽天 / Shopify / Yahoo",
                f"出力Excel: {OUTPUT_XLSX.relative_to(BASE_DIR)}",
                "",
            ]
        ),
        encoding="utf-8",
    )


if __name__ == "__main__":
    main()
