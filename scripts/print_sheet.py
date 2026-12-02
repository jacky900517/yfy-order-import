"""把解析好的訂貨單寫成一份「整理版」Excel，給現場列印紙本用。

版面照使用者以前自己整理的樣子（115Y11M5W 的整理檔）：一個工作表，每個出貨日一段——
黃底的大標題（「11/30 週一到貨三貴」）→ 一般的表（品項｜單品規格｜#57｜#51｜合計）→「百寶」→ 百寶的表 →（有的話）「裸菜」。
和使用者手動整理的不同處：每個出貨日自動換頁（一天一張，A4 橫式）、表格有框線、每個太陽日都有小計、
百寶的太陽日欄位和上面一般的表對齊（那一天沒有百寶的太陽日是空白欄）。

數量全部來自 parse_yfy_order.py 核對過的解析結果，寫的是數字不是公式（沒有 Excel 的電腦、手機預覽也看得到）。
這份檔案只給人看與列印：系統不讀它，解析程式也不接受它當輸入（會說「這看起來是整理過的檔案」）。
"""
from __future__ import annotations

from pathlib import Path

POINT_GENERAL, POINT_BAIBAO, POINT_LOOSE = "yfy:greenSafe", "yfy:greenSafeBaibao", "yfy:loose"

FONT_NAME = "Microsoft JhengHei"
TITLE_SIZE, SECTION_SIZE, CELL_SIZE = 36, 24, 15
TITLE_HEIGHT, SECTION_HEIGHT, ROW_HEIGHT = 48, 34, 22
NAME_WIDTH, SPEC_WIDTH, NUMBER_WIDTH = 22, 15, 12
# A4 橫式、邊界上下 0.4 吋、左右 0.5 吋時，一頁可以印的高度與寬度（點），各留一點餘裕。
# 整份用同一個縮放比例：最長的那一天剛好一頁；內容少時放大（字大一點，紙本好讀），最多放大到 MAX_SCALE。
PAGE_HEIGHT_POINTS, PAGE_WIDTH_POINTS = 510, 730
POINTS_PER_WIDTH_UNIT = 5.7  # 欄寬單位換成點的估計值（各電腦的預設字型略有不同，所以寬度另外留餘裕）
MIN_SCALE, MAX_SCALE = 50, 140


def day_tables(day: dict, display_name=str) -> dict:
    """一個出貨日 → {"codes": [太陽日代號], "general": [列], "baibao": [列], "loose": [列]}。
    列 = {"name", "spec", "bySlot": {第幾個太陽日: 數量}, "total"}；順序照訂貨單上第一次出現的順序。
    display_name：對方的品名 → 紙本上的品名（解析程式傳入去掉「有機」與結尾括號的那個函式，和使用者整理的寫法相同）。"""
    tables = {"codes": [entry["code"] for entry in day["solarDays"]], "general": [], "baibao": [], "loose": []}
    keys = {POINT_GENERAL: "general", POINT_BAIBAO: "baibao", POINT_LOOSE: "loose"}
    index = {}
    for line in day["lines"]:
        table = keys[line["point"]]
        key = (table, line["itemId"], line["variant"])
        row = index.get(key)
        if row is None:
            row = index[key] = {"name": display_name(line["name"]) or line["name"], "spec": line.get("spec") or "", "bySlot": {}, "total": 0}
            tables[table].append(row)
        row["bySlot"][line["slot"]] = row["bySlot"].get(line["slot"], 0) + line["quantity"]
        row["total"] += line["quantity"]
    return tables


def build_workbook(result: dict, display_name=str):
    """解析結果（parse_grid 的回傳值，ok 才呼叫）→ openpyxl 的 Workbook。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.pagebreak import Break

    book = Workbook()
    sheet = book.active
    sheet.title = "永豐餘訂單"
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")
    cell_font = Font(name=FONT_NAME, size=CELL_SIZE)
    bold_font = Font(name=FONT_NAME, size=CELL_SIZE, bold=True)
    yellow = PatternFill("solid", fgColor="FFFF00")
    grey = PatternFill("solid", fgColor="EDEDED")

    max_codes = max([len(day["solarDays"]) for day in result["days"]] + [1])
    last_column = 2 + max_codes + 1  # 品項、規格、各太陽日、合計
    sheet.column_dimensions["A"].width = NAME_WIDTH
    sheet.column_dimensions["B"].width = SPEC_WIDTH
    for column in range(3, last_column + 1):
        sheet.column_dimensions[get_column_letter(column)].width = NUMBER_WIDTH

    row = 0
    day_heights = []

    def put(column, value, font=cell_font, alignment=center, fill=None, boxed=True):
        target = sheet.cell(row=row, column=column, value=value)
        target.font, target.alignment = font, alignment
        if boxed:
            target.border = border
        if fill:
            target.fill = fill
        return target

    def banner(text, size, height, fill=None, width=last_column):
        nonlocal row
        row += 1
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=width)
        put(1, text, font=Font(name=FONT_NAME, size=size, bold=True), alignment=left, fill=fill, boxed=False)
        sheet.row_dimensions[row].height = height
        return height

    def table(rows, codes, spec_label, total_label):
        """品項｜規格｜各太陽日｜合計；最後一列是各太陽日的小計與總數。回傳這張表的高度。"""
        nonlocal row
        total_column = 2 + len(codes) + 1
        row += 1
        for column, label in enumerate(["品項", spec_label, *codes, "合計"], start=1):
            put(column, label, font=bold_font, fill=grey)
        for entry in rows:
            row += 1
            put(1, entry["name"], alignment=left)
            put(2, entry["spec"])
            for offset in range(len(codes)):
                put(3 + offset, entry["bySlot"].get(offset + 1) or None)
            put(total_column, entry["total"])
        row += 1
        put(1, total_label, font=bold_font, alignment=left)
        put(2, None)
        for offset in range(len(codes)):
            put(3 + offset, sum(entry["bySlot"].get(offset + 1, 0) for entry in rows) or None, font=bold_font)
        put(total_column, sum(entry["total"] for entry in rows), font=bold_font)
        for index in range(row - len(rows) - 1, row + 1):
            sheet.row_dimensions[index].height = ROW_HEIGHT
        return ROW_HEIGHT * (len(rows) + 2)

    for day_index, day in enumerate(result["days"]):
        tables = day_tables(day, display_name)
        codes = tables["codes"]
        width = 2 + len(codes) + 1
        if day_index:
            sheet.row_breaks.append(Break(id=row))  # 每個出貨日從新的一頁開始
        height = banner(day["label"], TITLE_SIZE, TITLE_HEIGHT, fill=yellow, width=width)
        if tables["general"]:
            height += table(tables["general"], codes, "單品規格", "零售總數")
        if tables["baibao"]:
            height += banner("百寶", SECTION_SIZE, SECTION_HEIGHT, width=width)
            height += table(tables["baibao"], codes, "規格", "百寶總數")
        if tables["loose"]:
            height += banner("裸菜", SECTION_SIZE, SECTION_HEIGHT, width=width)
            row += 1
            for column, label in enumerate(["品項", "數量", "單位"], start=1):
                put(column, label, font=bold_font, fill=grey)
            for entry in tables["loose"]:
                row += 1
                put(1, entry["name"], alignment=left)
                put(2, entry["total"])
                put(3, "公斤")
            row += 1
            put(1, "總計", font=bold_font, alignment=left)
            put(2, sum(entry["total"] for entry in tables["loose"]), font=bold_font)
            put(3, "公斤", font=bold_font)
            for index in range(row - len(tables["loose"]) - 1, row + 1):
                sheet.row_dimensions[index].height = ROW_HEIGHT
            height += ROW_HEIGHT * (len(tables["loose"]) + 2)
        if not (tables["general"] or tables["baibao"] or tables["loose"]):
            row += 1
            put(1, "沒有訂單", alignment=left, boxed=False)
            sheet.row_dimensions[row].height = ROW_HEIGHT
            height += ROW_HEIGHT
        day_heights.append(height)

    # 列印：A4 橫式、一個出貨日一頁。
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    table_width = (NAME_WIDTH + SPEC_WIDTH + NUMBER_WIDTH * (max_codes + 1)) * POINTS_PER_WIDTH_UNIT
    fit = min(PAGE_HEIGHT_POINTS / max(day_heights or [1]), PAGE_WIDTH_POINTS * 0.9 / table_width)
    sheet.page_setup.scale = max(MIN_SCALE, min(MAX_SCALE, int(fit * 100)))
    sheet.page_margins.left = sheet.page_margins.right = 0.5
    sheet.page_margins.top = sheet.page_margins.bottom = 0.4
    sheet.print_options.horizontalCentered = True
    sheet.print_area = f"A1:{get_column_letter(last_column)}{max(row, 1)}"
    return book


def write_print_sheet(result: dict, path: Path, display_name=str) -> Path:
    path = Path(path)
    build_workbook(result, display_name).save(path)
    return path
