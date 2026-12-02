#!/usr/bin/env python3
"""把永豐餘給的每週訂貨單（Excel）轉成訂單頁可以匯入的檔案。

用法（需要 Python 3.9 以上與 openpyxl；Windows 用 python 或 py -3，macOS 用 python3）：
    python scripts/parse_yfy_order.py <訂貨單.xlsx> [--out 匯入檔.json] [--print-out 整理版.xlsx]

做的事：
1. 靠關鍵字找位置，不靠固定的列號欄號：出貨日（「11/30 週一到貨…」）、太陽日（「…編號#57」）、
   品項表頭（「品項」「合計」「項目代碼」）、「百寶」（欄名含 #57）、「裸菜」（品項／數量／單位）。
2. 每個太陽日只取「合計」，並和各門市欄位的加總、每個出貨日的「零售總數」「百寶總數」「總計」互相核對。
3. 品項用對方的項目代碼對應到我們的品項（references/item-map.json）；沒有代碼的（百寶、裸菜）用對照表裡確認過的品名。
   對不到的品項不猜，列在 unresolved，由使用者確認後加進對照表再跑一次。
4. 全部對得上才寫出匯入檔；有問題（problems）或有對不到的品項（unresolved）就不寫，離開碼 2。
5. 寫出匯入檔時，同時寫一份整理版 Excel（scripts/print_sheet.py）給現場列印紙本；它只給人看，系統不讀它。

輸出的匯入檔格式見 references/import-format.md。這支程式只讀 Excel、不連資料庫、不改系統裡的任何資料。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from datetime import date, timedelta
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parents[1]
ITEM_MAP_PATH = SKILL_DIR / "references" / "item-map.json"

IMPORT_FORMAT = "sheden-channel-orders-import"
IMPORT_VERSION = 1
# 匯入檔用送貨點的 column_source 指定送貨點（各環境的 point_id 不同）。
POINT_GENERAL, POINT_BAIBAO, POINT_LOOSE = "yfy:greenSafe", "yfy:greenSafeBaibao", "yfy:loose"
POINT_LABELS = {POINT_GENERAL: "一般", POINT_BAIBAO: "百寶", POINT_LOOSE: "裸菜"}
MAX_SOLAR_SLOTS = 4  # 和系統（ShedenOrganic 的 scripts/channel_orders.py）的 MAX_SOLAR_SLOTS 相同
WEEKDAYS = "一二三四五六日"  # 週一 = 0

DAY_PATTERN = re.compile(r"(\d{1,2})\s*/\s*(\d{1,2}).*?(?:週|周|星期|禮拜)\s*([一二三四五六日天]).*到貨")
SOLAR_PATTERN = re.compile(r"編號\s*[#＃]\s*(\d+)")
CODE_IN_HEADER = re.compile(r"[#＃]\s*(\d+)")
# 整理過的檔案，品項表頭有只寫代號的欄（「#57」）；原始檔同一列右邊的小表標題是「小碼#57」，不算。
BARE_CODE_HEADER = re.compile(r"[#＃]\s*\d+")
ROC_YEAR_IN_NAME = re.compile(r"(\d{2,3})\s*Y")


# ---- 小工具 ----

def text(value) -> str:
    """儲存格 → 去掉頭尾空白的文字；全形英數轉半形。數字 0 與空白都當成沒有文字。"""
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        return ""
    return unicodedata.normalize("NFKC", str(value)).strip()


def number(value):
    """儲存格 → 數字；不是數字回傳 None。"""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).strip())
    except ValueError:
        return None


def tidy(value: float):
    return int(value) if float(value).is_integer() else round(float(value), 3)


def normalize_name(name: str) -> str:
    """對方的品名 → 比對用的名稱：去掉「有機」與結尾括號（例如「(零售)」）。"""
    name = unicodedata.normalize("NFKC", str(name or "")).strip()
    name = re.sub(r"\s+", "", name)
    name = re.sub(r"\([^()]*\)$", "", name)
    name = re.sub(r"^有機", "", name)
    return name


def load_item_map(path: Path = ITEM_MAP_PATH) -> dict:
    """對照表 → {"codes": {代碼: (品項, 細分)}, "names": {比對用品名: (品項, 細分)}, "labels": {(品項, 細分): 給人看的名稱}}。
    細分 0 = 沒有細分；永豐餘把我們的一個品項分成好幾種時（羽衣 → 捲葉、恐龍葉），各種列在那個品項的 variants 裡。"""
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    codes, names, labels = {}, {}, {}

    def register(target, label, entry):
        labels[target] = label
        for code in entry.get("codes") or []:
            codes[str(code).strip().upper()] = target
        for name in entry.get("customerNames") or []:
            names[normalize_name(name)] = target

    for entry in data["items"]:
        item_id = int(entry["itemId"])
        our_name = entry.get("ourName") or str(item_id)
        register((item_id, 0), our_name, entry)
        for variant in entry.get("variants") or []:
            register((item_id, int(variant["variant"])), f"{our_name}（{variant['name']}）", variant)
    return {"codes": codes, "names": names, "labels": labels}


def load_grid(path: Path) -> tuple[list[list], list[str]]:
    """讀第一個有「到貨」字樣的工作表，回傳 (每列的儲存格值, 讀檔時發現的問題)。"""
    import openpyxl

    values_book = openpyxl.load_workbook(path, data_only=True)
    formula_book = openpyxl.load_workbook(path)
    problems = []

    def has_delivery(sheet):
        return any(DAY_PATTERN.search(text(cell)) for row in sheet.iter_rows(values_only=True) for cell in row[:3])

    sheet = next((candidate for candidate in values_book.worksheets if has_delivery(candidate)), values_book.worksheets[0])
    formulas = formula_book[sheet.title]
    grid = [list(row) for row in sheet.iter_rows(values_only=True)]
    # 公式沒有計算結果（檔案沒用 Excel 存過）時，數量會整格是空的——這種檔不能用。
    uncalculated = 0
    for row_index, row in enumerate(formulas.iter_rows(values_only=True)):
        for column_index, cell in enumerate(row):
            if isinstance(cell, str) and cell.startswith("=") and grid[row_index][column_index] is None:
                uncalculated += 1
    if uncalculated:
        problems.append(f"有 {uncalculated} 格公式沒有計算結果：請用 Excel 開啟這個檔案、另存新檔後再試。")
    return grid, problems


def resolve_dates(days: list[dict], file_name: str, today: date) -> list[str]:
    """把「11/30 週一」補上年份。年份先看檔名的民國年（115Y → 2026），再挑星期對得上的那一年。回傳問題清單。"""
    problems = []
    match = ROC_YEAR_IN_NAME.search(file_name or "")
    base = int(match.group(1)) + 1911 if match else today.year
    candidates = [base, base + 1, base - 1]
    previous = None
    for day in days:
        resolved = None
        for year in candidates:
            try:
                candidate = date(year, day["month"], day["day"])
            except ValueError:
                continue
            if previous and candidate < previous:
                continue
            if candidate.weekday() == day["weekday"]:
                resolved = candidate
                break
        if not resolved:
            problems.append(f"「{day['label']}」的日期和星期對不上（檔名年份 {base}）：請確認出貨日。")
            day["date"] = ""
            continue
        day["date"] = resolved.isoformat()
        previous = resolved
        candidates = [resolved.year, resolved.year + 1]
    return problems


# ---- 解析 ----

def parse_grid(grid: list[list], item_map: dict, file_name: str = "", today: date | None = None) -> dict:
    """解析工作表內容；回傳 {ok, problems, warnings, unresolved, days, importFile}。"""
    today = today or date.today()
    problems: list[str] = []
    warnings: list[str] = []
    unresolved: dict[tuple, dict] = {}
    days: list[dict] = []
    day = None
    section = None
    header = None
    block = None  # 目前的太陽日區塊
    baibao_codes = side_table_codes(grid)

    def cell(row, index):
        return row[index] if index is not None and 0 <= index < len(row) else None

    def resolve(raw_name: str, code: str, point: str, where: str):
        code = text(code).upper()
        if code and code in item_map["codes"]:
            return item_map["codes"][code]
        name = normalize_name(raw_name)
        if not code and name in item_map["names"]:
            return item_map["names"][name]
        key = (code, name)
        entry = unresolved.setdefault(key, {
            "code": code, "name": raw_name, "normalizedName": name, "where": [],
            "nameMatch": item_map["names"].get(name),
        })
        entry["where"].append(f"{where}（{POINT_LABELS[point]}）")
        return None

    def add_order(point: str, slot: int, raw_name: str, code: str, quantity: float, row_number: int, spec=""):
        where = f"{day['label']} 第 {row_number} 列"
        target = resolve(raw_name, code, point, where)  # (品項, 細分)；對不到是 None
        day["lines"].append({
            "point": point, "slot": slot, "itemId": target[0] if target else None, "variant": target[1] if target else 0,
            "quantity": tidy(quantity), "name": raw_name, "code": text(code).upper(), "row": row_number,
            "spec": text(spec),  # 單品規格：只給整理版 Excel（列印用）顯示，不進匯入檔
        })

    for row_index, row in enumerate(grid):
        row_number = row_index + 1
        first = text(cell(row, 0))
        if not first:
            continue
        match = DAY_PATTERN.search(first)
        if match:
            weekday_text = "日" if match.group(3) == "天" else match.group(3)
            day = {
                "label": first, "month": int(match.group(1)), "day": int(match.group(2)),
                "weekday": WEEKDAYS.index(weekday_text), "date": "", "solarDays": [], "lines": [],
                "sheetTotals": {}, "row": row_number,
            }
            days.append(day)
            section, header, block = "retail", None, None
            continue
        if day is None:
            continue
        joined = " ".join(text(value) for value in row[:6] if text(value))
        solar = SOLAR_PATTERN.search(joined)
        if solar:
            code = f"#{solar.group(1)}"
            if any(existing["code"] == code for existing in day["solarDays"]):
                problems.append(f"{day['label']}：太陽日 {code} 出現兩次（第 {row_number} 列）。")
            block = {"slot": len(day["solarDays"]) + 1, "code": code, "note": first}
            day["solarDays"].append(block)
            section, header = "retail", None
            continue
        if first == "百寶":
            section, header, block = "baibao", None, None
            continue
        if first == "裸菜":
            section, header, block = "loose", None, None
            continue
        if first == "品項":
            header = {text(value): index for index, value in enumerate(row) if text(value)}
            header["__row"] = row_number
            continue
        if first.startswith("零售總數") or first.startswith("百寶總數") or first == "總計":
            key = {"零": POINT_GENERAL, "百": POINT_BAIBAO, "總": POINT_LOOSE}[first[0]]
            total = next((number(value) for value in row[1:] if number(value) is not None), None)
            if total is not None:
                day["sheetTotals"][key] = tidy(total)
            continue
        if first.startswith("印標"):
            continue

        if section == "retail":
            # 整理過的檔案（使用者自己把各太陽日併成「#57｜#51｜小計」幾欄）不是對方的原始格式：不解析，請使用者給原始檔。
            edited = [name for name in (header or {}) if BARE_CODE_HEADER.fullmatch(name)]
            if header is not None and edited:
                day["edited"] = True
                if header.get("__reported") is None:
                    where = f"{day['label']} {block['code']}" if block else day["label"]
                    problems.append(f"{where}：品項表頭（第 {header['__row']} 列）是「{'、'.join(edited)}」，不是各門市與「合計」——"
                                    "這看起來是整理過的檔案，請改用對方給的原始檔。")
                    header["__reported"] = True
                continue
            if block is None or header is None:
                if any(number(value) for value in row[1:]):
                    problems.append(f"{day['label']} 第 {row_number} 列「{first}」有數量，但前面找不到太陽日編號或品項表頭。")
                continue
            total_column = header.get("合計")
            if total_column is None:
                if header.get("__reported") is None:
                    problems.append(f"{day['label']} {block['code']}：品項表頭（第 {header['__row']} 列）找不到「合計」欄，格式可能改了。")
                    header["__reported"] = True
                continue
            first_store = 1 + max(index for name, index in header.items()
                                  if name in ("品項", "來源", "項目代碼", "單品規格", "Barcode") and isinstance(index, int) and index < total_column)
            stores = [number(value) for value in row[first_store:total_column]]
            store_sum = sum(value for value in stores if value)
            total = number(cell(row, total_column))
            if total is None and not store_sum:
                continue  # 沒有數量的列（備註、空白品項）
            if total is None:
                warnings.append(f"{day['label']} {block['code']}「{first}」沒有合計，改用各門市加總 {tidy(store_sum)}。")
                total = store_sum
            elif store_sum and abs(total - store_sum) > 1e-6:
                problems.append(f"{day['label']} {block['code']}「{first}」合計 {tidy(total)} 和各門市加總 {tidy(store_sum)} 不一樣（第 {row_number} 列）。")
            if total > 0:
                add_order(POINT_GENERAL, block["slot"], first, cell(row, header.get("項目代碼")), total, row_number,
                          spec=cell(row, header.get("單品規格")))
        elif section == "baibao":
            if header is None or day.get("edited"):
                continue  # 整理過的出貨日已經請使用者改給原始檔，不再逐列報百寶的問題
            code_columns = [(index, f"#{CODE_IN_HEADER.search(name).group(1)}")
                            for name, index in header.items() if not name.startswith("__") and CODE_IN_HEADER.search(name)]
            if not code_columns:
                problems.append(f"{day['label']}：百寶的表頭（第 {header['__row']} 列）找不到太陽日編號，格式可能改了。")
                header = None
                continue
            slots = {entry["code"]: entry["slot"] for entry in day["solarDays"]}
            for index, code in code_columns:
                quantity = number(cell(row, index))
                if not quantity:
                    continue
                if code not in slots:
                    problems.append(f"{day['label']}：百寶的太陽日 {code} 不在這一天的太陽日（{'、'.join(slots) or '沒有'}）裡。")
                    continue
                add_order(POINT_BAIBAO, slots[code], first, baibao_codes.get(normalize_name(first), ""), quantity, row_number,
                          spec=cell(row, header.get("規格")))
        elif section == "loose":
            if header is None:
                continue
            quantity = number(cell(row, header.get("數量")))
            if not quantity:
                continue
            unit = text(cell(row, header.get("單位"))).upper()
            if unit not in ("KG", "公斤"):
                problems.append(f"{day['label']}：裸菜「{first}」的單位是「{unit or '空白'}」，不是公斤（第 {row_number} 列）。")
                continue
            add_order(POINT_LOOSE, 1, first, "", quantity, row_number)

    if not days:
        problems.append("找不到出貨日（像「11/30 週一到貨」這樣的一行）：格式可能改了，或這不是永豐餘的訂貨單。")
    problems.extend(resolve_dates(days, file_name, today))

    # 核對：每個出貨日各自的總數、太陽日數量、同一格重複。
    for day in days:
        if len(day["solarDays"]) > MAX_SOLAR_SLOTS:
            problems.append(f"{day['label']} 有 {len(day['solarDays'])} 個太陽日，系統一個出貨日最多 {MAX_SOLAR_SLOTS} 個。")
        if day.get("edited"):
            continue  # 整理過的出貨日不核對總數（已經請使用者改給原始檔）
        if not day["lines"]:
            warnings.append(f"{day['label']} 沒有任何訂單。")
        for point, label in POINT_LABELS.items():
            parsed = tidy(sum(line["quantity"] for line in day["lines"] if line["point"] == point))
            sheet = day["sheetTotals"].get(point)
            if sheet is None:
                if parsed:
                    warnings.append(f"{day['label']}：{label}沒有總數可以核對（解析出 {parsed}）。")
            elif abs(parsed - sheet) > 1e-6:
                problems.append(f"{day['label']}：{label}解析出 {parsed}，但表上的總數是 {sheet}。")
        merged = {}
        for line in day["lines"]:
            key = (line["point"], line["slot"], (line["itemId"], line["variant"]) if line["itemId"] is not None else line["name"])
            if key in merged:
                merged[key]["quantity"] = tidy(merged[key]["quantity"] + line["quantity"])
                warnings.append(f"{day['label']}：「{line['name']}」在同一個太陽日出現兩次，數量已加總為 {merged[key]['quantity']}。")
            else:
                merged[key] = dict(line)
        day["lines"] = list(merged.values())

    dates = [day["date"] for day in days if day["date"]]
    week_start = ""
    if dates:
        first_day = date.fromisoformat(min(dates))
        monday = first_day - timedelta(days=first_day.weekday())
        week_start = monday.isoformat()
        if date.fromisoformat(max(dates)) > monday + timedelta(days=6):
            problems.append(f"出貨日跨了不只一週（{min(dates)}～{max(dates)}）：訂單頁一次匯入一週，請確認。")

    problems = list(dict.fromkeys(problems))  # 同一句話只說一次
    unresolved_list = sorted(unresolved.values(), key=lambda entry: (entry["normalizedName"], entry["code"]))
    ok = not problems and not unresolved_list and bool(days)
    result = {
        "ok": ok, "problems": problems, "warnings": warnings, "unresolved": unresolved_list,
        "weekStart": week_start, "days": days, "importFile": None,
    }
    if ok:
        result["importFile"] = {
            "format": IMPORT_FORMAT,
            "version": IMPORT_VERSION,
            "channel": "永豐餘",
            "sourceFile": file_name,
            "weekStart": week_start,
            "days": [
                {
                    "date": day["date"],
                    "label": day["label"],
                    "solarDays": [{"slot": entry["slot"], "code": entry["code"]} for entry in day["solarDays"]],
                    "orders": [
                        {"point": line["point"], "slot": line["slot"], "itemId": line["itemId"],
                         **({"variant": line["variant"]} if line["variant"] else {}),
                         "quantity": line["quantity"], "name": line["name"], "code": line["code"]}
                        for line in day["lines"]
                    ],
                    "totals": {POINT_LABELS[point]: tidy(sum(line["quantity"] for line in day["lines"] if line["point"] == point))
                               for point in POINT_LABELS},
                }
                for day in days
            ],
        }
    return result


def side_table_codes(grid: list[list]) -> dict:
    """百寶的項目代碼：主要的百寶表沒有代碼欄，代碼在右邊「小碼#NN」的小表（品項／來源／項目代碼／…）。
    回傳 {比對用品名: 代碼}；找不到小表就是空的（那就用品名對照）。"""
    codes = {}
    for row_index, row in enumerate(grid):
        for column_index, value in enumerate(row):
            if column_index < 5 or text(value) != "品項":
                continue
            code_column = next((index for index in range(column_index + 1, min(column_index + 5, len(row)))
                                if text(row[index]) == "項目代碼"), None)
            if code_column is None:
                continue
            for below in grid[row_index + 1:]:
                name = text(below[column_index]) if column_index < len(below) else ""
                code = text(below[code_column]) if code_column < len(below) else ""
                if not name or not code or name == "品項":
                    break
                codes.setdefault(normalize_name(name), code.upper())
    return codes


# ---- 給人看的核對表 ----

def summary_markdown(result: dict, item_map: dict) -> str:
    lines = []
    label = lambda line: item_map["labels"].get((line["itemId"], line["variant"]), "？") if line["itemId"] is not None else "（對不到）"
    for day in result["days"]:
        lines.append(f"### {day['label']}（{day['date'] or '日期不明'}）")
        codes = [entry["code"] for entry in day["solarDays"]]
        for point, point_label in ((POINT_GENERAL, "一般"), (POINT_BAIBAO, "百寶")):
            rows = {}
            for line in day["lines"]:
                if line["point"] == point:
                    rows.setdefault((line["name"], label(line)), {})[line["slot"]] = line["quantity"]
            if not rows:
                continue
            lines.append("")
            lines.append(f"| {point_label}：對方品名 | 我們的品項 | " + " | ".join(codes) + " | 合計 |")
            lines.append("|---|---|" + "---:|" * (len(codes) + 1))
            totals = [0] * len(codes)
            for (name, ours), by_slot in rows.items():
                cells = []
                for index in range(len(codes)):
                    quantity = by_slot.get(index + 1)
                    totals[index] += quantity or 0
                    cells.append(str(quantity) if quantity else "")
                lines.append(f"| {name} | {ours} | " + " | ".join(cells) + f" | {tidy(sum(by_slot.values()))} |")
            sheet = day["sheetTotals"].get(point)
            lines.append(f"| 小計 | | " + " | ".join(str(tidy(total)) for total in totals)
                         + f" | {tidy(sum(totals))}（表上 {sheet if sheet is not None else '沒寫'}） |")
        loose = [line for line in day["lines"] if line["point"] == POINT_LOOSE]
        if loose:
            lines.append("")
            lines.append("| 裸菜：對方品名 | 我們的品項 | 公斤 |")
            lines.append("|---|---|---:|")
            for line in loose:
                lines.append(f"| {line['name']} | {label(line)} | {line['quantity']} |")
        lines.append("")
    for title, entries in (("需要處理的問題", result["problems"]), ("提醒", result["warnings"])):
        if entries:
            lines.append(f"**{title}**")
            lines.extend(f"- {entry}" for entry in entries)
            lines.append("")
    if result["unresolved"]:
        lines.append("**對不到的品項（要先問使用者，確認後加進 references/item-map.json）**")
        for entry in result["unresolved"]:
            hint = ""
            if entry["nameMatch"] is not None:
                hint = f"；品名和對照表的「{item_map['labels'].get(entry['nameMatch'])}」相同，但代碼是新的"
            lines.append(f"- 代碼 {entry['code'] or '（沒有）'}、品名「{entry['name']}」{hint}——出現在 {entry['where'][0]}")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="把永豐餘的訂貨單 Excel 轉成訂單頁的匯入檔")
    parser.add_argument("xlsx", help="永豐餘給的訂貨單（原始檔，不用先整理）")
    parser.add_argument("--out", help="匯入檔要存到哪裡；預設是原檔旁邊的「<檔名>.訂單匯入.json」")
    parser.add_argument("--print-out", help="整理版 Excel（列印用）要存到哪裡；預設是原檔旁邊的「<檔名>.整理.xlsx」")
    parser.add_argument("--item-map", default=str(ITEM_MAP_PATH), help="品項對照表（預設用 skill 裡的）")
    args = parser.parse_args(argv)
    # Windows 的主控台預設不是 UTF-8，品名裡的字可能印不出來：一律用 UTF-8 輸出。
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    source = Path(args.xlsx).expanduser()
    if not source.is_file():
        print(f"找不到檔案：{source}", file=sys.stderr)
        return 1
    item_map = load_item_map(Path(args.item_map))
    try:
        grid, load_problems = load_grid(source)
    except ModuleNotFoundError:
        print("這台電腦還沒安裝 openpyxl：請執行 python -m pip install --user -r requirements.txt（見 README.md 的「安裝」）。", file=sys.stderr)
        return 1
    result = parse_grid(grid, item_map, source.name)
    if load_problems:
        result["problems"] = load_problems + result["problems"]
        result["ok"] = False
        result["importFile"] = None
    print(summary_markdown(result, item_map))
    if not result["ok"]:
        print("沒有寫出匯入檔：請先處理上面的問題或對不到的品項。")
        return 2
    out = Path(args.out).expanduser() if args.out else source.with_name(f"{source.stem}.訂單匯入.json")
    out.write_text(json.dumps(result["importFile"], ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    print(f"匯入檔已寫到：{out}")
    # 整理版 Excel：給現場列印紙本用。寫不出來（例如檔案正被 Excel 開著）不影響匯入檔，只提醒。
    print_out = Path(args.print_out).expanduser() if args.print_out else source.with_name(f"{source.stem}.整理.xlsx")
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import print_sheet

        print_sheet.write_print_sheet(result, print_out, display_name=normalize_name)
        print(f"整理版 Excel（列印用）已寫到：{print_out}")
    except OSError as error:
        print(f"整理版 Excel 沒有寫出來（{error}）：如果這個檔案正用 Excel 開著，請關掉後再跑一次。匯入檔不受影響。")
    print(f"這一週：{result['weekStart']} 起。到永豐餘頁的「訂單」分頁按「匯入訂貨單」選這個檔案，檢查後保存。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
