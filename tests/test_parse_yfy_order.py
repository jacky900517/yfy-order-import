"""Run with: python -m unittest discover -s tests -p "test_*.py"（在 repo 根目錄；需要 openpyxl）。

保護永豐餘訂貨單的解析（scripts/parse_yfy_order.py）——解析錯了，訂單、出貨單與金額都跟著錯：
- 每個太陽日只取「合計」，一般、百寶、裸菜各自對到正確的出貨日與第幾個太陽日。
- 位置靠關鍵字找：多一欄門市、欄位往右移、多幾列空白，結果要一樣。
- 核對不能被跳過：合計≠各門市加總、解析結果≠表上的總數、日期和星期對不上，都不能寫出匯入檔。
- 對不到的品項（新的項目代碼、沒看過的品名）不猜，也不寫出匯入檔。
- 對照表本身沒有矛盾（一個代碼只對到一個品項或一種細分），經過讀 Excel 那一層結果也一樣。
- 整理版 Excel（列印紙本用，scripts/print_sheet.py）上的數量和匯入檔是同一份：每個太陽日的數量在對的欄、一個出貨日一頁；
  有問題不寫匯入檔時也不寫整理版；把整理版當成訂貨單再丟回來會被拒絕（不會被解析成另一份訂單）。
（對照表的品項／細分編號有沒有對到系統裡真的存在的品項，由系統匯入時檢查：編號不存在整份不匯入。）
"""
import importlib.util
import json
import tempfile
import unittest
from datetime import date
from pathlib import Path

SKILL = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("parse_yfy_order", SKILL / "scripts/parse_yfy_order.py")
parser = importlib.util.module_from_spec(spec)
spec.loader.exec_module(parser)

A_CAI, NAI_BAI, TIAN_CAI, CABBAGE, KALE = 27, 13, 23, 35, 32
# 對照表：代碼／品名 →（品項, 細分）。羽衣在永豐餘分成兩種（1 捲葉、2 恐龍葉）。
ITEM_MAP = {
    "codes": {"FAA0209TWBZ": (A_CAI, 0), "FAA0264TWBZ": (NAI_BAI, 0), "FAA0247TWBZ": (TIAN_CAI, 0), "FAA0162TWBZ": (NAI_BAI, 0),
              "FAA0385TWBZ": (KALE, 1), "FAA0383TWBZ": (KALE, 2)},
    "names": {"A菜": (A_CAI, 0), "奶油白菜": (NAI_BAI, 0), "菾菜": (TIAN_CAI, 0), "高麗菜": (CABBAGE, 0)},
    "labels": {(A_CAI, 0): "A菜", (NAI_BAI, 0): "奶白", (TIAN_CAI, 0): "山菠菜", (CABBAGE, 0): "高麗菜",
               (KALE, 1): "羽衣（捲葉羽衣甘藍）", (KALE, 2): "羽衣（恐龍葉羽衣甘藍）"},
}
TODAY = date(2026, 11, 27)
FILE_NAME = "御圃115Y11M5W.xlsx"


def retail_block(code, need_date, rows, stores=("東門", "延吉", "ACC"), shift=0):
    """一個太陽日區塊：rows 是 [(品名, 代碼, [各門市數量], 合計)]；shift 把門市與合計往右移（模擬對方多加欄位）。"""
    pad = [None] * shift
    lines = [
        [f"印標日期：{need_date}"],
        [f"零售需求日期：{need_date}，貼標左下角編號{code}"],
        ["品項", "來源", "項目代碼", "單品規格", "Barcode", *pad, *stores, "合計"],
    ]
    for name, item_code, quantities, total in rows:
        lines.append([name, "桃園御圃", item_code, "250克/1包", 2002111001202, *pad, *quantities, total])
    return lines


def sheet(friday_extra=None, monday_total=330, shift=0, blank_rows=0, a_cai_total=100, baibao_code="FAA0162TWBZ"):
    """一週的訂貨單（縮小版）：週一兩個太陽日＋百寶＋裸菜，週五一個太陽日。"""
    side = [None] * 20  # 右邊的小表放在很右邊
    grid = [["11/30 週一到貨三貴"]]
    grid += [[]] * blank_rows
    grid += retail_block("#57", "12/1(二)", [
        ("有機A菜(零售)", "FAA0209TWBZ", [60, 30, 10], a_cai_total),
        ("有機奶油白菜(零售)", "FAA0264TWBZ", [80, 40, 10], 130),
        ("備註：這一列沒有數量", None, [None, None, None], None),
    ], shift=shift)
    grid += [[]] * blank_rows
    grid += retail_block("#51", "12/2(三)", [("有機A菜(零售)", "FAA0209TWBZ", [50, 50, 0], 100)], shift=shift)
    grid += [
        ["零售總數", monday_total, None, "包"],
        ["百寶"],
        ["品項", "小碼#57", "小碼#51", "規格"],
        ["有機奶油白菜", 29, 22, "280克/1包"],
        [0, 0, 0, 0],
        ["百寶總數", 51, None, "包"],
        ["裸菜"],
        ["品項", "數量", "單位"],
        ["高麗菜", 40.5, "KG"],
        ["總計", 40.5, "KG"],
        ["12/04 週五到貨三貴"],
    ]
    grid += retail_block("#54", "12/5(六)", [("有機菾菜(零售)", "FAA0247TWBZ", [20, 10, 0], 30)] + (friday_extra or []), shift=shift)
    grid += [["零售總數", 30 + sum(row[3] for row in (friday_extra or [])), None, "包"]]
    # 百寶的項目代碼在右邊的小表：標題「小碼#57」和第一個太陽日的品項表頭在同一列，底下是小表的表頭與內容。
    top = 3 + blank_rows  # 第一個品項表頭那一列
    grid[top] = (grid[top] + [None] * 30)[:20] + ["小碼#57"]
    grid[top + 1] = (grid[top + 1] + [None] * 30)[:20] + ["品項", "來源", "項目代碼", "單品規格", "總計"]
    grid[top + 2] = (grid[top + 2] + [None] * 30)[:20] + ["有機奶油白菜", "桃園御圃", baibao_code, "280克/1包", 29]
    return grid


def orders_of(result):
    """{(出貨日, 送貨點, 太陽日組, 品項 或 (品項, 細分)): 數量}"""
    return {(day["date"], line["point"], line["slot"], (line["itemId"], line["variant"]) if line.get("variant") else line["itemId"]): line["quantity"]
            for day in result["importFile"]["days"] for line in day["orders"]}


class YfyOrderImportTest(unittest.TestCase):
    def parse(self, grid, item_map=ITEM_MAP, file_name=FILE_NAME):
        return parser.parse_grid(grid, item_map, file_name, TODAY)

    def test_each_solar_day_total_lands_on_the_right_day_point_and_slot(self):
        result = self.parse(sheet())
        self.assertEqual((result["ok"], result["problems"], result["unresolved"]), (True, [], []))
        expected = {
            ("2026-11-30", "yfy:greenSafe", 1, A_CAI): 100, ("2026-11-30", "yfy:greenSafe", 1, NAI_BAI): 130,
            ("2026-11-30", "yfy:greenSafe", 2, A_CAI): 100,
            ("2026-11-30", "yfy:greenSafeBaibao", 1, NAI_BAI): 29, ("2026-11-30", "yfy:greenSafeBaibao", 2, NAI_BAI): 22,
            ("2026-11-30", "yfy:loose", 1, CABBAGE): 40.5,
            ("2026-12-04", "yfy:greenSafe", 1, TIAN_CAI): 30,
        }
        self.assertEqual(orders_of(result), expected)
        file = result["importFile"]
        self.assertEqual((file["format"], file["version"], file["weekStart"]), ("sheden-channel-orders-import", 1, "2026-11-30"))
        self.assertEqual([day["solarDays"] for day in file["days"]],
                         [[{"slot": 1, "code": "#57"}, {"slot": 2, "code": "#51"}], [{"slot": 1, "code": "#54"}]])
        # 版面變動（多一欄、整塊往右移、多幾列空白）不影響結果。
        for variant in (sheet(shift=3), sheet(blank_rows=4), sheet(shift=1, blank_rows=2)):
            self.assertEqual(orders_of(self.parse(variant)), expected)
        # 核對表上要看得到每個太陽日的數量與表上的總數。
        summary = parser.summary_markdown(result, ITEM_MAP)
        self.assertIn("| 有機A菜(零售) | A菜 | 100 | 100 | 200 |", summary)
        self.assertIn("330（表上 330）", summary)

    def test_numbers_that_do_not_add_up_stop_the_import(self):
        for label, grid, pattern in (
            ("合計≠各門市加總", sheet(a_cai_total=90, monday_total=320), "合計 90 和各門市加總 100 不一樣"),
            ("解析結果≠零售總數", sheet(monday_total=999), "一般解析出 330，但表上的總數是 999"),
        ):
            result = self.parse(grid)
            self.assertEqual((result["ok"], result["importFile"]), (False, None), label)
            self.assertTrue(any(pattern in problem for problem in result["problems"]), (label, result["problems"]))
        # 日期和星期對不上（表上寫錯星期）：不能把訂單放到錯的日期。檔名年份差一年時，用星期找回正確的年份。
        wrong_weekday = sheet()
        wrong_weekday[0] = ["11/30 週二到貨三貴"]
        result = self.parse(wrong_weekday)
        self.assertFalse(result["ok"])
        self.assertTrue(any("日期和星期對不上" in problem for problem in result["problems"]))
        self.assertEqual(self.parse(sheet(), file_name="御圃114Y11M5W.xlsx")["weekStart"], "2026-11-30")
        # 百寶的太陽日不在這一天裡、找不到「合計」欄，也都要停下來。
        broken = sheet()
        index = next(i for i, row in enumerate(broken) if len(row) > 1 and row[0] == "品項" and row[1] == "小碼#57")
        broken[index] = ["品項", "小碼#99", "小碼#51", "規格"]
        self.assertTrue(any("#99 不在這一天的太陽日" in problem for problem in self.parse(broken)["problems"]))
        no_total = [[("總和" if cell == "合計" else cell) for cell in row] for row in sheet()]
        self.assertTrue(any("找不到「合計」欄" in problem for problem in self.parse(no_total)["problems"]))
        self.assertTrue(any("找不到出貨日" in problem for problem in self.parse([["隨便一張表"], ["品項", "合計"]])["problems"]))
        # 整理過的檔案（各太陽日已經併成 #57｜#51｜小計 幾欄）不是原始格式：一個區塊只說一次，請使用者給原始檔，不寫匯入檔。
        edited = [["11/30 週一到貨三貴"], ["品項", "單品規格", "#57", "#51", "合計"], ["A菜", "250克/1包", 100, 100, 200],
                  ["奶油白菜", "250克/1包", 130, None, 130], ["零售總數", 330, None, "包"]]
        result = self.parse(edited)
        self.assertEqual((result["ok"], result["importFile"]), (False, None))
        self.assertEqual(len([problem for problem in result["problems"] if "整理過的檔案" in problem]), 1)
        half = sheet()
        index = next(i for i, row in enumerate(half) if row and row[0] == "品項")
        half[index] = [("小計" if cell == "合計" else cell) for cell in half[index]] + ["#57", "#51"]
        self.assertEqual(len([problem for problem in self.parse(half)["problems"] if "整理過的檔案" in problem]), 1)

    def test_unknown_items_are_reported_not_guessed(self):
        # 新的項目代碼（即使品名認得）、沒看過的品名：都列出來問使用者，不寫匯入檔。
        result = self.parse(sheet(friday_extra=[
            ("有機A菜(零售)", "FAA9999TWBZ", [5, 5, 0], 10),
            ("有機小芥菜(零售)", "FAA0001TWBZ", [10, 10, 0], 20),
        ]))
        self.assertEqual((result["ok"], result["importFile"], result["problems"]), (False, None, []))
        self.assertEqual([(entry["code"], entry["normalizedName"], entry["nameMatch"]) for entry in result["unresolved"]],
                         [("FAA9999TWBZ", "A菜", (A_CAI, 0)), ("FAA0001TWBZ", "小芥菜", None)])
        self.assertIn("對不到的品項", parser.summary_markdown(result, ITEM_MAP))
        # 百寶的代碼來自右邊的小表：代碼是新的也一樣要問。
        baibao = self.parse(sheet(baibao_code="FAA7777TWBZ"))
        self.assertEqual([(entry["code"], entry["where"][0][-4:]) for entry in baibao["unresolved"]], [("FAA7777TWBZ", "（百寶）")])

    def test_an_item_the_customer_splits_into_kinds_keeps_each_kind_apart(self):
        # 我們只有「羽衣」，永豐餘分捲葉、恐龍葉：同一個太陽日兩種都訂，要各自一筆（不能加在一起），匯入檔帶細分編號。
        result = self.parse(sheet(friday_extra=[
            ("有機捲葉羽衣甘藍(零售)", "FAA0385TWBZ", [60, 40, 0], 100),
            ("有機恐龍葉羽衣甘藍(零售)", "FAA0383TWBZ", [50, 30, 0], 80),
        ]))
        self.assertEqual((result["ok"], result["problems"], result["warnings"]), (True, [], []))
        friday = {key[3]: quantity for key, quantity in orders_of(result).items() if key[0] == "2026-12-04"}
        self.assertEqual(friday, {TIAN_CAI: 30, (KALE, 1): 100, (KALE, 2): 80})
        self.assertIn("| 有機捲葉羽衣甘藍(零售) | 羽衣（捲葉羽衣甘藍） | 100 | 100 |", parser.summary_markdown(result, ITEM_MAP))
        # 沒有細分的品項，匯入檔不帶 variant 這一欄。
        lines = [line for day in result["importFile"]["days"] for line in day["orders"]]
        self.assertEqual(sorted(line.get("variant", 0) for line in lines if line["itemId"] == KALE), [1, 2])
        self.assertTrue(all("variant" not in line for line in lines if line["itemId"] != KALE))

    def test_the_item_map_is_consistent_and_reading_a_real_workbook_gives_the_same_result(self):
        item_map = parser.load_item_map()
        raw = json.loads((SKILL / "references/item-map.json").read_text(encoding="utf-8"))
        groups = [group for entry in raw["items"] for group in [entry, *entry.get("variants", [])]]
        codes = [code for group in groups for code in group["codes"]]
        self.assertEqual(len(codes), len(set(codes)))  # 一個代碼只能對到一個品項（或一種細分）
        names = [parser.normalize_name(name) for group in groups for name in group["customerNames"]]
        self.assertEqual(len(names), len(set(names)))  # 一個品名也是
        for entry in raw["items"]:
            self.assertIsInstance(entry["itemId"], int)
            variants = [variant["variant"] for variant in entry.get("variants", [])]
            self.assertTrue(all(isinstance(number, int) and number >= 1 for number in variants), entry)
            self.assertEqual(len(variants), len(set(variants)), entry)
        self.assertEqual(item_map["codes"]["FAA0209TWBZ"], (A_CAI, 0))
        self.assertEqual((item_map["codes"]["FAA0385TWBZ"], item_map["labels"][(KALE, 1)]), ((KALE, 1), "羽衣（捲葉羽衣甘藍）"))
        # 經過讀 Excel 的那一層：寫成 .xlsx 再讀回來，結果和直接解析一樣。
        import openpyxl
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / FILE_NAME
            book = openpyxl.Workbook()
            for row in sheet():
                book.active.append(row)
            book.save(path)
            grid, load_problems = parser.load_grid(path)
            self.assertEqual(load_problems, [])
            from_file = parser.parse_grid(grid, ITEM_MAP, FILE_NAME, TODAY)
            self.assertTrue(from_file["ok"], from_file["problems"])
            self.assertEqual(orders_of(from_file), orders_of(self.parse(sheet())))
            # 指令列：寫出匯入檔，離開碼 0；有對不到的品項時不寫檔，離開碼 2。
            out = Path(folder) / "import.json"
            map_path = Path(folder) / "map.json"
            map_path.write_text(json.dumps({"items": [
                {"itemId": A_CAI, "ourName": "A菜", "customerNames": ["A菜"], "codes": ["FAA0209TWBZ"]},
                {"itemId": NAI_BAI, "ourName": "奶白", "customerNames": ["奶油白菜"], "codes": ["FAA0264TWBZ", "FAA0162TWBZ"]},
                {"itemId": TIAN_CAI, "ourName": "山菠菜", "customerNames": ["菾菜"], "codes": ["FAA0247TWBZ"]},
                {"itemId": CABBAGE, "ourName": "高麗菜", "customerNames": ["高麗菜"], "codes": []},
            ]}, ensure_ascii=False), encoding="utf-8")
            self.assertEqual(parser.main([str(path), "--out", str(out), "--item-map", str(map_path)]), 0)
            written = json.loads(out.read_text(encoding="utf-8"))
            self.assertEqual((written["format"], written["version"], written["weekStart"], len(written["days"])),
                             ("sheden-channel-orders-import", 1, "2026-11-30", 2))
            out.unlink()
            map_path.write_text(json.dumps({"items": []}), encoding="utf-8")
            self.assertEqual(parser.main([str(path), "--out", str(out), "--item-map", str(map_path)]), 2)
            self.assertFalse(out.exists())

    def test_the_print_sheet_carries_the_same_quantities_one_delivery_day_per_page(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / FILE_NAME
            book = openpyxl.Workbook()
            for row in sheet():
                book.active.append(row)
            book.save(path)
            map_path = Path(folder) / "map.json"
            map_path.write_text(json.dumps({"items": [
                {"itemId": A_CAI, "ourName": "A菜", "customerNames": ["A菜"], "codes": ["FAA0209TWBZ"]},
                {"itemId": NAI_BAI, "ourName": "奶白", "customerNames": ["奶油白菜"], "codes": ["FAA0264TWBZ", "FAA0162TWBZ"]},
                {"itemId": TIAN_CAI, "ourName": "山菠菜", "customerNames": ["菾菜"], "codes": ["FAA0247TWBZ"]},
                {"itemId": CABBAGE, "ourName": "高麗菜", "customerNames": ["高麗菜"], "codes": []},
            ]}, ensure_ascii=False), encoding="utf-8")
            tidy = path.with_name(f"{path.stem}.整理.xlsx")
            self.assertEqual(parser.main([str(path), "--item-map", str(map_path)]), 0)
            page = openpyxl.load_workbook(tidy).active
            rows = []
            for row in page.iter_rows(values_only=True):
                cells = list(row)
                while cells and cells[-1] is None:
                    cells.pop()
                rows.append(cells)
            # 週一：一般（兩個太陽日各一欄、合計、各太陽日小計）→ 百寶（欄位和上面對齊）→ 裸菜；週五只有一個太陽日。
            self.assertEqual(rows, [
                ["11/30 週一到貨三貴"],
                ["品項", "單品規格", "#57", "#51", "合計"],
                ["A菜", "250克/1包", 100, 100, 200],
                ["奶油白菜", "250克/1包", 130, None, 130],
                ["零售總數", None, 230, 100, 330],
                ["百寶"],
                ["品項", "規格", "#57", "#51", "合計"],
                ["奶油白菜", "280克/1包", 29, 22, 51],
                ["百寶總數", None, 29, 22, 51],
                ["裸菜"],
                ["品項", "數量", "單位"],
                ["高麗菜", 40.5, "公斤"],
                ["總計", 40.5, "公斤"],
                ["12/04 週五到貨三貴"],
                ["品項", "單品規格", "#54", "合計"],
                ["菾菜", "250克/1包", 30, 30],
                ["零售總數", None, 30, 30],
            ])
            # 一個出貨日一頁：換頁在週五的標題前面；橫式。
            self.assertEqual(([entry.id for entry in page.row_breaks.brk], page.page_setup.orientation), ([13], "landscape"))
            # 把整理版當成訂貨單丟回來：拒絕，不寫任何檔案。
            self.assertEqual(parser.main([str(tidy), "--item-map", str(map_path)]), 2)
            self.assertEqual(sorted(entry.name for entry in Path(folder).iterdir() if "整理" in entry.name), [tidy.name])
            # 有對不到的品項：匯入檔和整理版都不寫。
            tidy.unlink()
            path.with_name(f"{path.stem}.訂單匯入.json").unlink()
            map_path.write_text(json.dumps({"items": []}), encoding="utf-8")
            self.assertEqual(parser.main([str(path), "--item-map", str(map_path)]), 2)
            self.assertEqual(sorted(entry.name for entry in Path(folder).iterdir()), sorted([path.name, "map.json"]))


if __name__ == "__main__":
    unittest.main()
