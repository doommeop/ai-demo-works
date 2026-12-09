# -*- coding: utf-8 -*-
"""
今日出貨單小幫手 v1.0（示範作品 · 北大數位工作室）
------------------------------------------------------------
雙擊「產生今日出貨單.bat」後：
  1. 讀 orders\\ 裡的三種來源：官網 CSV、LINE 純文字、電話手打表
  2. 合併 → 依「姓名＋電話」去重 → 檢查異常（缺地址／數量／金額／重複／缺電話）
  3. 產出 output\\YYYY-MM-DD\\
       今日出貨單.xlsx   按行政區分組，異常列標紅，另有「異常」分頁
       揀貨單.xlsx       A4 可列印的品項彙總
       揀貨單.pdf        同一份內容的 PDF
  4. 畫面顯示一行結果，並寫入 logs\\run.log

【換成真實資料】只要把 orders\\ 裡的三個檔案換掉，欄位照 操作說明.md 的格式即可。
"""

import csv
import re
import sys
import time
import traceback
from collections import Counter, OrderedDict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# ------------------------------------------------------------
# 設定區（要調價格、上限、路徑，改這裡）
# ------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
ORDERS_DIR = BASE_DIR / "orders"
OUTPUT_ROOT = BASE_DIR / "output"
LOG_FILE = BASE_DIR / "logs" / "run.log"

BRAND = "示範作品 · 北大數位工作室"
SHOP = "山腳下咖啡"
MAX_QTY = 20              # 單筆數量上限，超過視為打錯
MIN_ADDR_LEN = 8          # 地址少於這個字數視為不完整

# 品項與單價（金額不符的檢查基準）
PRICES = OrderedDict([
    ("淺焙禮盒", 680),
    ("中焙禮盒", 680),
    ("深焙禮盒", 720),
    ("綜合禮盒", 750),
])

# LINE 訊息裡的簡寫 → 正式品項（比對順序：長的字串先比）
ITEM_ALIASES = [
    ("淺烘焙", "淺焙禮盒"), ("中烘焙", "中焙禮盒"), ("深烘焙", "深焙禮盒"),
    ("淺焙", "淺焙禮盒"), ("中焙", "中焙禮盒"), ("深焙", "深焙禮盒"),
    ("綜合", "綜合禮盒"), ("配方", "綜合禮盒"), ("禮盒", "綜合禮盒"),
]

# ----- 樣式 -----
FILL_BRAND = PatternFill("solid", fgColor="3B2F2F")
FILL_TITLE = PatternFill("solid", fgColor="6F4E37")   # 咖啡色
FILL_HEAD = PatternFill("solid", fgColor="8B5E3C")
FILL_GROUP = PatternFill("solid", fgColor="EFE3D3")
FILL_ALT = PatternFill("solid", fgColor="FBF7F2")
FILL_BAD = PatternFill("solid", fgColor="FFC7CE")
FILL_BAD_HEAD = PatternFill("solid", fgColor="C00000")
FILL_TOTAL = PatternFill("solid", fgColor="E8D5C0")

FONT_BRAND = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
FONT_TITLE = Font(name="微軟正黑體", size=18, bold=True, color="FFFFFF")
FONT_SUB = Font(name="微軟正黑體", size=11, bold=True, color="3B2F2F")
FONT_HEAD = Font(name="微軟正黑體", size=10, bold=True, color="FFFFFF")
FONT_BODY = Font(name="微軟正黑體", size=10)
FONT_BOLD = Font(name="微軟正黑體", size=10, bold=True)
FONT_BAD = Font(name="微軟正黑體", size=10, bold=True, color="9C0006")
FONT_SMALL = Font(name="微軟正黑體", size=9, color="7F7F7F")

THIN = Side(style="thin", color="D9C7B8")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
THICK_TOP = Border(left=THIN, right=THIN, top=Side(style="medium", color="8B5E3C"), bottom=THIN)


# ------------------------------------------------------------
# 文字處理
# ------------------------------------------------------------
FULL2HALF = str.maketrans("０１２３４５６７８９（）－，", "0123456789()-,")

def norm(text):
    """全形轉半形、去多餘空白。"""
    return re.sub(r"\s+", " ", str(text or "").translate(FULL2HALF)).strip()


def digits(text):
    return re.sub(r"\D", "", str(text or ""))


def fmt_phone(raw):
    d = digits(raw)
    if len(d) == 10 and d.startswith("0"):
        return f"{d[:4]}-{d[4:7]}-{d[7:]}"
    return norm(raw)


def to_int(text):
    s = norm(text).replace(",", "").replace("元", "").replace("NT$", "").replace("$", "")
    if s in ("", "-", "None"):
        return None
    try:
        return int(float(s))
    except ValueError:
        return None


def name_key(name):
    n = re.sub(r"\s", "", norm(name))
    for suffix in ("先生", "小姐", "太太", "女士", "同學"):
        if n.endswith(suffix):
            n = n[: -len(suffix)]
    return n.replace("'s", "").replace("’s", "")


def find_item(text):
    for alias, full in ITEM_ALIASES:
        if alias in text:
            return full
    return ""


def find_address(text):
    """從一段文字抓地址：從含「市／縣」的詞開始，到句尾。"""
    m = re.search(r"([\u4e00-\u9fa5]{2,4}[市縣][^\s，,;；]*)", text)
    if not m:
        return ""
    addr = re.sub(r"(電話|手機|LINE|line|ID).*$", "", m.group(1))
    return addr.strip(" ，,。;；")


def region_of(address):
    m = re.search(r"[市縣]([\u4e00-\u9fa5]{1,4}?(?:區|鄉|鎮|市))", address or "")
    if m:
        return m.group(1)
    return "未分類"


def city_of(address):
    m = re.match(r"([\u4e00-\u9fa5]{2,3}[市縣])", address or "")
    return m.group(1) if m else "未分類"


# ------------------------------------------------------------
# 讀三種來源
# ------------------------------------------------------------
def read_web(path):
    rows = []
    with path.open(encoding="utf-8-sig", newline="") as f:
        for i, r in enumerate(csv.DictReader(f), start=1):
            rows.append({
                "來源": "官網",
                "訂單編號": norm(r.get("訂單編號")) or f"WEB-{i:02d}",
                "姓名": norm(r.get("姓名")),
                "電話": fmt_phone(r.get("電話")),
                "地址": norm(r.get("地址")),
                "品項": norm(r.get("品項")),
                "數量": to_int(r.get("數量")),
                "金額": to_int(r.get("金額")),
                "下單時間": norm(r.get("下單時間")),
                "原始": " / ".join(norm(v) for v in r.values() if v),
                "金額來源": "客戶填寫",
            })
    return rows


def read_phone(path):
    rows = []
    with path.open(encoding="utf-8-sig", newline="") as f:
        for i, r in enumerate(csv.DictReader(f), start=1):
            rows.append({
                "來源": "電話",
                "訂單編號": f"TEL-{i:02d}",
                "姓名": norm(r.get("姓名")),
                "電話": fmt_phone(r.get("電話")),
                "地址": norm(r.get("地址")),
                "品項": norm(r.get("品項")),
                "數量": to_int(r.get("數量")),
                "金額": to_int(r.get("金額")),
                "下單時間": norm(r.get("接單時間")),
                "原始": " / ".join(norm(v) for v in r.values() if v),
                "金額來源": "手打",
            })
    return rows


PHONE_RE = re.compile(r"(09\d{2}[-\s]?\d{3}[-\s]?\d{3}|0\d{1,2}[-\s]?\d{3,4}[-\s]?\d{3,4})")


def guess_name(text):
    """從一行自由文字猜姓名：跳過稱謂、數量、品項、地址。"""
    for part in re.split(r"[\s，,、/]+", text):
        part = part.strip()
        if not part or re.search(r"\d", part):
            continue
        if any(k in part for k in ("盒", "市", "區", "鄉", "鎮", "號", "樓", "LINE", "line", "ID")):
            continue
        if part in ("先生", "小姐", "太太", "女士", "同學", "您好"):
            continue
        if any(alias in part for alias, _ in ITEM_ALIASES) and len(part) <= 4:
            continue
        if re.fullmatch(r"[\u4e00-\u9fa5A-Za-z'’]{2,8}", part):
            return part
    return ""


def parse_free_text(text, source="LINE", prefix="LINE"):
    """把一段自由文字（LINE 訊息、信件內容、簡訊）拆成一筆筆訂單。
    一行一筆；解析不到的欄位留空，交給 validate() 標成異常。"""
    rows = []
    lines = [l.strip() for l in str(text or "").splitlines() if l.strip()]
    for i, raw in enumerate(lines, start=1):
        text_line = norm(raw)
        phone_m = PHONE_RE.search(text_line)
        phone = fmt_phone(phone_m.group(0)) if phone_m else ""
        rest = text_line.replace(phone_m.group(0), " ") if phone_m else text_line

        qty_m = re.search(r"(\d+)\s*[盒箱]", rest)
        qty = int(qty_m.group(1)) if qty_m else None
        item = find_item(rest)
        address = find_address(rest)
        name = guess_name(rest)

        amount = PRICES[item] * qty if (item in PRICES and qty) else None
        rows.append({
            "來源": source,
            "訂單編號": f"{prefix}-{i:02d}",
            "姓名": name,
            "電話": phone,
            "地址": address,
            "品項": item,
            "數量": qty,
            "金額": amount,
            "下單時間": "",
            "原始": raw,
            "金額來源": "系統依單價計算",
        })
    return rows


def read_line(path):
    """LINE 貼上的純文字檔，一行一筆，格式不固定。"""
    return parse_free_text(path.read_text(encoding="utf-8-sig"), "LINE", "LINE")


# ------------------------------------------------------------
# 驗證與去重
# ------------------------------------------------------------
def validate(records):
    seen = {}
    for rec in records:
        problems = []

        key_name = name_key(rec["姓名"])
        key_phone = digits(rec["電話"])
        dup_key = (key_name, key_phone) if key_phone else (key_name, rec["地址"])

        if rec["金額"] is None:
            price = PRICES.get(rec["品項"])
            if price and rec["數量"]:
                rec["金額"] = price * rec["數量"]

        if not rec["姓名"]:
            problems.append(("缺姓名", "沒有填姓名"))
        if not rec["電話"]:
            problems.append(("缺電話", "沒有電話，無法聯繫客人"))
        if len(rec["地址"]) < MIN_ADDR_LEN:
            problems.append(("缺地址", "地址空白或不到 8 個字，無法出貨"))
        if rec["品項"] not in PRICES:
            problems.append(("品項不明", f"「{rec['品項'] or '空白'}」不在品項表內"))

        qty = rec["數量"]
        if qty is None:
            problems.append(("數量異常", "沒有填數量"))
        elif qty <= 0:
            problems.append(("數量異常", f"數量 {qty} 盒，應為 1 盒以上"))
        elif qty > MAX_QTY:
            problems.append(("數量異常", f"數量 {qty} 盒，超過單筆上限 {MAX_QTY} 盒，可能多打一個數字"))

        price = PRICES.get(rec["品項"])
        if price and qty and qty > 0:
            expected = price * qty
            if rec["金額"] is not None and rec["金額"] != expected:
                problems.append(("金額不符", f"應為 {expected:,} 元（{qty} × {price}），單上填 {rec['金額']:,} 元"))

        if dup_key in seen:
            problems.append(("重複單", f"與 {seen[dup_key]} 的姓名＋電話相同，只算一筆"))
        else:
            seen[dup_key] = rec["訂單編號"]

        rec["問題"] = problems
        rec["行政區"] = region_of(rec["地址"])
        rec["狀態"] = "正常" if not problems else "異常"

    return records


# ------------------------------------------------------------
# 出貨單 Excel
# ------------------------------------------------------------
HEADERS = ["序號", "姓名", "電話", "地址", "品項", "數量", "金額", "來源", "訂單編號", "狀態"]
WIDTHS = [6, 10, 15, 42, 12, 7, 10, 8, 16, 26]
NCOL = len(HEADERS)


def build_shipping_xlsx(day, records, path):
    ok = [r for r in records if not r["問題"]]
    bad = [r for r in records if r["問題"]]
    total_qty = sum(r["數量"] or 0 for r in ok)
    total_amt = sum(r["金額"] or 0 for r in ok)

    wb = Workbook()
    ws = wb.active
    ws.title = "出貨單"
    ws.sheet_view.showGridLines = False

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NCOL)
    c = ws.cell(row=1, column=1, value=BRAND)
    c.font = FONT_BRAND
    c.fill = FILL_BRAND
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=NCOL)
    c = ws.cell(row=2, column=1, value=f"{SHOP}　今日出貨單　{day}（星期{'一二三四五六日'[datetime.now().weekday()]}）")
    c.font = FONT_TITLE
    c.fill = FILL_TITLE
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[2].height = 34

    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=NCOL)
    c = ws.cell(row=3, column=1,
                value=f"正常 {len(ok)} 筆／異常 {len(bad)} 筆｜合計 {total_qty} 盒、NT$ {total_amt:,}｜"
                      f"異常列以紅底標示，原因見「異常」分頁")
    c.font = FONT_SMALL
    c.alignment = Alignment(vertical="center", indent=1)

    head_row = 5
    for i, h in enumerate(HEADERS, start=1):
        c = ws.cell(row=head_row, column=i, value=h)
        c.font = FONT_HEAD
        c.fill = FILL_HEAD
        c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[head_row].height = 24
    for i, w in enumerate(WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # 依行政區分組（台北市在前、新北市在後，未分類最後；異常排在該區後面）
    groups = OrderedDict()
    ordered = sorted(records, key=lambda x: (x["行政區"] == "未分類", city_of(x["地址"]),
                                             x["行政區"], bool(x["問題"]), x["姓名"]))
    for r in ordered:
        groups.setdefault(r["行政區"], []).append(r)

    row = head_row + 1
    seq = 0
    for region, items in groups.items():
        qty_sum = sum(i["數量"] or 0 for i in items if not i["問題"])
        amt_sum = sum(i["金額"] or 0 for i in items if not i["問題"])
        ok_cnt = sum(1 for i in items if not i["問題"])
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=NCOL)
        c = ws.cell(row=row, column=1,
                    value=f"■ {region}　{len(items)} 筆（正常 {ok_cnt}）｜{qty_sum} 盒｜NT$ {amt_sum:,}")
        c.font = Font(name="微軟正黑體", size=11, bold=True, color="6F4E37")
        c.fill = FILL_GROUP
        c.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[row].height = 22
        row += 1

        for rec in items:
            seq += 1
            has_problem = bool(rec["問題"])
            values = [seq, rec["姓名"], rec["電話"], rec["地址"], rec["品項"], rec["數量"],
                      rec["金額"], rec["來源"], rec["訂單編號"],
                      "⚠ " + "、".join(p[0] for p in rec["問題"]) if has_problem else "正常"]
            for i, v in enumerate(values, start=1):
                c = ws.cell(row=row, column=i, value=v)
                c.border = BORDER
                c.font = FONT_BAD if has_problem else FONT_BODY
                c.fill = FILL_BAD if has_problem else (FILL_ALT if seq % 2 == 0 else PatternFill())
                if i in (6, 7) and isinstance(v, int):
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right", vertical="center")
                elif i in (1, 6):
                    c.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    c.alignment = Alignment(vertical="center", wrap_text=(i in (4, 10)))
            ws.row_dimensions[row].height = 26
            row += 1

    # 合計列
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    c = ws.cell(row=row, column=1, value=f"今日合計（只算正常單）：{len(ok)} 筆")
    c.font = FONT_BOLD
    c.fill = FILL_TOTAL
    c.alignment = Alignment(horizontal="right", vertical="center")
    for i, v in ((6, total_qty), (7, total_amt)):
        c = ws.cell(row=row, column=i, value=v)
        c.font = FONT_BOLD
        c.fill = FILL_TOTAL
        c.number_format = "#,##0"
        c.border = THICK_TOP
        c.alignment = Alignment(horizontal="right", vertical="center")
    for i in (2, 3, 4, 5, 8, 9, 10):
        ws.cell(row=row, column=i).fill = FILL_TOTAL

    ws.freeze_panes = ws.cell(row=head_row + 1, column=1)
    ws.print_title_rows = f"{head_row}:{head_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True

    # ---------- 異常分頁 ----------
    ws2 = wb.create_sheet("異常")
    ws2.sheet_view.showGridLines = False
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
    c = ws2.cell(row=1, column=1, value=BRAND)
    c.font = FONT_BRAND
    c.fill = FILL_BRAND
    c.alignment = Alignment(vertical="center", indent=1)
    ws2.row_dimensions[1].height = 24

    ws2.merge_cells(start_row=2, start_column=1, end_row=2, end_column=7)
    c = ws2.cell(row=2, column=1, value=f"{SHOP}　異常訂單清單　{day}")
    c.font = FONT_TITLE
    c.fill = FILL_BAD_HEAD
    c.alignment = Alignment(vertical="center", indent=1)
    ws2.row_dimensions[2].height = 34

    ws2.merge_cells(start_row=3, start_column=1, end_row=3, end_column=7)
    c = ws2.cell(row=3, column=1, value=f"共 {len(bad)} 筆待人工處理，這些訂單不列入揀貨單，也不會出貨。")
    c.font = FONT_SMALL
    c.alignment = Alignment(vertical="center", indent=1)

    bad_heads = ["訂單編號", "姓名", "電話", "來源", "問題", "說明（怎麼修）", "原始內容"]
    for i, h in enumerate(bad_heads, start=1):
        c = ws2.cell(row=5, column=i, value=h)
        c.font = FONT_HEAD
        c.fill = FILL_BAD_HEAD
        c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    for col, w in zip("ABCDEFG", [18, 10, 15, 8, 12, 46, 60]):
        ws2.column_dimensions[col].width = w

    r = 6
    for rec in bad:
        types = "、".join(p[0] for p in rec["問題"])
        detail = "；".join(p[1] for p in rec["問題"])
        values = [rec["訂單編號"], rec["姓名"], rec["電話"], rec["來源"], types, detail, rec["原始"]]
        for i, v in enumerate(values, start=1):
            c = ws2.cell(row=r, column=i, value=v)
            c.border = BORDER
            c.font = FONT_BAD if i == 5 else FONT_BODY
            c.fill = FILL_BAD if i == 5 else (FILL_ALT if (r % 2 == 0) else PatternFill())
            c.alignment = Alignment(vertical="top", wrap_text=(i in (5, 6, 7)))
        ws2.row_dimensions[r].height = 40
        r += 1

    ws2.freeze_panes = "A6"
    ws2.print_title_rows = "5:5"
    ws2.page_setup.orientation = "landscape"
    ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
    ws2.page_setup.fitToWidth = 1
    ws2.page_setup.fitToHeight = 0
    ws2.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

    wb.save(path)
    return {"ok": len(ok), "bad": len(bad), "qty": total_qty, "amount": total_amt,
            "problems": Counter(p[0] for r in bad for p in r["問題"])}


# ------------------------------------------------------------
# 揀貨單（Excel + PDF）
# ------------------------------------------------------------
def picklist_data(records):
    ok = [r for r in records if not r["問題"]]
    by_item = OrderedDict((name, 0) for name in PRICES)
    for r in ok:
        by_item[r["品項"]] += r["數量"] or 0
    by_region = OrderedDict()
    for r in ok:
        d = by_region.setdefault(r["行政區"], [0, 0])
        d[0] += 1
        d[1] += r["數量"] or 0
    by_region = OrderedDict(sorted(by_region.items(), key=lambda kv: (-kv[1][1], -kv[1][0], kv[0])))
    return ok, by_item, by_region


def build_picklist_xlsx(day, ok, by_item, by_region, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "揀貨單"
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:E1")
    c = ws["A1"]
    c.value = BRAND
    c.font = FONT_BRAND
    c.fill = FILL_BRAND
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws.merge_cells("A2:E2")
    c = ws["A2"]
    c.value = f"{SHOP}　今日揀貨單　{day}"
    c.font = FONT_TITLE
    c.fill = FILL_TITLE
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[2].height = 34

    ws.merge_cells("A3:E3")
    c = ws["A3"]
    c.value = f"依「今日出貨單.xlsx」正常單彙總｜{len(ok)} 筆訂單、{sum(by_item.values())} 盒"
    c.font = FONT_SMALL
    c.alignment = Alignment(vertical="center", indent=1)

    heads = ["品項", "單價", "盒數", "小計", "包裝確認"]
    for i, h in enumerate(heads, start=1):
        c = ws.cell(row=5, column=i, value=h)
        c.font = FONT_HEAD
        c.fill = FILL_HEAD
        c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    for col, w in zip("ABCDE", [22, 10, 10, 14, 14]):
        ws.column_dimensions[col].width = w

    r = 6
    total = 0
    for item, qty in by_item.items():
        price = PRICES[item]
        subtotal = price * qty
        total += subtotal
        vals = [item, price, qty, subtotal, ""]
        for i, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=i, value=v)
            c.border = BORDER
            c.font = FONT_BODY
            if i in (2, 4):
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif i == 3:
                c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[r].height = 26
        r += 1

    ws.cell(row=r, column=1, value="合計").font = FONT_BOLD
    ws.cell(row=r, column=1).fill = FILL_TOTAL
    ws.cell(row=r, column=1).border = THICK_TOP
    c = ws.cell(row=r, column=3, value=sum(by_item.values()))
    c.font = FONT_BOLD
    c.fill = FILL_TOTAL
    c.border = THICK_TOP
    c.alignment = Alignment(horizontal="center")
    c = ws.cell(row=r, column=4, value=total)
    c.font = FONT_BOLD
    c.fill = FILL_TOTAL
    c.border = THICK_TOP
    c.number_format = "#,##0"
    c.alignment = Alignment(horizontal="right")

    r += 3
    ws.cell(row=r, column=1, value="分區配送").font = Font(name="微軟正黑體", size=12, bold=True, color="6F4E37")
    r += 1
    for i, h in enumerate(["行政區", "筆數", "盒數"], start=1):
        c = ws.cell(row=r, column=i, value=h)
        c.font = FONT_HEAD
        c.fill = FILL_HEAD
        c.border = BORDER
        c.alignment = Alignment(horizontal="center")
    for region, (cnt, qty) in by_region.items():
        r += 1
        for i, v in enumerate([region, cnt, qty], start=1):
            c = ws.cell(row=r, column=i, value=v)
            c.border = BORDER
            c.font = FONT_BODY
            c.alignment = Alignment(horizontal="center" if i > 1 else "left", vertical="center")

    r += 3
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    c = ws.cell(row=r, column=1, value="☐ 已依品項包裝 ／ ☐ 已核對數量 ／ ☐ 已交給物流或出門")
    c.font = Font(name="微軟正黑體", size=12)
    c.alignment = Alignment(vertical="center")

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.6
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    wb.save(path)


def build_picklist_pdf(day, ok, by_item, by_region, path):
    """用 reportlab 產 A4 PDF；字型找不到就跳過（回傳 None）。"""
    try:
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_LEFT
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    except ImportError:
        return None

    font, bold = "Helvetica", "Helvetica-Bold"
    for name, file, idx in (("MSJH", r"C:\Windows\Fonts\msjh.ttc", 0),
                            ("MSJHB", r"C:\Windows\Fonts\msjhbd.ttc", 0)):
        try:
            pdfmetrics.registerFont(TTFont(name, file, subfontIndex=idx))
            if name == "MSJH":
                font = "MSJH"
            else:
                bold = "MSJHB"
        except Exception:
            pass
    if font == "Helvetica":
        for name, file in (("KAIU", r"C:\Windows\Fonts\kaiu.ttf"),):
            try:
                pdfmetrics.registerFont(TTFont(name, file))
                font = bold = "KAIU"
            except Exception:
                return None

    brown = colors.HexColor("#6F4E37")
    head_bg = colors.HexColor("#8B5E3C")
    light = colors.HexColor("#FBF7F2")
    total_bg = colors.HexColor("#E8D5C0")

    st_brand = ParagraphStyle("b", fontName=bold, fontSize=9, leading=13, textColor=colors.HexColor("#8B5E3C"), spaceAfter=2)
    st_title = ParagraphStyle("t", fontName=bold, fontSize=20, leading=29, textColor=colors.HexColor("#3B2F2F"),
                              spaceBefore=2, spaceAfter=2)
    st_sub = ParagraphStyle("s", fontName=font, fontSize=9.5, leading=15, textColor=colors.HexColor("#7F7F7F"), spaceAfter=8)
    st_h2 = ParagraphStyle("h2", fontName=bold, fontSize=12, textColor=brown, spaceBefore=8, spaceAfter=4)
    st_note = ParagraphStyle("n", fontName=font, fontSize=10, leading=16, alignment=TA_LEFT)

    doc = SimpleDocTemplate(str(path), pagesize=A4,
                            leftMargin=16 * mm, rightMargin=16 * mm,
                            topMargin=12 * mm, bottomMargin=11 * mm,
                            title=f"{day} 揀貨單", author=BRAND)
    story = [
        Paragraph(BRAND, st_brand),
        Paragraph(f"{SHOP}　今日揀貨單", st_title),
        Paragraph(f"{day}｜{len(ok)} 筆訂單、{sum(by_item.values())} 盒｜只列正常單，異常單請看「異常」分頁（示範資料）", st_sub),
    ]

    rows = [[Paragraph("品項", ParagraphStyle("th", fontName=bold, fontSize=10, textColor=colors.white)),
             Paragraph("單價", ParagraphStyle("th2", fontName=bold, fontSize=10, textColor=colors.white)),
             Paragraph("盒數", ParagraphStyle("th3", fontName=bold, fontSize=10, textColor=colors.white)),
             Paragraph("小計", ParagraphStyle("th4", fontName=bold, fontSize=10, textColor=colors.white)),
             Paragraph("包裝確認", ParagraphStyle("th5", fontName=bold, fontSize=10, textColor=colors.white))]]
    st_cell = ParagraphStyle("c", fontName=font, fontSize=10.5, leading=15)
    st_num = ParagraphStyle("num", fontName=font, fontSize=10.5, alignment=1)
    total = 0
    for item, qty in by_item.items():
        subtotal = PRICES[item] * qty
        total += subtotal
        rows.append([Paragraph(item, st_cell), Paragraph(f"{PRICES[item]:,}", st_num),
                     Paragraph(str(qty), st_num), Paragraph(f"{subtotal:,}", st_num),
                     Paragraph("☐", st_num)])
    rows.append([Paragraph("合計", ParagraphStyle("tt", fontName=bold, fontSize=10.5)),
                 Paragraph("", st_cell),
                 Paragraph(str(sum(by_item.values())), ParagraphStyle("tt2", fontName=bold, fontSize=10.5, alignment=1)),
                 Paragraph(f"{total:,}", ParagraphStyle("tt3", fontName=bold, fontSize=10.5, alignment=1)),
                 Paragraph("", st_cell)])

    tbl = Table(rows, colWidths=[55 * mm, 28 * mm, 22 * mm, 35 * mm, 30 * mm])
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), head_bg),
        ("GRID", (0, 0), (-1, -1), 0.6, colors.HexColor("#D9C7B8")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, light]),
        ("BACKGROUND", (0, -1), (-1, -1), total_bg),
        ("LINEABOVE", (0, -1), (-1, -1), 1.2, brown),
        ("FONTNAME", (0, 0), (-1, -1), font),
    ]))
    story += [tbl, Spacer(1, 6)]

    st_h2b = ParagraphStyle("h2b", parent=st_h2)
    story.append(Paragraph("分區配送", st_h2b))
    drows = [[Paragraph("行政區", ParagraphStyle("dh", fontName=bold, fontSize=10, textColor=colors.white)),
              Paragraph("筆數", ParagraphStyle("dh2", fontName=bold, fontSize=10, textColor=colors.white)),
              Paragraph("盒數", ParagraphStyle("dh3", fontName=bold, fontSize=10, textColor=colors.white))]]
    for region, (cnt, qty) in by_region.items():
        drows.append([Paragraph(region, st_cell), Paragraph(str(cnt), st_num), Paragraph(str(qty), st_num)])
    dtbl = Table(drows, colWidths=[55 * mm, 30 * mm, 30 * mm])
    dtbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), head_bg),
        ("GRID", (0, 0), (-1, -1), 0.6, colors.HexColor("#D9C7B8")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, light]),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story += [dtbl, Spacer(1, 9),
              Paragraph("☐ 已依品項包裝 ／ ☐ 已核對數量 ／ ☐ 已交給物流或出門", st_note),
              Spacer(1, 6),
              Paragraph("本檔為示範作品，資料為程式產生的示範訂單，非真實客戶資料。", st_sub)]
    doc.build(story)
    return path


# ------------------------------------------------------------
# 主流程
# ------------------------------------------------------------
def main():
    t0 = time.time()
    day = datetime.now().strftime("%Y-%m-%d")
    out_dir = OUTPUT_ROOT / day
    out_dir.mkdir(parents=True, exist_ok=True)
    ship_path = out_dir / "今日出貨單.xlsx"
    pick_xlsx = out_dir / "揀貨單.xlsx"
    pick_pdf = out_dir / "揀貨單.pdf"

    print(f"[今日出貨單小幫手] {BRAND}")
    print(f"執行時間：{datetime.now():%Y-%m-%d %H:%M:%S}")
    print(f"讀取資料夾：{ORDERS_DIR}")
    print("-" * 62)

    sources = [
        ("官網訂單.csv", read_web),
        ("LINE訂單.txt", read_line),
        ("電話訂單.csv", read_phone),
    ]
    records, missing = [], []
    for fname, reader in sources:
        p = ORDERS_DIR / fname
        if not p.exists():
            missing.append(fname)
            print(f"  [略過] {fname}：找不到檔案")
            continue
        rows = reader(p)
        records += rows
        print(f"  [OK]   {fname}：{len(rows)} 筆")

    if not records:
        print("沒有任何訂單資料，結束。")
        return 1

    records = validate(records)
    ok = [r for r in records if not r["問題"]]
    bad = [r for r in records if r["問題"]]

    stats = build_shipping_xlsx(day, records, ship_path)
    ok2, by_item, by_region = picklist_data(records)
    build_picklist_xlsx(day, ok2, by_item, by_region, pick_xlsx)
    pdf_done = build_picklist_pdf(day, ok2, by_item, by_region, pick_pdf)
    if not pdf_done and pick_pdf.exists():
        pick_pdf.unlink()

    elapsed = time.time() - t0
    print("-" * 62)
    print(f"合併 {len(records)} 筆 → 正常 {stats['ok']} 筆、異常 {stats['bad']} 筆"
          f"（{'、'.join(f'{k} {v}' for k, v in stats['problems'].items())}）")
    print(f"出貨單：{ship_path}")
    print(f"揀貨單：{pick_xlsx}")
    print(f"PDF　：{pick_pdf if pdf_done else '（未產出：找不到中文字型或 reportlab）'}")
    line = (f"結果：正常 {stats['ok']} 筆／異常 {stats['bad']} 筆｜{stats['qty']} 盒、"
            f"NT$ {stats['amount']:,}｜{out_dir}｜{elapsed:.1f}s")
    print(line)

    LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    with LOG_FILE.open("a", encoding="utf-8") as f:
        f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S} | {line}\n")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    try:
        sys.exit(main())
    except Exception:
        traceback.print_exc()
        LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
        with LOG_FILE.open("a", encoding="utf-8") as f:
            f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S} | 失敗 | {traceback.format_exc(limit=2).strip()}\n")
        sys.exit(2)
