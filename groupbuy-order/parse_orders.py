# -*- coding: utf-8 -*-
"""
＋1 自動成單小幫手
把團購 LINE 群組的洗版訊息，解析成可以下單的 Excel。

用法：
    python parse_orders.py                    # 讀 group_messages.txt
    python parse_orders.py 其他檔名.txt        # 讀指定檔

輸出：
    訂單總表.xlsx      三分頁（訂單明細／品項彙總／異常）
    對照圖_1_訊息轉訂單.png
    對照圖_2_彙總與異常.png
"""
import datetime
import json
import re
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageColor, ImageDraw, ImageFont

# Excel 用 "F6F4EF" 這種寫法，PIL 要 "#F6F4EF"；這裡讓兩邊共用同一組色碼
_orig_getrgb = ImageColor.getrgb


def _getrgb(color, mode="RGB"):
    if isinstance(color, str) and re.fullmatch(r"[0-9A-Fa-f]{6}", color):
        color = "#" + color
    return _orig_getrgb(color)


ImageColor.getrgb = _getrgb

BASE = Path(__file__).resolve().parent
TODAY = datetime.date.today()

# ── 顏色 ────────────────────────────────────────────────────────────────
GREEN_DARK = "1E4034"
GREEN = "2F5D50"
GREEN_LIGHT = "E8F0EC"
CREAM = "F6F4EF"
ORANGE = "C4703B"
GRAY_LINE = "D6D3CB"

# ── 中文數字 ────────────────────────────────────────────────────────────
CN = {"零": 0, "一": 1, "二": 2, "兩": 2, "三": 3, "四": 4,
      "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def half(text: str) -> str:
    """全形轉半形，順便清掉 zero-width。"""
    out = []
    for ch in text:
        code = ord(ch)
        if 0xFF01 <= code <= 0xFF5E:
            out.append(chr(code - 0xFEE0))
        elif ch == "\u3000":
            out.append(" ")
        elif ch in ("\u200b", "\ufeff"):
            continue
        else:
            out.append(ch)
    return "".join(out)


def cn2int(token: str):
    """一 / 兩 / 十 / 十二 / 二十 這類寫法轉數字。"""
    if not token:
        return None
    if token.isdigit():
        return int(token)
    if "十" in token:
        head, _, tail = token.partition("十")
        tens = CN.get(head, 1) if head else 1
        ones = CN.get(tail, 0) if tail else 0
        return tens * 10 + ones
    total = 0
    for ch in token:
        if ch in CN:
            total = total * 10 + CN[ch]
    return total or None


# ── 數量、品項的抓法 ────────────────────────────────────────────────────
QTY_AFTER_ITEM = [
    re.compile(r"^\s*[*×xX]\s*([0-9]+)"),
    re.compile(r"^\s*\+\s*([0-9]+)"),
    re.compile(r"^\s*([0-9]+)\s*(?:份|個|包|條|組|盒)"),
    re.compile(r"^\s*([一二兩三四五六七八九十]+)\s*(?:份|個|包|條|組|盒)"),
    re.compile(r"^\s*([0-9]+)(?![0-9])"),
]

QTY_GENERIC = [
    re.compile(r"\+\s*([0-9]+)"),
    re.compile(r"\+\s*([一二兩三四五六七八九十]+)"),
    re.compile(r"([0-9]+)\s*(?:份|個|包|條|組|盒)"),
    re.compile(r"([一二兩三四五六七八九十]+)\s*(?:份|個|包|條|組|盒)"),
]

PENDING_WORDS = ["先看", "考慮", "再看看", "問一下", "多少錢", "不確定", "嗎", "?"]
CANCEL_RE = re.compile(r"^(?:取消|不要|刪除|去掉)\s*")
SAME_AS_ABOVE = re.compile(r"同上|一樣|跟前面一樣")

FILLERS = [
    "我要", "想要", "幫我", "麻煩", "謝謝", "感謝", "再加", "再", "一共",
    "總共", "修改", "改成", "一份", "兩份", "份", "個", "包", "條", "組",
    "盒", "冷凍", "冷藏", "常溫", "溫層", "好", "的", "了", "我", "喔",
    "啦", "阿", "耶", "嗯", "同上", "取消", "請", "和", "跟", "還有", "加",
]


class Parser:
    def __init__(self, cfg: dict):
        self.cfg = cfg
        self.products = cfg["products"]
        self.main_item = cfg["main_item"]
        self.max_qty = cfg.get("max_qty", 20)
        self.ignore = set(cfg.get("ignore_senders", []))
        self.known = sorted(cfg.get("known_customers", []), key=len, reverse=True)

        tokens = []
        for code, p in self.products.items():
            tokens.append((code, code))
            for alias in p.get("aliases", []):
                tokens.append((alias, code))
        tokens.sort(key=lambda t: len(t[0]), reverse=True)
        self.token_map = {t.upper(): code for t, code in tokens}
        pattern = "|".join(re.escape(t) for t, _ in tokens)
        self.item_re = re.compile(
            rf"(?<![A-Za-z])(?P<tok>{pattern})(?:款|品|號)?(?![A-WYZa-wyz])",
            re.IGNORECASE,
        )
        self.prefix_qty_re = re.compile(
            r"([0-9]+|[一二兩三四五六七八九十]+)\s*(?:份|個|包|條|組|盒)\s*$"
        )

        self.entries = []        # 每一筆下單紀錄
        self.anomalies = []      # 異常
        self.unnamed_seq = 0
        self.last_item = {}      # 客人 → 最後一次點的品項（給「同上」用）
        self.skipped = 0
        self.total_lines = 0

    # ── 工具 ────────────────────────────────────────────────────────────
    def find_name_in_text(self, text: str):
        for name in self.known:
            if name in text:
                return name
        return None

    def take_qty(self, rest: str):
        for pat in QTY_AFTER_ITEM:
            m = pat.match(rest)
            if m:
                q = cn2int(m.group(1))
                if q:
                    return q, m.end()
        return None, 0

    def residual(self, text: str) -> str:
        t = text
        for name in self.known:
            t = t.replace(name, " ")
        t = self.item_re.sub(" ", t)
        for pat in QTY_AFTER_ITEM + QTY_GENERIC:
            t = pat.sub(" ", t)
        for word in FILLERS:
            t = t.replace(word, " ")
        t = re.sub(r"[A-Za-z0-9\s\W_]+", "", t)
        return t.strip()

    def add_anomaly(self, kind, time, customer, raw, issue, action):
        self.anomalies.append({
            "type": kind, "time": time, "customer": customer,
            "raw": raw, "issue": issue, "action": action,
        })

    def add_entry(self, customer, item, qty, time, raw):
        self.entries.append({
            "customer": customer, "item": item, "qty": qty,
            "time": time, "raw": raw, "merged": 1,
        })
        self.last_item[customer] = item
        return self.entries[-1]

    # ── 主流程 ──────────────────────────────────────────────────────────
    def feed(self, time: str, name, body: str):
        self.total_lines += 1
        raw = body
        text = half(body).strip()
        if not text:
            return

        if name and name in self.ignore:
            self.skipped += 1
            return

        customer = name
        if not customer:
            customer = self.find_name_in_text(text)
            if customer:
                text = text.replace(customer, " ", 1)
            else:
                self.unnamed_seq += 1
                customer = f"未具名-{self.unnamed_seq}"
                self.add_anomaly(
                    "客人未具名", time, customer, raw,
                    "這則訊息沒有暱稱欄，句子裡也找不到名字",
                    "請老闆對照群組成員，補上名字後再下單",
                )
        elif name in text:
            text = text.replace(name, " ", 1)

        # 1. 語意不確定（問價、還在考慮）
        if any(w in text for w in PENDING_WORDS):
            self.add_anomaly(
                "無法解析", time, customer, raw,
                "看起來是在問問題或還沒決定，沒有明確數量",
                "私訊確認要不要，確認後手動補單",
            )
            return

        # 2. 取消
        mc = CANCEL_RE.match(text)
        if mc:
            rest = text[mc.end():].strip()
            items = [self.token_map[m.group("tok").upper()] for m in self.item_re.finditer(rest)]
            if not items:
                items = list(self.products.keys())
            removed = []
            for it in set(items):
                hit = [e for e in self.entries
                       if e["customer"] == customer and e["item"] == it]
                for e in hit:
                    self.entries.remove(e)
                    removed.append(it)
            self.add_anomaly(
                "已取消", time, customer, raw,
                f"客人取消 {'、'.join(sorted(set(removed)))}" if removed else "客人取消，但查不到原本的單",
                "已從訂單明細移除，記得跟客人回覆確認" if removed else "請確認客人原本點什麼",
            )
            return

        # 3. 同上
        if SAME_AS_ABOVE.search(text) and not self.item_re.search(text):
            base = self.last_item.get(customer)
            if not base:
                self.add_anomaly(
                    "無法解析", time, customer, raw,
                    "客人說「同上」，但這位客人前面沒有點過東西",
                    "請客人補寫品項代號",
                )
                return
            qty, _ = self.take_qty(text[text.find("同"):])
            if qty is None:
                m = re.search(r"再\s*\+?\s*([0-9]+|[一二兩三四五六七八九十]+)", text)
                qty = cn2int(m.group(1)) if m else 1
            self.add_entry(customer, base, qty, time, raw)
            return

        # 4. 有寫品項
        found = []
        for m in self.item_re.finditer(text):
            code = self.token_map[m.group("tok").upper()]
            qty, _ = self.take_qty(text[m.end():])
            if qty is None:                      # 「兩份B」數量寫在前面
                pm = self.prefix_qty_re.search(text[:m.start()])
                if pm:
                    qty = cn2int(pm.group(1))
            found.append((code, qty))

        if found:
            # 同一則訊息裡同品項出現兩次 → 衝突，只算最後一次
            sets = {}
            order = []
            for code, qty in found:
                if code not in sets:
                    sets[code] = []
                    order.append(code)
                sets[code].append(qty)
            for code in order:
                qtys = [q for q in sets[code] if q]
                if len(qtys) > 1 and len(set(qtys)) > 1:
                    self.add_anomaly(
                        "同人衝突", time, customer, raw,
                        f"一則訊息裡對 {code} 寫了不同數量：{qtys}",
                        f"已取最後一個（{qtys[-1]} 份），出貨前請跟客人確認",
                    )
            if all(q is None for code in order for q in sets[code]):
                self.add_anomaly(
                    "無法解析", time, customer, raw,
                    "有寫品項，但沒有寫數量",
                    "請客人補「+1」或「2份」",
                )
                return
            for code in order:
                qty = sets[code][-1] or 1
                self.apply(customer, code, qty, time, raw, text)
            return

        # 5. 只寫 +N，沿用主推品
        cands = []
        for pat in QTY_GENERIC:
            for m in pat.finditer(text):
                if any(s <= m.start() < e for s, e, _ in cands):
                    continue
                v = cn2int(m.group(1))
                if v:
                    cands.append((m.start(), m.start() + len(m.group(0)), v))
        cands.sort()
        if cands:
            qty = cands[-1][2]
            values = {v for _, _, v in cands}
            if len(values) > 1:
                self.add_anomaly(
                    "同人衝突", time, customer, raw,
                    f"一則訊息寫了不同數量：{sorted(values)}",
                    f"已取最後一個（{qty} 份），出貨前請跟客人確認",
                )
            self.apply(customer, self.main_item, qty, time, raw, text)
            return

        # 6. 真的看不懂
        self.add_anomaly(
            "無法解析", time, customer, raw,
            "抓不到品項也抓不到數量",
            "貼到群組問客人，或手動補單",
        )

    def apply(self, customer, code, qty, time, raw, text):
        product = self.products[code]
        if qty > self.max_qty:
            self.add_anomaly(
                "數量異常", time, customer, raw,
                f"{code} 要 {qty} 份，超過單筆上限 {self.max_qty} 份，先不計入總表",
                "確認是不是打錯（例如 3 份打成 30 份），確認後手動補單",
            )
            return
        entry = self.add_entry(customer, code, qty, time, raw)
        # 溫層備註跟商品不符
        for key, label in (("冷凍", "冷凍"), ("冷藏", "冷藏"), ("常溫", "常溫")):
            if key in text and product["temp"] != label:
                self.add_anomaly(
                    "溫層不符", time, customer, raw,
                    f"客人標「{label}」，但 {code}（{product['name']}）是{product['temp']}",
                    f"已照品項代號算 {code}，請確認有沒有點錯品項",
                )
                break
        return entry


# ── 合併同一人同一品項 ──────────────────────────────────────────────────
def merge_entries(entries, products):
    order = []
    merged = {}
    for e in entries:
        key = (e["customer"], e["item"])
        if key not in merged:
            merged[key] = dict(e, msgs=[(e["time"], e["raw"])])
            order.append(key)
        else:
            merged[key]["qty"] += e["qty"]
            merged[key]["msgs"].append((e["time"], e["raw"]))

    rows = []
    for key in order:
        r = merged[key]
        rows.append({
            "customer": r["customer"],
            "item": r["item"],
            "name": products[r["item"]]["name"],
            "qty": r["qty"],
            "price": products[r["item"]]["price"],
            "subtotal": r["qty"] * products[r["item"]]["price"],
            "temp": products[r["item"]]["temp"],
            "raw": "｜".join(f"{t} {x}" for t, x in r["msgs"]),
            "merged": len(r["msgs"]),
        })
    return rows


# ── Excel ───────────────────────────────────────────────────────────────
THIN = Side(style="thin", color=GRAY_LINE)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def sheet_header(ws, title, subtitle, headers, widths):
    last_col = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    c = ws.cell(row=1, column=1, value=title)
    c.font = Font(name="微軟正黑體", size=18, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=GREEN_DARK)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 38

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    c = ws.cell(row=2, column=1, value=subtitle)
    c.font = Font(name="微軟正黑體", size=9, color="6B6B63")
    c.fill = PatternFill("solid", fgColor=CREAM)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=i, value=h)
        c.font = Font(name="微軟正黑體", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=GREEN)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER
        ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]
    ws.row_dimensions[3].height = 26
    ws.freeze_panes = "A4"


def build_excel(path: Path, cfg, rows, anomalies, stats):
    wb = Workbook()
    subtitle = (f"{cfg['campaign']}　·　產出時間 "
                f"{datetime.datetime.now():%Y-%m-%d %H:%M}　·　"
                f"本表由程式自動解析群組訊息產生，下單前請人工複核異常分頁")

    # ① 訂單明細
    ws = wb.active
    ws.title = "訂單明細"
    headers = ["序號", "客人", "品項", "品名", "數量", "單價", "小計", "溫層", "原始訊息", "備註"]
    sheet_header(ws, "示範作品 · 北大數位工作室　｜　訂單明細",
                 subtitle, headers, [6, 14, 7, 22, 7, 9, 13, 9, 58, 14])

    for i, r in enumerate(rows, start=1):
        line = 3 + i
        note = f"合併 {r['merged']} 則" if r["merged"] > 1 else ""
        values = [i, r["customer"], r["item"], r["name"], r["qty"], r["price"],
                  r["subtotal"], r["temp"], r["raw"], note]
        for col, v in enumerate(values, start=1):
            c = ws.cell(row=line, column=col, value=v)
            c.font = Font(name="微軟正黑體", size=10 if col != 9 else 9)
            c.border = BORDER
            c.alignment = Alignment(
                horizontal="center" if col in (1, 3, 5, 6, 8) else "left",
                vertical="center",
                wrap_text=col == 9,
            )
            if i % 2 == 0:
                c.fill = PatternFill("solid", fgColor=GREEN_LIGHT)
        ws.cell(row=line, column=6).number_format = "#,##0"
        ws.cell(row=line, column=7).number_format = "#,##0"
        if note:
            ws.cell(row=line, column=10).font = Font(name="微軟正黑體", size=9,
                                                     color=ORANGE, bold=True)
        wide = sum(2 if ord(ch) > 127 else 1 for ch in r["raw"])
        lines = max(1, -(-wide // 62))
        ws.row_dimensions[line].height = max(22, lines * 13 + 9)

    total_line = 4 + len(rows)
    ws.merge_cells(start_row=total_line, start_column=1, end_row=total_line, end_column=6)
    c = ws.cell(row=total_line, column=1,
                value=f"合計　{stats['customers']} 位客人　{len(rows)} 筆")
    c.font = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=GREEN)
    c.alignment = Alignment(horizontal="right", vertical="center")
    c = ws.cell(row=total_line, column=7, value=stats["total"])
    c.font = Font(name="微軟正黑體", size=12, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=GREEN)
    c.number_format = '"NT$ "#,##0'
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = BORDER
    ws.row_dimensions[total_line].height = 26

    # ② 品項彙總
    ws2 = wb.create_sheet("品項彙總")
    headers2 = ["品項代號", "品名", "規格", "溫層", "單價", "訂購份數", "小計金額", "給廠商的話"]
    sheet_header(ws2, "示範作品 · 北大數位工作室　｜　品項彙總（給廠商下單用）",
                 subtitle, headers2, [10, 24, 16, 9, 10, 11, 14, 34])

    by_item = {}
    for r in rows:
        by_item.setdefault(r["item"], {"qty": 0, "amount": 0})
        by_item[r["item"]]["qty"] += r["qty"]
        by_item[r["item"]]["amount"] += r["subtotal"]

    line = 4
    for code in sorted(cfg["products"]):
        p = cfg["products"][code]
        agg = by_item.get(code, {"qty": 0, "amount": 0})
        values = [code, p["name"], p["spec"], p["temp"], p["price"],
                  agg["qty"], agg["amount"],
                  f"{p['temp']}共 {agg['qty']} 份" if agg["qty"] else "本期沒人點"]
        for col, v in enumerate(values, start=1):
            c = ws2.cell(row=line, column=col, value=v)
            c.font = Font(name="微軟正黑體", size=11)
            c.border = BORDER
            c.alignment = Alignment(
                horizontal="center" if col in (1, 4, 5, 6) else "left",
                vertical="center")
            if agg["qty"] == 0:
                c.font = Font(name="微軟正黑體", size=11, color="9A9A90")
        ws2.cell(row=line, column=5).number_format = "#,##0"
        ws2.cell(row=line, column=7).number_format = '"NT$ "#,##0'
        ws2.row_dimensions[line].height = 26
        line += 1

    total_qty = sum(v["qty"] for v in by_item.values())
    ws2.cell(row=line, column=1, value="合計")
    ws2.cell(row=line, column=6, value=total_qty)
    ws2.cell(row=line, column=7, value=stats["total"])
    for col in range(1, 9):
        c = ws2.cell(row=line, column=col)
        c.font = Font(name="微軟正黑體", size=12, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=GREEN)
        c.border = BORDER
        c.alignment = Alignment(horizontal="center" if col != 1 else "right",
                                vertical="center")
    ws2.cell(row=line, column=7).number_format = '"NT$ "#,##0'
    ws2.row_dimensions[line].height = 28

    # ③ 異常
    ws3 = wb.create_sheet("異常")
    headers3 = ["類型", "時間", "客人", "原始訊息", "問題說明", "建議處理"]
    sheet_header(ws3, "示範作品 · 北大數位工作室　｜　異常（下單前務必看過）",
                 f"共 {len(anomalies)} 則需要人工處理　·　其餘訊息均已自動成單",
                 headers3, [12, 8, 14, 40, 40, 40])

    if not anomalies:
        c = ws3.cell(row=4, column=1, value="沒有異常，這批訊息全部解析成功 🎉")
        c.font = Font(name="微軟正黑體", size=11)

    for i, a in enumerate(anomalies):
        line = 4 + i
        values = [a["type"], a["time"], a["customer"], a["raw"], a["issue"], a["action"]]
        for col, v in enumerate(values, start=1):
            c = ws3.cell(row=line, column=col, value=v)
            c.font = Font(name="微軟正黑體", size=10)
            c.border = BORDER
            c.alignment = Alignment(horizontal="center" if col in (1, 2) else "left",
                                    vertical="center", wrap_text=col >= 4)
            if i % 2 == 0:
                c.fill = PatternFill("solid", fgColor="FBF3EC")
        kind = ws3.cell(row=line, column=1)
        kind.font = Font(name="微軟正黑體", size=10, bold=True,
                         color="FFFFFF" if a["type"] != "已取消" else "7A5A3A")
        kind.fill = PatternFill("solid", fgColor=ORANGE if a["type"] != "已取消" else "E8D8C6")
        ws3.row_dimensions[line].height = 34

    for sheet in wb.worksheets:
        sheet.sheet_view.showGridLines = False
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth = 1
        sheet.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(path)
    return by_item


# ── 對照圖 ──────────────────────────────────────────────────────────────
def font(size, bold=False):
    path = "C:/Windows/Fonts/msjhbd.ttc" if bold else "C:/Windows/Fonts/msjh.ttc"
    try:
        return ImageFont.truetype(path, size)
    except OSError:
        return ImageFont.load_default()


def wrap(draw, text, fnt, width):
    lines, cur = [], ""
    for ch in text:
        if draw.textlength(cur + ch, font=fnt) <= width:
            cur += ch
        else:
            lines.append(cur)
            cur = ch
    if cur:
        lines.append(cur)
    return lines or [""]


def draw_messages_panel(draw, x, y, w, messages, limit):
    fnt_small = font(11)
    fnt_body = font(15)
    draw.text((x, y), "① 群組裡長這樣：60 則洗版訊息", font=font(20, True), fill=GREEN_DARK)
    y += 40
    draw.text((x, y), "有名字、沒名字、+1、兩份、全形半形通通混在一起",
              font=font(12), fill="7A7A70")
    y += 34
    shown = 0
    for time, name, text in messages:
        if shown >= limit:
            break
        shown += 1
        lines = wrap(draw, text, fnt_body, w - 100)
        h = 22 * len(lines) + 24
        label = f"{time}  {name}" if name else f"{time}"
        # 氣泡
        draw.rounded_rectangle([x, y, x + w, y + h], radius=10,
                               fill="FFFFFF", outline="E2DED4")
        draw.text((x + 12, y + 5), label, font=fnt_small, fill="9A9A90")
        ty = y + 20
        for ln in lines:
            draw.text((x + 12, ty), ln, font=fnt_body, fill="2B2B2B")
            ty += 22
        y += h + 8
    if limit < len(messages):
        draw.text((x, y + 4), f"……下面還有 {len(messages) - limit} 則，全部都會進去解析",
                  font=font(12), fill="9A9A90")
        y += 32
    return y


def draw_table_panel(draw, x, y, w, rows, stats, limit):
    draw.text((x, y), "② 程式跑完：直接變成一張表", font=font(20, True), fill=GREEN_DARK)
    y += 40
    draw.text((x, y), f"{stats['customers']} 位客人、{len(rows)} 筆訂單，重複留言已合併",
              font=font(12), fill="7A7A70")
    y += 30

    cols = [("客人", 10, 100), ("品項", 112, 190), ("數量", 300, 52),
            ("小計", 356, 84), ("備註", 446, w - 446)]
    draw.rectangle([x, y, x + w, y + 32], fill=GREEN)
    for label, ox, cw in cols:
        draw.text((x + ox, y + 8), label, font=font(13, True), fill="FFFFFF")
    y += 32

    fnt = font(13)
    for i, r in enumerate(rows[:limit]):
        h = 30
        if i % 2 == 0:
            draw.rectangle([x, y, x + w, y + h], fill="F2F6F3")
        note = f"合併 {r['merged']} 則" if r["merged"] > 1 else ""
        draw.text((x + 10, y + 7), r["customer"], font=fnt, fill="2B2B2B")
        draw.text((x + 112, y + 7), r["item"], font=font(14, True), fill=ORANGE)
        draw.text((x + 134, y + 8), r["name"], font=font(12), fill="2B2B2B")
        draw.text((x + 302, y + 7), str(r["qty"]), font=fnt, fill="2B2B2B")
        draw.text((x + 360, y + 7), f"{r['subtotal']:,}", font=fnt, fill="2B2B2B")
        if note:
            draw.text((x + 450, y + 7), note, font=font(12), fill=ORANGE)
        y += h
    draw.line([x, y, x + w, y], fill=GRAY_LINE)
    y += 6
    if limit < len(rows):
        draw.text((x + 8, y + 4), f"……還有 {len(rows) - limit} 筆，都在 Excel 裡",
                  font=font(12), fill="9A9A90")
        y += 28
    draw.text((x + 8, y + 8), "總金額", font=font(15, True), fill=GREEN_DARK)
    draw.text((x + w - 150, y + 6), f"NT$ {stats['total']:,}",
              font=font(19, True), fill=ORANGE)
    return y + 40


def footer(draw, w, h, text="示範作品 · 北大數位工作室"):
    draw.line([40, h - 46, w - 40, h - 46], fill=GRAY_LINE)
    draw.text((40, h - 36), text, font=font(11), fill="9A9A90")
    draw.text((w - 250, h - 36), "＋1 自動成單小幫手", font=font(11), fill="9A9A90")


def build_images(path1, path2, messages, rows, stats, anomalies):
    # 圖一：左原始訊息 / 右成單表
    W = 1600
    img = Image.new("RGB", (W, 3000), CREAM)
    d = ImageDraw.Draw(img)

    d.rectangle([0, 0, W, 92], fill=GREEN_DARK)
    d.text((40, 24), "＋1 自動成單　原始洗版訊息 → 訂單表", font=font(28, True), fill="FFFFFF")
    d.text((W - 300, 36), "北大數位工作室", font=font(16), fill="A8C6BA")

    end_left = draw_messages_panel(d, 40, 122, 700, messages, 22)
    end_right = draw_table_panel(d, 800, 122, 760, rows, stats, 22)
    img = img.crop((0, 0, W, min(3000, int(max(end_left, end_right) + 110))))
    d = ImageDraw.Draw(img)
    footer(d, W, img.height)
    img.save(path1)

    # 圖二：品項彙總 + 異常
    shown_anoms = anomalies
    H2 = 122 + 44 + max(260, len(shown_anoms) * 82) + 90
    W2 = 1600
    img2 = Image.new("RGB", (W2, H2), CREAM)
    d2 = ImageDraw.Draw(img2)
    d2.rectangle([0, 0, W2, 92], fill=GREEN_DARK)
    d2.text((40, 24), "＋1 自動成單　彙總與異常", font=font(28, True), fill="FFFFFF")
    d2.text((W2 - 300, 36), "北大數位工作室", font=font(16), fill="A8C6BA")

    # 左：品項彙總
    x, y = 40, 122
    d2.text((x, y), "③ 品項彙總（直接給廠商）", font=font(20, True), fill=GREEN_DARK)
    y += 44
    d2.rectangle([x, y, x + 720, y + 34], fill=GREEN)
    for label, ox in (("品項", 10), ("單價", 300), ("份數", 400), ("金額", 520)):
        d2.text((x + ox, y + 8), label, font=font(13, True), fill="FFFFFF")
    y += 34
    by_item = {}
    for r in rows:
        by_item.setdefault(r["item"], [0, 0])
        by_item[r["item"]][0] += r["qty"]
        by_item[r["item"]][1] += r["subtotal"]
    for i, (code, (qty, amount)) in enumerate(sorted(by_item.items())):
        h = 46
        if i % 2 == 0:
            d2.rectangle([x, y, x + 720, y + h], fill="F2F6F3")
        d2.text((x + 10, y + 4), f"{code}", font=font(22, True), fill=ORANGE)
        d2.text((x + 50, y + 6), PRODUCTS[code]["name"], font=font(15), fill="2B2B2B")
        d2.text((x + 50, y + 26), PRODUCTS[code]["spec"], font=font(11), fill="9A9A90")
        d2.text((x + 300, y + 10), f"{PRODUCTS[code]['price']}", font=font(15), fill="2B2B2B")
        d2.text((x + 400, y + 10), f"{qty} 份", font=font(15), fill="2B2B2B")
        d2.text((x + 520, y + 10), f"{amount:,}", font=font(15), fill="2B2B2B")
        y += h

    d2.rectangle([x, y, x + 720, y + 44], fill=GREEN_DARK)
    d2.text((x + 10, y + 10), "合計", font=font(15, True), fill="FFFFFF")
    d2.text((x + 400, y + 10), f"{sum(v[0] for v in by_item.values())} 份",
            font=font(15, True), fill="FFFFFF")
    d2.text((x + 520, y + 8), f"NT$ {stats['total']:,}", font=font(16, True), fill="F2C79B")

    # 右：異常
    x2, y2 = 800, 122
    d2.text((x2, y2), f"④ 異常 {len(anomalies)} 則（不硬猜，留給人看）",
            font=font(20, True), fill=GREEN_DARK)
    y2 += 44
    for a in shown_anoms:
        h = 74
        d2.rounded_rectangle([x2, y2, x2 + 760, y2 + h], radius=8,
                             fill="FFFFFF", outline="EADFD3")
        d2.rectangle([x2, y2, x2 + 6, y2 + h], fill=ORANGE)
        d2.text((x2 + 18, y2 + 8), a["type"], font=font(12, True), fill=ORANGE)
        d2.text((x2 + 100, y2 + 8), a["customer"], font=font(12), fill="9A9A90")
        d2.text((x2 + 200, y2 + 8), a["time"], font=font(12), fill="9A9A90")
        line = wrap(d2, a["raw"], font(13), 540)[0]
        d2.text((x2 + 18, y2 + 30), f"「{line}」", font=font(13), fill="2B2B2B")
        d2.text((x2 + 18, y2 + 52), a["issue"], font=font(11), fill="7A7A70")
        y2 += h + 8
    footer(d2, W2, H2)
    img2.save(path2)


PRODUCTS = {}

# ── 主程式 ──────────────────────────────────────────────────────────────
def main():
    sys.stdout.reconfigure(encoding="utf-8")
    cfg = json.loads((BASE / "config.json").read_text(encoding="utf-8"))
    PRODUCTS.update(cfg["products"])

    src = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "group_messages.txt"
    if not src.exists():
        print(f"找不到訊息檔：{src}")
        return 1

    messages = []
    for raw_line in src.read_text(encoding="utf-8").splitlines():
        if not raw_line.strip():
            continue
        parts = raw_line.split("\t")
        if len(parts) >= 3:
            messages.append((parts[0].strip(), parts[1].strip(), "\t".join(parts[2:]).strip()))
        elif len(parts) == 2:
            messages.append((parts[0].strip(), None, parts[1].strip()))
        else:
            messages.append(("--:--", None, raw_line.strip()))

    p = Parser(cfg)
    for time, name, body in messages:
        p.feed(time, name, body)

    rows = merge_entries(p.entries, cfg["products"])
    stats = {
        "customers": len({r["customer"] for r in rows}),
        "total": sum(r["subtotal"] for r in rows),
        "merged": sum(r["merged"] - 1 for r in rows),
        "unparsed": sum(1 for a in p.anomalies if a["type"] == "無法解析"),
    }

    xlsx = BASE / "訂單總表.xlsx"
    build_excel(xlsx, cfg, rows, p.anomalies, stats)

    img1 = BASE / "對照圖_1_訊息轉訂單.png"
    img2 = BASE / "對照圖_2_彙總與異常.png"
    build_images(img1, img2, messages, rows, stats, p.anomalies)

    print(f"{p.total_lines} 則 → {stats['customers']} 位客人、{len(rows)} 筆訂單、"
          f"合併 {stats['merged']} 則重複、{stats['unparsed']} 則無法解析、"
          f"總金額 NT$ {stats['total']:,}")
    print(f"（另有 {p.skipped} 則店長公告自動略過、{len(p.anomalies)} 則列在異常分頁、"
          f"單筆上限 {p.max_qty} 份）")
    print(f"Excel：{xlsx}")
    print(f"對照圖：{img1.name}、{img2.name}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
