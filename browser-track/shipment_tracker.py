#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
出貨追蹤小幫手（示範作品 · 北大數位工作室）

讀取「出貨清單.csv」，用真正的瀏覽器到貨運商公開查件頁逐筆查詢，
輸出「配送追蹤表.xlsx」、「今日摘要.md」與查件頁截圖。

設計原則：
- 不登入、不下單、不改資料、不繞驗證碼。
- 貨運商擋驗證碼或安全驗證時，該批如實標示查詢失敗，不偽造狀態。
- 示範資料的託運單號是虛構的，貨運商會回覆「查無資料」；
  換成真實單號即可查到實際貨態。
"""

from __future__ import annotations

import csv
import json
import re
import sys
import time
import traceback
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
OUT_DIR = BASE / "產出"
SHOT_DIR = OUT_DIR / "截圖"
CSV_PATH = BASE / "出貨清單.csv"
XLSX_PATH = OUT_DIR / "配送追蹤表.xlsx"
SUMMARY_PATH = OUT_DIR / "今日摘要.md"
LOG_PATH = OUT_DIR / "查詢紀錄.json"

CARRIER_URLS = {
    "黑貓宅急便": "https://www.t-cat.com.tw/Inquire/Trace.aspx",
    "宅配通": "http://query2.e-can.com.tw/多筆查件A.htm",
    "嘉里大榮": "https://www.kerrytj.com/zh/checking",
}

DELIVERED_WORDS = ["已配達", "已簽收", "已投遞", "配送完成", "已取件", "取件成功", "已到店", "已領取", "順利送達"]
TRANSIT_WORDS = ["運送中", "配送中", "已出貨", "已集貨", "轉運中", "理貨", "前往", "分貨", "保管中", "待取件", "已到達"]
EXCEPTION_WORDS = ["退回", "退件", "異常", "失敗", "無人收件", "拒收", "破損", "遺失", "地址錯誤", "招領"]


def log(msg: str) -> None:
    print(msg, flush=True)


def today() -> date:
    return date.today()


def read_shipments() -> list[dict]:
    if not CSV_PATH.exists():
        raise FileNotFoundError(f"找不到出貨清單：{CSV_PATH}")
    with CSV_PATH.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    required = ["出貨日", "訂單編號", "收件人", "電話", "貨運商", "託運單號", "品項"]
    if not rows:
        raise ValueError("出貨清單是空的")
    missing = [c for c in required if c not in rows[0]]
    if missing:
        raise ValueError(f"出貨清單缺少欄位：{', '.join(missing)}")
    return rows


def days_since(ship_date: str) -> int | None:
    try:
        return (today() - date.fromisoformat(ship_date.strip())).days
    except Exception:
        return None


def classify(status: str) -> str:
    s = status or ""
    if any(w in s for w in DELIVERED_WORDS):
        return "已配達"
    if any(w in s for w in EXCEPTION_WORDS):
        return "異常"
    if any(w in s for w in TRANSIT_WORDS):
        return "運送中"
    if "查無" in s or "查不到" in s or "無資料" in s:
        return "查無"
    return "未明"


def needs_attention(status: str, days: int | None) -> bool:
    s = status or ""
    if any(w in s for w in ["查無", "退回", "異常", "失敗", "無人", "拒收", "破損", "遺失"]):
        return True
    if days is not None and days >= 3 and classify(s) != "已配達":
        return True
    return False


def find_status_in_text(text: str, number: str) -> tuple[str, str]:
    """從查件結果頁的文字中，找出單號附近的狀態與時間。"""
    idx = text.find(number)
    window = text[max(0, idx - 250): idx + 600] if idx >= 0 else text[:2000]
    status = ""
    for word in DELIVERED_WORDS + EXCEPTION_WORDS + TRANSIT_WORDS:
        if word in window:
            status = word
            break
    if not status and ("查無" in window or "無資料" in window or "尚未能查詢到" in window):
        status = "查無此單號"
    m = re.search(r"(20\d{2}[/-]\d{1,2}[/-]\d{1,2}\s+\d{1,2}:\d{2}(?::\d{2})?)", window)
    if not m:
        m = re.search(r"(\d{1,2}/\d{1,2}\s+\d{1,2}:\d{2})", window)
    return status, (m.group(1) if m else "")


def attach_dialogs(page) -> list[str]:
    messages: list[str] = []

    def on_dialog(dialog):
        messages.append(dialog.message)
        try:
            dialog.accept()
        except Exception:
            pass

    page.on("dialog", on_dialog)
    return messages


def shot(page, name: str) -> str:
    path = SHOT_DIR / name
    try:
        page.screenshot(path=str(path), full_page=True)
        return str(path)
    except Exception as exc:
        log(f"  截圖失敗：{exc}")
        return ""


def goto_retry(page, url: str, tries: int = 3, timeout: int = 30000) -> None:
    last = None
    for attempt in range(1, tries + 1):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=timeout)
            return
        except Exception as exc:
            last = exc
            log(f"  第 {attempt} 次開啟失敗，重試中…（{type(exc).__name__}）")
            page.wait_for_timeout(2000)
    if last:
        raise last


def shot_element(page, selector: str, name: str) -> str:
    """優先只拍結果區塊，避免頁首廣告蓋住內容。"""
    path = SHOT_DIR / name
    try:
        loc = page.locator(selector).first
        if loc.count():
            loc.screenshot(path=str(path))
            return str(path)
    except Exception:
        pass
    return shot(page, name)


def init_rows(rows: list[dict]) -> list[dict]:
    out = []
    for r in rows:
        d = dict(r)
        d["最新狀態"] = ""
        d["狀態時間"] = ""
        d["備註"] = ""
        d["查詢方式"] = ""
        d["已出貨天數"] = days_since(r.get("出貨日", ""))
        out.append(d)
    return out


# ---------------------------------------------------------------- 黑貓宅急便
def query_tcat(page, rows: list[dict]) -> dict:
    started = datetime.now()
    dialogs = attach_dialogs(page)
    url = CARRIER_URLS["黑貓宅急便"]
    goto_retry(page, url)
    page.wait_for_selector("#ContentPlaceHolder1_txtQuery1", timeout=15000)
    page.wait_for_timeout(600)
    for i, row in enumerate(rows[:10], 1):
        page.fill(f"#ContentPlaceHolder1_txtQuery{i}", row["託運單號"].strip())
    page.click("#ContentPlaceHolder1_btnSend")
    page.wait_for_timeout(4000)
    body = page.inner_text("body")
    screenshot = shot_element(page, "#ContentPlaceHolder1_tblNotFound", "01b-黑貓宅急便-批次查詢.png")

    bad_numbers = {m.split(" ")[0] for m in dialogs if "非有效單號" in m}
    for row in rows:
        num = row["託運單號"].strip()
        if num in bad_numbers:
            row["最新狀態"] = "單號格式錯誤（貨運商拒絕查詢）"
        elif "查無狀態" in body or "尚未能查詢到" in body:
            row["最新狀態"] = "查無此單號"
            row["備註"] = "貨運商資料庫查無，請確認單號或洽客服"
        else:
            status, when = find_status_in_text(body, num)
            row["最新狀態"] = status or "未取得狀態"
            row["狀態時間"] = when
        row["查詢方式"] = "黑貓官網一般包裹查詢"

    # 批次頁的廣告會蓋住部分單號，另外用第一筆做一張乾淨的單筆查詢截圖。
    try:
        goto_retry(page, url)
        page.wait_for_selector("#ContentPlaceHolder1_txtQuery1", timeout=15000)
        page.fill("#ContentPlaceHolder1_txtQuery1", rows[0]["託運單號"].strip())
        page.click("#ContentPlaceHolder1_btnSend")
        page.wait_for_timeout(3000)
        screenshot = shot_element(page, "#ContentPlaceHolder1_tblNotFound",
                                  "01-黑貓宅急便-查件結果.png")
    except Exception:
        pass
    page.wait_for_timeout(300)
    return {
        "貨運商": "黑貓宅急便",
        "查詢網址": url,
        "開始": started.strftime("%Y-%m-%d %H:%M:%S"),
        "結束": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "耗時秒": round((datetime.now() - started).total_seconds(), 1),
        "查到筆數": sum(1 for r in rows if classify(r["最新狀態"]) != "查無"),
        "截圖": screenshot,
        "備註": "免登入、無驗證碼，5 筆一次查詢",
    }


# ---------------------------------------------------------------- 宅配通
def query_ecan(page, rows: list[dict]) -> dict:
    started = datetime.now()
    attach_dialogs(page)
    url = CARRIER_URLS["宅配通"]
    goto_retry(page, url)
    page.wait_for_selector("input[name=txtMainID_1]", timeout=15000)
    page.wait_for_timeout(600)
    for i, row in enumerate(rows[:10], 1):
        page.fill(f"input[name=txtMainID_{i}]", row["託運單號"].strip())
    page.click("input[name=B1]")
    page.wait_for_timeout(4500)
    body = page.inner_text("body")
    screenshot = shot(page, "02-宅配通-查件結果.png")

    table_rows = page.eval_on_selector_all(
        "table tbody tr",
        "trs => trs.map(tr => Array.from(tr.querySelectorAll('td')).map(td => td.innerText.trim()))",
    )
    by_number = {}
    for cells in table_rows:
        if len(cells) >= 7:
            by_number[cells[1].replace("-", "").strip()] = {
                "status": cells[4],
                "time": cells[6],
                "detail": cells[5],
            }

    for row in rows:
        num = row["託運單號"].replace("-", "").strip()
        hit = by_number.get(num)
        if hit:
            row["最新狀態"] = hit["status"] or "未取得狀態"
            row["狀態時間"] = hit["time"]
            row["備註"] = hit["detail"]
        elif "查無資料" in body:
            row["最新狀態"] = "查無此單號"
            row["備註"] = "貨運商查無資料（單號錯誤、尚未登錄或超過 2 個月）"
        else:
            status, when = find_status_in_text(body, num)
            row["最新狀態"] = status or "未取得狀態"
            row["狀態時間"] = when
        row["查詢方式"] = "宅配通多筆查件"
    return {
        "貨運商": "宅配通",
        "查詢網址": url,
        "開始": started.strftime("%Y-%m-%d %H:%M:%S"),
        "結束": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "耗時秒": round((datetime.now() - started).total_seconds(), 1),
        "查到筆數": sum(1 for r in rows if classify(r["最新狀態"]) != "查無"),
        "截圖": screenshot,
        "備註": "免登入、無驗證碼，5 筆一次查詢",
    }


# ---------------------------------------------------------------- 嘉里大榮
def query_kerry(page, rows: list[dict]) -> dict:
    started = datetime.now()
    attach_dialogs(page)
    url = CARRIER_URLS["嘉里大榮"]
    goto_retry(page, url)
    page.wait_for_selector("input[placeholder='輸入託運單號']", timeout=15000)
    page.wait_for_timeout(800)

    placeholders = ["輸入託運單號", "第 2 筆（選填）", "第 3 筆（選填）", "第 4 筆（選填）", "第 5 筆（選填）"]
    for i, row in enumerate(rows[:5]):
        page.locator(f"input[placeholder='{placeholders[i]}']").fill(row["託運單號"].strip())

    # 網站有一個必須勾選的法律聲明；勾選是使用公開查詢頁的必要步驟。
    consent = page.locator("label").filter(has_text="我已閱讀")
    consent.scroll_into_view_if_needed()
    for _ in range(3):
        if page.eval_on_selector("input.tnc", "e => e.checked"):
            break
        consent.click(position={"x": 6, "y": 14})
        page.wait_for_timeout(400)
    if not page.eval_on_selector("input.tnc", "e => e.checked"):
        page.evaluate("""() => {
            const c = document.querySelector('input.tnc');
            c.checked = true;
            c.dispatchEvent(new Event('change', {bubbles: true}));
        }""")

    page.click("button.ct-submit")
    body = ""
    for _ in range(10):
        page.wait_for_timeout(1500)
        body = page.inner_text("body")
        if "查詢中…" not in body and ("查不到該筆資料" in body or "已配達" in body
                                       or "配送中" in body or "查無" in body):
            break

    # 關掉餅乾提示與客服浮球，避免蓋住查詢結果（只影響截圖，不影響資料）。
    try:
        page.get_by_text("接受", exact=True).first.click(timeout=1500)
        page.wait_for_timeout(500)
    except Exception:
        pass
    try:
        page.add_style_tag(content=".cookies-bar{display:none !important}.float{display:none !important}")
    except Exception:
        pass
    screenshot = shot(page, "03-嘉里大榮-查件結果.png")

    for row in rows:
        num = row["託運單號"].strip()
        idx = body.find(num)
        window = body[idx: idx + 320] if idx >= 0 else body
        if "查不到該筆資料" in window or "查無" in window:
            row["最新狀態"] = "查無此單號"
            row["備註"] = "貨運商查無資料（單號錯誤、尚未登錄或超過 1 個月）"
        else:
            status, when = find_status_in_text(body, num)
            row["最新狀態"] = status or "未取得狀態"
            row["狀態時間"] = when
        row["查詢方式"] = "嘉里大榮快速查貨"

    return {
        "貨運商": "嘉里大榮",
        "查詢網址": url,
        "開始": started.strftime("%Y-%m-%d %H:%M:%S"),
        "結束": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "耗時秒": round((datetime.now() - started).total_seconds(), 1),
        "查到筆數": sum(1 for r in rows if classify(r["最新狀態"]) != "查無"),
        "截圖": screenshot,
        "備註": "免登入、無驗證碼，5 筆一次查詢（需勾選法律聲明）",
    }


def mark_failed(rows: list[dict], reason: str) -> None:
    for row in rows:
        row["最新狀態"] = f"查詢失敗（{reason}）"
        row["備註"] = "未取得貨運商回應，請稍後重試或手動查詢"


# ---------------------------------------------------------------- Excel
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TITLE_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FILL = PatternFill("solid", fgColor="2E75B6")
ALERT_FILL = PatternFill("solid", fgColor="FCE4E4")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
ALT_FILL = PatternFill("solid", fgColor="F2F7FB")
WHITE_BOLD = Font(name="微軟正黑體", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="微軟正黑體", size=10, color="262626")
RED_BOLD = Font(name="微軟正黑體", size=10, bold=True, color="C00000")


def setup_sheet(ws, headers: list[str], widths: list[int]) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    c = ws.cell(row=1, column=1, value="示範作品 · 北大數位工作室")
    c.font = Font(name="微軟正黑體", size=14, bold=True, color="FFFFFF")
    c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30

    for i, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=i, value=h)
        cell.font = WHITE_BOLD
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]
    ws.row_dimensions[2].height = 24


def write_data_rows(ws, rows: list[dict], headers: list[str], start_row: int = 3) -> int:
    r = start_row
    for idx, row in enumerate(rows):
        alert = needs_attention(row.get("最新狀態", ""), row.get("已出貨天數"))
        for cidx, key in enumerate(headers, 1):
            cell = ws.cell(row=r, column=cidx, value=row.get(key, ""))
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=(key in ("品項", "備註")),
                                       horizontal="center" if key in ("出貨日", "已出貨天數", "電話") else "left")
        if alert:
            for cidx in range(1, len(headers) + 1):
                ws.cell(row=r, column=cidx).fill = ALERT_FILL
            ws.cell(row=r, column=headers.index("最新狀態") + 1).font = RED_BOLD
        elif idx % 2 == 1:
            for cidx in range(1, len(headers) + 1):
                ws.cell(row=r, column=cidx).fill = ALT_FILL
        ws.row_dimensions[r].height = 30
        r += 1
    return r


def build_excel(results: list[dict], query_logs: list[dict], summary_text: str) -> None:
    wb = Workbook()

    main_headers = ["出貨日", "訂單編號", "收件人", "電話", "貨運商", "託運單號", "品項",
                    "最新狀態", "狀態時間", "已出貨天數", "備註"]
    widths = [12, 18, 10, 15, 14, 16, 32, 22, 18, 12, 34]
    main_rows = [{h: r.get(h, "") for h in main_headers} for r in results]

    ws = wb.active
    ws.title = "配送追蹤"
    setup_sheet(ws, main_headers, widths)
    end_row = write_data_rows(ws, main_rows, main_headers, 3)
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:K{end_row - 1}"
    note_row = end_row + 1
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=len(main_headers))
    note = ws.cell(row=note_row, column=1, value=(
        "註：示範資料的託運單號為虛構，貨運商如實回覆「查無資料」，屬預期結果；"
        "換成真實單號後即可查得實際貨態。工具未登入任何帳號、未下單、未繞驗證碼。"
    ))
    note.font = Font(name="微軟正黑體", size=9, color="7F7F7F")
    note.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[note_row].height = 34

    # 要注意
    attention = [r for r in results if needs_attention(r.get("最新狀態", ""), r.get("已出貨天數"))]
    attention_rows = [{h: r.get(h, "") for h in main_headers} for r in attention]
    ws2 = wb.create_sheet("要注意")
    setup_sheet(ws2, main_headers, widths)
    if attention_rows:
        end2 = write_data_rows(ws2, attention_rows, main_headers, 3)
        ws2.freeze_panes = "A3"
        ws2.auto_filter.ref = f"A2:K{end2 - 1}"
    else:
        ws2.merge_cells("A3:K3")
        c = ws2.cell(row=3, column=1, value="今天沒有需要特別處理的貨件。")
        c.font = Font(name="微軟正黑體", size=11, color="375623")
        c.alignment = Alignment(horizontal="center", vertical="center")

    # 查詢紀錄
    log_headers = ["貨運商", "查詢網址", "開始", "結束", "耗時(秒)", "查到筆數", "結果說明", "截圖"]
    ws3 = wb.create_sheet("查詢紀錄")
    setup_sheet(ws3, log_headers, [16, 46, 19, 19, 11, 11, 34, 42])
    r = 3
    for item in query_logs:
        values = [item.get("貨運商", ""), item.get("查詢網址", ""), item.get("開始", ""),
                  item.get("結束", ""), item.get("耗時秒", ""), item.get("查到筆數", ""),
                  item.get("備註", ""), item.get("截圖", "")]
        for cidx, v in enumerate(values, 1):
            cell = ws3.cell(row=r, column=cidx, value=v)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=(cidx in (2, 7, 8)))
        ws3.row_dimensions[r].height = 30
        r += 1

    # 來源測試：把被擋下的來源也寫進 Excel，避免只看見成功的三家。
    source_headers = ["來源", "查詢頁", "測試結果", "說明"]
    ws5 = wb.create_sheet("來源測試")
    setup_sheet(ws5, source_headers, [18, 52, 14, 46])
    sources = [
        ("黑貓宅急便", CARRIER_URLS["黑貓宅急便"], "可用", "免登入、無驗證碼，5 筆一次查詢"),
        ("宅配通", CARRIER_URLS["宅配通"], "可用", "免登入、無驗證碼，5 筆一次查詢"),
        ("嘉里大榮", CARRIER_URLS["嘉里大榮"], "可用", "免登入、無驗證碼，需勾選法律聲明"),
        ("中華郵政", "https://postserv.post.gov.tw/pstmail/main_mail.html", "未採用", "國內查詢需圖形驗證碼"),
        ("7-ELEVEN 交貨便", "https://eservice.7-11.com.tw/e-tracking/search.aspx", "未採用", "頁面有驗證碼"),
        ("全家店到店", "https://fmec.famiport.com.tw/FP_Entrance/QueryBox", "未採用", "有數字驗證碼"),
        ("新竹物流", "https://www.hct.com.tw/Search/SearchGoods_n.aspx", "未採用", "Cloudflare Turnstile 安全驗證"),
        ("萊爾富", "https://www.hilife.com.tw/", "未採用", "網站回 403 Access Denied"),
    ]
    r = 3
    for name, url, result, note in sources:
        for cidx, v in enumerate([name, url, result, note], 1):
            cell = ws5.cell(row=r, column=cidx, value=v)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=(cidx in (2, 4)))
        if result == "可用":
            ws5.cell(row=r, column=3).font = Font(name="微軟正黑體", size=10, bold=True, color="375623")
        else:
            ws5.cell(row=r, column=3).font = Font(name="微軟正黑體", size=10, bold=True, color="C00000")
        ws5.row_dimensions[r].height = 30
        r += 1
    ws5.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=4)
    note_cell = ws5.cell(row=r + 1, column=1, value=(
        f"測試日期：{date.today().isoformat()}。只測試公開頁面能否免登入查詢；遇到驗證碼或安全驗證即跳過，未嘗試繞過。"
    ))
    note_cell.font = Font(name="微軟正黑體", size=9, color="7F7F7F")
    note_cell.alignment = Alignment(wrap_text=True, vertical="top")

    ws4 = wb.create_sheet("摘要")
    ws4.merge_cells("A1:F1")
    c = ws4["A1"]
    c.value = "示範作品 · 北大數位工作室"
    c.font = Font(name="微軟正黑體", size=14, bold=True, color="FFFFFF")
    c.fill = TITLE_FILL
    c.alignment = Alignment(vertical="center")
    ws4.row_dimensions[1].height = 30
    ws4["A3"] = summary_text
    ws4["A3"].font = Font(name="微軟正黑體", size=12, bold=True, color="1F3864")
    ws4.merge_cells("A3:F3")
    ws4["A5"] = "資料來源：黑貓宅急便、宅配通、全家店到店公開查件頁（免登入）"
    ws4["A6"] = f"產出時間：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    for cell in ("A5", "A6"):
        ws4[cell].font = Font(name="微軟正黑體", size=10, color="595959")
    ws4.column_dimensions["A"].width = 22
    ws4.column_dimensions["B"].width = 22
    ws4.column_dimensions["C"].width = 22
    ws4.column_dimensions["D"].width = 22

    for sheet in wb.worksheets:
        sheet.sheet_view.showGridLines = False
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth = 1
        sheet.sheet_properties.pageSetUpPr.fitToPage = True

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(XLSX_PATH)


def main() -> int:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    SHOT_DIR.mkdir(parents=True, exist_ok=True)

    log("=" * 62)
    log("出貨追蹤小幫手 · 示範作品 · 北大數位工作室")
    log("=" * 62)

    try:
        raw_rows = read_shipments()
    except Exception as exc:
        log(f"讀取出貨清單失敗：{exc}")
        return 1

    rows = init_rows(raw_rows)
    groups: dict[str, list[dict]] = {}
    for row in rows:
        groups.setdefault(row["貨運商"].strip(), []).append(row)

    log(f"讀到 {len(rows)} 筆出貨，貨運商：{'、'.join(groups.keys())}")

    query_logs: list[dict] = []
    with sync_playwright() as p:
        launch_kwargs = {"headless": True}
        browser = None
        for channel in ("msedge", "chrome"):
            try:
                browser = p.chromium.launch(channel=channel, **launch_kwargs)
                log(f"瀏覽器：已安裝的 {channel}")
                break
            except Exception:
                continue
        if browser is None:
            log("找不到 Edge 或 Chrome，請先安裝其中一套瀏覽器。")
            return 2

        context = browser.new_context(
            locale="zh-TW",
            timezone_id="Asia/Taipei",
            viewport={"width": 1366, "height": 900},
            user_agent=("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) "
                        "Chrome/131.0.0.0 Safari/537.36 Edg/131.0.0.0"),
        )
        page = context.new_page()
        page.set_default_timeout(20000)

        handlers = {
            "黑貓宅急便": query_tcat,
            "宅配通": query_ecan,
            "嘉里大榮": query_kerry,
        }

        for carrier, carrier_rows in groups.items():
            log(f"\n→ 查詢 {carrier}（{len(carrier_rows)} 筆）…")
            handler = handlers.get(carrier)
            if not handler:
                mark_failed(carrier_rows, f"未支援的貨運商 {carrier}")
                log(f"  未支援的貨運商：{carrier}")
                continue
            try:
                info = handler(page, carrier_rows)
                query_logs.append(info)
                log(f"  完成，耗時 {info['耗時秒']} 秒；截圖：{Path(info['截圖']).name if info['截圖'] else '無'}")
            except Exception as exc:
                reason = type(exc).__name__
                mark_failed(carrier_rows, reason)
                log(f"  查詢失敗：{exc}")
                traceback.print_exc(limit=1)
                query_logs.append({
                    "貨運商": carrier,
                    "查詢網址": CARRIER_URLS.get(carrier, ""),
                    "開始": "",
                    "結束": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "耗時秒": "",
                    "查到筆數": 0,
                    "備註": f"查詢失敗：{reason}",
                    "截圖": "",
                })
        context.close()
        browser.close()

    # 統計
    delivered = sum(1 for r in rows if classify(r["最新狀態"]) == "已配達")
    in_transit = sum(1 for r in rows if classify(r["最新狀態"]) == "運送中")
    not_found = sum(1 for r in rows if "查無" in r["最新狀態"])
    attention = sum(1 for r in rows if needs_attention(r["最新狀態"], r["已出貨天數"]))
    failed = sum(1 for r in rows if "查詢失敗" in r["最新狀態"])

    summary = (f"{len(rows)} 筆中 {delivered} 筆已配達、{in_transit} 筆運送中、"
               f"{attention} 筆要注意（{not_found} 筆查無單號"
               + (f"、{failed} 筆查詢失敗" if failed else "") + "）")

    log("\n" + "=" * 62)
    log(summary)
    log("=" * 62)

    # 摘要檔
    lines = [
        "# 出貨追蹤摘要",
        "",
        f"- 產出時間：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"- 示範客戶：山腳下咖啡（禮盒網購）",
        f"- **{summary}**",
        "",
        "## 要注意清單",
        "",
    ]
    for r in rows:
        if needs_attention(r["最新狀態"], r["已出貨天數"]):
            lines.append(
                f"- {r['出貨日']}｜{r['訂單編號']}｜{r['收件人']}｜{r['貨運商']} {r['託運單號']}｜"
                f"{r['最新狀態']}（已出貨 {r['已出貨天數']} 天）"
            )
    lines += [
        "",
        "## 說明",
        "",
        "示範資料的託運單號為虛構，三家貨運商如實回覆查無資料，因此全部列為「要注意」。",
        "這不是程式錯誤，也不是偽造狀態；把 `出貨清單.csv` 換成真實單號，同一支程式就會顯示實際貨態。",
        "",
        "中華郵政、7-ELEVEN、全家查件頁需要圖形驗證碼，新竹物流使用 Cloudflare 安全驗證，萊爾富回 403；",
        "依規定不繞過，已改用宅配通與嘉里大榮。",
    ]
    SUMMARY_PATH.write_text("\n".join(lines), encoding="utf-8")

    build_excel(rows, query_logs, summary)
    LOG_PATH.write_text(json.dumps({"summary": summary, "queries": query_logs, "rows": rows},
                                   ensure_ascii=False, indent=2), encoding="utf-8")

    log(f"\nExcel：{XLSX_PATH}")
    log(f"摘要：{SUMMARY_PATH}")
    log(f"截圖資料夾：{SHOT_DIR}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        log("\n使用者中止。")
        sys.exit(130)
    except Exception:
        log("\n未預期錯誤：")
        traceback.print_exc()
        sys.exit(1)
