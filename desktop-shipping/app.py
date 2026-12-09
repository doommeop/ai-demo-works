# -*- coding: utf-8 -*-
"""
今日出貨單小幫手 · 網頁版（示範作品 · 北大數位工作室）
------------------------------------------------------------
雙擊「開啟操作頁面.bat」→ 瀏覽器打開本機頁面，客戶可以：
  1. 手動建立訂單
  2. 貼上 LINE／WhatsApp／簡訊訊息，自動拆單
  3. 匯入信件（貼上內容或上傳 .eml）
  4. 檢查異常、刪除錯誤資料，按一鍵產出 Excel＋PDF

只綁 127.0.0.1，不對外開 port；資料存在本機 data\\orders.json。
"""

import argparse
import email
import json
import socket
import threading
import time
import uuid
import webbrowser
from datetime import datetime
from email import policy
from pathlib import Path

from flask import Flask, abort, jsonify, render_template, request, send_from_directory

import shipping_helper as sh

BASE = Path(__file__).resolve().parent
DATA_DIR = BASE / "data"
DATA_FILE = DATA_DIR / "orders.json"
KEEP_FIELDS = ("id", "來源", "訂單編號", "姓名", "電話", "地址", "品項", "數量",
               "金額", "下單時間", "原始", "金額來源")

app = Flask(__name__, template_folder="templates")
app.config["JSON_AS_ASCII"] = False


# ------------------------------------------------------------
# 資料存取
# ------------------------------------------------------------
def load_records():
    if not DATA_FILE.exists():
        return []
    try:
        data = json.loads(DATA_FILE.read_text(encoding="utf-8"))
        return [r for r in data if isinstance(r, dict)]
    except Exception:
        return []


def save_records(records):
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    clean = [{k: r.get(k) for k in KEEP_FIELDS} for r in records]
    tmp = DATA_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(clean, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(DATA_FILE)


def new_id():
    return uuid.uuid4().hex[:8]


def next_order_no(prefix, records):
    n = sum(1 for r in records if str(r.get("訂單編號", "")).startswith(prefix)) + 1
    return f"{prefix}-{n:03d}"


def clean_record(raw, records, source, prefix):
    """把前端或解析結果整理成統一格式。"""
    item = str(raw.get("品項") or "").strip()
    qty = raw.get("數量")
    try:
        qty = int(qty) if qty not in (None, "") else None
    except (TypeError, ValueError):
        qty = None
    amount = raw.get("金額")
    try:
        amount = int(float(str(amount).replace(",", ""))) if amount not in (None, "") else None
    except (TypeError, ValueError):
        amount = None
    if amount is None and item in sh.PRICES and qty:
        amount = sh.PRICES[item] * qty
    return {
        "id": raw.get("id") or new_id(),
        "來源": source or raw.get("來源") or "手動",
        "訂單編號": raw.get("訂單編號") or next_order_no(prefix, records),
        "姓名": str(raw.get("姓名") or "").strip(),
        "電話": sh.fmt_phone(raw.get("電話") or ""),
        "地址": str(raw.get("地址") or "").strip(),
        "品項": item,
        "數量": qty,
        "金額": amount,
        "下單時間": str(raw.get("下單時間") or "").strip(),
        "原始": str(raw.get("原始") or "").strip(),
        "金額來源": raw.get("金額來源") or ("手動輸入" if source == "手動" else "系統依單價計算"),
    }


def snapshot():
    records = sh.validate(load_records())
    orders = []
    for r in records:
        orders.append({
            "id": r["id"],
            "來源": r["來源"],
            "訂單編號": r["訂單編號"],
            "姓名": r["姓名"],
            "電話": r["電話"],
            "地址": r["地址"],
            "品項": r["品項"],
            "數量": r["數量"],
            "金額": r["金額"],
            "下單時間": r["下單時間"],
            "行政區": r["行政區"],
            "原始": r["原始"],
            "problems": [{"type": t, "detail": d} for t, d in r["問題"]],
        })
    ok = [r for r in records if not r["問題"]]
    bad = [r for r in records if r["問題"]]
    return {
        "orders": orders,
        "summary": {
            "total": len(records),
            "ok": len(ok),
            "bad": len(bad),
            "boxes": sum(r["數量"] or 0 for r in ok),
            "amount": sum(r["金額"] or 0 for r in ok),
        },
        "prices": sh.PRICES,
        "today": datetime.now().strftime("%Y-%m-%d"),
    }


# ------------------------------------------------------------
# 頁面
# ------------------------------------------------------------
@app.get("/")
def index():
    return render_template("index.html", brand=sh.BRAND, shop=sh.SHOP,
                           prices=sh.PRICES, today=datetime.now().strftime("%Y-%m-%d"),
                           max_qty=sh.MAX_QTY)


@app.get("/api/state")
def api_state():
    return jsonify(snapshot())


# ------------------------------------------------------------
# 新增 / 刪除
# ------------------------------------------------------------
@app.post("/api/add")
def api_add():
    payload = request.get_json(silent=True) or {}
    records = load_records()
    if not str(payload.get("姓名") or "").strip():
        return jsonify({"ok": False, "error": "請填姓名"}), 400
    rec = clean_record(payload, records, payload.get("來源") or "手動", "MAN")
    records.append(rec)
    save_records(records)
    return jsonify({"ok": True, "id": rec["id"], "state": snapshot()})


@app.post("/api/delete")
def api_delete():
    payload = request.get_json(silent=True) or {}
    rid = payload.get("id")
    records = [r for r in load_records() if r.get("id") != rid]
    save_records(records)
    return jsonify({"ok": True, "state": snapshot()})


@app.post("/api/clear")
def api_clear():
    save_records([])
    return jsonify({"ok": True, "state": snapshot()})


@app.post("/api/demo")
def api_demo():
    """載入 orders\\ 裡的示範資料（三種來源合併）。"""
    save_records(load_demo_records())
    return jsonify({"ok": True, "state": snapshot()})


def load_demo_records():
    records = []
    readers = [("官網訂單.csv", sh.read_web, "官網", "WEB"),
               ("LINE訂單.txt", sh.read_line, "LINE", "LINE"),
               ("電話訂單.csv", sh.read_phone, "電話", "TEL")]
    for fname, reader, source, prefix in readers:
        path = sh.ORDERS_DIR / fname
        if not path.exists():
            continue
        for raw in reader(path):
            rec = clean_record(raw, records, source, prefix)
            rec["id"] = new_id()
            records.append(rec)
    return records


def seed_demo_if_empty():
    """第一次開啟（還沒有 data\\orders.json）時，先放示範資料，讓客戶一打開就看到畫面。"""
    if DATA_FILE.exists():
        return
    demo = load_demo_records()
    if demo:
        save_records(demo)


# ------------------------------------------------------------
# 解析預覽 / 匯入
# ------------------------------------------------------------
@app.post("/api/preview/text")
def api_preview_text():
    payload = request.get_json(silent=True) or {}
    text = payload.get("text") or ""
    source = payload.get("source") or "LINE"
    prefix = {"LINE": "LINE", "WhatsApp": "WA", "簡訊": "SMS", "信件": "MAIL"}.get(source, "MSG")
    rows = sh.parse_free_text(text, source, prefix)
    return jsonify({"ok": True, "rows": rows, "lines": len([l for l in text.splitlines() if l.strip()])})


def eml_to_text(data):
    msg = email.message_from_bytes(data, policy=policy.default)
    subject = str(msg.get("subject") or "")
    body = ""
    if msg.is_multipart():
        for part in msg.walk():
            if part.get_content_type() == "text/plain" and not part.get_filename():
                try:
                    body = part.get_content()
                except Exception:
                    body = ""
                break
        if not body:
            for part in msg.walk():
                if part.get_content_type() == "text/html":
                    import re as _re
                    try:
                        body = _re.sub(r"<[^>]+>", " ", part.get_content())
                    except Exception:
                        body = ""
                    break
    else:
        try:
            body = msg.get_content()
        except Exception:
            body = ""
    return subject, body


@app.post("/api/preview/eml")
def api_preview_eml():
    files = request.files.getlist("files")
    if not files:
        return jsonify({"ok": False, "error": "沒有收到 .eml 檔"}), 400
    rows = []
    for f in files:
        subject, body = eml_to_text(f.read())
        text = (subject + "\n" + body).strip()
        parsed = sh.parse_free_text(text, "信件", "MAIL")
        for r in parsed:
            # 主旨、問候語這種沒有姓名／電話／地址的行直接跳過
            if not (r["姓名"] or r["電話"] or r["地址"]):
                continue
            r["原始"] = f"【{f.filename}】{r['原始']}"
            rows.append(r)
    return jsonify({"ok": True, "rows": rows, "files": len(files)})


@app.post("/api/import")
def api_import():
    payload = request.get_json(silent=True) or {}
    rows = payload.get("rows") or []
    source = payload.get("source") or "LINE"
    prefix = {"LINE": "LINE", "WhatsApp": "WA", "簡訊": "SMS", "信件": "MAIL"}.get(source, "MSG")
    records = load_records()
    added = 0
    for raw in rows:
        if not str(raw.get("姓名") or "").strip() and not str(raw.get("電話") or "").strip():
            continue
        rec = clean_record(raw, records, raw.get("來源") or source, prefix)
        rec["id"] = new_id()
        records.append(rec)
        added += 1
    save_records(records)
    return jsonify({"ok": True, "added": added, "state": snapshot()})


# ------------------------------------------------------------
# 產生檔案
# ------------------------------------------------------------
@app.post("/api/generate")
def api_generate():
    t0 = time.time()
    records = sh.validate(load_records())
    if not records:
        return jsonify({"ok": False, "error": "目前沒有訂單，先加入資料再產生"}), 400

    day = datetime.now().strftime("%Y-%m-%d")
    out_dir = sh.OUTPUT_ROOT / day
    out_dir.mkdir(parents=True, exist_ok=True)
    ship_path = out_dir / "今日出貨單.xlsx"
    pick_xlsx = out_dir / "揀貨單.xlsx"
    pick_pdf = out_dir / "揀貨單.pdf"

    stats = sh.build_shipping_xlsx(day, records, ship_path)
    ok, by_item, by_region = sh.picklist_data(records)
    sh.build_picklist_xlsx(day, ok, by_item, by_region, pick_xlsx)
    pdf_path = sh.build_picklist_pdf(day, ok, by_item, by_region, pick_pdf)
    if not pdf_path and pick_pdf.exists():
        pick_pdf.unlink()

    elapsed = time.time() - t0
    files = [{"name": "今日出貨單.xlsx", "label": "今日出貨單（Excel）", "size": ship_path.stat().st_size},
             {"name": "揀貨單.xlsx", "label": "揀貨單（Excel，A4）", "size": pick_xlsx.stat().st_size}]
    if pdf_path:
        files.append({"name": "揀貨單.pdf", "label": "揀貨單（PDF，A4）", "size": pick_pdf.stat().st_size})
    line = (f"正常 {stats['ok']} 筆／異常 {stats['bad']} 筆｜{stats['qty']} 盒、"
            f"NT$ {stats['amount']:,}｜{out_dir}｜{elapsed:.1f}s")
    sh.LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    with sh.LOG_FILE.open("a", encoding="utf-8") as f:
        f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S} | 網頁版 | {line}\n")

    return jsonify({"ok": True, "summary": stats, "files": files, "dir": str(out_dir),
                    "line": line, "elapsed": round(elapsed, 1)})


@app.get("/download/<path:name>")
def download(name):
    day = datetime.now().strftime("%Y-%m-%d")
    folder = sh.OUTPUT_ROOT / day
    if "/" in name or "\\" in name or not (folder / name).exists():
        abort(404)
    return send_from_directory(folder, name, as_attachment=True)


# ------------------------------------------------------------
# 啟動
# ------------------------------------------------------------
def pick_port(start=8765):
    for p in range(start, start + 30):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", p))
                return p
            except OSError:
                continue
    return start


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--no-browser", action="store_true")
    args = parser.parse_args()

    seed_demo_if_empty()
    port = pick_port()
    url = f"http://127.0.0.1:{port}/"
    print("=" * 56)
    print(f"  {sh.SHOP} · 今日出貨單小幫手（{sh.BRAND}）")
    print("=" * 56)
    print(f"  操作頁面：{url}")
    print("  關閉這個黑色視窗，或按 Ctrl+C，就會停止服務。")
    print("=" * 56)

    if not args.no_browser:
        threading.Timer(1.2, lambda: webbrowser.open(url)).start()

    app.run(host="127.0.0.1", port=port, debug=False, use_reloader=False)


if __name__ == "__main__":
    main()
