# -*- coding: utf-8 -*-
"""P4 電銷後勤 Agent — POC
用法:
  python agent.py morning            晨間簡報 -> output/morning_brief.html
  python agent.py process            處理收件匣內新錄音 (號碼認人 + Gemini 抽取) -> 更新 leads.xlsx 客戶名單
  python agent.py process --watch    監看收件匣, 新檔落地即自動處理; 例外自動彈出歸戶頁
  python agent.py process --mock     用 mock_extractions.json 模擬抽取 (無金鑰可測)
  python agent.py assign             開啟待歸戶頁面 (認不出的錄音: 聽一下、點一下歸戶)
  python agent.py report             當日戰報 -> output/daily_report.html
  python agent.py find <關鍵字>       撈暖名單 (搜興趣主題/提及課程/摘要/已購)

中文口令 (等價別名, 搭配 PowerShell 函式「電銷後勤」使用):
  電銷後勤 執行      = process (認不出的錄音會自動開歸戶頁)
  電銷後勤 今日晨報  = morning
  電銷後勤 日終戰報  = report

收件匣預設 calls/, 用環境變數 AGENT_INBOX 可指向 Google Drive 同步資料夾 (真實進件路徑)。
"""
import json
import os
import shutil
import sys
import urllib.parse
import webbrowser
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl

BASE = Path(__file__).parent
XLSX_PATH = BASE / "leads.xlsx"
LEADS_SHEET = "客戶名單"
COURSE_SHEET = "課程清單"
CALLS_DIR = Path(os.environ.get("AGENT_INBOX", BASE / "calls"))  # 收件匣: 只進不改, 處理時搬走
PROCESSED_DIR = BASE / "processed"
UNMATCHED_DIR = BASE / "unmatched"
OUTPUT_DIR = BASE / "output"
ASSIGN_PORT = 8765
AUDIO_EXTS = {".m4a", ".mp3", ".wav", ".aac", ".ogg", ".flac"}
DO_NOT_CALL = {"拒絕", "勿擾"}

# Gemini 抽取結果欄位 (與 leads.xlsx 客戶名單分頁欄位對應)
EXTRACT_FIELDS = ["狀態", "意向分級", "未成交原因", "異議分類", "興趣主題",
                  "提及興趣課程", "通話重點", "下次追蹤日期", "下次追蹤事由",
                  "承諾事項", "成交課程金額"]

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")


# ---------- leads.xlsx（客戶名單＋課程清單 兩分頁） ----------
def _cell(v):
    """欄值一律轉字串：人工在 Excel 編輯可能把日期/數字存成原生型別。"""
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def _read_sheet(name):
    ws = openpyxl.load_workbook(XLSX_PATH)[name]
    it = ws.iter_rows(values_only=True)
    header = [_cell(h) for h in next(it)]
    return [dict(zip(header, (_cell(v) for v in r)))
            for r in it if any(v not in (None, "") for v in r)]


def load_leads():
    return _read_sheet(LEADS_SHEET)


def load_courses():
    return _read_sheet(COURSE_SHEET)


def save_leads(rows):
    """只重寫客戶名單分頁（課程清單等其他分頁原樣保留）；先寫暫存再覆蓋。"""
    try:
        wb = openpyxl.load_workbook(XLSX_PATH)
        ws = wb[LEADS_SHEET]
        ws.delete_rows(2, ws.max_row)
        header = list(rows[0].keys())
        for r_i, row in enumerate(rows, 2):
            for c_i, h in enumerate(header, 1):
                ws.cell(r_i, c_i, row[h])
        tmp = XLSX_PATH.with_suffix(".tmp")
        wb.save(tmp)
        tmp.replace(XLSX_PATH)
    except PermissionError:
        sys.exit("leads.xlsx 正被開啟（Excel/WPS），無法寫入——請關閉後重跑。")


def recommend_courses(row, courses):
    """依 興趣主題+提及興趣課程 比對課程清單關鍵字，推最多 2 堂未購正課。
    直接點名的課程加重計分；已購/已成交課程排除。"""
    text = row["興趣主題"] + row["提及興趣課程"]
    if not text:
        return ""
    owned = row["已購課程"] + row["成交課程金額"]
    scored = []
    for c in courses:
        if c["類型"] != "正課" or (c["課程名稱"] and c["課程名稱"] in owned):
            continue
        score = 10 if c["課程名稱"] in text else 0
        score += sum(1 for kw in c["關鍵字"].split(",") if kw and kw in text)
        if score:
            scored.append((-score, c["課程名稱"]))
    return "、".join(n for _s, n in sorted(scored)[:2])


# ---------- HTML ----------
def html_page(title, body):
    return f"""<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8">
<title>{title}</title><style>
body{{font-family:"Microsoft JhengHei",sans-serif;max-width:960px;margin:24px auto;padding:0 16px;color:#222}}
h1{{font-size:22px;border-bottom:3px solid #023e84;padding-bottom:8px}}
h2{{font-size:17px;color:#023e84;margin-top:28px}}
table{{border-collapse:collapse;width:100%;font-size:14px}}
th,td{{border:1px solid #ccc;padding:6px 10px;text-align:left;vertical-align:top}}
th{{background:#f0f5fa}}
.tag{{display:inline-block;padding:1px 8px;border-radius:10px;font-size:12px;background:#eee}}
.hi{{background:#ffe3e3}}.mid{{background:#fff3cd}}
.muted{{color:#888;font-size:12px}}
</style></head><body><h1>{title}</h1>{body}
<p class="muted">P4 電銷後勤 Agent POC ｜ 產生時間 {date.today().isoformat()}</p></body></html>"""


def table(rows, cols):
    if not rows:
        return "<p>（無資料）</p>"
    head = "".join(f"<th>{c}</th>" for c in cols)
    body = ""
    for r in rows:
        tds = "".join(f"<td>{r.get(c, '')}</td>" for c in cols)
        body += f"<tr>{tds}</tr>"
    return f"<table><tr>{head}</tr>{body}</table>"


def write_html(name, title, body):
    OUTPUT_DIR.mkdir(exist_ok=True)
    path = OUTPUT_DIR / name
    path.write_text(html_page(title, body), encoding="utf-8")
    print(f"已產出 {path}")
    webbrowser.open(path.as_uri())


# ---------- morning ----------
def cmd_morning():
    today = date.today().isoformat()
    rows = load_leads()
    due = [r for r in rows
           if r["狀態"] not in DO_NOT_CALL and r["狀態"] != "成交"
           and r["下次追蹤日期"] and r["下次追蹤日期"] <= today]
    order = {"高": 0, "中": 1, "低": 2, "": 3}
    due.sort(key=lambda r: order.get(r["意向分級"], 3))
    for r in due:
        r["歷程"] = r["通話摘要"] or "（首次聯繫，尚無紀錄）"
        r["開場線索"] = r["下次追蹤事由"] or ""
    body = f"<p>今日應撥 <b>{len(due)}</b> 位（依意向排序）</p>" + table(
        due, ["姓名", "電話", "來源體驗課", "狀態", "意向分級", "開場線索", "承諾事項", "歷程"])
    write_html("morning_brief.html", f"晨間撥打名單 {today}", body)


# ---------- process ----------
def build_prompt(name, row):
    today = date.today()
    return f"""你是電銷後勤助理。這是課程顧問與學員「{name}」的通話錄音（學員曾參加「{row['來源體驗課']}」）。
今天日期是 {today.isoformat()}（星期{'一二三四五六日'[today.weekday()]}）。
請只輸出一個 JSON 物件，欄位如下（無資料的欄位填空字串，不得編造）：
- 狀態: 只能是 考慮中/成交/拒絕 之一；若音檔空白、損毀或聽不出實際對話，狀態填「無法辨識」且其他欄位全部留空
- 意向分級: 高/中/低
- 未成交原因: 客戶未購買的原因，盡量保留客戶原話；成交則留空
- 異議分類: 價格/時間/內容不對口/自學/信任/家人決策/已有替代/無付費意願 擇一；成交留空
- 興趣主題: 客戶想解決的問題或生活目標（例：幫小孩存教育基金）
- 提及興趣課程: 客戶主動提到有興趣的其他課程名
- 通話重點: 兩句以內的通話摘要
- 下次追蹤日期: YYYY-MM-DD。通話中的相對日期（如「下週三」）請以今天日期換算成絕對日期；
  多個日期取較早者並在通話重點註明；拒絕或未約定則留空
- 下次追蹤事由: 下次聯繫的理由（例：等發薪後再談）
- 承諾事項: 我方（業務）承諾要做的事
- 成交課程金額: 例「短影音變現課 $9800」；未成交留空"""


def gemini_extract(audio_path, name, row):
    from google import genai  # 延後 import：mock 模式不需安裝
    key = os.environ.get("GEMINI_API_KEY") or (
        (BASE / "gemini_key.txt").read_text(encoding="utf-8").strip()
        if (BASE / "gemini_key.txt").exists() else None)
    if not key:
        sys.exit("找不到 Gemini 金鑰：請設環境變數 GEMINI_API_KEY，或把金鑰存成 poc/gemini_key.txt")
    client = genai.Client(api_key=key)
    # 中文檔名會讓上傳的 HTTP 標頭爆 ascii error → 先複製成臨時英文檔名再上傳
    tmp = audio_path.parent / f"_upload_tmp{audio_path.suffix}"
    shutil.copy(audio_path, tmp)
    try:
        audio = client.files.upload(file=str(tmp))
    finally:
        tmp.unlink(missing_ok=True)
    resp = client.models.generate_content(
        model=os.environ.get("GEMINI_MODEL", "gemini-3.5-flash"),
        contents=[audio, build_prompt(name, row)],
        config={"response_mime_type": "application/json"},
    )
    return json.loads(resp.text)


def apply_extraction(row, ext):
    today = date.today().isoformat()
    for f in ["狀態", "意向分級", "未成交原因", "異議分類", "提及興趣課程",
              "下次追蹤日期", "下次追蹤事由", "承諾事項", "成交課程金額"]:
        if ext.get(f):
            row[f] = ext[f]
    if ext.get("興趣主題"):  # 累積不覆蓋：舊情報仍有價值
        row["興趣主題"] = (row["興趣主題"] + "、" if row["興趣主題"] else "") + ext["興趣主題"] \
            if ext["興趣主題"] not in row["興趣主題"] else row["興趣主題"]
    summary = ext.get("通話重點", "")
    row["通話摘要"] = (row["通話摘要"] + "｜" if row["通話摘要"] else "") + f"[{today}] {summary}"
    row["最近通話日期"] = today
    row["撥打次數"] = str(int(row["撥打次數"] or 0) + 1)
    if row["狀態"] in DO_NOT_CALL:  # 勿擾：清空排程
        row["下次追蹤日期"] = ""
        row["下次追蹤事由"] = ""
    if row["狀態"] == "成交":
        row["會員狀態"] = "是"
        row["下次追蹤日期"] = ""
    # 情報更新後同步刷新推薦課程（存回名單＝戰報與名單天然同步）
    row["推薦課程"] = recommend_courses(row, load_courses())
    return row


def digits(s):
    return "".join(c for c in s if c.isdigit())


def audio_files(d):
    if not d.exists():
        return []
    return [p for p in sorted(d.iterdir()) if p.suffix.lower() in AUDIO_EXTS]


def match_lead(path, rows):
    """檔名認人：來電號碼比對名單電話欄（Android 通話錄音檔名天生帶對方號碼）。
    回傳命中列清單：1 筆=唯一命中；0 筆=查無；>1 筆=一號多人須人工。
    舊格式 call_NN_姓名 以姓名備援（mock 檔相容）。"""
    stem_digits = digits(path.stem)
    hits = [r for r in rows
            if digits(r["電話"]) and digits(r["電話"]) in stem_digits]
    if hits:
        return hits
    parts = path.stem.split("_", 2)
    name = parts[2] if len(parts) == 3 else path.stem
    return [r for r in rows if r["姓名"] == name]


def archive_name(path, row):
    """歸檔檔名 姓名_電話_錄音時間戳；時間取檔案 mtime（同人同日兩通靠它區分）。"""
    ts = datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y%m%d_%H%M")
    return f"{row['姓名']}_{digits(row['電話'])}_{ts}{path.suffix.lower()}"


def handle_audio(path, rows, forced_row=None):
    """單檔管線：認人 → Gemini 解讀 → 寫 CSV → 改名歸檔。回傳 done/unmatched/failed。"""
    hits = [forced_row] if forced_row is not None else match_lead(path, rows)
    if len(hits) != 1:
        UNMATCHED_DIR.mkdir(exist_ok=True)
        shutil.move(str(path), UNMATCHED_DIR / path.name)
        why = "查無對應客戶" if not hits else f"號碼對到 {len(hits)} 人"
        print(f"⚠ {path.name}：{why} → unmatched/")
        return "unmatched"
    row = hits[0]
    if path.stat().st_size < 10_000:  # 壞檔/空檔擋在上傳前：實測 0 byte 檔 Gemini 不報錯反而編造內容
        print(f"✗ {path.name} 疑似損毀或空白（{path.stat().st_size} bytes），不處理；CSV 不動、檔留原位")
        return "failed"
    try:
        ext = gemini_extract(path, row["姓名"], row)
    except Exception as e:  # 壞檔/API 失敗：檔案留原位可重試，CSV 不動
        print(f"✗ {path.name} 處理失敗：{e}")
        return "failed"
    if ext.get("狀態") not in ("考慮中", "成交", "拒絕"):  # 防編造第二層：聽不出對話就不寫表
        print(f"✗ {path.name} 抽取結果無有效狀態（{ext.get('狀態')!r}），不寫入；檔留原位待人工")
        return "failed"
    apply_extraction(row, ext)
    PROCESSED_DIR.mkdir(exist_ok=True)
    dst = PROCESSED_DIR / archive_name(path, row)
    i = 1
    while dst.exists():  # 同分鐘撞名時加序號，絕不覆蓋既有錄音
        i += 1
        dst = dst.with_name(f"{Path(archive_name(path, row)).stem}_{i}{path.suffix.lower()}")
    shutil.move(str(path), dst)
    save_leads(rows)
    print(f"✓ {row['姓名']}：{row['狀態']}（意向{row['意向分級'] or '—'}）"
          f" 下次追蹤 {row['下次追蹤日期'] or '—'}")
    return "done"


def cmd_process(mock=False):
    rows = load_leads()

    if mock:
        done = 0
        mocks = json.loads((BASE / "mock_extractions.json").read_text(encoding="utf-8"))
        for name, ext in mocks.items():
            row = next((r for r in rows if r["姓名"] == name), None)
            if row is None:
                print(f"⚠ 「{name}」不在名單中 → 待人工歸戶")
                continue
            apply_extraction(row, ext)
            done += 1
            print(f"✓ {name}：{row['狀態']}（意向{row['意向分級'] or '—'}）"
                  f" 下次追蹤 {row['下次追蹤日期'] or '—'}")
        if done:
            save_leads(rows)
            print(f"\n完成 {done} 通，名單已更新。")
        return

    files = audio_files(CALLS_DIR)
    if not files:
        print(f"{CALLS_DIR} 沒有待處理的錄音。")
        return
    results = [handle_audio(p, rows) for p in files]
    if "unmatched" in results:
        print("\n有認不出的錄音 → 開啟歸戶頁面")
        cmd_assign()


# ---------- 歸戶網頁（例外處理：聽一下、點一下） ----------
def make_assign_server(timeout=None):
    from http.server import HTTPServer, SimpleHTTPRequestHandler
    UNMATCHED_DIR.mkdir(exist_ok=True)

    class Handler(SimpleHTTPRequestHandler):
        def __init__(self, *a, **kw):
            # 根目錄=unmatched/：<audio> 的檔案伺服直接交給 SimpleHTTPRequestHandler
            super().__init__(*a, directory=str(UNMATCHED_DIR), **kw)

        def log_message(self, *a):
            pass

        def do_GET(self):
            if self.path.startswith("/assign?"):
                q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
                fname = q.get("f", [""])[0]
                name = q.get("name", [""])[0]
                rows = load_leads()
                row = next((r for r in rows if r["姓名"] == name), None)
                path = UNMATCHED_DIR / fname
                if row is not None and path.exists():
                    handle_audio(path, rows, forced_row=row)  # 同步跑 Gemini，頁面等它跑完
                self.send_response(303)
                self.send_header("Location", "/")
                self.end_headers()
            elif self.path in ("/", "/index.html"):
                self.send_page()
            else:
                super().do_GET()

        def send_page(self):
            files = audio_files(UNMATCHED_DIR)
            rows = load_leads()
            today = date.today().isoformat()

            def digit_runs(stem):
                return "".join(c if c.isdigit() else " " for c in stem).split()

            def tail_sim(phone, runs):
                """電話與檔名各數字段的最長共同尾碼位數（號碼打錯/格式異常時仍能靠攏）。"""
                best = 0
                for run in runs:
                    n = 0
                    for a, b in zip(reversed(phone), reversed(run)):
                        if a != b:
                            break
                        n += 1
                    best = max(best, n)
                return best

            if not files:
                body = "<p>✅ 沒有待歸戶的錄音。</p>"
            else:
                body = ""
                for p in files:
                    runs = digit_runs(p.stem)
                    scored = []
                    for r in rows:
                        s = tail_sim(digits(r["電話"]), runs)
                        s = s if s >= 4 else 0  # 尾碼至少 4 位相同才算「號碼相近」
                        due = (r["下次追蹤日期"] and r["下次追蹤日期"] <= today
                               and r["狀態"] not in DO_NOT_CALL and r["狀態"] != "成交")
                        active = (0 if r["狀態"] == "考慮中"
                                  else 1 if r["狀態"] in ("", "未撥") else 2)
                        scored.append(((-s, 0 if due else 1, active), r, s, due))
                    scored.sort(key=lambda t: t[0])
                    items = ""
                    for _key, r, s, due in scored:
                        badge = (f"　<b>⭐號碼尾{s}碼同</b>" if s else "") + ("　<b>📅今日應撥</b>" if due else "")
                        items += (f'<li style="margin:6px 0">'
                                  f'<a class="tag" style="text-decoration:none" '
                                  f'href="/assign?f={urllib.parse.quote(p.name)}'
                                  f'&name={urllib.parse.quote(r["姓名"])}">'
                                  f'{r["姓名"]}</a>　{r["電話"]}｜{r["狀態"] or "未撥"}{badge}</li>')
                    body += (f"<h2>{p.name}</h2>"
                             f'<audio controls style="width:100%" '
                             f'src="/{urllib.parse.quote(p.name)}"></audio>'
                             f"<p>這通是誰？點姓名歸戶（點下去會解讀並寫入名單）。"
                             f"依可能性排序：⭐號碼與來電相近 → 📅今日應撥 → 進行中 → 其他"
                             f"（⭐只在號碼尾碼吻合時出現）：</p>"
                             f"<ol>{items}</ol>")
            out = html_page(f"待歸戶錄音（{len(files)} 筆）", body).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(out)))
            self.end_headers()
            self.wfile.write(out)

    srv = HTTPServer(("127.0.0.1", ASSIGN_PORT), Handler)
    if timeout:
        srv.timeout = timeout
    return srv


def cmd_assign():
    if not audio_files(UNMATCHED_DIR):
        print("沒有待歸戶的錄音。")
        return
    srv = make_assign_server(timeout=2)
    url = f"http://127.0.0.1:{ASSIGN_PORT}/"
    print(f"歸戶頁面 {url}（全部歸戶完自動結束，Ctrl+C 可中止）")
    webbrowser.open(url)
    try:
        while audio_files(UNMATCHED_DIR):
            srv.handle_request()
        srv.timeout = 1  # 多接幾個請求：轉址回來的「已清空」頁與 favicon 等零星請求
        for _ in range(5):
            srv.handle_request()
        print("待歸戶已清空。")
    except KeyboardInterrupt:
        print("\n已中止。")


def cmd_watch():
    srv = make_assign_server(timeout=3)  # 輪詢空檔兼收歸戶頁點擊，單執行緒即可
    url = f"http://127.0.0.1:{ASSIGN_PORT}/"
    print(f"watch 模式：監看 {CALLS_DIR}（Ctrl+C 結束）｜歸戶頁 {url}")
    sizes, failed, opened = {}, set(), False
    try:
        while True:
            for p in audio_files(CALLS_DIR):
                if p in failed:
                    continue
                size = p.stat().st_size
                if sizes.get(p) != size:  # 雲端同步可能只寫到一半：大小連續兩輪不變才處理
                    sizes[p] = size
                    continue
                sizes.pop(p, None)
                result = handle_audio(p, load_leads())
                if result == "failed":
                    failed.add(p)  # 本次執行不重試避免熱迴圈；重啟 watch 即重試
                if result == "unmatched" and not opened:
                    webbrowser.open(url)  # 首次出現例外時自動彈頁，之後同頁累加
                    opened = True
            srv.handle_request()  # timeout 3 秒＝輪詢間隔
    except KeyboardInterrupt:
        print("\nwatch 已停止。")


# ---------- report ----------
def cmd_report():
    today = date.today().isoformat()
    tomorrow = (date.today() + timedelta(days=1)).isoformat()
    rows = load_leads()
    called = [r for r in rows if r["最近通話日期"] == today]

    intent = {}
    for r in called:
        k = r["狀態"] or "未知"
        intent[k] = intent.get(k, 0) + 1
    intent_html = "".join(f'<span class="tag">{k} × {v}</span>　' for k, v in intent.items())

    reasons = [r for r in called if r["未成交原因"]]
    reason_html = table(reasons, ["姓名", "異議分類", "未成交原因", "興趣主題", "推薦課程"])

    follow = [r for r in rows if r["下次追蹤日期"] == tomorrow]
    follow_html = table(follow, ["姓名", "電話", "下次追蹤事由", "承諾事項"])

    deals = [r for r in called if r["狀態"] == "成交"]
    deal_html = table(deals, ["姓名", "成交課程金額"])

    pending = [p.name for p in audio_files(UNMATCHED_DIR)]
    pend_html = ("<ul>" + "".join(f"<li>{n}</li>" for n in pending) + "</ul>"
                 "<p>執行 <code>python agent.py assign</code> 開啟歸戶頁面處理</p>"
                 if pending else "<p>（無）</p>")

    body = (f"<p>今日撥打 <b>{len(called)}</b> 通　{intent_html}</p>"
            f"<h2>成交</h2>{deal_html}"
            f"<h2>未成交原因彙總（市場情報）</h2>{reason_html}"
            f"<h2>明日追蹤清單</h2>{follow_html}"
            f"<h2>待歸戶錄音</h2>{pend_html}")
    write_html("daily_report.html", f"當日戰報 {today}", body)


# ---------- find ----------
def cmd_find(keyword):
    hits = [r for r in load_leads()
            if keyword in (r["興趣主題"] + r["提及興趣課程"] + r["通話摘要"] + r["已購課程"])]
    print(f"「{keyword}」暖名單：{len(hits)} 位")
    for r in hits:
        print(f"  {r['姓名']}｜{r['狀態'] or '未撥'}｜意向{r['意向分級'] or '—'}"
              f"｜{r['興趣主題'] or r['提及興趣課程']}｜下次追蹤 {r['下次追蹤日期'] or '—'}")


ALIASES = {"執行": "process", "今日晨報": "morning", "日終戰報": "report"}  # 中文口令（demo/非工程師用）

if __name__ == "__main__":
    args = sys.argv[1:]
    cmd = args[0] if args else ""
    cmd = ALIASES.get(cmd, cmd)
    if cmd == "morning":
        cmd_morning()
    elif cmd == "process" and "--watch" in args:
        cmd_watch()
    elif cmd == "process":
        cmd_process(mock="--mock" in args)
    elif cmd == "assign":
        cmd_assign()
    elif cmd == "report":
        cmd_report()
    elif cmd == "find" and len(args) > 1:
        cmd_find(args[1])
    else:
        print(__doc__)
