#!/usr/bin/env python3
"""Excel-CSV-Converter - Excelを投げて、列ごとに「カット／空白削除／Round」を選んでCSVでDLする。
ODBC等の外部接続は実行しない。シートに保存されている値だけを読む。
標準ライブラリ + openpyxl のみで動作する軽量アプリ。
"""
import csv
import hashlib
import io
import json
import os
import re
import secrets
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import openpyxl

APP_VERSION = "1.3"
PORT = int(os.environ.get("PORT", "8080"))
DATA_DIR = os.environ.get("DATA_DIR", "/data")
UPLOAD_DIR = os.path.join(DATA_DIR, "uploads")
SETTINGS_PATH = os.path.join(DATA_DIR, "settings.json")
try:
    os.makedirs(UPLOAD_DIR, exist_ok=True)
except Exception:
    pass  # 保存先に問題がある場合は起動はさせて、画面の権限チェックで知らせる

# token -> {"path":..., "filename":...}
FILES = {}

SPACE_CHARS = " \t\r\n\u3000"  # 半角スペース/タブ/全角スペース


def col_letter(idx):
    """1始まりの列番号 -> A, B, ... AA ..."""
    s = ""
    while idx > 0:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


def data_status():
    """保存先 /data の権限チェック。書き込み可否（実書込みで確認）と、
    ボリューム割り当ての有無（/proc/mounts で /data がマウント点か）を返す。"""
    writable = False
    probe = os.path.join(DATA_DIR, ".ecc_probe")
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        with open(probe, encoding="utf-8") as f:
            writable = f.read() == "ok"
        os.remove(probe)
    except Exception:
        writable = False
    mounted = False
    try:
        with open("/proc/mounts", encoding="utf-8") as f:
            for line in f:
                parts = line.split()
                if len(parts) >= 2 and parts[1] == DATA_DIR:
                    mounted = True
                    break
    except Exception:
        pass
    return {"data_dir": DATA_DIR, "writable": writable, "mounted": mounted}


def load_settings():
    try:
        with open(SETTINGS_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_settings(data):
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
    except Exception:
        pass


def header_signature(headers):
    return hashlib.sha256("\x1f".join(str(h) for h in headers).encode("utf-8")).hexdigest()[:16]


def strip_spaces(value, all_spaces=False):
    """空白削除: スペースだけのセルは空欄に。前後の空白も除去。
    all_spaces=True のときはセル内の空白も全部消す。"""
    if not isinstance(value, str):
        return value
    if all_spaces:
        return re.sub(r"[ \u3000\t]", "", value)
    return value.strip(SPACE_CHARS)


def round_excel(value, digits=2):
    """ExcelのROUND互換（四捨五入・0方向でない通常の半上げ）。数値でなければそのまま。"""
    if isinstance(value, bool) or value is None:
        return value
    if isinstance(value, (int, float)):
        num = Decimal(str(value))
    elif isinstance(value, str):
        try:
            num = Decimal(value.strip())
        except InvalidOperation:
            return value
    else:
        return value
    q = Decimal(1).scaleb(-digits)  # 10^-digits
    r = num.quantize(q, rounding=ROUND_HALF_UP)
    if r == r.to_integral_value():
        return int(r)
    return float(r)


def fmt_csv_value(v):
    if v is None:
        return ""
    if isinstance(v, float):
        # 6.0 のような値は 6 と出す。1.5 は 1.5 のまま
        if v == int(v) and abs(v) < 1e15:
            return str(int(v))
        return repr(v)
    return str(v)


def read_sheet(path, sheet_name=None):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        return wb.sheetnames, ws.title, rows
    finally:
        wb.close()


def parse_multipart(body, content_type):
    """最小限の multipart/form-data パーサ。{name: (filename, bytes)} / {name: str} を返す。"""
    m = re.search(r"boundary=(.+)", content_type)
    if not m:
        return {}
    boundary = m.group(1).strip().strip('"').encode()
    parts = {}
    for chunk in body.split(b"--" + boundary):
        chunk = chunk.strip(b"\r\n")
        if not chunk or chunk == b"--":
            continue
        if chunk.endswith(b"--"):
            chunk = chunk[:-2].rstrip(b"\r\n")
        head, _, data = chunk.partition(b"\r\n\r\n")
        head_text = head.decode("utf-8", "replace")
        name_m = re.search(r'name="([^"]+)"', head_text)
        if not name_m:
            continue
        name = name_m.group(1)
        file_m = re.search(r'filename="([^"]*)"', head_text)
        if data.endswith(b"\r\n"):
            data = data[:-2]
        if file_m:
            parts[name] = (file_m.group(1), data)
        else:
            parts[name] = data.decode("utf-8", "replace")
    return parts


INDEX_HTML = r"""<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Excel-CSV-Converter</title>
<style>
  * { box-sizing: border-box; }
  body { margin:0; font-family:"Hiragino Kaku Gothic ProN","Noto Sans JP",sans-serif; background:#f4f5f7; color:#222; }
  header { background:#fff; border-bottom:1px solid #ddd; padding:14px 20px; }
  header h1 { margin:0; font-size:20px; }
  header p { margin:4px 0 0; color:#666; font-size:13px; }
  main { max-width:1180px; margin:18px auto; padding:0 14px 40px; }
  .card { background:#fff; border:1px solid #ddd; border-radius:8px; padding:16px; margin-bottom:16px; }
  .card h2 { margin:0 0 10px; font-size:16px; }
  .hint { color:#666; font-size:13px; }
  button { background:#1f6f43; color:#fff; border:none; border-radius:6px; padding:9px 18px; font-size:14px; cursor:pointer; }
  button:hover { background:#185936; }
  button.sub { background:#fff; color:#1f6f43; border:1px solid #1f6f43; padding:5px 10px; font-size:12px; }
  input[type=text], input[type=number], select { padding:6px 8px; border:1px solid #bbb; border-radius:5px; font-size:13px; }
  .tablewrap { overflow:auto; max-height:480px; border:1px solid #ddd; border-radius:6px; }
  table { border-collapse:collapse; font-size:12.5px; white-space:nowrap; }
  th, td { border:1px solid #e2e2e2; padding:5px 8px; text-align:left; }
  thead th { background:#eef3f0; position:sticky; top:0; z-index:2; }
  tr.oprow th { background:#fbfbf7; position:sticky; top:33px; z-index:2; }
  td.spaceonly { background:#fff3cd; }
  td.badnum { background:#fde2e2; }
  .op { width:118px; }
  .ops { display:flex; gap:8px; flex-wrap:wrap; margin:10px 0; align-items:center; }
  #dlBtn { font-size:16px; padding:12px 28px; }
  .msg { color:#1f6f43; font-size:13px; min-height:18px; }
</style></head>
<body>
<header><h1>Excel-CSV-Converter</h1>
<p>Excelを投げて、列ごとに「カット／空白削除／Round」を選んで、CSVでダウンロードします。ODBC等の外部接続は実行せず、保存されている値だけを使います。</p></header>
<main>
  <div class="card">
    <details>
      <summary style="cursor:pointer;font-size:16px;font-weight:bold">使い方（開いて読んでください）</summary>
      <div style="font-size:14px;line-height:1.9;margin-top:8px">
        <p><b>やることは3つだけです。</b></p>
        <ol>
          <li><b>Excelファイルを選ぶ</b>（下の「1.」の枠にドラッグ＆ドロップ、またはクリックして選択）。選んだ瞬間に中身が表で表示されます。</li>
          <li><b>列ごとに処理を選ぶ</b>（「2.」の表の一番上の行にあるプルダウン）。迷ったら下の「一括」ボタンでOKです。</li>
          <li><b>「CSVをダウンロード」ボタンを押す</b>（「3.」）。CSVが保存されます。終わりです。</li>
        </ol>
        <p><b>プルダウンの意味</b></p>
        <ul>
          <li><b>そのまま</b> … 何もしない</li>
          <li><b>カット（列を削除）</b> … その列をCSVに入れない</li>
          <li><b>空白を削除</b> … スペースだけが入ったセルを空っぽにする。前後の余分なスペースも取る</li>
          <li><b>Round</b> … 5.999999… のような数値を小数2桁に丸める（5.99999… → 6）</li>
          <li><b>空白削除＋Round</b> … 両方やる</li>
        </ul>
        <p><b>色の意味（プレビューの表）</b></p>
        <ul>
          <li><span style="background:#fff3cd;padding:1px 6px">黄色</span> … スペースだけのセル。「空白を削除」を選ぶと空っぽになります</li>
          <li><span style="background:#fde2e2;padding:1px 6px">赤</span> … 5.99999… のように化けた数値。「Round」を選ぶと直ります</li>
        </ul>
        <p><b>覚えておくこと</b></p>
        <ul>
          <li>列の選択は<b>自動で記憶</b>されます。同じ形式のExcelなら、次回は選ぶ手間なしでいきなりダウンロードできます</li>
          <li>元のExcelファイルは変更されません。ODBC等の外部接続も実行しません（Excelで最後に保存した時点の値を使います）</li>
          <li>CSVの文字コードは初期値「UTF-8（BOM付き）」のままで大抵OKです。取り込む先で文字化けしたら「Shift_JIS」に変えてください</li>
          <li>特定の行を消したいときは「削除する行」にExcelの行番号を書きます（例: 3,5-7）。見出しの1行目は消せません</li>
        </ul>
      </div>
    </details>
  </div>
  <div class="card">
    <h2>1. Excelファイル</h2>
    <div id="dataStatus" style="font-size:13px;padding:9px 12px;border-radius:6px;margin-bottom:10px;background:#eef3f0">保存先を確認中…</div>
    <div id="dropzone" style="border:2px dashed #1f6f43;border-radius:8px;padding:22px;text-align:center;background:#f2f8f4;cursor:pointer;margin-bottom:10px">
      <div style="font-size:15px">ここにExcelファイルをドラッグ＆ドロップ</div>
      <div class="hint">またはクリックしてファイルを選ぶ（.xlsx / .xlsm）</div>
      <div id="dropName" style="font-size:13px;color:#1f6f43;margin-top:6px"></div>
    </div>
    <input type="file" id="file" accept=".xlsx,.xlsm" style="display:none">
    <select id="sheet" style="display:none"></select>
    <span class="msg" id="loadMsg"></span>
    <p class="hint">1行目を見出しとして扱います。同じ見出し構成のファイルでは、前回の列の選択が自動で復元されます。</p>
  </div>
  <div class="card" id="opCard" style="display:none">
    <h2>2. 列ごとの処理を選ぶ</h2>
    <div class="ops">
      <span class="hint">一括:</span>
      <button class="sub" data-bulk="keep">全部そのまま</button>
      <button class="sub" data-bulk="strip">文字の列は全部 空白削除</button>
      <button class="sub" data-bulk="round">数値の列は全部 Round</button>
    </div>
    <div class="ops">
      <label>削除する行（Excelの行番号、カンマ区切り・範囲可。例: 3,5-7） <input type="text" id="cutRows" size="18" placeholder="なし"></label>
      <label>Roundの小数桁 <input type="number" id="digits" value="2" min="0" max="10" style="width:60px"></label>
      <label>空白削除でセル内の空白も全部消す <input type="checkbox" id="allSpaces"></label>
      <label>CSV文字コード
        <select id="encoding"><option value="utf8bom">UTF-8（BOM付き）</option><option value="sjis">Shift_JIS</option><option value="utf8">UTF-8</option></select>
      </label>
    </div>
    <p class="hint">プレビュー: <span style="background:#fff3cd;padding:1px 6px">黄色</span> = スペースだけのセル ／ <span style="background:#fde2e2;padding:1px 6px">赤</span> = 5.99999… のように小数部が 9 や 0 の連続になっている数値（Round候補）</p>
    <div class="tablewrap"><table id="preview"></table></div>
  </div>
  <div class="card" id="dlCard" style="display:none">
    <h2>3. ダウンロード</h2>
    <button id="dlBtn">CSVをダウンロード</button>
    <span class="msg" id="dlMsg"></span>
  </div>
</main>
<script>
let token = null, columns = [];
const $ = id => document.getElementById(id);

fetch("/api/health").then(r => r.json()).then(h => {
  const el = $("dataStatus"), d = h.data || {};
  if (d.writable && d.mounted) {
    el.style.background = "#e3f2e7"; el.style.color = "#1f6f43";
    el.textContent = "保存先チェック: OK（書き込み可・フォルダ割り当てあり）。列の選択は記憶され、更新しても消えません。";
  } else if (d.writable && !d.mounted) {
    el.style.background = "#fff3cd"; el.style.color = "#7a5b00";
    el.innerHTML = "保存先チェック: 書き込みはできますが、<b>フォルダ割り当てがありません</b>。このままでも使えますが、コンテナを作り直す（更新する）と<b>列の選択の記憶が消えます</b>。残したい場合は docker-compose に <code>/volume1/docker/excel-csv-converter/data:/data</code> を追加してください。";
  } else {
    el.style.background = "#fde2e2"; el.style.color = "#8a1f1f";
    el.innerHTML = "保存先チェック: <b>" + escapeHtml(d.data_dir || "/data") + " に書き込めません</b>。列の選択が記憶されません。フォルダの権限、または docker-compose の <code>/volume1/docker/excel-csv-converter/data:/data</code> の割り当てを確認してください。";
  }
}).catch(() => { $("dataStatus").textContent = "保存先チェック: 取得できませんでした"; });

async function loadFile(sheet) {
  const f = $("file").files[0];
  if (!f) return;
  const fd = new FormData();
  fd.append("file", f);
  if (sheet) fd.append("sheet", sheet);
  if (token) fd.append("token", token);
  $("loadMsg").textContent = "読み込み中…";
  const res = await fetch("/api/preview", { method:"POST", body: fd });
  const data = await res.json();
  if (!res.ok) { $("loadMsg").textContent = data.error || "読み込み失敗"; return; }
  token = data.token; columns = data.columns;
  const sel = $("sheet");
  sel.innerHTML = data.sheets.map(s => `<option ${s===data.sheet?"selected":""}>${s}</option>`).join("");
  sel.style.display = data.sheets.length > 1 ? "" : "none";
  $("loadMsg").textContent = `${data.sheet}: ${data.columns.length}列 × データ${data.row_count}行`;
  renderPreview(data);
  $("opCard").style.display = ""; $("dlCard").style.display = "";
}
$("file").addEventListener("change", () => { token = null; $("dropName").textContent = $("file").files[0] ? $("file").files[0].name : ""; loadFile(); });
const dz = $("dropzone");
dz.addEventListener("click", () => $("file").click());
["dragenter","dragover"].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.style.background = "#dcefe2"; }));
["dragleave","drop"].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.style.background = "#f2f8f4"; }));
dz.addEventListener("drop", e => {
  const f = e.dataTransfer.files && e.dataTransfer.files[0];
  if (!f) return;
  if (!/\.(xlsx|xlsm)$/i.test(f.name)) { $("loadMsg").textContent = "対応形式は .xlsx / .xlsm です"; return; }
  const dt = new DataTransfer(); dt.items.add(f);
  $("file").files = dt.files;
  $("file").dispatchEvent(new Event("change"));
});
// 画面のどこにもドロップできるように（ブラウザがファイルを開いてしまうのを防ぐ）
["dragover","drop"].forEach(ev => window.addEventListener(ev, e => e.preventDefault()));
$("sheet").addEventListener("change", e => loadFile(e.target.value));

function renderPreview(data) {
  const t = $("preview");
  let h = "<thead><tr><th>行</th>" + data.columns.map((c,i) =>
    `<th>${c.letter}<br>${escapeHtml(c.header)}</th>`).join("") + "</tr>";
  h += '<tr class="oprow"><th>処理</th>' + data.columns.map((c,i) =>
    `<th><select class="op" data-col="${i}">
       <option value="keep" ${c.saved_op==="keep"?"selected":""}>そのまま</option>
       <option value="cut" ${c.saved_op==="cut"?"selected":""}>カット（列を削除）</option>
       <option value="strip" ${c.saved_op==="strip"?"selected":""}>空白を削除</option>
       <option value="round" ${c.saved_op==="round"?"selected":""}>Round</option>
       <option value="strip_round" ${c.saved_op==="strip_round"?"selected":""}>空白削除＋Round</option>
     </select></th>`).join("") + "</tr></thead><tbody>";
  data.preview.forEach((row, ri) => {
    h += `<tr><td>${ri+2}</td>` + row.map((v,i) => {
      const cls = v.space_only ? "spaceonly" : (v.bad_num ? "badnum" : "");
      return `<td class="${cls}">${escapeHtml(v.text)}</td>`;
    }).join("") + "</tr>";
  });
  t.innerHTML = h + "</tbody>";
}
function escapeHtml(s){ return String(s??"").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c])); }

document.querySelectorAll("[data-bulk]").forEach(b => b.addEventListener("click", () => {
  const mode = b.dataset.bulk;
  document.querySelectorAll(".op").forEach(sel => {
    const c = columns[Number(sel.dataset.col)];
    if (mode === "keep") sel.value = "keep";
    else if (mode === "strip" && c.has_text) sel.value = "strip";
    else if (mode === "round" && c.has_num) sel.value = "round";
  });
}));

$("dlBtn").addEventListener("click", async () => {
  const ops = {};
  document.querySelectorAll(".op").forEach(sel => ops[sel.dataset.col] = sel.value);
  const body = { token, ops, cut_rows: $("cutRows").value, digits: Number($("digits").value || 2),
                 all_spaces: $("allSpaces").checked, encoding: $("encoding").value,
                 sheet: $("sheet").value || undefined };
  $("dlMsg").textContent = "生成中…";
  const res = await fetch("/api/download", { method:"POST", headers:{"Content-Type":"application/json"}, body: JSON.stringify(body) });
  if (!res.ok) { const d = await res.json().catch(()=>({})); $("dlMsg").textContent = d.error || "生成失敗"; return; }
  const blob = await res.blob();
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  const cd = res.headers.get("Content-Disposition") || "";
  const m = cd.match(/filename\*=UTF-8''([^;]+)/);
  a.download = m ? decodeURIComponent(m[1]) : "export.csv";
  a.click(); URL.revokeObjectURL(a.href);
  $("dlMsg").textContent = "ダウンロードしました。この列の選択は次回（同じ見出し構成）も自動で復元されます。";
});
</script>
</body></html>
"""


def cell_preview(v):
    text = fmt_csv_value(v)
    space_only = isinstance(v, str) and v != "" and v.strip(SPACE_CHARS) == ""
    bad_num = False
    if isinstance(v, float):
        frac = repr(abs(v)).split(".")[-1] if "." in repr(abs(v)) else ""
        # 5.999999... / 1.000000... のような連続を候補にする
        if re.search(r"(9{4,}|0{5,})", frac):
            bad_num = True
    return {"text": text, "space_only": space_only, "bad_num": bad_num}


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def send_json(self, code, obj):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            body = INDEX_HTML.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif self.path == "/api/health":
            self.send_json(200, {"ok": True, "version": APP_VERSION, "data": data_status()})
        else:
            self.send_json(404, {"error": "not found"})

    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(length) if length else b""
        if self.path == "/api/preview":
            self.handle_preview(body)
        elif self.path == "/api/download":
            self.handle_download(body)
        else:
            self.send_json(404, {"error": "not found"})

    def handle_preview(self, body):
        ctype = self.headers.get("Content-Type", "")
        parts = parse_multipart(body, ctype)
        token = parts.get("token") if isinstance(parts.get("token"), str) else None
        sheet = parts.get("sheet") if isinstance(parts.get("sheet"), str) else None
        file_part = parts.get("file")
        if file_part and isinstance(file_part, tuple) and file_part[1]:
            filename, data = file_part
            if not filename.lower().endswith((".xlsx", ".xlsm")):
                return self.send_json(400, {"error": "対応形式は .xlsx / .xlsm です"})
            token = secrets.token_hex(8)
            path = os.path.join(UPLOAD_DIR, token + ".xlsx")
            with open(path, "wb") as f:
                f.write(data)
            FILES[token] = {"path": path, "filename": filename}
        if not token or token not in FILES:
            return self.send_json(400, {"error": "先にファイルを選んでください"})
        try:
            sheets, sheet_name, rows = read_sheet(FILES[token]["path"], sheet)
        except Exception as e:
            return self.send_json(400, {"error": f"読み込めませんでした: {e}"})
        if not rows:
            return self.send_json(400, {"error": "空のシートです"})
        headers = [fmt_csv_value(v) for v in rows[0]]
        settings = load_settings()
        saved = settings.get(header_signature(headers), {}).get("ops", {})
        columns = []
        data_rows = rows[1:]
        for i, h in enumerate(headers):
            col_vals = [r[i] for r in data_rows if i < len(r)]
            columns.append({
                "letter": col_letter(i + 1),
                "header": h,
                "has_text": any(isinstance(v, str) and v.strip(SPACE_CHARS) for v in col_vals),
                "has_num": any(isinstance(v, (int, float)) and not isinstance(v, bool) for v in col_vals),
                "saved_op": saved.get(h, "keep"),
            })
        preview = [[cell_preview(v) for v in (list(r) + [None] * (len(headers) - len(r)))[:len(headers)]]
                   for r in data_rows[:10]]
        self.send_json(200, {
            "token": token, "sheets": sheets, "sheet": sheet_name,
            "columns": columns, "row_count": len(data_rows), "preview": preview,
        })

    def handle_download(self, body):
        try:
            req = json.loads(body.decode("utf-8"))
        except Exception:
            return self.send_json(400, {"error": "リクエスト形式が不正です"})
        token = req.get("token")
        if not token or token not in FILES:
            return self.send_json(400, {"error": "ファイルの有効期限切れです。もう一度選んでください"})
        try:
            _, _, rows = read_sheet(FILES[token]["path"], req.get("sheet"))
        except Exception as e:
            return self.send_json(400, {"error": f"読み込めませんでした: {e}"})
        headers = [fmt_csv_value(v) for v in rows[0]]
        ops = req.get("ops", {})
        digits = int(req.get("digits", 2))
        all_spaces = bool(req.get("all_spaces"))
        # 削除する行（Excel行番号。1=見出し）
        cut_rows = set()
        for part in re.split(r"[,、\s]+", str(req.get("cut_rows", "")).strip()):
            if not part:
                continue
            if "-" in part:
                a, b = part.split("-", 1)
                if a.isdigit() and b.isdigit():
                    cut_rows.update(range(int(a), int(b) + 1))
            elif part.isdigit():
                cut_rows.add(int(part))
        cut_rows.discard(1)  # 見出し行は落とさない
        keep_cols = []
        for i, h in enumerate(headers):
            op = ops.get(str(i), "keep")
            if op != "cut":
                keep_cols.append((i, op))
        # 選択を保存（同じ見出し構成で次回復元）
        settings = load_settings()
        settings[header_signature(headers)] = {
            "ops": {h: ops.get(str(i), "keep") for i, h in enumerate(headers)},
        }
        save_settings(settings)

        out = io.StringIO()
        writer = csv.writer(out, lineterminator="\r\n")
        writer.writerow([headers[i] for i, _ in keep_cols])
        for r_idx, r in enumerate(rows[1:], start=2):
            if r_idx in cut_rows:
                continue
            line = []
            for i, op in keep_cols:
                v = r[i] if i < len(r) else None
                if op in ("strip", "strip_round"):
                    v = strip_spaces(v, all_spaces)
                if op in ("round", "strip_round"):
                    v = round_excel(v, digits)
                line.append(fmt_csv_value(v))
            writer.writerow(line)
        text = out.getvalue()
        enc = req.get("encoding", "utf8bom")
        if enc == "sjis":
            raw = text.encode("cp932", errors="replace")
            ctype = "text/csv; charset=shift_jis"
        elif enc == "utf8":
            raw = text.encode("utf-8")
            ctype = "text/csv; charset=utf-8"
        else:
            raw = b"\xef\xbb\xbf" + text.encode("utf-8")
            ctype = "text/csv; charset=utf-8"
        base = re.sub(r"\.(xlsx|xlsm)$", "", FILES[token]["filename"], flags=re.I) or "export"
        from urllib.parse import quote
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(base + '.csv')}")
        self.end_headers()
        self.wfile.write(raw)


if __name__ == "__main__":
    print(f"Excel-CSV-Converter v{APP_VERSION} listening on :{PORT}", flush=True)
    ThreadingHTTPServer(("0.0.0.0", PORT), Handler).serve_forever()
