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
import tempfile
import threading
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import openpyxl

APP_VERSION = "1.6"
PORT = int(os.environ.get("PORT", "8080"))
DATA_DIR = os.environ.get("DATA_DIR", "/data")
UPLOAD_DIR = os.path.join(DATA_DIR, "uploads")
SETTINGS_PATH = os.path.join(DATA_DIR, "settings.json")
try:
    os.makedirs(UPLOAD_DIR, exist_ok=True)
except Exception:
    pass  # 保存先に問題がある場合は起動はさせて、画面の権限チェックで知らせる

# token -> {"path":..., "filename":..., "time":...}
FILES = {}
UPLOAD_TTL_SEC = 3600  # アップロードファイルは1時間で自動削除（Issue #9-1）
MAX_UPLOAD_BYTES = 200 * 1024 * 1024  # アップロード上限 200MB（Issue #8）
MAX_JSON_BYTES = 10 * 1024 * 1024     # JSONリクエスト上限
SETTINGS_LOCK = threading.RLock()     # settings.json の読み書きを直列化する（Issue #6）


def cleanup_uploads():
    """期限切れのアップロードファイルを削除する。コンテナ再起動で残ったファイルも掃除する。"""
    import time as _time
    now = _time.time()
    for token, info in list(FILES.items()):
        if now - info.get("time", now) > UPLOAD_TTL_SEC:
            try:
                os.remove(info["path"])
            except Exception:
                pass
            FILES.pop(token, None)
    try:
        for name in os.listdir(UPLOAD_DIR):
            p = os.path.join(UPLOAD_DIR, name)
            try:
                if os.path.isfile(p) and now - os.path.getmtime(p) > UPLOAD_TTL_SEC:
                    os.remove(p)
            except Exception:
                pass
    except Exception:
        pass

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
    with SETTINGS_LOCK:
        try:
            with open(SETTINGS_PATH, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}


def save_settings(data):
    """一時ファイルに書いてから os.replace() で置き換える（アトミック書き込み、Issue #6）。
    書き込み途中のファイルを load_settings() が読んで記憶が全消えする事故を防ぐ。"""
    with SETTINGS_LOCK:
        try:
            os.makedirs(DATA_DIR, exist_ok=True)
            fd, tmp_path = tempfile.mkstemp(dir=DATA_DIR, prefix=".settings-", suffix=".tmp")
            try:
                with os.fdopen(fd, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False, indent=1)
                    f.flush()
                    os.fsync(f.fileno())
                os.replace(tmp_path, SETTINGS_PATH)
            except Exception:
                try:
                    os.remove(tmp_path)
                except Exception:
                    pass
                raise
        except Exception:
            pass


def header_signature(headers):
    return hashlib.sha256("\x1f".join(str(h) for h in headers).encode("utf-8")).hexdigest()[:16]


def saved_op_for_column(saved, index, header):
    """Restore a column op by index (new format) with header-key fallback (legacy).

    New settings store ops as {"0": "keep", "1": "cut", ...} so duplicate/empty
    headers do not collide. Old settings keyed by header string are still readable.
    """
    if not isinstance(saved, dict):
        return "keep"
    key = str(index)
    if key in saved:
        return saved[key]
    return saved.get(header, "keep")


def strip_spaces(value, all_spaces=False):
    """空白削除: スペースだけのセルは空欄に。前後の空白も除去。
    all_spaces=True のときはセル内の空白も全部消す。"""
    if not isinstance(value, str):
        return value
    if all_spaces:
        return re.sub(r"[ \u3000\t]", "", value)
    return value.strip(SPACE_CHARS)


def safe_digits(value, default=2):
    """小数桁の入力を安全に解釈する。不正値（None・空・'e'等）は default、範囲は 0〜10 に収める（Issue #7）。"""
    try:
        d = int(value)
    except (TypeError, ValueError):
        return default
    return max(0, min(10, d))


def round_excel(value, digits=2):
    """ExcelのROUND互換（四捨五入・0方向でない通常の半上げ）。数値でなければそのまま。
    文字列は対象外（'00123' 等のコードが数値に化けるのを防ぐ、Issue #1）。
    丸めで精度溢れ等の例外が出たら元の値を返す（途中で切れたCSVを防ぐ、Issue #2）。"""
    if isinstance(value, bool) or value is None or isinstance(value, str):
        return value
    if isinstance(value, (int, float)):
        num = Decimal(str(value))
    else:
        return value
    if not num.is_finite():  # inf / nan は丸めない
        return value
    digits = safe_digits(digits)
    try:
        q = Decimal(1).scaleb(-digits)  # 10^-digits
        r = num.quantize(q, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError, OverflowError):
        return value
    if r == r.to_integral_value():
        return int(r)
    return float(r)


DATE_FORMATS = {
    "default": None,               # 現行: 2026-12-02 00:00:00
    "slash": "%Y/%m/%d",           # 2026/12/02
    "slash_time": "%Y/%m/%d %H:%M:%S",
    "hyphen": "%Y-%m-%d",          # 2026-12-02
}


def fmt_csv_value(v, date_fmt=None):
    if v is None:
        return ""
    if isinstance(v, float):
        # 6.0 のような値は 6 と出す。1.5 は 1.5 のまま
        if v == int(v) and abs(v) < 1e15:
            return str(int(v))
        s = repr(v)
        if "e" in s or "E" in s:
            # 指数表記（1.234e-10等）は通常の小数表記に展開する（Issue #9-4）
            s = format(Decimal(str(v)), "f")
        return s
    from datetime import datetime as _dt, date as _date, time as _tm
    if isinstance(v, (_dt, _date, _tm)):
        if date_fmt:
            if isinstance(v, _tm):
                return v.strftime("%H:%M:%S")
            return v.strftime(date_fmt)
        # 形式指定なし: 日付だけのセル（時刻 0:00:00）は YYYY-MM-DD で出す（Issue #8）
        if isinstance(v, _dt) and v.time() == _tm(0, 0):
            return v.strftime("%Y-%m-%d")
        if isinstance(v, _date) and not isinstance(v, _dt):
            return v.isoformat()
    return str(v)


def read_sheet(path, sheet_name=None):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        return wb.sheetnames, ws.title, rows
    finally:
        wb.close()


# ---- 高速リーダー（xlsx内部XMLを直接ストリーム解析する。openpyxlより数倍速い） ----
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta

_BUILTIN_DATE_IDS = {14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 57}


def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _is_date_code(code):
    code = re.sub(r'"[^"]*"', "", code)
    code = re.sub(r"\[[^\]]*\]", "", code)
    if re.search(r"y{2,4}|(^|[^a-zA-Z])d{1,2}([^a-zA-Z]|$)|h{1,2}|s{2}", code):
        return True
    return "m" in code and ("/" in code or "-" in code)


def _rich_text(el):
    """リッチテキスト要素（si / is）から表示文字列だけを取り出す。
    ふりがな（rPh）の中の t は含めない（openpyxlの読み取り結果に合わせる）。"""
    parts = []
    for child in el:
        ln = _local(child.tag)
        if ln == "t":
            parts.append(child.text or "")
        elif ln == "r":
            parts.extend(t.text or "" for t in child.iter() if _local(t.tag) == "t")
    return "".join(parts)


def _col_index(ref):
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n - 1


def _fast_open(path, sheet_name):
    """シート一覧・対象シートの内部パス・共有文字列・日付スタイル等を準備する。"""
    z = zipfile.ZipFile(path)
    names = set(z.namelist())
    wb_root = ET.fromstring(z.read("xl/workbook.xml"))
    date1904 = False
    sheets = []
    for el in wb_root.iter():
        if _local(el.tag) == "workbookPr" and el.get("date1904") in ("1", "true"):
            date1904 = True
        if _local(el.tag) == "sheet":
            rid = None
            for k, v in el.attrib.items():
                if k.endswith("}id"):
                    rid = v
            sheets.append((el.get("name"), rid))
    rel_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rels = {el.get("Id"): el.get("Target") for el in rel_root.iter() if _local(el.tag) == "Relationship"}
    target_name = sheet_name if sheet_name in [s[0] for s in sheets] else sheets[0][0]
    target_rid = dict(sheets)[target_name]
    arc = rels[target_rid]
    if arc.startswith("/"):
        arc = arc[1:]
    elif not arc.startswith("xl/"):
        arc = "xl/" + arc
    shared = []
    if "xl/sharedStrings.xml" in names:
        with z.open("xl/sharedStrings.xml") as f:
            for _, el in ET.iterparse(f, events=("end",)):
                if _local(el.tag) == "si":
                    shared.append(_rich_text(el))
                    el.clear()
    date_styles = set()
    if "xl/styles.xml" in names:
        sroot = ET.fromstring(z.read("xl/styles.xml"))
        custom = {}
        xfs = []
        for el in sroot.iter():
            ln = _local(el.tag)
            if ln == "numFmt":
                custom[int(el.get("numFmtId"))] = el.get("formatCode", "")
            elif ln == "cellXfs":
                for xf in el:
                    xfs.append(int(xf.get("numFmtId", 0)))
        date_styles = {i for i, fid in enumerate(xfs)
                       if fid in _BUILTIN_DATE_IDS or _is_date_code(custom.get(fid, ""))}
    # dimension（末尾の行番号）: シートXMLの先頭付近から読む
    dim_rows = None
    with z.open(arc) as f:
        head = f.read(8192).decode("utf-8", "ignore")
    m = re.search(r'dimension[^>]*ref="[A-Z]+\d*:?[A-Z]*(\d+)"', head)
    if m:
        dim_rows = int(m.group(1))
    return {"z": z, "sheets": [s[0] for s in sheets], "sheet": target_name, "arc": arc,
            "shared": shared, "date_styles": date_styles, "date1904": date1904, "dim_rows": dim_rows}


def _fast_cell_value(c, shared, date_styles, date1904):
    t = c.get("t")
    v_text = None
    is_text = None
    for ch in c:
        tag = ch.tag
        if tag.endswith("}v") or tag == "v":
            v_text = ch.text
        elif tag.endswith("}is") or tag == "is":
            is_text = _rich_text(ch)
    if t == "inlineStr":
        return is_text if is_text is not None else ""
    if t == "s":
        if v_text is None:
            return None
        i = int(v_text)
        return shared[i] if 0 <= i < len(shared) else None
    if t == "str":
        return v_text if v_text is not None else ""
    if t == "b":
        return v_text == "1"
    if t == "e":
        return v_text
    if v_text is None:
        return None
    try:
        num = int(v_text)
    except ValueError:
        try:
            num = float(v_text)
        except ValueError:
            return v_text
    s_attr = c.get("s")
    if s_attr is not None and int(s_attr) in date_styles:
        base = datetime(1904, 1, 1) if date1904 else datetime(1899, 12, 30)
        # 浮動小数の誤差で時刻がズレないよう、マイクロ秒単位で四捨五入してから変換する
        total_us = int((Decimal(v_text) * 86400 * 1000000).to_integral_value(rounding=ROUND_HALF_UP))
        total_us = (total_us + 5) // 10 * 10  # シリアル値自体の誤差（数マイクロ秒）を丸める
        dt = base + timedelta(microseconds=total_us)
        if float(num) < 1 and dt.date() == base.date():
            return dt.time()
        return dt
    return num


def _fast_rows(info):
    # lxml があればそちらを使う（大きなシートXMLの解析が速い）。無ければ ElementTree。
    try:
        from lxml import etree as _LET
        yield from _fast_rows_impl(info, _LET, use_lxml=True)
        return
    except ImportError:
        pass
    yield from _fast_rows_impl(info, ET, use_lxml=False)


def _fast_rows_impl(info, et_module, use_lxml):
    z, arc = info["z"], info["arc"]
    shared, date_styles, date1904 = info["shared"], info["date_styles"], info["date1904"]
    with z.open(arc) as f:
        if use_lxml:
            row_iter = ((None, el) for _, el in et_module.iterparse(f, events=("end",), tag="{*}row"))
        else:
            row_iter = ((None, el) for _, el in ET.iterparse(f, events=("end",))
                        if el.tag.endswith("}row") or el.tag == "row")
        seq = 0
        prev_idx = None
        for _, row_el in row_iter:
            r_attr = int(row_el.get("r", 0))
            # r 属性がない行は連番で補う（「削除する行」を効かせるため。Issue #9-5）
            seq = r_attr if r_attr else seq + 1
            r_idx = seq
            # XMLに存在しない空行を補う（openpyxlと結果をそろえる。Issue #3）
            gap_from = 1 if prev_idx is None else prev_idx + 1
            for gap_no in range(gap_from, r_idx):
                yield (gap_no, [])
            prev_idx = r_idx
            row = []
            auto = 0
            for c in row_el:
                if not c.tag.endswith("}c") and c.tag != "c":
                    continue
                ref = c.get("r")
                if ref:
                    ci = 0
                    for ch in ref:
                        if ch.isalpha():
                            ci = ci * 26 + (ord(ch.upper()) - 64)
                        else:
                            break
                    ci -= 1
                else:
                    ci = auto
                auto = ci + 1
                v = _fast_cell_value(c, shared, date_styles, date1904)
                if ci == len(row):
                    row.append(v)
                elif ci > len(row):
                    row.extend([None] * (ci - len(row)))
                    row.append(v)
                else:
                    row[ci] = v
            yield (r_idx, row)
            row_el.clear()
            if use_lxml:
                parent = row_el.getparent()
                while parent is not None and row_el.getprevious() is not None:
                    del parent[0]


def _count_sheet_rows(info):
    """dimensionが無いファイル用: シートXMLをバイト走査して <row の数を数える（XML解析より桁違いに速い）。"""
    try:
        count = 0
        tail = b""
        with info["z"].open(info["arc"]) as f:
            while True:
                chunk = f.read(1024 * 1024)
                if not chunk:
                    break
                data = tail + chunk
                count += data.count(b"<row ") + data.count(b"<row>")
                tail = data[-4:]
        return count
    except Exception:
        return None


def open_sheet(path, sheet_name=None):
    """高速リーダーで開く。失敗したら openpyxl にフォールバックする。
    戻り値: {"sheets", "sheet", "dim_rows", "rows": callable -> iterator of (row_no, values)}"""
    try:
        info = _fast_open(path, sheet_name)
        # 先頭行が実際に読めるか、別インスタンスで試し読みして確認する
        # （壊れた高速解釈を早期に検出し、openpyxlへ切り替える。Issue #7）
        trial = _fast_open(path, sheet_name)
        try:
            trial_it = _fast_rows(trial)
            next(trial_it, None)
            trial_it.close()
        finally:
            trial["z"].close()
        return {"sheets": info["sheets"], "sheet": info["sheet"], "dim_rows": info["dim_rows"],
                "rows": lambda: _fast_rows(info), "count_rows": lambda: _count_sheet_rows(info),
                "close": lambda: info["z"].close()}
    except Exception:
        wb_holder = {}

        def gen():
            wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
            wb_holder["wb"] = wb
            ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.worksheets[0]
            for i, r in enumerate(ws.iter_rows(values_only=True), start=1):
                yield (i, list(r))
            wb.close()

        wb0 = openpyxl.load_workbook(path, data_only=True, read_only=True)
        names = wb0.sheetnames
        chosen = sheet_name if sheet_name in names else names[0]
        dim = wb0[chosen].max_row
        wb0.close()

        def count_rows_fallback():
            # max_row が None のとき用の行数カウント（Issue #7）
            wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
            try:
                ws = wb[chosen]
                return sum(1 for _ in ws.iter_rows(values_only=True))
            finally:
                wb.close()

        return {"sheets": names, "sheet": chosen, "dim_rows": dim, "rows": gen,
                "count_rows": count_rows_fallback if dim is None else None,
                "close": lambda: None}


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
          <li><b>「出力イメージを表示」</b>（「3.」）で、変換後の形を先頭10行だけ確認できます。</li>
          <li><b>「CSVをダウンロード」ボタンを押す</b>（「4.」）。CSVが保存されます。終わりです。行数が多いファイルは、ダウンロードの生成に少し時間がかかります。</li>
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
          <li>列の選択は<b>自動で記憶</b>されます。同じ形式のExcelなら、次回は選ぶ手間なしでいきなりダウンロードできます（Roundの桁数・文字コード・日付の形式も一緒に記憶されます）</li>
          <li>日付のセルは「日付の出力形式」で <b>2026/12/02</b> のような形にも変えられます</li>
          <li>アップロードしたファイルは1時間で自動的に消えます</li>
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
      <label>日付の出力形式
        <select id="dateFormat"><option value="default">2026-12-02 00:00:00</option><option value="slash">2026/12/02</option><option value="slash_time">2026/12/02 00:00:00</option><option value="hyphen">2026-12-02</option></select>
      </label>
    </div>
    <p class="hint">プレビュー: <span style="background:#fff3cd;padding:1px 6px">黄色</span> = スペースだけのセル ／ <span style="background:#fde2e2;padding:1px 6px">赤</span> = 5.99999… のように小数部が 9 や 0 の連続になっている数値（Round候補）</p>
    <div class="tablewrap"><table id="preview"></table></div>
  </div>
  <div class="card" id="outCard" style="display:none">
    <h2>3. 出力イメージ（このように出力されます）</h2>
    <button class="sub" id="outBtn" style="font-size:13px;padding:7px 14px">出力イメージを表示</button>
    <span class="msg" id="outMsg"></span>
    <p class="hint">「2.」で選んだ処理を適用した結果の先頭10行です。カットした列は出ません。選んだ処理を変えたら、もう一度押してください。</p>
    <div class="tablewrap" style="max-height:360px"><table id="outPreview"></table></div>
  </div>
  <div class="card" id="dlCard" style="display:none">
    <h2>4. ダウンロード</h2>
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
  if (!f && !token) return;
  const fd = new FormData();
  // シート切替のときはファイルを再送せず、tokenとsheetだけ送る（Issue #4）
  if (token) {
    fd.append("token", token);
    if (sheet) fd.append("sheet", sheet);
  } else {
    fd.append("file", f);
    if (sheet) fd.append("sheet", sheet);
  }
  $("loadMsg").textContent = "読み込み中…";
  let res, data;
  try {
    res = await fetch("/api/preview", { method:"POST", body: fd });
    data = await res.json();
  } catch (e) { $("loadMsg").textContent = "読み込み失敗（通信エラー）"; return; }
  if (!res.ok) { $("loadMsg").textContent = data.error || "読み込み失敗"; return; }
  token = data.token; columns = data.columns;
  const sel = $("sheet");
  sel.innerHTML = data.sheets.map(s => `<option ${s===data.sheet?"selected":""}>${escapeHtml(s)}</option>`).join("");
  sel.style.display = data.sheets.length > 1 ? "" : "none";
  $("loadMsg").textContent = `${data.sheet}: ${data.columns.length}列 × データ${data.row_count}行`;
  if (data.saved_ui) {
    if (data.saved_ui.digits !== undefined) $("digits").value = data.saved_ui.digits;
    if (data.saved_ui.encoding) $("encoding").value = data.saved_ui.encoding;
    if (data.saved_ui.date_format) $("dateFormat").value = data.saved_ui.date_format;
    if (data.saved_ui.all_spaces !== undefined) $("allSpaces").checked = !!data.saved_ui.all_spaces;
  }
  renderPreview(data);
  $("opCard").style.display = ""; $("outCard").style.display = ""; $("dlCard").style.display = "";
  $("outPreview").innerHTML = ""; $("outMsg").textContent = "";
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
    h += `<tr><td>${row.no ?? ri+2}</td>` + row.cells.map((v,i) => {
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

function collectOps() {
  const ops = {};
  document.querySelectorAll(".op").forEach(sel => ops[sel.dataset.col] = sel.value);
  const dn = Number($("digits").value);
  return { token, ops, cut_rows: $("cutRows").value, digits: Number.isFinite(dn) ? Math.min(10, Math.max(0, Math.trunc(dn))) : 2,
           all_spaces: $("allSpaces").checked, date_format: $("dateFormat").value,
           sheet: $("sheet").value || undefined };
}

$("outBtn").addEventListener("click", async () => {
  $("outMsg").textContent = "生成中…";
  const res = await fetch("/api/outpreview", { method:"POST", headers:{"Content-Type":"application/json"}, body: JSON.stringify(collectOps()) });
  const data = await res.json();
  if (!res.ok) { $("outMsg").textContent = data.error || "生成失敗"; return; }
  let h = "<thead><tr><th>行</th>" + data.headers.map(x => `<th>${escapeHtml(x)}</th>`).join("") + "</tr></thead><tbody>";
  data.rows.forEach(row => {
    h += `<tr><td>${row.no ?? ""}</td>` + row.cells.map(v => `<td>${escapeHtml(v)}</td>`).join("") + "</tr>";
  });
  $("outPreview").innerHTML = h + "</tbody>";
  $("outMsg").textContent = `出力は ${data.total_cols}列 → ${data.kept_cols}列 になります（先頭${data.rows.length}行を表示）`;
});

$("dlBtn").addEventListener("click", async () => {
  const body = Object.assign(collectOps(), { encoding: $("encoding").value });
  const t0 = Date.now();
  const timer = setInterval(() => { $("dlMsg").textContent = `生成中… ${Math.floor((Date.now()-t0)/1000)}秒経過（行数が多いファイルは数分かかることがあります）`; }, 1000);
  $("dlMsg").textContent = "生成中…";
  let res;
  try {
    res = await fetch("/api/download", { method:"POST", headers:{"Content-Type":"application/json"}, body: JSON.stringify(body) });
  } catch (e) { clearInterval(timer); $("dlMsg").textContent = "生成失敗（通信エラー）"; return; }
  clearInterval(timer);
  if (!res.ok) { const d = await res.json().catch(()=>({})); $("dlMsg").textContent = d.error || "生成失敗"; return; }
  const blob = await res.blob();
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  const cd = res.headers.get("Content-Disposition") || "";
  const m = cd.match(/filename\*=UTF-8''([^;]+)/);
  a.download = m ? decodeURIComponent(m[1]) : "export.csv";
  a.click(); URL.revokeObjectURL(a.href);
  const sjisRep = res.headers.get("X-ECC-Sjis-Replaced");
  $("dlMsg").textContent = "ダウンロードしました。この列の選択は次回（同じ見出し構成）も自動で復元されます。"
    + (sjisRep ? ` ※Shift_JISで変換できない文字が ${sjisRep} 件あり、「?」に置き換えました。` : "");
});
</script>
</body></html>
"""


def parse_cut_rows(text):
    """削除する行の指定（Excel行番号、カンマ区切り・範囲可）を set にする。見出し(1行目)は除外。"""
    cut = set()
    for part in re.split(r"[,、\s]+", str(text or "").strip()):
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            if a.isdigit() and b.isdigit():
                cut.update(range(int(a), int(b) + 1))
        elif part.isdigit():
            cut.add(int(part))
    cut.discard(1)
    return cut


def apply_ops_row(r, keep_cols, digits, all_spaces, date_fmt=None):
    line = []
    for i, op in keep_cols:
        v = r[i] if i < len(r) else None
        if op in ("strip", "strip_round"):
            v = strip_spaces(v, all_spaces)
        if op in ("round", "strip_round"):
            v = round_excel(v, digits)
        line.append(fmt_csv_value(v, date_fmt))
    return line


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
        # サイズ上限を超えたら読み込まずに 413 を返す（Issue #8）
        limit = MAX_UPLOAD_BYTES if self.path == "/api/preview" else MAX_JSON_BYTES
        if length > limit:
            return self.send_json(413, {"error": f"ファイルが大きすぎます（上限 {limit // (1024 * 1024)}MB）"})
        body = self.rfile.read(length) if length else b""
        if self.path == "/api/preview":
            self.handle_preview(body)
        elif self.path == "/api/outpreview":
            self.handle_outpreview(body)
        elif self.path == "/api/download":
            self.handle_download(body)
        else:
            self.send_json(404, {"error": "not found"})

    def handle_preview(self, body):
        cleanup_uploads()
        ctype = self.headers.get("Content-Type", "")
        parts = parse_multipart(body, ctype)
        token = parts.get("token") if isinstance(parts.get("token"), str) else None
        sheet = parts.get("sheet") if isinstance(parts.get("sheet"), str) else None
        file_part = parts.get("file")
        if file_part and isinstance(file_part, tuple) and file_part[1]:
            filename, data = file_part
            if not filename.lower().endswith((".xlsx", ".xlsm")):
                return self.send_json(400, {"error": "対応形式は .xlsx / .xlsm です"})
            # 新しいファイルが来たら、前のトークンのファイルは削除する（Issue #4）
            old_token = token
            if old_token and old_token in FILES and old_token != token:
                try:
                    os.remove(FILES[old_token]["path"])
                except Exception:
                    pass
                FILES.pop(old_token, None)
            token = secrets.token_hex(8)
            path = os.path.join(UPLOAD_DIR, token + ".xlsx")
            with open(path, "wb") as f:
                f.write(data)
            import time as _time
            FILES[token] = {"path": path, "filename": filename, "time": _time.time()}
        if not token or token not in FILES:
            return self.send_json(400, {"error": "先にファイルを選んでください"})
        try:
            info = open_sheet(FILES[token]["path"], sheet)
            it = info["rows"]()
            first = next(it, None)
        except Exception as e:
            return self.send_json(400, {"error": f"読み込めませんでした: {e}"})
        if first is None:
            return self.send_json(400, {"error": "空のシートです"})
        headers = [fmt_csv_value(v) for v in first[1]]
        settings = load_settings()
        saved = settings.get(header_signature(headers), {}).get("ops", {})
        # プレビュー用に先頭10行、列判定用に先頭500行だけを見る（大きなファイルでも速い）
        preview_rows = []
        sample = []
        scanned = 0
        for r_no, r in it:
            if len(preview_rows) < 10:
                preview_rows.append((r_no, r))
            if scanned < 500:
                sample.append(r)
                scanned += 1
            else:
                break
        columns = []
        for i, h in enumerate(headers):
            col_vals = [r[i] for r in sample if i < len(r)]
            columns.append({
                "letter": col_letter(i + 1),
                "header": h,
                "has_text": any(isinstance(v, str) and v.strip(SPACE_CHARS) for v in col_vals),
                "has_num": any(isinstance(v, (int, float)) and not isinstance(v, bool) for v in col_vals),
                "saved_op": saved_op_for_column(saved, i, h),
            })
        preview = [{"no": r_no, "cells": [cell_preview(v) for v in (list(r) + [None] * (len(headers) - len(r)))[:len(headers)]]}
                   for r_no, r in preview_rows]
        if info["dim_rows"]:
            row_count = max(info["dim_rows"] - 1, scanned)
        elif info.get("count_rows"):
            total = info["count_rows"]()
            row_count = (total - 1) if total else scanned
        else:
            row_count = scanned
        if info.get("close"):
            try:
                info["close"]()
            except Exception:
                pass
        self.send_json(200, {
            "token": token, "sheets": info["sheets"], "sheet": info["sheet"],
            "columns": columns, "row_count": row_count, "preview": preview,
            "saved_ui": settings.get(header_signature(headers), {}).get("ui", {}),
        })

    def handle_outpreview(self, body):
        """DL前の確認用: 選択した処理を適用した「出力イメージ」を先頭10行だけ返す。"""
        cleanup_uploads()
        try:
            req = json.loads(body.decode("utf-8"))
        except Exception:
            return self.send_json(400, {"error": "リクエスト形式が不正です"})
        token = req.get("token")
        if not token or token not in FILES:
            return self.send_json(400, {"error": "ファイルの有効期限切れです。もう一度選んでください"})
        try:
            info = open_sheet(FILES[token]["path"], req.get("sheet"))
            it = info["rows"]()
            first = next(it, None)
        except Exception as e:
            return self.send_json(400, {"error": f"読み込めませんでした: {e}"})
        if first is None:
            return self.send_json(400, {"error": "空のシートです"})
        headers = [fmt_csv_value(v) for v in first[1]]
        ops = req.get("ops", {}) if isinstance(req.get("ops", {}), dict) else {}
        digits = safe_digits(req.get("digits", 2))
        all_spaces = bool(req.get("all_spaces"))
        date_fmt = DATE_FORMATS.get(req.get("date_format", "default"))
        cut_rows = parse_cut_rows(req.get("cut_rows", ""))
        keep_cols = [(i, ops.get(str(i), "keep")) for i in range(len(headers)) if ops.get(str(i), "keep") != "cut"]
        out_rows = []
        for r_no, r in it:
            if r_no is not None and r_no in cut_rows:
                continue
            out_rows.append({"no": r_no, "cells": apply_ops_row(r, keep_cols, digits, all_spaces, date_fmt)})
            if len(out_rows) >= 10:
                break
        if info.get("close"):
            try:
                info["close"]()
            except Exception:
                pass
        self.send_json(200, {
            "headers": [headers[i] for i, _ in keep_cols],
            "rows": out_rows,
            "kept_cols": len(keep_cols), "total_cols": len(headers),
        })

    def handle_download(self, body):
        cleanup_uploads()
        try:
            req = json.loads(body.decode("utf-8"))
        except Exception:
            return self.send_json(400, {"error": "リクエスト形式が不正です"})
        token = req.get("token")
        if not token or token not in FILES:
            return self.send_json(400, {"error": "ファイルの有効期限切れです。もう一度選んでください"})
        try:
            info = open_sheet(FILES[token]["path"], req.get("sheet"))
            it = info["rows"]()
            first = next(it, None)
        except Exception as e:
            return self.send_json(400, {"error": f"読み込めませんでした: {e}"})
        if first is None:
            return self.send_json(400, {"error": "空のシートです"})
        headers = [fmt_csv_value(v) for v in first[1]]
        ops = req.get("ops", {}) if isinstance(req.get("ops", {}), dict) else {}
        digits = safe_digits(req.get("digits", 2))
        all_spaces = bool(req.get("all_spaces"))
        date_fmt = DATE_FORMATS.get(req.get("date_format", "default"))
        # 削除する行（Excel行番号。1=見出し）
        cut_rows = parse_cut_rows(req.get("cut_rows", ""))
        keep_cols = []
        for i, h in enumerate(headers):
            op = ops.get(str(i), "keep")
            if op != "cut":
                keep_cols.append((i, op))
        # 選択を保存（同じ見出し構成で次回復元。列番号キーで重複/空見出しでも混ざらない。
        # 読み込み・更新・保存はロックで直列化する。Issue #5 / #6）
        with SETTINGS_LOCK:
            settings = load_settings()
            settings[header_signature(headers)] = {
                "ops": {str(i): ops.get(str(i), "keep") for i in range(len(headers))},
                "ui": {"digits": digits, "encoding": req.get("encoding", "utf8bom"),
                       "date_format": req.get("date_format", "default"), "all_spaces": all_spaces},
            }
            save_settings(settings)

        # 行をストリーム処理しながら少しずつエンコードする（大きなファイルでもメモリを食わない）
        enc = req.get("encoding", "utf8bom")
        if enc == "sjis":
            codec, ctype, prefix = "cp932", "text/csv; charset=shift_jis", b""
        elif enc == "utf8":
            codec, ctype, prefix = "utf-8", "text/csv; charset=utf-8", b""
        else:
            codec, ctype, prefix = "utf-8", "text/csv; charset=utf-8", b"\xef\xbb\xbf"
        import codecs
        encoder = codecs.getincrementalencoder(codec)(errors="replace")
        # Shift_JIS のときだけ、ヘッダ送信前に変換できない文字の件数を数える（Issue #8）。
        # 件数はレスポンスヘッダで返し、画面で警告する（黙って '?' に置き換えない）。
        sjis_replaced = 0
        if codec == "cp932":
            try:
                info2 = open_sheet(FILES[token]["path"], req.get("sheet"))
                it2 = info2["rows"]()
                next(it2, None)
                for r_idx2, r2 in it2:
                    if r_idx2 is not None and r_idx2 in cut_rows:
                        continue
                    for cell in apply_ops_row(r2, keep_cols, digits, all_spaces, date_fmt):
                        for ch in cell:
                            try:
                                ch.encode("cp932")
                            except UnicodeEncodeError:
                                sjis_replaced += 1
                if info2.get("close"):
                    info2["close"]()
            except Exception:
                sjis_replaced = 0
        # 先にヘッダを送って、生成しながら少しずつ返す（大きなファイルでも待ち時間の体感とメモリを抑える）
        base = re.sub(r"\.(xlsx|xlsm)$", "", FILES[token]["filename"], flags=re.I) or "export"
        from urllib.parse import quote
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(base + '.csv')}")
        if sjis_replaced:
            self.send_header("X-ECC-Sjis-Replaced", str(sjis_replaced))
        self.send_header("Connection", "close")
        self.end_headers()
        if prefix:
            self.wfile.write(prefix)
        buf = io.StringIO()
        writer = csv.writer(buf, lineterminator="\r\n")
        writer.writerow([headers[i] for i, _ in keep_cols])
        n_in_buf = 1
        _strip, _round, _fmt = strip_spaces, round_excel, fmt_csv_value
        try:
            for r_idx, r in it:
                if r_idx is not None and r_idx in cut_rows:
                    continue
                line = []
                for i, op in keep_cols:
                    v = r[i] if i < len(r) else None
                    if op == "keep":
                        line.append(_fmt(v, date_fmt))
                        continue
                    if op in ("strip", "strip_round"):
                        v = _strip(v, all_spaces)
                    if op in ("round", "strip_round"):
                        v = _round(v, digits)
                    line.append(_fmt(v, date_fmt))
                writer.writerow(line)
                n_in_buf += 1
                if n_in_buf >= 2000:
                    self.wfile.write(encoder.encode(buf.getvalue()))
                    buf = io.StringIO()
                    writer = csv.writer(buf, lineterminator="\r\n")
                    n_in_buf = 0
        except Exception as e:
            # 途中で失敗したら、切れたCSVが成功に見えないよう末尾に印を残す（Issue #2）
            print(f"download generation error: {e}", flush=True)
            try:
                buf = io.StringIO()
                csv.writer(buf, lineterminator="\r\n").writerow(
                    ["# ERROR: 生成中にエラーが発生し、途中で終了しました"])
                self.wfile.write(encoder.encode(buf.getvalue()))
                buf = io.StringIO()
            except Exception:
                pass
        if info.get("close"):
            try:
                info["close"]()
            except Exception:
                pass
        tail = encoder.encode(buf.getvalue()) + encoder.encode("", final=True)
        if tail:
            self.wfile.write(tail)


if __name__ == "__main__":
    cleanup_uploads()  # 起動時に期限切れの残ファイルを掃除する（Issue #4）
    print(f"Excel-CSV-Converter v{APP_VERSION} listening on :{PORT}", flush=True)
    ThreadingHTTPServer(("0.0.0.0", PORT), Handler).serve_forever()
