# -*- coding: utf-8 -*-

from __future__ import annotations
import io
import os
import re
import csv
from datetime import datetime
from zoneinfo import ZoneInfo
from typing import List, Optional, Dict, Tuple

import streamlit as st
import difflib
import html as ihtml
import requests
import streamlit.components.v1 as components

#st.set_option("browser.gatherUsageStats", False)

from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

# ========= 設定 =========
DEFAULT_CSV = os.environ.get("NDA_LOG_CSV", "nda_logs.csv")
DEFAULT_APPS_SCRIPT_URL = os.environ.get("NDA_APPS_SCRIPT_URL", "")
SPLIT_MODE = "paragraph"  # "paragraph" / "jp_sentence"

BASELINE_PATH = "assets/BASE_NDA.docx"
FIXED_ENDPOINT = "https://script.google.com/macros/s/AKfycbzQWy4kWPI6aW7_Yllw0FAID4f8WjFYA6Jt3vKbFTw4GW4SP3Wd2YiIwDtDCON942zq/exec"
SHEET_URL = st.secrets["app"]["SHEET_URL"]

def load_baseline_bytes() -> bytes:
    with open(BASELINE_PATH, "rb") as f:
        return f.read()
def sha256_hex(b: bytes) -> str:
    import hashlib
    return hashlib.sha256(b).hexdigest()[:12]

# ========= ユーティリティ =========
def z2h_digits(s: str) -> str:
    """全角の０〜９→半角（見出し検出の安定化）"""
    return s.translate(str.maketrans("０１２３４５６７８９", "0123456789"))

def normalize_for_detection(line: str) -> str:
    """見出し検出用の軽い正規化（tabs/全角空白→半角・連続空白圧縮・全角数字→半角）"""
    s = line.replace("\t", " ").replace("　", " ")
    s = re.sub(r"\s+", " ", s)
    s = z2h_digits(s)
    return s

# --- 見出し検出パターン ---
HEADER_PATTERNS = [
    r"^\s*((?:第\s*(?:\d+|[一二三四五六七八九十百千]+)\s*条)(?:\s*の\s*\d+)?)",  # 第◯条/第◯条の2
    r"^\s*(\d+)\s+",                         # 項（行頭の数字）
    r"^\s*([（(]\s*\d+\s*[)）])\s+",         # 号（(1)/(２)/（1））
    r"^\s*(Section\s*\d+(?:\.\d+)*)",        # 英語様式
    r"^\s*(Article\s*\d+(?:\.\d+)*)",
    r"^\s*(Clause\s*\d+(?:\.\d+)*)",
]

# 「第◯条」行の本文を取り除くための正規表現
HEADER_BODY_RE = re.compile(
    r"^\s*((?:第\s*(?:\d+|[一二三四五六七八九十百千]+)\s*条)(?:\s*の\s*\d+)?)[ \t　]*(.*)$"
)

def detect_section(line: str) -> Optional[str]:
    """行が見出しっぽい場合、タグ文字列（第◯条/2/(1) 等）を返す。なければ None。"""
    norm = normalize_for_detection(line)
    for p in HEADER_PATTERNS:
        m = re.search(p, norm, flags=re.IGNORECASE)
        if m:
            return m.group(1).strip()
    return None

def strip_header_prefix(line: str) -> str:
    """行頭が「第◯条（の2）」なら、その部分を除去して本文だけ返す。"""
    m = HEADER_BODY_RE.match(line)
    if m:
        return m.group(2).lstrip()
    return line

def read_text_lines(text: str) -> List[str]:
    """改行正規化 + 日本語向け任意分割（SPLIT_MODEで粒度切替）"""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    if SPLIT_MODE == "jp_sentence":
        text = re.sub(r'(?<=[。．！？!?])\s*', '\n', text)           # 句点等の直後で改行
        text = re.sub(r'\s*(?=(?:\(|（)\d+[)）])', '\n', text)       # 号の直前で改行
        text = re.sub(r'\n{2,}', '\n', text)                        # 連続改行圧縮
    return text.split("\n")

def build_sections(text: str) -> List[Tuple[int, str]]:
    """(行番号, セクション名タグ) の配列を作る。"""
    sections = []
    for idx, line in enumerate(read_text_lines(text)):
        tag = detect_section(line)
        if tag:
            sections.append((idx, tag))
    return sections

def nearest_tag(sections: List[Tuple[int, str]], idx: int) -> Optional[str]:
    """指定行 idx の直近の上流セクション名を返す。"""
    for i in range(len(sections) - 1, -1, -1):
        if sections[i][0] <= idx:
            return sections[i][1]
    return None

# ======= Google API クライアント =======
def get_drive_client():
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"],
        scopes=["https://www.googleapis.com/auth/drive.readonly"],
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)

# ======= URL → fileId 抜き出し =======
# 置き換え：URL → (file_id, resource_key) 取得
def extract_file_id_and_key(url: str):
    file_id = None
    # docs /file/d/ /open?id= のどれでも拾う
    m = re.search(r"https?://docs\.google\.com/document/d/([a-zA-Z0-9_-]+)", url)
    if not m:
        m = re.search(r"https?://drive\.google\.com/file/d/([a-zA-Z0-9_-]+)", url)
    if not m:
        m = re.search(r"[?&]id=([a-zA-Z0-9_-]+)", url)
    if m:
        file_id = m.group(1)

    # resourcekey=xxxxx が付いている場合は取得
    rk = None
    m2 = re.search(r"[?&]resourcekey=([^&]+)", url)
    if m2:
        rk = m2.group(1)

    return file_id, rk


# ======= Google Docs → Docxバイト =======
def export_google_doc_as_docx(drive, file_id: str) -> bytes:
    request = drive.files().export(
        fileId=file_id,
        mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    buf = io.BytesIO()
    downloader = MediaIoBaseDownload(buf, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return buf.getvalue()

# ======= Drive上のdocxをダウンロード =======
def download_drive_docx(drive, file_id: str, resource_key: str | None = None) -> bytes:
    # メタ取得（共有ドライブ対応 + resourceKey対応）
    meta = drive.files().get(
        fileId=file_id,
        fields="id,name,mimeType,driveId",
        supportsAllDrives=True,
        **({"resourceKey": resource_key} if resource_key else {})
    ).execute()
    mime = meta.get("mimeType", "")

    if mime == "application/vnd.google-apps.document":
        # Google Docs → docx にエクスポート（resourceKeyは不要）
        request = drive.files().export(
            fileId=file_id,
            mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            # export は supportsAllDrives/resourceKey を受け付けないのでこのままでOK
        )
        buf = io.BytesIO()
        downloader = MediaIoBaseDownload(buf, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        return buf.getvalue()

    elif mime in (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "application/msword",
    ):
        # 素の docx（共有ドライブ + resourceKey 対応）
        request = drive.files().get_media(
            fileId=file_id,
            supportsAllDrives=True,
            **({"resourceKey": resource_key} if resource_key else {})
        )
        buf = io.BytesIO()
        downloader = MediaIoBaseDownload(buf, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        return buf.getvalue()

    else:
        raise ValueError(f"未対応のファイル形式です: {mime}")

        
# --- docx → テキスト ---
def extract_docx_text(file_bytes: bytes, prefer_docx2txt: bool = True) -> str:
    """docx→テキスト。prefer_docx2txt=True なら docx2txt 優先。表セルも拾う。"""
    if prefer_docx2txt:
        try:
            import tempfile, docx2txt
            with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tf:
                tf.write(file_bytes)
                path = tf.name
            text = docx2txt.process(path) or ""
            try: os.remove(path)
            except Exception: pass
            if text.strip():
                return text
        except Exception:
            pass
    try:
        import docx
        doc = docx.Document(io.BytesIO(file_bytes))
        parts = [p.text for p in doc.paragraphs]
        for tb in doc.tables:
            for row in tb.rows:
                for cell in row.cells:
                    cell_txt = "\n".join(p.text for p in cell.paragraphs)
                    if cell_txt.strip():
                        parts.append(cell_txt)
        text = "\n".join(parts)
        if text.strip():
            return text
    except Exception:
        pass
    try:
        import tempfile, docx2txt
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tf:
            tf.write(file_bytes)
            path = tf.name
        text = docx2txt.process(path) or ""
        try: os.remove(path)
        except Exception: pass
        return text
    except Exception as e:
        return f"(docx読み込み失敗: {e})"

# ========= インライン差分（“必要なところだけ”をハイライト） =========
PHRASE_TOKEN_RE = re.compile(
    r"[ 　\t]+|"                              # 空白
    r"[。、，．：；！？!?]+|"                  # 句読点類
    r"[（）\(\)「」『』【】\[\]]|"            # 括弧類
    r"[A-Za-z]+|\d+|"                         # 英数字の連なり
    r"[\u3040-\u30FFー]+|"                    # かな・カナ
    r"[\u4E00-\u9FFF]+|"                      # 漢字
    r"."                                      # その他1文字
)

def tokenize_phrases(s: str) -> List[str]:
    return [tok for tok in PHRASE_TOKEN_RE.findall(s)]

def char_diff(a: str, b: str) -> Tuple[str, str]:
    """文字レベルの最小ハイライト（必要箇所のみ .ins/.del）"""
    ta, tb = list(a), list(b)
    sm = difflib.SequenceMatcher(a=ta, b=tb, autojunk=False)
    out_a, out_b = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        sa = "".join(ta[i1:i2]); sb = "".join(tb[j1:j2])
        if tag == "equal":
            out_a.append(ihtml.escape(sa)); out_b.append(ihtml.escape(sb))
        elif tag == "delete":
            out_a.append(f"<span class='del'>{ihtml.escape(sa)}</span>")
        elif tag == "insert":
            out_b.append(f"<span class='ins'>{ihtml.escape(sb)}</span>")
        elif tag == "replace":
            out_a.append(f"<span class='del'>{ihtml.escape(sa)}</span>")
            out_b.append(f"<span class='ins'>{ihtml.escape(sb)}</span>")
    return "".join(out_a), "".join(out_b)

def inline_word_diff(a: str, b: str) -> Tuple[str, str]:
    """フレーズ→必要箇所は文字レベルで精緻化。"""
    pa, pb = tokenize_phrases(a or ""), tokenize_phrases(b or "")
    sm = difflib.SequenceMatcher(a=pa, b=pb, autojunk=False)
    out_a, out_b = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        sa = "".join(pa[i1:i2]); sb = "".join(pb[j1:j2])
        if tag == "equal":
            out_a.append(ihtml.escape(sa)); out_b.append(ihtml.escape(sb))
        elif tag == "delete":
            out_a.append(f"<span class='del'>{ihtml.escape(sa)}</span>")
        elif tag == "insert":
            out_b.append(f"<span class='ins'>{ihtml.escape(sb)}</span>")
        elif tag == "replace":
            na, nb = i2 - i1, j2 - j1
            m = max(na, nb)
            for k in range(m):
                fa = pa[i1+k] if k < na else ""
                fb = pb[j1+k] if k < nb else ""
                if fa and fb:
                    ca, cb = char_diff(fa, fb)
                    out_a.append(ca); out_b.append(cb)
                elif fa and not fb:
                    out_a.append(f"<span class='del'>{ihtml.escape(fa)}</span>")
                elif fb and not fa:
                    out_b.append(f"<span class='ins'>{ihtml.escape(fb)}</span>")
    return "".join(out_a), "".join(out_b)

# --- スプレッドシート装飾用の “差分スパン” 生成（ノイズ抑制つき） ---
def char_diff_spans(a: str, b: str):
    """文字レベルの差分 → spans（句読点/かな1字は基本ノイズとして除外）"""
    a, b = a or "", b or ""
    JUNK_CHARS = set(" \t\r\n、。，．：；・（）()「」『』【】[]！？!?　")
    def is_junk(ch: str) -> bool:
        return (ch in JUNK_CHARS) or bool(re.fullmatch(r"[ぁ-んァ-ヶー]", ch))

    ta, tb = list(a), list(b)
    sm = difflib.SequenceMatcher(isjunk=is_junk, a=ta, b=tb, autojunk=False)
    out_a, out_b = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        sa = "".join(ta[i1:i2]); sb = "".join(tb[j1:j2])
        if tag == "equal":
            if sa: out_a.append({"t": sa})
            if sb: out_b.append({"t": sb})
        elif tag == "delete":
            if sa: out_a.append({"t": sa, "del": True})
        elif tag == "insert":
            if sb: out_b.append({"t": sb, "ins": True})
        elif tag == "replace":
            if sa: out_a.append({"t": sa, "del": True})
            if sb: out_b.append({"t": sb, "ins": True})

    def filter_noise(spans):
        kept = []
        for s in spans:
            t = s.get("t","")
            if ("ins" in s or "del" in s) and len(t) == 1 and re.fullmatch(r"[ぁ-んァ-ヶー、。，．：；！？!?]", t):
                continue
            kept.append(s)
        return kept
    return filter_noise(out_a), filter_noise(out_b)

def spans_word_diff(a: str, b: str):
    """フレーズ→文字の二段階で、必要箇所だけハイライトする spans を返す。"""
    def tok(s: str): return [t for t in PHRASE_TOKEN_RE.findall(s or "")]
    def token_is_junk(t: str) -> bool:
        return bool(re.fullmatch(r"[ \t\r\n　]+|[、。，．：；！？!?（）\(\)「」『』【】\[\]]+", t or ""))
    pa, pb = tok(a), tok(b)
    sm = difflib.SequenceMatcher(isjunk=token_is_junk, a=pa, b=pb, autojunk=False)
    out_a, out_b = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        sa = "".join(pa[i1:i2]); sb = "".join(pb[j1:j2])
        if tag == "equal":
            if sa: out_a.append({"t": sa})
            if sb: out_b.append({"t": sb})
        elif tag in ("delete", "insert"):
            if tag == "delete" and sa: out_a.append({"t": sa, "del": True})
            if tag == "insert" and sb: out_b.append({"t": sb, "ins": True})
        elif tag == "replace":
            ca, cb = char_diff_spans(sa, sb)
            out_a.extend(ca); out_b.extend(cb)
    return out_a, out_b

# ========= 構造化ログ（CSV/シート用） =========
# --- 差分を構造化 ---
def extract_changes(a_text: str, b_text: str, doc_name: str, customer: str, max_len: int = 1000) -> List[Dict]:
    """CSV/スプシ向けの差分レコード配列を生成（最小単位ハイライト）。"""
    a_lines = read_text_lines(a_text)
    b_lines = read_text_lines(b_text)
    sections_a = build_sections(a_text)
    sections_b = build_sections(b_text)

    out: List[Dict] = []
    s = difflib.SequenceMatcher(a=a_lines, b=b_lines, autojunk=False)

    for op, i1, i2, j1, j2 in s.get_opcodes():
        if op == "equal":
            continue

        if op == "delete":
            # A側にのみある行（削除）
            for i in range(i1, i2):
                raw = a_lines[i].strip()
                if not raw:
                    continue
                t_disp = strip_header_prefix(raw)[:max_len]  # 見出し除去
                tag = nearest_tag(sections_a, i)
                out.append({
                    "timestamp": datetime.now(ZoneInfo("Asia/Tokyo")).strftime("%Y-%m-%d %H:%M:%S"),
                    "customer": customer, "doc": doc_name,
                    "section": tag or "", "change_type": "removed",
                    "before": t_disp, "after": None,
                    "before_spans": ([{"t": t_disp, "del": True}] if t_disp else []),
                    "after_spans": []
                })

        elif op == "insert":
            # B側にのみある行（追加）
            for j in range(j1, j2):
                raw = b_lines[j].strip()
                if not raw:
                    continue
                t_disp = strip_header_prefix(raw)[:max_len]  # 見出し除去
                tag = nearest_tag(sections_b, j) or nearest_tag(sections_a, i1 - 1)
                out.append({
                    "timestamp": datetime.now(ZoneInfo("Asia/Tokyo")).strftime("%Y-%m-%d %H:%M:%S"),
                    "customer": customer, "doc": doc_name,
                    "section": tag or "", "change_type": "added",
                    "before": None, "after": t_disp,
                    "before_spans": [],
                    "after_spans": ([{"t": t_disp, "ins": True}] if t_disp else [])
                })

        elif op == "replace":
            # 置換ブロック：見出しを外した本文だけで比較
            before_raw = " ".join([strip_header_prefix(a_lines[k].strip())
                                   for k in range(i1, i2) if a_lines[k].strip()])
            after_raw  = " ".join([strip_header_prefix(b_lines[k].strip())
                                   for k in range(j1, j2) if b_lines[k].strip()])

            if not before_raw and not after_raw:
                continue

            before_clip = (before_raw or "")[:max_len]
            after_clip  = (after_raw  or "")[:max_len]

            # 最小単位の差分スパンを生成（語句→文字）
            ba_spans, af_spans = spans_word_diff(before_clip, after_clip)
            has_del = any(s.get("del") for s in ba_spans)
            has_ins = any(s.get("ins") for s in af_spans)

            # ★フォールバック方針を変更：
            # ・挿入だけ（has_ins & !has_del）→ before は等価部分のみ＝取り消し線なし
            # ・削除だけ（has_del & !has_ins）→ after は等価部分のみ＝追加強調なし
            # ・どちらもない（まれに差分検出ゼロなのに非一致）だけ、両側を全強調
            if (before_clip != after_clip) and (not has_del and not has_ins):
                ba_spans = [{"t": before_clip, "del": True}] if before_clip else []
                af_spans = [{"t": after_clip, "ins": True}] if after_clip else []

            tag = nearest_tag(sections_b, j1) or nearest_tag(sections_a, i1)
            out.append({
                "timestamp": datetime.now(ZoneInfo("Asia/Tokyo")).strftime("%Y-%m-%d %H:%M:%S"),
                "customer": customer, "doc": doc_name,
                "section": tag or "", "change_type": "modified",
                "before": before_clip or None, "after": after_clip or None,
                "before_spans": ba_spans, "after_spans": af_spans
            })

    return out


# ========= サイドバイサイドHTML =========
def html_diff(a_text: str, b_text: str) -> str:
    a_lines = read_text_lines(a_text)
    b_lines = read_text_lines(b_text)
    sections_a = build_sections(a_text)
    sections_b = build_sections(b_text)

    s = difflib.SequenceMatcher(a=a_lines, b=b_lines, autojunk=False)
    rows = []
    for op, i1, i2, j1, j2 in s.get_opcodes():
        if op == "equal":
            continue
        if op == "delete":
            for i in range(i1, i2):
                tag = nearest_tag(sections_a, i)
                rows.append(("removed", i+1, "", a_lines[i], "", tag or ""))
        elif op == "insert":
            for j in range(j1, j2):
                tag = nearest_tag(sections_b, j) or nearest_tag(sections_a, i1-1)
                rows.append(("added", "", j+1, "", b_lines[j], tag or ""))
        elif op == "replace":
            n = max(i2 - i1, j2 - j1)
            for k in range(n):
                lno = (i1+k+1) if (i1+k) < i2 else ""
                rno = (j1+k+1) if (j1+k) < j2 else ""
                ltx = a_lines[i1+k] if (i1+k) < i2 else ""
                rtx = b_lines[j1+k] if (j1+k) < j2 else ""
                tag = nearest_tag(sections_b, j1) or nearest_tag(sections_a, i1)
                rows.append(("modified", lno, rno, ltx, rtx, tag or ""))

    css = """
<style>
  table { border-collapse: collapse; width: 100%; table-layout: fixed; }
  th, td { border: 1px solid #e5e7eb; padding: 6px 8px; vertical-align: top; }
  th { background: #f8fafc; font-weight: 600; }
  td.num { width: 60px; text-align: right; color: #64748b; }
  td.text { white-space: pre-wrap; word-wrap: break-word; }
  tr.add td { background: #f0fdf4; }
  tr.del td { background: #fef2f2; }
  tr.mod td { background: #fffbeb; }
  .sec  { display:inline-block; font-size: 12px; color:#475569; background:#e2e8f0; border-radius:10px; padding:1px 6px; margin-right:6px; }
  .legend { margin: 8px 0 12px; }
  .legend span { display:inline-block; padding:2px 8px; border-radius:8px; margin-right:8px; font-size:12px; }
  .lg-add { background:#f0fdf4; } .lg-del { background:#fef2f2; } .lg-mod { background:#fffbeb; }
  .ins { background:#bbf7d0; }             /* 追加 */
  .del { background:#fecaca; text-decoration: line-through; } /* 削除 */
</style>
"""
    header = "<div class='legend'><span class='lg-add'>追加</span><span class='lg-del'>削除</span><span class='lg-mod'>修正</span></div>"
    table = ["<table><tr><th colspan='2'>Baseline</th><th colspan='2'>Customer</th></tr>"]

    for typ, lno, rno, ltx, rtx, sec in rows:
        cls = "add" if typ == "added" else "del" if typ == "removed" else "mod"
        left_sec  = f"<span class='sec'>{ihtml.escape(sec)}</span>" if (sec and typ != "added")   else ""
        right_sec = f"<span class='sec'>{ihtml.escape(sec)}</span>" if (sec and typ != "removed") else ""

        l_body = strip_header_prefix(ltx or "")
        r_body = strip_header_prefix(rtx or "")

        if typ == "added":
            left_text  = ihtml.escape(l_body)
            right_text = f"<span class='ins'>{ihtml.escape(r_body)}</span>"
        elif typ == "removed":
            left_text  = f"<span class='del'>{ihtml.escape(l_body)}</span>"
            right_text = ihtml.escape(r_body)
        else:  # modified
            la, rb = inline_word_diff(l_body, r_body)
            left_text, right_text = la, rb

        table.append(
            f"<tr class='{cls}'>"
            f"<td class='num'>{ihtml.escape(str(lno))}</td>"
            f"<td class='text'>{left_sec}{left_text}</td>"
            f"<td class='num'>{ihtml.escape(str(rno))}</td>"
            f"<td class='text'>{right_sec}{right_text}</td>"
            f"</tr>"
        )

    table.append("</table>")
    return css + header + "\n".join(table)

# ========= 書き出し =========
import tempfile

# === 自分用CSV（装飾なし・スプシと同じ7列）ユーティリティ ===
import io as _io, csv as _csv

CSV_HEADER = ["timestamp","customer","doc","section","change_type","before","after"]

def read_personal_csv(file) -> list[dict]:
    """アップロードされた既存CSVを読み込む（UTF-8/BOM対応）。ヘッダが違っても列名で吸収。"""
    data = file.read()
    # BOMあり/なし両対応
    text = data.decode("utf-8-sig") if isinstance(data, (bytes, bytearray)) else str(data)
    buf = _io.StringIO(text)
    rdr = _csv.reader(buf)
    rows = list(rdr)
    if not rows:
        return []
    header = rows[0]
    # 期待ヘッダに寄せる（足りない列は空文字）
    col_idx = {name: (header.index(name) if name in header else None) for name in CSV_HEADER}
    out = []
    for r in rows[1:]:
        rec = {}
        for name in CSV_HEADER:
            idx = col_idx[name]
            rec[name] = (r[idx] if idx is not None and idx < len(r) else "")
        out.append(rec)
    return out

def merge_personal_log(existing: list[dict], new_rows: list[dict]) -> list[dict]:
    """既存CSVに今回の差分を追記（内容ベースで重複排除）。timestampは最初に入っていた方を優先。"""
    def key(rec):
        # 内容同一なら重複とみなす（timestampは除外）
        return (
            rec.get("customer",""), rec.get("doc",""), rec.get("section",""),
            rec.get("change_type",""), rec.get("before",""), rec.get("after","")
        )
    merged = {}
    # 先に既存を入れ、同じ内容が後から来たらスキップ（既存timestampを残す）
    for r in existing or []:
        merged[key(r)] = r
    for r in new_rows or []:
        k = key(r)
        if k in merged:
            # 既存がある場合は timestamp は古い方を残す（必要なら新しい方に変えてもOK）
            continue
        merged[k] = r
    # 安全のためヘッダ順で整形
    out = [{h: rec.get(h,"") for h in CSV_HEADER} for rec in merged.values()]
    # 見やすさのため timestamp 昇順で並べ替え
    out.sort(key=lambda r: r.get("timestamp",""))
    return out

def build_csv_bytes_plain(rows: list[dict]) -> bytes:
    """装飾なしCSV（Excel互換のBOM付UTF-8）をメモリで生成して返す。"""
    buf = _io.StringIO()
    w = _csv.writer(buf)
    w.writerow(CSV_HEADER)
    for r in rows or []:
        w.writerow([
            r.get("timestamp",""), r.get("customer",""), r.get("doc",""),
            r.get("section",""), r.get("change_type",""),
            (r.get("before") or "").replace("\n"," "),
            (r.get("after")  or "").replace("\n"," "),
        ])
    return ("\ufeff" + buf.getvalue()).encode("utf-8")


def post_to_apps_script(rows, endpoint: str, token: str = "") -> bool:
    """GAS /exec に rows を送る。302リダイレクトも許容し、ok:true を確認。"""
    if not endpoint or not rows:
        return False
    payload = {"rows": rows}
    if token:
        payload["token"] = token
    try:
        res = requests.post(endpoint, json=payload, timeout=20, allow_redirects=True)
        # 可能なら JSON を解析
        try:
            data = res.json()
        except Exception:
            data = {}
        return (res.status_code == 200) and (data.get("ok") is True or '"ok":true' in res.text)
    except Exception:
        return False

# ========= Streamlit UI =========
st.set_page_config(page_title="NDA差分", layout="wide")
st.title("NDA確認ツール")
st.caption("二つの .docx を比較して差分を表示・記録します")
st.markdown(
    f"""
    <div style="margin: 1em 0;">
        <a href="{SHEET_URL}" target="_blank">
            <button style="
                background-color:#2563eb;
                color:white;
                font-size:18px;
                padding:12px 24px;
                border:none;
                border-radius:12px;
                cursor:pointer;
            ">
                📄 共有スプレッドシートを開く
            </button>
        </a>
    </div>
    """,
    unsafe_allow_html=True
)


with st.sidebar:
    st.header("設定")
    mycsv_file = st.file_uploader("自分のCSVを読み込む（任意）", type=["csv"], key="mycsv")
    if mycsv_file is not None:
        st.session_state["my_rows"] = read_personal_csv(mycsv_file)
        st.caption(f"マイログ読込：{len(st.session_state['my_rows'])} 行")
    app_token = st.text_input("Apps Script Token", value=os.environ.get("APPS_SCRIPT_TOKEN",""), type="password")
    prefer_docx2txt = st.checkbox("docx2txtを優先（改行・表に強い）", value=True)
    split_choice = st.selectbox("改行の粒度", ["段落のまま", "句点・号で改行（日本語NDA向け）"])

SPLIT_MODE = "jp_sentence" if split_choice != "段落のまま" else "paragraph"

# ---- アップローダ（再実行対策でセッションに保存） ----
col1, col2 = st.columns(2)
with col1:
    st.subheader("基準NDA（固定）")
    try:
        baseline_bytes = load_baseline_bytes()
        st.success(f"基準NDAを読み込みました ({len(baseline_bytes):,} bytes / hash {sha256_hex(baseline_bytes)}) ")
    except Exception as e:
        st.error("基準NDAファイルを読み込めませんでした。assets/BASE_NDA.docxを配置してください。")
        st.exception(e)
        st.stop()
        
    with st.expander("一時的に基準NDAを差し替える", expanded=False):
        tmp_base = st.file_uploader("代替の基準NDA（.docx）", type=["docx"], key="tmp_base_docx")
        if tmp_base is not None:
            baseline_bytes = tmp_base.getvalue()
            st.info(f"一時基準に切り替えました ({len(baseline_bytes):,} bytes / hash {sha256_hex(baseline_bytes)}) ")

with col2:
    st.subheader("お客様版（.docx）")
    cust_file = st.file_uploader("アップロード（.docxのみ）", type=["docx"], key="cust_docx")
    if cust_file is not None:
        st.session_state["cust_bytes"] = cust_file.getvalue()
        st.session_state["cust_name"]  = cust_file.name
    st.caption("または Google Docs/Drive のURLを貼って取得する↓")
    cust_url = st.text_input("お客様版URL")

# ---- メタ情報 ----
meta1, meta2 = st.columns(2)
with meta1:
    customer = st.text_input("ドキュメント名/バージョン名（任意）", "")
with meta2:
    doc_name = st.text_input("お客様名（任意）", "")

c1, c2, c3 = st.columns(3)
go = c1.button("差分を解析")
save_csv = c2.button("CSVに保存")
send_sheet = c3.button("Googleシートに送信")

# ---- 差分解析 ----
if go:
    # 1) お客様版bytesを用意（URL用意→それがなければアップロード）
    cust_bytes = None

    if cust_url.strip():
        try:
            file_id, resource_key = extract_file_id_and_key(cust_url.strip())
            if not file_id:
                st.error("Google Docs/Drive のURL形式ではありません。")
                st.stop()
            drive = get_drive_client()
            cust_bytes = download_drive_docx(drive, file_id, resource_key)
            st.info(f"Googleから取得しました（{len(cust_bytes):,} bytes) ")
        except Exception as e:
            st.error("Googleからの取得に失敗しました。サービスアカウントの共有設定/URLをご確認ください。")
            st.exception(e)
            st.stop()
    else:
        cust_bytes = st.session_state.get("cust_bytes")

    if not cust_bytes:
        st.warning("お客様版NDAをアップロードしてください。")
    else:
        base_text = extract_docx_text(baseline_bytes, prefer_docx2txt=prefer_docx2txt)
        cust_text = extract_docx_text(cust_bytes, prefer_docx2txt=prefer_docx2txt)
        if not base_text.strip() or not cust_text.strip():
            st.error("docxの読み込みに失敗しました。ファイル内容をご確認ください。")
        else:
            changes = extract_changes(base_text, cust_text, customer, doc_name)
            st.session_state["changes"] = changes
            st.session_state["html"] = html_diff(base_text, cust_text)


# ---- 表示 ----
if "html" in st.session_state:
    st.subheader("差分比較")
    components.html(st.session_state["html"], height=720, scrolling=True)

# ---- 書き出し ----
# 差分表示の下あたりに追加（changes が作られた後）
rows_now = st.session_state.get("changes") or []
if rows_now:
    # 1) 今回の結果だけDL
    st.download_button(
        "今回の結果だけCSVダウンロード",
        data=build_csv_bytes_plain(rows_now),
        file_name=f"nda_changes_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
        mime="text/csv",
    )

    # 2) 既存マイログに追記してDL（サーバには保存しません）
    existing = st.session_state.get("my_rows") or []
    merged = merge_personal_log(existing, rows_now)
    st.download_button(
        "マイCSVに追記してダウンロード（自分専用ログを更新）",
        data=build_csv_bytes_plain(merged),
        file_name="my_nda_log.csv",
        mime="text/csv",
        help="次回このCSVをサイドバーで読み込めば、続きから履歴を伸ばせます",
    )


   
if send_sheet:
    rows = st.session_state.get("changes") or []
    if not rows:
        st.info("送信する変更がありません。先に『差分を解析』を実行してください")
    elif not app_token.strip():
        st.warning("Apps Script Tokenを入力してください")
    else:
        ok = post_to_apps_script(rows, FIXED_ENDPOINT, token=app_token.strip())
        if ok:
            st.success("Googleスプレッドシートへ送信しました")
        else:
            st.error("送信に失敗しました。URL（/exec）やGASの公開設定、トークンを確認してください")

st.divider()