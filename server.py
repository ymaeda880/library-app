# -*- coding: utf-8 -*-
# library_app/server.py
from __future__ import annotations

import os, io, csv, re, zipfile, json
from typing import List, Optional, Tuple
from pathlib import Path

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from openai import OpenAI

# ========= 0) OPENAI_API_KEY 読み込み (.streamlit/secrets.toml → .env → env) =========
def load_secrets_from_streamlit() -> None:
    try:
        import toml  # requirements.txt に toml
    except Exception:
        return
    secret_path = Path(__file__).resolve().parent / ".streamlit" / "secrets.toml"
    if secret_path.exists():
        try:
            data = toml.load(secret_path)
            for k, v in data.items():
                if isinstance(v, (str, int, float)):
                    os.environ.setdefault(str(k), str(v))
        except Exception:
            pass

def load_env() -> None:
    try:
        from dotenv import load_dotenv  # requirements.txt に python-dotenv
        load_dotenv()
    except Exception:
        pass

load_secrets_from_streamlit()
load_env()

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
if not OPENAI_API_KEY:
    raise RuntimeError("OPENAI_API_KEY が設定されていません。(.streamlit/secrets.toml か .env を確認)")

client = OpenAI(api_key=OPENAI_API_KEY)
MODEL = "gpt-4o-mini"

# ========= 1) CSV/XLSX ロバスト読込（TSV/CSV/UTF-16/Shift_JIS/xlsx） =========
BASE_DIR = Path(__file__).resolve().parent

# 既定は SKS_booklist.csv（サンプルではなく本番ファイル）
CSV_PATH = BASE_DIR / "SKS_booklist.csv"
# 必要なら web_front 側に置く場合の例:
# CSV_PATH = BASE_DIR.parent / "web_front" / "SKS_booklist.csv"

def try_decode(binary: bytes, encs: list[str]) -> Tuple[str, str]:
    for enc in encs:
        try:
            return binary.decode(enc), enc
        except Exception:
            continue
    return binary.decode("utf-8", errors="ignore"), "utf-8(ignore)"

def sniff_delimiter(sample_text: str) -> str:
    sample = sample_text[:20000]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;")
        return dialect.delimiter
    except Exception:
        cnt = {",": sample.count(","), "\t": sample.count("\t"), ";": sample.count(";")}
        if any(cnt.values()):
            return max(cnt, key=cnt.get)
        # デフォルトはタブ優先（TSV 対応）
        return "\t"

def load_csv_or_xlsx(path: Path):
    """
    CSV/TSV/UTF-16/BOM/Shift_JIS だけでなく、拡張子偽装の .xlsx も読む。
    戻り値: headers(list[str]), rows(list[list[str]]), meta(dict)
    """
    meta = {"size": 0, "encoding": None, "delimiter": None,
            "line_count": 0, "file_kind": None, "preview": None}
    if not path.exists():
        return [], [], meta

    b = path.read_bytes()
    meta["size"] = len(b)

    # .xlsx 判定（ZIPシグネチャ＆Content_Types）
    is_zip = b[:2] == b"PK"
    if is_zip:
        try:
            with zipfile.ZipFile(io.BytesIO(b)) as z:
                if "[Content_Types].xml" in z.namelist():
                    meta["file_kind"] = "xlsx"
                    import openpyxl  # requirements.txt に openpyxl
                    wb = openpyxl.load_workbook(filename=io.BytesIO(b), read_only=True, data_only=True)
                    ws = wb.active
                    data = [[(c.value if c.value is not None else "") for c in row] for row in ws.iter_rows()]
                    # 先頭空行スキップ
                    while data and all((str(x).strip() == "" for x in data[0])):
                        data.pop(0)
                    if not data:
                        return [], [], meta
                    headers = [str(h).strip() for h in data[0]]
                    rows = [[str(x).strip() if x is not None else "" for x in r] for r in data[1:]]
                    return headers, rows, meta
        except Exception:
            pass  # ダメならテキストとして読む

    # テキスト（CSV/TSV/UTF-16/Shift_JISなど）
    meta["file_kind"] = "text"
    text, used_enc = try_decode(b, ["utf-8-sig", "utf-8", "cp932", "utf-16", "utf-16le", "utf-16be"])
    meta["encoding"] = used_enc

    # 改行正規化＋先頭空行除去
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"^\s*\n+", "", text)

    meta["preview"] = text[:200]
    meta["line_count"] = text.count("\n") + 1
    delim = sniff_delimiter(text)
    meta["delimiter"] = "\\t" if delim == "\t" else delim

    reader = csv.reader(io.StringIO(text), delimiter=delim)
    all_rows = [row for row in reader if row is not None]
    all_rows = [r for r in all_rows if any(str(c).strip() for c in r)]
    if not all_rows:
        return [], [], meta

    headers = [str(h).strip() for h in all_rows[0]]
    rows = [list(map(lambda x: str(x).strip(), r)) for r in all_rows[1:]]

    # ヘッダが実はデータ行っぽい場合 → 自動列名
    if not any(headers) or all(re.fullmatch(r"[0-9.\-]+", h or "") for h in headers):
        coln = max((len(r) for r in all_rows), default=0)
        headers = [f"col{i+1}" for i in range(coln)]
        rows = [list(map(str, r)) for r in all_rows]

    return headers, rows, meta

headers: List[str] = []
rows: List[List[str]] = []
csv_meta = {"size": 0, "encoding": None, "delimiter": None, "file_kind": None}
if CSV_PATH:
    headers, rows, csv_meta = load_csv_or_xlsx(CSV_PATH)

# ========= 2) 列インデックス推定（ファジー） =========
def norm(s: str) -> str:
    try:
        import unicodedata
        s = unicodedata.normalize("NFKC", s)
    except Exception:
        pass
    s = s.strip().lower()
    s = re.sub(r"[\s　_・\-／/()\[\]（）:：]", "", s)
    return s

def ascii_fold(s: str) -> str:
    """アクセント等を落として英字化（英タイトルのゆらぎに強くする）"""
    import unicodedata
    if not s:
        return ""
    s2 = unicodedata.normalize("NFKD", s)
    s2 = "".join(ch for ch in s2 if unicodedata.category(ch) != "Mn")
    s2 = s2.encode("ascii", "ignore").decode("ascii", "ignore")
    out = []
    for ch in s2:
        out.append(ch if ch.isalnum() else " ")
    return " ".join("".join(out).split()).lower()

def find_idx_fuzzy(hs: List[str], cands: List[str]) -> Optional[int]:
    if not hs: return None
    Hn = [norm(h) for h in hs]
    Cn = [norm(c) for c in cands]
    # 完全一致
    for i, h in enumerate(Hn):
        if h in Cn: return i
    # 部分一致
    for i, h in enumerate(Hn):
        if any(c in h for c in Cn): return i
    # 逆包含
    for i, h in enumerate(Hn):
        if any(h in c for c in Cn): return i
    return None

# === 新仕様に合わせた列検出 ===
# 基本（タイトル／発行年）
TITLE_IDX = find_idx_fuzzy(headers, ["タイトル", "title", "書名", "題名"])
YEAR_IDX  = find_idx_fuzzy(headers, ["発行年", "出版年", "year", "刊行年"])
if TITLE_IDX is None and headers: TITLE_IDX = 0
# YEAR は保険（古いファイルでも 3 列目前後にあることが多い）
if YEAR_IDX is None and len(headers) >= 4: YEAR_IDX = 3

# 追加メタ列（名称の揺れに強く）
EDITOR_IDX    = find_idx_fuzzy(headers, ["編著者", "編集者", "著者"])
PUBLISHER_IDX = find_idx_fuzzy(headers, ["発行者", "出版社", "出版者"])

# 分類: NDC（「分類: NDC」「分類：NDC」「分類 ndc」など幅広く拾う）
CATEGORY_IDX  = find_idx_fuzzy(
    headers,
    ["分類: NDC", "分類：NDC", "分類:ndc", "分類 ndc", "分類", "ndc", "category"]
)

# 棚番号-段（旧: 棚番号／棚 も拾う）
SHELF_IDX     = find_idx_fuzzy(headers, ["棚番号-段", "棚番号・段", "棚番号", "棚"])

# 請求記号（任意）
CALLNO_IDX    = find_idx_fuzzy(headers, ["請求記号", "請求", "callno"])

# 注記（長い正式名＋短縮）
NOTE_IDX      = find_idx_fuzzy(
    headers,
    ["注記：原著名／仮訳、ISBN等", "注記:原著名/仮訳,ISBN等", "注記", "備考"]
)

# ★ 新規 3 カラム
LANGUAGE_IDX  = find_idx_fuzzy(headers, ["言語", "language"])
RARE_IDX      = find_idx_fuzzy(headers, ["貴重書"])
TAGS_IDX      = find_idx_fuzzy(headers, ["タグ", "tags"])

def cell(row: List[str], idx: Optional[int]) -> str:
    if idx is None: return ""
    return row[idx] if 0 <= idx < len(row) else ""

# ========= 3) FastAPI =========
app = FastAPI()
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"], allow_credentials=True,
    allow_methods=["*"], allow_headers=["*"],
)

class SearchReq(BaseModel):
    query: str
    top_k: int = 20
    sort: Optional[str] = None  # "new" | "old" | None
    use_gpt_rewrite: bool = True

class SearchHit(BaseModel):
    title: str
    editor: Optional[str] = ""
    publisher: Optional[str] = ""
    year: Optional[str] = None
    category: Optional[str] = ""
    shelf: Optional[str] = ""
    callno: Optional[str] = ""
    note: Optional[str] = ""
    language: Optional[str] = ""  # 新規
    rare: Optional[str] = ""      # 新規
    tags: Optional[str] = ""      # 新規
    score: float

class SearchRes(BaseModel):
    total: int
    used_query: str
    rewrite_status: str
    hits: List[SearchHit]
    note: Optional[str] = None

@app.get("/health")
def health():
    return {
        "csv_path": str(CSV_PATH) if CSV_PATH else None,
        "rows": len(rows),
        "headers": headers,
        "TITLE_IDX": TITLE_IDX,
        "YEAR_IDX": YEAR_IDX,
        "EDITOR_IDX": EDITOR_IDX,
        "PUBLISHER_IDX": PUBLISHER_IDX,
        "CATEGORY_IDX": CATEGORY_IDX,
        "SHELF_IDX": SHELF_IDX,
        "CALLNO_IDX": CALLNO_IDX,
        "NOTE_IDX": NOTE_IDX,
        "LANGUAGE_IDX": LANGUAGE_IDX,
        "RARE_IDX": RARE_IDX,
        "TAGS_IDX": TAGS_IDX,
        "meta": csv_meta,
    }

# ========= 4) 日本語→英語も含むキーワード抽出 & バイリンガル一致 =========
def get_keywords(query: str) -> tuple[list[str], str, str]:
    """
    日本語クエリでも英語文献に当たるよう、
    JA/EN/ローマ字を含む短語配列を JSON で生成。
    返り値: (keywords, used_query, rewrite_status)
    """
    prompt = f"""
与えられた検索文から、タイトル検索に有用な短いキーワードを
日本語(JA)・英語(EN)の両方で出力してください。
日本語固有名詞は EN 側にローマ字も含めてください（例: 明治神宮→Meiji Jingu）。
フォーマットは必ず次のJSONのみ：
{{"ja":["...","..."], "en":["...","..."], "used_query":"...", "notes":""}}

検索文: {query}
"""
    ja, en, used_query, status = [], [], (query or "").strip(), "rewrite_skipped"
    try:
        if not query:
            return [], used_query, "empty_query"
        if not OPENAI_API_KEY:
            return [query], used_query, "rewrite_disabled"

        if not client:
            return [query], used_query, "rewrite_client_none"

        if not isinstance(query, str):
            query = str(query)

        resp = client.chat.completions.create(
            model=MODEL,
            messages=[{"role": "user", "content": prompt}],
            temperature=0.2,
        )
        txt = resp.choices[0].message.content.strip()
        obj = json.loads(txt)
        ja = [str(x).strip() for x in (obj.get("ja") or []) if str(x).strip()]
        en = [str(x).strip() for x in (obj.get("en") or []) if str(x).strip()]
        uq = obj.get("used_query")
        if isinstance(uq, str) and uq.strip():
            used_query = uq.strip()
        status = "rewrite_ok"
    except Exception:
        toks = [w for w in str(query).split() if str(w).strip()]
        ja, en = toks, toks
        status = "rewrite_failed"

    # 重複除去して連結
    all_k = ja + en
    seen, out = set(), []
    for k in all_k:
        nk = k.lower().strip()
        if nk and nk not in seen:
            seen.add(nk); out.append(nk)
    if not out and used_query:
        out = [used_query]
    return out, used_query, status

def row_text_for_match(r: list[str], title_idx: int, use_extra_fields: bool = True) -> str:
    """検索対象テキスト（タイトル＋任意で他列も結合）"""
    parts = []
    t = cell(r, title_idx)
    if t: parts.append(t)
    if use_extra_fields:
        for idx in (EDITOR_IDX, PUBLISHER_IDX, NOTE_IDX, CATEGORY_IDX, LANGUAGE_IDX, RARE_IDX, TAGS_IDX):
            v = cell(r, idx)
            if v: parts.append(v)
    return "  ".join(parts)

def score_text(text: str, kws: list[str]) -> float:
    """日本語原文と英語化(ascii_fold)の両方で一致を評価"""
    if not text: return 0.0
    T_raw = norm(text)
    T_en  = ascii_fold(text)
    s = 0.0
    for kw in kws:
        k_raw = norm(kw)
        k_en  = ascii_fold(kw)
        s_raw = 0.0
        if k_raw:
            if k_raw in T_raw:          s_raw += 1.0
            if T_raw.startswith(k_raw): s_raw += 0.3
            if T_raw == k_raw:          s_raw += 0.7
        s_en = 0.0
        if k_en:
            if k_en in T_en:            s_en += 1.0
            if T_en.startswith(k_en):   s_en += 0.3
            if T_en == k_en:            s_en += 0.7
        s += max(s_raw, s_en)
    return s

# ========= 5) 検索エンドポイント（POST /search） =========
@app.post("/search", response_model=SearchRes)
def search(req: SearchReq):
    if not rows or TITLE_IDX is None:
        return SearchRes(
            total=0,
            used_query=req.query,
            rewrite_status="no_data",
            hits=[],
            note="CSV未読 or タイトル列が見つかりません",
        )

    # クエリ正規化（GPT）※フロントでハイライトに used_query を使える
    if req.use_gpt_rewrite:
        kws, used_query, rewrite_status = get_keywords(req.query)
    else:
        kws, used_query, rewrite_status = ([req.query], req.query, "rewrite_skipped")

    scored: list[tuple[float, int]] = []  # (score, row_index)
    for i, r in enumerate(rows):
        title = cell(r, TITLE_IDX)
        if not title:
            continue
        text = row_text_for_match(r, TITLE_IDX, use_extra_fields=True)
        s = score_text(text, kws)
        if s <= 0:
            continue
        scored.append((s, i))

    # 並べ替え
    def year_value(idx: Optional[int], r: list[str]) -> float:
        y = cell(r, idx)
        m = re.search(r"\d{3,4}", y or "")
        return float(m.group()) if m else float("nan")

    if req.sort == "new":
        scored.sort(key=lambda si: (year_value(YEAR_IDX, rows[si[1]]), si[0]), reverse=True)
    elif req.sort == "old":
        scored.sort(key=lambda si: (year_value(YEAR_IDX, rows[si[1]]), si[0]))
    else:
        scored.sort(key=lambda si: si[0], reverse=True)

    topk = max(1, min(req.top_k, 200))
    hits: List[SearchHit] = []
    for s, idx in scored[:topk]:
        r = rows[idx]
        hits.append(
            SearchHit(
                title=cell(r, TITLE_IDX) or "",
                editor=cell(r, EDITOR_IDX) or "",
                publisher=cell(r, PUBLISHER_IDX) or "",
                year=(cell(r, YEAR_IDX) or None),
                category=cell(r, CATEGORY_IDX) or "",
                shelf=cell(r, SHELF_IDX) or "",
                callno=cell(r, CALLNO_IDX) or "",
                note=cell(r, NOTE_IDX) or "",
                language=cell(r, LANGUAGE_IDX) or "",
                rare=cell(r, RARE_IDX) or "",
                tags=cell(r, TAGS_IDX) or "",
                score=float(s),
            )
        )

    return SearchRes(
        total=len(scored),
        used_query=used_query,
        rewrite_status=rewrite_status,
        hits=hits,
        note=f"kws={kws}; headers={headers}",
    )


# ========= PDF 出力（WeasyPrint） =========
from fastapi import Response
from datetime import datetime

# WeasyPrint は未導入でも動くように try-import
try:
    from weasyprint import HTML, CSS
    _WEASY_OK = True
except Exception:
    _WEASY_OK = False

# 画面に出している項目と同じキーで受け取る
class PdfItem(BaseModel):
    title: str
    editor: Optional[str] = ""
    publisher: Optional[str] = ""
    year: Optional[str] = ""
    category: Optional[str] = ""
    shelf: Optional[str] = ""
    callno: Optional[str] = ""
    note: Optional[str] = ""
    language: Optional[str] = ""   # 新規
    rare: Optional[str] = ""       # 新規
    tags: Optional[str] = ""       # 新規
    score: Optional[float] = None  # あれば表示

class PdfPayload(BaseModel):
    items: List[PdfItem]
    title: str = "SKS 検索結果"
    query: Optional[str] = ""
    page_size: str = "A4"
    margin_mm: int = 14

def _escape(s: str) -> str:
    return (
        str(s or "")
        .replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
        .replace('"','&quot;').replace("'","&#39;")
    )

def render_results_html(payload: PdfPayload) -> str:
    made = datetime.now().strftime("%Y-%m-%d %H:%M")
    head = f"""
<!doctype html><html lang="ja"><head>
<meta charset="utf-8">
<title>{_escape(payload.title)}</title>
<style>
  @page {{ size: {payload.page_size}; margin: {payload.margin_mm}mm; }}
  body {{ font-family: -apple-system,BlinkMacSystemFont,"Hiragino Kaku Gothic ProN","Yu Gothic",Meiryo,sans-serif; }}
  h1 {{ font-size: 18pt; margin: 0 0 8pt; }}
  .meta {{ color:#555; font-size:10pt; margin-bottom:10pt; }}
  .card {{ border:1px solid #ddd; border-radius:8px; padding:10pt 12pt; margin: 0 0 10pt; }}
  .title {{ font-weight:700; font-size:12.5pt; margin-bottom:6pt; }}
  .grid {{ display: grid; grid-template-columns: 70pt 1fr; gap: 2pt 8pt; font-size:10.5pt; }}
  .label {{ color:#6b21a8; font-weight:700; }}
  .tags {{ margin-top:6pt; display:flex; flex-wrap:wrap; gap:10pt; font-size:10pt; }}
  .tag .k {{ color:#6b21a8; font-weight:700; text-decoration: underline; text-underline-offset: 2px; margin-right:3pt; }}
  .hr {{ height:1px; background:#eee; margin:10pt 0; page-break-inside: avoid; }}
</style>
</head><body>
<h1>{_escape(payload.title)}</h1>
<div class="meta">条件: {_escape(payload.query or '')}　/　件数: {len(payload.items)}　/　作成: {made}</div>
"""
    cards = []
    for it in payload.items:
        g = []
        if it.editor:    g.append(f'<div class="label">編集者</div><div>{_escape(it.editor)}</div>')
        g.append(f'<div class="label">発行者</div><div>{_escape(it.publisher)}</div>')
        g.append(f'<div class="label">発行年</div><div>{_escape(it.year)}</div>')
        if it.note:      g.append(f'<div class="label">注記</div><div>{_escape(it.note)}</div>')
        tags = []
        if it.category:  tags.append(f'<span class="tag"><span class="k">分類</span><span>{_escape(it.category)}</span></span>')
        if it.shelf:     tags.append(f'<span class="tag"><span class="k">棚番号・段</span><span>{_escape(it.shelf)}</span></span>')
        if it.language:  tags.append(f'<span class="tag"><span class="k">言語</span><span>{_escape(it.language)}</span></span>')
        if it.rare:      tags.append(f'<span class="tag"><span class="k">貴重書</span><span>{_escape(it.rare)}</span></span>')
        if it.tags:      tags.append(f'<span class="tag"><span class="k">タグ</span><span>{_escape(it.tags)}</span></span>')
        if it.callno:    tags.append(f'<span class="tag"><span class="k">請求</span><span>{_escape(it.callno)}</span></span>')
        if it.score is not None:
            tags.append(f'<span class="tag"><span class="k">score</span><span>{it.score:.2f}</span></span>')

        html = f"""
<div class="card">
  <div class="title">{_escape(it.title)}</div>
  <div class="grid">{''.join(g)}</div>
  <div class="tags">{''.join(tags)}</div>
</div>
"""
        cards.append(html)
    foot = "</body></html>"
    return head + "\n".join(cards) + foot

@app.post("/export/pdf_from_items")
def export_pdf_from_items(payload: PdfPayload):
    if not _WEASY_OK:
        # 依存が無い場合は HTML を返す（フロントで印刷保存も可能）
        html = render_results_html(payload)
        return Response(content=html, media_type="text/html; charset=utf-8")

    html = render_results_html(payload)
    css = CSS(string=f"@page {{ size: {payload.page_size}; margin: {payload.margin_mm}mm; }}")
    pdf_bytes = HTML(string=html, base_url=str(BASE_DIR)).write_pdf(stylesheets=[css])
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": 'attachment; filename="sks_results.pdf"'}
    )

# サーバ側で検索→PDF までやる版（POST /search と同じ scoring を利用）
class PdfQueryReq(BaseModel):
    query: str = ""
    top_k: int = 50
    sort: Optional[str] = None   # "new" | "old" | None
    use_gpt_rewrite: bool = True
    page_size: str = "A4"
    margin_mm: int = 14
    title: str = "SKS 検索結果"

@app.post("/export/pdf_from_query")
def export_pdf_from_query(req: PdfQueryReq):
    # まず通常検索（既存の search ロジックを再利用）
    sr = search(SearchReq(query=req.query, top_k=req.top_k, sort=req.sort, use_gpt_rewrite=req.use_gpt_rewrite))
    payload = PdfPayload(
        items=[PdfItem(**h.dict()) for h in sr.hits],
        title=req.title,
        query=sr.used_query,
        page_size=req.page_size,
        margin_mm=req.margin_mm,
    )
    return export_pdf_from_items(payload)  # そのまま PDF 生成へ




# ========= 6) ローカル起動用 =========
if __name__ == "__main__":
    import uvicorn
    uvicorn.run("server:app", host="0.0.0.0", port=8787, reload=True)
