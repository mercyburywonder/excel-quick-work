"""文档理解：PDF / Word / PPTX / Markdown 文本提取、摘要与问答。

本地优先：无 AI key 时使用可解释的检索式摘要与问答；配置 OpenAI 兼容接口后自动增强。
"""
from __future__ import annotations

import json
import os
import re
import uuid
from collections import Counter
from datetime import datetime
from pathlib import Path

from .store import WORKSPACE

DOCS_DIR = WORKSPACE / "docs"
DOC_FILES_DIR = DOCS_DIR / "files"
DOCS_DIR.mkdir(parents=True, exist_ok=True)
DOC_FILES_DIR.mkdir(parents=True, exist_ok=True)

DOC_EXTS = {".pdf", ".docx", ".pptx", ".md"}

_STOP = set(
    "的 了 和 与 及 或 是 在 对 为 以 于 中 上 下 不 也 都 而 被 将 把 从 到 有 无 这 那 个 我们 你们 他们 "
    "the a an and or of to in on for with is are was were be been this that these those as by at from".split()
)


def _decode(raw: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk", "utf-16"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="ignore")


def _clean(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def _keywords(text: str, limit: int = 12) -> list[str]:
    tokens = re.findall(r"[A-Za-z][A-Za-z0-9_\-]{2,}|[\u4e00-\u9fff]{2,6}", text)
    counts = Counter(t for t in tokens if t.lower() not in _STOP and len(t) >= 2)
    return [w for w, _ in counts.most_common(limit)]


def _sentences(text: str) -> list[str]:
    parts = re.split(r"(?<=[。！？!?；;])\s*|\n+", text)
    out = []
    for p in parts:
        p = p.strip()
        if 8 <= len(p) <= 500:
            out.append(p)
    return out


def _summary(text: str, max_chars: int = 700) -> str:
    if not text:
        return ""
    sents = _sentences(text)
    seen = set()
    picked = []
    length = 0
    for s in sents:
        key = s[:40]
        if key in seen:
            continue
        seen.add(key)
        picked.append(s)
        length += len(s)
        if length >= max_chars or len(picked) >= 6:
            break
    return " ".join(picked)[:max_chars]


def _doc_id() -> str:
    return "doc_" + uuid.uuid4().hex[:10]


def _extract_pdf(path: Path) -> dict:
    pages = []
    try:
        import fitz  # PyMuPDF

        with fitz.open(path) as pdf:
            for page in pdf:
                pages.append(page.get_text("text") or "")
            page_count = len(pdf)
    except Exception:
        try:
            from pypdf import PdfReader

            reader = PdfReader(str(path))
            pages = [(p.extract_text() or "") for p in reader.pages]
            page_count = len(pages)
        except Exception:
            pages = []
            page_count = 0

    tables: list[list[list[str]]] = []
    try:
        import pdfplumber

        with pdfplumber.open(path) as pdf:
            page_count = page_count or len(pdf.pages)
            for page in pdf.pages[:12]:
                for tbl in (page.extract_tables() or [])[:3]:
                    rows = [[("" if c is None else str(c)) for c in row] for row in tbl[:50]]
                    if rows:
                        tables.append(rows)
    except Exception:
        pass
    return {"pages": pages, "page_count": page_count or len(pages), "tables": tables}


def _extract_docx(path: Path) -> dict:
    import docx

    doc = docx.Document(str(path))
    lines = []
    for p in doc.paragraphs:
        txt = (p.text or "").strip()
        if txt:
            style = (p.style.name or "").lower() if p.style is not None else ""
            if "heading" in style:
                lines.append("\n## " + txt)
            else:
                lines.append(txt)
    tables = []
    for tbl in doc.tables:
        rows = []
        for row in tbl.rows[:50]:
            rows.append([c.text.strip() for c in row.cells])
        if rows:
            tables.append(rows)
            lines.append("\n[表格]\n" + "\n".join(" | ".join(r) for r in rows))
    text = _clean("\n".join(lines))
    return {"pages": [text], "page_count": max(1, len(text) // 1800 + 1), "tables": tables}


def _extract_pptx(path: Path) -> dict:
    from pptx import Presentation

    prs = Presentation(str(path))
    pages = []
    for slide in prs.slides:
        chunks = []
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text:
                chunks.append(shape.text)
        pages.append("\n".join(chunks))
    return {"pages": pages, "page_count": len(pages), "tables": []}


def _extract_markdown(path: Path) -> dict:
    text = _clean(_decode(path.read_bytes()))
    return {"pages": [text], "page_count": max(1, len(text) // 1800 + 1), "tables": []}


def extract_document(path: str | Path, name: str | None = None,
                     doc_id: str | None = None, relpath: str = "") -> dict:
    """提取文档并返回可持久化的完整记录。"""
    p = Path(path)
    ext = p.suffix.lower()
    if ext == ".pdf":
        data = _extract_pdf(p)
    elif ext == ".docx":
        data = _extract_docx(p)
    elif ext == ".pptx":
        data = _extract_pptx(p)
    elif ext in (".md", ".txt"):
        data = _extract_markdown(p)
    else:
        raise ValueError(f"不支持的文档格式：{ext}")

    pages = [_clean(x) for x in data.get("pages", [])]
    text = _clean("\n\n".join(x for x in pages if x))
    if not text:
        raise ValueError("文档中没有可提取的文字（可能是扫描件）")
    tables = data.get("tables", [])
    return {
        "id": doc_id or _doc_id(),
        "name": name or p.name,
        "relpath": relpath,
        "ext": ext,
        "pages": int(data.get("page_count") or len(pages) or 1),
        "chars": len(text),
        "text": text,
        "pages_text": pages,
        "preview": text[:4000],
        "summary": _summary(text),
        "keywords": _keywords(text),
        "tables": tables[:12],
        "table_count": len(tables),
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "source_file": p.name,
    }


def save_document(raw: bytes, filename: str, relpath: str = "", doc_id: str | None = None) -> dict:
    ext = Path(filename).suffix.lower()
    if ext not in DOC_EXTS:
        raise ValueError(f"暂不支持 {ext}，请使用 PDF / DOCX / PPTX / MD")
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    DOC_FILES_DIR.mkdir(parents=True, exist_ok=True)
    did = doc_id or _doc_id()
    safe = re.sub(r"[^\w.\-\u4e00-\u9fff]+", "_", Path(filename).stem)[:80] or "document"
    path = DOC_FILES_DIR / f"{did}_{safe}{ext}"
    path.write_bytes(raw)
    record = extract_document(path, name=filename, doc_id=did, relpath=relpath)
    (DOCS_DIR / f"{did}.json").write_text(
        json.dumps(record, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return _public(record)


def save_document_file(path: str | Path, relpath: str = "") -> dict:
    p = Path(path)
    return save_document(p.read_bytes(), p.name, relpath=relpath)


def _public(doc: dict, with_text: bool = False) -> dict:
    out = {k: v for k, v in doc.items() if k not in ("text", "pages_text")}
    if with_text:
        out["text"] = doc.get("text", "")
        out["pages_text"] = doc.get("pages_text", [])
    return out


def list_documents() -> list[dict]:
    docs = []
    for p in sorted(DOCS_DIR.glob("doc_*.json"), key=lambda x: x.stat().st_mtime, reverse=True):
        try:
            docs.append(_public(json.loads(p.read_text(encoding="utf-8"))))
        except Exception:
            continue
    return docs


def load_document(doc_id: str) -> dict | None:
    if not doc_id:
        return None
    p = DOCS_DIR / f"{Path(doc_id).stem}.json"
    if not p.exists():
        return None
    return json.loads(p.read_text(encoding="utf-8"))


def delete_document(doc_id: str) -> bool:
    p = DOCS_DIR / f"{Path(doc_id).stem}.json"
    if not p.exists():
        return False
    try:
        rec = json.loads(p.read_text(encoding="utf-8"))
        src = DOC_FILES_DIR / Path(rec.get("source_file", "")).name
        if src.exists():
            src.unlink()
    except Exception:
        pass
    p.unlink()
    return True


# ---------------------------------------------------------------- AI（可选）
def ai_status() -> dict:
    key = os.environ.get("AI_API_KEY") or os.environ.get("OPENAI_API_KEY") or ""
    base = os.environ.get("AI_BASE_URL") or os.environ.get("OPENAI_BASE_URL") or "https://api.openai.com/v1"
    model = os.environ.get("AI_MODEL") or os.environ.get("OPENAI_MODEL") or "gpt-4o-mini"
    return {
        "configured": bool(key),
        "provider": "OpenAI 兼容",
        "base_url": base.rstrip("/"),
        "model": model,
        "mode": "ai" if key else "local",
    }


def _ai_ask(question: str, context: str, status: dict) -> str:
    import requests

    key = os.environ.get("AI_API_KEY") or os.environ.get("OPENAI_API_KEY")
    if not key:
        raise RuntimeError("未配置 AI_API_KEY")
    prompt = (
        "你是一个严谨的文档分析助手。请只依据下面文档内容回答，"
        "如果文档没有答案就明确说“文档中未找到”，不要编造。\n\n"
        f"【文档】\n{context[:16000]}\n\n【问题】\n{question}"
    )
    resp = requests.post(
        status["base_url"] + "/chat/completions",
        headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
        json={
            "model": status["model"],
            "messages": [{"role": "user", "content": prompt}],
            "temperature": 0.2,
            "max_tokens": 900,
        },
        timeout=60,
    )
    resp.raise_for_status()
    data = resp.json()
    return (data.get("choices") or [{}])[0].get("message", {}).get("content", "").strip()


def _local_answer(doc: dict, question: str) -> dict:
    text = doc.get("text", "")
    sents = _sentences(text)
    q = (question or "").strip()
    if not q or q in ("总结", "摘要", "概括", "这份文档讲了什么"):
        picked = _sentences(doc.get("summary") or text)[:5]
        answer = "文档摘要：\n" + "\n".join(f"• {s}" for s in picked)
        return {"answer": answer, "sources": [{"page": 1, "text": s} for s in picked], "mode": "local"}

    terms = set(_keywords(q, 10))
    terms.update(t for t in re.findall(r"[\u4e00-\u9fff]{2,4}", q))
    terms.update(t.lower() for t in re.findall(r"[A-Za-z][A-Za-z0-9_\-]{2,}", q))
    scored = []
    for i, s in enumerate(sents):
        low = s.lower()
        score = sum(1 for t in terms if t and t in low)
        if score:
            scored.append((score, i, s))
    scored.sort(key=lambda x: (-x[0], x[1]))
    picked = scored[:4]
    if not picked:
        picked = [(0, i, s) for i, s in enumerate(sents[:3])]
    answer = "本地检索摘要（未接入 AI）：\n" + "\n".join(f"• {s}" for _, _, s in picked)
    pages_text = doc.get("pages_text") or [text]
    sources = []
    for _, _, s in picked:
        page = 1
        for pi, ptxt in enumerate(pages_text, 1):
            if s[:30] and s[:30] in ptxt:
                page = pi
                break
        sources.append({"page": page, "text": s})
    return {"answer": answer, "sources": sources, "mode": "local"}


def ask_document(doc: dict, question: str) -> dict:
    status = ai_status()
    if status["configured"]:
        try:
            answer = _ai_ask(question, doc.get("text", ""), status)
            return {"answer": answer, "sources": [], "mode": "ai", "model": status["model"]}
        except Exception as exc:
            local = _local_answer(doc, question)
            local["notice"] = f"AI 调用失败，已回退本地检索：{type(exc).__name__}"
            return local
    local = _local_answer(doc, question)
    local["notice"] = "未配置 AI_API_KEY，当前使用本地检索摘要；配置后可获得生成式回答。"
    return local
