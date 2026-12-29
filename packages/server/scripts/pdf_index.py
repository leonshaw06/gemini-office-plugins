import hashlib
import json
import math
import os
import re
from collections import Counter
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF

from pdf_common import (
    finalize_atomic_replace,
    norm_path_key,
    open_pdf_or_raise,
    page_text_reading_order,
    save_doc_atomic,
)

CHUNK_TARGET_MIN = 600
CHUNK_TARGET_MAX = 900
BM25_K1 = 1.5
BM25_B = 0.75
MAX_OCR_PAGES_PER_CALL = 20
MAX_OCR_EDGE_PX = 9000
MAX_OCR_PAGE_TEXT = 3000
MAX_QUERY_SNIPPET = 700
MAX_EMPTY_PAGES_LIST = 50


def default_index_dir() -> str:
    override = str(os.environ.get("GEMINI_OFFICE_PDF_INDEX_DIR") or "").strip()
    if override:
        return os.path.abspath(override)
    return os.path.join(os.path.expanduser("~"), ".gemini-office", "pdf-index")


def _resolve_index_dir(req: Dict[str, Any]) -> str:
    raw = str(req.get("indexDir") or "").strip()
    if raw:
        return os.path.abspath(raw)
    return default_index_dir()


def _path_hash(file_path: str) -> str:
    return hashlib.sha1(norm_path_key(file_path).encode("utf-8")).hexdigest()[:24]


def _compute_index_key(file_path: str, index_dir: str = "") -> str:
    st = os.stat(file_path)
    ocr_sig = ""
    if index_dir:
        ocr_p = _ocr_store_path(index_dir, file_path)
        if os.path.isfile(ocr_p):
            try:
                ost = os.stat(ocr_p)
                ocr_sig = f"|ocr:{ost.st_size}:{ost.st_mtime_ns}"
            except Exception:
                ocr_sig = ""
    raw = f"{norm_path_key(file_path)}|{st.st_size}|{st.st_mtime_ns}{ocr_sig}"
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:24]


def _page_signature(page: fitz.Page) -> str:
    w = int(round(float(page.rect.width)))
    h = int(round(float(page.rect.height)))
    try:
        n_img = len(page.get_images(full=False) or [])
    except Exception:
        n_img = 0
    return f"{w}x{h}:{n_img}"


def _ocr_store_path(index_dir: str, file_path: str) -> str:
    return os.path.join(index_dir, "ocr", f"{_path_hash(file_path)}.json")


def _load_ocr_store(index_dir: str, file_path: str) -> Dict[str, Any]:
    p = _ocr_store_path(index_dir, file_path)
    if not os.path.isfile(p):
        return {}
    try:
        with open(p, "r", encoding="utf-8") as fh:
            data = json.load(fh)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_ocr_store(index_dir: str, file_path: str, data: Dict[str, Any]) -> None:
    p = _ocr_store_path(index_dir, file_path)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    tmp = p + f".tmp_{os.getpid()}"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False)
    os.replace(tmp, p)


def get_cached_ocr_text(file_path: str, page_num1: int, page: fitz.Page, index_dir: str = "") -> Optional[str]:
    idx_dir = os.path.abspath(index_dir) if index_dir else default_index_dir()
    store = _load_ocr_store(idx_dir, file_path)
    entry = store.get(str(page_num1))
    if not isinstance(entry, dict):
        return None
    if entry.get("pageSig") != _page_signature(page):
        return None
    txt = str(entry.get("text") or "").strip()
    return txt or None


def tokenize_for_bm25(text: str) -> List[str]:
    low = (text or "").lower()
    tokens: List[str] = []
    tokens.extend(re.findall(r"[a-z0-9]+", low))
    for run in re.findall(r"[\u4e00-\u9fff\u3400-\u4dbf]+", low):
        if len(run) == 1:
            tokens.append(run)
        else:
            for i in range(len(run) - 1):
                tokens.append(run[i : i + 2])
    return tokens


def _split_long_paragraph(para: str, max_len: int = CHUNK_TARGET_MAX) -> List[str]:
    if len(para) <= max_len:
        return [para]
    parts: List[str] = []
    start = 0
    while start < len(para):
        end = min(len(para), start + max_len)
        if end < len(para):
            # Prefer breaking on sentence boundary or newline near end
            window = para[start + max(100, max_len // 2) : end]
            m = None
            for match in re.finditer(r"[。！？；.!?\n]", window):
                m = match
            if m is not None:
                end = start + max(100, max_len // 2) + m.end()
        seg = para[start:end].strip()
        if seg:
            parts.append(seg)
        start = end
    return parts


def _chunk_page_text(page_num1: int, text: str) -> List[Dict[str, Any]]:
    raw = (text or "").strip()
    if not raw:
        return []
    paras = [p.strip() for p in re.split(r"\n{2,}", raw) if p.strip()]
    expanded: List[str] = []
    for p in paras:
        expanded.extend(_split_long_paragraph(p, CHUNK_TARGET_MAX))

    chunks: List[Dict[str, Any]] = []
    buf: List[str] = []
    buf_len = 0
    for p in expanded:
        add_len = len(p) + (2 if buf else 0)
        if buf and buf_len + add_len > CHUNK_TARGET_MAX:
            chunks.append({"page": page_num1, "text": "\n\n".join(buf)})
            buf = [p]
            buf_len = len(p)
        else:
            buf.append(p)
            buf_len += add_len
            if buf_len >= CHUNK_TARGET_MIN:
                chunks.append({"page": page_num1, "text": "\n\n".join(buf)})
                buf = []
                buf_len = 0
    if buf:
        chunks.append({"page": page_num1, "text": "\n\n".join(buf)})
    return chunks


def _index_json_path(index_dir: str, file_path: str, index_key: str) -> str:
    return os.path.join(index_dir, "indexes", f"{_path_hash(file_path)}_{index_key}.json")


def _cleanup_stale_indexes(index_dir: str, path_hash: str, keep_filename: str) -> None:
    idx_dir = os.path.join(index_dir, "indexes")
    prefix = f"{path_hash}_"
    try:
        for name in os.listdir(idx_dir):
            if name.startswith(prefix) and name.endswith(".json") and name != keep_filename:
                try:
                    os.unlink(os.path.join(idx_dir, name))
                except Exception:
                    pass
    except Exception:
        pass


def _load_or_build_index(file_path: str, index_dir: str, force: bool = False) -> Tuple[Dict[str, Any], bool]:
    path_hash = _path_hash(file_path)
    index_key = _compute_index_key(file_path, index_dir)
    idx_path = _index_json_path(index_dir, file_path, index_key)
    if not force and os.path.isfile(idx_path):
        try:
            with open(idx_path, "r", encoding="utf-8") as fh:
                cached_data = json.load(fh)
            if isinstance(cached_data, dict) and cached_data.get("indexKey") == index_key:
                cached_data.setdefault("pathHash", path_hash)
                return cached_data, True
        except Exception:
            pass

    doc = open_pdf_or_raise(file_path)
    ocr_store = _load_ocr_store(index_dir, file_path)
    pages_data: List[Dict[str, Any]] = []
    chunks: List[Dict[str, Any]] = []
    pages_without_text: List[int] = []
    pages_with_text = 0
    df_counter: Counter = Counter()

    try:
        page_count = len(doc)
        for pno in range(page_count):
            pno1 = pno + 1
            page = doc[pno]
            text = page_text_reading_order(page)
            source = "text"
            if not text:
                ocr_entry = ocr_store.get(str(pno1))
                if isinstance(ocr_entry, dict) and ocr_entry.get("pageSig") == _page_signature(page):
                    ocr_txt = str(ocr_entry.get("text") or "").strip()
                    if ocr_txt:
                        text = ocr_txt
                        source = "ocr"
            if text:
                pages_with_text += 1
            else:
                pages_without_text.append(pno1)
            pages_data.append({"page": pno1, "text": text, "source": source})

            for ch in _chunk_page_text(pno1, text):
                toks = tokenize_for_bm25(ch["text"])
                tf = Counter(toks)
                for term in tf.keys():
                    df_counter[term] += 1
                chunks.append({
                    "page": ch["page"],
                    "text": ch["text"],
                    "len": len(toks),
                    "tf": dict(tf),
                })
    finally:
        doc.close()

    avg_len = (sum(c["len"] for c in chunks) / float(len(chunks))) if chunks else 1.0
    data: Dict[str, Any] = {
        "indexKey": index_key,
        "pathHash": path_hash,
        "filePath": os.path.abspath(file_path),
        "pageCount": page_count,
        "pagesWithText": pages_with_text,
        "pagesWithoutText": pages_without_text,
        "chunkCount": len(chunks),
        "avgLen": avg_len,
        "df": dict(df_counter),
        "pages": pages_data,
        "chunks": chunks,
    }
    os.makedirs(os.path.dirname(idx_path), exist_ok=True)
    tmp = idx_path + f".tmp_{os.getpid()}"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False)
    os.replace(tmp, idx_path)
    _cleanup_stale_indexes(index_dir, path_hash, os.path.basename(idx_path))
    return data, False


def cmd_build_index(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    index_dir = _resolve_index_dir(req)
    force = bool(req.get("force", False))
    data, cached = _load_or_build_index(file_path, index_dir, force=force)
    return {
        "ok": True,
        "indexKey": data["indexKey"],
        "cached": cached,
        "pageCount": data["pageCount"],
        "pagesWithText": data["pagesWithText"],
        "pagesWithoutText": list(data["pagesWithoutText"])[:MAX_EMPTY_PAGES_LIST],
        "chunkCount": data["chunkCount"],
    }


def cmd_query_index(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    query = str(req.get("query") or "").strip()
    if not query:
        return {"ok": False, "error": "query 不能为空"}
    index_dir = _resolve_index_dir(req)
    top_k = max(1, min(20, int(req.get("topK") or 8)))
    start_page = req.get("startPage")
    end_page = req.get("endPage")
    sp = int(start_page) if start_page is not None else 1
    ep = int(end_page) if end_page is not None else 10**9

    data, cached = _load_or_build_index(file_path, index_dir, force=False)
    q_tokens = tokenize_for_bm25(query)
    if not q_tokens:
        return {
            "ok": True,
            "query": query,
            "indexKey": data["indexKey"],
            "cached": cached,
            "matches": [],
            "pagesWithoutText": list(data["pagesWithoutText"])[:MAX_EMPTY_PAGES_LIST],
        }

    chunks: List[Dict[str, Any]] = data.get("chunks") or []
    n_docs = max(1, len(chunks))
    avg_len = max(1.0, float(data.get("avgLen") or 1.0))
    df_map: Dict[str, int] = data.get("df") or {}
    q_counts = Counter(q_tokens)

    scored: List[Tuple[float, Dict[str, Any]]] = []
    for ch in chunks:
        pg = int(ch.get("page") or 1)
        if pg < sp or pg > ep:
            continue
        tf_map: Dict[str, int] = ch.get("tf") or {}
        doc_len = float(ch.get("len") or 0)
        score = 0.0
        for term, _qtf in q_counts.items():
            tf = float(tf_map.get(term) or 0)
            if tf <= 0:
                continue
            df = float(df_map.get(term) or 0)
            idf = math.log(1.0 + (n_docs - df + 0.5) / (df + 0.5))
            denom = tf + BM25_K1 * (1.0 - BM25_B + BM25_B * (doc_len / avg_len))
            score += idf * (tf * (BM25_K1 + 1.0)) / max(1e-9, denom)
        if score > 0:
            scored.append((score, ch))

    scored.sort(key=lambda pair: (-pair[0], int(pair[1]["page"])))
    matches = [
        {
            "page": int(ch["page"]),
            "score": round(float(score), 4),
            "text": str(ch["text"])[:MAX_QUERY_SNIPPET],
        }
        for score, ch in scored[:top_k]
    ]
    return {
        "ok": True,
        "query": query,
        "indexKey": data["indexKey"],
        "cached": cached,
        "totalChunks": len(chunks),
        "matches": matches,
        "pagesWithoutText": list(data["pagesWithoutText"])[:MAX_EMPTY_PAGES_LIST],
    }


def cmd_index_pages_text(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    index_dir = _resolve_index_dir(req)
    data, cached = _load_or_build_index(file_path, index_dir, force=False)
    total = int(data.get("pageCount") or 0)
    sp = max(1, min(total, int(req.get("startPage") or 1))) if total > 0 else 1
    ep = max(sp, min(total, int(req.get("endPage") or total))) if total > 0 else 1
    pages_out = [
        p
        for p in (data.get("pages") or [])
        if sp <= int(p.get("page") or 0) <= ep
    ]
    return {
        "ok": True,
        "indexKey": data["indexKey"],
        "pathHash": data.get("pathHash") or _path_hash(file_path),
        "cached": cached,
        "pageCount": total,
        "startPage": sp,
        "endPage": ep,
        "pages": pages_out,
        "pagesWithoutText": list(data["pagesWithoutText"])[:MAX_EMPTY_PAGES_LIST],
    }


def cmd_ocr_render(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    out_dir = str(req.get("outDir") or "").strip()
    if not out_dir:
        return {"ok": False, "error": "缺少 outDir"}
    os.makedirs(out_dir, exist_ok=True)
    dpi = max(72, min(400, int(req.get("dpi") or 220)))
    force = bool(req.get("force", False))
    raw_pages = req.get("pages")

    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        if total == 0:
            return {"ok": True, "pageCount": 0, "rendered": [], "skippedPages": []}
        target_pages: List[int] = []
        if raw_pages is not None:
            if not isinstance(raw_pages, list) or len(raw_pages) == 0:
                return {"ok": False, "error": "pages 必须是非空正整数页码数组"}
            bad = [p for p in raw_pages if not (isinstance(p, int) and not isinstance(p, bool)) or p < 1 or p > total]
            if bad:
                return {"ok": False, "error": f"pages 包含无效或越界页码：{bad}（文档共 {total} 页）"}
            seen = set()
            for pn in raw_pages:
                if pn not in seen:
                    seen.add(pn)
                    target_pages.append(int(pn))
                    if len(target_pages) >= MAX_OCR_PAGES_PER_CALL:
                        break
        else:
            for pno in range(total):
                if not (doc[pno].get_text("text") or "").strip():
                    target_pages.append(pno + 1)
                    if len(target_pages) >= MAX_OCR_PAGES_PER_CALL:
                        break

        rendered: List[Dict[str, Any]] = []
        skipped_pages: List[int] = []
        for pno1 in target_pages:
            page = doc[pno1 - 1]
            if not force and (page.get_text("text") or "").strip():
                skipped_pages.append(pno1)
                continue
            zoom = dpi / 72.0
            rect = page.rect
            max_edge = max(float(rect.width), float(rect.height)) * zoom
            if max_edge > MAX_OCR_EDGE_PX:
                zoom *= MAX_OCR_EDGE_PX / max_edge
            mat = fitz.Matrix(zoom, zoom)
            pix = page.get_pixmap(matrix=mat, alpha=False)
            out_file = os.path.join(out_dir, f"page_{pno1}.png")
            pix.save(out_file)
            rendered.append({
                "page": pno1,
                "file": out_file,
                "zoom": round(zoom, 6),
                "rotation": int(page.rotation or 0),
                "widthPx": pix.width,
                "heightPx": pix.height,
            })
        return {
            "ok": True,
            "pageCount": total,
            "rendered": rendered,
            "skippedPages": skipped_pages,
        }
    finally:
        doc.close()


def cmd_ocr_apply(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    index_dir = _resolve_index_dir(req)
    results = req.get("results") or []
    write_text_layer = bool(req.get("writeTextLayer", False))
    if not isinstance(results, list):
        return {"ok": False, "error": "results 必须是数组"}

    doc = open_pdf_or_raise(file_path)
    store = _load_ocr_store(index_dir, file_path)
    warnings: List[str] = []
    pages_out: List[Dict[str, Any]] = []
    wrote_any = False

    try:
        cjk_font: Optional[fitz.Font] = None
        if write_text_layer:
            try:
                cjk_font = fitz.Font("cjk")
            except Exception as exc:
                warnings.append(f"无法加载内置 CJK 字体，已跳过隐藏文字层写入：{exc}")
                write_text_layer = False

        for item in results:
            if not isinstance(item, dict):
                continue
            pno1 = int(item.get("page") or 0)
            if pno1 < 1 or pno1 > len(doc):
                continue
            zoom = float(item.get("zoom") or 1.0)
            if zoom <= 0:
                zoom = 1.0
            lines = item.get("lines") or []
            page = doc[pno1 - 1]
            derot = page.derotation_matrix
            rot = int(page.rotation or 0)

            converted_lines: List[Dict[str, Any]] = []
            text_parts: List[str] = []
            for ln in lines:
                if not isinstance(ln, dict):
                    continue
                txt = str(ln.get("text") or "").strip()
                if not txt:
                    continue
                lx = float(ln.get("x") or 0.0) / zoom
                ly = float(ln.get("y") or 0.0) / zoom
                lw = float(ln.get("w") or 0.0) / zoom
                lh = float(ln.get("h") or 0.0) / zoom
                disp_rect = fitz.Rect(lx, ly, lx + lw, ly + lh)
                unrot_rect = disp_rect * derot
                converted_lines.append({
                    "text": txt,
                    "x": round(float(unrot_rect.x0), 2),
                    "y": round(float(unrot_rect.y0), 2),
                    "w": round(float(unrot_rect.width), 2),
                    "h": round(float(unrot_rect.height), 2),
                })
                text_parts.append(txt)

            full_text = "\n".join(text_parts).strip()
            store[str(pno1)] = {
                "pageSig": _page_signature(page),
                "text": full_text,
                "lines": converted_lines,
            }

            page_wrote = False
            if write_text_layer and cjk_font is not None and converted_lines:
                if rot != 0:
                    warnings.append(f"第 {pno1} 页已旋转 ({rot}°)，已缓存 OCR 文本但跳过不可见文字层写入。")
                else:
                    for cl in converted_lines:
                        lw = float(cl["w"])
                        lh = float(cl["h"])
                        if lw <= 0.5 or lh <= 0.5:
                            continue
                        txt = cl["text"]
                        fs = max(4.0, lh * 0.85)
                        baseline = fitz.Point(float(cl["x"]), float(cl["y"]) + lh * 0.8)
                        try:
                            tl = cjk_font.text_length(txt, fontsize=fs)
                            sx = (lw / tl) if tl > 0.1 else 1.0
                            sx = max(0.2, min(5.0, sx))
                            tw = fitz.TextWriter(page.rect)
                            tw.append(baseline, txt, font=cjk_font, fontsize=fs)
                            tw.write_text(
                                page,
                                render_mode=3,
                                morph=(baseline, fitz.Matrix(sx, 1.0)),
                            )
                            page_wrote = True
                            wrote_any = True
                        except Exception as exc:
                            warnings.append(f"第 {pno1} 页部分 OCR 行写入失败：{exc}")

            pages_out.append({
                "page": pno1,
                "text": full_text[:MAX_OCR_PAGE_TEXT],
                "lineCount": len(converted_lines),
                "textLayerWritten": page_wrote,
            })

        if wrote_any:
            try:
                doc.subset_fonts()
            except Exception:
                pass
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            # Re-open briefly to refresh pageSig? Signature is dimensions+image count, unchanged!
        else:
            doc.close()

        _save_ocr_store(index_dir, file_path, store)
        # Invalidate any previously cached BM25 index JSON so subsequent query/summarize picks up new OCR text
        _cleanup_stale_indexes(index_dir, _path_hash(file_path), "")
        return {
            "ok": True,
            "pages": pages_out,
            "textLayerWritten": wrote_any,
            "warnings": warnings,
        }
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise
