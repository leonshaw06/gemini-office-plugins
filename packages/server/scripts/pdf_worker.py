import base64
import html as html_lib
import io
import json
import os
import re
import statistics
import sys
import time
import unicodedata
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF

try:
    from PIL import Image
    HAS_PIL = True
except Exception:
    HAS_PIL = False

WINDOWS_FONTS_DIR = r"C:\Windows\Fonts"

FONT_CANDIDATES = {
    "cjk_sans": ["msyh.ttc", "simhei.ttf", "simsun.ttc"],
    "cjk_sans_bold": ["msyhbd.ttc", "simhei.ttf", "msyh.ttc"],
    "cjk_serif": ["simsun.ttc", "msyh.ttc", "simhei.ttf"],
    "cjk_serif_bold": ["simhei.ttf", "msyhbd.ttc", "simsun.ttc"],
    "latin_sans": ["arial.ttf", "calibri.ttf", "msyh.ttc"],
    "latin_sans_bold": ["arialbd.ttf", "calibrib.ttf", "msyhbd.ttc"],
    "latin_sans_italic": ["ariali.ttf", "calibrii.ttf", "arial.ttf"],
    "latin_sans_bolditalic": ["arialbi.ttf", "calibriz.ttf", "arialbd.ttf"],
    "latin_serif": ["times.ttf", "simsun.ttc"],
    "latin_serif_bold": ["timesbd.ttf", "times.ttf"],
    "latin_serif_italic": ["timesi.ttf", "times.ttf"],
    "latin_serif_bolditalic": ["timesbi.ttf", "timesbd.ttf"],
    "mono": ["cour.ttf", "consola.ttf", "arial.ttf"],
    "mono_bold": ["courbd.ttf", "consolab.ttf", "cour.ttf"],
}

FONT_STYLE_MAP = {
    "cjk_sans": "msyh.ttc",
    "msyh": "msyh.ttc",
    "simsun": "simsun.ttc",
    "simhei": "simhei.ttf",
    "arial": "arial.ttf",
    "times": "times.ttf",
    "calibri": "calibri.ttf",
}


def has_cjk(text: str) -> bool:
    for ch in text:
        code = ord(ch)
        if (
            0x4E00 <= code <= 0x9FFF
            or 0x3400 <= code <= 0x4DBF
            or 0x3000 <= code <= 0x303F
            or 0xFF00 <= code <= 0xFFEF
            or 0x20000 <= code <= 0x2A6DF
        ):
            return True
    return False


def list_available_fonts() -> Dict[str, str]:
    found: Dict[str, str] = {}
    if os.path.isdir(WINDOWS_FONTS_DIR):
        for name in [
            "msyh.ttc",
            "msyhbd.ttc",
            "simsun.ttc",
            "simhei.ttf",
            "arial.ttf",
            "arialbd.ttf",
            "ariali.ttf",
            "arialbi.ttf",
            "times.ttf",
            "timesbd.ttf",
            "timesi.ttf",
            "timesbi.ttf",
            "calibri.ttf",
            "calibrib.ttf",
            "cour.ttf",
            "courbd.ttf",
        ]:
            full = os.path.join(WINDOWS_FONTS_DIR, name)
            if os.path.isfile(full):
                found[name] = full
    return found


def pick_font_file(
    text: str,
    orig_font_name: str = "",
    orig_flags: int = 0,
    requested_family: str = "",
) -> Tuple[Optional[str], str]:
    """Select the best matching local font file and a stable font alias."""
    avail = list_available_fonts()
    req_low = (requested_family or "").strip().lower()
    if req_low:
        for key, filename in FONT_STYLE_MAP.items():
            if req_low == key or key in req_low:
                if filename in avail:
                    return avail[filename], f"gem_{filename.replace('.', '_')}"
        if req_low in avail:
            return avail[req_low], f"gem_{req_low.replace('.', '_')}"

    is_bold = bool(orig_flags & 16) or bool(re.search(r"bold|black|heavy|demi|semi|\bbd\b", orig_font_name, re.I))
    is_italic = bool(orig_flags & 2) or bool(re.search(r"italic|oblique|\bit\b", orig_font_name, re.I))
    is_mono = bool(orig_flags & 8) or bool(re.search(r"mono|courier|consolas|menlo", orig_font_name, re.I))
    is_serif = bool(orig_flags & 4) or bool(re.search(r"times|serif|song|simsun|mincho|georgia|garamond|cambria|roman", orig_font_name, re.I))

    if has_cjk(text):
        if is_serif:
            bucket = "cjk_serif_bold" if is_bold else "cjk_serif"
        else:
            bucket = "cjk_sans_bold" if is_bold else "cjk_sans"
    elif is_mono:
        bucket = "mono_bold" if is_bold else "mono"
    elif is_serif:
        if is_bold and is_italic:
            bucket = "latin_serif_bolditalic"
        elif is_bold:
            bucket = "latin_serif_bold"
        elif is_italic:
            bucket = "latin_serif_italic"
        else:
            bucket = "latin_serif"
    else:
        if is_bold and is_italic:
            bucket = "latin_sans_bolditalic"
        elif is_bold:
            bucket = "latin_sans_bold"
        elif is_italic:
            bucket = "latin_sans_italic"
        else:
            bucket = "latin_sans"

    for fname in FONT_CANDIDATES.get(bucket, []):
        if fname in avail:
            return avail[fname], f"gem_{fname.replace('.', '_')}"

    for fname in avail:
        return avail[fname], f"gem_{fname.replace('.', '_')}"

    return None, "helv"


def normalize_for_match(s: str) -> str:
    """Normalize text for resilient PDF search across whitespace, hyphens, and fullwidth forms."""
    s = unicodedata.normalize("NFKC", s or "")
    s = s.replace("\u00ad", "")  # soft hyphen
    s = s.replace("\u2010", "-").replace("\u2011", "-").replace("\u2012", "-").replace("\u2013", "-").replace("\u2014", "-")
    s = s.replace("\u2018", "'").replace("\u2019", "'").replace("\u201c", '"').replace("\u201d", '"')
    s = re.sub(r"\s+", "", s)
    return s.lower()


def int_color_to_rgb(color_int: int) -> Tuple[float, float, float]:
    r = ((color_int >> 16) & 0xFF) / 255.0
    g = ((color_int >> 8) & 0xFF) / 255.0
    b = (color_int & 0xFF) / 255.0
    return (round(r, 4), round(g, 4), round(b, 4))


def parse_hex_color(hex_str: str) -> Optional[Tuple[float, float, float]]:
    if not hex_str:
        return None
    s = hex_str.strip().lstrip("#")
    if len(s) == 3:
        s = "".join(ch * 2 for ch in s)
    if len(s) != 6:
        return None
    try:
        return (
            round(int(s[0:2], 16) / 255.0, 4),
            round(int(s[2:4], 16) / 255.0, 4),
            round(int(s[4:6], 16) / 255.0, 4),
        )
    except Exception:
        return None


def rgb_to_hex(rgb: Tuple[float, float, float]) -> str:
    r = max(0, min(255, int(round(rgb[0] * 255))))
    g = max(0, min(255, int(round(rgb[1] * 255))))
    b = max(0, min(255, int(round(rgb[2] * 255))))
    return f"#{r:02x}{g:02x}{b:02x}"


def rect_to_list(r: fitz.Rect) -> List[float]:
    return [round(float(r.x0), 2), round(float(r.y0), 2), round(float(r.x1), 2), round(float(r.y1), 2)]


def quads_to_bounding_rect(quads: List[fitz.Quad]) -> fitz.Rect:
    rect = fitz.Rect()
    for q in quads:
        rect |= q.rect
    return rect


def merge_rects_by_line(rects: List[fitz.Rect], y_tol: float = 3.0) -> List[fitz.Rect]:
    if not rects:
        return []
    sorted_rects = sorted(rects, key=lambda r: (round(r.y0, 1), r.x0))
    lines: List[fitz.Rect] = []
    for r in sorted_rects:
        merged = False
        for i, cur in enumerate(lines):
            cy_cur = (cur.y0 + cur.y1) / 2.0
            cy_r = (r.y0 + r.y1) / 2.0
            if abs(cy_cur - cy_r) <= max(y_tol, min(cur.height, r.height) * 0.45):
                lines[i] = cur | r
                merged = True
                break
        if not merged:
            lines.append(fitz.Rect(r))
    return lines


def find_text_quad_groups_on_page(page: fitz.Page, query: str) -> List[List[fitz.Quad]]:
    """
    Find all occurrence quad groups for `query` on `page`.
    Each element in the returned list represents one occurrence, itself a list of per-line fitz.Quad.
    """
    raw = (query or "").strip()
    if not raw:
        return []

    # Primary: PyMuPDF search_for with quads=True
    try:
        quads = page.search_for(raw, quads=True)
    except Exception:
        quads = []

    if quads:
        # Group consecutive quads that correspond to a single occurrence if multi-line
        line_count = max(1, len([ln for ln in raw.splitlines() if ln.strip()]))
        if line_count == 1:
            # Check if a single phrase wrapped across lines inside search_for
            # Heuristic: build groups where words match normalized query length
            if len(quads) == 1:
                return [[quads[0]]]
            # Try splitting into individual occurrences via word sliding-window first for multi-line safety
            word_groups = find_quad_groups_by_words(page, raw)
            if word_groups:
                return word_groups
            return [[q] for q in quads]
        word_groups = find_quad_groups_by_words(page, raw)
        if word_groups:
            return word_groups
        return [quads]

    # Fallback: normalized sliding window across page words (handles line breaks, soft hyphens, fullwidth spaces)
    return find_quad_groups_by_words(page, raw)


def find_quad_groups_by_words(page: fitz.Page, query: str) -> List[List[fitz.Quad]]:
    norm_q = normalize_for_match(query)
    if not norm_q:
        return []

    words = page.get_text("words") or []
    if not words:
        return []

    # Build character-to-word index stream from raw text chunks
    stream_chars: List[str] = []
    word_spans: List[Tuple[int, int, fitz.Rect]] = []
    for w in words:
        wx0, wy0, wx1, wy1, wtext = w[0], w[1], w[2], w[3], w[4]
        nw = normalize_for_match(wtext)
        if not nw:
            continue
        start = len(stream_chars)
        stream_chars.extend(list(nw))
        end = len(stream_chars)
        word_spans.append((start, end, fitz.Rect(wx0, wy0, wx1, wy1)))

    stream = "".join(stream_chars)
    if not stream or norm_q not in stream:
        return []

    groups: List[List[fitz.Quad]] = []
    pos = 0
    while True:
        idx = stream.find(norm_q, pos)
        if idx < 0:
            break
        match_end = idx + len(norm_q)
        matched_rects: List[fitz.Rect] = []
        for ws, we, wr in word_spans:
            if we <= idx:
                continue
            if ws >= match_end:
                break
            # Compute sub-word horizontal clip if match starts or ends mid-word (important for CJK lines!)
            wlen = max(1, we - ws)
            ov_s = max(0, idx - ws)
            ov_e = min(wlen, match_end - ws)
            if ov_s > 0 or ov_e < wlen:
                frac_s = ov_s / wlen
                frac_e = ov_e / wlen
                nx0 = wr.x0 + wr.width * frac_s
                nx1 = wr.x0 + wr.width * frac_e
                matched_rects.append(fitz.Rect(nx0, wr.y0, nx1, wr.y1))
            else:
                matched_rects.append(wr)

        merged_lines = merge_rects_by_line(matched_lines_rects := matched_rects)
        if merged_lines:
            groups.append([r.quad for r in merged_lines])
        pos = match_end

    return groups


def save_doc_atomic(doc: fitz.Document, target_path: str) -> str:
    """Save PDF to a temp file in the same directory and return the temp file path."""
    target_dir = os.path.dirname(os.path.abspath(target_path))
    os.makedirs(target_dir, exist_ok=True)
    tmp_path = os.path.join(
        target_dir,
        f".gemini_pdf_tmp_{os.getpid()}_{int(time.time() * 1000)}.pdf",
    )
    doc.save(tmp_path, garbage=3, deflate=True)
    return tmp_path


def finalize_atomic_replace(tmp_path: str, target_path: str, max_retries: int = 6) -> None:
    last_err: Optional[Exception] = None
    for attempt in range(max_retries + 1):
        try:
            os.replace(tmp_path, target_path)
            return
        except OSError as exc:
            last_err = exc
            if attempt < max_retries:
                time.sleep(0.12)
                continue
    try:
        if os.path.exists(tmp_path):
            os.unlink(tmp_path)
    except Exception:
        pass
    if last_err:
        raise last_err


def open_pdf_or_raise(file_path: str) -> fitz.Document:
    if not file_path or not os.path.isfile(file_path):
        raise FileNotFoundError(f"找不到 PDF 文件：{file_path}")
    doc = fitz.open(file_path)
    if doc.is_encrypted:
        # Attempt empty password unlock (owner-password restricted PDFs)
        try:
            doc.authenticate("")
        except Exception:
            pass
    if doc.is_encrypted:
        doc.close()
        raise PermissionError("该 PDF 已加密且需要密码，暂无法直接读取或修改")
    return doc


def cmd_probe(_req: Dict[str, Any]) -> Dict[str, Any]:
    avail = list_available_fonts()
    return {
        "ok": True,
        "pymupdfVersion": getattr(fitz, "__version__", None) or getattr(fitz, "VersionBind", "unknown"),
        "pythonVersion": sys.version.split()[0],
        "hasPillow": HAS_PIL,
        "availableFonts": sorted(list(avail.keys())),
    }


def infer_headings_from_doc(doc: fitz.Document, max_pages: int = 20, max_items: int = 40) -> List[Dict[str, Any]]:
    sizes: List[float] = []
    candidates: List[Tuple[int, float, bool, str]] = []
    scan_pages = min(len(doc), max_pages)
    for pno in range(scan_pages):
        page = doc[pno]
        try:
            d = page.get_text("dict")
        except Exception:
            continue
        for b in d.get("blocks", []):
            if b.get("type") != 0:
                continue
            for ln in b.get("lines", []):
                spans = ln.get("spans", [])
                if not spans:
                    continue
                txt = "".join(s.get("text", "") for s in spans).strip()
                if not txt or len(txt) > 90:
                    continue
                max_sz = max(float(s.get("size", 0)) for s in spans)
                is_bold = any(bool(s.get("flags", 0) & 16) for s in spans)
                sizes.append(round(max_sz, 1))
                candidates.append((pno + 1, max_sz, is_bold, txt))
    if not sizes:
        return []
    body_size = statistics.median(sizes)
    headings: List[Dict[str, Any]] = []
    seen = set()
    for pno1, sz, is_bold, txt in candidates:
        if (sz >= body_size + 1.5 or (is_bold and sz >= body_size + 0.5)) and txt not in seen:
            seen.add(txt)
            headings.append({"level": 1 if sz >= body_size + 4 else 2, "title": txt, "page": pno1})
            if len(headings) >= max_items:
                break
    return headings


def cmd_outline(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    doc = open_pdf_or_raise(file_path)
    try:
        toc_raw = doc.get_toc(simple=True) or []
        toc = [{"level": int(lv), "title": str(title), "page": int(pg)} for lv, title, pg in toc_raw[:200]]

        annot_count = 0
        has_text_layer = False
        sample_page_sizes: List[Dict[str, Any]] = []
        for idx in range(len(doc)):
            page = doc[idx]
            if idx < 5:
                sample_page_sizes.append(
                    {
                        "page": idx + 1,
                        "widthPt": round(page.rect.width, 1),
                        "heightPt": round(page.rect.height, 1),
                        "rotation": int(page.rotation or 0),
                    }
                )
            if not has_text_layer and idx < 8:
                if (page.get_text("text") or "").strip():
                    has_text_layer = True
            try:
                for _ in page.annots() or []:
                    annot_count += 1
            except Exception:
                pass

        inferred_headings = toc if toc else infer_headings_from_doc(doc)
        meta = doc.metadata or {}
        return {
            "ok": True,
            "filePath": os.path.abspath(file_path),
            "fileName": os.path.basename(file_path),
            "pageCount": len(doc),
            "isEncrypted": False,
            "hasTextLayer": has_text_layer,
            "annotationCount": annot_count,
            "metadata": {
                "title": meta.get("title") or "",
                "author": meta.get("author") or "",
                "subject": meta.get("subject") or "",
                "creator": meta.get("creator") or "",
            },
            "toc": toc,
            "inferredHeadings": [] if toc else inferred_headings,
            "pageSizes": sample_page_sizes,
        }
    finally:
        doc.close()


def cmd_read_pages(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    start_page = max(1, int(req.get("startPage") or 1))
    end_page = req.get("endPage")
    include_blocks = bool(req.get("includeBlocks", False))
    max_pages = 15

    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        if total == 0:
            return {"ok": True, "pageCount": 0, "pages": []}
        sp = min(start_page, total)
        if end_page is None:
            ep = min(total, sp + 4)
        else:
            ep = min(total, max(sp, int(end_page)))
        if ep - sp + 1 > max_pages:
            ep = sp + max_pages - 1

        pages_out: List[Dict[str, Any]] = []
        for pno1 in range(sp, ep + 1):
            page = doc[pno1 - 1]
            text = (page.get_text("text", sort=True) or "").replace("\u00a0", " ").strip()
            if len(text) > 16000:
                text = text[:16000] + "\n...(本页文本过长已截断)"
            annot_count = 0
            try:
                annot_count = sum(1 for _ in (page.annots() or []))
            except Exception:
                pass
            image_count = 0
            try:
                image_count = len(page.get_images(full=False) or [])
            except Exception:
                pass

            item: Dict[str, Any] = {
                "page": pno1,
                "widthPt": round(page.rect.width, 1),
                "heightPt": round(page.rect.height, 1),
                "rotation": int(page.rotation or 0),
                "charCount": len(text),
                "hasImages": image_count > 0,
                "imageCount": image_count,
                "annotationCount": annot_count,
                "text": text,
            }
            if include_blocks:
                blocks_out: List[Dict[str, Any]] = []
                d = page.get_text("dict")
                for b_idx, b in enumerate(d.get("blocks", [])):
                    if b.get("type") != 0:
                        continue
                    lines_text: List[str] = []
                    sizes: List[float] = []
                    fonts: List[str] = []
                    for ln in b.get("lines", []):
                        spans = ln.get("spans", [])
                        lt = "".join(s.get("text", "") for s in spans)
                        if lt.strip():
                            lines_text.append(lt)
                        for s in spans:
                            if s.get("text", "").strip():
                                sizes.append(float(s.get("size", 0)))
                                fonts.append(str(s.get("font", "")))
                    joined = "\n".join(lines_text).strip()
                    if not joined:
                        continue
                    br = fitz.Rect(b.get("bbox", [0, 0, 0, 0]))
                    blocks_out.append(
                        {
                            "blockIndex": b_idx,
                            "bbox": rect_to_list(br),
                            "fontSize": round(statistics.median(sizes), 1) if sizes else None,
                            "fontName": fonts[0] if fonts else "",
                            "text": joined[:600],
                        }
                    )
                    if len(blocks_out) >= 80:
                        break
                item["blocks"] = blocks_out
            pages_out.append(item)

        return {
            "ok": True,
            "pageCount": total,
            "startPage": sp,
            "endPage": ep,
            "pages": pages_out,
        }
    finally:
        doc.close()


def cmd_search(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    query = str(req.get("query") or "").strip()
    if not query:
        return {"ok": False, "error": "query 不能为空"}
    max_matches = max(1, min(100, int(req.get("maxMatches") or 30)))

    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        sp = max(1, min(total, int(req.get("startPage") or 1)))
        ep = max(sp, min(total, int(req.get("endPage") or total)))
        matches: List[Dict[str, Any]] = []
        total_found = 0

        for pno1 in range(sp, ep + 1):
            page = doc[pno1 - 1]
            groups = find_text_quad_groups_on_page(page, query)
            if not groups:
                continue
            page_text = (page.get_text("text", sort=True) or "").replace("\u00a0", " ")
            for m_idx, qgroup in enumerate(groups):
                total_found += 1
                if len(matches) >= max_matches:
                    continue
                brect = quads_to_bounding_rect(qgroup)
                # Build snippet with surrounding text
                ctx_rect = fitz.Rect(
                    max(0, brect.x0 - 120),
                    max(0, brect.y0 - 24),
                    min(page.rect.width, brect.x1 + 160),
                    min(page.rect.height, brect.y1 + 24),
                )
                snippet = re.sub(r"\s+", " ", (page.get_text("text", clip=ctx_rect) or "").replace("\u00a0", " ")).strip()
                if not snippet:
                    pos = page_text.lower().find(query.lower())
                    if pos >= 0:
                        s0 = max(0, pos - 40)
                        s1 = min(len(page_text), pos + len(query) + 60)
                        snippet = re.sub(r"\s+", " ", page_text[s0:s1]).strip()
                matched_text = re.sub(r"\s+", " ", (page.get_text("text", clip=brect) or "").replace("\u00a0", " ")).strip() or query
                matches.append(
                    {
                        "page": pno1,
                        "matchIndex": m_idx,
                        "snippet": snippet[:260],
                        "matchedText": matched_text[:180],
                        "rects": [rect_to_list(q.rect) for q in qgroup],
                    }
                )

        return {
            "ok": True,
            "query": query,
            "pageCount": total,
            "totalMatches": total_found,
            "matches": matches,
        }
    finally:
        doc.close()


def extract_annot_highlighted_text(page: fitz.Page, annot: fitz.Annot) -> str:
    verts = annot.vertices
    if verts and len(verts) >= 4:
        parts: List[str] = []
        for i in range(0, len(verts) - 3, 4):
            pts = verts[i : i + 4]
            xs = [p[0] for p in pts]
            ys = [p[1] for p in pts]
            r = fitz.Rect(min(xs), min(ys), max(xs), max(ys))
            t = re.sub(r"\s+", " ", (page.get_text("text", clip=r) or "").replace("\u00a0", " ")).strip()
            if t:
                parts.append(t)
        return " ".join(parts).strip()
    return re.sub(r"\s+", " ", (page.get_text("text", clip=annot.rect) or "").replace("\u00a0", " ")).strip()


def cmd_read_annotations(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    author_filter = str(req.get("author") or "").strip().lower()
    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        sp = max(1, min(total, int(req.get("startPage") or 1)))
        ep = max(sp, min(total, int(req.get("endPage") or total)))
        annots_out: List[Dict[str, Any]] = []
        markup_types = {"Highlight", "Underline", "StrikeOut", "Squiggly"}

        for pno1 in range(sp, ep + 1):
            page = doc[pno1 - 1]
            for annot in page.annots() or []:
                info = annot.info or {}
                atype = annot.type[1] if annot.type and len(annot.type) > 1 else "Unknown"
                author = str(info.get("title") or "")
                if author_filter and author_filter not in author.lower():
                    continue
                colors = annot.colors or {}
                stroke = colors.get("stroke") or colors.get("fill")
                color_hex = rgb_to_hex(tuple(stroke[:3])) if stroke and len(stroke) >= 3 else None
                highlighted = extract_annot_highlighted_text(page, annot) if atype in markup_types else ""
                annot_id = str(info.get("name") or info.get("id") or "")
                annots_out.append(
                    {
                        "id": annot_id,
                        "page": pno1,
                        "type": atype,
                        "author": author,
                        "subject": str(info.get("subject") or ""),
                        "content": str(info.get("content") or ""),
                        "color": color_hex,
                        "rect": rect_to_list(annot.rect),
                        "modifiedAt": str(info.get("modDate") or ""),
                        "highlightedText": highlighted[:600],
                    }
                )
                if len(annots_out) >= 300:
                    break
            if len(annots_out) >= 300:
                break

        return {
            "ok": True,
            "pageCount": total,
            "total": len(annots_out),
            "annotations": annots_out,
        }
    finally:
        doc.close()


def default_annot_color(kind: str) -> Tuple[float, float, float]:
    if kind == "highlight":
        return (1.0, 0.92, 0.23)  # warm yellow
    if kind == "underline":
        return (0.15, 0.39, 0.92)  # crisp blue
    if kind == "squiggly":
        return (0.85, 0.47, 0.02)  # amber
    if kind == "strikeout" or kind == "replace":
        return (0.86, 0.15, 0.15)  # red
    if kind == "note":
        return (0.98, 0.80, 0.08)  # yellow note
    if kind == "freetext":
        return (0.12, 0.25, 0.69)  # deep blue
    return (1.0, 0.92, 0.23)


def cmd_add_annotations(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    items = req.get("annotations") or []
    default_author = str(req.get("author") or "Gemini Office").strip() or "Gemini Office"
    if not isinstance(items, list) or len(items) == 0:
        return {"ok": False, "error": "annotations 必须是非空数组"}

    doc = open_pdf_or_raise(file_path)
    added_ids: List[str] = []
    failed_items: List[Dict[str, Any]] = []
    ts = int(time.time() * 1000)

    try:
        for idx, item in enumerate(items):
            if not isinstance(item, dict):
                continue
            kind = str(item.get("kind") or "highlight").strip().lower()
            page_num = int(item.get("page") or 1)
            if page_num < 1 or page_num > len(doc):
                failed_items.append({"index": idx, "kind": kind, "page": page_num, "error": f"页码超出范围 (1–{len(doc)})"})
                continue

            page = doc[page_num - 1]
            search_text = str(item.get("searchText") or "").strip()
            comment = str(item.get("comment") or "").strip()
            replacement = str(item.get("replacementText") or "").strip()
            author = str(item.get("author") or default_author).strip() or default_author
            occurrence = int(item.get("occurrence") or 0)
            raw_rect = item.get("rect")
            parsed_color = parse_hex_color(str(item.get("color") or "")) or default_annot_color(kind)
            base_id = f"gemini_{ts}_{idx}"

            quads: List[fitz.Quad] = []
            if search_text:
                groups = find_text_quad_groups_on_page(page, search_text)
                if not groups:
                    failed_items.append(
                        {
                            "index": idx,
                            "kind": kind,
                            "page": page_num,
                            "searchText": search_text[:80],
                            "error": "在指定页未找到匹配文本",
                        }
                    )
                    continue
                chosen = groups[min(max(0, occurrence), len(groups) - 1)]
                quads = chosen
            elif isinstance(raw_rect, list) and len(raw_rect) == 4:
                quads = [fitz.Rect([float(x) for x in raw_rect]).quad]

            if kind in ("highlight", "underline", "squiggly", "strikeout"):
                if not quads:
                    failed_items.append({"index": idx, "kind": kind, "page": page_num, "error": "标记类批注需要 searchText 或 rect"})
                    continue
                if kind == "highlight":
                    annot = page.add_highlight_annot(quads)
                    subj = "高亮标注"
                elif kind == "underline":
                    annot = page.add_underline_annot(quads)
                    subj = "下划线批注"
                elif kind == "squiggly":
                    annot = page.add_squiggly_annot(quads)
                    subj = "波浪线批注"
                else:
                    annot = page.add_strikeout_annot(quads)
                    subj = "删除线批注"
                annot.set_colors(stroke=parsed_color)
                annot.set_info(
                    title=author,
                    subject=str(item.get("subject") or subj),
                    content=comment,
                )
                annot.set_name(base_id)
                annot.update()
                added_ids.append(base_id)

            elif kind == "replace":
                if not quads:
                    failed_items.append({"index": idx, "kind": kind, "page": page_num, "error": "replace 替换建议需要 searchText 或 rect"})
                    continue
                content_parts = [f"建议替换为：{replacement}" if replacement else "建议删除此段文字"]
                if comment:
                    content_parts.append(f"说明：{comment}")
                full_content = "\n".join(content_parts)

                strike = page.add_strikeout_annot(quads)
                strike.set_colors(stroke=parsed_color)
                strike.set_info(
                    title=author,
                    subject="替换建议",
                    content=full_content,
                )
                strike.set_name(base_id)
                strike.update()
                added_ids.append(base_id)

                last_rect = quads[-1].rect
                caret_pt = fitz.Point(min(page.rect.width - 12, last_rect.x1 + 1), last_rect.y1)
                caret = page.add_caret_annot(caret_pt)
                caret.set_colors(stroke=parsed_color)
                caret_id = f"{base_id}_caret"
                caret.set_info(
                    title=author,
                    subject="替换建议",
                    content=full_content,
                )
                caret.set_name(caret_id)
                caret.update()
                added_ids.append(caret_id)

            elif kind == "note":
                if quads:
                    br = quads[-1].rect
                    pt = fitz.Point(min(page.rect.width - 24, br.x1 + 6), max(20, br.y0))
                else:
                    pt = fitz.Point(min(page.rect.width - 36, 48), 64 + (idx * 22) % 400)
                note = page.add_text_annot(pt, comment or "AI 批注", icon="Note")
                note.set_colors(stroke=parsed_color)
                note.set_info(
                    title=author,
                    subject=str(item.get("subject") or "批注便签"),
                    content=comment or "AI 批注",
                )
                note.set_name(base_id)
                note.update()
                added_ids.append(base_id)

            elif kind == "freetext":
                if isinstance(raw_rect, list) and len(raw_rect) == 4:
                    ft_rect = fitz.Rect([float(x) for x in raw_rect])
                elif quads:
                    br = quads_to_bounding_rect(quads)
                    ft_rect = fitz.Rect(br.x0, max(12, br.y1 + 4), min(page.rect.width - 16, max(br.x1, br.x0 + 180)), min(page.rect.height - 12, br.y1 + 44))
                else:
                    ft_rect = fitz.Rect(48, 48, min(page.rect.width - 48, 320), 96)
                text_body = comment or replacement or "批注"
                ft = page.add_freetext_annot(
                    ft_rect,
                    text_body,
                    fontsize=float(item.get("fontSize") or 10),
                    fontname="china-ss" if has_cjk(text_body) else "helv",
                    text_color=parsed_color,
                    fill_color=(1.0, 0.99, 0.92),
                    border_color=parsed_color,
                )
                ft.set_info(
                    title=author,
                    subject=str(item.get("subject") or "文本框批注"),
                    content=text_body,
                )
                ft.set_name(base_id)
                ft.update()
                added_ids.append(base_id)
            else:
                failed_items.append({"index": idx, "kind": kind, "page": page_num, "error": f"不支持的批注类型：{kind}"})

        if added_ids:
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
        else:
            doc.close()

        return {
            "ok": len(added_ids) > 0,
            "addedCount": len(added_ids),
            "addedIds": added_ids,
            "failedItems": failed_items,
            "error": None if added_ids else "未能添加任何批注（请检查页码与 searchText 是否准确）",
        }
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


def cmd_delete_annotations(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    annot_ids = req.get("annotIds")
    target_page = req.get("page")
    author_filter = str(req.get("author") or "").strip().lower()

    id_set = set()
    if isinstance(annot_ids, list):
        for aid in annot_ids:
            s = str(aid or "").strip()
            if s:
                id_set.add(s)
                if not s.endswith("_caret"):
                    id_set.add(f"{s}_caret")

    if not id_set and not author_filter and target_page is None:
        return {"ok": False, "error": "请至少指定 annotIds、page 或 author 中的一项删除条件"}

    doc = open_pdf_or_raise(file_path)
    deleted_ids: List[str] = []
    try:
        pages_range = [int(target_page)] if target_page is not None else list(range(1, len(doc) + 1))
        for pno1 in pages_range:
            if pno1 < 1 or pno1 > len(doc):
                continue
            page = doc[pno1 - 1]
            to_delete: List[Tuple[fitz.Annot, str]] = []
            for annot in page.annots() or []:
                info = annot.info or {}
                aid = str(info.get("name") or info.get("id") or "")
                raw_id = str(info.get("id") or "")
                author = str(info.get("title") or "").lower()
                match_id = bool(id_set and (aid in id_set or (raw_id and raw_id in id_set)))
                match_author = bool(author_filter and author_filter in author)
                match_page_only = bool(target_page is not None and not id_set and not author_filter)
                if match_id or (not id_set and (match_author or match_page_only)):
                    to_delete.append((annot, aid))
            for annot, aid in to_delete:
                page.delete_annot(annot)
                deleted_ids.append(aid or f"page{pno1}_annot")

        if deleted_ids:
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
        else:
            doc.close()

        return {
            "ok": True,
            "deletedCount": len(deleted_ids),
            "deletedIds": deleted_ids,
        }
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


def sample_background_color(page: fitz.Page, rect: fitz.Rect) -> Tuple[float, float, float]:
    """Sample median pixel color just outside `rect` to blend redacted fills naturally."""
    try:
        outer = fitz.Rect(
            max(0, rect.x0 - 2.0),
            max(0, rect.y0 - 2.0),
            min(page.rect.width, rect.x1 + 2.0),
            min(page.rect.height, rect.y1 + 2.0),
        )
        if outer.width < 2 or outer.height < 2:
            return (1.0, 1.0, 1.0)
        pix = page.get_pixmap(clip=outer, dpi=72, alpha=False)
        w, h, n = pix.width, pix.height, pix.n
        data = pix.samples
        rs: List[int] = []
        gs: List[int] = []
        bs: List[int] = []
        for x in range(w):
            for y in (0, h - 1):
                off = (y * w + x) * n
                rs.append(data[off])
                gs.append(data[off + 1])
                bs.append(data[off + 2])
        for y in range(1, max(1, h - 1)):
            for x in (0, w - 1):
                off = (y * w + x) * n
                rs.append(data[off])
                gs.append(data[off + 1])
                bs.append(data[off + 2])
        if not rs:
            return (1.0, 1.0, 1.0)
        med = (statistics.median(rs) / 255.0, statistics.median(gs) / 255.0, statistics.median(bs) / 255.0)
        # Snap near-white to pure white so PDF stays clean
        if med[0] > 0.96 and med[1] > 0.96 and med[2] > 0.96:
            return (1.0, 1.0, 1.0)
        return (round(med[0], 4), round(med[1], 4), round(med[2], 4))
    except Exception:
        return (1.0, 1.0, 1.0)


def rect_area(r: fitz.Rect) -> float:
    return max(0.0, float(r.width)) * max(0.0, float(r.height)) if not r.is_empty else 0.0


def inspect_target_style(page: fitz.Page, target_rect: fitz.Rect) -> Dict[str, Any]:
    """Extract dominant span font size, color, flags, baseline, and right neighbor x0."""
    sizes: List[float] = []
    colors: List[int] = []
    fonts: List[str] = []
    flags_list: List[int] = []
    baselines: List[float] = []
    next_right_x0: Optional[float] = None
    line_rect: Optional[fitz.Rect] = None

    try:
        d = page.get_text("dict")
    except Exception:
        return {
            "fontSize": 11.0,
            "colorRgb": (0.0, 0.0, 0.0),
            "fontName": "",
            "flags": 0,
            "baselineY": target_rect.y1 - 2.0,
            "nextRightX0": None,
            "lineRect": target_rect,
        }

    cy = (target_rect.y0 + target_rect.y1) / 2.0
    for b in d.get("blocks", []):
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            lrect = fitz.Rect(ln.get("bbox", [0, 0, 0, 0]))
            same_band = lrect.y0 <= cy <= lrect.y1 or rect_area(lrect & target_rect) > 0
            if not same_band:
                continue
            for sp in ln.get("spans", []):
                txt = sp.get("text", "")
                if not txt.strip():
                    continue
                srect = fitz.Rect(sp.get("bbox", [0, 0, 0, 0]))
                inter = srect & target_rect
                if rect_area(inter) > max(0.5, min(rect_area(srect), rect_area(target_rect)) * 0.1):
                    sizes.append(float(sp.get("size", 11.0)))
                    colors.append(int(sp.get("color", 0)))
                    fonts.append(str(sp.get("font", "")))
                    flags_list.append(int(sp.get("flags", 0)))
                    origin = sp.get("origin")
                    if origin and len(origin) >= 2:
                        baselines.append(float(origin[1]))
                    line_rect = lrect if line_rect is None else (line_rect | lrect)
                elif srect.x0 >= target_rect.x1 - 1.0:
                    if next_right_x0 is None or srect.x0 < next_right_x0:
                        next_right_x0 = srect.x0

    font_size = round(statistics.median(sizes), 2) if sizes else max(8.0, min(28.0, round(target_rect.height * 0.82, 2)))
    color_rgb = int_color_to_rgb(colors[0]) if colors else (0.0, 0.0, 0.0)
    baseline_y = statistics.median(baselines) if baselines else (target_rect.y1 - font_size * 0.2)
    return {
        "fontSize": font_size,
        "colorRgb": color_rgb,
        "fontName": fonts[0] if fonts else "",
        "flags": flags_list[0] if flags_list else 0,
        "baselineY": baseline_y,
        "nextRightX0": next_right_x0,
        "lineRect": line_rect or target_rect,
    }


def render_region_png_base64(
    page: fitz.Page,
    clip_rect: Optional[fitz.Rect] = None,
    dpi: int = 150,
) -> Dict[str, Any]:
    clamped_dpi = max(72, min(250, int(dpi or 150)))
    target = clip_rect & page.rect if clip_rect is not None else page.rect
    if target.width < 2 or target.height < 2:
        target = page.rect
    pix = page.get_pixmap(clip=target, dpi=clamped_dpi, alpha=False)
    png_bytes = pix.tobytes("png")
    return {
        "mimeType": "image/png",
        "dataBase64": base64.b64encode(png_bytes).decode("ascii"),
        "widthPx": pix.width,
        "heightPx": pix.height,
        "widthPt": round(page.rect.width, 1),
        "heightPt": round(page.rect.height, 1),
        "clipRect": rect_to_list(target),
    }


def cmd_edit_body_text(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    edits = req.get("edits") or []
    if not isinstance(edits, list) or len(edits) == 0:
        return {"ok": False, "error": "edits 必须是非空数组"}

    doc = open_pdf_or_raise(file_path)
    results: List[Dict[str, Any]] = []
    warnings: List[str] = []
    preview_targets: List[Tuple[int, fitz.Rect, str]] = []
    applied_count = 0

    try:
        # Group edits by page so each page performs:
        #   1) locate all targets & capture styles/backgrounds
        #   2) apply all redactions ONCE (never clearing fonts or previously drawn replacements)
        #   3) register fonts & render all replacements/inserts
        edits_by_page: Dict[int, List[Tuple[int, Dict[str, Any]]]] = {}
        for idx, ed in enumerate(edits):
            if not isinstance(ed, dict):
                continue
            page_num = int(ed.get("page") or 1)
            if page_num < 1 or page_num > len(doc):
                results.append({"index": idx, "ok": False, "page": page_num, "error": f"页码超出范围 (1–{len(doc)})"})
                continue
            edits_by_page.setdefault(page_num, []).append((idx, ed))

        for page_num, page_edits in edits_by_page.items():
            page = doc[page_num - 1]
            prepared: List[Dict[str, Any]] = []

            # Phase 1: locate all targets & capture styles/backgrounds BEFORE any redaction
            for idx, ed in page_edits:
                op = str(ed.get("operation") or "replace").strip().lower()
                search_text = str(ed.get("searchText") or "").strip()
                new_text = str(ed.get("newText") if ed.get("newText") is not None else "")
                occurrence = int(ed.get("occurrence") or 0)
                all_occurrences = bool(ed.get("allOccurrences", False))
                mode = str(ed.get("mode") or "auto").strip().lower()
                align = str(ed.get("align") or "left").strip().lower()
                allow_shrink = bool(ed.get("allowShrinkToFit", True))
                req_font_size = ed.get("fontSize")
                req_color = parse_hex_color(str(ed.get("color") or ""))
                req_font_family = str(ed.get("fontFamily") or "")
                raw_rect = ed.get("rect")

                targets: List[Tuple[fitz.Rect, List[fitz.Quad]]] = []
                if op == "insert":
                    if isinstance(raw_rect, list) and len(raw_rect) == 4:
                        targets.append((fitz.Rect([float(x) for x in raw_rect]), []))
                    elif search_text:
                        groups = find_text_quad_groups_on_page(page, search_text)
                        if not groups:
                            results.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": f"未在锚点页找到「{search_text[:40]}」"})
                            continue
                        anchor = quads_to_bounding_rect(groups[min(max(0, occurrence), len(groups) - 1)])
                        pos = str(ed.get("position") or "below").strip().lower()
                        if pos == "above":
                            ins_rect = fitz.Rect(anchor.x0, max(12, anchor.y0 - 24), min(page.rect.width - 24, max(anchor.x1, anchor.x0 + 180)), max(30, anchor.y0 - 2))
                        elif pos == "right":
                            ins_rect = fitz.Rect(min(page.rect.width - 60, anchor.x1 + 8), anchor.y0, page.rect.width - 24, max(anchor.y1 + 4, anchor.y0 + 22))
                        else:
                            ins_rect = fitz.Rect(anchor.x0, min(page.rect.height - 28, anchor.y1 + 4), min(page.rect.width - 24, max(anchor.x1, anchor.x0 + 240)), min(page.rect.height - 12, anchor.y1 + 40))
                        targets.append((ins_rect, []))
                    else:
                        results.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": "insert 需要提供 rect 或锚点 searchText"})
                        continue
                else:
                    if isinstance(raw_rect, list) and len(raw_rect) == 4:
                        r = fitz.Rect([float(x) for x in raw_rect])
                        targets.append((r, [r.quad]))
                    elif search_text:
                        groups = find_text_quad_groups_on_page(page, search_text)
                        if not groups:
                            results.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": f"在第 {page_num} 页未找到「{search_text[:60]}」"})
                            continue
                        if all_occurrences:
                            for g in groups:
                                targets.append((quads_to_bounding_rect(g), g))
                        else:
                            chosen = groups[min(max(0, occurrence), len(groups) - 1)]
                            targets.append((quads_to_bounding_rect(chosen), chosen))
                    else:
                        results.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": "replace/delete 需要提供 searchText 或 rect"})
                        continue

                captured: List[Dict[str, Any]] = []
                for trect, tquads in targets:
                    style = inspect_target_style(page, trect)
                    bg_rgb = sample_background_color(page, trect)
                    captured.append({"rect": trect, "quads": tquads, "style": style, "bg": bg_rgb})

                prepared.append({
                    "idx": idx,
                    "op": op,
                    "searchText": search_text,
                    "newText": new_text,
                    "mode": mode,
                    "align": align,
                    "allowShrink": allow_shrink,
                    "reqFontSize": req_font_size,
                    "reqColor": req_color,
                    "reqFontFamily": req_font_family,
                    "captured": captured,
                })

            if not prepared:
                continue

            # Phase 2: queue ALL redactions on this page and apply ONCE
            has_redaction = False
            for item in prepared:
                if item["op"] in ("replace", "delete"):
                    for cap in item["captured"]:
                        for q in cap["quads"]:
                            qr = q.rect
                            rr = fitz.Rect(qr.x0 - 0.3, qr.y0 - 0.3, qr.x1 + 0.3, qr.y1 + 0.3)
                            page.add_redact_annot(rr, fill=cap["bg"])
                            has_redaction = True
                        if not cap["quads"]:
                            page.add_redact_annot(cap["rect"], fill=cap["bg"])
                            has_redaction = True

            if has_redaction:
                page.apply_redactions(
                    images=fitz.PDF_REDACT_IMAGE_NONE,
                    graphics=fitz.PDF_REDACT_LINE_ART_NONE,
                )

            # Phase 3: register fonts and draw all replacement/insert text cleanly
            reg_set = set()
            for item in prepared:
                idx = item["idx"]
                op = item["op"]
                search_text = item["searchText"]
                new_text = item["newText"]
                mode = item["mode"]
                align = item["align"]
                allow_shrink = item["allowShrink"]
                req_font_size = item["reqFontSize"]
                req_color = item["reqColor"]
                req_font_family = item["reqFontFamily"]
                captured = item["captured"]

                if op in ("replace", "insert"):
                    for cap in captured:
                        trect: fitz.Rect = cap["rect"]
                        tquads: List[fitz.Quad] = cap["quads"]
                        style = cap["style"]
                        fs = float(req_font_size) if req_font_size is not None else float(style["fontSize"])
                        color_rgb = req_color if req_color is not None else style["colorRgb"]
                        font_path, font_alias = pick_font_file(
                            new_text,
                            orig_font_name=style["fontName"],
                            orig_flags=style["flags"],
                            requested_family=req_font_family,
                        )

                        is_multiline = ("\n" in new_text) or (len(tquads) > 1)
                        use_block = (mode == "block") or (mode == "auto" and is_multiline)

                        placed_mode = "inline"
                        used_fs = fs
                        if not use_block:
                            if font_path:
                                fobj = fitz.Font(fontfile=font_path)
                                text_w = fobj.text_length(new_text, fontsize=fs)
                            else:
                                text_w = fitz.get_text_length(new_text, fontname=font_alias, fontsize=fs)

                            right_limit = (
                                (style["nextRightX0"] - 3.0)
                                if style["nextRightX0"] is not None
                                else (page.rect.width - 24.0)
                            )
                            avail_w = max(trect.width, right_limit - trect.x0)

                            if text_w <= avail_w + 1.0:
                                used_fs = fs
                            elif allow_shrink and text_w <= avail_w * 1.28:
                                scaled = fs * (avail_w / max(1.0, text_w))
                                used_fs = max(fs * 0.78, round(scaled, 2))
                                warnings.append(
                                    f"第 {page_num} 页替换文字较长，已自动微调字号 {fs}→{used_fs}pt 以避免压盖右侧内容。"
                                )
                            elif mode == "inline":
                                warnings.append(
                                    f"第 {page_num} 页单行替换文字宽度 ({text_w:.1f}pt) 超出可用空间 ({avail_w:.1f}pt)，可能存在溢出或重叠，建议检查预览图。"
                                )
                            else:
                                use_block = True

                        if not use_block:
                            if font_path and font_alias not in reg_set:
                                page.insert_font(fontname=font_alias, fontfile=font_path)
                                reg_set.add(font_alias)
                            by = style["baselineY"] if op == "replace" else (trect.y0 + used_fs * 1.05)
                            page.insert_text(
                                fitz.Point(trect.x0, by),
                                new_text,
                                fontname=font_alias,
                                fontsize=used_fs,
                                color=color_rgb,
                            )
                            placed_mode = "inline"
                        else:
                            placed_mode = "block"
                            box_right = (
                                min(page.rect.width - 18.0, style["nextRightX0"] - 3.0)
                                if (style["nextRightX0"] is not None and len(tquads) <= 1)
                                else max(trect.x1, min(page.rect.width - 24.0, trect.x0 + max(trect.width, 180)))
                            )
                            box_bottom = min(page.rect.height - 14.0, max(trect.y1 + fs * 1.6, trect.y0 + fs * 2.2))
                            box_rect = fitz.Rect(trect.x0, max(0, trect.y0 - 1.0), box_right, box_bottom)
                            safe_align = align if align in ("left", "center", "right", "justify") else "left"
                            hex_color = rgb_to_hex(color_rgb)
                            escaped_html = html_lib.escape(new_text).replace("\r\n", "\n").replace("\n", "<br/>")
                            font_fname = os.path.basename(font_path) if font_path else ""
                            if font_fname and os.path.isdir(WINDOWS_FONTS_DIR):
                                css = (
                                    f"@font-face {{ font-family: GemEditFont; src: url({font_fname}); }} "
                                    f"body {{ margin: 0; padding: 0; font-family: GemEditFont, sans-serif; "
                                    f"font-size: {fs}pt; line-height: 1.25; color: {hex_color}; text-align: {safe_align}; }}"
                                )
                                arch = fitz.Archive(WINDOWS_FONTS_DIR)
                                spare_h, scale = page.insert_htmlbox(box_rect, f"<body>{escaped_html}</body>", css=css, archive=arch)
                            else:
                                css = (
                                    f"body {{ margin: 0; padding: 0; font-family: sans-serif; "
                                    f"font-size: {fs}pt; line-height: 1.25; color: {hex_color}; text-align: {safe_align}; }}"
                                )
                                spare_h, scale = page.insert_htmlbox(box_rect, f"<body>{escaped_html}</body>", css=css)
                            if scale is not None and scale < 0.88:
                                warnings.append(
                                    f"第 {page_num} 页多行替换文本自动缩放至 {int(round(scale * 100))}% 以适配文本框，建议查看预览图确认可读性。"
                                )
                            if spare_h is not None and spare_h < 0:
                                warnings.append(f"第 {page_num} 页替换框空间不足，部分文字可能被截断。")

                        if len(preview_targets) < 2:
                            preview_targets.append((page_num, trect, f"第 {page_num} 页修改后预览"))

                        results.append(
                            {
                                "index": idx,
                                "ok": True,
                                "page": page_num,
                                "operation": op,
                                "mode": placed_mode,
                                "fontSize": used_fs,
                                "rect": rect_to_list(trect),
                                "searchText": search_text[:80],
                                "newText": new_text[:120],
                            }
                        )
                        applied_count += 1
                else:
                    for cap in captured:
                        trect = cap["rect"]
                        if len(preview_targets) < 2:
                            preview_targets.append((page_num, trect, f"第 {page_num} 页删除后预览"))
                        results.append(
                            {
                                "index": idx,
                                "ok": True,
                                "page": page_num,
                                "operation": "delete",
                                "rect": rect_to_list(trect),
                                "searchText": search_text[:80],
                            }
                        )
                        applied_count += 1

        # Render local visual previews BEFORE closing doc
        previews: List[Dict[str, Any]] = []
        if applied_count > 0:
            for pno1, trect, label in preview_targets:
                page = doc[pno1 - 1]
                pad_x = max(48.0, trect.width * 0.35)
                pad_y = max(36.0, trect.height * 1.4)
                clip = fitz.Rect(
                    max(0, trect.x0 - pad_x),
                    max(0, trect.y0 - pad_y),
                    min(page.rect.width, trect.x1 + pad_x),
                    min(page.rect.height, trect.y1 + pad_y),
                )
                img = render_region_png_base64(page, clip_rect=clip, dpi=150)
                img["label"] = label
                previews.append(img)

            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
        else:
            doc.close()

        return {
            "ok": applied_count > 0,
            "appliedCount": applied_count,
            "results": results,
            "warnings": warnings,
            "previews": previews,
            "error": None if applied_count > 0 else "未能执行任何正文修改（请检查页码与 searchText）",
        }
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


def cmd_render_page(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    page_num = int(req.get("page") or 1)
    dpi = int(req.get("dpi") or 150)
    raw_rect = req.get("rect")
    crop_norm = req.get("cropNormalized")

    doc = open_pdf_or_raise(file_path)
    try:
        if page_num < 1 or page_num > len(doc):
            return {"ok": False, "error": f"页码超出范围 (1–{len(doc)})"}
        page = doc[page_num - 1]
        clip: Optional[fitz.Rect] = None
        if isinstance(raw_rect, list) and len(raw_rect) == 4:
            clip = fitz.Rect([float(x) for x in raw_rect])
        elif isinstance(crop_norm, dict):
            nx = float(crop_norm.get("x", 0))
            ny = float(crop_norm.get("y", 0))
            nw = float(crop_norm.get("w", 1))
            nh = float(crop_norm.get("h", 1))
            pr = page.rect
            clip = fitz.Rect(
                pr.x0 + pr.width * max(0.0, min(1.0, nx)),
                pr.y0 + pr.height * max(0.0, min(1.0, ny)),
                pr.x0 + pr.width * max(0.0, min(1.0, nx + nw)),
                pr.y0 + pr.height * max(0.0, min(1.0, ny + nh)),
            )
        img = render_region_png_base64(page, clip_rect=clip, dpi=dpi)
        return {
            "ok": True,
            "page": page_num,
            "pageCount": len(doc),
            **img,
        }
    finally:
        doc.close()


def cmd_extract_tables(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        sp = max(1, min(total, int(req.get("startPage") or 1)))
        ep = max(sp, min(total, int(req.get("endPage") or sp)))
        if ep - sp + 1 > 10:
            ep = sp + 9

        tables_out: List[Dict[str, Any]] = []
        for pno1 in range(sp, ep + 1):
            page = doc[pno1 - 1]
            if not hasattr(page, "find_tables"):
                return {"ok": False, "error": "当前 PyMuPDF 版本不支持 find_tables()"}
            tf = page.find_tables()
            for t_idx, tbl in enumerate(tf.tables or []):
                raw_rows = tbl.extract() or []
                clean_rows = [
                    [re.sub(r"\s+", " ", (str(cell) if cell is not None else "").replace("\u00a0", " ")).strip() for cell in row]
                    for row in raw_rows
                ]
                tables_out.append(
                    {
                        "page": pno1,
                        "tableIndex": t_idx,
                        "rowCount": len(clean_rows),
                        "colCount": max((len(r) for r in clean_rows), default=0),
                        "bbox": rect_to_list(fitz.Rect(tbl.bbox)),
                        "rows": clean_rows,
                    }
                )

        return {
            "ok": True,
            "pageCount": total,
            "startPage": sp,
            "endPage": ep,
            "tableCount": len(tables_out),
            "tables": tables_out,
        }
    finally:
        doc.close()


def cmd_insert_image(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    img_b64 = str(req.get("imageBase64") or "").strip()
    mime = str(req.get("mimeType") or "image/png").strip().lower()
    if not img_b64:
        return {"ok": False, "error": "缺少 imageBase64 图片数据"}

    img_bytes = base64.b64decode(img_b64)
    img_w = 0
    img_h = 0
    if HAS_PIL:
        try:
            with Image.open(io.BytesIO(img_bytes)) as im:
                img_w, img_h = im.size
                if "webp" in mime or im.format not in ("PNG", "JPEG"):
                    buf = io.BytesIO()
                    im.convert("RGBA" if im.mode in ("RGBA", "LA", "P") else "RGB").save(buf, format="PNG")
                    img_bytes = buf.getvalue()
        except Exception:
            pass

    new_page = bool(req.get("newPage", False))
    page_num = int(req.get("page") or 1)
    raw_rect = req.get("rect")

    doc = open_pdf_or_raise(file_path)
    try:
        if new_page:
            base_rect = doc[min(max(0, page_num - 1), len(doc) - 1)].rect if len(doc) > 0 else fitz.Rect(0, 0, 595, 842)
            insert_at = min(len(doc), max(0, page_num))
            page = doc.new_page(pno=insert_at, width=base_rect.width, height=base_rect.height)
            target_page_1 = insert_at + 1
        else:
            if page_num < 1 or page_num > len(doc):
                return {"ok": False, "error": f"页码超出范围 (1–{len(doc)})"}
            page = doc[page_num - 1]
            target_page_1 = page_num

        if isinstance(raw_rect, list) and len(raw_rect) == 4:
            target_rect = fitz.Rect([float(x) for x in raw_rect])
        else:
            margin = 48.0
            max_w = max(60.0, page.rect.width - margin * 2)
            max_h = max(60.0, page.rect.height - margin * 2)
            if img_w > 0 and img_h > 0:
                scale = min(max_w / img_w, (max_h * 0.65) / img_h, 1.0)
                w = img_w * scale
                h = img_h * scale
                if w < 120:
                    s2 = min(max_w / img_w, max_h / img_h)
                    w = img_w * s2
                    h = img_h * s2
            else:
                w = max_w * 0.8
                h = max_h * 0.45
            x0 = (page.rect.width - w) / 2.0
            y0 = (page.rect.height - h) / 2.0 if new_page else max(margin, page.rect.height - h - margin)
            target_rect = fitz.Rect(x0, y0, x0 + w, y0 + h)

        page.insert_image(target_rect, stream=img_bytes, keep_proportion=True)
        tmp_path = save_doc_atomic(doc, file_path)
        page_count = len(doc)
        doc.close()
        finalize_atomic_replace(tmp_path, file_path)

        return {
            "ok": True,
            "page": target_page_1,
            "pageCount": page_count,
            "rect": rect_to_list(target_rect),
            "newPage": new_page,
        }
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


def cmd_manage_pages(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    action = str(req.get("action") or "").strip().lower()
    raw_pages = req.get("pages") or []
    output_path = str(req.get("outputPath") or "").strip()

    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        valid_pages = sorted(set(int(p) for p in raw_pages if 1 <= int(p) <= total))

        if action == "rotate":
            if not valid_pages:
                return {"ok": False, "error": "请指定要旋转的有效页码列表 pages"}
            angle = int(req.get("angle") or 90)
            if angle % 90 != 0:
                return {"ok": False, "error": "angle 必须是 90 的整数倍（如 90 / 180 / 270）"}
            for pno1 in valid_pages:
                page = doc[pno1 - 1]
                page.set_rotation((int(page.rotation or 0) + angle) % 360)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {"ok": True, "action": "rotate", "affectedPages": valid_pages, "angle": angle, "pageCount": total}

        if action == "delete_pages":
            if not valid_pages:
                return {"ok": False, "error": "请指定要删除的有效页码列表 pages"}
            if len(valid_pages) >= total:
                return {"ok": False, "error": "不能删除 PDF 中的全部页面"}
            for pno1 in reversed(valid_pages):
                doc.delete_page(pno1 - 1)
            new_count = len(doc)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {"ok": True, "action": "delete_pages", "deletedPages": valid_pages, "pageCount": new_count}

        if action == "extract_pages":
            if not valid_pages:
                return {"ok": False, "error": "请指定要提取的有效页码列表 pages"}
            if not output_path:
                stem, ext = os.path.splitext(file_path)
                output_path = f"{stem}_extracted_{int(time.time())}{ext or '.pdf'}"
            out_doc = fitz.open()
            try:
                for pno1 in valid_pages:
                    out_doc.insert_pdf(doc, from_page=pno1 - 1, to_page=pno1 - 1)
                os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
                out_doc.save(output_path, garbage=3, deflate=True)
            finally:
                out_doc.close()
            doc.close()
            return {"ok": True, "action": "extract_pages", "extractedPages": valid_pages, "outputPath": os.path.abspath(output_path), "pageCount": len(valid_pages)}

        if action == "save_copy":
            if not output_path:
                stem, ext = os.path.splitext(file_path)
                output_path = f"{stem}_copy_{int(time.time())}{ext or '.pdf'}"
            os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
            doc.save(output_path, garbage=3, deflate=True)
            doc.close()
            return {"ok": True, "action": "save_copy", "outputPath": os.path.abspath(output_path), "pageCount": total}

        doc.close()
        return {"ok": False, "error": f"未知页面操作：{action}"}
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


HANDLERS = {
    "probe": cmd_probe,
    "outline": cmd_outline,
    "read_pages": cmd_read_pages,
    "search": cmd_search,
    "read_annotations": cmd_read_annotations,
    "add_annotations": cmd_add_annotations,
    "delete_annotations": cmd_delete_annotations,
    "edit_body_text": cmd_edit_body_text,
    "render_page": cmd_render_page,
    "extract_tables": cmd_extract_tables,
    "insert_image": cmd_insert_image,
    "manage_pages": cmd_manage_pages,
}


def main() -> None:
    try:
        raw = sys.stdin.buffer.read().decode("utf-8")
        req = json.loads(raw) if raw.strip() else {}
        cmd = str(req.get("command") or "").strip()
        handler = HANDLERS.get(cmd)
        if not handler:
            result = {"ok": False, "error": f"未知 PDF 命令：{cmd}"}
        else:
            result = handler(req)
    except Exception as exc:
        result = {"ok": False, "error": str(exc)}

    out = json.dumps(result, ensure_ascii=False) + "\n"
    sys.stdout.buffer.write(out.encode("utf-8"))
    sys.stdout.buffer.flush()


if __name__ == "__main__":
    main()
