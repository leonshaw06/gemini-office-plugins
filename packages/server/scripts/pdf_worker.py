import base64
import getpass
import io
import json
import os
import re
import statistics
import sys
import time
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF

from pdf_common import (
    FONT_CANDIDATES,
    FONT_STYLE_MAP,
    GENERIC_ANNOT_ICON_NAMES,
    HAS_PIL,
    Image,
    PdfPasswordRequired,
    WINDOWS_FONTS_DIR,
    _cluster_blocks_reading_order,
    build_doc_annot_id_counts,
    clear_request_passwords,
    collect_doc_annotation_records,
    ensure_unique_output_path,
    finalize_atomic_replace,
    find_quad_groups_by_words,
    find_text_quad_groups_on_page,
    get_request_password,
    has_cjk,
    insert_htmlbox_with_font,
    int_color_to_rgb,
    is_strict_int,
    is_strict_number,
    list_available_fonts,
    merge_rects_by_line,
    normalize_for_match,
    open_pdf_or_raise,
    page_content_rect,
    content_rect_to_pixmap_clip,
    set_annot_unique_nm,
    page_text_reading_order,
    parse_hex_color,
    parse_strict_bool,
    parse_strict_int,
    pick_font_file,
    pick_group_by_anchor,
    quads_to_bounding_rect,
    rect_area,
    rect_to_list,
    rects_meaningfully_overlap,
    remap_toc_for_pages,
    resolve_annot_record_by_id,
    resolve_verifiable_annot_id,
    rgb_to_hex,
    sample_background_color,
    save_doc_atomic,
    set_request_passwords,
    validate_page_list,
    validate_page_rect,
)
from pdf_index import (
    cmd_build_index,
    cmd_index_pages_text,
    cmd_ocr_apply,
    cmd_ocr_render,
    cmd_query_index,
    get_cached_ocr_text,
)
from pdf_ops import (
    cmd_compare,
    cmd_export,
    cmd_form_fill,
    cmd_form_read,
    cmd_redact,
    cmd_review,
    cmd_stamp,
    cmd_structure,
    cmd_translate_apply,
    cmd_translate_extract,
)


def cmd_unlock(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    password = str(req.get("password") or "")
    if not file_path or not os.path.isfile(file_path):
        raise FileNotFoundError(f"找不到 PDF 文件：{file_path}")
    doc = fitz.open(file_path)
    try:
        if not doc.is_encrypted:
            return {"ok": True, "valid": True, "encrypted": False}
        try:
            doc.authenticate("")
        except Exception:
            pass
        if not doc.is_encrypted:
            return {"ok": True, "valid": True, "encrypted": False}
        try:
            auth_res = doc.authenticate(password)
        except Exception:
            auth_res = 0
        valid = bool(auth_res) and not doc.is_encrypted
        return {"ok": True, "valid": valid, "encrypted": True}
    finally:
        doc.close()


def cmd_page_count(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    doc = open_pdf_or_raise(file_path)
    try:
        return {
            "ok": True,
            "filePath": os.path.abspath(file_path),
            "pageCount": len(doc),
        }
    finally:
        doc.close()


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
            "isEncrypted": bool(getattr(doc, "_gemini_was_encrypted", False)),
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
    req_start, sp_err = parse_strict_int(req, "startPage", default=1, min_val=1)
    if sp_err or req_start is None:
        return {"ok": False, "error": sp_err or "startPage 必须为 >= 1 的整数"}
    req_end, ep_err = parse_strict_int(req, "endPage", default=None, min_val=1)
    if ep_err:
        return {"ok": False, "error": ep_err}
    include_blocks, blk_err = parse_strict_bool(req, "includeBlocks", False)
    if blk_err or include_blocks is None:
        return {"ok": False, "error": blk_err or "includeBlocks 必须为布尔值"}
    max_pages = 15

    if req_end is not None and req_end < req_start:
        return {
            "ok": False,
            "error": f"结束页码 endPage={req_end} 不能小于起始页码 startPage={req_start}",
        }

    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        if total == 0:
            return {
                "ok": True,
                "pageCount": 0,
                "pages": [],
                "requestedRange": {"startPage": req_start, "endPage": req_end},
                "actualRange": None,
                "hasMore": False,
            }
        requested_end_effective = req_end if req_end is not None else min(total, req_start + 4)
        requested_range = {
            "startPage": req_start,
            "endPage": req_end if req_end is not None else req_start + 4,
        }
        if req_start > total:
            return {
                "ok": False,
                "outOfRange": True,
                "pageCount": total,
                "requestedRange": requested_range,
                "actualRange": None,
                "pages": [],
                "hasMore": False,
                "error": f"请求的起始页码 startPage={req_start} 超出文档总页数（共 {total} 页，有效范围 1–{total}）",
            }
        sp = req_start
        ep = min(total, requested_end_effective)
        clamped_end = req_end is not None and req_end > total
        truncated_by_cap = False
        if ep - sp + 1 > max_pages:
            ep = sp + max_pages - 1
            truncated_by_cap = True

        pages_out: List[Dict[str, Any]] = []
        for pno1 in range(sp, ep + 1):
            page = doc[pno1 - 1]
            text = page_text_reading_order(page)
            text_source = "text"
            if not text:
                ocr_txt = get_cached_ocr_text(
                    file_path,
                    pno1,
                    page,
                    str(req.get("indexDir") or ""),
                )
                if ocr_txt:
                    text = ocr_txt
                    text_source = "ocr"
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
            if text_source == "ocr":
                item["textSource"] = "ocr"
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

        has_more = ep < total
        return {
            "ok": True,
            "pageCount": total,
            "startPage": sp,
            "endPage": ep,
            "requestedRange": requested_range,
            "actualRange": {"startPage": sp, "endPage": ep},
            "clamped": clamped_end,
            "truncated": truncated_by_cap,
            "hasMore": has_more,
            "nextStartPage": (ep + 1) if has_more else None,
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
        if total == 0:
            return {"ok": True, "query": query, "pageCount": 0, "totalMatches": 0, "matches": []}
        sp, sp_err = parse_strict_int(req, "startPage", default=1, min_val=1, max_val=total)
        if sp_err or sp is None:
            return {"ok": False, "error": sp_err or f"startPage 超出范围 (1–{total})"}
        ep, ep_err = parse_strict_int(req, "endPage", default=total, min_val=1, max_val=total)
        if ep_err or ep is None:
            return {"ok": False, "error": ep_err or f"endPage 超出范围 (1–{total})"}
        if ep < sp:
            return {"ok": False, "error": f"endPage ({ep}) 不能小于 startPage ({sp})"}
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
                matched_parts: List[str] = []
                for q in qgroup:
                    qr = q.rect
                    q_cy = (qr.y0 + qr.y1) * 0.5
                    pad_y = max(2.0, qr.height * 0.5)
                    q_clip = fitz.Rect(qr.x0 - 0.5, qr.y0 - pad_y, qr.x1 + 0.5, qr.y1 + pad_y)
                    raw_q = page.get_text("rawdict", clip=q_clip) or {}
                    q_chars: List[str] = []
                    for blk in raw_q.get("blocks") or []:
                        if blk.get("type") != 0:
                            continue
                        for ln in blk.get("lines") or []:
                            l_txt = []
                            for sp in ln.get("spans") or []:
                                for ch in sp.get("chars") or []:
                                    cb = ch.get("bbox")
                                    if not cb or len(cb) < 4:
                                        continue
                                    c_cx = (float(cb[0]) + float(cb[2])) * 0.5
                                    c_cy = (float(cb[1]) + float(cb[3])) * 0.5
                                    if (qr.x0 - 0.8) <= c_cx <= (qr.x1 + 0.8) and abs(c_cy - q_cy) <= max(2.0, qr.height * 0.42):
                                        l_txt.append(str(ch.get("c") or ""))
                            if l_txt:
                                q_chars.append("".join(l_txt))
                    piece = re.sub(r"\s+", " ", " ".join(q_chars).replace("\u00a0", " ")).strip()
                    if piece:
                        matched_parts.append(piece)
                matched_text = " ".join(matched_parts).strip() or query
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


_GENERIC_ANNOT_ICON_NAMES = GENERIC_ANNOT_ICON_NAMES
_is_strict_int = is_strict_int
_validate_page_list = validate_page_list
_build_doc_annot_id_counts = build_doc_annot_id_counts
_resolve_verifiable_annot_id = resolve_verifiable_annot_id


def cmd_read_annotations(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    author_filter = str(req.get("author") or "").strip().lower()
    req_start, sp_err = parse_strict_int(req, "startPage", default=1, min_val=1)
    if sp_err or req_start is None:
        return {"ok": False, "error": sp_err or "startPage 必须为 >= 1 的整数"}
    req_end, ep_err = parse_strict_int(req, "endPage", default=None, min_val=1)
    if ep_err:
        return {"ok": False, "error": ep_err}
    offset, off_err = parse_strict_int(req, "offset", default=0, min_val=0)
    if off_err or offset is None:
        return {"ok": False, "error": off_err or "offset 必须为 >= 0 的整数"}
    limit, lim_err = parse_strict_int(req, "limit", default=300, min_val=1, max_val=500)
    if lim_err or limit is None:
        return {"ok": False, "error": lim_err or "limit 必须为 1–500 的整数"}

    if req_end is not None and req_end < req_start:
        return {
            "ok": False,
            "error": f"结束页码 endPage={req_end} 不能小于起始页码 startPage={req_start}",
        }

    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        if total == 0:
            return {
                "ok": True,
                "pageCount": 0,
                "total": 0,
                "returned": 0,
                "offset": offset,
                "limit": limit,
                "truncated": False,
                "hasMore": False,
                "nextOffset": None,
                "annotations": [],
            }
        if req_start > total:
            return {
                "ok": False,
                "outOfRange": True,
                "pageCount": total,
                "requestedRange": {"startPage": req_start, "endPage": req_end or total},
                "actualRange": None,
                "error": f"请求的起始页码 startPage={req_start} 超出文档总页数（共 {total} 页，有效范围 1–{total}）",
            }
        sp = req_start
        ep = min(total, req_end) if req_end is not None else total
        clamped_end = req_end is not None and req_end > total

        annots_out: List[Dict[str, Any]] = []
        markup_types = {"Highlight", "Underline", "StrikeOut", "Squiggly"}
        name_counts, nm_counts = build_doc_annot_id_counts(doc)
        total_matching = 0

        for pno1 in range(sp, ep + 1):
            page = doc[pno1 - 1]
            for annot in page.annots() or []:
                info = annot.info or {}
                atype = annot.type[1] if annot.type and len(annot.type) > 1 else "Unknown"
                author = str(info.get("title") or "")
                if author_filter and author_filter not in author.lower():
                    continue
                idx_in_matches = total_matching
                total_matching += 1
                if idx_in_matches < offset or len(annots_out) >= limit:
                    continue
                colors = annot.colors or {}
                stroke = colors.get("stroke") or colors.get("fill")
                color_hex = rgb_to_hex(tuple(stroke[:3])) if stroke and len(stroke) >= 3 else None
                highlighted = extract_annot_highlighted_text(page, annot) if atype in markup_types else ""
                annot_id = resolve_verifiable_annot_id(pno1, annot, atype, name_counts, nm_counts)
                annots_out.append(
                    {
                        "id": annot_id,
                        "xref": annot.xref,
                        "xrefId": f"xref:{pno1}:{annot.xref}",
                        "nm": str(info.get("id") or ""),
                        "iconName": str(info.get("name") or ""),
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

        returned_count = len(annots_out)
        has_more = (offset + returned_count) < total_matching
        return {
            "ok": True,
            "pageCount": total,
            "requestedRange": {"startPage": req_start, "endPage": req_end if req_end is not None else total},
            "actualRange": {"startPage": sp, "endPage": ep},
            "clamped": clamped_end,
            "total": total_matching,
            "returned": returned_count,
            "offset": offset,
            "limit": limit,
            "truncated": has_more,
            "hasMore": has_more,
            "nextOffset": (offset + returned_count) if has_more else None,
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


def _read_xref_float_list(doc: fitz.Document, xref: int, key: str) -> List[float]:
    if xref <= 0:
        return []
    kind, val = doc.xref_get_key(xref, key)
    if kind == "xref" and val:
        m = re.match(r"(\d+)\s+0\s+R", str(val).strip())
        if m:
            val = doc.xref_object(int(m.group(1)))
            kind = "array"
    if kind != "array" or not val:
        return []
    nums = re.findall(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", str(val))
    return [float(n) for n in nums]


def annot_to_acro_spec(
    doc: fitz.Document,
    annot: fitz.Annot,
    page_index: int,
    *,
    author: str,
    subject: str,
    contents: str,
    name: str,
    stroke_color: Tuple[float, float, float],
    fill_color: Optional[Tuple[float, float, float]] = None,
    text_size: Optional[float] = None,
    note_icon: Optional[str] = None,
) -> Dict[str, Any]:
    annot_type = str(annot.type[1] or "")
    rect_vals = _read_xref_float_list(doc, annot.xref, "Rect")
    if len(rect_vals) < 4:
        r = annot.rect
        rect_vals = [float(r.x0), float(r.y0), float(r.x1), float(r.y1)]
    spec: Dict[str, Any] = {
        "type": annot_type,
        "page": int(page_index),
        "rect": [round(v, 3) for v in rect_vals[:4]],
        "strokeColor": ["RGB", round(float(stroke_color[0]), 4), round(float(stroke_color[1]), 4), round(float(stroke_color[2]), 4)],
        "author": author,
        "subject": subject,
        "contents": contents,
        "name": name,
    }
    if annot_type in ("Highlight", "Underline", "Squiggly", "StrikeOut"):
        qp = _read_xref_float_list(doc, annot.xref, "QuadPoints")
        quads: List[List[float]] = []
        for i in range(0, len(qp) - 7, 8):
            quads.append([round(v, 3) for v in qp[i : i + 8]])
        if quads:
            spec["quads"] = quads
    if note_icon:
        spec["noteIcon"] = note_icon
    if annot_type == "Text":
        spec["point"] = [round(rect_vals[0], 3), round(rect_vals[3], 3)]
    if fill_color is not None:
        spec["fillColor"] = ["RGB", round(float(fill_color[0]), 4), round(float(fill_color[1]), 4), round(float(fill_color[2]), 4)]
    if text_size is not None:
        spec["textSize"] = float(text_size)
    return spec


def _default_pdf_author() -> str:
    env_user = str(os.environ.get("USERNAME") or "").strip()
    if env_user:
        return env_user
    try:
        u = str(getpass.getuser() or "").strip()
        if u:
            return u
    except Exception:
        pass
    return "User"


def cmd_add_annotations(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    items = req.get("annotations")
    plan_only, po_err = parse_strict_bool(req, "planOnly", False)
    if po_err or plan_only is None:
        return {"ok": False, "error": po_err or "planOnly 必须为布尔值"}
    default_author = str(req.get("author") or "").strip() or _default_pdf_author()
    if not isinstance(items, list) or len(items) == 0:
        return {"ok": False, "error": "annotations 必须是非空数组"}

    valid_kinds = {"highlight", "underline", "squiggly", "strikeout", "note", "replace", "freetext"}

    doc = open_pdf_or_raise(file_path)
    added_ids: List[str] = []
    acro_specs: List[Dict[str, Any]] = []
    failed_items: List[Dict[str, Any]] = []
    validation_errors: List[Dict[str, Any]] = []
    ts = int(time.time() * 1000)

    try:
        total = len(doc)
        # Pre-validate all items strictly BEFORE writing any annotation so invalid page/occurrence/rect never mutates disk
        for idx, item in enumerate(items):
            if not isinstance(item, dict):
                validation_errors.append({"index": idx, "error": "批注项必须是对象"})
                continue
            raw_kind = item.get("kind")
            kind = str(raw_kind).strip().lower() if isinstance(raw_kind, str) else ""
            if kind not in valid_kinds:
                validation_errors.append({"index": idx, "kind": raw_kind, "error": f"不支持的批注类型：{raw_kind!r}"})
                continue
            page_num, pg_err = parse_strict_int(item, "page", required=True, min_val=1, max_val=total)
            if pg_err or page_num is None:
                validation_errors.append({"index": idx, "kind": kind, "page": item.get("page"), "error": pg_err or f"页码超出范围 (1–{total})"})
                continue
            occ, occ_err = parse_strict_int(item, "occurrence", default=None, min_val=0)
            if occ_err:
                validation_errors.append({"index": idx, "kind": kind, "page": page_num, "error": occ_err})
                continue
            raw_rect = item.get("rect")
            if raw_rect is not None:
                _, rect_err, _ = validate_page_rect(raw_rect, page_content_rect(doc[page_num - 1]), "rect")
                if rect_err:
                    validation_errors.append({"index": idx, "kind": kind, "page": page_num, "error": rect_err})
                    continue

        if validation_errors:
            doc.close()
            first_err = validation_errors[0]
            return {
                "ok": False,
                "addedCount": 0,
                "addedIds": [],
                "failedItems": validation_errors,
                "error": f"批注参数校验失败（第 {first_err['index'] + 1} 项）：{first_err['error']}",
            }

        for idx, item in enumerate(items):
            kind = str(item.get("kind") or "").strip().lower()
            page_num = int(item["page"])
            page_idx = page_num - 1
            page = doc[page_idx]
            search_text = str(item.get("searchText") or "").strip()
            comment = str(item.get("comment") or "").strip()
            replacement = str(item.get("replacementText") or "").strip()
            author = default_author
            has_occ = "occurrence" in item and item.get("occurrence") is not None
            occurrence = int(item["occurrence"]) if has_occ else 0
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
                if isinstance(item.get("anchorRect"), list) and len(item.get("anchorRect")) == 4:
                    chosen = pick_group_by_anchor(groups, item.get("anchorRect"))
                else:
                    if occurrence < 0 or occurrence >= len(groups):
                        failed_items.append(
                            {
                                "index": idx,
                                "kind": kind,
                                "page": page_num,
                                "occurrence": occurrence,
                                "matchCount": len(groups),
                                "occurrenceOutOfRange": True,
                                "error": f"匹配序号 occurrence={occurrence} 超出范围（第 {page_num} 页共命中 {len(groups)} 处，有效范围 0–{len(groups) - 1}）",
                            }
                        )
                        continue
                    chosen = groups[occurrence]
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
                subject = str(item.get("subject") or subj)
                annot.set_colors(stroke=parsed_color)
                annot.set_info(
                    title=author,
                    subject=subject,
                    content=comment,
                )
                annot.update()
                set_annot_unique_nm(doc, annot, base_id)
                added_ids.append(base_id)
                if plan_only:
                    acro_specs.append(
                        annot_to_acro_spec(
                            doc,
                            annot,
                            page_idx,
                            author=author,
                            subject=subject,
                            contents=comment,
                            name=base_id,
                            stroke_color=parsed_color,
                        )
                    )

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
                strike.update()
                set_annot_unique_nm(doc, strike, base_id)
                added_ids.append(base_id)
                if plan_only:
                    acro_specs.append(
                        annot_to_acro_spec(
                            doc,
                            strike,
                            page_idx,
                            author=author,
                            subject="替换建议",
                            contents=full_content,
                            name=base_id,
                            stroke_color=parsed_color,
                        )
                    )

                last_rect = quads[-1].rect
                crect = page_content_rect(page)
                caret_pt = fitz.Point(min(crect.x1 - 12, last_rect.x1 + 1), last_rect.y1)
                caret = page.add_caret_annot(caret_pt)
                caret.set_colors(stroke=parsed_color)
                caret_id = f"{base_id}_caret"
                caret.set_info(
                    title=author,
                    subject="替换建议",
                    content=full_content,
                )
                caret.update()
                set_annot_unique_nm(doc, caret, caret_id)
                added_ids.append(caret_id)
                if plan_only:
                    acro_specs.append(
                        annot_to_acro_spec(
                            doc,
                            caret,
                            page_idx,
                            author=author,
                            subject="替换建议",
                            contents=full_content,
                            name=caret_id,
                            stroke_color=parsed_color,
                        )
                    )

            elif kind == "note":
                crect = page_content_rect(page)
                if quads:
                    br = quads[-1].rect
                    pt = fitz.Point(min(crect.x1 - 24, br.x1 + 6), max(crect.y0 + 20, br.y0))
                else:
                    pt = fitz.Point(min(crect.x1 - 36, 48), 64 + (idx * 22) % 400)
                note_text = comment or "AI 批注"
                note_subject = str(item.get("subject") or "批注便签")
                note = page.add_text_annot(pt, note_text, icon="Note")
                note.set_colors(stroke=parsed_color)
                note.set_info(
                    title=author,
                    subject=note_subject,
                    content=note_text,
                )
                note.update()
                set_annot_unique_nm(doc, note, base_id)
                added_ids.append(base_id)
                if plan_only:
                    acro_specs.append(
                        annot_to_acro_spec(
                            doc,
                            note,
                            page_idx,
                            author=author,
                            subject=note_subject,
                            contents=note_text,
                            name=base_id,
                            stroke_color=parsed_color,
                            note_icon="Note",
                        )
                    )

            elif kind == "freetext":
                if isinstance(raw_rect, list) and len(raw_rect) == 4:
                    ft_rect = fitz.Rect([float(x) for x in raw_rect])
                elif quads:
                    br = quads_to_bounding_rect(quads)
                    ft_rect = fitz.Rect(br.x0, max(12, br.y1 + 4), min(page.rect.width - 16, max(br.x1, br.x0 + 180)), min(page.rect.height - 12, br.y1 + 44))
                else:
                    ft_rect = fitz.Rect(48, 48, min(page.rect.width - 48, 320), 96)
                text_body = comment or replacement or "批注"
                ft_subject = str(item.get("subject") or "文本框批注")
                ft_size = float(item.get("fontSize") or 10)
                ft_fill = (1.0, 0.99, 0.92)
                ft = page.add_freetext_annot(
                    ft_rect,
                    text_body,
                    fontsize=ft_size,
                    fontname="china-ss" if has_cjk(text_body) else "helv",
                    text_color=parsed_color,
                    fill_color=ft_fill,
                )
                ft.set_info(
                    title=author,
                    subject=ft_subject,
                    content=text_body,
                )
                ft.update()
                set_annot_unique_nm(doc, ft, base_id)
                added_ids.append(base_id)
                if plan_only:
                    acro_specs.append(
                        annot_to_acro_spec(
                            doc,
                            ft,
                            page_idx,
                            author=author,
                            subject=ft_subject,
                            contents=text_body,
                            name=base_id,
                            stroke_color=parsed_color,
                            fill_color=ft_fill,
                            text_size=ft_size,
                        )
                    )
            else:
                failed_items.append({"index": idx, "kind": kind, "page": page_num, "error": f"不支持的批注类型：{kind}"})

        bad_occ_items = [fi for fi in failed_items if fi.get("occurrenceOutOfRange")]
        if bad_occ_items:
            doc.close()
            return {
                "ok": False,
                "addedCount": 0,
                "addedIds": [],
                "acroSpecs": [],
                "failedItems": failed_items,
                "error": bad_occ_items[0]["error"],
            }

        if plan_only:
            doc.close()
            return {
                "ok": len(added_ids) > 0,
                "addedCount": len(added_ids),
                "addedIds": added_ids,
                "acroSpecs": acro_specs,
                "failedItems": failed_items,
                "error": None if added_ids else "未能添加任何批注（请检查页码与 searchText 是否准确）",
            }

        if added_ids:
            tmp_path = save_doc_atomic(doc, file_path, garbage=1)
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


def _find_paired_replace_carets(
    primary: Dict[str, Any],
    all_candidates: List[Dict[str, Any]],
) -> Tuple[List[Dict[str, Any]], Optional[str]]:
    """
    Find paired Caret annotation(s) on the same page for a replace StrikeOut annotation,
    regardless of whether the primary was addressed via xref:page:xref or logical ID.
    Returns (paired_records, anomaly_warning_or_none).
    """
    if primary["type"] != "StrikeOut":
        # Check if user explicitly targeted an orphaned _caret
        base_candidates = [b for b in (primary["nm"], primary["name"]) if b and b.endswith("_caret")]
        if base_candidates and primary["type"] == "Caret":
            stem = base_candidates[0][:-6]
            has_parent = any(
                c["page"] == primary["page"]
                and c["type"] == "StrikeOut"
                and (c["nm"] == stem or c["name"] == stem)
                for c in all_candidates
            )
            if not has_parent:
                return [], f"插入符批注「{primary['xrefId']}」未找到对应的删除线主批注（孤立插入符）"
        return [], None

    base_ids: List[str] = []
    for raw_b in (primary["nm"], primary["name"]):
        b = str(raw_b or "").strip()
        if b and not b.endswith("_caret") and b not in base_ids:
            base_ids.append(b)

    paired: List[Dict[str, Any]] = []
    seen_xrefs = set()
    for base in base_ids:
        caret_name = f"{base}_caret"
        for c in all_candidates:
            if c["page"] != primary["page"]:
                continue
            if c["xref"] == primary["xref"]:
                continue
            if c["type"] != "Caret":
                continue
            if c["nm"] == caret_name or c["name"] == caret_name:
                key = (c["page"], c["xref"])
                if key not in seen_xrefs:
                    seen_xrefs.add(key)
                    paired.append(c)

    if len(paired) == 0 and primary.get("subject") == "替换建议":
        return [], f"替换建议批注「{primary['xrefId']}」未找到同页配对插入符（可能已孤立或被提前删除）"
    return paired, None


def cmd_delete_annotations(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    has_annot_ids = "annotIds" in req and req.get("annotIds") is not None
    raw_annot_ids = req.get("annotIds")
    target_page = req.get("page")
    author_filter = str(req.get("author") or "").strip().lower()
    raw_scope = str(req.get("scope") or "").strip().lower()
    delete_all_on_page, del_all_err = parse_strict_bool(req, "deleteAllOnPage", False)
    if del_all_err or delete_all_on_page is None:
        return {"ok": False, "deletedCount": 0, "deletedIds": [], "error": del_all_err or "deleteAllOnPage 必须为布尔值"}

    requested_ids: List[str] = []
    if has_annot_ids:
        if not isinstance(raw_annot_ids, list) or len(raw_annot_ids) == 0:
            return {
                "ok": False,
                "deletedCount": 0,
                "deletedIds": [],
                "error": "annotIds 必须为非空字符串数组（不可为空数组），已中止删除",
            }
        invalid_ids: List[Dict[str, Any]] = []
        for idx, aid in enumerate(raw_annot_ids):
            if not isinstance(aid, str) or not aid.strip():
                invalid_ids.append({"index": idx, "value": aid})
            else:
                cleaned = aid.strip()
                if cleaned not in requested_ids:
                    requested_ids.append(cleaned)
        if invalid_ids:
            return {
                "ok": False,
                "deletedCount": 0,
                "deletedIds": [],
                "invalidAnnotIds": invalid_ids,
                "error": f"annotIds 包含空白或非法批注 ID（共 {len(invalid_ids)} 项），已整批拒绝且未删除任何批注",
            }

    if raw_scope and raw_scope not in ("ids", "author", "page"):
        return {
            "ok": False,
            "deletedCount": 0,
            "deletedIds": [],
            "error": f"不支持的删除范围 scope={raw_scope!r}，仅支持 ids / author / page",
        }

    if not requested_ids and not author_filter:
        if target_page is None:
            return {
                "ok": False,
                "deletedCount": 0,
                "deletedIds": [],
                "error": "请至少指定有效的 annotIds、author，或显式授权整页删除（page + scope='page'）",
            }
        if raw_scope != "page" and not delete_all_on_page:
            return {
                "ok": False,
                "deletedCount": 0,
                "deletedIds": [],
                "error": "按整页删除全部批注必须显式传入 scope=\"page\"（或 deleteAllOnPage: true），已中止删除以防误删整页批注",
            }

    doc = open_pdf_or_raise(file_path)
    deleted_ids: List[str] = []
    deleted_xref_ids: List[str] = []
    paired_deleted_ids: List[str] = []
    pairing_anomalies: List[str] = []
    try:
        total = len(doc)
        if target_page is not None:
            if not is_strict_int(target_page) or target_page < 1 or target_page > total:
                return {
                    "ok": False,
                    "deletedCount": 0,
                    "deletedIds": [],
                    "error": f"无效的页码 page={target_page!r}（文档共 {total} 页，有效范围 1–{total}）",
                }
            pages_range = [int(target_page)]
        else:
            pages_range = list(range(1, total + 1))

        # Pass 1: resolve full match set BEFORE deleting anything so ambiguous or invalid IDs delete zero annotations
        all_candidates = collect_doc_annotation_records(doc, pages_range=pages_range)
        selected_by_xref: Dict[Tuple[int, int], Dict[str, Any]] = {}
        paired_xrefs: set = set()

        if requested_ids:
            ambiguous_details: List[Dict[str, Any]] = []
            pairing_conflicts: List[Dict[str, Any]] = []
            for req_id in requested_ids:
                status, primary, matches = resolve_annot_record_by_id(all_candidates, req_id)
                if status == "ambiguous":
                    ambiguous_details.append(
                        {
                            "requestedId": req_id,
                            "matchCount": len(matches),
                            "candidates": [
                                {
                                    "id": c["xrefId"],
                                    "page": c["page"],
                                    "type": c["type"],
                                    "author": c["author"],
                                    "content": c["content"][:120],
                                    "rect": c["rect"],
                                }
                                for c in matches
                            ],
                        }
                    )
                    continue
                if status != "ok" or primary is None:
                    continue

                selected_by_xref[(primary["page"], primary["xref"])] = primary
                paired_carets, anomaly = _find_paired_replace_carets(primary, all_candidates)
                if anomaly:
                    pairing_anomalies.append(anomaly)
                if len(paired_carets) > 1:
                    pairing_conflicts.append(
                        {
                            "requestedId": req_id,
                            "primaryId": primary["xrefId"],
                            "pairedCandidates": [
                                {
                                    "id": pc["xrefId"],
                                    "page": pc["page"],
                                    "type": pc["type"],
                                    "content": pc["content"][:120],
                                    "rect": pc["rect"],
                                }
                                for pc in paired_carets
                            ],
                        }
                    )
                    continue
                for pc in paired_carets:
                    key = (pc["page"], pc["xref"])
                    selected_by_xref[key] = pc
                    paired_xrefs.add(key)

            if ambiguous_details:
                first_amb = ambiguous_details[0]
                return {
                    "ok": False,
                    "ambiguous": True,
                    "deletedCount": 0,
                    "deletedIds": [],
                    "ambiguousMatches": ambiguous_details,
                    "error": (
                        f"批注 ID「{first_amb['requestedId']}」在文档中命中了 {first_amb['matchCount']} 条不同批注，"
                        "为防止误删已中止（0 条被删除）。请改用候选列表中的精确 ID（xref:页码:对象号）或指定 page 后重试。"
                    ),
                }
            if pairing_conflicts:
                first_pc = pairing_conflicts[0]
                return {
                    "ok": False,
                    "ambiguous": True,
                    "pairingAnomaly": "multiple_paired_carets",
                    "deletedCount": 0,
                    "deletedIds": [],
                    "pairingConflicts": pairing_conflicts,
                    "error": (
                        f"替换建议批注「{first_pc['primaryId']}」在同页匹配到 {len(first_pc['pairedCandidates'])} 个候选配对插入符，"
                        "为防止误删已中止（0 条被删除）。"
                    ),
                }
        else:
            for c in all_candidates:
                match_author = bool(author_filter and author_filter in c["author"].lower())
                match_page_only = bool(
                    target_page is not None
                    and not author_filter
                    and (raw_scope == "page" or delete_all_on_page)
                )
                if match_author or match_page_only:
                    selected_by_xref[(c["page"], c["xref"])] = c

        # Pass 2: execute deletions for the verified target set in deterministic order
        for key in sorted(selected_by_xref.keys()):
            c = selected_by_xref[key]
            c["pageObj"].delete_annot(c["annot"])
            label_id = c["id"] or c["nm"] or c["name"] or c["xrefId"]
            deleted_ids.append(label_id)
            deleted_xref_ids.append(c["xrefId"])
            if key in paired_xrefs:
                paired_deleted_ids.append(label_id)

        if deleted_ids:
            tmp_path = save_doc_atomic(doc, file_path, garbage=1)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
        else:
            doc.close()

        return {
            "ok": True,
            "deletedCount": len(deleted_ids),
            "deletedIds": deleted_ids,
            "deletedXrefIds": deleted_xref_ids,
            **({"pairedDeletedIds": paired_deleted_ids} if paired_deleted_ids else {}),
            **({"pairingAnomalies": pairing_anomalies} if pairing_anomalies else {}),
        }
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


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

    # Also scan character-level rawdict to catch trailing visible text inside the SAME span
    try:
        rd = page.get_text("rawdict") or {}
        for b in rd.get("blocks", []):
            if b.get("type") != 0:
                continue
            for ln in b.get("lines", []):
                lrect = fitz.Rect(ln.get("bbox", [0, 0, 0, 0]))
                if not (lrect.y0 <= cy <= lrect.y1 or rect_area(lrect & target_rect) > 0):
                    continue
                for sp in ln.get("spans", []):
                    for ch in sp.get("chars") or []:
                        c_str = str(ch.get("c") or "")
                        if not c_str.strip():
                            continue
                        cbb = ch.get("bbox")
                        if not cbb or len(cbb) < 4:
                            continue
                        cx0 = float(cbb[0])
                        cx1 = float(cbb[2])
                        cy0 = float(cbb[1])
                        cy1 = float(cbb[3])
                        if cy1 < target_rect.y0 or cy0 > target_rect.y1:
                            continue
                        if cx0 >= target_rect.x1 - 0.5 and (cx0 + cx1) * 0.5 > target_rect.x1:
                            if next_right_x0 is None or cx0 < next_right_x0:
                                next_right_x0 = cx0
    except Exception:
        pass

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
    target = content_rect_to_pixmap_clip(page, clip_rect) if clip_rect is not None else page.rect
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
    edits = req.get("edits")
    dry_run, dr_err = parse_strict_bool(req, "dryRun", False)
    if dr_err or dry_run is None:
        return {"ok": False, "error": dr_err or "dryRun 必须为布尔值"}
    if not isinstance(edits, list) or len(edits) == 0:
        return {"ok": False, "error": "edits 必须是非空数组"}

    valid_ops = {"replace", "delete", "insert"}
    valid_modes = {"auto", "inline", "block"}
    valid_aligns = {"left", "center", "right", "justify"}
    valid_positions = {"above", "below", "right"}

    doc = open_pdf_or_raise(file_path)
    results: List[Dict[str, Any]] = []
    warnings: List[str] = []
    preview_targets: List[Tuple[int, fitz.Rect, str]] = []
    applied_count = 0

    try:
        total = len(doc)
        # Phase 0: strictly validate EVERY edit item upfront (zero partial writes on malformed requests)
        validated_by_page: Dict[int, List[Dict[str, Any]]] = {}
        validation_errors: List[Dict[str, Any]] = []

        for idx, ed in enumerate(edits):
            if not isinstance(ed, dict):
                validation_errors.append({"index": idx, "ok": False, "error": "修改项必须是对象"})
                continue

            page_num, pg_err = parse_strict_int(ed, "page", required=True, min_val=1, max_val=total)
            if pg_err or page_num is None:
                validation_errors.append({"index": idx, "ok": False, "page": ed.get("page"), "error": pg_err or f"页码超出范围 (1–{total})"})
                continue

            raw_op = ed.get("operation")
            if raw_op is None:
                op = "replace"
            elif isinstance(raw_op, str) and raw_op.strip().lower() in valid_ops:
                op = raw_op.strip().lower()
            else:
                validation_errors.append({
                    "index": idx,
                    "ok": False,
                    "page": page_num,
                    "operation": raw_op,
                    "error": f"不支持的操作类型 operation={raw_op!r}，仅支持 replace / delete / insert",
                })
                continue

            raw_new = ed.get("newText")
            if op in ("replace", "insert"):
                if not isinstance(raw_new, str) or not raw_new.strip():
                    validation_errors.append({
                        "index": idx,
                        "ok": False,
                        "page": page_num,
                        "operation": op,
                        "error": f"{op} 操作必须提供非空的 newText 字符串（若需删除原文请显式使用 operation='delete'）",
                    })
                    continue
                new_text = raw_new
            else:
                new_text = ""

            occ, occ_err = parse_strict_int(ed, "occurrence", default=None, min_val=0)
            if occ_err:
                validation_errors.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": occ_err})
                continue

            all_occ, all_occ_err = parse_strict_bool(ed, "allOccurrences", False)
            if all_occ_err or all_occ is None:
                validation_errors.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": all_occ_err or "allOccurrences 必须为布尔值"})
                continue

            allow_shrink, shrink_err = parse_strict_bool(ed, "allowShrinkToFit", True)
            if shrink_err or allow_shrink is None:
                validation_errors.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": shrink_err or "allowShrinkToFit 必须为布尔值"})
                continue

            mode = str(ed.get("mode") if ed.get("mode") is not None else "auto").strip().lower()
            if mode not in valid_modes:
                validation_errors.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": f"不支持的排版模式 mode={mode!r}"})
                continue

            align = str(ed.get("align") if ed.get("align") is not None else "left").strip().lower()
            if align not in valid_aligns:
                validation_errors.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": f"不支持的对齐方式 align={align!r}"})
                continue

            position = str(ed.get("position") if ed.get("position") is not None else "below").strip().lower()
            if op == "insert" and position not in valid_positions:
                validation_errors.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": f"不支持的插入位置 position={position!r}"})
                continue

            req_font_size = ed.get("fontSize")
            if req_font_size is not None and (not is_strict_number(req_font_size) or float(req_font_size) <= 0):
                validation_errors.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": f"fontSize={req_font_size!r} 必须为正数"})
                continue

            search_text = str(ed.get("searchText") or "").strip() if ed.get("searchText") is not None else ""
            raw_rect = ed.get("rect")
            validated_rect: Optional[fitz.Rect] = None
            rect_partial_oob = False
            if raw_rect is not None:
                validated_rect, rect_err, rect_partial_oob = validate_page_rect(raw_rect, page_content_rect(doc[page_num - 1]), "rect")
                if rect_err or validated_rect is None:
                    validation_errors.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": rect_err or "rect 无效"})
                    continue

            if validated_rect is None and not search_text:
                validation_errors.append({
                    "index": idx,
                    "ok": False,
                    "page": page_num,
                    "operation": op,
                    "error": f"{op} 操作需要提供 searchText 或有效的 rect",
                })
                continue

            validated_by_page.setdefault(page_num, []).append({
                "idx": idx,
                "ed": ed,
                "pageNum": page_num,
                "op": op,
                "searchText": search_text,
                "newText": new_text,
                "occurrence": occ,
                "allOccurrences": all_occ,
                "mode": mode,
                "align": align,
                "position": position,
                "allowShrink": allow_shrink,
                "reqFontSize": req_font_size,
                "reqColor": parse_hex_color(str(ed.get("color") or "")),
                "reqFontFamily": str(ed.get("fontFamily") or ""),
                "validatedRect": validated_rect,
                "rectPartialOob": rect_partial_oob,
            })

        if validation_errors:
            doc.close()
            first_err = validation_errors[0]
            return {
                "ok": False,
                "dryRun": dry_run,
                "appliedCount": 0,
                "results": validation_errors,
                "warnings": warnings,
                "previews": [],
                "error": f"第 {first_err['index'] + 1} 项修改参数校验失败：{first_err['error']}",
            }

        # Phase 1: locate ALL targets across ALL pages, verify consistency, check overlaps/conflicts BEFORE ANY MUTATION!
        prepared_by_page: Dict[int, List[Dict[str, Any]]] = {}
        locate_errors: List[Dict[str, Any]] = []
        conflict_errors: List[Dict[str, Any]] = []

        for page_num, page_edits in validated_by_page.items():
            page = doc[page_num - 1]
            page_prepared: List[Dict[str, Any]] = []

            for spec in page_edits:
                idx = spec["idx"]
                ed = spec["ed"]
                op = spec["op"]
                search_text = spec["searchText"]
                occ = spec["occurrence"]
                all_occ = spec["allOccurrences"]
                validated_rect: Optional[fitz.Rect] = spec["validatedRect"]

                if spec["rectPartialOob"] and validated_rect is not None:
                    warnings.append(
                        f"第 {page_num} 页第 {idx + 1} 项矩形 {rect_to_list(validated_rect)} 部分超出页面裁切边界，已按页内交集处理。"
                    )

                targets: List[Tuple[fitz.Rect, List[fitz.Quad]]] = []
                if op == "insert":
                    if validated_rect is not None:
                        clipped_r = validated_rect & page.rect
                        if search_text:
                            groups = find_text_quad_groups_on_page(page, search_text)
                            if not groups or not any(rects_meaningfully_overlap(quads_to_bounding_rect(g), clipped_r) for g in groups):
                                locate_errors.append({
                                    "index": idx,
                                    "ok": False,
                                    "page": page_num,
                                    "operation": op,
                                    "error": f"rect 与锚点文本「{search_text[:40]}」位置不一致",
                                })
                                continue
                        targets.append((clipped_r, []))
                    else:
                        groups = find_text_quad_groups_on_page(page, search_text)
                        if not groups:
                            locate_errors.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": f"未在锚点页找到「{search_text[:40]}」"})
                            continue
                        raw_anchor = ed.get("anchorRect")
                        if isinstance(raw_anchor, list) and len(raw_anchor) == 4:
                            anchor_group = pick_group_by_anchor(groups, raw_anchor)
                        else:
                            chosen_occ = 0 if occ is None else occ
                            if chosen_occ < 0 or chosen_occ >= len(groups):
                                locate_errors.append({
                                    "index": idx,
                                    "ok": False,
                                    "page": page_num,
                                    "operation": op,
                                    "occurrence": chosen_occ,
                                    "matchCount": len(groups),
                                    "error": f"匹配序号 occurrence={chosen_occ} 超出范围（第 {page_num} 页共命中 {len(groups)} 处，有效范围 0–{len(groups) - 1}）",
                                })
                                continue
                            anchor_group = groups[chosen_occ]
                        anchor = quads_to_bounding_rect(anchor_group)
                        pos = spec["position"]
                        if pos == "above":
                            ins_rect = fitz.Rect(anchor.x0, max(12, anchor.y0 - 24), min(page.rect.width - 24, max(anchor.x1, anchor.x0 + 180)), max(30, anchor.y0 - 2))
                        elif pos == "right":
                            ins_rect = fitz.Rect(min(page.rect.width - 60, anchor.x1 + 8), anchor.y0, page.rect.width - 24, max(anchor.y1 + 4, anchor.y0 + 22))
                        else:
                            ins_rect = fitz.Rect(anchor.x0, min(page.rect.height - 28, anchor.y1 + 4), min(page.rect.width - 24, max(anchor.x1, anchor.x0 + 240)), min(page.rect.height - 12, anchor.y1 + 40))
                        targets.append((ins_rect, []))
                else:
                    if validated_rect is not None:
                        clipped_r = validated_rect & page.rect
                        if search_text:
                            groups = find_text_quad_groups_on_page(page, search_text)
                            matching_in_rect = [
                                g for g in groups if rects_meaningfully_overlap(quads_to_bounding_rect(g), clipped_r)
                            ]
                            if not matching_in_rect:
                                locate_errors.append({
                                    "index": idx,
                                    "ok": False,
                                    "page": page_num,
                                    "operation": op,
                                    "error": f"指定的 rect {rect_to_list(clipped_r)} 内未包含 searchText「{search_text[:40]}」，已拒绝执行",
                                })
                                continue
                            targets.append((quads_to_bounding_rect(matching_in_rect[0]), matching_in_rect[0]))
                        else:
                            region_text = (page.get_text("text", clip=clipped_r) or "").strip()
                            if op == "delete" and not region_text:
                                locate_errors.append({
                                    "index": idx,
                                    "ok": False,
                                    "page": page_num,
                                    "operation": op,
                                    "error": f"指定矩形区域 {rect_to_list(clipped_r)} 内没有可删除的文本内容，已拒绝执行",
                                })
                                continue
                            targets.append((clipped_r, [clipped_r.quad]))
                    else:
                        groups = find_text_quad_groups_on_page(page, search_text)
                        if not groups:
                            locate_errors.append({"index": idx, "ok": False, "page": page_num, "operation": op, "error": f"在第 {page_num} 页未找到「{search_text[:60]}」"})
                            continue
                        if all_occ:
                            if occ is not None:
                                locate_errors.append({
                                    "index": idx,
                                    "ok": False,
                                    "page": page_num,
                                    "operation": op,
                                    "error": "allOccurrences=true 时不能同时指定 occurrence",
                                })
                                continue
                            for g in groups:
                                targets.append((quads_to_bounding_rect(g), g))
                        else:
                            raw_anchor = ed.get("anchorRect")
                            if isinstance(raw_anchor, list) and len(raw_anchor) == 4:
                                chosen = pick_group_by_anchor(groups, raw_anchor)
                            else:
                                chosen_occ = 0 if occ is None else occ
                                if chosen_occ < 0 or chosen_occ >= len(groups):
                                    locate_errors.append({
                                        "index": idx,
                                        "ok": False,
                                        "page": page_num,
                                        "operation": op,
                                        "occurrence": chosen_occ,
                                        "matchCount": len(groups),
                                        "error": f"匹配序号 occurrence={chosen_occ} 超出范围（第 {page_num} 页共命中 {len(groups)} 处，有效范围 0–{len(groups) - 1}）",
                                    })
                                    continue
                                chosen = groups[chosen_occ]
                            targets.append((quads_to_bounding_rect(chosen), chosen))

                captured: List[Dict[str, Any]] = []
                for trect, tquads in targets:
                    style = inspect_target_style(page, trect)
                    bg_rgb = sample_background_color(page, trect)
                    captured.append({"rect": trect, "quads": tquads, "style": style, "bg": bg_rgb})

                page_prepared.append({
                    **spec,
                    "captured": captured,
                })

            # Conflict & idempotent deduplication check on this page
            accepted: List[Dict[str, Any]] = []
            for item in page_prepared:
                is_exact_dup = False
                has_conflict = False
                item_rects = [cap["rect"] for cap in item["captured"]]
                for existing in accepted:
                    ex_rects = [cap["rect"] for cap in existing["captured"]]
                    overlapping_pair = None
                    for ir in item_rects:
                        for er in ex_rects:
                            if rects_meaningfully_overlap(ir, er):
                                overlapping_pair = (ir, er)
                                break
                        if overlapping_pair:
                            break
                    if not overlapping_pair:
                        continue

                    # Overlapping targets found: identical operation -> idempotent dedup; different -> conflict!
                    same_target_set = (
                        len(item_rects) == len(ex_rects)
                        and all(
                            abs(a.x0 - b.x0) <= 1.0
                            and abs(a.y0 - b.y0) <= 1.0
                            and abs(a.x1 - b.x1) <= 1.0
                            and abs(a.y1 - b.y1) <= 1.0
                            for a, b in zip(item_rects, ex_rects)
                        )
                    )
                    same_op_and_payload = (
                        item["op"] == existing["op"]
                        and item["newText"] == existing["newText"]
                        and item["reqFontSize"] == existing["reqFontSize"]
                        and item["reqColor"] == existing["reqColor"]
                        and item["reqFontFamily"] == existing["reqFontFamily"]
                    )
                    if same_target_set and same_op_and_payload:
                        is_exact_dup = True
                        warnings.append(
                            f"第 {page_num} 页第 {item['idx'] + 1} 项与第 {existing['idx'] + 1} 项为重复相同修改，已按幂等去重。"
                        )
                        break
                    else:
                        has_conflict = True
                        conflict_errors.append({
                            "page": page_num,
                            "editIndices": [existing["idx"], item["idx"]],
                            "existingOp": existing["op"],
                            "existingNewText": existing["newText"][:80],
                            "conflictingOp": item["op"],
                            "conflictingNewText": item["newText"][:80],
                            "rect": rect_to_list(overlapping_pair[0]),
                            "error": (
                                f"第 {page_num} 页存在目标区域重叠的冲突修改（第 {existing['idx'] + 1} 项与第 {item['idx'] + 1} 项），"
                                "已中止写入，请确认保留哪一项修改。"
                            ),
                        })
                        break

                if not has_conflict and not is_exact_dup:
                    accepted.append(item)

            if accepted:
                prepared_by_page[page_num] = accepted

        if conflict_errors:
            doc.close()
            first_c = conflict_errors[0]
            return {
                "ok": False,
                "conflict": True,
                "dryRun": dry_run,
                "appliedCount": 0,
                "conflicts": conflict_errors,
                "results": locate_errors,
                "warnings": warnings,
                "previews": [],
                "error": first_c["error"],
            }

        if locate_errors:
            doc.close()
            first_le = locate_errors[0]
            return {
                "ok": False,
                "dryRun": dry_run,
                "appliedCount": 0,
                "results": locate_errors,
                "warnings": warnings,
                "previews": [],
                "error": first_le["error"],
            }

        # Phase 2 & 3: execute redactions and text placement cleanly per page
        layout_failures: List[Dict[str, Any]] = []
        for page_num, prepared in prepared_by_page.items():
            page = doc[page_num - 1]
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

                            crect = page_content_rect(page)
                            right_limit = (
                                (style["nextRightX0"] - 3.0)
                                if style["nextRightX0"] is not None
                                else (crect.x1 - 24.0)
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

                        crect = page_content_rect(page)
                        verify_box = fitz.Rect(trect)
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
                            verify_box = fitz.Rect(
                                max(crect.x0, trect.x0 - 4.0),
                                max(crect.y0, min(trect.y0, by - used_fs * 1.3) - 4.0),
                                min(crect.x1, max(trect.x1, trect.x0 + max(trect.width, used_fs * len(new_text) + 20.0)) + 6.0),
                                min(crect.y1, max(trect.y1, by + used_fs * 0.5) + 4.0),
                            )
                        else:
                            placed_mode = "block"
                            box_right = (
                                min(crect.x1 - 18.0, style["nextRightX0"] - 3.0)
                                if (style["nextRightX0"] is not None and len(tquads) <= 1)
                                else max(trect.x1, min(crect.x1 - 24.0, trect.x0 + max(trect.width, 180)))
                            )
                            box_bottom = min(crect.y1 - 14.0, max(trect.y1 + fs * 1.6, trect.y0 + fs * 2.2))
                            box_rect = fitz.Rect(trect.x0, max(crect.y0, trect.y0 - 1.0), box_right, box_bottom)
                            verify_box = fitz.Rect(
                                max(crect.x0, box_rect.x0 - 2.0),
                                max(crect.y0, box_rect.y0 - 2.0),
                                min(crect.x1, box_rect.x1 + 2.0),
                                min(crect.y1, box_rect.y1 + 2.0),
                            )
                            spare_h, scale = insert_htmlbox_with_font(
                                page,
                                box_rect,
                                new_text,
                                font_path=font_path,
                                font_size=fs,
                                color_rgb=color_rgb,
                                align=align,
                                line_height=1.25,
                            )
                            if scale is not None and scale < 0.88:
                                warnings.append(
                                    f"第 {page_num} 页多行替换文本自动缩放至 {int(round(scale * 100))}% 以适配文本框，建议查看预览图确认可读性。"
                                )
                            if spare_h is not None and spare_h < 0:
                                warnings.append(f"第 {page_num} 页替换框空间不足，部分文字可能被截断。")

                        # Verify new text is actually readable in the rendered page before committing to disk
                        readback_raw = (page.get_text("text", clip=verify_box) or "").strip()
                        norm_new = normalize_for_match(new_text)
                        norm_rb = normalize_for_match(readback_raw)
                        probe_token = norm_new[: min(12, len(norm_new))]
                        visibility_ok = (probe_token in norm_rb) if probe_token else bool(readback_raw)
                        if not visibility_ok:
                            layout_failures.append({
                                "index": idx,
                                "ok": False,
                                "page": page_num,
                                "operation": op,
                                "error": f"第 {page_num} 页新文本排版落点核验失败（区域内未检出新写入文字），已中止提交以保留原文",
                            })
                            continue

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
                                "visibilityVerified": True,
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

        if layout_failures:
            doc.close()
            return {
                "ok": False,
                "dryRun": dry_run,
                "appliedCount": 0,
                "results": layout_failures,
                "warnings": warnings,
                "previews": [],
                "error": layout_failures[0]["error"],
            }

        # Render local visual previews BEFORE closing doc
        previews: List[Dict[str, Any]] = []
        if applied_count > 0:
            orig_doc: Optional[fitz.Document] = None
            if dry_run:
                try:
                    orig_doc = open_pdf_or_raise(file_path)
                except Exception:
                    orig_doc = None
            try:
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
                    if dry_run and orig_doc is not None and pno1 - 1 < len(orig_doc):
                        before_img = render_region_png_base64(orig_doc[pno1 - 1], clip_rect=clip, dpi=150)
                        before_img["label"] = f"第 {pno1} 页修改前"
                        previews.append(before_img)
                    after_img = render_region_png_base64(page, clip_rect=clip, dpi=150)
                    after_img["label"] = f"第 {pno1} 页修改后（预览）" if dry_run else label
                    previews.append(after_img)
            finally:
                if orig_doc is not None:
                    try:
                        orig_doc.close()
                    except Exception:
                        pass

            if not dry_run:
                tmp_path = save_doc_atomic(doc, file_path)
                doc.close()
                finalize_atomic_replace(tmp_path, file_path)
            else:
                doc.close()
        else:
            doc.close()

        return {
            "ok": applied_count > 0,
            "dryRun": dry_run,
            "appliedCount": applied_count,
            "results": results,
            "warnings": warnings,
            "previews": previews[:4],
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
    page_num, pg_err = parse_strict_int(req, "page", default=1, min_val=1)
    if pg_err or page_num is None:
        return {"ok": False, "error": pg_err or "page 必须为 >= 1 的整数"}
    dpi, dpi_err = parse_strict_int(req, "dpi", default=150, min_val=72, max_val=250)
    if dpi_err or dpi is None:
        return {"ok": False, "error": dpi_err or "dpi 必须为 72–250 的整数"}
    raw_rect = req.get("rect")
    crop_norm = req.get("cropNormalized")

    doc = open_pdf_or_raise(file_path)
    try:
        if page_num < 1 or page_num > len(doc):
            return {"ok": False, "error": f"页码超出范围 (1–{len(doc)})"}
        page = doc[page_num - 1]
        clip: Optional[fitz.Rect] = None
        if raw_rect is not None:
            valid_r, r_err, _ = validate_page_rect(raw_rect, page.rect, "rect")
            if r_err or valid_r is None:
                return {"ok": False, "error": r_err or "rect 参数无效"}
            clip = valid_r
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


def _extract_booktabs_tables(
    page: fitz.Page,
) -> Tuple[List[Tuple[fitz.Rect, List[List[str]]]], List[fitz.Rect]]:
    """Detect three-line academic (booktabs) tables using horizontal drawing rules (strokes or thin filled rects) + vertical whitespace gutters.
    Returns (extracted_tables, empty_rule_regions_for_visual_hint).
    """
    segs: List[Tuple[float, float, float]] = []
    crect = page_content_rect(page)
    page_y0 = float(crect.y0)
    page_y1 = float(crect.y1)
    y_min_bound = page_y0 + 18.0
    y_max_bound = page_y1 - 18.0

    def maybe_add_hrule(x0: float, x1: float, y0: float, y1: float) -> None:
        lx0, lx1 = (x0, x1) if x0 <= x1 else (x1, x0)
        ly0, ly1 = (y0, y1) if y0 <= y1 else (y1, y0)
        w = lx1 - lx0
        h = ly1 - ly0
        if w >= 10.0 and h <= 3.2 and ly0 > y_min_bound and ly1 < y_max_bound:
            segs.append((lx0, lx1, (ly0 + ly1) * 0.5))

    for dr in page.get_drawings() or []:
        r = dr.get("rect")
        added_from_items = False
        items = dr.get("items") or []
        for it in items:
            if not it:
                continue
            op = it[0]
            if op == "l" and len(it) >= 3:
                p1, p2 = it[1], it[2]
                if abs(float(p1.y) - float(p2.y)) <= 1.8 and abs(float(p2.x) - float(p1.x)) >= 10.0:
                    maybe_add_hrule(float(p1.x), float(p2.x), float(p1.y), float(p2.y))
                    added_from_items = True
            elif op == "re" and len(it) >= 2:
                rr = it[1]
                if float(rr.width) >= 10.0 and float(rr.height) <= 3.2:
                    maybe_add_hrule(float(rr.x0), float(rr.x1), float(rr.y0), float(rr.y1))
                    added_from_items = True
            elif op == "qu" and len(it) >= 2:
                qr = it[1].rect
                if float(qr.width) >= 10.0 and float(qr.height) <= 3.2:
                    maybe_add_hrule(float(qr.x0), float(qr.x1), float(qr.y0), float(qr.y1))
                    added_from_items = True
        if not added_from_items and r is not None:
            maybe_add_hrule(float(r.x0), float(r.x1), float(r.y0), float(r.y1))
    if not segs:
        return [], []
    segs.sort(key=lambda s: (round(s[2], 1), s[0]))
    merged_rules: List[Tuple[float, float, float]] = []
    for x0, x1, y in segs:
        placed = False
        for i, (mx0, mx1, my) in enumerate(merged_rules):
            if abs(y - my) <= 2.2 and x0 <= mx1 + 14.0 and x1 >= mx0 - 14.0:
                merged_rules[i] = (min(mx0, x0), max(mx1, x1), (my + y) * 0.5)
                placed = True
                break
        if not placed:
            merged_rules.append((x0, x1, y))
    wide_rules = [r for r in merged_rules if (r[1] - r[0]) >= 60.0]
    if len(wide_rules) < 3:
        return [], []
    wide_rules.sort(key=lambda r: (r[2], r[0]))
    dedup: List[Tuple[float, float, float]] = []
    for r in wide_rules:
        if any(abs(r[2] - d[2]) <= 3.0 and abs(r[0] - d[0]) <= 6.0 and abs(r[1] - d[1]) <= 6.0 for d in dedup):
            continue
        dedup.append(r)

    clusters: List[Dict[str, Any]] = []
    for rx0, rx1, ry in dedup:
        placed = False
        for cl in clusters:
            if (
                abs(rx0 - cl["x0"]) <= 18.0
                and abs(rx1 - cl["x1"]) <= 18.0
                and 6.0 <= (ry - cl["ys"][-1]) <= 420.0
            ):
                cl["ys"].append(ry)
                cl["x0"] = min(cl["x0"], rx0)
                cl["x1"] = max(cl["x1"], rx1)
                placed = True
                break
        if not placed:
            clusters.append({"x0": rx0, "x1": rx1, "ys": [ry]})

    valid_clusters = [cl for cl in clusters if len(cl["ys"]) >= 3]
    # Drop nested/inner sub-clusters (e.g., partial midrules inside an outer booktabs table)
    filtered_clusters: List[Dict[str, Any]] = []
    for i, cl in enumerate(valid_clusters):
        r_i = fitz.Rect(cl["x0"] - 2.0, cl["ys"][0] - 1.0, cl["x1"] + 2.0, cl["ys"][-1] + 1.0)
        area_i = max(1.0, r_i.width * r_i.height)
        is_nested = False
        for j, other in enumerate(valid_clusters):
            if i == j:
                continue
            r_j = fitz.Rect(other["x0"] - 2.0, other["ys"][0] - 1.0, other["x1"] + 2.0, other["ys"][-1] + 1.0)
            area_j = max(1.0, r_j.width * r_j.height)
            if area_j <= area_i:
                continue
            inter = r_i & r_j
            if not inter.is_empty and (inter.width * inter.height) / area_i >= 0.7:
                is_nested = True
                break
        if not is_nested:
            filtered_clusters.append(cl)

    tables: List[Tuple[fitz.Rect, List[List[str]]]] = []
    empty_rule_regions: List[fitz.Rect] = []
    page_words = page.get_text("words") or []
    for cl in filtered_clusters:
        tx0, tx1, ty0, ty1 = cl["x0"] - 2.0, cl["x1"] + 2.0, cl["ys"][0] - 1.0, cl["ys"][-1] + 1.0
        bbox = fitz.Rect(tx0, ty0, tx1, ty1)
        words = [
            w for w in page_words
            if float(w[0]) >= tx0 - 2.0
            and float(w[2]) <= tx1 + 2.0
            and float(w[1]) >= ty0 - 2.0
            and float(w[3]) <= ty1 + 2.0
        ]
        if len(words) < 4:
            if bbox.width >= 100.0 and bbox.height >= 24.0:
                empty_rule_regions.append(bbox)
            continue
        med_h = statistics.median([float(w[3]) - float(w[1]) for w in words]) if words else 9.0
        words.sort(key=lambda w: ((float(w[1]) + float(w[3])) * 0.5, float(w[0])))
        rows_w: List[Dict[str, Any]] = []
        for w in words:
            wcy = (float(w[1]) + float(w[3])) * 0.5
            if rows_w and abs(wcy - rows_w[-1]["cy"]) <= max(3.5, med_h * 0.55):
                rows_w[-1]["words"].append(w)
                rows_w[-1]["cy"] = statistics.mean([(float(x[1]) + float(x[3])) * 0.5 for x in rows_w[-1]["words"]])
            else:
                rows_w.append({"cy": wcy, "words": [w]})
        if len(rows_w) < 2:
            continue
        hdr_y = cl["ys"][1]
        data_rows = [r for r in rows_w if r["cy"] >= hdr_y] or rows_w[1:]
        span = int(tx1 - tx0) + 1
        if span <= 4:
            continue
        occ = [0] * span
        for r in data_rows:
            for w in r["words"]:
                a = max(0, int(float(w[0]) - tx0))
                b = min(span - 1, int(float(w[2]) - tx0))
                for x in range(a, b + 1):
                    occ[x] += 1

        def find_col_ranges(min_occ: int, min_gap: int) -> List[Tuple[float, float]]:
            ranges: List[Tuple[float, float]] = []
            in_col = False
            c_start = 0
            gap = 0
            for x, v in enumerate(occ):
                if v >= min_occ:
                    if not in_col:
                        c_start = x
                        in_col = True
                    gap = 0
                elif in_col:
                    gap += 1
                    if gap >= min_gap:
                        ranges.append((tx0 + c_start, tx0 + x - gap + 1))
                        in_col = False
            if in_col:
                ranges.append((tx0 + c_start, tx0 + span - 1))
            return ranges

        col_ranges = find_col_ranges(1, 3)
        # If enough body rows exist, filter out 1-row spanning sub-headers (e.g. "Dense residential")
        # that bridge true column gutters in multi-tier academic tables.
        if len(data_rows) >= 5:
            refined = find_col_ranges(2, 2)
            if len(refined) > len(col_ranges) and len(refined) <= 20:
                col_ranges = refined
        if len(col_ranges) < 2:
            continue
        splits = [tx0] + [(col_ranges[i][1] + col_ranges[i + 1][0]) * 0.5 for i in range(len(col_ranges) - 1)] + [tx1]

        def assign_row(wlist: List[Any]) -> List[str]:
            cells: List[List[str]] = [[] for _ in range(len(col_ranges))]
            for w in sorted(wlist, key=lambda item: float(item[0])):
                wcx = (float(w[0]) + float(w[2])) * 0.5
                ci = 0
                for k in range(len(splits) - 1):
                    if wcx >= splits[k]:
                        ci = k
                cells[ci].append(str(w[4]))
            return [" ".join(c).strip() for c in cells]

        hdr_rows = [r for r in rows_w if r["cy"] < hdr_y]
        grid: List[List[str]] = []
        if hdr_rows:
            merged_hdr = [""] * len(col_ranges)
            for hr in hdr_rows:
                assigned = assign_row(hr["words"])
                for ci, val in enumerate(assigned):
                    if val:
                        merged_hdr[ci] = (merged_hdr[ci] + " " + val).strip() if merged_hdr[ci] else val
            if any(merged_hdr):
                grid.append(merged_hdr)
        for r in data_rows:
            grid.append(assign_row(r["words"]))
        # Prune columns that are completely empty across header and body
        keep_cols = [ci for ci in range(len(col_ranges)) if any(row[ci] for row in grid)]
        if len(keep_cols) < 2:
            continue
        if len(keep_cols) < len(col_ranges):
            grid = [[row[ci] for ci in keep_cols] for row in grid]
        total_cells = len(grid) * len(keep_cols)
        non_empty = sum(1 for row in grid for c in row if c)
        if total_cells == 0 or (non_empty / float(total_cells)) < 0.30:
            continue
        tables.append((bbox, grid))
    return tables, empty_rule_regions


def _bbox_overlap_ratio(a: fitz.Rect, b: fitz.Rect) -> float:
    inter = a & b
    if inter.is_empty:
        return 0.0
    inter_area = float(inter.width * inter.height)
    min_area = max(1.0, min(float(a.width * a.height), float(b.width * b.height)))
    return inter_area / min_area


def cmd_extract_tables(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        if total == 0:
            return {"ok": True, "pageCount": 0, "startPage": 0, "endPage": 0, "tableCount": 0, "tables": []}
        sp, sp_err = parse_strict_int(req, "startPage", default=1, min_val=1, max_val=total)
        if sp_err or sp is None:
            return {"ok": False, "error": sp_err or f"startPage 超出范围 (1–{total})"}
        ep, ep_err = parse_strict_int(req, "endPage", default=sp, min_val=1, max_val=total)
        if ep_err or ep is None:
            return {"ok": False, "error": ep_err or f"endPage 超出范围 (1–{total})"}
        if ep < sp:
            return {"ok": False, "error": f"endPage ({ep}) 不能小于 startPage ({sp})"}
        if ep - sp + 1 > 10:
            ep = sp + 9

        tables_out: List[Dict[str, Any]] = []
        visual_hints: List[Dict[str, Any]] = []
        for pno1 in range(sp, ep + 1):
            page = doc[pno1 - 1]
            if not hasattr(page, "find_tables"):
                return {"ok": False, "error": "当前 PyMuPDF 版本不支持 find_tables()"}
            tf = page.find_tables()
            raw_tables = list(tf.tables or [])
            ft_entries: List[Tuple[fitz.Rect, List[List[str]]]] = []
            for tbl in raw_tables:
                raw_rows = tbl.extract() or []
                clean_rows = [
                    [re.sub(r"\s+", " ", (str(cell) if cell is not None else "").replace("\u00a0", " ")).strip() for cell in row]
                    for row in raw_rows
                ]
                if clean_rows:
                    ft_entries.append((fitz.Rect(tbl.bbox), clean_rows))

            # Always run academic booktabs detector too so pages mixing bordered & three-line tables
            # (or tables whose internal columns lack vertical lines) are fully recovered.
            bt_tables, empty_rule_regions = _extract_booktabs_tables(page)

            chosen: List[Tuple[fitz.Rect, List[List[str]]]] = []
            used_ft: set = set()
            for bt_bbox, bt_rows in bt_tables:
                bt_cols = max((len(r) for r in bt_rows), default=0)
                overlapping_ft_idxs = [
                    idx for idx, (ft_bbox, _) in enumerate(ft_entries)
                    if _bbox_overlap_ratio(bt_bbox, ft_bbox) >= 0.35
                ]
                if not overlapping_ft_idxs:
                    chosen.append((bt_bbox, bt_rows))
                else:
                    max_ft_cols = max(
                        (max((len(r) for r in ft_entries[idx][1]), default=0) for idx in overlapping_ft_idxs),
                        default=0,
                    )
                    # Prefer unified booktabs extraction when it recovers split fragments or separates
                    # whitespace-delimited columns that vertical-line find_tables merged together.
                    if len(overlapping_ft_idxs) > 1 or bt_cols > max_ft_cols:
                        chosen.append((bt_bbox, bt_rows))
                        used_ft.update(overlapping_ft_idxs)

            for idx, entry in enumerate(ft_entries):
                if idx not in used_ft:
                    chosen.append(entry)

            if not chosen:
                # Fallback 2: PyMuPDF lines_strict + text strategy
                try:
                    tf_fb = page.find_tables(horizontal_strategy="lines_strict", vertical_strategy="text")
                    fb_tables = list(tf_fb.tables or [])
                except Exception:
                    fb_tables = []
                for tbl in fb_tables:
                    raw_rows = tbl.extract() or []
                    clean_rows = [
                        [re.sub(r"\s+", " ", (str(cell) if cell is not None else "").replace("\u00a0", " ")).strip() for cell in row]
                        for row in raw_rows
                    ]
                    row_count = len(clean_rows)
                    col_count = max((len(r) for r in clean_rows), default=0)
                    t_bbox = fitz.Rect(tbl.bbox)
                    total_cells = sum(len(r) for r in clean_rows)
                    non_empty = sum(1 for r in clean_rows for c in r if c)
                    if (
                        row_count < 2
                        or col_count < 2
                        or t_bbox.width < 80
                        or t_bbox.height < 24
                        or total_cells == 0
                        or (non_empty / float(total_cells)) < 0.35
                    ):
                        continue
                    chosen.append((t_bbox, clean_rows))

            chosen.sort(key=lambda item: (round(float(item[0].y0), 1), round(float(item[0].x0), 1)))
            for t_idx, (t_bbox, clean_rows) in enumerate(chosen):
                tables_out.append(
                    {
                        "page": pno1,
                        "tableIndex": t_idx,
                        "rowCount": len(clean_rows),
                        "colCount": max((len(r) for r in clean_rows), default=0),
                        "bbox": rect_to_list(t_bbox),
                        "rows": clean_rows,
                    }
                )

            if empty_rule_regions:
                for er in empty_rule_regions:
                    visual_hints.append(
                        {
                            "page": pno1,
                            "reason": "vector_outlined_table",
                            "bbox": rect_to_list(er),
                            "suggestion": "检测到三线表矢量框线但区域内无可选文字层（文字已转曲/描边），建议调用 pdf_render_page 渲染该区域识表。",
                        }
                    )
            elif not chosen and len(page.get_images() or []) > 0 and len(page.get_drawings() or []) <= 2:
                visual_hints.append(
                    {
                        "page": pno1,
                        "reason": "scanned_or_raster_page",
                        "suggestion": "该页为扫描/位图图像页，表格线位于位图中无法通过矢量抽表提取；请调用 pdf_render_page（视觉识表）或 pdf_ocr_pages。",
                    }
                )

        res: Dict[str, Any] = {
            "ok": True,
            "pageCount": total,
            "startPage": sp,
            "endPage": ep,
            "tableCount": len(tables_out),
            "tables": tables_out,
        }
        if visual_hints:
            res["visualHints"] = visual_hints
        return res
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

    new_page, np_err = parse_strict_bool(req, "newPage", False)
    if np_err or new_page is None:
        return {"ok": False, "error": np_err or "newPage 必须为布尔值"}
    page_num, pg_err = parse_strict_int(req, "page", default=1, min_val=1)
    if pg_err or page_num is None:
        return {"ok": False, "error": pg_err or "page 必须为 >= 1 的整数"}
    raw_rect = req.get("rect")

    doc = open_pdf_or_raise(file_path)
    try:
        if new_page:
            if page_num > len(doc) and len(doc) > 0:
                return {"ok": False, "error": f"页码超出范围 (1–{len(doc)})"}
            base_rect = doc[min(max(0, page_num - 1), len(doc) - 1)].rect if len(doc) > 0 else fitz.Rect(0, 0, 595, 842)
            insert_at = min(len(doc), max(0, page_num))
            page = doc.new_page(pno=insert_at, width=base_rect.width, height=base_rect.height)
            target_page_1 = insert_at + 1
        else:
            if page_num < 1 or page_num > len(doc):
                return {"ok": False, "error": f"页码超出范围 (1–{len(doc)})"}
            page = doc[page_num - 1]
            target_page_1 = page_num

        crect = page_content_rect(page)
        if raw_rect is not None:
            valid_r, r_err, _ = validate_page_rect(raw_rect, crect, "rect")
            if r_err or valid_r is None:
                return {"ok": False, "error": r_err or "rect 参数无效"}
            target_rect = valid_r
        else:
            margin = 48.0
            max_w = max(60.0, crect.width - margin * 2)
            max_h = max(60.0, crect.height - margin * 2)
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
            x0 = crect.x0 + (crect.width - w) / 2.0
            y0 = crect.y0 + (crect.height - h) / 2.0 if new_page else max(crect.y0 + margin, crect.y1 - h - margin)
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
    has_pages_arg = "pages" in req and req.get("pages") is not None
    raw_pages = req.get("pages")
    output_path = str(req.get("outputPath") or "").strip()

    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)

        if action == "rotate":
            valid_pages, pages_err = _validate_page_list(raw_pages, total, "pages")
            if pages_err or not valid_pages:
                return {"ok": False, "error": pages_err or "请指定要旋转的有效页码列表 pages"}
            raw_angle = 90 if ("angle" not in req or req.get("angle") is None) else req.get("angle")
            if not _is_strict_int(raw_angle) or raw_angle not in (90, 180, 270, -90, -180, -270):
                return {
                    "ok": False,
                    "error": f"无效的旋转角度 angle={raw_angle}，必须为 ±90 / ±180 / ±270（不能为 0）",
                }
            angle = int(raw_angle)
            for pno1 in valid_pages:
                page = doc[pno1 - 1]
                page.set_rotation((int(page.rotation or 0) + angle) % 360)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {"ok": True, "action": "rotate", "affectedPages": valid_pages, "angle": angle, "pageCount": total}

        if action == "delete_pages":
            valid_pages, pages_err = _validate_page_list(raw_pages, total, "pages")
            if pages_err or not valid_pages:
                return {"ok": False, "error": pages_err or "请指定要删除的有效页码列表 pages"}
            if len(valid_pages) >= total:
                return {"ok": False, "error": "不能删除 PDF 中的全部页面"}
            src_toc = doc.get_toc(simple=True) or []
            del_set = set(valid_pages)
            kept_pages = [p for p in range(1, total + 1) if p not in del_set]
            remapped_toc, dropped_bookmarks = remap_toc_for_pages(src_toc, kept_pages)
            for pno1 in reversed(valid_pages):
                doc.delete_page(pno1 - 1)
            if src_toc:
                doc.set_toc(remapped_toc)
            new_count = len(doc)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {
                "ok": True,
                "action": "delete_pages",
                "deletedPages": valid_pages,
                "pageCount": new_count,
                "bookmarksPreserved": len(remapped_toc),
                "bookmarksDropped": dropped_bookmarks,
            }

        if action == "extract_pages":
            valid_pages, pages_err = _validate_page_list(raw_pages, total, "pages")
            if pages_err or not valid_pages:
                return {"ok": False, "error": pages_err or "请指定要提取的有效页码列表 pages"}
            if not output_path:
                stem, ext = os.path.splitext(file_path)
                output_path = f"{stem}_extracted_{int(time.time())}{ext or '.pdf'}"
            final_out = ensure_unique_output_path(output_path, file_path)
            src_toc = doc.get_toc(simple=True) or []
            remapped_toc, dropped_bookmarks = remap_toc_for_pages(src_toc, valid_pages)
            out_doc = fitz.open()
            try:
                for pno1 in valid_pages:
                    out_doc.insert_pdf(doc, from_page=pno1 - 1, to_page=pno1 - 1)
                if remapped_toc:
                    out_doc.set_toc(remapped_toc)
                ext_save_kwargs: Dict[str, Any] = {"garbage": 3, "deflate": True}
                if getattr(doc, "_gemini_was_encrypted", False):
                    src_pw = get_request_password(file_path)
                    if src_pw:
                        ext_save_kwargs["encryption"] = fitz.PDF_ENCRYPT_AES_256
                        ext_save_kwargs["user_pw"] = src_pw
                        ext_save_kwargs["owner_pw"] = src_pw
                out_doc.save(final_out, **ext_save_kwargs)
            finally:
                out_doc.close()
            doc.close()
            return {
                "ok": True,
                "action": "extract_pages",
                "extractedPages": valid_pages,
                "outputPath": final_out,
                "pageCount": len(valid_pages),
                "sourceBookmarkCount": len(src_toc),
                "bookmarksPreserved": len(remapped_toc),
                "bookmarksDropped": dropped_bookmarks,
            }

        if action == "save_copy":
            if not output_path:
                stem, ext = os.path.splitext(file_path)
                output_path = f"{stem}_copy_{int(time.time())}{ext or '.pdf'}"
            final_out = ensure_unique_output_path(output_path, file_path)
            save_kwargs: Dict[str, Any] = {"garbage": 3, "deflate": True}
            if getattr(doc, "_gemini_was_encrypted", False):
                save_kwargs["encryption"] = fitz.PDF_ENCRYPT_KEEP
            doc.save(final_out, **save_kwargs)
            doc.close()
            return {"ok": True, "action": "save_copy", "outputPath": final_out, "pageCount": total}

        if action == "insert_blank":
            raw_after = total if ("afterPage" not in req or req.get("afterPage") is None) else req.get("afterPage")
            if not _is_strict_int(raw_after) or raw_after < 0 or raw_after > total:
                return {"ok": False, "error": f"无效的插入位置 afterPage={raw_after}（有效范围 0–{total}）"}
            after_page = int(raw_after)
            raw_count = 1 if ("count" not in req or req.get("count") is None) else req.get("count")
            if not _is_strict_int(raw_count) or raw_count < 1 or raw_count > 50:
                return {"ok": False, "error": f"插页数 count={raw_count} 无效，必须为 1 到 50 之间的整数"}
            count = int(raw_count)
            ref_idx = min(total - 1, max(0, after_page - 1)) if total > 0 else -1
            if ref_idx >= 0:
                ref_rect = doc[ref_idx].rect
                pw, ph = float(ref_rect.width), float(ref_rect.height)
            else:
                pw, ph = 595.0, 842.0
            for i in range(count):
                doc.new_page(pno=after_page + i, width=pw, height=ph)
            new_count = len(doc)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {"ok": True, "action": "insert_blank", "afterPage": after_page, "insertedCount": count, "pageCount": new_count}

        if action == "reorder":
            new_order = req.get("newOrder")
            if (
                not isinstance(new_order, list)
                or len(new_order) != total
                or any(not _is_strict_int(p) for p in new_order)
            ):
                return {"ok": False, "error": f"newOrder 必须是 1–{total} 的完整整数排列"}
            order_ints = [int(p) for p in new_order]
            if sorted(order_ints) != list(range(1, total + 1)):
                return {"ok": False, "error": f"newOrder 必须是 1–{total} 的完整排列（不可重复或缺失）"}
            src_toc = doc.get_toc(simple=True) or []
            remapped_toc, dropped_bookmarks = remap_toc_for_pages(src_toc, order_ints)
            doc.select([p - 1 for p in order_ints])
            if src_toc:
                doc.set_toc(remapped_toc)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {
                "ok": True,
                "action": "reorder",
                "newOrder": order_ints,
                "pageCount": total,
                "bookmarksPreserved": len(remapped_toc),
                "bookmarksDropped": dropped_bookmarks,
            }

        if action == "merge":
            source_path = str(req.get("sourcePath") or "").strip()
            if not source_path or not os.path.isfile(source_path):
                return {"ok": False, "error": f"找不到待合并 PDF：{source_path}"}
            raw_after = total if ("afterPage" not in req or req.get("afterPage") is None) else req.get("afterPage")
            if not _is_strict_int(raw_after) or raw_after < 0 or raw_after > total:
                return {"ok": False, "error": f"无效的合并位置 afterPage={raw_after}（有效范围 0–{total}）"}
            after_page = int(raw_after)
            src_doc = open_pdf_or_raise(source_path)
            try:
                src_total = len(src_doc)
                has_src_pages = "sourcePages" in req and req.get("sourcePages") is not None
                raw_src_pages = req.get("sourcePages")
                if has_src_pages:
                    if not isinstance(raw_src_pages, list) or len(raw_src_pages) == 0:
                        return {"ok": False, "error": f"sourcePages 必须为非空页码数组（源文档共 {src_total} 页）"}
                    bad_src = [sp for sp in raw_src_pages if not _is_strict_int(sp) or sp < 1 or sp > src_total]
                    if bad_src:
                        return {
                            "ok": False,
                            "error": f"sourcePages 包含无效或越界页码：{bad_src}（源文档共 {src_total} 页），已中止合并。",
                        }
                    insert_at = after_page
                    merged_count = 0
                    for sp in raw_src_pages:
                        spn = int(sp)
                        doc.insert_pdf(src_doc, from_page=spn - 1, to_page=spn - 1, start_at=insert_at)
                        insert_at += 1
                        merged_count += 1
                else:
                    if src_total == 0:
                        return {"ok": False, "error": "源 PDF 文档没有可合并的页面"}
                    merged_count = src_total
                    doc.insert_pdf(src_doc, start_at=after_page)
            finally:
                src_doc.close()
            if merged_count <= 0:
                return {"ok": False, "error": "未合并任何有效页面，已中止写入"}
            new_count = len(doc)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {"ok": True, "action": "merge", "mergedPages": merged_count, "afterPage": after_page, "pageCount": new_count}

        if action == "split":
            ranges = req.get("ranges")
            output_dir = str(req.get("outputDir") or "").strip()
            if not output_dir or not os.path.isabs(output_dir) or not os.path.isdir(output_dir):
                return {"ok": False, "error": "split 需要提供已存在的绝对目录路径 outputDir"}
            if not isinstance(ranges, list) or len(ranges) == 0:
                return {"ok": False, "error": "split 需要提供非空 ranges 数组，如 [[1,2],[3,4]]"}
            validated_ranges: List[Tuple[int, int]] = []
            for r in ranges:
                if (
                    not isinstance(r, (list, tuple))
                    or len(r) < 2
                    or not _is_strict_int(r[0])
                    or not _is_strict_int(r[1])
                    or r[0] < 1
                    or r[1] > total
                    or r[0] > r[1]
                ):
                    return {"ok": False, "error": f"split 包含无效页码区间：{r}（文档共 {total} 页）"}
                validated_ranges.append((int(r[0]), int(r[1])))
            stem = os.path.splitext(os.path.basename(file_path))[0]
            src_toc = doc.get_toc(simple=True) or []
            outputs: List[Dict[str, Any]] = []
            for idx, (s, e) in enumerate(validated_ranges):
                dest = ensure_unique_output_path(os.path.join(output_dir, f"{stem}_part{idx + 1}.pdf"), file_path)
                part_pages = list(range(s, e + 1))
                remapped_toc, dropped_bm = remap_toc_for_pages(src_toc, part_pages)
                part_doc = fitz.open()
                try:
                    part_doc.insert_pdf(doc, from_page=s - 1, to_page=e - 1)
                    if remapped_toc:
                        part_doc.set_toc(remapped_toc)
                    part_save_kwargs: Dict[str, Any] = {"garbage": 3, "deflate": True}
                    if getattr(doc, "_gemini_was_encrypted", False):
                        src_pw = get_request_password(file_path)
                        if src_pw:
                            part_save_kwargs["encryption"] = fitz.PDF_ENCRYPT_AES_256
                            part_save_kwargs["user_pw"] = src_pw
                            part_save_kwargs["owner_pw"] = src_pw
                    part_doc.save(dest, **part_save_kwargs)
                finally:
                    part_doc.close()
                outputs.append({
                    "part": idx + 1,
                    "startPage": s,
                    "endPage": e,
                    "outputPath": dest,
                    "pageCount": e - s + 1,
                    "bookmarksPreserved": len(remapped_toc),
                    "bookmarksDropped": dropped_bm,
                })
            doc.close()
            return {"ok": len(outputs) > 0, "action": "split", "outputs": outputs}

        if action == "crop":
            margins = req.get("margins")
            if not isinstance(margins, dict):
                return {"ok": False, "error": "crop 需要提供 margins 对象 {top,right,bottom,left}"}
            m_top = float(margins.get("top") or 0)
            m_right = float(margins.get("right") or 0)
            m_bottom = float(margins.get("bottom") or 0)
            m_left = float(margins.get("left") or 0)
            if min(m_top, m_right, m_bottom, m_left) < 0:
                return {"ok": False, "error": "crop 边距不能为负数"}
            if has_pages_arg:
                target_pages, pages_err = _validate_page_list(raw_pages, total, "pages")
                if pages_err or not target_pages:
                    return {"ok": False, "error": pages_err or "crop 的 pages 参数无效，已拒绝扩展到全文"}
            else:
                target_pages = list(range(1, total + 1))
            for pno1 in target_pages:
                page = doc[pno1 - 1]
                mb = page.mediabox
                rot = int(page.rotation or 0) % 360
                if rot == 90:
                    new_crop = fitz.Rect(mb.x0 + m_top, mb.y0 + m_right, mb.x1 - m_bottom, mb.y1 - m_left)
                elif rot == 180:
                    new_crop = fitz.Rect(mb.x0 + m_right, mb.y0 + m_bottom, mb.x1 - m_left, mb.y1 - m_top)
                elif rot == 270:
                    new_crop = fitz.Rect(mb.x0 + m_bottom, mb.y0 + m_left, mb.x1 - m_top, mb.y1 - m_right)
                else:
                    new_crop = fitz.Rect(mb.x0 + m_left, mb.y0 + m_top, mb.x1 - m_right, mb.y1 - m_bottom)
                if new_crop.width < 10 or new_crop.height < 10:
                    return {"ok": False, "error": f"第 {pno1} 页裁剪后尺寸过小"}
                page.set_cropbox(new_crop)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {"ok": True, "action": "crop", "affectedPages": target_pages, "margins": {"top": m_top, "right": m_right, "bottom": m_bottom, "left": m_left}}

        if action == "set_page_labels":
            labels = req.get("labels")
            if not isinstance(labels, list) or len(labels) == 0:
                return {"ok": False, "error": "set_page_labels 需要提供 labels 数组"}
            cleaned_labels: List[Dict[str, Any]] = []
            for lb in labels:
                if not isinstance(lb, dict):
                    continue
                entry: Dict[str, Any] = {
                    "startpage": max(0, int(lb.get("startpage") or 0)),
                }
                if lb.get("prefix") is not None:
                    entry["prefix"] = str(lb["prefix"])
                if lb.get("style"):
                    entry["style"] = str(lb["style"])
                if lb.get("firstpagenum") is not None:
                    entry["firstpagenum"] = max(1, int(lb["firstpagenum"]))
                cleaned_labels.append(entry)
            doc.set_page_labels(cleaned_labels)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {"ok": True, "action": "set_page_labels", "labelCount": len(cleaned_labels)}

        doc.close()
        return {"ok": False, "error": f"未知页面操作：{action}"}
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


def cmd_extract_selection(req: Dict[str, Any]) -> Dict[str, Any]:
    """Extract character-accurate selection text and PDF bbox without touching Acrobat's UI selection."""
    file_path = str(req.get("filePath") or "").strip()
    if not file_path:
        return {"ok": False, "error": "缺少 filePath"}

    page_num1 = max(1, int(req.get("page") or 1))
    x0 = float(req.get("x0") or 0.0)
    y0 = float(req.get("y0") or 0.0)
    x1 = float(req.get("x1") or 0.0)
    y1 = float(req.get("y1") or 0.0)
    click_count = max(1, int(req.get("clickCount") or 1))

    doc = open_pdf_or_raise(file_path)
    abs_file_path = os.path.abspath(file_path)
    try:
        if len(doc) == 0:
            return {"ok": True, "hasSelection": False, "text": "", "filePath": abs_file_path}
        pno = max(0, min(len(doc) - 1, page_num1 - 1))
        page = doc[pno]
        crect = page_content_rect(page)
        pw = float(crect.width)
        ph = float(crect.height)
        raw = page.get_text("rawdict")
    finally:
        doc.close()

    ordered_blocks = _cluster_blocks_reading_order(raw.get("blocks") or [], pw)
    lines: List[Dict[str, Any]] = []
    all_chars: List[Dict[str, Any]] = []

    for bi, blk in enumerate(ordered_blocks):
        col_x0 = float(blk.get("_col_x0", blk["bbox"][0]))
        col_x1 = float(blk.get("_col_x1", blk["bbox"][2]))
        for ln in blk.get("lines") or []:
            lbb = ln.get("bbox") or (0, 0, 0, 0)
            lx0, ly0, lx1, ly1 = float(lbb[0]), float(lbb[1]), float(lbb[2]), float(lbb[3])
            ln_chars: List[Dict[str, Any]] = []
            for sp in ln.get("spans") or []:
                for c in sp.get("chars") or []:
                    ch = str(c.get("c") or "")
                    if not ch:
                        continue
                    cbb = c.get("bbox") or lbb
                    ln_chars.append({
                        "c": ch,
                        "x0": float(cbb[0]),
                        "y0": float(cbb[1]),
                        "x1": float(cbb[2]),
                        "y1": float(cbb[3]),
                    })
            if not any(not item["c"].isspace() for item in ln_chars):
                continue
            line_idx = len(lines)
            start_gi = len(all_chars)
            for item in ln_chars:
                item["line_idx"] = line_idx
                item["block_idx"] = bi
                all_chars.append(item)
            end_gi = len(all_chars)
            lines.append({
                "line_idx": line_idx,
                "block_idx": bi,
                "x0": lx0,
                "y0": ly0,
                "x1": lx1,
                "y1": ly1,
                "col_x0": col_x0,
                "col_x1": col_x1,
                "start_gi": start_gi,
                "end_gi": end_gi,
                "chars": ln_chars,
            })

    if not lines or not all_chars:
        return {"ok": True, "hasSelection": False, "page": pno + 1, "text": "", "filePath": abs_file_path}

    def build_result(picked_slice: List[Dict[str, Any]]) -> Dict[str, Any]:
        non_ws = [c for c in picked_slice if not c["c"].isspace()]
        if not non_ws:
            return {"ok": True, "hasSelection": False, "page": pno + 1, "text": "", "filePath": abs_file_path}
        ux0 = min(c["x0"] for c in non_ws)
        uy0 = min(c["y0"] for c in non_ws)
        ux1 = max(c["x1"] for c in non_ws)
        uy1 = max(c["y1"] for c in non_ws)

        parts: List[str] = []
        prev_line = -1
        prev_block = -1
        for c in picked_slice:
            li = c["line_idx"]
            bi = c["block_idx"]
            if prev_line != -1 and li != prev_line:
                if bi != prev_block:
                    parts.append("\n")
                else:
                    last_ch = parts[-1][-1] if parts and parts[-1] else ""
                    next_ch = c["c"][0]
                    if last_ch and not last_ch.isspace() and not next_ch.isspace():
                        if last_ch == "-" or (has_cjk(last_ch) and has_cjk(next_ch)):
                            pass
                        else:
                            parts.append(" ")
            parts.append(c["c"])
            prev_line = li
            prev_block = bi

        text = "".join(parts).strip()
        if not text:
            return {"ok": True, "hasSelection": False, "page": pno + 1, "text": "", "filePath": abs_file_path}
        return {
            "ok": True,
            "hasSelection": True,
            "filePath": abs_file_path,
            "page": pno + 1,
            "pageWidth": pw,
            "pageHeight": ph,
            "text": text,
            "rect": [round(ux0, 2), round(uy0, 2), round(ux1, 2), round(uy1, 2)],
        }

    if click_count == 2:
        best_ln = None
        best_ci = -1
        best_dist = 1e9
        for ln in lines:
            if y1 < ln["y0"] - 4.0 or y1 > ln["y1"] + 4.0:
                continue
            for ci, c in enumerate(ln["chars"]):
                if c["c"].isspace():
                    continue
                if x1 < c["x0"] - 5.0 or x1 > c["x1"] + 5.0:
                    continue
                dx = 0.0 if c["x0"] <= x1 <= c["x1"] else min(abs(x1 - c["x0"]), abs(x1 - c["x1"]))
                dy = 0.0 if c["y0"] <= y1 <= c["y1"] else min(abs(y1 - c["y0"]), abs(y1 - c["y1"]))
                d = dx + dy
                if d < best_dist:
                    best_dist = d
                    best_ln = ln
                    best_ci = ci
        if best_ln is None or best_ci < 0:
            return {"ok": True, "hasSelection": False, "page": pno + 1, "text": ""}
        lchars = best_ln["chars"]
        seed_ch = lchars[best_ci]["c"]
        lo = best_ci
        hi = best_ci + 1
        if has_cjk(seed_ch):
            # Keep CJK double-click concise around the clicked character/word
            while lo > 0 and has_cjk(lchars[lo - 1]["c"]) and (best_ci - lo) < 3:
                lo -= 1
            while hi < len(lchars) and has_cjk(lchars[hi]["c"]) and (hi - best_ci) <= 3:
                hi += 1
        elif seed_ch.isalnum() or seed_ch in "_+-":
            def is_word_ch(s: str) -> bool:
                return s.isalnum() or s in "_+-'"
            while lo > 0 and is_word_ch(lchars[lo - 1]["c"]):
                lo -= 1
            while hi < len(lchars) and is_word_ch(lchars[hi]["c"]):
                hi += 1
        return build_result(lchars[lo:hi])

    if click_count >= 3:
        best_ln = None
        best_dy = 1e9
        for ln in lines:
            if y1 < ln["y0"] - 5.0 or y1 > ln["y1"] + 5.0:
                continue
            if x1 < ln["x0"] - 20.0 or x1 > ln["x1"] + 20.0:
                continue
            dy = abs((ln["y0"] + ln["y1"]) * 0.5 - y1)
            if dy < best_dy:
                best_dy = dy
                best_ln = ln
        if best_ln is None:
            return {"ok": True, "hasSelection": False, "page": pno + 1, "text": ""}
        return build_result(best_ln["chars"])

    # click_count == 1: Drag or Shift+Click selection from (x0, y0) to (x1, y1)
    if abs(x0 - x1) < 1.5 and abs(y0 - y1) < 1.5:
        return {"ok": True, "hasSelection": False, "page": pno + 1, "text": ""}

    def locate_cursor(px: float, py: float) -> int:
        def col_hdist(ln: Dict[str, Any]) -> float:
            if px < ln["col_x0"]:
                return ln["col_x0"] - px
            if px > ln["col_x1"]:
                return px - ln["col_x1"]
            return 0.0

        # 1. Strictly prefer columns whose actual X span (with tiny 3pt tolerance, narrower than any gutter) contains px
        col_lines = [
            ln for ln in lines
            if (ln["col_x0"] - 3.0) <= px <= (ln["col_x1"] + 3.0)
        ]
        # If both a full-width header/footer and a body column contain px, prefer lines whose vertical band is closer to py
        if col_lines:
            on_exact = [ln for ln in col_lines if (ln["y0"] - 3.5) <= py <= (ln["y1"] + 3.5)]
            if on_exact:
                col_lines = on_exact
            else:
                # Filter to the column cluster that vertically brackets or sits closest to py
                col_keys = set((round(ln["col_x0"], 1), round(ln["col_x1"], 1)) for ln in col_lines)
                if len(col_keys) > 1:
                    def cluster_vdist(ck: Tuple[float, float]) -> float:
                        c_lns = [ln for ln in col_lines if (round(ln["col_x0"], 1), round(ln["col_x1"], 1)) == ck]
                        min_y = min(ln["y0"] for ln in c_lns)
                        max_y = max(ln["y1"] for ln in c_lns)
                        if py < min_y:
                            return min_y - py
                        if py > max_y:
                            return py - max_y
                        return 0.0
                    best_ck = min(col_keys, key=cluster_vdist)
                    col_lines = [ln for ln in col_lines if (round(ln["col_x0"], 1), round(ln["col_x1"], 1)) == best_ck]
        else:
            # px is in a margin or gutter: pick only the single closest column horizontally (excluding far vertical outliers like page numbers)
            body_candidates = [ln for ln in lines if abs(((ln["y0"] + ln["y1"]) * 0.5) - py) <= 120.0] or lines
            min_hd = min(col_hdist(ln) for ln in body_candidates)
            col_lines = [ln for ln in body_candidates if col_hdist(ln) <= min_hd + 2.5]

        on_lines = [
            ln for ln in col_lines
            if (ln["y0"] - 3.5) <= py <= (ln["y1"] + 3.5)
        ]
        if on_lines:
            target_ln = min(on_lines, key=lambda ln: abs((ln["y0"] + ln["y1"]) * 0.5 - py))
            for k, c in enumerate(target_ln["chars"]):
                cmid = (c["x0"] + c["x1"]) * 0.5
                if px <= cmid:
                    return int(target_ln["start_gi"]) + k
            return int(target_ln["end_gi"])

        above = [ln for ln in col_lines if ln["y1"] < py]
        below = [ln for ln in col_lines if ln["y0"] > py]
        if above:
            last_above = max(above, key=lambda ln: (ln["y1"], ln["end_gi"]))
            return int(last_above["end_gi"])
        if below:
            first_below = min(below, key=lambda ln: (ln["y0"], ln["start_gi"]))
            return int(first_below["start_gi"])
        return 0

    g0 = locate_cursor(x0, y0)
    g1 = locate_cursor(x1, y1)
    lo_g = max(0, min(g0, g1))
    hi_g = min(len(all_chars), max(g0, g1))
    if hi_g <= lo_g:
        return {"ok": True, "hasSelection": False, "page": pno + 1, "text": ""}

    picked = all_chars[lo_g:hi_g]
    non_ws = [c for c in picked if not c["c"].isspace()]
    if not non_ws:
        return {"ok": True, "hasSelection": False, "page": pno + 1, "text": ""}

    ux0 = min(c["x0"] for c in non_ws)
    uy0 = min(c["y0"] for c in non_ws)
    ux1 = max(c["x1"] for c in non_ws)
    uy1 = max(c["y1"] for c in non_ws)

    min_dx, max_dx = min(x0, x1), max(x0, x1)
    min_dy, max_dy = min(y0, y1), max(y0, y1)

    # Empty-margin / column-gutter drag guard:
    # Reject drags that occurred entirely outside the selected text's horizontal or vertical span.
    if max_dx < ux0 - 6.0 or min_dx > ux1 + 6.0:
        return {"ok": True, "hasSelection": False, "page": pno + 1, "text": ""}
    if max_dy < uy0 - 6.0 or min_dy > uy1 + 6.0:
        return {"ok": True, "hasSelection": False, "page": pno + 1, "text": ""}

    return build_result(picked)


def cmd_locate_quote(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    query = str(req.get("query") or "").strip()
    if not query:
        return {"ok": False, "error": "query 不能为空"}
    target_page = max(1, int(req.get("page") or 1))

    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        if total == 0:
            return {"ok": True, "found": False, "page": target_page}
        clamped = min(target_page, total)
        candidates: List[int] = [clamped]
        if clamped - 1 >= 1:
            candidates.append(clamped - 1)
        if clamped + 1 <= total:
            candidates.append(clamped + 1)

        for pno1 in candidates:
            page = doc[pno1 - 1]
            groups = find_text_quad_groups_on_page(page, query)
            if not groups:
                continue
            chosen = groups[0]
            rects = [rect_to_list(q.rect) for q in chosen]
            first_rect = chosen[0].rect
            first_raw = (page.get_text("text", clip=first_rect) or "").replace("\u00a0", " ")
            first_lines = [ln.strip() for ln in first_raw.splitlines() if ln.strip()]
            first_line = (first_lines[0] if first_lines else query.splitlines()[0].strip())[:80]
            cx = (first_rect.x0 + first_rect.x1) / 2.0
            cy = (first_rect.y0 + first_rect.y1) / 2.0
            try:
                inv_mat = ~page.transformation_matrix
                pdf_pt = fitz.Point(cx, cy) * inv_mat
                px, py = float(pdf_pt.x), float(pdf_pt.y)
            except Exception:
                px, py = float(cx), float(cy)
            return {
                "ok": True,
                "found": True,
                "page": pno1,
                "rects": rects,
                "firstLineText": first_line,
                "pdfPoint": {"x": round(px, 2), "y": round(py, 2)},
                "pageTopY": round(float(page.cropbox.y1), 2),
                "rotation": int(page.rotation or 0),
            }

        return {"ok": True, "found": False, "page": clamped}
    finally:
        doc.close()


HANDLERS = {
    "probe": cmd_probe,
    "unlock": cmd_unlock,
    "page_count": cmd_page_count,
    "outline": cmd_outline,
    "read_pages": cmd_read_pages,
    "search": cmd_search,
    "locate_quote": cmd_locate_quote,
    "extract_selection": cmd_extract_selection,
    "read_annotations": cmd_read_annotations,
    "add_annotations": cmd_add_annotations,
    "delete_annotations": cmd_delete_annotations,
    "edit_body_text": cmd_edit_body_text,
    "render_page": cmd_render_page,
    "extract_tables": cmd_extract_tables,
    "insert_image": cmd_insert_image,
    "manage_pages": cmd_manage_pages,
    "build_index": cmd_build_index,
    "query_index": cmd_query_index,
    "index_pages_text": cmd_index_pages_text,
    "ocr_render": cmd_ocr_render,
    "ocr_apply": cmd_ocr_apply,
    "form_read": cmd_form_read,
    "form_fill": cmd_form_fill,
    "redact": cmd_redact,
    "compare": cmd_compare,
    "translate_extract": cmd_translate_extract,
    "translate_apply": cmd_translate_apply,
    "stamp": cmd_stamp,
    "structure": cmd_structure,
    "export": cmd_export,
    "review": cmd_review,
}


def _dispatch_raw_json(raw: str) -> Dict[str, Any]:
    try:
        req = json.loads(raw) if raw.strip() else {}
        set_request_passwords(req)
        cmd = str(req.get("command") or "").strip()
        handler = HANDLERS.get(cmd)
        if not handler:
            return {"ok": False, "error": f"未知 PDF 命令：{cmd}"}
        return handler(req)
    except PdfPasswordRequired as exc:
        return {
            "ok": False,
            "needsPassword": True,
            "filePath": exc.file_path,
            "error": str(exc),
        }
    except Exception as exc:
        return {"ok": False, "error": str(exc)}
    finally:
        clear_request_passwords()


def main() -> None:
    if "--daemon" in sys.argv[1:]:
        while True:
            raw_line = sys.stdin.buffer.readline()
            if not raw_line:
                break
            line_str = raw_line.decode("utf-8", errors="replace").strip()
            if not line_str:
                continue
            result = _dispatch_raw_json(line_str)
            out = json.dumps(result, ensure_ascii=False) + "\n"
            sys.stdout.buffer.write(out.encode("utf-8"))
            sys.stdout.buffer.flush()
        return

    raw = sys.stdin.buffer.read().decode("utf-8")
    result = _dispatch_raw_json(raw)
    out = json.dumps(result, ensure_ascii=False) + "\n"
    sys.stdout.buffer.write(out.encode("utf-8"))
    sys.stdout.buffer.flush()


if __name__ == "__main__":
    main()
