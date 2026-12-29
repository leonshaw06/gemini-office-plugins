import base64
import difflib
import io
import os
import re
import statistics
import time
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF

from pdf_common import (
    HAS_PIL,
    Image,
    build_doc_annot_id_counts,
    collect_doc_annotation_records,
    ensure_unique_output_path,
    finalize_atomic_replace,
    find_text_quad_groups_on_page,
    get_request_password,
    has_cjk,
    insert_htmlbox_with_font,
    int_color_to_rgb,
    is_strict_int,
    merge_rects_by_line,
    open_pdf_or_raise,
    page_content_rect,
    page_text_reading_order,
    parse_hex_color,
    parse_strict_bool,
    parse_strict_int,
    pick_font_file,
    quads_to_bounding_rect,
    rect_to_list,
    resolve_annot_record_by_id,
    resolve_verifiable_annot_id,
    rgb_to_hex,
    sample_background_color,
    save_doc_atomic,
    set_annot_unique_nm,
    validate_page_list,
    validate_page_rect,
)

MAX_FORM_FIELDS = 300
MAX_REDACT_MATCHES = 200
MAX_COMPARE_TOKENS = 60_000
MAX_COMPARE_CHANGES = 200
MAX_COMPARE_TEXT = 120
MAX_REVIEW_ROWS = 300

REDACT_PRESETS = {
    "phone_cn": r"(?<!\d)1[3-9]\d{9}(?!\d)",
    "id_cn": r"(?<![0-9A-Za-z])\d{17}[\dXx](?![0-9A-Za-z])",
    "email": r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}",
    "bank_card": r"(?<![0-9A-Za-z])\d{16,19}(?![0-9A-Za-z])",
}

REDACT_PRIORITY = {
    "rect": 0,
    "search": 1,
    "regex": 2,
    "email": 3,
    "phone_cn": 4,
    "id_cn": 5,
    "bank_card": 6,
}

VALID_REVIEW_STATUSES = {"Accepted", "Rejected", "Cancelled", "Completed", "None"}


def _mask_text(raw: str) -> str:
    s = str(raw or "")
    n = len(s)
    if n <= 2:
        return "*" * n
    if n <= 6:
        return s[0] + "*" * (n - 2) + s[-1]
    return s[:2] + "*" * min(12, n - 4) + s[-2:]


def _annot_primary_id(annot: fitz.Annot) -> str:
    info = annot.info or {}
    return str(info.get("name") or info.get("id") or "")


def _is_cjk_char(ch: str) -> bool:
    code = ord(ch)
    return 0x4E00 <= code <= 0x9FFF or 0x3400 <= code <= 0x4DBF or 0x3000 <= code <= 0x303F


def _page_chars(page: fitz.Page) -> Tuple[str, List[Optional[fitz.Rect]]]:
    """Build flat character string and parallel per-char Rect list from rawdict."""
    chars: List[str] = []
    rects: List[Optional[fitz.Rect]] = []
    try:
        raw = page.get_text("rawdict")
    except Exception:
        return "", []

    for blk in raw.get("blocks") or []:
        if blk.get("type") != 0:
            continue
        for ln in blk.get("lines") or []:
            for sp in ln.get("spans") or []:
                for ch_obj in sp.get("chars") or []:
                    c = str(ch_obj.get("c") or "")
                    bb = ch_obj.get("bbox")
                    if not c or not bb or len(bb) < 4:
                        continue
                    r = fitz.Rect(float(bb[0]), float(bb[1]), float(bb[2]), float(bb[3]))
                    for sub in c:
                        chars.append(sub)
                        rects.append(r)
            if chars and chars[-1] != "\n":
                chars.append("\n")
                rects.append(None)
    return "".join(chars), rects


# =========================================================================
# 1. Forms: form_read / form_fill
# =========================================================================


def cmd_form_read(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    doc = open_pdf_or_raise(file_path)
    try:
        fields: List[Dict[str, Any]] = []
        for pno in range(len(doc)):
            page = doc[pno]
            try:
                widgets = list(page.widgets() or [])
            except Exception:
                widgets = []
            for w in widgets:
                opts_raw = getattr(w, "choice_values", None)
                opts: Optional[List[str]] = None
                if opts_raw:
                    opts = []
                    for item in opts_raw:
                        if isinstance(item, (list, tuple)) and len(item) >= 1:
                            opts.append(str(item[0]))
                        else:
                            opts.append(str(item))
                flags = int(getattr(w, "field_flags", 0) or 0)
                val = getattr(w, "field_value", None)
                ftype_str = str(getattr(w, "field_type_string", "") or "")
                entry: Dict[str, Any] = {
                    "name": str(getattr(w, "field_name", "") or ""),
                    "type": ftype_str,
                    "value": "" if val is None else str(val),
                    "page": pno + 1,
                    "rect": rect_to_list(w.rect),
                    "readOnly": bool(flags & 1),
                }
                if "radio" in ftype_str.lower() or "checkbox" in ftype_str.lower():
                    try:
                        on_st = w.on_state() if hasattr(w, "on_state") else None
                        if on_st:
                            entry["onState"] = str(on_st)
                    except Exception:
                        pass
                if opts is not None:
                    entry["options"] = opts
                fields.append(entry)
                if len(fields) >= MAX_FORM_FIELDS:
                    break
            if len(fields) >= MAX_FORM_FIELDS:
                break

        return {
            "ok": True,
            "pageCount": len(doc),
            "total": len(fields),
            "fields": fields,
        }
    finally:
        doc.close()


def _truthy_checkbox(val: Any) -> bool:
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val != 0
    s = str(val or "").strip().lower()
    return s in ("true", "1", "yes", "on", "checked", "y", "是", "勾选")


def cmd_form_fill(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    values = req.get("values") or {}
    if not isinstance(values, dict) or len(values) == 0:
        return {"ok": False, "error": "values 必须是非空对象 {字段名: 值}"}

    doc = open_pdf_or_raise(file_path)
    updated: List[Dict[str, Any]] = []
    failed: List[Dict[str, Any]] = []
    matched_names = set()

    try:
        # Pre-collect valid on_state options per radio group so we can validate & uncheck siblings cleanly
        radio_group_states: Dict[str, List[str]] = {}
        for pno in range(len(doc)):
            for w in doc[pno].widgets() or []:
                ftype_pre = str(getattr(w, "field_type_string", "") or "").lower()
                if "radiobutton" in ftype_pre or "radio" in ftype_pre:
                    rname = str(getattr(w, "field_name", "") or "")
                    on_s = str(w.on_state() if hasattr(w, "on_state") else "")
                    if rname and on_s:
                        radio_group_states.setdefault(rname, [])
                        if on_s not in radio_group_states[rname]:
                            radio_group_states[rname].append(on_s)
        invalid_radio_reported = set()

        for pno in range(len(doc)):
            page = doc[pno]
            try:
                widgets = list(page.widgets() or [])
            except Exception:
                widgets = []
            for w in widgets:
                name = str(getattr(w, "field_name", "") or "")
                if name not in values:
                    continue
                matched_names.add(name)
                flags = int(getattr(w, "field_flags", 0) or 0)
                if flags & 1:
                    failed.append({"name": name, "page": pno + 1, "error": "字段为只读"})
                    continue

                ftype = str(getattr(w, "field_type_string", "") or "").lower()
                raw_val = values[name]
                try:
                    if "checkbox" in ftype:
                        on_st = w.on_state() if hasattr(w, "on_state") else "Yes"
                        if not on_st:
                            on_st = "Yes"
                        w.field_value = on_st if _truthy_checkbox(raw_val) else "Off"
                        w.update()
                        updated.append({"name": name, "page": pno + 1, "value": str(w.field_value)})
                    elif "radiobutton" in ftype or "radio" in ftype:
                        on_st = str(w.on_state() if hasattr(w, "on_state") else "")
                        valid_states = radio_group_states.get(name, [])
                        s_raw = str(raw_val)
                        is_clear = s_raw.lower() in ("off", "false", "0", "")
                        if not is_clear and valid_states and s_raw not in valid_states:
                            if name not in invalid_radio_reported:
                                invalid_radio_reported.add(name)
                                failed.append({
                                    "name": name,
                                    "page": pno + 1,
                                    "error": f"单选框值「{s_raw}」无效，可选项为：{valid_states[:20]}",
                                })
                            continue
                        if not is_clear and s_raw == on_st and on_st:
                            w.field_value = on_st
                            w.update()
                            updated.append({"name": name, "page": pno + 1, "value": on_st})
                        else:
                            # Explicitly uncheck sibling radio widgets (or clear all when Off)
                            w.field_value = "Off"
                            w.update()
                            if is_clear:
                                updated.append({"name": name, "page": pno + 1, "value": "Off"})
                    elif "combobox" in ftype or "listbox" in ftype:
                        opts_raw = getattr(w, "choice_values", None) or []
                        valid_opts: List[str] = []
                        for item in opts_raw:
                            if isinstance(item, (list, tuple)):
                                valid_opts.extend([str(x) for x in item])
                            else:
                                valid_opts.append(str(item))
                        s_val = str(raw_val)
                        if valid_opts and s_val not in valid_opts:
                            failed.append({
                                "name": name,
                                "page": pno + 1,
                                "error": f"值「{s_val}」不在可选项中：{valid_opts[:20]}",
                            })
                            continue
                        w.field_value = s_val
                        w.update()
                        updated.append({"name": name, "page": pno + 1, "value": s_val})
                    else:
                        w.field_value = "" if raw_val is None else str(raw_val)
                        w.update()
                        updated.append({"name": name, "page": pno + 1, "value": str(w.field_value)})
                except Exception as exc:
                    failed.append({"name": name, "page": pno + 1, "error": str(exc)})

        for k in values.keys():
            if k not in matched_names:
                failed.append({"name": k, "error": "未找到该表单字段"})

        if updated:
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
        else:
            doc.close()

        return {
            "ok": len(updated) > 0,
            "updatedCount": len(updated),
            "updated": updated,
            "failedItems": failed,
            "error": None if updated else "未能填写任何表单字段",
        }
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


# =========================================================================
# 2. Redaction: redact
# =========================================================================


def _apply_redactions_compat(page: fitz.Page) -> None:
    kwargs: Dict[str, Any] = {}
    if hasattr(fitz, "PDF_REDACT_IMAGE_PIXELS"):
        kwargs["images"] = fitz.PDF_REDACT_IMAGE_PIXELS
    if hasattr(fitz, "PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED"):
        kwargs["graphics"] = fitz.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED
    if hasattr(fitz, "PDF_REDACT_TEXT_REMOVE"):
        kwargs["text"] = fitz.PDF_REDACT_TEXT_REMOVE
    try:
        page.apply_redactions(**kwargs)
    except TypeError:
        page.apply_redactions(images=getattr(fitz, "PDF_REDACT_IMAGE_PIXELS", 2))


def cmd_redact(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    targets = req.get("targets")
    dry_run, dr_err = parse_strict_bool(req, "dryRun", True)
    if dr_err or dry_run is None:
        return {"ok": False, "error": dr_err or "dryRun 必须为布尔值"}
    in_place, ip_err = parse_strict_bool(req, "inPlace", False)
    if ip_err or in_place is None:
        return {"ok": False, "error": ip_err or "inPlace 必须为布尔值"}
    scrub_metadata, sm_err = parse_strict_bool(req, "scrubMetadata", False)
    if sm_err or scrub_metadata is None:
        return {"ok": False, "error": sm_err or "scrubMetadata 必须为布尔值"}
    allow_partial, ap_err = parse_strict_bool(req, "allowPartial", False)
    if ap_err or allow_partial is None:
        return {"ok": False, "error": ap_err or "allowPartial 必须为布尔值"}
    output_path = str(req.get("outputPath") or "").strip()

    if not isinstance(targets, list) or len(targets) == 0:
        return {"ok": False, "error": "targets 必须是非空数组"}

    reminder = "注意：原始未脱敏版本仍保留在源文件或本机历史快照中，如需彻底销毁请一并清理。"
    doc = open_pdf_or_raise(file_path)
    matches_out: List[Dict[str, Any]] = []
    rects_by_page: Dict[int, List[fitz.Rect]] = {}
    candidates_by_page: Dict[int, List[Dict[str, Any]]] = {}

    def _union_rects(rlist: List[fitz.Rect]) -> fitz.Rect:
        acc = fitz.Rect(rlist[0])
        for r_item in rlist[1:]:
            acc |= r_item
        return acc

    def _coverage_ratio(inner: fitz.Rect, outer: fitz.Rect) -> float:
        area = max(1e-3, float(inner.width) * float(inner.height))
        inter = inner & outer
        if inter.is_empty:
            return 0.0
        return (float(inter.width) * float(inter.height)) / area

    try:
        total_pages = len(doc)
        char_cache: Dict[int, Tuple[str, List[Optional[fitz.Rect]]]] = {}
        order_counter = 0

        def get_chars(pno1: int) -> Tuple[str, List[Optional[fitz.Rect]]]:
            if pno1 not in char_cache:
                char_cache[pno1] = _page_chars(doc[pno1 - 1])
            return char_cache[pno1]

        target_reports: List[Dict[str, Any]] = []
        invalid_targets: List[Dict[str, Any]] = []
        unmatched_targets: List[Dict[str, Any]] = []
        matched_targets: List[Dict[str, Any]] = []
        verified_search_checks: List[Tuple[int, str]] = []

        for t_idx, t in enumerate(targets):
            if not isinstance(t, dict):
                rep = {
                    "index": t_idx,
                    "status": "invalid_target",
                    "matchedCount": 0,
                    "processedCount": 0,
                    "error": "脱敏目标必须是对象",
                }
                target_reports.append(rep)
                invalid_targets.append(rep)
                continue

            tp = t.get("page")
            if tp is not None:
                if not is_strict_int(tp) or tp < 1 or tp > total_pages:
                    rep = {
                        "index": t_idx,
                        "page": tp,
                        "status": "invalid_range",
                        "matchedCount": 0,
                        "processedCount": 0,
                        "error": f"目标页码 page={tp!r} 超出有效范围（文档共 {total_pages} 页，有效范围 1–{total_pages}）",
                    }
                    target_reports.append(rep)
                    invalid_targets.append(rep)
                    continue
                page_list = [int(tp)]
            else:
                page_list = list(range(1, total_pages + 1))

            raw_rect = t.get("rect")
            search_text = str(t.get("searchText") or "").strip() if t.get("searchText") is not None else ""
            raw_preset = t.get("preset")
            preset = str(raw_preset or "").strip().lower() if raw_preset is not None else ""
            regex_pat = str(t.get("regex") or "").strip() if t.get("regex") is not None else ""

            if preset and preset not in REDACT_PRESETS:
                rep = {
                    "index": t_idx,
                    "page": tp,
                    "kind": preset,
                    "status": "invalid_target",
                    "matchedCount": 0,
                    "processedCount": 0,
                    "error": f"不支持的预置脱敏规则 preset={preset!r}，仅支持 {sorted(REDACT_PRESETS.keys())}",
                }
                target_reports.append(rep)
                invalid_targets.append(rep)
                continue

            if preset:
                regex_pat = REDACT_PRESETS[preset]

            if raw_rect is None and not search_text and not regex_pat:
                rep = {
                    "index": t_idx,
                    "page": tp,
                    "status": "invalid_target",
                    "matchedCount": 0,
                    "processedCount": 0,
                    "error": "脱敏目标必须指定 searchText、preset、regex 或 rect 之一",
                }
                target_reports.append(rep)
                invalid_targets.append(rep)
                continue

            compiled_re = None
            if regex_pat and raw_rect is None and not search_text:
                try:
                    compiled_re = re.compile(regex_pat)
                except re.error as exc:
                    rep = {
                        "index": t_idx,
                        "page": tp,
                        "kind": preset or "regex",
                        "status": "invalid_target",
                        "matchedCount": 0,
                        "processedCount": 0,
                        "error": f"无效正则表达式：{exc}",
                    }
                    target_reports.append(rep)
                    invalid_targets.append(rep)
                    continue

            t_kind = "rect" if raw_rect is not None else ("search" if search_text else (preset or "regex"))
            t_match_count = 0
            t_rect_invalid = False

            for pno1 in page_list:
                page = doc[pno1 - 1]
                crect = page_content_rect(page)
                if raw_rect is not None:
                    valid_r, r_err, _ = validate_page_rect(raw_rect, crect, "rect")
                    if r_err or valid_r is None:
                        rep = {
                            "index": t_idx,
                            "page": pno1,
                            "kind": "rect",
                            "status": "invalid_range",
                            "matchedCount": 0,
                            "processedCount": 0,
                            "error": r_err or "rect 超出页面范围或无效",
                        }
                        target_reports.append(rep)
                        invalid_targets.append(rep)
                        t_rect_invalid = True
                        break
                    r = valid_r & crect
                    candidates_by_page.setdefault(pno1, []).append({
                        "targetIndex": t_idx,
                        "priority": REDACT_PRIORITY["rect"],
                        "order_idx": order_counter,
                        "kind": "rect",
                        "maskedText": "[指定区域]",
                        "span": None,
                        "rects": [r],
                        "bbox": fitz.Rect(r),
                    })
                    order_counter += 1
                    t_match_count += 1
                elif search_text:
                    groups = find_text_quad_groups_on_page(page, search_text)
                    for g in groups:
                        g_rects = [q.rect for q in g]
                        if not g_rects:
                            continue
                        candidates_by_page.setdefault(pno1, []).append({
                            "targetIndex": t_idx,
                            "priority": REDACT_PRIORITY["search"],
                            "order_idx": order_counter,
                            "kind": "search",
                            "maskedText": _mask_text(search_text),
                            "span": None,
                            "rects": g_rects,
                            "bbox": quads_to_bounding_rect(g),
                        })
                        order_counter += 1
                        t_match_count += 1
                    if groups:
                        verified_search_checks.append((pno1, search_text))
                elif compiled_re is not None:
                    full_text, char_rects = get_chars(pno1)
                    if not full_text:
                        continue
                    kind_name = preset or "regex"
                    prio = REDACT_PRIORITY.get(kind_name, 2)
                    for m in compiled_re.finditer(full_text):
                        s, e = m.start(), m.end()
                        hit_rects = [char_rects[i] for i in range(s, min(e, len(char_rects))) if char_rects[i] is not None]
                        if not hit_rects:
                            continue
                        merged = merge_rects_by_line(hit_rects)
                        candidates_by_page.setdefault(pno1, []).append({
                            "targetIndex": t_idx,
                            "priority": prio,
                            "order_idx": order_counter,
                            "kind": kind_name,
                            "maskedText": _mask_text(m.group(0)),
                            "span": (s, e),
                            "rects": merged,
                            "bbox": _union_rects(merged),
                        })
                        order_counter += 1
                        t_match_count += 1

            if t_rect_invalid:
                continue

            rep = {
                "index": t_idx,
                "page": tp,
                "kind": t_kind,
                "status": "matched" if t_match_count > 0 else "unmatched",
                "matchedCount": t_match_count,
                "processedCount": 0,
            }
            target_reports.append(rep)
            if t_match_count > 0:
                matched_targets.append(rep)
            else:
                unmatched_targets.append(rep)

        if invalid_targets:
            doc.close()
            first_inv = invalid_targets[0]
            return {
                "ok": False,
                "dryRun": dry_run,
                "redactedCount": 0,
                "matchCount": 0,
                "regionCount": 0,
                "matches": [],
                "targetReports": target_reports,
                "invalidTargets": invalid_targets,
                "unmatchedTargets": unmatched_targets,
                "matchedTargets": matched_targets,
                "error": f"脱敏目标包含 {len(invalid_targets)} 项无效范围或参数（第 {first_inv['index'] + 1} 项：{first_inv['error']}），已中止操作且未写入文件。",
            }

        processed_by_target: Dict[int, int] = {}
        for pno1 in sorted(candidates_by_page.keys()):
            cands = candidates_by_page[pno1]
            cands.sort(
                key=lambda c: (
                    c["priority"],
                    -(c["span"][1] - c["span"][0]) if c["span"] is not None else -(float(c["bbox"].width) * float(c["bbox"].height)),
                    c["order_idx"],
                )
            )
            kept_spans: List[Tuple[int, int]] = []
            kept_bboxes: List[fitz.Rect] = []
            kept_cands: List[Dict[str, Any]] = []
            for cand in cands:
                sp = cand["span"]
                bb = cand["bbox"]
                skip = False
                if sp is not None:
                    s, e = sp
                    span_len = max(1, e - s)
                    for ks, ke in kept_spans:
                        ov = min(e, ke) - max(s, ks)
                        if ov > 0 and (ov / float(span_len)) >= 0.5:
                            skip = True
                            break
                if not skip:
                    for kb in kept_bboxes:
                        if _coverage_ratio(bb, kb) >= 0.80:
                            skip = True
                            break
                if skip:
                    continue
                if sp is not None:
                    kept_spans.append(sp)
                kept_bboxes.append(bb)
                kept_cands.append(cand)

            kept_cands.sort(key=lambda c: (round(float(c["bbox"].y0), 1), round(float(c["bbox"].x0), 1), c["order_idx"]))
            page_rects = rects_by_page.setdefault(pno1, [])
            for cand in kept_cands:
                t_i = int(cand["targetIndex"])
                processed_by_target[t_i] = processed_by_target.get(t_i, 0) + 1
                for r in cand["rects"]:
                    if any(_coverage_ratio(r, existing) >= 0.85 for existing in page_rects):
                        continue
                    page_rects.append(r)
                if len(matches_out) < MAX_REDACT_MATCHES:
                    matches_out.append({
                        "page": pno1,
                        "targetIndex": t_i,
                        "kind": cand["kind"],
                        "maskedText": cand["maskedText"],
                        "rect": rect_to_list(cand["rects"][0]),
                    })

        total_regions = sum(len(v) for v in rects_by_page.values())
        if dry_run:
            doc.close()
            return {
                "ok": True,
                "dryRun": True,
                "matchCount": len(matches_out),
                "regionCount": total_regions,
                "matches": matches_out,
                "targetReports": target_reports,
                "invalidTargets": invalid_targets,
                "unmatchedTargets": unmatched_targets,
                "matchedTargets": matched_targets,
                "warning": reminder,
            }

        if total_regions == 0:
            doc.close()
            return {
                "ok": False,
                "dryRun": False,
                "redactedCount": 0,
                "matchCount": 0,
                "matches": [],
                "targetReports": target_reports,
                "invalidTargets": invalid_targets,
                "unmatchedTargets": unmatched_targets,
                "matchedTargets": matched_targets,
                "error": "所有脱敏目标均为 0 命中，已中止写入（未生成或修改文件）。",
            }

        if unmatched_targets and not allow_partial:
            doc.close()
            unmatched_desc = ", ".join(f"第{u['index'] + 1}项({u.get('kind', '')})" for u in unmatched_targets[:5])
            return {
                "ok": False,
                "dryRun": False,
                "partialUnmatched": True,
                "redactedCount": 0,
                "matchCount": len(matches_out),
                "regionCount": total_regions,
                "matches": matches_out,
                "targetReports": target_reports,
                "invalidTargets": invalid_targets,
                "unmatchedTargets": unmatched_targets,
                "matchedTargets": matched_targets,
                "error": (
                    f"共有 {len(unmatched_targets)} 项脱敏目标 0 命中（{unmatched_desc}），默认已中止写入以防遗漏。"
                    "如确认仅对已命中目标执行部分脱敏，请显式传入 allowPartial: true。"
                ),
            }

        for pno1, rlist in rects_by_page.items():
            page = doc[pno1 - 1]
            for r in rlist:
                rr = fitz.Rect(r.x0 - 0.5, r.y0 - 0.5, r.x1 + 0.5, r.y1 + 0.5)
                page.add_redact_annot(rr, fill=(0.0, 0.0, 0.0))
            _apply_redactions_compat(page)

        if scrub_metadata:
            try:
                doc.scrub(
                    metadata=True,
                    xml_metadata=True,
                    hidden_text=True,
                    embedded_files=False,
                )
            except Exception:
                try:
                    doc.set_metadata({})
                except Exception:
                    pass

        for rep in target_reports:
            if rep["status"] == "matched":
                rep["processedCount"] = processed_by_target.get(rep["index"], rep["matchedCount"])

        if in_place:
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            final_out = os.path.abspath(file_path)
        else:
            if not output_path:
                stem, ext = os.path.splitext(file_path)
                output_path = f"{stem}_脱敏{ext or '.pdf'}"
            final_out = ensure_unique_output_path(output_path, file_path)
            save_kwargs: Dict[str, Any] = {"garbage": 3, "deflate": True}
            if getattr(doc, "_gemini_was_encrypted", False):
                save_kwargs["encryption"] = fitz.PDF_ENCRYPT_KEEP
            doc.save(final_out, **save_kwargs)
            doc.close()

        # Re-open output file and verify every matched search target & redacted rect was genuinely removed
        remaining_hits: List[Dict[str, Any]] = []
        checked_regions = 0
        src_pw = get_request_password(file_path)
        verify_doc = open_pdf_or_raise(final_out, password=src_pw)
        try:
            seen_search_checks = set()
            for pno1, stxt in verified_search_checks:
                key = (pno1, stxt)
                if key in seen_search_checks or pno1 > len(verify_doc):
                    continue
                seen_search_checks.add(key)
                leftover = find_text_quad_groups_on_page(verify_doc[pno1 - 1], stxt)
                if leftover:
                    remaining_hits.append({
                        "page": pno1,
                        "kind": "search",
                        "maskedText": _mask_text(stxt),
                        "remainingCount": len(leftover),
                    })
            for pno1, rlist in rects_by_page.items():
                if pno1 > len(verify_doc):
                    continue
                vpage = verify_doc[pno1 - 1]
                for r in rlist:
                    checked_regions += 1
                    txt_left = (vpage.get_text("text", clip=r) or "").strip()
                    if txt_left:
                        remaining_hits.append({
                            "page": pno1,
                            "kind": "rect",
                            "rect": rect_to_list(r),
                            "remainingLength": len(txt_left),
                        })
        finally:
            verify_doc.close()

        return {
            "ok": True,
            "dryRun": False,
            "inPlace": in_place,
            "partial": bool(unmatched_targets),
            "outputPath": final_out,
            "redactedCount": total_regions,
            "matchCount": len(matches_out),
            "matches": matches_out,
            "targetReports": target_reports,
            "invalidTargets": invalid_targets,
            "unmatchedTargets": unmatched_targets,
            "matchedTargets": matched_targets,
            "verification": {
                "verified": len(remaining_hits) == 0,
                "checkedRegions": checked_regions,
                "remainingHits": remaining_hits,
            },
            "warning": reminder,
        }
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


# =========================================================================
# 3. Compare: compare
# =========================================================================


def _tokenize_page_words(page: fitz.Page, page_num1: int) -> List[Tuple[str, int, fitz.Rect]]:
    words = page.get_text("words") or []
    out: List[Tuple[str, int, fitz.Rect]] = []
    for w in words:
        wx0, wy0, wx1, wy1, wtext = float(w[0]), float(w[1]), float(w[2]), float(w[3]), str(w[4] or "")
        if not wtext:
            continue
        if any(_is_cjk_char(ch) for ch in wtext):
            n = max(1, len(wtext))
            step = (wx1 - wx0) / float(n)
            idx = 0
            while idx < n:
                ch = wtext[idx]
                if _is_cjk_char(ch):
                    out.append((ch, page_num1, fitz.Rect(wx0 + idx * step, wy0, wx0 + (idx + 1) * step, wy1)))
                    idx += 1
                else:
                    end = idx + 1
                    while end < n and not _is_cjk_char(wtext[end]):
                        end += 1
                    tok = wtext[idx:end]
                    out.append((tok, page_num1, fitz.Rect(wx0 + idx * step, wy0, wx0 + end * step, wy1)))
                    idx = end
        else:
            out.append((wtext, page_num1, fitz.Rect(wx0, wy0, wx1, wy1)))
    return out


def _join_tokens(toks: List[str]) -> str:
    if not toks:
        return ""
    parts: List[str] = []
    for i, t in enumerate(toks):
        if i > 0:
            prev = toks[i - 1]
            if not (_is_cjk_char(prev[-1]) or _is_cjk_char(t[0])):
                parts.append(" ")
        parts.append(t)
    return "".join(parts).strip()


def _diff_token_lists(
    old_items: List[Tuple[str, int, fitz.Rect]],
    new_items: List[Tuple[str, int, fitz.Rect]],
    fallback_page: int,
    fallback_old_page: int,
) -> List[Dict[str, Any]]:
    old_strs = [x[0] for x in old_items]
    new_strs = [x[0] for x in new_items]
    sm = difflib.SequenceMatcher(None, old_strs, new_strs, autojunk=False)
    changes: List[Dict[str, Any]] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        old_slice = old_items[i1:i2]
        new_slice = new_items[j1:j2]
        old_txt = _join_tokens([x[0] for x in old_slice])[:MAX_COMPARE_TEXT]
        new_txt = _join_tokens([x[0] for x in new_slice])[:MAX_COMPARE_TEXT]

        if tag == "delete":
            pg = new_items[min(j1, len(new_items) - 1)][1] if new_items else fallback_page
            opg = old_slice[0][1] if old_slice else fallback_old_page
            rects = merge_rects_by_line([x[2] for x in old_slice])
        else:
            pg = new_slice[0][1] if new_slice else fallback_page
            opg = old_slice[0][1] if old_slice else fallback_old_page
            # Group rects by page when comparing full document
            target_pg = pg
            rects = merge_rects_by_line([x[2] for x in new_slice if x[1] == target_pg])

        changes.append({
            "type": tag,
            "oldText": old_txt,
            "newText": new_txt,
            "page": pg,
            "oldPage": opg,
            "rects": [rect_to_list(r) for r in rects[:10]],
        })
    return changes


def cmd_compare(req: Dict[str, Any]) -> Dict[str, Any]:
    new_path = str(req.get("filePath") or "")
    old_path = str(req.get("otherFilePath") or "")
    if not old_path:
        return {"ok": False, "error": "缺少旧版 PDF 路径 otherFilePath"}
    max_changes = max(1, min(MAX_COMPARE_CHANGES, int(req.get("maxChanges") or MAX_COMPARE_CHANGES)))

    new_doc = open_pdf_or_raise(new_path)
    old_doc = open_pdf_or_raise(old_path)
    try:
        new_total = len(new_doc)
        old_total = len(old_doc)
        max_total = max(new_total, old_total)
        if max_total == 0:
            return {"ok": True, "mode": "page", "newPageCount": 0, "oldPageCount": 0, "totalChanges": 0, "changes": []}
        sp, sp_err = parse_strict_int(req, "startPage", default=1, min_val=1, max_val=max_total)
        if sp_err or sp is None:
            return {"ok": False, "error": sp_err or f"startPage 超出范围 (1–{max_total})"}
        ep_val: Optional[int] = None
        if "endPage" in req and req.get("endPage") is not None:
            ep_val, ep_err = parse_strict_int(req, "endPage", default=max_total, min_val=1, max_val=max_total)
            if ep_err or ep_val is None:
                return {"ok": False, "error": ep_err or f"endPage 超出范围 (1–{max_total})"}
            if ep_val < sp:
                return {"ok": False, "error": f"endPage ({ep_val}) 不能小于 startPage ({sp})"}
        ep_req = ep_val

        same_count = new_total == old_total
        changes: List[Dict[str, Any]] = []
        total_tokens = 0

        if same_count:
            mode = "page"
            ep = min(new_total, int(ep_req)) if ep_req is not None else new_total
            for pno1 in range(min(sp, new_total), max(sp, ep) + 1):
                if pno1 < 1 or pno1 > new_total:
                    continue
                old_toks = _tokenize_page_words(old_doc[pno1 - 1], pno1)
                new_toks = _tokenize_page_words(new_doc[pno1 - 1], pno1)
                total_tokens += len(old_toks) + len(new_toks)
                if len(old_toks) > MAX_COMPARE_TOKENS or len(new_toks) > MAX_COMPARE_TOKENS or total_tokens > MAX_COMPARE_TOKENS * 2:
                    return {"ok": False, "error": f"对比词数超过上限 ({MAX_COMPARE_TOKENS})，请通过 startPage/endPage 缩小页码范围。"}
                changes.extend(_diff_token_lists(old_toks, new_toks, pno1, pno1))
        else:
            mode = "full"
            ep_new = min(new_total, int(ep_req)) if ep_req is not None else new_total
            ep_old = min(old_total, int(ep_req)) if ep_req is not None else old_total
            old_all: List[Tuple[str, int, fitz.Rect]] = []
            new_all: List[Tuple[str, int, fitz.Rect]] = []
            for pno1 in range(min(sp, max(1, old_total)), ep_old + 1):
                if 1 <= pno1 <= old_total:
                    old_all.extend(_tokenize_page_words(old_doc[pno1 - 1], pno1))
            for pno1 in range(min(sp, max(1, new_total)), ep_new + 1):
                if 1 <= pno1 <= new_total:
                    new_all.extend(_tokenize_page_words(new_doc[pno1 - 1], pno1))
            if len(old_all) > MAX_COMPARE_TOKENS or len(new_all) > MAX_COMPARE_TOKENS:
                return {"ok": False, "error": f"对比词数超过上限 ({MAX_COMPARE_TOKENS})，请通过 startPage/endPage 缩小页码范围。"}
            changes = _diff_token_lists(old_all, new_all, min(sp, max(1, new_total)), min(sp, max(1, old_total)))

        truncated = len(changes) > max_changes
        return {
            "ok": True,
            "mode": mode,
            "newPageCount": new_total,
            "oldPageCount": old_total,
            "totalChanges": len(changes),
            "truncated": truncated,
            "changes": changes[:max_changes],
        }
    finally:
        old_doc.close()
        new_doc.close()


# =========================================================================
# 4. Translation: translate_extract / translate_apply
# =========================================================================


def _block_union_rect(lines: List[Dict[str, Any]]) -> fitz.Rect:
    acc = fitz.Rect(lines[0]["rect"])
    for ln in lines[1:]:
        acc |= ln["rect"]
    return acc


def cmd_translate_extract(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    has_pages_arg = "pages" in req and req.get("pages") is not None
    raw_pages = req.get("pages")
    has_range_arg = (
        ("startPage" in req and req.get("startPage") is not None)
        or ("endPage" in req and req.get("endPage") is not None)
    )
    doc = open_pdf_or_raise(file_path)
    try:
        total = len(doc)
        if total == 0:
            return {"ok": False, "error": "文档没有页面"}
        if has_pages_arg:
            pages, pages_err = validate_page_list(raw_pages, total, "pages")
            if pages_err or not pages:
                return {"ok": False, "error": pages_err or "pages 参数无效"}
        elif has_range_arg:
            sp, sp_err = parse_strict_int(req, "startPage", required=False, default=1, min_val=1, max_val=total)
            if sp_err or sp is None:
                return {"ok": False, "error": sp_err or f"startPage 超出有效范围 (1–{total})"}
            if "endPage" in req and req.get("endPage") is not None:
                ep, ep_err = parse_strict_int(req, "endPage", required=True, min_val=1, max_val=total)
                if ep_err or ep is None:
                    return {"ok": False, "error": ep_err or f"endPage 超出有效范围 (1–{total})"}
                if ep < sp:
                    return {"ok": False, "error": f"endPage={ep} 不能小于 startPage={sp}"}
            else:
                win_raw = req.get("defaultPageWindow")
                win = int(win_raw) if isinstance(win_raw, int) and not isinstance(win_raw, bool) and win_raw >= 1 else 5
                ep = min(total, sp + min(30, win) - 1)
            if ep - sp + 1 > 30:
                ep = sp + 29
            pages = list(range(sp, ep + 1))
        else:
            pages = list(range(1, min(total, 30) + 1))

        blocks_out: List[Dict[str, Any]] = []
        for pno1 in pages:
            page = doc[pno1 - 1]
            page_mid = float(page.rect.width) / 2.0
            d = page.get_text("dict")
            raw_blocks: List[Dict[str, Any]] = []
            for blk in d.get("blocks") or []:
                if blk.get("type") != 0:
                    continue
                kept_lines: List[Dict[str, Any]] = []
                for ln in blk.get("lines") or []:
                    ln_dir = ln.get("dir")
                    if isinstance(ln_dir, (list, tuple)) and len(ln_dir) >= 2:
                        dx, dy = float(ln_dir[0]), float(ln_dir[1])
                        if dx < 0.97 or abs(dy) > 0.24:
                            continue
                    spans = ln.get("spans") or []
                    lt = "".join(str(s.get("text") or "") for s in spans).replace("\u00a0", " ").strip()
                    if not lt:
                        continue
                    l_rect = fitz.Rect(ln.get("bbox", [0, 0, 0, 0]))
                    l_sizes: List[float] = []
                    l_colors: List[int] = []
                    l_fonts: List[str] = []
                    l_flags: List[int] = []
                    for s in spans:
                        if str(s.get("text") or "").strip():
                            l_sizes.append(float(s.get("size", 10.5)))
                            l_colors.append(int(s.get("color", 0)))
                            l_fonts.append(str(s.get("font", "")))
                            l_flags.append(int(s.get("flags", 0)))
                    kept_lines.append({
                        "rect": l_rect,
                        "segments": [(float(l_rect.x0), float(l_rect.x1), lt)],
                        "sizes": l_sizes,
                        "colors": l_colors,
                        "fonts": l_fonts,
                        "flags": l_flags,
                    })
                if not kept_lines:
                    continue
                raw_blocks.append({
                    "lines": kept_lines,
                    "bbox": _block_union_rect(kept_lines),
                    "merged": False,
                })

            # Merge single-line blocks split by inline icons (e.g. ORCID) or inline edits
            # without crossing two-column gutters.
            for idx_a, blk_a in enumerate(raw_blocks):
                if blk_a["merged"] or len(blk_a["lines"]) != 1:
                    continue
                la = blk_a["lines"][0]
                ra = la["rect"]
                sz_a = statistics.median(la["sizes"]) if la["sizes"] else 10.5
                merged_into = False
                for idx_b, blk_b in enumerate(raw_blocks):
                    if idx_a == idx_b or blk_b["merged"]:
                        continue
                    b_bbox = blk_b["bbox"]
                    for lb in blk_b["lines"]:
                        rb = lb["rect"]
                        y_ov = min(float(ra.y1), float(rb.y1)) - max(float(ra.y0), float(rb.y0))
                        min_h = max(1.0, min(float(ra.height), float(rb.height)))
                        if y_ov / min_h < 0.55:
                            continue
                        sz_l = statistics.median(lb["sizes"]) if lb["sizes"] else 10.5
                        if abs(sz_a - sz_l) > max(2.0, 0.25 * max(sz_a, sz_l)):
                            continue
                        # Reject overlapping text segments on x axis
                        if any(
                            min(float(ra.x1), sx1) - max(float(ra.x0), sx0) > 3.0
                            for sx0, sx1, _ in lb["segments"]
                        ):
                            continue
                        x_ov_b = min(float(ra.x1), float(b_bbox.x1)) - max(float(ra.x0), float(b_bbox.x0))
                        min_seg_gap = min(
                            max(0.0, float(ra.x0) - sx1, sx0 - float(ra.x1))
                            for sx0, sx1, _ in lb["segments"]
                        )
                        cond_inline_icon = x_ov_b > 0 and min_seg_gap <= 48.0
                        crosses_col_gutter = False
                        if len(blk_b["lines"]) >= 2:
                            all_right = all(float(ln_b["rect"].x0) >= page_mid - 4.0 for ln_b in blk_b["lines"])
                            all_left = all(float(ln_b["rect"].x1) <= page_mid + 4.0 for ln_b in blk_b["lines"])
                            if (all_right and float(ra.x1) <= page_mid + 4.0) or (
                                all_left and float(ra.x0) >= page_mid - 4.0
                            ):
                                crosses_col_gutter = True
                        cond_adjacent_span = (
                            not crosses_col_gutter
                            and min_seg_gap <= max(7.5, 0.55 * sz_l)
                            and abs(sz_a - sz_l) <= 1.2
                        )
                        if cond_inline_icon or cond_adjacent_span:
                            lb["segments"].extend(la["segments"])
                            lb["segments"].sort(key=lambda seg: seg[0])
                            lb["rect"] = lb["rect"] | ra
                            lb["sizes"].extend(la["sizes"])
                            lb["colors"].extend(la["colors"])
                            lb["fonts"].extend(la["fonts"])
                            lb["flags"].extend(la["flags"])
                            blk_b["bbox"] = _block_union_rect(blk_b["lines"])
                            blk_a["merged"] = True
                            merged_into = True
                            break
                    if merged_into:
                        break

            b_idx = 0
            for blk in raw_blocks:
                if blk["merged"]:
                    continue
                lines_text: List[str] = []
                sizes: List[float] = []
                colors: List[int] = []
                fonts: List[str] = []
                flags_list: List[int] = []
                line_rects: List[List[float]] = []
                for ln in blk["lines"]:
                    lt = " ".join(seg[2] for seg in ln["segments"]).strip()
                    lt = re.sub(r"\s+([,;:.])", r"\1", lt)
                    if lt:
                        lines_text.append(lt)
                        line_rects.append(rect_to_list(ln["rect"]))
                    sizes.extend(ln["sizes"])
                    colors.extend(ln["colors"])
                    fonts.extend(ln["fonts"])
                    flags_list.extend(ln["flags"])
                joined = "\n".join(lines_text).strip()
                if not joined:
                    continue
                # Skip pure numbers / punctuation or strings with < 2 letters/CJK chars
                alpha_cjk = re.findall(r"[A-Za-z\u4e00-\u9fff\u3400-\u4dbf]", joined)
                if len(alpha_cjk) < 2:
                    continue
                bb = blk["bbox"]
                blocks_out.append({
                    "id": f"p{pno1}b{b_idx}",
                    "page": pno1,
                    "bbox": rect_to_list(bb),
                    "lineRects": line_rects,
                    "text": joined,
                    "fontSize": round(statistics.median(sizes), 1) if sizes else 10.5,
                    "color": rgb_to_hex(int_color_to_rgb(colors[0])) if colors else "#000000",
                    "fontName": fonts[0] if fonts else "",
                    "flags": flags_list[0] if flags_list else 0,
                })
                b_idx += 1

        return {
            "ok": True,
            "pageCount": total,
            "pages": pages,
            "blockCount": len(blocks_out),
            "blocks": blocks_out,
        }
    finally:
        doc.close()


def cmd_translate_apply(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    mode = str(req.get("mode") or "overlay").strip().lower()
    output_path = str(req.get("outputPath") or "").strip()
    blocks = req.get("blocks") or []
    raw_trans = req.get("translations")

    if not isinstance(blocks, list) or len(blocks) == 0:
        return {
            "ok": False,
            "error": "未提供待翻译的文本块（blocks 为空）",
            "totalBlocks": 0,
            "translatedCount": 0,
            "appliedCount": 0,
            "missingBlockIds": [],
            "untranslatedPages": [],
        }

    trans_map: Dict[str, str] = {}
    if isinstance(raw_trans, dict):
        for k, v in raw_trans.items():
            if isinstance(k, str) and isinstance(v, str) and v.strip():
                trans_map[k] = v
    elif isinstance(raw_trans, list):
        for item in raw_trans:
            if isinstance(item, dict) and item.get("id") and isinstance(item.get("text"), str) and item["text"].strip():
                trans_map[str(item["id"])] = item["text"]

    if not trans_map:
        all_missing_ids = [str(b.get("id") or "") for b in blocks if isinstance(b, dict) and b.get("id")]
        all_pages = sorted(set(int(b.get("page") or 0) for b in blocks if isinstance(b, dict) and int(b.get("page") or 0) >= 1))
        return {
            "ok": False,
            "error": "未收到任何有效译文内容（translations 为空），已中止生成译文 PDF。",
            "totalBlocks": len(blocks),
            "translatedCount": 0,
            "appliedCount": 0,
            "missingBlockIds": all_missing_ids,
            "untranslatedPages": all_pages,
        }

    if not output_path:
        stem, ext = os.path.splitext(file_path)
        suffix = "_双语" if mode == "bilingual" else "_译文"
        output_path = f"{stem}{suffix}{ext or '.pdf'}"
    final_out = ensure_unique_output_path(output_path, file_path)

    src_doc = open_pdf_or_raise(file_path)
    out_doc = fitz.open()
    applied_count = 0

    try:
        total = len(src_doc)
        blocks_by_page: Dict[int, List[Dict[str, Any]]] = {}
        matched_ids: List[str] = []
        missing_block_ids: List[str] = []
        untranslated_pages_set = set()

        for blk in blocks:
            if not isinstance(blk, dict):
                continue
            bid = str(blk.get("id") or "")
            pno1 = int(blk.get("page") or 0)
            tr_text = trans_map.get(bid)
            if tr_text is None or not tr_text.strip():
                if bid:
                    missing_block_ids.append(bid)
                if 1 <= pno1 <= total:
                    untranslated_pages_set.add(pno1)
                continue
            if 1 <= pno1 <= total:
                matched_ids.append(bid)
                blocks_by_page.setdefault(pno1, []).append({**blk, "_translated": tr_text})

        untranslated_pages = sorted(untranslated_pages_set)
        if not blocks_by_page:
            return {
                "ok": False,
                "error": "所有译文块 ID 均未匹配到有效页面文本块，未生成译文 PDF。",
                "totalBlocks": len(blocks),
                "translatedCount": 0,
                "appliedCount": 0,
                "missingBlockIds": missing_block_ids,
                "untranslatedPages": untranslated_pages,
            }

        page_map: Dict[int, int] = {}
        if mode == "bilingual":
            raw_req_pages = req.get("pages")
            if isinstance(raw_req_pages, list) and len(raw_req_pages) > 0:
                target_pages: List[int] = []
                seen_p = set()
                for p in raw_req_pages:
                    if isinstance(p, int) and not isinstance(p, bool) and 1 <= p <= total and p not in seen_p:
                        seen_p.add(p)
                        target_pages.append(p)
            else:
                all_block_pages = {
                    int(blk.get("page") or 0)
                    for blk in blocks
                    if isinstance(blk, dict) and 1 <= int(blk.get("page") or 0) <= total
                }
                target_pages = sorted(all_block_pages | set(blocks_by_page.keys()))

            for pno1 in target_pages:
                # Always keep the original page in order
                out_doc.insert_pdf(src_doc, from_page=pno1 - 1, to_page=pno1 - 1)
                if pno1 in blocks_by_page:
                    out_doc.insert_pdf(src_doc, from_page=pno1 - 1, to_page=pno1 - 1)
                    page_map[pno1] = len(out_doc) - 1
                elif pno1 in untranslated_pages_set:
                    # Preserve alignment with an explicit pending-translation placeholder page
                    orig_rect = src_doc[pno1 - 1].rect
                    placeholder = out_doc.new_page(width=orig_rect.width, height=orig_rect.height)
                    notice = f"[第 {pno1} 页待补译 / Translation Pending - Page {pno1}]"
                    notice_box = fitz.Rect(
                        36.0,
                        max(36.0, orig_rect.height * 0.4),
                        max(120.0, orig_rect.width - 36.0),
                        max(96.0, orig_rect.height * 0.6),
                    )
                    font_path, _ = pick_font_file(notice)
                    insert_htmlbox_with_font(
                        placeholder,
                        notice_box,
                        notice,
                        font_path=font_path,
                        font_size=13.0,
                        color_rgb=(0.65, 0.15, 0.15),
                        align="center",
                        line_height=1.4,
                    )
                else:
                    # Pure image / blank / formula page with no translatable text blocks: keep paired copy
                    out_doc.insert_pdf(src_doc, from_page=pno1 - 1, to_page=pno1 - 1)
        else:
            out_doc.insert_pdf(src_doc)
            for pno1 in range(1, total + 1):
                page_map[pno1] = pno1 - 1

        for pno1, pblocks in blocks_by_page.items():
            out_idx = page_map.get(pno1)
            if out_idx is None:
                continue
            page = out_doc[out_idx]
            prepared: List[Dict[str, Any]] = []
            for blk in pblocks:
                bb = blk.get("bbox")
                if not isinstance(bb, list) or len(bb) != 4:
                    continue
                rect = fitz.Rect([float(x) for x in bb])
                if rect.is_empty:
                    continue
                bg = sample_background_color(page, rect)
                raw_line_rects = blk.get("lineRects")
                valid_line_rects: List[fitz.Rect] = []
                if isinstance(raw_line_rects, list):
                    for lr_raw in raw_line_rects:
                        if isinstance(lr_raw, list) and len(lr_raw) == 4:
                            lr = fitz.Rect([float(x) for x in lr_raw])
                            if not lr.is_empty:
                                valid_line_rects.append(lr)
                if not valid_line_rects:
                    valid_line_rects = [rect]
                prepared.append({
                    "rect": rect,
                    "lineRects": valid_line_rects,
                    "bg": bg,
                    "text": blk["_translated"],
                    "fontSize": float(blk.get("fontSize") or 10.5),
                    "color": parse_hex_color(str(blk.get("color") or "")) or (0.0, 0.0, 0.0),
                    "fontName": str(blk.get("fontName") or ""),
                    "flags": int(blk.get("flags") or 0),
                })

            if not prepared:
                continue

            for item in prepared:
                for lr in item["lineRects"]:
                    rr = fitz.Rect(lr.x0 - 0.5, lr.y0 - 0.5, lr.x1 + 0.5, lr.y1 + 0.5)
                    page.add_redact_annot(rr, fill=item["bg"])
            page.apply_redactions(
                images=fitz.PDF_REDACT_IMAGE_NONE,
                graphics=fitz.PDF_REDACT_LINE_ART_NONE,
            )

            crect = page_content_rect(page)
            for item in prepared:
                r = item["rect"]
                box_right = (
                    min(crect.x1 - 12.0, r.x1 + 4.0)
                    if r.width >= 40.0
                    else min(crect.x1 - 12.0, max(r.x1, r.x0 + 80.0))
                )
                box = fitz.Rect(
                    max(crect.x0, r.x0),
                    max(crect.y0, r.y0 - 1.0),
                    max(max(crect.x0, r.x0) + 12.0, box_right),
                    min(crect.y1 - 12.0, max(r.y1 + item["fontSize"] * 0.8, r.y0 + item["fontSize"] * 1.6)),
                )
                font_path, _ = pick_font_file(
                    item["text"],
                    orig_font_name=item["fontName"],
                    orig_flags=item["flags"],
                )
                insert_htmlbox_with_font(
                    page,
                    box,
                    item["text"],
                    font_path=font_path,
                    font_size=item["fontSize"],
                    color_rgb=item["color"],
                    align="left",
                    line_height=1.22,
                )
                applied_count += 1

        if applied_count == 0:
            return {
                "ok": False,
                "error": "译文排版写入数为 0（文本块坐标无效或无法排版），未生成译文 PDF。",
                "totalBlocks": len(blocks),
                "translatedCount": len(matched_ids),
                "appliedCount": 0,
                "missingBlockIds": missing_block_ids,
                "untranslatedPages": untranslated_pages,
            }

        tr_save_kwargs: Dict[str, Any] = {"garbage": 3, "deflate": True}
        if getattr(src_doc, "_gemini_was_encrypted", False):
            src_pw = get_request_password(file_path)
            if src_pw:
                tr_save_kwargs["encryption"] = fitz.PDF_ENCRYPT_AES_256
                tr_save_kwargs["user_pw"] = src_pw
                tr_save_kwargs["owner_pw"] = src_pw
        out_doc.save(final_out, **tr_save_kwargs)
        out_pages = len(out_doc)
        return {
            "ok": True,
            "mode": mode,
            "outputPath": final_out,
            "totalBlocks": len(blocks),
            "translatedCount": len(matched_ids),
            "appliedCount": applied_count,
            "missingBlockIds": missing_block_ids,
            "untranslatedPages": untranslated_pages,
            "pageCount": out_pages,
        }
    finally:
        out_doc.close()
        src_doc.close()


# =========================================================================
# 5. Stamp: stamp (header / footer / page_number / watermark / bates)
# =========================================================================


def cmd_stamp(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    raw_kind = req.get("kind")
    kind = str(raw_kind if raw_kind is not None else "page_number").strip().lower()
    valid_stamp_kinds = {"header", "footer", "page_number", "watermark", "bates"}
    if kind not in valid_stamp_kinds:
        return {
            "ok": False,
            "error": f"不支持的加盖类型 kind={raw_kind!r}，仅支持 {sorted(valid_stamp_kinds)}",
        }
    template = str(req.get("text") if req.get("text") is not None else "")
    position = str(req.get("position") or "").strip().lower()
    margin = float(req.get("margin") if req.get("margin") is not None else 24.0)
    bates_prefix = str(req.get("batesPrefix") or "")
    bates_start, bs_err = parse_strict_int(req, "batesStart", default=1)
    if bs_err or bates_start is None:
        return {"ok": False, "error": bs_err or "batesStart 必须为整数"}
    bates_digits, bd_err = parse_strict_int(req, "batesDigits", default=6, min_val=1, max_val=12)
    if bd_err or bates_digits is None:
        return {"ok": False, "error": bd_err or "batesDigits 必须为 1–12 的整数"}

    if not template:
        if kind == "page_number":
            template = "{page} / {total}"
        elif kind == "bates":
            template = "{bates}"
        elif kind == "watermark":
            template = "CONFIDENTIAL"
        else:
            return {"ok": False, "error": "header/footer 需要提供 text 内容"}

    font_size = float(req.get("fontSize") or (42.0 if kind == "watermark" else 9.5))
    color_rgb = parse_hex_color(str(req.get("color") or "")) or (
        (0.55, 0.55, 0.55) if kind == "watermark" else (0.25, 0.25, 0.25)
    )
    opacity = float(req.get("opacity") if req.get("opacity") is not None else (0.22 if kind == "watermark" else 1.0))
    opacity = max(0.05, min(1.0, opacity))
    rotate = float(req.get("rotate") if req.get("rotate") is not None else (-35.0 if kind == "watermark" else 0.0))

    doc = open_pdf_or_raise(file_path)
    warnings: List[str] = []
    stamped_pages: List[int] = []

    try:
        total = len(doc)
        has_pages_arg = "pages" in req and req.get("pages") is not None
        if has_pages_arg:
            target_pages, pages_err = validate_page_list(req.get("pages"), total, "pages")
            if pages_err or not target_pages:
                doc.close()
                return {
                    "ok": False,
                    "kind": kind,
                    "stampedPages": [],
                    "pageCount": total,
                    "error": pages_err or "pages 参数必须为非空有效页码数组，已拒绝扩展到全文。",
                }
            scope = "explicit_pages"
        else:
            target_pages = list(range(1, total + 1))
            scope = "all_pages"

        cjk_font: Optional[fitz.Font] = None
        latin_font: Optional[fitz.Font] = None
        font_cache: Dict[str, fitz.Font] = {}

        for seq_idx, pno1 in enumerate(target_pages):
            page = doc[pno1 - 1]
            if int(page.rotation or 0) != 0:
                warnings.append(f"第 {pno1} 页已旋转 ({page.rotation}°)，已跳过加盖内容。")
                continue
            bates_num = f"{bates_prefix}{str(bates_start + seq_idx).zfill(bates_digits)}"
            rendered = (
                template.replace("{page}", str(pno1))
                .replace("{total}", str(total))
                .replace("{bates}", bates_num)
            )
            if not rendered.strip():
                continue

            font_path, _ = pick_font_file(rendered)
            if font_path:
                if font_path not in font_cache:
                    try:
                        font_cache[font_path] = fitz.Font(fontfile=font_path)
                    except Exception:
                        font_cache[font_path] = fitz.Font("cjk") if has_cjk(rendered) else fitz.Font("helv")
                font_obj = font_cache[font_path]
            elif has_cjk(rendered):
                if cjk_font is None:
                    cjk_font = fitz.Font("cjk")
                font_obj = cjk_font
            else:
                if latin_font is None:
                    latin_font = fitz.Font("helv")
                font_obj = latin_font

            pw = float(page.rect.width)
            ph = float(page.rect.height)
            tw_len = font_obj.text_length(rendered, fontsize=font_size)
            tw = fitz.TextWriter(page.rect)

            if kind == "watermark":
                cx, cy = pw / 2.0, ph / 2.0
                origin = fitz.Point(cx - tw_len / 2.0, cy + font_size * 0.35)
                tw.append(origin, rendered, font=font_obj, fontsize=font_size)
                morph = (fitz.Point(cx, cy), fitz.Matrix(rotate)) if rotate else None
                tw.write_text(page, opacity=opacity, color=color_rgb, morph=morph)
            else:
                if kind == "header":
                    y = max(font_size + 4.0, margin + font_size * 0.5)
                    default_pos = "center"
                else:
                    y = min(ph - 6.0, ph - margin)
                    default_pos = "right" if kind == "bates" else "center"

                pos = position or default_pos
                if "left" in pos:
                    x = margin
                elif "right" in pos:
                    x = max(margin, pw - margin - tw_len)
                else:
                    x = max(margin, (pw - tw_len) / 2.0)

                origin = fitz.Point(x, y)
                tw.append(origin, rendered, font=font_obj, fontsize=font_size)
                morph = (origin, fitz.Matrix(rotate)) if rotate else None
                tw.write_text(page, opacity=opacity, color=color_rgb, morph=morph)

            stamped_pages.append(pno1)

        if stamped_pages:
            try:
                doc.subset_fonts()
            except Exception:
                pass
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
        else:
            doc.close()

        return {
            "ok": len(stamped_pages) > 0,
            "kind": kind,
            "scope": scope,
            "pageCount": total,
            "stampedPages": stamped_pages,
            "warnings": warnings,
            "error": None if stamped_pages else "未能向任何页面加盖内容",
        }
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


# =========================================================================
# 6. Structure: set_toc / read_links / add_link / set_metadata
# =========================================================================


def cmd_structure(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    action = str(req.get("action") or "").strip().lower()
    doc = open_pdf_or_raise(file_path)

    try:
        total = len(doc)
        if action == "set_toc":
            raw_toc = req.get("toc")
            if not isinstance(raw_toc, list):
                return {"ok": False, "error": "toc 必须是数组 [[level, title, page], ...]"}
            toc_clean: List[List[Any]] = []
            prev_lv = 0
            for idx, entry in enumerate(raw_toc):
                if not isinstance(entry, (list, tuple)) or len(entry) < 3:
                    return {"ok": False, "error": f"目录第 {idx + 1} 项格式无效，需为 [level, title, page]"}
                lv = int(entry[0])
                title = str(entry[1] or "").strip()
                pg = int(entry[2])
                if idx == 0 and lv != 1:
                    return {"ok": False, "error": "目录第一项层级必须为 1"}
                if lv < 1 or (idx > 0 and lv > prev_lv + 1):
                    return {"ok": False, "error": f"目录第 {idx + 1} 项层级跳变无效 ({prev_lv} -> {lv})"}
                if pg < 1 or pg > total:
                    return {"ok": False, "error": f"目录第 {idx + 1} 项页码超出范围 (1–{total})"}
                toc_clean.append([lv, title, pg])
                prev_lv = lv

            doc.set_toc(toc_clean)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {"ok": True, "action": "set_toc", "tocCount": len(toc_clean)}

        if action == "read_links":
            if total == 0:
                doc.close()
                return {"ok": True, "action": "read_links", "total": 0, "links": []}
            sp, sp_err = parse_strict_int(req, "startPage", default=1, min_val=1, max_val=total)
            if sp_err or sp is None:
                doc.close()
                return {"ok": False, "error": sp_err or f"startPage 超出范围 (1–{total})"}
            ep, ep_err = parse_strict_int(req, "endPage", default=total, min_val=1, max_val=total)
            if ep_err or ep is None:
                doc.close()
                return {"ok": False, "error": ep_err or f"endPage 超出范围 (1–{total})"}
            if ep < sp:
                doc.close()
                return {"ok": False, "error": f"endPage ({ep}) 不能小于 startPage ({sp})"}
            links_out: List[Dict[str, Any]] = []
            for pno1 in range(sp, ep + 1):
                page = doc[pno1 - 1]
                for lk in page.get_links() or []:
                    item: Dict[str, Any] = {
                        "page": pno1,
                        "kind": int(lk.get("kind", 0)),
                        "from": rect_to_list(fitz.Rect(lk.get("from", (0, 0, 0, 0)))),
                    }
                    if lk.get("uri"):
                        item["uri"] = str(lk["uri"])
                    if "page" in lk and lk.get("page") is not None and int(lk.get("page", -1)) >= 0:
                        item["targetPage"] = int(lk["page"]) + 1
                    links_out.append(item)
                    if len(links_out) >= 300:
                        break
                if len(links_out) >= 300:
                    break
            doc.close()
            return {"ok": True, "action": "read_links", "total": len(links_out), "links": links_out}

        if action == "add_link":
            pno1 = int(req.get("page") or 1)
            if pno1 < 1 or pno1 > total:
                return {"ok": False, "error": f"页码超出范围 (1–{total})"}
            page = doc[pno1 - 1]
            raw_rect = req.get("rect")
            search_text = str(req.get("searchText") or "").strip()
            if isinstance(raw_rect, list) and len(raw_rect) == 4:
                from_rect = fitz.Rect([float(x) for x in raw_rect])
            elif search_text:
                groups = find_text_quad_groups_on_page(page, search_text)
                if not groups:
                    return {"ok": False, "error": f"在第 {pno1} 页未找到「{search_text[:60]}」"}
                from_rect = quads_to_bounding_rect(groups[0])
            else:
                return {"ok": False, "error": "add_link 需要提供 rect 或 searchText"}

            uri = str(req.get("uri") or "").strip()
            target_page = req.get("targetPage")
            if uri:
                link_dict = {"kind": fitz.LINK_URI, "from": from_rect, "uri": uri}
            elif target_page is not None:
                tp = int(target_page)
                if tp < 1 or tp > total:
                    return {"ok": False, "error": f"targetPage 超出范围 (1–{total})"}
                link_dict = {"kind": fitz.LINK_GOTO, "from": from_rect, "page": tp - 1, "to": fitz.Point(0, 0)}
            else:
                return {"ok": False, "error": "add_link 需要提供 uri 或 targetPage"}

            page.insert_link(link_dict)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {
                "ok": True,
                "action": "add_link",
                "page": pno1,
                "from": rect_to_list(from_rect),
                "uri": uri or None,
                "targetPage": int(target_page) if target_page is not None else None,
            }

        if action == "set_metadata":
            patch = req.get("metadata")
            if not isinstance(patch, dict):
                return {"ok": False, "error": "metadata 必须是对象"}
            cur = dict(doc.metadata or {})
            for k in ("title", "author", "subject", "keywords", "creator", "producer"):
                if k in patch and patch[k] is not None:
                    cur[k] = str(patch[k])
            doc.set_metadata(cur)
            tmp_path = save_doc_atomic(doc, file_path)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {"ok": True, "action": "set_metadata", "metadata": cur}

        doc.close()
        return {"ok": False, "error": f"未知 structure 操作：{action}"}
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise


# =========================================================================
# 7. Export: extract_images / to_markdown / to_docx / compress
# =========================================================================


def _pixmap_to_rgb_png_bytes(pix: fitz.Pixmap) -> Tuple[bytes, int, int]:
    work = pix
    if work.colorspace is not None and work.colorspace.n > 3:
        work = fitz.Pixmap(fitz.csRGB, work)
    if work.alpha:
        if HAS_PIL and Image is not None:
            img = Image.open(io.BytesIO(work.tobytes("png"))).convert("RGB")
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            return buf.getvalue(), img.width, img.height
        work = fitz.Pixmap(work, 0)
    return work.tobytes("png"), work.width, work.height


def _make_thumbnail_b64(png_bytes: bytes, max_edge: int = 512) -> Tuple[str, int, int]:
    if HAS_PIL and Image is not None:
        img = Image.open(io.BytesIO(png_bytes)).convert("RGB")
        w, h = img.size
        if max(w, h) > max_edge:
            scale = max_edge / float(max(w, h))
            img = img.resize((max(1, int(w * scale)), max(1, int(h * scale))))
            w, h = img.size
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return base64.b64encode(buf.getvalue()).decode("ascii"), w, h
    return base64.b64encode(png_bytes).decode("ascii"), 0, 0


def cmd_export(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    action = str(req.get("action") or "").strip().lower()
    output_path = str(req.get("outputPath") or "").strip()

    if action == "extract_images":
        min_size = max(1, int(req.get("minSize") or 64))
        out_dir = str(req.get("outputDir") or "").strip()
        if not out_dir:
            stem, _ = os.path.splitext(file_path)
            out_dir = f"{stem}_images"
        os.makedirs(out_dir, exist_ok=True)
        doc = open_pdf_or_raise(file_path)
        saved_files: List[Dict[str, Any]] = []
        thumbs: List[Dict[str, Any]] = []
        seen_xrefs = set()
        try:
            total = len(doc)
            has_pages_arg = "pages" in req and req.get("pages") is not None
            if has_pages_arg:
                pages, pages_err = validate_page_list(req.get("pages"), total, "pages")
                if pages_err or not pages:
                    return {"ok": False, "action": "extract_images", "error": pages_err or "pages 参数无效"}
            else:
                pages = list(range(1, total + 1))
            for pno1 in pages:
                page = doc[pno1 - 1]
                for img_info in page.get_images(full=True) or []:
                    xref = int(img_info[0])
                    if xref in seen_xrefs:
                        continue
                    seen_xrefs.add(xref)
                    try:
                        pix = fitz.Pixmap(doc, xref)
                        if pix.width < min_size or pix.height < min_size:
                            continue
                        png_bytes, w, h = _pixmap_to_rgb_png_bytes(pix)
                    except Exception:
                        continue
                    dest = ensure_unique_output_path(os.path.join(out_dir, f"page{pno1}_img{xref}.png"), file_path)
                    with open(dest, "wb") as fh:
                        fh.write(png_bytes)
                    saved_files.append({"page": pno1, "path": dest, "widthPx": w, "heightPx": h})
                    if len(thumbs) < 4:
                        b64, tw, th = _make_thumbnail_b64(png_bytes, 512)
                        thumbs.append({
                            "mimeType": "image/png",
                            "dataBase64": b64,
                            "label": f"第 {pno1} 页图片 {os.path.basename(dest)}",
                            "widthPx": tw or w,
                            "heightPx": th or h,
                        })
            return {
                "ok": True,
                "action": "extract_images",
                "outputDir": os.path.abspath(out_dir),
                "imageCount": len(saved_files),
                "files": saved_files,
                "images": thumbs,
            }
        finally:
            doc.close()

    if action == "to_markdown":
        if not output_path:
            stem, _ = os.path.splitext(file_path)
            output_path = f"{stem}.md"
        final_out = ensure_unique_output_path(output_path, file_path)
        engine = "fallback"
        md_text = ""
        doc = open_pdf_or_raise(file_path)
        try:
            total = len(doc)
            has_pages_arg = "pages" in req and req.get("pages") is not None
            if has_pages_arg:
                target_pages_1, pages_err = validate_page_list(req.get("pages"), total, "pages")
                if pages_err or not target_pages_1:
                    return {"ok": False, "action": "to_markdown", "error": pages_err or "pages 参数无效"}
            else:
                target_pages_1 = list(range(1, total + 1))
            target_pages_0 = [p - 1 for p in target_pages_1]

            try:
                import pymupdf4llm  # type: ignore
                md_text = str(pymupdf4llm.to_markdown(doc, pages=target_pages_0) or "")
                engine = "pymupdf4llm"
            except Exception:
                sizes: List[float] = []
                for pno1 in target_pages_1[:10]:
                    for blk in (doc[pno1 - 1].get_text("dict").get("blocks") or []):
                        if blk.get("type") != 0:
                            continue
                        for ln in blk.get("lines") or []:
                            for sp in ln.get("spans") or []:
                                if str(sp.get("text") or "").strip():
                                    sizes.append(float(sp.get("size", 10.5)))
                body_sz = statistics.median(sizes) if sizes else 10.5
                parts: List[str] = []
                for pno1 in target_pages_1:
                    page = doc[pno1 - 1]
                    parts.append(f"<!-- Page {pno1} -->")
                    raw_text = page_text_reading_order(page)
                    if raw_text:
                        # Promote clear heading lines using dict scan
                        heading_map: Dict[str, int] = {}
                        for blk in (page.get_text("dict").get("blocks") or []):
                            if blk.get("type") != 0:
                                continue
                            for ln in blk.get("lines") or []:
                                spans = ln.get("spans") or []
                                txt = "".join(str(s.get("text") or "") for s in spans).strip()
                                if not txt or len(txt) > 90:
                                    continue
                                max_sz = max((float(s.get("size", 0)) for s in spans), default=0.0)
                                if max_sz >= body_sz + 4.0:
                                    heading_map[txt] = 1
                                elif max_sz >= body_sz + 1.8:
                                    heading_map[txt] = 2
                        md_lines: List[str] = []
                        for ln_str in raw_text.splitlines():
                            s = ln_str.strip()
                            lv = heading_map.get(s)
                            if lv:
                                md_lines.append("#" * lv + " " + s)
                            else:
                                md_lines.append(ln_str)
                        parts.append("\n".join(md_lines))
                    try:
                        tf = page.find_tables()
                        for tbl in (tf.tables if tf else []):
                            rows = tbl.extract() or []
                            if len(rows) >= 2:
                                clean_rows = [[str(c or "").replace("\n", " ").strip() for c in r] for r in rows]
                                hdr = "| " + " | ".join(clean_rows[0]) + " |"
                                sep = "| " + " | ".join(["---"] * len(clean_rows[0])) + " |"
                                body = ["| " + " | ".join(r) + " |" for r in clean_rows[1:]]
                                parts.append("\n".join([hdr, sep] + body))
                    except Exception:
                        pass
                md_text = "\n\n".join(parts).strip() + "\n"
        finally:
            doc.close()

        with open(final_out, "w", encoding="utf-8") as fh:
            fh.write(md_text)
        return {
            "ok": True,
            "action": "to_markdown",
            "engine": engine,
            "outputPath": final_out,
            "charCount": len(md_text),
            "preview": md_text[:700],
        }

    if action == "to_docx":
        try:
            from pdf2docx import Converter  # type: ignore
        except ImportError:
            return {"ok": False, "error": "未安装 pdf2docx，请先执行：pip install pdf2docx"}
        # Verify file exists, is readable, and password is unlocked before converting
        check_doc = open_pdf_or_raise(file_path)
        try:
            total_pages = len(check_doc)
        finally:
            check_doc.close()
        raw_pages = req.get("pages")
        pages_zero_based: Optional[List[int]] = None
        if raw_pages is not None:
            valid_pages, p_err = validate_page_list(raw_pages, total_pages, "pages")
            if p_err or not valid_pages:
                return {"ok": False, "error": p_err or "pages 无效"}
            pages_zero_based = [p - 1 for p in valid_pages]
        if not output_path:
            stem, _ = os.path.splitext(file_path)
            output_path = f"{stem}.docx"
        final_out = ensure_unique_output_path(output_path, file_path)
        pw = get_request_password(file_path)
        cv = Converter(file_path, password=pw) if pw else Converter(file_path)
        try:
            if pages_zero_based is not None:
                cv.convert(final_out, pages=pages_zero_based)
            else:
                cv.convert(final_out)
        finally:
            cv.close()
        return {"ok": True, "action": "to_docx", "outputPath": final_out}

    if action == "compress":
        image_dpi = max(72, min(300, int(req.get("imageDpi") or 150)))
        jpeg_quality = max(20, min(95, int(req.get("jpegQuality") or 75)))
        if not output_path:
            stem, ext = os.path.splitext(file_path)
            output_path = f"{stem}_压缩{ext or '.pdf'}"
        final_out = ensure_unique_output_path(output_path, file_path)
        before_bytes = os.path.getsize(file_path)
        doc = open_pdf_or_raise(file_path)
        try:
            if hasattr(doc, "rewrite_images"):
                try:
                    doc.rewrite_images(
                        dpi_threshold=image_dpi + 30,
                        dpi_target=image_dpi,
                        quality=jpeg_quality,
                    )
                except Exception:
                    pass
            try:
                doc.subset_fonts()
            except Exception:
                pass
            save_kwargs: Dict[str, Any] = {"garbage": 4, "deflate": True, "clean": True}
            if getattr(doc, "_gemini_was_encrypted", False):
                save_kwargs["encryption"] = fitz.PDF_ENCRYPT_KEEP
            doc.save(final_out, **save_kwargs)
        finally:
            doc.close()
        after_bytes = os.path.getsize(final_out)
        saved_pct = round((1.0 - (after_bytes / max(1, before_bytes))) * 100.0, 1)
        return {
            "ok": True,
            "action": "compress",
            "outputPath": final_out,
            "beforeBytes": before_bytes,
            "afterBytes": after_bytes,
            "savedPercent": saved_pct,
        }

    return {"ok": False, "error": f"未知 export 操作：{action}"}


# =========================================================================
# 8. Review workflow: summary / reply / set_status
# =========================================================================


def _read_annot_xref_state(doc: fitz.Document, xref: int) -> str:
    try:
        kind, val = doc.xref_get_key(xref, "State")
        if kind != "null" and val:
            return str(val).strip().strip("()")
    except Exception:
        pass
    return ""


def _read_annot_irt_xref(doc: fitz.Document, annot: fitz.Annot) -> int:
    try:
        if hasattr(annot, "irt_xref"):
            return int(annot.irt_xref or 0)
    except Exception:
        pass
    try:
        kind, val = doc.xref_get_key(annot.xref, "IRT")
        if kind == "xref" and val:
            m = re.match(r"(\d+)\s+0\s+R", str(val).strip())
            if m:
                return int(m.group(1))
    except Exception:
        pass
    return 0


def cmd_review(req: Dict[str, Any]) -> Dict[str, Any]:
    file_path = str(req.get("filePath") or "")
    action = str(req.get("action") or "summary").strip().lower()
    author = str(req.get("author") or "").strip() or str(os.environ.get("USERNAME") or "User")
    offset, off_err = parse_strict_int(req, "offset", default=0, min_val=0)
    if off_err or offset is None:
        return {"ok": False, "error": off_err or "offset 必须为 >= 0 的整数"}
    limit, lim_err = parse_strict_int(req, "limit", default=MAX_REVIEW_ROWS, min_val=1, max_val=500)
    if lim_err or limit is None:
        return {"ok": False, "error": lim_err or "limit 必须为 1–500 的整数"}
    target_page_filter = req.get("page")

    doc = open_pdf_or_raise(file_path)

    try:
        total_pages = len(doc)
        if action == "summary":
            filter_page: Optional[int] = None
            if target_page_filter is not None:
                if not is_strict_int(target_page_filter) or int(target_page_filter) < 1 or int(target_page_filter) > total_pages:
                    doc.close()
                    return {"ok": False, "error": f"无效的 page={target_page_filter!r}（有效范围 1–{total_pages}）"}
                filter_page = int(target_page_filter)

            name_counts, nm_counts = build_doc_annot_id_counts(doc)
            xref_to_id: Dict[int, str] = {}
            xref_to_page: Dict[int, int] = {}
            raw_list: List[Tuple[int, fitz.Page, fitz.Annot, str, str]] = []
            for pno in range(total_pages):
                pno1 = pno + 1
                page = doc[pno]
                for annot in page.annots() or []:
                    atype = annot.type[1] if annot.type and len(annot.type) > 1 else "Unknown"
                    aid = resolve_verifiable_annot_id(pno1, annot, atype, name_counts, nm_counts)
                    xref_id = f"xref:{pno1}:{annot.xref}"
                    xref_to_id[annot.xref] = aid
                    xref_to_page[annot.xref] = pno1
                    raw_list.append((pno1, page, annot, atype, xref_id))

            # Collect latest state per parent xref across full document
            state_by_parent: Dict[int, str] = {}
            for _pno1, _page, annot, _atype, _xref_id in raw_list:
                irt = _read_annot_irt_xref(doc, annot)
                st = _read_annot_xref_state(doc, annot.xref)
                if irt > 0 and st:
                    state_by_parent[irt] = st

            filtered_list = [item for item in raw_list if filter_page is None or item[0] == filter_page]
            total_rows = len(filtered_list)
            rows: List[Dict[str, Any]] = []
            for idx_r, (pno1, page, annot, atype, xref_id) in enumerate(filtered_list):
                if idx_r < offset or len(rows) >= limit:
                    continue
                info = annot.info or {}
                irt = _read_annot_irt_xref(doc, annot)
                st = _read_annot_xref_state(doc, annot.xref)
                is_state_marker = bool(irt > 0 and st)
                highlighted = ""
                if atype in ("Highlight", "Underline", "StrikeOut", "Squiggly"):
                    highlighted = re.sub(r"\s+", " ", (page.get_text("text", clip=annot.rect) or "").replace("\u00a0", " ")).strip()
                rows.append({
                    "id": xref_to_id.get(annot.xref, xref_id),
                    "xref": annot.xref,
                    "xrefId": xref_id,
                    "nm": str(info.get("id") or ""),
                    "iconName": str(info.get("name") or ""),
                    "page": pno1,
                    "type": atype,
                    "author": str(info.get("title") or ""),
                    "subject": str(info.get("subject") or ""),
                    "content": str(info.get("content") or ""),
                    "status": state_by_parent.get(annot.xref, st),
                    "isReply": bool(irt > 0 and not is_state_marker),
                    "isStatusMarker": is_state_marker,
                    "parentId": xref_to_id.get(irt, "") if irt > 0 else "",
                    "parentXref": irt if irt > 0 else None,
                    "parentPage": xref_to_page.get(irt) if irt > 0 else None,
                    "highlightedText": highlighted[:300],
                    "modifiedAt": str(info.get("modDate") or ""),
                })

            doc.close()
            returned_count = len(rows)
            has_more = (offset + returned_count) < total_rows
            return {
                "ok": True,
                "action": "summary",
                "pageCount": total_pages,
                "total": total_rows,
                "returned": returned_count,
                "offset": offset,
                "limit": limit,
                "truncated": has_more,
                "hasMore": has_more,
                "nextOffset": (offset + returned_count) if has_more else None,
                "rows": rows,
            }

        if action not in ("reply", "set_status"):
            doc.close()
            return {"ok": False, "error": f"未知 review 操作：{action}"}

        target_id = str(req.get("annotId") or "").strip()
        if not target_id:
            doc.close()
            return {"ok": False, "error": "缺少目标批注 annotId"}

        pages_range: Optional[List[int]] = None
        if target_page_filter is not None:
            if not is_strict_int(target_page_filter) or target_page_filter < 1 or target_page_filter > total_pages:
                doc.close()
                return {
                    "ok": False,
                    "error": f"无效的页码 page={target_page_filter!r}（文档共 {total_pages} 页）",
                }
            pages_range = [int(target_page_filter)]

        all_records = collect_doc_annotation_records(doc, pages_range=pages_range)
        status_res, found_rec, matched_recs = resolve_annot_record_by_id(all_records, target_id)

        if status_res == "ambiguous":
            doc.close()
            return {
                "ok": False,
                "ambiguous": True,
                "candidates": [
                    {
                        "id": c["xrefId"],
                        "verifiableId": c["id"],
                        "page": c["page"],
                        "type": c["type"],
                        "author": c["author"],
                        "content": c["content"][:120],
                        "rect": c["rect"],
                    }
                    for c in matched_recs
                ],
                "error": (
                    f"批注 ID「{target_id}」在文档中命中了 {len(matched_recs)} 条不同批注，"
                    "为防止写入错误页面已中止。请改用候选列表中的精确 ID（xref:页码:对象号）重试。"
                ),
            }

        if status_res != "ok" or found_rec is None:
            doc.close()
            return {"ok": False, "error": f"未找到批注 ID：{target_id}"}

        found_page: fitz.Page = found_rec["pageObj"]
        found_annot: fitz.Annot = found_rec["annot"]
        found_pno1: int = int(found_rec["page"])
        parent_verifiable_id = found_rec["id"]
        parent_xref_id = found_rec["xrefId"]

        if action == "reply":
            text = str(req.get("text") or "").strip()
            if not text:
                doc.close()
                return {"ok": False, "error": "回复内容 text 不能为空"}
            f_crect = page_content_rect(found_page)
            pt = fitz.Point(
                min(f_crect.x1 - 20.0, max(f_crect.x0 + 4.0, found_annot.rect.x1 + 4.0)),
                min(f_crect.y1 - 20.0, max(f_crect.y0 + 16.0, found_annot.rect.y0)),
            )
            rep = found_page.add_text_annot(pt, text, icon="Comment")
            rep_id = f"gemini_reply_{int(time.time() * 1000)}"
            rep.set_info(title=author, subject="批注回复", content=text)
            if hasattr(rep, "set_irt_xref"):
                rep.set_irt_xref(found_annot.xref)
            else:
                doc.xref_set_key(rep.xref, "IRT", f"{found_annot.xref} 0 R")
            rep.update()
            set_annot_unique_nm(doc, rep, rep_id)
            reply_xref = rep.xref
            tmp_path = save_doc_atomic(doc, file_path, garbage=1)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {
                "ok": True,
                "action": "reply",
                "page": found_pno1,
                "parentId": parent_verifiable_id,
                "parentXref": found_annot.xref,
                "parentXrefId": parent_xref_id,
                "replyId": rep_id,
                "replyXrefId": f"xref:{found_pno1}:{reply_xref}",
            }

        if action == "set_status":
            status = str(req.get("status") or "").strip()
            if status not in VALID_REVIEW_STATUSES:
                doc.close()
                return {
                    "ok": False,
                    "error": f"status 必须是 {sorted(VALID_REVIEW_STATUSES)} 之一",
                }
            f_crect = page_content_rect(found_page)
            pt = fitz.Point(
                min(f_crect.x1 - 20.0, max(f_crect.x0 + 4.0, found_annot.rect.x0)),
                min(f_crect.y1 - 20.0, max(f_crect.y0 + 16.0, found_annot.rect.y0)),
            )
            st_annot = found_page.add_text_annot(pt, f"{status} set by {author}", icon="Note")
            st_id = f"gemini_state_{int(time.time() * 1000)}"
            st_annot.set_info(title=author, subject="Review", content=f"{status} set by {author}")
            if hasattr(st_annot, "set_irt_xref"):
                st_annot.set_irt_xref(found_annot.xref)
            else:
                doc.xref_set_key(st_annot.xref, "IRT", f"{found_annot.xref} 0 R")
            doc.xref_set_key(st_annot.xref, "StateModel", "(Review)")
            doc.xref_set_key(st_annot.xref, "State", f"({status})")
            # Hidden flag (bit 2 = 2)
            st_annot.set_flags(int(st_annot.flags or 0) | 2)
            st_annot.update()
            set_annot_unique_nm(doc, st_annot, st_id)
            st_xref = st_annot.xref
            tmp_path = save_doc_atomic(doc, file_path, garbage=1)
            doc.close()
            finalize_atomic_replace(tmp_path, file_path)
            return {
                "ok": True,
                "action": "set_status",
                "page": found_pno1,
                "parentId": parent_verifiable_id,
                "parentXref": found_annot.xref,
                "parentXrefId": parent_xref_id,
                "statusAnnotId": st_id,
                "statusXrefId": f"xref:{found_pno1}:{st_xref}",
                "status": status,
            }

        doc.close()
        return {"ok": False, "error": f"未知 review 操作：{action}"}
    except Exception:
        try:
            doc.close()
        except Exception:
            pass
        raise
