import html as html_lib
import os
import re
import shutil
import statistics
import time
import unicodedata
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF

try:
    from PIL import Image  # noqa: F401
    HAS_PIL = True
except Exception:
    Image = None  # type: ignore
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

_PASSWORDS: Dict[str, str] = {}


class PdfPasswordRequired(Exception):
    """Raised when a PDF requires a user password that is missing or incorrect."""

    def __init__(self, file_path: str, message: str = "该 PDF 需要打开密码") -> None:
        super().__init__(message)
        self.file_path = os.path.abspath(file_path) if file_path else ""


def norm_path_key(file_path: str) -> str:
    return os.path.normcase(os.path.abspath(str(file_path or "").strip()))


def set_request_passwords(req: Dict[str, Any]) -> None:
    _PASSWORDS.clear()
    pw_map = req.get("passwords")
    if isinstance(pw_map, dict):
        for k, v in pw_map.items():
            if isinstance(k, str) and isinstance(v, str) and k.strip():
                _PASSWORDS[norm_path_key(k)] = v


def clear_request_passwords() -> None:
    _PASSWORDS.clear()


def get_request_password(file_path: str) -> Optional[str]:
    if not file_path:
        return None
    return _PASSWORDS.get(norm_path_key(file_path))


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


def insert_htmlbox_with_font(
    page: fitz.Page,
    box_rect: fitz.Rect,
    text: str,
    *,
    font_path: Optional[str] = None,
    font_size: float = 11.0,
    color_rgb: Tuple[float, float, float] = (0.0, 0.0, 0.0),
    align: str = "left",
    line_height: float = 1.25,
) -> Tuple[Optional[float], Optional[float]]:
    """Render wrapped HTML text inside `box_rect` using a local font archive when available."""
    safe_align = align if align in ("left", "center", "right", "justify") else "left"
    hex_color = rgb_to_hex(color_rgb)
    escaped_html = html_lib.escape(text).replace("\r\n", "\n").replace("\n", "<br/>")
    font_fname = os.path.basename(font_path) if font_path else ""
    if font_fname and os.path.isdir(WINDOWS_FONTS_DIR):
        css = (
            f"@font-face {{ font-family: GemEditFont; src: url({font_fname}); }} "
            f"body {{ margin: 0; padding: 0; font-family: GemEditFont, sans-serif; "
            f"font-size: {font_size}pt; line-height: {line_height}; color: {hex_color}; text-align: {safe_align}; }}"
        )
        arch = fitz.Archive(WINDOWS_FONTS_DIR)
        return page.insert_htmlbox(box_rect, f"<body>{escaped_html}</body>", css=css, archive=arch)
    css = (
        f"body {{ margin: 0; padding: 0; font-family: sans-serif; "
        f"font-size: {font_size}pt; line-height: {line_height}; color: {hex_color}; text-align: {safe_align}; }}"
    )
    return page.insert_htmlbox(box_rect, f"<body>{escaped_html}</body>", css=css)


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


def rect_area(r: fitz.Rect) -> float:
    return max(0.0, float(r.width)) * max(0.0, float(r.height)) if not r.is_empty else 0.0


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
        line_count = max(1, len([ln for ln in raw.splitlines() if ln.strip()]))
        if line_count == 1:
            if len(quads) == 1:
                return [[quads[0]]]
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

        merged_lines = merge_rects_by_line(matched_rects)
        if merged_lines:
            groups.append([r.quad for r in merged_lines])
        pos = match_end

    return groups


def pick_group_by_anchor(
    groups: List[List[fitz.Quad]],
    anchor_rect: List[float],
) -> List[fitz.Quad]:
    """Select the quad group with largest overlap against `anchor_rect`, else nearest center."""
    if not groups:
        return []
    if len(groups) == 1 or not isinstance(anchor_rect, list) or len(anchor_rect) != 4:
        return groups[0]
    try:
        ar = fitz.Rect([float(x) for x in anchor_rect])
    except Exception:
        return groups[0]
    if ar.is_empty:
        return groups[0]

    acx = (ar.x0 + ar.x1) / 2.0
    acy = (ar.y0 + ar.y1) / 2.0
    best_group = groups[0]
    best_overlap = -1.0
    best_dist_sq = float("inf")

    for g in groups:
        br = quads_to_bounding_rect(g)
        ov = rect_area(br & ar)
        gcx = (br.x0 + br.x1) / 2.0
        gcy = (br.y0 + br.y1) / 2.0
        dist_sq = (gcx - acx) ** 2 + (gcy - acy) ** 2
        if ov > best_overlap or (ov == best_overlap and dist_sq < best_dist_sq):
            best_overlap = ov
            best_dist_sq = dist_sq
            best_group = g
    return best_group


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
        if med[0] > 0.96 and med[1] > 0.96 and med[2] > 0.96:
            return (1.0, 1.0, 1.0)
        return (round(med[0], 4), round(med[1], 4), round(med[2], 4))
    except Exception:
        return (1.0, 1.0, 1.0)


def _cluster_blocks_reading_order(blocks: List[Dict[str, Any]], page_width: float) -> List[Dict[str, Any]]:
    """Order text blocks into human reading order (full-width bands + left-to-right columns)."""
    valid: List[Dict[str, Any]] = []
    for b in blocks:
        if b.get("type") != 0:
            continue
        bb = b.get("bbox") or (0, 0, 0, 0)
        if bb[2] <= bb[0] or bb[3] <= bb[1]:
            continue
        valid.append(b)
    if len(valid) <= 1:
        return valid

    wide_thresh = max(120.0, page_width * 0.62)
    by_top = sorted(valid, key=lambda b: (float(b["bbox"][1]), float(b["bbox"][0])))

    ordered: List[Dict[str, Any]] = []
    narrow_band: List[Dict[str, Any]] = []

    def flush_narrow_band(items: List[Dict[str, Any]]) -> None:
        if not items:
            return
        cols: List[Dict[str, Any]] = []
        for blk in sorted(items, key=lambda b: float(b["bbox"][0])):
            bx0, _, bx1, _ = [float(v) for v in blk["bbox"]]
            bw = max(1.0, bx1 - bx0)
            placed = False
            for col in cols:
                ox0 = max(bx0, col["x0"])
                ox1 = min(bx1, col["x1"])
                overlap = max(0.0, ox1 - ox0)
                min_w = min(bw, max(1.0, col["x1"] - col["x0"]))
                if overlap >= 0.35 * min_w:
                    col["blocks"].append(blk)
                    col["x0"] = min(col["x0"], bx0)
                    col["x1"] = max(col["x1"], bx1)
                    placed = True
                    break
            if not placed:
                cols.append({"x0": bx0, "x1": bx1, "blocks": [blk]})
        cols.sort(key=lambda c: c["x0"])
        for col in cols:
            col["blocks"].sort(key=lambda b: (float(b["bbox"][1]), float(b["bbox"][0])))
            for blk in col["blocks"]:
                blk["_col_x0"] = col["x0"]
                blk["_col_x1"] = col["x1"]
                ordered.append(blk)

    for blk in by_top:
        bx0, _, bx1, _ = [float(v) for v in blk["bbox"]]
        if (bx1 - bx0) >= wide_thresh:
            flush_narrow_band(narrow_band)
            narrow_band = []
            blk["_col_x0"] = bx0
            blk["_col_x1"] = bx1
            ordered.append(blk)
        else:
            narrow_band.append(blk)
    flush_narrow_band(narrow_band)
    return ordered


def page_text_reading_order(page: fitz.Page) -> str:
    """Extract page text ordered into human reading order (respecting multi-column layouts)."""
    try:
        d = page.get_text("dict")
    except Exception:
        return (page.get_text("text", sort=False) or "").replace("\u00a0", " ").strip()

    page_w = float(page.rect.width)
    span_gap_thresh = max(36.0, page_w * 0.08)
    line_items: List[Dict[str, Any]] = []

    for blk in d.get("blocks") or []:
        if blk.get("type") != 0:
            continue
        for ln in blk.get("lines") or []:
            spans = [s for s in (ln.get("spans") or []) if str(s.get("text") or "").replace("\u00a0", " ").strip()]
            if not spans:
                continue
            spans.sort(key=lambda s: float((s.get("bbox") or (0, 0, 0, 0))[0]))
            # Split line horizontally when a wide column gutter separates spans on the same baseline
            groups: List[List[Dict[str, Any]]] = [[spans[0]]]
            for sp in spans[1:]:
                prev = groups[-1][-1]
                prev_x1 = float((prev.get("bbox") or (0, 0, 0, 0))[2])
                cur_x0 = float((sp.get("bbox") or (0, 0, 0, 0))[0])
                if (cur_x0 - prev_x1) >= span_gap_thresh:
                    groups.append([sp])
                else:
                    groups[-1].append(sp)
            for grp in groups:
                x0 = min(float(s["bbox"][0]) for s in grp)
                y0 = min(float(s["bbox"][1]) for s in grp)
                x1 = max(float(s["bbox"][2]) for s in grp)
                y1 = max(float(s["bbox"][3]) for s in grp)
                txt = "".join(str(s.get("text") or "") for s in grp).replace("\u00a0", " ").strip()
                if txt and x1 > x0 and y1 > y0:
                    line_items.append({
                        "type": 0,
                        "bbox": (x0, y0, x1, y1),
                        "text": txt,
                    })

    if not line_items:
        return ""

    ordered = _cluster_blocks_reading_order(line_items, page_w)
    paragraphs: List[str] = []
    cur_lines: List[str] = []
    prev_item: Optional[Dict[str, Any]] = None

    for item in ordered:
        if prev_item is None:
            cur_lines = [item["text"]]
        else:
            same_col = (
                abs(float(item.get("_col_x0", 0)) - float(prev_item.get("_col_x0", 0))) < 20.0
                and abs(float(item.get("_col_x1", 0)) - float(prev_item.get("_col_x1", 0))) < 20.0
            )
            prev_h = max(6.0, float(prev_item["bbox"][3]) - float(prev_item["bbox"][1]))
            gap_y = float(item["bbox"][1]) - float(prev_item["bbox"][3])
            if same_col and -prev_h <= gap_y <= prev_h * 1.15:
                cur_lines.append(item["text"])
            else:
                paragraphs.append("\n".join(cur_lines))
                cur_lines = [item["text"]]
        prev_item = item

    if cur_lines:
        paragraphs.append("\n".join(cur_lines))
    return "\n\n".join(paragraphs).strip()


def ensure_unique_output_path(output_path: str, source_path: str = "") -> str:
    """Ensure output path never collides with source_path or overwrites an existing file."""
    abs_out = os.path.abspath(output_path)
    src_norm = norm_path_key(source_path) if source_path else ""
    stem, ext = os.path.splitext(abs_out)
    candidate = abs_out
    idx = 2
    while (src_norm and norm_path_key(candidate) == src_norm) or os.path.exists(candidate):
        candidate = f"{stem} ({idx}){ext}"
        idx += 1
        if idx > 1000:
            candidate = f"{stem}_{int(time.time())}{ext}"
            break
    os.makedirs(os.path.dirname(candidate), exist_ok=True)
    return candidate


def save_doc_atomic(doc: fitz.Document, target_path: str) -> str:
    """Save PDF to a temp file in the same directory and return the temp file path."""
    target_dir = os.path.dirname(os.path.abspath(target_path))
    os.makedirs(target_dir, exist_ok=True)
    tmp_path = os.path.join(
        target_dir,
        f".gemini_pdf_tmp_{os.getpid()}_{int(time.time() * 1000)}.pdf",
    )
    save_kwargs: Dict[str, Any] = {"garbage": 3, "deflate": True}
    if getattr(doc, "_gemini_was_encrypted", False):
        save_kwargs["encryption"] = fitz.PDF_ENCRYPT_KEEP
    doc.save(tmp_path, **save_kwargs)
    return tmp_path


def finalize_atomic_replace(tmp_path: str, target_path: str, max_retries: int = 20) -> None:
    last_err: Optional[Exception] = None
    for attempt in range(max_retries + 1):
        try:
            os.replace(tmp_path, target_path)
            return
        except OSError as exc:
            last_err = exc
            if attempt < max_retries:
                time.sleep(0.15)
                continue
    # Last-resort fallback for Windows indexers/handles that block rename/replace
    try:
        shutil.copyfile(tmp_path, target_path)
        try:
            os.unlink(tmp_path)
        except Exception:
            pass
        return
    except Exception as copy_exc:
        last_err = copy_exc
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
    was_encrypted = bool(doc.is_encrypted)
    if was_encrypted:
        try:
            doc.authenticate("")
        except Exception:
            pass
    if doc.is_encrypted:
        pw = get_request_password(file_path)
        if pw is not None:
            try:
                doc.authenticate(pw)
            except Exception:
                pass
    if doc.is_encrypted:
        doc.close()
        raise PdfPasswordRequired(file_path, "该 PDF 需要打开密码")
    if was_encrypted:
        try:
            setattr(doc, "_gemini_was_encrypted", True)
        except Exception:
            pass
    return doc
