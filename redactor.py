"""Deterministic redaction of emails and phone numbers from text PDFs.

The detector does not depend on resume layout or field labels. It reads every
page as a character stream with glyph boxes, finds emails and phone numbers
with fixed patterns / libphonenumber, then permanently removes those glyphs.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from pathlib import Path

import pymupdf as fitz
import phonenumbers
from phonenumbers import Leniency, PhoneNumberMatcher
from PIL import Image

DEFAULT_LOGO_PATH = Path(__file__).resolve().parent / "assets" / "transcend-logo.png"

# Emails, including light spacing around @ and .
EMAIL_RE = re.compile(
    r"(?<![A-Za-z._%+\-])"
    r"[A-Za-z0-9._%+\-]+"
    r"\s*@\s*"
    r"[A-Za-z0-9\-]+"
    r"(?:\s*\.\s*[A-Za-z0-9\-]+)*"
    r"\s*\.\s*"
    r"[A-Za-z]{2,24}"
    r"(?![A-Za-z0-9._%+\-])"
)

# Strict form used after whitespace is removed from the page stream.
# Common TLDs are listed first so "gmail.comNextWord" still yields "gmail.com".
STRICT_EMAIL_RE = re.compile(
    r"(?<![A-Za-z._%+\-])"
    r"[A-Za-z0-9._%+\-]{1,64}"
    r"@"
    r"[A-Za-z0-9\-]+"
    r"(?:\.[A-Za-z0-9\-]+)*"
    r"\.(?:com|in|org|net|edu|gov|co|io|ai|me|info|biz|us|uk|au|ca|de|fr|sg|ae|[A-Za-z]{2,24}(?![A-Za-z]))"
)

# Common resume obfuscations: name [at] domain [dot] com
OBFUSCATED_EMAIL_RE = re.compile(
    r"(?<![A-Za-z0-9._%+\-])"
    r"[A-Za-z0-9._%+\-]+"
    r"\s*(?:\[at\]|\(at\)|\sat\s)\s*"
    r"[A-Za-z0-9\-]+"
    r"(?:\s*(?:\[dot\]|\(dot\)|\sdot\s|\.)\s*[A-Za-z0-9\-]+)+"
    r"(?![A-Za-z0-9._%+\-])",
    re.I,
)

# Indian mobile numbers that libphonenumber can miss when separators are odd.
IN_MOBILE_RE = re.compile(
    r"(?<!\d)(?:\+?\s*91[\s\-.]*)?[6-9](?:[\s\-.]*\d){9}(?!\d)"
)

ZERO_WIDTH = {
    "\u200b",
    "\u200c",
    "\u200d",
    "\ufeff",
    "\u2060",
    "\u00ad",
}

CHAR_FOLD = str.maketrans(
    {
        "\u00a0": " ",
        "\u2007": " ",
        "\u202f": " ",
        "\u2009": " ",
        "\u2008": " ",
        "\u2002": " ",
        "\u2003": " ",
        "\t": " ",
        "\r": "\n",
        "\u2010": "-",
        "\u2011": "-",
        "\u2012": "-",
        "\u2013": "-",
        "\u2014": "-",
        "\u2212": "-",
        "\uff20": "@",
        "\ufe6b": "@",
    }
)

PHONE_REGIONS = ("IN", "US", "GB", "AE", "SG", "AU", "CA", "DE", "FR", "NL")

TEXT_FLAGS = fitz.TEXT_PRESERVE_WHITESPACE


@dataclass
class SensitiveMatch:
    kind: str
    value: str
    page: int
    rects: list[fitz.Rect] = field(default_factory=list)


@dataclass
class RedactionReport:
    pages: int
    emails: list[str]
    phones: list[str]
    redaction_count: int
    text_chars: int
    likely_scanned: bool
    warnings: list[str] = field(default_factory=list)
    candidate_name: str = ""
    details_added: bool = False
    details_page: int = -1


class ScannedPdfError(ValueError):
    """Raised when a PDF has too little extractable text to redact safely."""


def _fold_char(ch: str) -> str:
    if ch in ZERO_WIDTH:
        return ""
    return ch.translate(CHAR_FOLD)


def _page_char_items(page: fitz.Page) -> list[tuple[str, fitz.Rect | None]]:
    """Return reading-order characters and their glyph boxes."""
    items: list[tuple[str, fitz.Rect | None]] = []
    raw = page.get_text("rawdict", flags=TEXT_FLAGS)
    for block in raw.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            line_has_chars = False
            for span in line.get("spans", []):
                for glyph in span.get("chars", []):
                    raw_c = glyph.get("c") or ""
                    bbox = glyph.get("bbox")
                    rect = fitz.Rect(bbox) if bbox else None
                    for ch in raw_c:
                        folded = _fold_char(ch)
                        if not folded:
                            continue
                        for out_ch in folded:
                            items.append((out_ch, rect))
                            line_has_chars = True
            if line_has_chars:
                items.append(("\n", None))
        if items and items[-1][0] != "\n":
            items.append(("\n", None))
    return items


def _normalize_for_match(
    items: list[tuple[str, fitz.Rect | None]],
) -> tuple[str, list[int]]:
    """Collapse whitespace so split phones/emails still match as one string.

    Returns the normalized text and, for each normalized character, the index
    of the original item it came from.
    """
    chars: list[str] = []
    index_map: list[int] = []
    prev_space = True
    for i, (ch, _rect) in enumerate(items):
        if ch.isspace():
            if not prev_space:
                chars.append(" ")
                index_map.append(i)
                prev_space = True
            continue
        chars.append(ch)
        index_map.append(i)
        prev_space = False
    if chars and chars[-1] == " ":
        chars.pop()
        index_map.pop()
    return "".join(chars), index_map


def _compact_for_match(
    items: list[tuple[str, fitz.Rect | None]],
) -> tuple[str, list[int]]:
    """Drop whitespace so letter-spaced or oddly extracted contacts still match."""
    chars: list[str] = []
    index_map: list[int] = []
    for i, (ch, _rect) in enumerate(items):
        if ch.isspace():
            continue
        chars.append(ch)
        index_map.append(i)
    return "".join(chars), index_map


def _tokens_from_items(
    items: list[tuple[str, fitz.Rect | None]],
) -> list[tuple[str, int, int]]:
    tokens: list[tuple[str, int, int]] = []
    i = 0
    n = len(items)
    while i < n:
        if items[i][0].isspace():
            i += 1
            continue
        j = i
        while j < n and not items[j][0].isspace():
            j += 1
        tokens.append(("".join(items[k][0] for k in range(i, j)), i, j - 1))
        i = j
    return tokens


def _letter_spaced_runs(
    tokens: list[tuple[str, int, int]],
) -> list[tuple[int, int, str]]:
    """Return concatenated runs of single-character tokens, used for tracked-out text."""
    runs: list[tuple[int, int, str]] = []
    i = 0
    while i < len(tokens):
        if len(tokens[i][0]) != 1:
            i += 1
            continue
        j = i
        while j < len(tokens) and len(tokens[j][0]) == 1:
            j += 1
        if j - i >= 5:
            text = "".join(tokens[k][0] for k in range(i, j))
            runs.append((tokens[i][1], tokens[j - 1][2], text))
        i = j
    return runs


def _original_neighbor(items: list[tuple[str, fitz.Rect | None]], index: int, step: int) -> str:
    i = index + step
    while 0 <= i < len(items):
        ch = items[i][0]
        if not ch.isspace():
            return ch
        i += step
    return ""


def _glyphs_single_line(rects: list[fitz.Rect], y_tol: float = 2.5) -> bool:
    if not rects:
        return False
    y0 = rects[0].y0
    return all(abs(rect.y0 - y0) <= y_tol for rect in rects)


def _overlaps_existing(rects: list[fitz.Rect], matches: list[SensitiveMatch]) -> bool:
    for match in matches:
        for existing in match.rects:
            grown = fitz.Rect(existing)
            grown += (-1.0, -1.0, 1.0, 1.0)
            if any(grown.intersects(rect) for rect in rects):
                return True
    return False


def _glyphs_are_local(rects: list[fitz.Rect]) -> bool:
    """Reject compact matches that jump across word gaps or distant lines."""
    if len(rects) <= 1:
        return True
    ordered = sorted(rects, key=lambda r: (round(r.y0, 1), r.x0))
    gaps: list[float] = []
    for prev, cur in zip(ordered, ordered[1:]):
        same_line = abs(prev.y0 - cur.y0) <= max(prev.height, cur.height) * 0.7
        if not same_line:
            if cur.y0 - prev.y1 > max(prev.height, cur.height) * 1.8:
                return False
            continue
        gaps.append(cur.x0 - prev.x1)
    if not gaps:
        return True
    median_gap = sorted(gaps)[len(gaps) // 2]
    limit = max(median_gap + 2.4, median_gap * 2.6, 2.8)
    return all(gap <= limit for gap in gaps)


def _merge_line_rects(rects: list[fitz.Rect], y_tol: float = 2.0) -> list[fitz.Rect]:
    if not rects:
        return []
    unused = sorted(rects, key=lambda r: (r.y0, r.x0))
    groups: list[list[fitz.Rect]] = []
    for rect in unused:
        placed = False
        for group in groups:
            if abs(group[0].y0 - rect.y0) <= y_tol:
                group.append(rect)
                placed = True
                break
        if not placed:
            groups.append([rect])
    merged: list[fitz.Rect] = []
    for group in groups:
        union = fitz.Rect(group[0])
        for rect in group[1:]:
            union |= rect
        union += (-0.6, -0.6, 0.6, 0.6)
        merged.append(union)
    return merged


def _glyph_rects_for_span(
    items: list[tuple[str, fitz.Rect | None]],
    index_map: list[int],
    start: int,
    end: int,
) -> list[fitz.Rect]:
    rects: list[fitz.Rect] = []
    start = max(0, start)
    end = min(len(index_map), end)
    if start >= end:
        return []
    orig_start = index_map[start]
    orig_end = index_map[end - 1]
    for i in range(orig_start, orig_end + 1):
        rect = items[i][1]
        if rect is not None and rect.is_valid and not rect.is_empty:
            rects.append(fitz.Rect(rect))
    return rects


def _rects_for_norm_span(
    items: list[tuple[str, fitz.Rect | None]],
    index_map: list[int],
    start: int,
    end: int,
) -> list[fitz.Rect]:
    return _merge_line_rects(_glyph_rects_for_span(items, index_map, start, end))


def _phones_in_text(text: str, default_region: str) -> list[tuple[int, int, str]]:
    found: dict[tuple[int, int], str] = {}
    regions: list[str] = []
    for region in (default_region, *PHONE_REGIONS):
        region = (region or "").upper()
        if region and region not in regions:
            regions.append(region)

    for region in regions:
        try:
            matcher = PhoneNumberMatcher(text, region, leniency=Leniency.VALID)
        except Exception:
            continue
        for match in matcher:
            number = match.number
            if not phonenumbers.is_valid_number(number):
                continue
            found[(match.start, match.end)] = match.raw_string

    for match in IN_MOBILE_RE.finditer(text):
        digits = re.sub(r"\D", "", match.group())
        if digits.startswith("91") and len(digits) == 12:
            national = digits[2:]
        else:
            national = digits
        if len(national) == 10 and national[0] in "6789":
            found[(match.start(), match.end())] = match.group()

    return _dedupe_spans([(s, e, v) for (s, e), v in found.items()])


def _emails_in_text(text: str, *, compact: bool = False) -> list[tuple[int, int, str]]:
    found: list[tuple[int, int, str]] = []
    regexes = (STRICT_EMAIL_RE,) if compact else (EMAIL_RE, OBFUSCATED_EMAIL_RE)
    for regex in regexes:
        for match in regex.finditer(text):
            found.append((match.start(), match.end(), match.group()))
    return _dedupe_spans(found)


def _dedupe_spans(spans: list[tuple[int, int, str]]) -> list[tuple[int, int, str]]:
    """Keep longer spans when matches overlap."""
    spans = sorted(spans, key=lambda s: (s[0], -(s[1] - s[0])))
    kept: list[tuple[int, int, str]] = []
    for start, end, value in spans:
        overlapped = False
        for i, (ks, ke, kv) in enumerate(kept):
            if start < ke and end > ks:
                if (end - start) > (ke - ks):
                    kept[i] = (start, end, value)
                overlapped = True
                break
        if not overlapped:
            kept.append((start, end, value))
    kept.sort(key=lambda s: s[0])
    return kept


def _search_fallback(page: fitz.Page, value: str) -> list[fitz.Rect]:
    queries = [value, re.sub(r"\s+", " ", value).strip(), re.sub(r"\s+", "", value)]
    rects: list[fitz.Rect] = []
    seen: set[tuple[float, float, float, float]] = set()
    for query in queries:
        if not query:
            continue
        try:
            hits = page.search_for(query)
        except Exception:
            hits = []
        for rect in hits:
            key = (round(rect.x0, 2), round(rect.y0, 2), round(rect.x1, 2), round(rect.y1, 2))
            if key not in seen:
                seen.add(key)
                rects.append(rect)
    return rects


def _collect_text_matches(
    text: str, default_region: str, *, compact: bool = False
) -> list[tuple[str, int, int, str]]:
    detected: list[tuple[str, int, int, str]] = []
    for start, end, value in _emails_in_text(text, compact=compact):
        detected.append(("email", start, end, value))
    for start, end, value in _phones_in_text(text, default_region):
        detected.append(("phone", start, end, value))
    return detected


def find_sensitive_on_page(
    page: fitz.Page,
    page_index: int,
    default_region: str = "IN",
) -> list[SensitiveMatch]:
    items = _page_char_items(page)
    matches: list[SensitiveMatch] = []
    seen_values: set[tuple[str, str]] = set()

    def add_match(kind: str, value: str, rects: list[fitz.Rect]) -> None:
        cleaned = re.sub(r"\s+", "", value) if kind == "email" else value.strip()
        key = (kind, cleaned.lower())
        if key in seen_values and rects:
            # Still keep extra visual occurrences of the same value.
            matches.append(
                SensitiveMatch(kind=kind, value=value.strip(), page=page_index, rects=rects)
            )
            return
        seen_values.add(key)
        matches.append(
            SensitiveMatch(kind=kind, value=value.strip(), page=page_index, rects=rects)
        )

    norm_text, norm_map = _normalize_for_match(items)
    for kind, start, end, value in _collect_text_matches(norm_text, default_region):
        rects = _rects_for_norm_span(items, norm_map, start, end)
        if not rects:
            rects = _search_fallback(page, value)
        add_match(kind, value, rects)

    tokens = _tokens_from_items(items)
    for token, start_i, end_i in tokens:
        token_rects = _merge_line_rects(
            [
                items[k][1]
                for k in range(start_i, end_i + 1)
                if items[k][1] is not None
            ]
        )
        for _s, _e, value in _emails_in_text(token, compact=True):
            add_match("email", value, token_rects)

    for start_i, end_i, run in _letter_spaced_runs(tokens):
        for kind, _s, _e, value in _collect_text_matches(run, default_region, compact=True):
            rects = _merge_line_rects(
                [
                    items[k][1]
                    for k in range(start_i, end_i + 1)
                    if items[k][1] is not None and not items[k][0].isspace()
                ]
            )
            if rects and not _overlaps_existing(rects, matches):
                add_match(kind, value, rects)

    compact_text, compact_map = _compact_for_match(items)
    for start, end, value in _phones_in_text(compact_text, default_region):
        if start >= len(compact_map) or end - 1 >= len(compact_map):
            continue
        orig_start = compact_map[start]
        orig_end = compact_map[end - 1]
        prev_ch = _original_neighbor(items, orig_start, -1)
        next_ch = _original_neighbor(items, orig_end, 1)
        if prev_ch.isdigit() or next_ch.isdigit():
            continue
        glyph_rects = _glyph_rects_for_span(items, compact_map, start, end)
        if not glyph_rects or not _glyphs_single_line(glyph_rects):
            continue
        merged = _merge_line_rects(glyph_rects)
        if _overlaps_existing(merged, matches):
            continue
        add_match("phone", value, merged)

    # Hyperlinks can hide the real address behind labels such as "Email me".
    for link in page.get_links():
        uri = (link.get("uri") or "").strip()
        lower = uri.lower()
        rect = link.get("from")
        if not rect:
            continue
        if lower.startswith("mailto:"):
            matches.append(
                SensitiveMatch(
                    kind="email",
                    value=uri.split(":", 1)[-1],
                    page=page_index,
                    rects=[fitz.Rect(rect)],
                )
            )
        elif lower.startswith("tel:"):
            matches.append(
                SensitiveMatch(
                    kind="phone",
                    value=uri.split(":", 1)[-1],
                    page=page_index,
                    rects=[fitz.Rect(rect)],
                )
            )
    return matches


def _text_stats(doc: fitz.Document) -> tuple[int, bool]:
    chars = 0
    scanned_like_pages = 0
    for page in doc:
        text = page.get_text("text") or ""
        page_chars = len(re.sub(r"\s+", "", text))
        chars += page_chars
        images = page.get_images()
        if page_chars == 0 or (images and page_chars < 20):
            scanned_like_pages += 1
    likely_scanned = chars == 0 or (len(doc) > 0 and scanned_like_pages == len(doc))
    return chars, likely_scanned


_W_RE = re.compile(r"([0-9.]+)\s+w\b")
_FILL_STROKE_MODES = {"1", "2", "5", "6"}


def _page_content_bytes(page: fitz.Page) -> bytes:
    return page.read_contents() or b""


def _set_page_contents(page: fitz.Page, data: bytes) -> None:
    xrefs = page.get_contents()
    if not xrefs:
        return
    page.parent.update_stream(xrefs[0], data)
    for xref in xrefs[1:]:
        page.parent.update_stream(xref, b" ")


def _text_stroke_widths(page: fitz.Page) -> dict[tuple[str, str], str]:
    text = _page_content_bytes(page).decode("latin1", errors="ignore")
    widths: dict[tuple[str, str], str] = {}
    font = ""
    size = ""
    for match in re.finditer(
        r"/([^\s\[\]()<>/]+)\s+([0-9.]+)\s+Tf|([0-9.]+)\s+w\b|([0-9.]+)\s+Tr\b",
        text,
    ):
        if match.group(1):
            font, size = match.group(1), match.group(2)
        elif match.group(3) and font:
            widths[(font, size)] = match.group(3)
    return widths


def _restore_text_stroke_widths(page: fitz.Page, widths: dict[tuple[str, str], str]) -> None:
    if not widths:
        return
    raw = _page_content_bytes(page)
    text = raw.decode("latin1", errors="ignore")
    if "Tr" not in text:
        return

    fallback = next(iter(widths.values()))
    pieces: list[str] = []
    last = 0
    font = ""
    size = ""
    for match in re.finditer(
        r"/([^\s\[\]()<>/]+)\s+([0-9.]+)\s+Tf|([0-9.]+)\s+Tr\b",
        text,
    ):
        pieces.append(text[last:match.end()])
        last = match.end()
        if match.group(1):
            font, size = match.group(1), match.group(2)
            continue
        if match.group(3) not in _FILL_STROKE_MODES:
            continue
        rest = text[last:last + 24]
        if _W_RE.search(rest.split("Tj")[0].split("TJ")[0]):
            continue
        width = widths.get((font, size), fallback)
        pieces.append(f" {width} w")
    pieces.append(text[last:])
    updated = "".join(pieces)
    if updated != text:
        _set_page_contents(page, updated.encode("latin1"))


def _redact_page(page: fitz.Page, matches: list[SensitiveMatch]) -> int:
    count = 0
    stroke_widths = _text_stroke_widths(page)
    for match in matches:
        for rect in match.rects:
            if rect.is_empty or not rect.is_valid:
                continue
            page.add_redact_annot(rect, fill=None, cross_out=False)
            count += 1
    if count:
        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)
        _restore_text_stroke_widths(page, stroke_widths)

    # Drop leftover contact links even if the visible label was not an address.
    for link in list(page.get_links()):
        uri = (link.get("uri") or "").lower()
        if uri.startswith("mailto:") or uri.startswith("tel:"):
            page.delete_link(link)
    return count


def prepare_watermark_png(image_bytes: bytes, opacity: float = 0.14) -> bytes:
    """Return a PNG with optional black-background punch-out and light alpha."""
    opacity = min(max(opacity, 0.04), 0.45)
    image = Image.open(io.BytesIO(image_bytes)).convert("RGBA")
    if hasattr(image, "get_flattened_data"):
        pixels = list(image.get_flattened_data())
    else:
        pixels = list(image.getdata())
    width, height = image.size
    corners = [
        pixels[0],
        pixels[width - 1],
        pixels[(height - 1) * width],
        pixels[height * width - 1],
    ]

    def is_dark(px: tuple[int, int, int, int]) -> bool:
        return px[0] < 35 and px[1] < 35 and px[2] < 35

    punch_black = sum(1 for px in corners if is_dark(px)) >= 3
    faded: list[tuple[int, int, int, int]] = []
    for r, g, b, a in pixels:
        if punch_black and r < 35 and g < 35 and b < 35:
            faded.append((r, g, b, 0))
        else:
            faded.append((r, g, b, int(a * opacity)))
    image.putdata(faded)
    out = io.BytesIO()
    image.save(out, format="PNG")
    return out.getvalue()


def _watermark_rect(page: fitz.Page, png_bytes: bytes) -> fitz.Rect:
    pix = fitz.Pixmap(png_bytes)
    page_rect = page.rect
    max_w = page_rect.width * 0.62
    max_h = page_rect.height * 0.28
    scale = min(max_w / max(pix.width, 1), max_h / max(pix.height, 1))
    width = pix.width * scale
    height = pix.height * scale
    x0 = page_rect.x0 + (page_rect.width - width) / 2
    y0 = page_rect.y0 + (page_rect.height - height) / 2
    return fitz.Rect(x0, y0, x0 + width, y0 + height)


def _apply_watermark(doc: fitz.Document, png_bytes: bytes) -> None:
    for page in doc:
        rect = _watermark_rect(page, png_bytes)
        page.insert_image(rect, stream=png_bytes, overlay=True, keep_proportion=True)


def _scrub_metadata(doc: fitz.Document) -> None:
    try:
        doc.set_metadata({})
    except Exception:
        pass
    try:
        doc.del_xml_metadata()
    except Exception:
        pass


def load_default_logo() -> bytes:
    return DEFAULT_LOGO_PATH.read_bytes()


HEADER_MARGIN = 42.0
FOOTER_ZONE = 60.0
EDGE_MARGIN = 36.0


def _normalize_furniture(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip().lower()


def _is_page_furniture(page: fitz.Page, block: tuple, furniture: set[str]) -> bool:
    text = str(block[4] or "").strip()
    if not text:
        return True
    y0, y1 = float(block[1]), float(block[3])
    height = page.rect.height
    in_header = y1 <= HEADER_MARGIN
    in_footer = y0 >= height - FOOTER_ZONE
    if not in_header and not in_footer:
        return False
    normalized = _normalize_furniture(text)
    if normalized in furniture:
        return True
    if re.search(r"\bpage\s*\d+\b", normalized):
        return True
    return len(text) <= 90 and (y1 <= EDGE_MARGIN or y0 >= height - EDGE_MARGIN)


def _running_furniture(doc: fitz.Document) -> set[str]:
    counts: dict[str, int] = {}
    for page in doc:
        height = page.rect.height
        seen: set[str] = set()
        for block in page.get_text("blocks") or []:
            if len(block) < 5:
                continue
            text = _normalize_furniture(str(block[4] or ""))
            if not text:
                continue
            y0, y1 = float(block[1]), float(block[3])
            if y1 <= HEADER_MARGIN or y0 >= height - FOOTER_ZONE:
                seen.add(text)
        for text in seen:
            counts[text] = counts.get(text, 0) + 1
    return {text for text, count in counts.items() if count >= 2}


def _footer_top(page: fitz.Page, furniture: set[str]) -> float:
    height = page.rect.height
    top = height - EDGE_MARGIN
    for block in page.get_text("blocks") or []:
        if len(block) < 5:
            continue
        if _is_page_furniture(page, block, furniture) and float(block[1]) >= height - FOOTER_ZONE:
            top = min(top, float(block[1]) - 8)
    return top


def _page_content_bottom(page: fitz.Page, furniture: set[str]) -> float:
    max_y = 56.0
    for block in page.get_text("blocks") or []:
        if len(block) < 5 or _is_page_furniture(page, block, furniture):
            continue
        max_y = max(max_y, float(block[3]))

    try:
        image_infos = page.get_image_info()
    except Exception:
        image_infos = []
    height = page.rect.height
    for info in image_infos:
        bbox = info.get("bbox")
        if not bbox or len(bbox) < 4:
            continue
        y0, y1 = float(bbox[1]), float(bbox[3])
        if y1 <= HEADER_MARGIN or y0 >= height - EDGE_MARGIN:
            continue
        max_y = max(max_y, y1)
    return max_y


def _append_candidate_details(doc: fitz.Document, details: dict[str, str]) -> int:
    lines = [
        f"Present CTC: {details.get('present_ctc') or '-'}",
        f"Expected CTC: {details.get('expected_ctc') or '-'}",
        f"Notice Period: {details.get('notice_period') or '-'}",
    ]
    furniture = _running_furniture(doc)
    page = doc[-1]
    max_y = _page_content_bottom(page, furniture)
    start_y = max_y + 24
    text_bottom = start_y + 20 + (16 * (len(lines) - 1)) + 12
    if text_bottom > _footer_top(page, furniture):
        page = doc.new_page(width=page.rect.width, height=page.rect.height)
        y = 72.0
    else:
        y = start_y
    page.insert_text((72, y), "Candidate details", fontsize=12)
    y += 20
    for line in lines:
        page.insert_text((72, y), line, fontsize=11)
        y += 16
    return page.number


def process_pdf(
    pdf_bytes: bytes,
    *,
    logo_bytes: bytes | None = None,
    default_region: str = "IN",
    watermark_opacity: float = 0.10,
    allow_scanned: bool = False,
    candidate_details: dict[str, str] | None = None,
) -> tuple[bytes, RedactionReport]:
    """Redact emails/phones, append CTC details, and stamp a light logo watermark.

    Returns the modified PDF bytes and a report of what was removed.
    """
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        if doc.is_encrypted:
            if not doc.authenticate(""):
                raise ValueError("This PDF is password-protected.")

        text_chars, likely_scanned = _text_stats(doc)
        warnings: list[str] = []
        if likely_scanned and not allow_scanned:
            raise ScannedPdfError(
                "This looks like a scanned or image-only PDF. "
                "Only text PDFs are supported for now."
            )
        if likely_scanned:
            warnings.append("Very little extractable text was found; some content may remain.")

        all_matches: list[SensitiveMatch] = []
        redaction_count = 0
        for page_index, page in enumerate(doc):
            matches = find_sensitive_on_page(page, page_index, default_region)
            all_matches.extend(matches)
            redaction_count += _redact_page(page, matches)

        details_added = False
        candidate_name = ""
        details_page = -1
        if candidate_details:
            details_page = _append_candidate_details(doc, candidate_details)
            details_added = True
            candidate_name = candidate_details.get("name") or ""

        logo = logo_bytes if logo_bytes is not None else load_default_logo()
        watermark = prepare_watermark_png(logo, opacity=watermark_opacity)
        _apply_watermark(doc, watermark)
        _scrub_metadata(doc)

        emails = sorted({m.value for m in all_matches if m.kind == "email" and m.value})
        phones = sorted({m.value for m in all_matches if m.kind == "phone" and m.value})
        report = RedactionReport(
            pages=len(doc),
            emails=emails,
            phones=phones,
            redaction_count=redaction_count,
            text_chars=text_chars,
            likely_scanned=likely_scanned,
            warnings=warnings,
            candidate_name=candidate_name,
            details_added=details_added,
            details_page=details_page,
        )
        out = doc.tobytes(garbage=4, deflate=True, clean=False)
        return out, report
    finally:
        doc.close()


def extract_text(pdf_bytes: bytes) -> str:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        return "\n".join(page.get_text("text") or "" for page in doc)
    finally:
        doc.close()


def render_page_png(pdf_bytes: bytes, page_index: int = 0, zoom: float = 1.4) -> bytes:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        page = doc[page_index]
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        return pix.tobytes("png")
    finally:
        doc.close()
