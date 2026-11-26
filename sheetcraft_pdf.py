"""
SheetCraft PDF — Unified Web & Desktop Imposition, Crop & Merge Studio
======================================================================
- Brand: SheetCraft PDF (concise hover tooltips, zero UI clutter)
- Core Engine: N-Up Imposition, Smart Whitespace Auto-Crop, Printer-Safe Page/Sheet Numbering
  (7pt default, 16pt printer-safe edge inset, isolated overlay stream for Canon/mobile RIPs),
  Page Range Parser, Batch Folder Processing, and Multi-PDF Merge with TOC.
- Interactive Web UI (Streamlit):
  * Instant, flicker-free segmented navigation bar ("N-Up & Impose" | "Merge PDFs") that
    avoids mounting two heavy preview iframes simultaneously and prevents tab-switch flashes.
  * Shared Dynamic Aspect-Matched Continuous Vertical Scroll Preview Frame across both tabs.
  * Batched single-open document renderer + WebP/PNG LRU page cache + client-side IntersectionObserver
    and +/- 2 sliding-window memory manager (zero full-page reloads while scrolling).
  * Editable output filename before downloading + clean official download button.
- Native Desktop GUI (Tkinter / ttk):
  * High-DPI awareness enabled before Tk init so Browse/Save dialogs are razor-sharp.
  * Screen-aware window sizing & centering so the window never bleeds past the bottom edge.
  * Persistent Live Preview Pane visible in BOTH "N-Up & Batch" and "Merge PDFs" tabs,
    with per-page geometry support, batched single-open rendering, real-time +/- 2 sliding-window
    cache, Output Sheet / Source Page toggle, page jump, zoom/fit, and full feature parity.
"""

from __future__ import annotations

import argparse
import base64
import ctypes
import hashlib
import io
import json
import math
import platform
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

try:
    import fitz  # PyMuPDF
except ImportError as exc:  # pragma: no cover
    raise RuntimeError(
        "PyMuPDF (fitz) is required. Install via: pip install pymupdf streamlit pillow"
    ) from exc


# ==============================================================================
# 1. WINDOWS / OS HIGH-DPI INITIALIZATION (FIXES BLURRY FILE DIALOGS)
# ==============================================================================

def enable_high_dpi_awareness() -> None:
    """
    Enable Per-Monitor DPI awareness on Windows BEFORE initializing Tk so that
    both the main window and native Browse / Save As file dialogs render sharply.
    """
    if platform.system() != "Windows":
        return
    try:
        # PROCESS_PER_MONITOR_DPI_AWARE = 2
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


# ==============================================================================
# 2. CORE DATA MODELS & CONSTANTS
# ==============================================================================

APP_NAME = "SheetCraft PDF"

PAPER_SIZES_PT: Dict[str, Tuple[float, float]] = {
    "A4": (595.28, 841.89),
    "A3": (841.89, 1190.55),
    "A5": (419.53, 595.28),
    "Letter": (612.0, 792.0),
    "Legal": (612.0, 1008.0),
    "Tabloid": (792.0, 1224.0),
}

GRID_PRESETS: List[Tuple[str, int, int]] = [
    ("2×1", 2, 1),
    ("1×2", 1, 2),
    ("2×2", 2, 2),
    ("3×2", 3, 2),
    ("2×3", 2, 3),
    ("3×3", 3, 3),
]

PAGE_NUMBER_MODES: List[str] = [
    "Off",
    "Sheet X of Y",
    "Sheet X",
    "Source Page #",
]

PAGE_NUMBER_POSITIONS: List[str] = [
    "Bottom Center",
    "Bottom Right",
    "Bottom Left",
    "Top Right",
    "Top Center",
]


@dataclass(frozen=True)
class CropConfig:
    """Page crop settings in PDF points (1 inch = 72 pt)."""
    auto_crop: bool = False
    auto_padding_pt: float = 36.0
    top_pt: float = 0.0
    bottom_pt: float = 0.0
    left_pt: float = 0.0
    right_pt: float = 0.0

    def has_active_crop(self) -> bool:
        """Return True if either auto-crop or any manual inset is active."""
        return (
            self.auto_crop
            or self.top_pt > 0.0
            or self.bottom_pt > 0.0
            or self.left_pt > 0.0
            or self.right_pt > 0.0
        )


@dataclass(frozen=True)
class PageNumberConfig:
    """Stamp configuration for sheet or source page numbers (7pt default)."""
    mode: str = "Off"                  # "Off" | "Sheet X of Y" | "Sheet X" | "Source Page #"
    position: str = "Bottom Center"    # "Bottom Center" | "Bottom Right" | "Bottom Left" | "Top Right" | "Top Center"
    font_size: float = 7.0
    start_number: int = 1


@dataclass(frozen=True)
class NupConfig:
    """Complete configuration for N-Up imposition."""
    cols: int = 2
    rows: int = 1
    paper_size: str = "A4"
    orientation: str = "auto"          # "auto" | "portrait" | "landscape"
    margin_pt: float = 0.0
    gutter_pt: float = 0.0
    keep_aspect_ratio: bool = True
    cut_lines: bool = False
    page_range: str = ""
    crop: CropConfig = field(default_factory=CropConfig)
    page_numbers: PageNumberConfig = field(default_factory=PageNumberConfig)

    def normalized(self) -> "NupConfig":
        """Clamp numeric and enum fields to safe bounds."""
        p_mode = self.page_numbers.mode if self.page_numbers.mode in PAGE_NUMBER_MODES else "Off"
        p_pos = self.page_numbers.position if self.page_numbers.position in PAGE_NUMBER_POSITIONS else "Bottom Center"
        return NupConfig(
            cols=max(1, min(12, int(self.cols))),
            rows=max(1, min(12, int(self.rows))),
            paper_size=self.paper_size if self.paper_size in PAPER_SIZES_PT or self.paper_size == "Match Source" else "A4",
            orientation=self.orientation.lower() if self.orientation.lower() in {"auto", "portrait", "landscape"} else "auto",
            margin_pt=max(0.0, float(self.margin_pt)),
            gutter_pt=max(0.0, float(self.gutter_pt)),
            keep_aspect_ratio=bool(self.keep_aspect_ratio),
            cut_lines=bool(self.cut_lines),
            page_range=(self.page_range or "").strip(),
            crop=CropConfig(
                auto_crop=bool(self.crop.auto_crop),
                auto_padding_pt=max(0.0, float(self.crop.auto_padding_pt)),
                top_pt=max(0.0, float(self.crop.top_pt)),
                bottom_pt=max(0.0, float(self.crop.bottom_pt)),
                left_pt=max(0.0, float(self.crop.left_pt)),
                right_pt=max(0.0, float(self.crop.right_pt)),
            ),
            page_numbers=PageNumberConfig(
                mode=p_mode,
                position=p_pos,
                font_size=max(5.0, min(24.0, float(self.page_numbers.font_size))),
                start_number=max(1, int(self.page_numbers.start_number)),
            ),
        )


@dataclass
class NupSummary:
    """Metadata summary of an imposed PDF document."""
    source_pages_total: int
    selected_pages_count: int
    output_sheets_count: int
    cols: int
    rows: int
    paper_size: str
    resolved_orientation: str
    sheet_width_pt: float
    sheet_height_pt: float
    output_bytes_size: int


# ==============================================================================
# 3. PAGE RANGE PARSER, SMART CROP & LAYOUT GEOMETRY
# ==============================================================================

def parse_page_ranges(range_expr: str, total_pages: int) -> List[int]:
    """
    Parse 1-based page range expressions into 0-based page indices.
    Supports: "1, 3-5, 8-", "-4", "odd", "even", "all".
    """
    if total_pages <= 0:
        return []

    expr = (range_expr or "").strip().lower()
    if not expr or expr == "all":
        return list(range(total_pages))

    indices: List[int] = []
    seen = set()

    def _add(idx_0: int) -> None:
        if 0 <= idx_0 < total_pages and idx_0 not in seen:
            seen.add(idx_0)
            indices.append(idx_0)

    for token in [t.strip() for t in expr.split(",") if t.strip()]:
        if token == "odd":
            for i in range(0, total_pages, 2):
                _add(i)
        elif token == "even":
            for i in range(1, total_pages, 2):
                _add(i)
        elif "-" in token:
            parts = token.split("-")
            if len(parts) != 2:
                raise ValueError(f"Invalid range '{token}'. Example: 2-8")
            start = int(parts[0].strip()) if parts[0].strip() else 1
            end = int(parts[1].strip()) if parts[1].strip() else total_pages
            if start < 1 or end < 1:
                raise ValueError(f"Page numbers must be >= 1 ('{token}').")
            if start > total_pages:
                raise ValueError(f"Start page {start} exceeds total pages ({total_pages}).")
            end = min(end, total_pages)
            step = 1 if start <= end else -1
            for p in range(start, end + step, step):
                _add(p - 1)
        else:
            if not token.isdigit():
                raise ValueError(f"Invalid page '{token}'.")
            page_num = int(token)
            if page_num < 1 or page_num > total_pages:
                raise ValueError(f"Page {page_num} out of bounds (1–{total_pages}).")
            _add(page_num - 1)

    if not indices:
        raise ValueError("No pages matched the page filter.")
    return indices


def detect_smart_content_bbox(page: fitz.Page, padding_pt: float = 36.0) -> fitz.Rect:
    """
    Detect visible content bounding box (text, images, drawings), ignoring full-page
    white background fills that prevent naive bounding-box cropping.
    """
    page_rect = fitz.Rect(page.cropbox)
    page_area = max(1.0, page_rect.width * page_rect.height)
    union_rect: Optional[fitz.Rect] = None

    def _expand(r: fitz.Rect) -> None:
        nonlocal union_rect
        r_clipped = r & page_rect
        if r_clipped.is_empty or r_clipped.width < 0.5 or r_clipped.height < 0.5:
            return
        union_rect = fitz.Rect(r_clipped) if union_rect is None else (union_rect | r_clipped)

    try:
        for block in page.get_text("blocks"):
            if len(block) >= 5 and str(block[4]).strip():
                _expand(fitz.Rect(block[0], block[1], block[2], block[3]))
    except Exception:
        pass

    try:
        for img in page.get_images(full=True):
            for bbox in page.get_image_rects(img[0]):
                if (bbox.width * bbox.height) / page_area < 0.96:
                    _expand(bbox)
    except Exception:
        pass

    try:
        for drawing in page.get_drawings():
            d_rect = drawing.get("rect")
            if not d_rect:
                continue
            r = fitz.Rect(d_rect)
            coverage = (r.width * r.height) / page_area
            fill = drawing.get("fill")
            stroke = drawing.get("color")
            is_white_fill = (
                fill is not None
                and len(fill) >= 3
                and all(c >= 0.97 for c in fill[:3])
                and stroke is None
            )
            if coverage > 0.94 and is_white_fill:
                continue
            _expand(r)
    except Exception:
        pass

    if union_rect is None or union_rect.is_empty:
        return page_rect

    padded = fitz.Rect(
        max(page_rect.x0, union_rect.x0 - padding_pt),
        max(page_rect.y0, union_rect.y0 - padding_pt),
        min(page_rect.x1, union_rect.x1 + padding_pt),
        min(page_rect.y1, union_rect.y1 + padding_pt),
    )
    return page_rect if (padded.width < 10.0 or padded.height < 10.0) else padded


def compute_source_clip_rect(page: fitz.Page, crop: CropConfig) -> fitz.Rect:
    """Apply optional auto-crop followed by manual point insets."""
    base = detect_smart_content_bbox(page, crop.auto_padding_pt) if crop.auto_crop else fitz.Rect(page.cropbox)
    clipped = fitz.Rect(
        base.x0 + crop.left_pt,
        base.y0 + crop.top_pt,
        base.x1 - crop.right_pt,
        base.y1 - crop.bottom_pt,
    )
    return base if (clipped.width < 8.0 or clipped.height < 8.0) else clipped


def resolve_sheet_dimensions(cfg: NupConfig, sample_clip_rect: fitz.Rect) -> Tuple[float, float, str]:
    """Resolve sheet (width, height, orientation_label), picking optimal fill for 'auto'."""
    if cfg.paper_size == "Match Source":
        base_w = max(72.0, sample_clip_rect.width * cfg.cols + cfg.margin_pt * 2 + cfg.gutter_pt * (cfg.cols - 1))
        base_h = max(72.0, sample_clip_rect.height * cfg.rows + cfg.margin_pt * 2 + cfg.gutter_pt * (cfg.rows - 1))
        portrait_w, portrait_h = min(base_w, base_h), max(base_w, base_h)
    else:
        pw, ph = PAPER_SIZES_PT[cfg.paper_size]
        portrait_w, portrait_h = min(pw, ph), max(pw, ph)

    landscape_w, landscape_h = portrait_h, portrait_w

    if cfg.orientation == "portrait":
        return portrait_w, portrait_h, "portrait"
    if cfg.orientation == "landscape":
        return landscape_w, landscape_h, "landscape"

    def _score(sw: float, sh: float) -> float:
        avail_w = max(1.0, sw - 2 * cfg.margin_pt - (cfg.cols - 1) * cfg.gutter_pt)
        avail_h = max(1.0, sh - 2 * cfg.margin_pt - (cfg.rows - 1) * cfg.gutter_pt)
        return min(
            (avail_w / cfg.cols) / max(1.0, sample_clip_rect.width),
            (avail_h / cfg.rows) / max(1.0, sample_clip_rect.height),
        )

    if _score(landscape_w, landscape_h) > _score(portrait_w, portrait_h) * 1.005:
        return landscape_w, landscape_h, "landscape"
    return portrait_w, portrait_h, "portrait"


def compute_grid_cells(
    sheet_w: float,
    sheet_h: float,
    cols: int,
    rows: int,
    margin_pt: float,
    gutter_pt: float,
) -> List[fitz.Rect]:
    """Return row-major list of cell rectangles on a sheet."""
    usable_w = max(4.0, sheet_w - 2.0 * margin_pt - (cols - 1) * gutter_pt)
    usable_h = max(4.0, sheet_h - 2.0 * margin_pt - (rows - 1) * gutter_pt)
    cell_w = usable_w / cols
    cell_h = usable_h / rows

    cells: List[fitz.Rect] = []
    for r in range(rows):
        y0 = margin_pt + r * (cell_h + gutter_pt)
        for c in range(cols):
            x0 = margin_pt + c * (cell_w + gutter_pt)
            cells.append(fitz.Rect(x0, y0, x0 + cell_w, y0 + cell_h))
    return cells


def fit_rect_in_cell(src_rect: fitz.Rect, cell: fitz.Rect, keep_aspect: bool) -> fitz.Rect:
    """Center and scale `src_rect` inside `cell`."""
    if not keep_aspect:
        return fitz.Rect(cell)
    sw = max(0.1, src_rect.width)
    sh = max(0.1, src_rect.height)
    scale = min(cell.width / sw, cell.height / sh)
    target_w = sw * scale
    target_h = sh * scale
    dx = (cell.width - target_w) * 0.5
    dy = (cell.height - target_h) * 0.5
    return fitz.Rect(cell.x0 + dx, cell.y0 + dy, cell.x0 + dx + target_w, cell.y0 + dy + target_h)


def stamp_text_on_rect(
    page: fitz.Page,
    bounds: fitz.Rect,
    label: str,
    position: str,
    font_size: float,
) -> None:
    """
    Render a printer-safe page/sheet number badge inside `bounds` without requiring
    wider sheet margins:
    1. Uses a 16.0 pt (~5.6 mm) physical edge clearance so inkjet/laser printer hardware
       dead-zones (typically 10–14 pt on Canon/HP/Brother) never clip the text.
    2. Draws a subtle opaque white pill behind the text in an isolated foreground
       content stream (`overlay=True`), keeping numbers crisp even on 0 pt sheet margins
       and preventing mobile/vendor RIPs (Canon PRINT, AirPrint) from inheriting clip
       paths or CTM transforms from embedded source XObjects.
    """
    safe_edge_y = 16.0
    safe_edge_x = 18.0
    font = fitz.Font("helv")
    text_w = font.text_length(label, fontsize=font_size)
    pad_x = 5.0
    pad_y = 2.0
    pill_w = text_w + pad_x * 2.0
    pill_h = font_size + pad_y * 2.0

    if position.endswith("Left"):
        pill_x0 = bounds.x0 + safe_edge_x
    elif position.endswith("Right"):
        pill_x0 = bounds.x1 - safe_edge_x - pill_w
    else:
        pill_x0 = (bounds.x0 + bounds.x1 - pill_w) * 0.5
    pill_x1 = pill_x0 + pill_w

    if position.startswith("Top"):
        pill_y0 = bounds.y0 + safe_edge_y
        pill_y1 = pill_y0 + pill_h
    else:
        pill_y1 = bounds.y1 - safe_edge_y
        pill_y0 = pill_y1 - pill_h

    pill_rect = fitz.Rect(pill_x0, pill_y0, pill_x1, pill_y1)

    # Isolated foreground Shape (overlay=True) guarantees a fresh PDF content stream
    # with clean q/Q state so Canon PRINT / mobile print engines never clip or drop it.
    shape = page.new_shape()
    shape.draw_rect(pill_rect, radius=0.25)
    shape.finish(
        color=None,
        fill=(1.0, 1.0, 1.0),
        fill_opacity=0.90,
    )
    shape.commit(overlay=True)

    # Baseline placed cleanly inside the white pill using direct insert_text(overlay=True)
    baseline_y = pill_y1 - pad_y - (font_size * 0.18)
    text_x = pill_x0 + pad_x
    page.insert_text(
        fitz.Point(text_x, baseline_y),
        label,
        fontsize=font_size,
        fontname="helv",
        color=(0.15, 0.18, 0.24),
        overlay=True,
    )


# ==============================================================================
# 4. CORE PDF MERGE, N-UP IMPOSITION & SINGLE-OPEN PREVIEW RENDERING ENGINE
# ==============================================================================

def inspect_pdf_pages(pdf_bytes: bytes) -> List[Tuple[float, float]]:
    """
    Open `pdf_bytes` once and return `(width_pt, height_pt)` for every page.
    Used so continuous-scroll previews render mixed portrait/landscape pages
    at their true individual aspect ratios without distortion.
    """
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        sizes: List[Tuple[float, float]] = []
        for page in doc:
            r = page.cropbox
            sizes.append((max(1.0, float(r.width)), max(1.0, float(r.height))))
        return sizes
    finally:
        doc.close()


def render_pdf_page_from_doc(
    doc: fitz.Document,
    page_index_0: int,
    dpi: int = 120,
    crop_box_preview: Optional[CropConfig] = None,
) -> Tuple[bytes, int, int]:
    """
    Render a 0-based page from an already-open `fitz.Document` to PNG bytes.
    Avoids mutating the underlying document when drawing crop guides.
    """
    if len(doc) == 0:
        raise ValueError("Empty PDF document.")
    idx = max(0, min(len(doc) - 1, int(page_index_0)))
    page = doc[idx]

    zoom = max(0.5, dpi / 72.0)
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    png_bytes = pix.tobytes("png")

    if crop_box_preview is not None and crop_box_preview.has_active_crop():
        try:
            from PIL import Image, ImageDraw

            clip = compute_source_clip_rect(page, crop_box_preview)
            crop_rect = page.cropbox
            sx = pix.width / max(1.0, crop_rect.width)
            sy = pix.height / max(1.0, crop_rect.height)
            x0 = int((clip.x0 - crop_rect.x0) * sx)
            y0 = int((clip.y0 - crop_rect.y0) * sy)
            x1 = int((clip.x1 - crop_rect.x0) * sx)
            y1 = int((clip.y1 - crop_rect.y0) * sy)

            im = Image.open(io.BytesIO(png_bytes)).convert("RGB")
            draw = ImageDraw.Draw(im)
            # Draw crisp dashed blue crop boundary
            dash = 8
            for x in range(x0, x1, dash * 2):
                draw.line([(x, y0), (min(x + dash, x1), y0)], fill=(37, 99, 235), width=2)
                draw.line([(x, y1), (min(x + dash, x1), y1)], fill=(37, 99, 235), width=2)
            for y in range(y0, y1, dash * 2):
                draw.line([(x0, y), (x0, min(y + dash, y1))], fill=(37, 99, 235), width=2)
                draw.line([(x1, y), (x1, min(y + dash, y1))], fill=(37, 99, 235), width=2)

            buf = io.BytesIO()
            im.save(buf, format="PNG", optimize=True)
            png_bytes = buf.getvalue()
        except Exception:
            pass

    return png_bytes, pix.width, pix.height


def render_pdf_page_png(
    pdf_bytes: bytes,
    page_index_0: int,
    dpi: int = 125,
    crop_box_preview: Optional[CropConfig] = None,
) -> Tuple[bytes, int, int]:
    """Convenience single-page renderer opening `pdf_bytes` cleanly."""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        return render_pdf_page_from_doc(doc, page_index_0, dpi=dpi, crop_box_preview=crop_box_preview)
    finally:
        doc.close()


def render_pdf_batch_b64(
    pdf_bytes: bytes,
    dpi: int = 115,
    crop_box_preview: Optional[CropConfig] = None,
    max_pages: int = 120,
) -> List[Dict[str, object]]:
    """
    Open `pdf_bytes` ONCE and render up to `max_pages` preview pages in a single pass.
    For documents exceeding `max_pages`, renders the initial window and records exact
    page dimensions for all remaining pages so there are zero full-page reloads while scrolling.
    """
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        total = len(doc)
        if total == 0:
            return []

        # Adaptive DPI for large documents to keep memory footprint lean and snappy
        effective_dpi = dpi if total <= 25 else (96 if total <= 60 else 82)
        render_limit = min(total, max_pages)

        result: List[Dict[str, object]] = []
        for idx in range(total):
            rect = doc[idx].cropbox
            pt_w = max(1.0, float(rect.width))
            pt_h = max(1.0, float(rect.height))
            if idx < render_limit:
                png_bytes, px_w, px_h = render_pdf_page_from_doc(
                    doc,
                    idx,
                    dpi=effective_dpi,
                    crop_box_preview=crop_box_preview,
                )
                result.append(
                    {
                        "b64": base64.b64encode(png_bytes).decode("ascii"),
                        "w": px_w,
                        "h": px_h,
                    }
                )
            else:
                zoom = max(0.5, effective_dpi / 72.0)
                result.append(
                    {
                        "b64": "",
                        "w": max(1, int(pt_w * zoom)),
                        "h": max(1, int(pt_h * zoom)),
                    }
                )
        return result
    finally:
        doc.close()


def merge_pdf_blobs(
    files: Sequence[Tuple[str, bytes]],
    page_ranges: Optional[Sequence[str]] = None,
    add_bookmarks: bool = True,
    page_numbers: Optional[PageNumberConfig] = None,
) -> bytes:
    """
    Merge one or more `(filename, pdf_bytes)` tuples into a single PDF byte buffer.
    Supports per-file page ranges, TOC bookmarks, and optional page numbering.
    """
    if not files:
        raise ValueError("No PDF files provided to merge.")

    out_doc = fitz.open()
    toc_entries: List[List[object]] = []
    current_out_page = 1

    try:
        for idx, (fname, data) in enumerate(files):
            src_doc = fitz.open(stream=data, filetype="pdf")
            try:
                expr = page_ranges[idx] if (page_ranges and idx < len(page_ranges)) else ""
                selected = parse_page_ranges(expr, len(src_doc))
                if add_bookmarks and selected:
                    stem = Path(fname).stem or f"Document {idx + 1}"
                    toc_entries.append([1, stem, current_out_page])
                for p_idx in selected:
                    out_doc.insert_pdf(src_doc, from_page=p_idx, to_page=p_idx)
                    current_out_page += 1
            finally:
                src_doc.close()

        total_out = len(out_doc)
        if total_out == 0:
            raise ValueError("Merged document resulted in 0 pages.")

        if add_bookmarks and toc_entries:
            out_doc.set_toc(toc_entries)

        if page_numbers and page_numbers.mode != "Off":
            for i in range(total_out):
                p = out_doc[i]
                p.wrap_contents()
                num = page_numbers.start_number + i
                if page_numbers.mode == "Sheet X of Y":
                    lbl = f"Page {num} of {page_numbers.start_number + total_out - 1}"
                else:
                    lbl = f"{num}"
                stamp_text_on_rect(p, p.cropbox, lbl, page_numbers.position, page_numbers.font_size)

        return out_doc.tobytes(garbage=3, deflate=True)
    finally:
        out_doc.close()


def generate_nup_pdf(
    source_pdf_bytes: bytes,
    raw_config: NupConfig,
) -> Tuple[bytes, NupSummary]:
    """
    Build an N-Up imposed PDF from `source_pdf_bytes` according to `raw_config`.
    Includes optional sheet/source page numbering and cut lines.
    """
    cfg = raw_config.normalized()
    src_doc = fitz.open(stream=source_pdf_bytes, filetype="pdf")
    out_doc = fitz.open()

    try:
        total_src = len(src_doc)
        if total_src == 0:
            raise ValueError("The PDF contains 0 pages.")

        selected_indices = parse_page_ranges(cfg.page_range, total_src)
        clip_rects: List[fitz.Rect] = [
            compute_source_clip_rect(src_doc[i], cfg.crop) for i in selected_indices
        ]

        sample_rect = clip_rects[0]
        sheet_w, sheet_h, resolved_orient = resolve_sheet_dimensions(cfg, sample_rect)
        cells = compute_grid_cells(sheet_w, sheet_h, cfg.cols, cfg.rows, cfg.margin_pt, cfg.gutter_pt)
        per_sheet = cfg.cols * cfg.rows
        num_sheets = math.ceil(len(selected_indices) / per_sheet)

        for sheet_idx in range(num_sheets):
            out_page = out_doc.new_page(width=sheet_w, height=sheet_h)
            start = sheet_idx * per_sheet
            chunk_indices = selected_indices[start : start + per_sheet]
            chunk_clips = clip_rects[start : start + per_sheet]

            for slot, (src_page_idx, clip_rect) in enumerate(zip(chunk_indices, chunk_clips)):
                cell = cells[slot]
                target = fit_rect_in_cell(clip_rect, cell, cfg.keep_aspect_ratio)
                out_page.show_pdf_page(
                    target,
                    src_doc,
                    src_page_idx,
                    clip=clip_rect,
                    keep_proportion=cfg.keep_aspect_ratio,
                )

            # Isolate imposed XObject graphics state before drawing overlays/numbers
            # so mobile and vendor print drivers (Canon PRINT, AirPrint) never clip them.
            out_page.wrap_contents()

            if cfg.page_numbers.mode == "Source Page #":
                for slot, src_page_idx in enumerate(chunk_indices):
                    stamp_text_on_rect(
                        out_page,
                        cells[slot],
                        f"{src_page_idx + 1}",
                        cfg.page_numbers.position,
                        cfg.page_numbers.font_size,
                    )

            # Sheet-level page number stamp
            if cfg.page_numbers.mode in {"Sheet X of Y", "Sheet X"}:
                s_num = cfg.page_numbers.start_number + sheet_idx
                s_tot = cfg.page_numbers.start_number + num_sheets - 1
                lbl = f"Sheet {s_num} of {s_tot}" if cfg.page_numbers.mode == "Sheet X of Y" else f"{s_num}"
                stamp_text_on_rect(
                    out_page,
                    fitz.Rect(0, 0, sheet_w, sheet_h),
                    lbl,
                    cfg.page_numbers.position,
                    cfg.page_numbers.font_size,
                )

            # Optional dashed cut lines
            if cfg.cut_lines and (cfg.cols > 1 or cfg.rows > 1):
                shape = out_page.new_shape()
                usable_w = sheet_w - 2.0 * cfg.margin_pt - (cfg.cols - 1) * cfg.gutter_pt
                usable_h = sheet_h - 2.0 * cfg.margin_pt - (cfg.rows - 1) * cfg.gutter_pt
                cell_w = usable_w / cfg.cols
                cell_h = usable_h / cfg.rows

                for c in range(1, cfg.cols):
                    gx = cfg.margin_pt + c * cell_w + (c - 0.5) * cfg.gutter_pt
                    shape.draw_line(fitz.Point(gx, 0), fitz.Point(gx, sheet_h))
                for r in range(1, cfg.rows):
                    gy = cfg.margin_pt + r * cell_h + (r - 0.5) * cfg.gutter_pt
                    shape.draw_line(fitz.Point(0, gy), fitz.Point(sheet_w, gy))

                shape.finish(color=(0.55, 0.58, 0.64), width=0.5, dashes="[3 3] 0")
                shape.commit(overlay=True)

        out_bytes = out_doc.tobytes(garbage=3, deflate=True)
        summary = NupSummary(
            source_pages_total=total_src,
            selected_pages_count=len(selected_indices),
            output_sheets_count=num_sheets,
            cols=cfg.cols,
            rows=cfg.rows,
            paper_size=cfg.paper_size,
            resolved_orientation=resolved_orient,
            sheet_width_pt=sheet_w,
            sheet_height_pt=sheet_h,
            output_bytes_size=len(out_bytes),
        )
        return out_bytes, summary
    finally:
        out_doc.close()
        src_doc.close()


# ==============================================================================
# 5. INTERACTIVE HTML/JS VIEWER (ZERO-RELOAD CONTINUOUS SCROLL + +/- 2 WINDOW)
# ==============================================================================

def build_interactive_viewer_html(
    pages_payload: List[Dict[str, object]],
    mode_label: str,
    viewer_height_px: int = 580,
) -> str:
    """
    Studio-grade continuous vertical scroll PDF viewer:
    - Aspect-matched viewport frame that hugs the active PDF page proportions cleanly
      and adapts dynamically when scrolling across mixed portrait/landscape pages.
    - Pure client-side +/- 2 DOM sliding-window virtualizer: only attaches <img> nodes for
      [active - 2 .. active + 2] around the live scroll position and detaches distant
      images back to lightweight placeholders, eliminating Streamlit page reloads and
      iframe flashes during scrolling.
    - Smooth scroll-anchored zoom, drag-to-pan when zoomed, keyboard shortcuts, and an
      inline editable page-jump dock.
    """
    total_pages = max(1, len(pages_payload))
    first_w = int(pages_payload[0]["w"]) if pages_payload else 595
    first_h = int(pages_payload[0]["h"]) if pages_payload else 842
    aspect_ratio = max(0.35, min(2.8, first_w / max(1, first_h)))
    pages_json = json.dumps(pages_payload)

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=5.0" />
<style>
  :root {{
    --bg-stage: #111319;
    --dot-color: rgba(255, 255, 255, 0.065);
    --border-hairline: rgba(255, 255, 255, 0.10);
    --hud-bg: rgba(17, 20, 29, 0.88);
    --text-primary: #f8fafc;
    --text-muted: #94a3b8;
    --accent: #3b82f6;
  }}
  @media (prefers-color-scheme: light) {{
    :root {{
      --bg-stage: #eef1f6;
      --dot-color: rgba(15, 23, 42, 0.08);
      --border-hairline: rgba(15, 23, 42, 0.12);
      --hud-bg: rgba(255, 255, 255, 0.90);
      --text-primary: #0f172a;
      --text-muted: #64748b;
      --accent: #2563eb;
    }}
  }}
  * {{
    box-sizing: border-box;
    margin: 0;
    padding: 0;
    user-select: none;
    -webkit-user-select: none;
  }}
  html, body {{
    width: 100%;
    height: {viewer_height_px}px;
    overflow: hidden;
    background: transparent;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Inter, Roboto, sans-serif;
    color: var(--text-primary);
    display: flex;
    align-items: center;
    justify-content: center;
  }}
  .viewer-shell {{
    position: relative;
    height: 100%;
    max-width: 100%;
    aspect-ratio: {aspect_ratio:.5f};
    border-radius: 14px;
    border: 1px solid var(--border-hairline);
    background-color: var(--bg-stage);
    background-image: radial-gradient(var(--dot-color) 1px, transparent 1px);
    background-size: 16px 16px;
    overflow: hidden;
    display: flex;
    flex-direction: column;
    box-shadow: 0 10px 30px rgba(0, 0, 0, 0.22);
    transition: aspect-ratio 0.18s ease;
  }}
  .scroll-stage {{
    position: relative;
    width: 100%;
    height: 100%;
    overflow-y: auto;
    overflow-x: hidden;
    overscroll-behavior: contain;
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 16px;
    padding: 16px 16px 68px 16px;
    scroll-behavior: auto;
    scrollbar-width: thin;
    scrollbar-color: rgba(148, 163, 184, 0.35) transparent;
  }}
  .scroll-stage.is-zoomed {{
    overflow-x: auto;
    align-items: flex-start;
    cursor: grab;
  }}
  .scroll-stage.is-dragging {{
    cursor: grabbing;
  }}
  .sheet-card {{
    position: relative;
    flex-shrink: 0;
    background: #ffffff;
    border-radius: 6px;
    box-shadow: 0 10px 28px rgba(0, 0, 0, 0.32), 0 1px 4px rgba(0, 0, 0, 0.18);
    display: flex;
    align-items: center;
    justify-content: center;
    overflow: hidden;
    margin: 0 auto;
  }}
  .sheet-card img {{
    display: block;
    width: 100%;
    height: 100%;
    pointer-events: none;
  }}
  .sheet-placeholder {{
    width: 100%;
    height: 100%;
    background: linear-gradient(135deg, #f8fafc 0%, #e2e8f0 100%);
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    gap: 6px;
    color: #475569;
    font-size: 12.5px;
    font-weight: 500;
  }}
  .hint-toast {{
    position: absolute;
    top: 10px;
    left: 50%;
    transform: translateX(-50%);
    height: auto;
    padding: 5px 12px;
    border-radius: 999px;
    background: var(--hud-bg);
    backdrop-filter: blur(12px);
    -webkit-backdrop-filter: blur(12px);
    border: 1px solid var(--border-hairline);
    color: var(--text-muted);
    font-size: 11.5px;
    font-weight: 500;
    white-space: nowrap;
    pointer-events: none;
    z-index: 30;
    transition: opacity 0.4s ease;
  }}
  .hint-toast.fade-out {{
    opacity: 0;
  }}
  .dock-wrap {{
    position: absolute;
    left: 10px;
    right: 10px;
    bottom: 10px;
    display: flex;
    justify-content: center;
    pointer-events: none;
    z-index: 40;
  }}
  .studio-dock {{
    pointer-events: auto;
    display: inline-flex;
    align-items: center;
    gap: 2px;
    height: 36px;
    padding: 0 8px;
    border-radius: 999px;
    background: var(--hud-bg);
    backdrop-filter: blur(14px);
    -webkit-backdrop-filter: blur(14px);
    border: 1px solid var(--border-hairline);
    box-shadow: 0 8px 24px rgba(0, 0, 0, 0.28);
    font-size: 12.5px;
    font-weight: 500;
  }}
  .dock-btn {{
    appearance: none;
    border: none;
    background: transparent;
    color: var(--text-primary);
    width: 28px;
    height: 28px;
    border-radius: 999px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    cursor: pointer;
    transition: background 0.14s ease, opacity 0.14s ease;
  }}
  .dock-btn:hover:not(:disabled) {{
    background: rgba(148, 163, 184, 0.18);
  }}
  .dock-btn:disabled {{
    opacity: 0.32;
    cursor: not-allowed;
  }}
  .dock-btn.fit-btn {{
    width: auto;
    padding: 0 9px;
    font-size: 12px;
    font-weight: 600;
    color: var(--accent);
  }}
  .dock-divider {{
    width: 1px;
    height: 16px;
    background: var(--border-hairline);
    margin: 0 4px;
  }}
  .page-badge {{
    display: inline-flex;
    align-items: center;
    gap: 3px;
    padding: 0 4px;
    font-variant-numeric: tabular-nums;
    white-space: nowrap;
  }}
  .page-badge .muted {{
    color: var(--text-muted);
  }}
  .inline-page-input {{
    width: 30px;
    border: none;
    border-bottom: 1px solid transparent;
    background: transparent;
    color: var(--text-primary);
    font-size: 12.5px;
    font-weight: 700;
    text-align: center;
    outline: none;
    padding: 1px 0;
    user-select: text;
    -webkit-user-select: text;
  }}
  .inline-page-input:focus {{
    border-bottom-color: var(--accent);
  }}
  .zoom-readout {{
    min-width: 42px;
    text-align: center;
    font-size: 12px;
    font-weight: 600;
    font-variant-numeric: tabular-nums;
  }}
</style>
</head>
<body>
<div class="viewer-shell" id="viewerShell">
  <div class="hint-toast" id="hintToast">Scroll to browse · Ctrl + scroll to zoom</div>
  <div class="scroll-stage" id="scrollStage"></div>
  <div class="dock-wrap">
    <div class="studio-dock">
      <button class="dock-btn" id="btnPrev" title="Previous">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="15 18 9 12 15 6"/></svg>
      </button>
      <div class="page-badge">
        <span class="muted">{mode_label}</span>
        <input class="inline-page-input" id="pageInput" type="text" inputmode="numeric" value="1" />
        <span class="muted">/ {total_pages}</span>
      </div>
      <button class="dock-btn" id="btnNext" title="Next">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 18 15 12 9 6"/></svg>
      </button>
      <div class="dock-divider"></div>
      <button class="dock-btn" id="btnZoomOut" title="Zoom out">
        <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><line x1="5" y1="12" x2="19" y2="12"/></svg>
      </button>
      <span class="zoom-readout" id="zoomLabel">100%</span>
      <button class="dock-btn" id="btnZoomIn" title="Zoom in">
        <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>
      </button>
      <button class="dock-btn fit-btn" id="btnFit" title="Fit to frame">Fit</button>
    </div>
  </div>
</div>
<script>
(function() {{
  const PAGES = {pages_json};
  const TOTAL_PAGES = Math.max(1, PAGES.length);
  const MODE_LABEL = {json.dumps(mode_label)};
  const WINDOW_RADIUS = 2;

  const shell = document.getElementById("viewerShell");
  const stage = document.getElementById("scrollStage");
  const pageInput = document.getElementById("pageInput");
  const btnPrev = document.getElementById("btnPrev");
  const btnNext = document.getElementById("btnNext");
  const zoomLabel = document.getElementById("zoomLabel");
  const hintToast = document.getElementById("hintToast");

  let currentPage = 1;
  let zoomMultiplier = 1.0;
  let lastWindowCenter = -99;
  const cardEls = [];

  setTimeout(() => {{ if (hintToast) hintToast.classList.add("fade-out"); }}, 2200);

  function getPageDims(idx0) {{
    const p = PAGES[idx0] || {{ w: 595, h: 842 }};
    return {{ w: Math.max(1, p.w), h: Math.max(1, p.h) }};
  }}

  function adjustFrameToViewport(activeIdx0) {{
    try {{
      const frameEl = window.frameElement;
      if (!frameEl || !window.parent) return;
      const dims = getPageDims(activeIdx0);
      const ratio = Math.max(0.35, Math.min(2.8, dims.w / dims.h));
      shell.style.aspectRatio = ratio.toFixed(5);

      const parentWin = window.parent;
      const isStackedMobile = parentWin.innerWidth <= 768;
      const rect = frameEl.getBoundingClientRect();
      const availH = isStackedMobile
        ? Math.max(260, Math.min(540, parentWin.innerHeight - 96))
        : Math.max(360, parentWin.innerHeight - rect.top - 22);

      const outerContainer = frameEl.parentElement;
      const maxParentW = outerContainer ? outerContainer.clientWidth : Math.min(800, parentWin.innerWidth - 24);
      const idealW = Math.min(maxParentW, Math.round(availH * ratio));
      const minH = isStackedMobile ? 220 : 360;
      const finalH = Math.max(minH, Math.min(availH, Math.round(idealW / ratio)));

      frameEl.style.setProperty("height", finalH + "px", "important");
      frameEl.style.setProperty("min-height", finalH + "px", "important");
      frameEl.style.setProperty("max-height", finalH + "px", "important");
      frameEl.setAttribute("height", String(finalH));

      // Collapse all ancestor Streamlit component wrappers so no 584px dead space remains
      let ancestor = frameEl.parentElement;
      for (let depth = 0; depth < 4 && ancestor; depth++) {{
        if (
          ancestor.matches &&
          (ancestor.matches('[data-testid="stIFrame"]') ||
            ancestor.matches('[data-testid="stCustomComponentV1"]') ||
            ancestor.matches('[data-testid="stElementContainer"]') ||
            ancestor.classList.contains("element-container"))
        ) {{
          ancestor.style.setProperty("height", finalH + "px", "important");
          ancestor.style.setProperty("min-height", "0px", "important");
          ancestor.style.setProperty("max-height", finalH + "px", "important");
        }}
        ancestor = ancestor.parentElement;
      }}
      document.documentElement.style.height = finalH + "px";
      document.body.style.height = finalH + "px";
    }} catch (_e) {{}}
  }}

  // Build lightweight card placeholders for every page
  for (let i = 0; i < TOTAL_PAGES; i++) {{
    const card = document.createElement("div");
    card.className = "sheet-card";
    card.dataset.pageIndex = String(i);
    card.innerHTML = `<div class="sheet-placeholder"><span>${{MODE_LABEL}} ${{i + 1}} of ${{TOTAL_PAGES}}</span></div>`;
    stage.appendChild(card);
    cardEls.push(card);
  }}

  // Maintain strictly [center - 2 .. center + 2] decoded <img> nodes in DOM
  function applySlidingWindow(centerPage1) {{
    const centerIdx0 = centerPage1 - 1;
    if (centerIdx0 === lastWindowCenter) return;
    lastWindowCenter = centerIdx0;

    const minIdx = Math.max(0, centerIdx0 - WINDOW_RADIUS);
    const maxIdx = Math.min(TOTAL_PAGES - 1, centerIdx0 + WINDOW_RADIUS);

    for (let i = 0; i < TOTAL_PAGES; i++) {{
      const card = cardEls[i];
      const pageData = PAGES[i];
      if (i >= minIdx && i <= maxIdx && pageData && pageData.b64) {{
        if (!card.querySelector("img")) {{
          const img = document.createElement("img");
          img.src = "data:image/png;base64," + pageData.b64;
          img.alt = MODE_LABEL + " " + (i + 1);
          card.innerHTML = "";
          card.appendChild(img);
        }}
      }} else {{
        if (card.querySelector("img")) {{
          card.innerHTML = `<div class="sheet-placeholder"><span>${{MODE_LABEL}} ${{i + 1}} of ${{TOTAL_PAGES}}</span></div>`;
        }}
      }}
    }}
  }}

  function updateDockUI(page1) {{
    const clamped = Math.max(1, Math.min(TOTAL_PAGES, page1));
    if (clamped !== currentPage) {{
      currentPage = clamped;
      adjustFrameToViewport(currentPage - 1);
    }}
    if (document.activeElement !== pageInput) {{
      pageInput.value = String(currentPage);
    }}
    btnPrev.disabled = currentPage <= 1;
    btnNext.disabled = currentPage >= TOTAL_PAGES;
  }}

  function applyZoom(newMult) {{
    zoomMultiplier = Math.max(0.5, Math.min(3.5, newMult));
    const availW = Math.max(120, stage.clientWidth - 32);
    const availH = Math.max(120, stage.clientHeight - 78);
    let anyWider = false;

    for (let i = 0; i < cardEls.length; i++) {{
      const dims = getPageDims(i);
      const fitScale = Math.min(availW / dims.w, availH / dims.h);
      const scale = fitScale * zoomMultiplier;
      const cardW = Math.round(dims.w * scale);
      const cardH = Math.round(dims.h * scale);
      cardEls[i].style.width = cardW + "px";
      cardEls[i].style.height = cardH + "px";
      if (cardW > stage.clientWidth - 20) anyWider = true;
    }}

    zoomLabel.textContent = Math.round(zoomMultiplier * 100) + "%";
    stage.classList.toggle("is-zoomed", anyWider);
  }}

  function resetToFit() {{
    adjustFrameToViewport(currentPage - 1);
    applyZoom(1.0);
  }}

  function scrollToPage(page1, instant) {{
    const p = Math.max(1, Math.min(TOTAL_PAGES, parseInt(page1, 10) || 1));
    updateDockUI(p);
    applySlidingWindow(p);
    const targetCard = cardEls[p - 1];
    if (targetCard) {{
      targetCard.scrollIntoView({{ behavior: instant ? "auto" : "smooth", block: "start" }});
    }}
  }}

  // Real-time scroll tracker
  let scrollTrackRaf = null;
  stage.addEventListener("scroll", () => {{
    if (scrollTrackRaf) return;
    scrollTrackRaf = requestAnimationFrame(() => {{
      scrollTrackRaf = null;
      const stageRect = stage.getBoundingClientRect();
      const midY = stageRect.top + stageRect.height * 0.42;
      let bestPage = currentPage;
      let bestDist = Infinity;

      for (let i = 0; i < cardEls.length; i++) {{
        const r = cardEls[i].getBoundingClientRect();
        const center = (r.top + r.bottom) * 0.5;
        const dist = Math.abs(center - midY);
        if (dist < bestDist) {{
          bestDist = dist;
          bestPage = i + 1;
        }}
      }}

      if (bestPage !== currentPage) {{
        updateDockUI(bestPage);
        applySlidingWindow(bestPage);
      }}
    }});
  }}, {{ passive: true }});

  // Drag-to-pan when zoomed
  let isDragging = false;
  let dragStartX = 0, dragStartY = 0, startScrollL = 0, startScrollT = 0;
  stage.addEventListener("mousedown", (e) => {{
    if (!stage.classList.contains("is-zoomed") || e.target.closest(".studio-dock")) return;
    isDragging = true;
    stage.classList.add("is-dragging");
    dragStartX = e.clientX;
    dragStartY = e.clientY;
    startScrollL = stage.scrollLeft;
    startScrollT = stage.scrollTop;
  }});
  window.addEventListener("mousemove", (e) => {{
    if (!isDragging) return;
    stage.scrollLeft = startScrollL - (e.clientX - dragStartX);
    stage.scrollTop = startScrollT - (e.clientY - dragStartY);
  }});
  window.addEventListener("mouseup", () => {{
    if (!isDragging) return;
    isDragging = false;
    stage.classList.remove("is-dragging");
  }});

  btnPrev.addEventListener("click", () => scrollToPage(currentPage - 1, false));
  btnNext.addEventListener("click", () => scrollToPage(currentPage + 1, false));
  pageInput.addEventListener("change", () => scrollToPage(pageInput.value, false));
  pageInput.addEventListener("keydown", (e) => {{
    if (e.key === "Enter") {{
      e.preventDefault();
      pageInput.blur();
      scrollToPage(pageInput.value, false);
    }}
  }});
  document.getElementById("btnZoomIn").addEventListener("click", () => applyZoom(zoomMultiplier + 0.25));
  document.getElementById("btnZoomOut").addEventListener("click", () => applyZoom(zoomMultiplier - 0.25));
  document.getElementById("btnFit").addEventListener("click", resetToFit);

  stage.addEventListener("wheel", (e) => {{
    if (e.ctrlKey || e.metaKey) {{
      e.preventDefault();
      applyZoom(zoomMultiplier + (e.deltaY < 0 ? 0.15 : -0.15));
    }}
  }}, {{ passive: false }});

  stage.addEventListener("dblclick", (e) => {{
    if (e.target.closest(".studio-dock")) return;
    Math.abs(zoomMultiplier - 1.0) < 0.05 ? applyZoom(1.75) : resetToFit();
  }});

  window.addEventListener("keydown", (e) => {{
    if (document.activeElement === pageInput) return;
    if (e.key === "ArrowLeft") {{ e.preventDefault(); scrollToPage(currentPage - 1, false); }}
    else if (e.key === "ArrowRight") {{ e.preventDefault(); scrollToPage(currentPage + 1, false); }}
    else if (e.key === "+" || e.key === "=") applyZoom(zoomMultiplier + 0.25);
    else if (e.key === "-") applyZoom(zoomMultiplier - 0.25);
    else if (e.key === "0") resetToFit();
  }});

  new ResizeObserver(() => {{
    applyZoom(zoomMultiplier);
  }}).observe(stage);

  if (window.parent) {{
    window.parent.addEventListener("resize", () => {{
      adjustFrameToViewport(currentPage - 1);
      applyZoom(zoomMultiplier);
    }});
  }}

  adjustFrameToViewport(0);
  applyZoom(1.0);
  updateDockUI(1);
  applySlidingWindow(1);
}})();
</script>
</body>
</html>"""


# ==============================================================================
# 6. STREAMLIT WEB APPLICATION (SHEETCRAFT PDF)
# ==============================================================================

def run_streamlit_app() -> None:
    """Launch the SheetCraft PDF Streamlit Web UI."""
    import streamlit as st
    import streamlit.components.v1 as components

    st.set_page_config(
        page_title=APP_NAME,
        page_icon="📄",
        layout="wide",
        initial_sidebar_state="collapsed",
    )

    st.markdown(
        """
        <style>
        .block-container {
            padding-top: 1.4rem !important;
            padding-bottom: 1.5rem !important;
            max-width: 1440px !important;
        }
        header[data-testid="stHeader"] {
            background: transparent !important;
            height: 2.0rem !important;
        }
        /* Clean brand header title */
        .app-brand-title {
            margin: 0 !important;
            padding: 2px 0 !important;
            font-size: 1.38rem !important;
            font-weight: 700 !important;
            line-height: 1.25 !important;
            letter-spacing: -0.015em !important;
            display: flex !important;
            align-items: center !important;
            gap: 8px !important;
        }
        /* Smooth, flicker-free segmented top navigation bar */
        div[data-testid="stSegmentedControl"],
        div[role="radiogroup"][aria-label="Workspace"] {
            margin-bottom: 0px !important;
        }
        .nav-divider {
            height: 1px;
            background: rgba(148, 163, 184, 0.22);
            margin: 2px 0 6px 0;
        }
        /* Sleek, compact studio file uploader bar (desktop & mobile) */
        div[data-testid="stFileUploader"] > label {
            margin-bottom: 4px !important;
        }
        div[data-testid="stFileUploader"] > label p {
            font-size: 12.5px !important;
            font-weight: 600 !important;
            opacity: 0.85;
        }
        section[data-testid="stFileUploaderDropzone"] {
            padding: 8px 12px !important;
            min-height: 0 !important;
            border-radius: 10px !important;
            display: flex !important;
            flex-direction: row !important;
            flex-wrap: wrap !important;
            align-items: center !important;
            justify-content: space-between !important;
            gap: 8px 12px !important;
        }
        section[data-testid="stFileUploaderDropzone"] > div:first-child {
            display: flex !important;
            flex-direction: row !important;
            align-items: center !important;
            gap: 8px !important;
            margin: 0 !important;
            padding: 0 !important;
        }
        section[data-testid="stFileUploaderDropzone"] svg {
            width: 18px !important;
            height: 18px !important;
            margin: 0 !important;
        }
        section[data-testid="stFileUploaderDropzone"] span,
        section[data-testid="stFileUploaderDropzone"] small {
            font-size: 12px !important;
            line-height: 1.25 !important;
            margin: 0 !important;
        }
        section[data-testid="stFileUploaderDropzone"] button {
            padding: 4px 12px !important;
            min-height: 30px !important;
            height: 30px !important;
            font-size: 12.5px !important;
            font-weight: 600 !important;
            border-radius: 7px !important;
            margin: 0 !important;
        }
        /* Compact uploaded file pills */
        div[data-testid="stFileUploaderFile"] {
            padding: 4px 8px !important;
            min-height: 0 !important;
            border-radius: 8px !important;
            margin-top: 4px !important;
        }
        div[data-testid="stFileUploaderFileName"] {
            font-size: 12.5px !important;
        }
        .meta-pills {
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            margin: 10px 0 12px 0;
        }
        .meta-pill {
            display: inline-flex;
            align-items: center;
            padding: 4px 11px;
            border-radius: 999px;
            font-size: 12.5px;
            font-weight: 500;
            background: rgba(148, 163, 184, 0.14);
            border: 1px solid rgba(148, 163, 184, 0.24);
        }
        /* Ensure Streamlit component wrappers shrink-wrap dynamically resized iframes */
        div[data-testid="stElementContainer"]:has(iframe),
        div[data-testid="stCustomComponentV1"]:has(iframe),
        div[data-testid="stIFrame"] {
            height: auto !important;
            min-height: 0 !important;
            line-height: 0 !important;
        }
        div[data-testid="stIFrame"] iframe {
            display: block !important;
        }
        /* Clean, formal, official download button */
        div[data-testid="stDownloadButton"] > button {
            width: 100%;
            min-height: 44px;
            border-radius: 8px !important;
            font-weight: 600 !important;
            font-size: 14px !important;
            letter-spacing: 0.01em;
            background: #2563eb !important;
            color: #ffffff !important;
            border: 1px solid #1d4ed8 !important;
            box-shadow: 0 2px 6px rgba(37, 99, 235, 0.22) !important;
            transition: background 0.15s ease, box-shadow 0.15s ease !important;
        }
        div[data-testid="stDownloadButton"] > button:hover {
            background: #1d4ed8 !important;
            box-shadow: 0 4px 12px rgba(37, 99, 235, 0.30) !important;
        }
        @media (max-width: 768px) {
            .block-container {
                padding-top: 3.1rem !important;
                padding-left: 0.95rem !important;
                padding-right: 0.95rem !important;
            }
            /* Header horizontal row: clean, natural breathing room between title and stacked tabs */
            div[data-testid="stHorizontalBlock"]:first-of-type {
                row-gap: 0.85rem !important;
                column-gap: 0.75rem !important;
            }
            .app-brand-title {
                font-size: 1.32rem !important;
                padding: 2px 0 8px 0 !important;
                margin-bottom: 4px !important;
            }
            div[data-testid="stSegmentedControl"],
            div[role="radiogroup"][aria-label="Workspace"] {
                margin-top: 6px !important;
                margin-bottom: 0px !important;
            }
            .nav-divider {
                margin: 2px 0 6px 0 !important;
            }
            div[data-testid="stElementContainer"]:has(.nav-divider) {
                margin-top: -6px !important;
                margin-bottom: -4px !important;
            }
        }
        /* Mobile (<640px): Intrinsic-width responsive packing without crushing labels */
        @media (max-width: 640px) {
            /* Stretch top workspace segmented control across full mobile width with equal tabs */
            div[data-testid="stSegmentedControl"],
            div[data-testid="stSegmentedControl"] > div[role="radiogroup"] {
                display: flex !important;
                width: 100% !important;
            }
            div[data-testid="stSegmentedControl"] button,
            div[data-testid="stSegmentedControl"] label {
                flex: 1 1 0 !important;
                justify-content: center !important;
                min-height: 36px !important;
            }

            /* Keep nested horizontal blocks in a wrapping horizontal row */
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] {
                flex-direction: row !important;
                flex-wrap: wrap !important;
                align-items: flex-end !important;
                gap: 0.45rem !important;
            }

            /* Default: equal proportional items (4 presets in 1 single bar, 4 crop fields in 1 row) */
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] > [data-testid="column"],
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
                flex: 1 1 0% !important;
                min-width: 0 !important;
                width: auto !important;
            }

            /* Prevent awkward mid-word wrapping like "Margi / n" or "Si / ze" */
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] label p {
                white-space: nowrap !important;
                word-break: normal !important;
                overflow-wrap: normal !important;
                font-size: 0.80rem !important;
            }

            /* Number inputs in 2- or 3-column rows need >= 84px so labels & values never crush */
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"]:has(input[type="text"]),
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"]:has([data-baseweb="select"]) {
                align-items: stretch !important;
            }
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"]:has(input[type="text"]) > [data-testid="column"]:has([data-testid="stNumberInput"]),
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"]:has(input[type="text"]) > [data-testid="stColumn"]:has([data-testid="stNumberInput"]),
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"]:has([data-baseweb="select"]) > [data-testid="column"]:has([data-testid="stNumberInput"]),
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"]:has([data-baseweb="select"]) > [data-testid="stColumn"]:has([data-testid="stNumberInput"]) {
                flex: 1 1 45% !important;
                min-width: 96px !important;
            }

            /* Text & Select inputs wrap onto their own clean row when paired with 2+ siblings */
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] > [data-testid="column"]:has(input[type="text"]),
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:has(input[type="text"]) {
                flex: 1 1 100% !important;
                min-width: 160px !important;
            }
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] > [data-testid="column"]:has([data-baseweb="select"]),
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:has([data-baseweb="select"]) {
                flex: 1 1 45% !important;
                min-width: 120px !important;
            }

            /* Compact padding inside mobile preset buttons & 4-up crop inputs */
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] button {
                padding-left: 0.35rem !important;
                padding-right: 0.35rem !important;
                font-size: 0.85rem !important;
                white-space: nowrap !important;
            }
            [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] [data-testid="stNumberInput"] input {
                padding-left: 0.45rem !important;
                padding-right: 0.25rem !important;
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    @st.cache_data(show_spinner=False, max_entries=24)
    def _cached_merge(
        file_tuples: Tuple[Tuple[str, bytes], ...],
        ranges: Tuple[str, ...],
        add_bookmarks: bool,
        pnum: PageNumberConfig,
    ) -> bytes:
        return merge_pdf_blobs(file_tuples, page_ranges=ranges, add_bookmarks=add_bookmarks, page_numbers=pnum)

    @st.cache_data(show_spinner=False, max_entries=32)
    def _cached_nup(source_bytes: bytes, cfg: NupConfig) -> Tuple[bytes, NupSummary]:
        return generate_nup_pdf(source_bytes, cfg)

    @st.cache_data(show_spinner=False, max_entries=32)
    def _cached_batch_preview(
        pdf_bytes: bytes,
        dpi: int,
        crop_preview: Optional[CropConfig],
    ) -> List[Dict[str, object]]:
        return render_pdf_batch_b64(pdf_bytes, dpi=dpi, crop_box_preview=crop_preview, max_pages=120)

    st.session_state.setdefault("active_workspace", "N-Up & Impose")
    st.session_state.setdefault("cols", 2)
    st.session_state.setdefault("rows", 1)
    st.session_state.setdefault("preview_mode", "Output sheet")

    def _sanitize_pdf_filename(raw_name: str, fallback: str) -> str:
        clean = Path((raw_name or "").strip()).name
        if not clean:
            clean = fallback
        if not clean.lower().endswith(".pdf"):
            clean += ".pdf"
        return clean

    def render_shared_web_preview(
        target_pdf: bytes,
        mode_label: str,
        crop_overlay: Optional[CropConfig] = None,
    ) -> None:
        """
        Render the active PDF in a single batched pass with per-page dimensions
        and pass it to the zero-reload +/- 2 sliding-window viewer.
        """
        pages_payload = _cached_batch_preview(target_pdf, 115, crop_overlay)
        viewer_h = 580
        viewer_html = build_interactive_viewer_html(
            pages_payload=pages_payload,
            mode_label=mode_label,
            viewer_height_px=viewer_h,
        )
        components.html(viewer_html, height=viewer_h + 4, scrolling=False)

    # Header + Single-Active-View Navigation Bar (prevents dual-iframe flash on tab switch)
    head_left, head_right = st.columns([1.0, 1.3], gap="large", vertical_alignment="center")
    with head_left:
        st.markdown(f'<h3 class="app-brand-title"><span>📄</span><span>{APP_NAME}</span></h3>', unsafe_allow_html=True)
    with head_right:
        if hasattr(st, "segmented_control"):
            selected_tab = st.segmented_control(
                "Workspace",
                options=["N-Up & Impose", "Merge PDFs"],
                selection_mode="single",
                default=st.session_state["active_workspace"],
                key="workspace_nav",
                label_visibility="collapsed",
            )
            if selected_tab and selected_tab != st.session_state["active_workspace"]:
                st.session_state["active_workspace"] = selected_tab
        else:
            selected_tab = st.radio(
                "Workspace",
                options=["N-Up & Impose", "Merge PDFs"],
                horizontal=True,
                key="active_workspace",
                label_visibility="collapsed",
            )

    st.markdown('<div class="nav-divider"></div>', unsafe_allow_html=True)

    active_ws = st.session_state.get("active_workspace") or "N-Up & Impose"

    # ==========================================================================
    # VIEW 1: N-UP & IMPOSE
    # ==========================================================================
    if active_ws == "N-Up & Impose":
        ctrl_col, preview_col = st.columns([1.0, 1.3], gap="large")

        with ctrl_col:
            uploaded_files = st.file_uploader(
                "Drop one or more PDFs here",
                type=["pdf"],
                accept_multiple_files=True,
                key="nup_uploader",
                help="Single PDF for N-Up imposition, or multiple PDFs to combine & impose.",
            )

            if not uploaded_files:
                with preview_col:
                    st.markdown(
                        """
                        <div style="
                            height: clamp(260px, 52vh, 520px); border-radius: 14px;
                            border: 1.5px dashed rgba(148,163,184,0.32);
                            display: flex; flex-direction: column;
                            align-items: center; justify-content: center;
                            color: #94a3b8; text-align: center; padding: 24px;
                        ">
                            <div style="font-size: 34px; margin-bottom: 8px;">📑</div>
                            <div style="font-size: 15px; font-weight: 600;">Live Sheet Preview</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
            else:
                file_tuples = tuple((f.name, f.getvalue()) for f in uploaded_files)
                if len(file_tuples) == 1:
                    working_pdf_bytes = file_tuples[0][1]
                    base_stem = Path(file_tuples[0][0]).stem
                else:
                    working_pdf_bytes = _cached_merge(
                        file_tuples,
                        tuple([""] * len(file_tuples)),
                        True,
                        PageNumberConfig(mode="Off"),
                    )
                    base_stem = f"{Path(file_tuples[0][0]).stem}_merged"

                preset_cols = st.columns(4)
                for idx, (label, pc, pr) in enumerate(GRID_PRESETS[:4]):
                    is_active = st.session_state["cols"] == pc and st.session_state["rows"] == pr
                    if preset_cols[idx].button(
                        label,
                        key=f"preset_{label}",
                        use_container_width=True,
                        type="primary" if is_active else "secondary",
                        help=f"{pc} columns × {pr} rows per sheet",
                    ):
                        st.session_state["cols"] = pc
                        st.session_state["rows"] = pr
                        st.rerun()

                c_col, r_col = st.columns(2)
                with c_col:
                    cols_val = st.number_input("Columns", min_value=1, max_value=12, key="cols", help="Columns per sheet")
                with r_col:
                    rows_val = st.number_input("Rows", min_value=1, max_value=12, key="rows", help="Rows per sheet")

                p_col, o_col = st.columns(2)
                with p_col:
                    paper_size = st.selectbox("Paper", options=list(PAPER_SIZES_PT.keys()) + ["Match Source"], index=0)
                with o_col:
                    orientation = st.selectbox(
                        "Orientation",
                        options=["auto", "portrait", "landscape"],
                        format_func=lambda x: x.capitalize(),
                        index=0,
                        help="Auto picks Portrait or Landscape for best page fill",
                    )

                m_col, g_col, rng_col = st.columns([1, 1, 1.3])
                with m_col:
                    margin_pt = st.number_input("Margin (pt)", min_value=0.0, max_value=200.0, value=0.0, step=2.0, help="Outer sheet margin in points")
                with g_col:
                    gutter_pt = st.number_input("Gutter (pt)", min_value=0.0, max_value=200.0, value=0.0, step=2.0, help="Spacing between grid cells in points")
                with rng_col:
                    page_range = st.text_input("Pages", placeholder="e.g. 1-10, 14, odd", help="Filter pages (e.g. 1-5, 8, odd, even)")

                with st.expander("Page Numbers, Crop & Cut Lines", expanded=False):
                    pn1, pn2, pn3 = st.columns([1.2, 1.2, 0.8])
                    pn_mode = pn1.selectbox("Page Numbers", options=PAGE_NUMBER_MODES, index=0, help="Stamp sheet or source page numbers")
                    pn_pos = pn2.selectbox("Position", options=PAGE_NUMBER_POSITIONS, index=0)
                    pn_size = pn3.number_input("Size (pt)", min_value=5.0, max_value=24.0, value=7.0, step=0.5)

                    auto_crop = st.checkbox('Auto-crop whitespace (0.5" / 36pt border)', value=False, help="Trim excess margins automatically")
                    auto_pad = st.slider("Auto-crop border (pt)", 0.0, 72.0, 36.0, 2.0) if auto_crop else 36.0

                    ct1, ct2, ct3, ct4 = st.columns(4)
                    crop_top = ct1.number_input("Top (pt)", min_value=0.0, max_value=400.0, value=0.0, step=4.0)
                    crop_bottom = ct2.number_input("Bottom (pt)", min_value=0.0, max_value=400.0, value=0.0, step=4.0)
                    crop_left = ct3.number_input("Left (pt)", min_value=0.0, max_value=400.0, value=0.0, step=4.0)
                    crop_right = ct4.number_input("Right (pt)", min_value=0.0, max_value=400.0, value=0.0, step=4.0)

                    opt1, opt2 = st.columns(2)
                    keep_aspect = opt1.checkbox("Keep aspect ratio", value=True)
                    cut_lines = opt2.checkbox("Cut lines", value=False, help="Dashed trim guides between cells")

                cfg = NupConfig(
                    cols=int(cols_val),
                    rows=int(rows_val),
                    paper_size=paper_size,
                    orientation=orientation,
                    margin_pt=float(margin_pt),
                    gutter_pt=float(gutter_pt),
                    keep_aspect_ratio=keep_aspect,
                    cut_lines=cut_lines,
                    page_range=page_range,
                    crop=CropConfig(
                        auto_crop=auto_crop,
                        auto_padding_pt=float(auto_pad),
                        top_pt=float(crop_top),
                        bottom_pt=float(crop_bottom),
                        left_pt=float(crop_left),
                        right_pt=float(crop_right),
                    ),
                    page_numbers=PageNumberConfig(
                        mode=pn_mode,
                        position=pn_pos,
                        font_size=float(pn_size),
                    ),
                ).normalized()

                try:
                    nup_bytes, summary = _cached_nup(working_pdf_bytes, cfg)
                except Exception as err:
                    st.error(f"Invalid setting: {err}")
                    nup_bytes, summary = None, None

                if nup_bytes and summary:
                    kb_size = summary.output_bytes_size / 1024.0
                    size_str = f"{kb_size:.1f} KB" if kb_size < 1024 else f"{kb_size / 1024.0:.2f} MB"
                    st.markdown(
                        f"""
                        <div class="meta-pills">
                            <span class="meta-pill">{summary.selected_pages_count} pages &rarr; {summary.output_sheets_count} sheets</span>
                            <span class="meta-pill">{size_str}</span>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                    default_nup_name = f"{base_stem}_{summary.cols}x{summary.rows}_nup.pdf"
                    custom_nup_name = st.text_input(
                        "Output filename",
                        value=default_nup_name,
                        key=f"nup_fname_{base_stem}_{summary.cols}x{summary.rows}",
                        help="Customize filename before downloading",
                    )
                    final_nup_name = _sanitize_pdf_filename(custom_nup_name, default_nup_name)

                    st.download_button(
                        label=f"Download {final_nup_name}",
                        data=nup_bytes,
                        file_name=final_nup_name,
                        mime="application/pdf",
                        use_container_width=True,
                        key="dl_nup_btn",
                    )

                    with preview_col:
                        mode = st.radio(
                            "Preview Mode",
                            options=["Output sheet", "Source page"],
                            horizontal=True,
                            label_visibility="collapsed",
                            key="preview_mode",
                        )
                        if mode == "Output sheet":
                            render_shared_web_preview(nup_bytes, "Sheet", crop_overlay=None)
                        else:
                            render_shared_web_preview(working_pdf_bytes, "Page", crop_overlay=cfg.crop)

    # ==========================================================================
    # VIEW 2: MERGE PDFS (WITH SHARED ASPECT-MATCHED CONTINUOUS PREVIEW)
    # ==========================================================================
    else:
        m_ctrl_col, m_prev_col = st.columns([1.0, 1.3], gap="large")

        with m_ctrl_col:
            merge_uploads = st.file_uploader(
                "Drop PDFs to merge",
                type=["pdf"],
                accept_multiple_files=True,
                key="merge_uploader",
                help="Upload multiple PDFs, reorder or filter pages, and preview continuously.",
            )

            if not merge_uploads:
                with m_prev_col:
                    st.markdown(
                        """
                        <div style="
                            height: clamp(260px, 52vh, 520px); border-radius: 14px;
                            border: 1.5px dashed rgba(148,163,184,0.32);
                            display: flex; flex-direction: column;
                            align-items: center; justify-content: center;
                            color: #94a3b8; text-align: center; padding: 24px;
                        ">
                            <div style="font-size: 34px; margin-bottom: 8px;">📚</div>
                            <div style="font-size: 15px; font-weight: 600;">Merged Document Preview</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
            else:
                st.session_state.setdefault("merge_order", [])
                # Use SHA-256 prefix so two distinct files with identical name & size never collide
                files_by_id: Dict[str, Tuple[str, bytes]] = {}
                current_ids: List[str] = []
                for f in merge_uploads:
                    raw = f.getvalue()
                    fid = f"{f.name}:{len(raw)}:{hashlib.sha256(raw[:2048]).hexdigest()[:10]}"
                    files_by_id[fid] = (f.name, raw)
                    current_ids.append(fid)

                ordered_ids = [fid for fid in st.session_state["merge_order"] if fid in files_by_id]
                for fid in current_ids:
                    if fid not in ordered_ids:
                        ordered_ids.append(fid)
                st.session_state["merge_order"] = ordered_ids

                per_file_ranges: List[str] = []
                for idx, fid in enumerate(list(ordered_ids)):
                    fname, _ = files_by_id[fid]
                    r1, r2, r3, r4 = st.columns([2.2, 1.3, 0.45, 0.45])
                    r1.markdown(
                        f"<div style='padding-top:8px; font-size:13px; font-weight:600; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;'>{idx + 1}. {fname}</div>",
                        unsafe_allow_html=True,
                    )
                    rng_val = r2.text_input("Pages", value="", placeholder="All", key=f"mrng_{fid}", label_visibility="collapsed")
                    per_file_ranges.append(rng_val)
                    if r3.button("↑", key=f"mup_{fid}", disabled=(idx == 0)):
                        ordered_ids[idx - 1], ordered_ids[idx] = ordered_ids[idx], ordered_ids[idx - 1]
                        st.session_state["merge_order"] = ordered_ids
                        st.rerun()
                    if r4.button("↓", key=f"mdn_{fid}", disabled=(idx == len(ordered_ids) - 1)):
                        ordered_ids[idx + 1], ordered_ids[idx] = ordered_ids[idx], ordered_ids[idx + 1]
                        st.session_state["merge_order"] = ordered_ids
                        st.rerun()

                mo1, mo2, mo3 = st.columns([1.1, 1.1, 0.8])
                add_toc = mo1.checkbox("Add file bookmarks", value=True, key="merge_toc")
                mpn_mode = mo2.selectbox("Page Numbers", options=["Off", "Sheet X of Y", "Sheet X"], index=0, key="merge_pn_mode")
                mpn_pos = mo3.selectbox("Position", options=PAGE_NUMBER_POSITIONS, index=0, key="merge_pn_pos")

                ordered_tuples = tuple(files_by_id[fid] for fid in ordered_ids)
                try:
                    merged_bytes = _cached_merge(
                        ordered_tuples,
                        tuple(per_file_ranges),
                        add_toc,
                        PageNumberConfig(mode=mpn_mode, position=mpn_pos, font_size=7.0),
                    )
                except Exception as err:
                    st.error(f"Merge error: {err}")
                    merged_bytes = None

                if merged_bytes:
                    total_merged_pages = len(inspect_pdf_pages(merged_bytes))
                    m_kb = len(merged_bytes) / 1024.0
                    m_size_str = f"{m_kb:.1f} KB" if m_kb < 1024 else f"{m_kb / 1024.0:.2f} MB"
                    st.markdown(
                        f"""
                        <div class="meta-pills">
                            <span class="meta-pill">{len(ordered_tuples)} files</span>
                            <span class="meta-pill">{total_merged_pages} pages</span>
                            <span class="meta-pill">{m_size_str}</span>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                    default_merge_name = f"{Path(ordered_tuples[0][0]).stem}_merged.pdf"
                    custom_merge_name = st.text_input(
                        "Output filename",
                        value=default_merge_name,
                        key=f"merge_fname_{Path(ordered_tuples[0][0]).stem}",
                        help="Customize filename before downloading",
                    )
                    final_merge_name = _sanitize_pdf_filename(custom_merge_name, default_merge_name)

                    st.download_button(
                        label=f"Download {final_merge_name}",
                        data=merged_bytes,
                        file_name=final_merge_name,
                        mime="application/pdf",
                        use_container_width=True,
                        key="dl_merge_btn",
                    )

                    with m_prev_col:
                        st.markdown("<div style='font-size:13.5px; font-weight:600; margin-bottom:8px;'>Merged Document Preview</div>", unsafe_allow_html=True)
                        render_shared_web_preview(merged_bytes, "Page", crop_overlay=None)


# ==============================================================================
# 7. NATIVE DESKTOP GUI (SHEETCRAFT PDF — CONTINUOUS SCROLL + +/- 2 WINDOW)
# ==============================================================================

def run_desktop_app() -> None:
    """Launch the SheetCraft PDF native Tkinter/ttk desktop application."""
    enable_high_dpi_awareness()

    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    try:
        from PIL import Image, ImageDraw, ImageTk
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("Pillow is required for the Desktop GUI: pip install pillow") from exc

    class QuickTooltip:
        """Lightweight, crisp hover tooltip for desktop widgets."""

        def __init__(self, widget: tk.Widget, text: str) -> None:
            self.widget = widget
            self.text = text
            self.tip_win: Optional[tk.Toplevel] = None
            self._after_id: Optional[str] = None
            widget.bind("<Enter>", self._schedule, add="+")
            widget.bind("<Leave>", self._hide, add="+")
            widget.bind("<ButtonPress>", self._hide, add="+")

        def _schedule(self, _event: tk.Event) -> None:
            self._cancel()
            self._after_id = self.widget.after(420, self._show)

        def _cancel(self) -> None:
            if self._after_id is not None:
                self.widget.after_cancel(self._after_id)
                self._after_id = None

        def _show(self) -> None:
            if self.tip_win or not self.text:
                return
            x = self.widget.winfo_rootx() + 12
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
            tw = tk.Toplevel(self.widget)
            tw.wm_overrideredirect(True)
            tw.wm_geometry(f"+{x}+{y}")
            lbl = tk.Label(
                tw,
                text=self.text,
                bg="#1e293b",
                fg="#f8fafc",
                padx=8,
                pady=4,
                font=("Segoe UI", 9),
                relief=tk.SOLID,
                borderwidth=1,
            )
            lbl.pack()
            self.tip_win = tw

        def _hide(self, _event: Optional[tk.Event] = None) -> None:
            self._cancel()
            if self.tip_win is not None:
                self.tip_win.destroy()
                self.tip_win = None

    class SheetCraftDesktopApp(tk.Tk):
        def __init__(self) -> None:
            super().__init__()
            self.title(APP_NAME)

            # Screen-clamped geometry so the window NEVER bleeds past the bottom edge
            sw = self.winfo_screenwidth()
            sh = self.winfo_screenheight()
            win_w = min(1320, max(940, int(sw * 0.86)))
            win_h = min(780, max(580, int(sh * 0.80)))
            pos_x = max(12, (sw - win_w) // 2)
            pos_y = max(12, (sh - win_h) // 2 - 18)
            self.geometry(f"{win_w}x{win_h}+{pos_x}+{pos_y}")
            self.minsize(880, 560)

            # Active preview buffers for both N-Up tab and Merge tab
            self.active_tab: str = "nup"  # "nup" | "merge"
            self.nup_source_bytes: Optional[bytes] = None
            self.nup_output_bytes: Optional[bytes] = None
            self.nup_summary: Optional[NupSummary] = None

            self.merge_files: List[Tuple[str, bytes]] = []
            self.merge_output_bytes: Optional[bytes] = None
            self.merge_total_pages: int = 0

            self.preview_page_idx: int = 0
            self.zoom_factor: float = 1.0
            self._render_job: Optional[str] = None
            self._resize_job: Optional[str] = None
            self._last_canvas_size: Tuple[int, int] = (0, 0)

            # Sliding-window (+/- 2) progressive cache + reusable open fitz.Document
            self._active_fitz_doc: Optional[fitz.Document] = None
            self._active_doc_id: Optional[int] = None
            self._window_photos: Dict[int, ImageTk.PhotoImage] = {}
            self._placeholder_photos: Dict[Tuple[int, int], ImageTk.PhotoImage] = {}
            self._canvas_img_ids: Dict[int, int] = {}
            self._card_positions: List[Tuple[int, int, int, int]] = []
            self._progressive_job: Optional[str] = None

            self._setup_styles()
            self._build_ui()

        def _setup_styles(self) -> None:
            style = ttk.Style(self)
            for preferred in ("vista", "clam", "aqua"):
                if preferred in style.theme_names():
                    style.theme_use(preferred)
                    break
            style.configure("Title.TLabel", font=("Segoe UI", 13, "bold"))
            style.configure("Section.TLabel", font=("Segoe UI", 9, "bold"))
            style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), padding=(12, 7))

        def _build_ui(self) -> None:
            paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
            paned.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

            left_container = ttk.Frame(paned)
            right_container = ttk.Frame(paned, padding=(6, 0, 0, 0))
            paned.add(left_container, weight=1)
            paned.add(right_container, weight=2)

            self.notebook = ttk.Notebook(left_container)
            self.notebook.pack(fill=tk.BOTH, expand=True)
            self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)

            nup_tab = ttk.Frame(self.notebook, padding=10)
            merge_tab = ttk.Frame(self.notebook, padding=10)
            self.notebook.add(nup_tab, text="  N-Up & Batch  ")
            self.notebook.add(merge_tab, text="  Merge PDFs  ")

            self._build_nup_tab(nup_tab)
            self._build_merge_tab(merge_tab)
            self._build_shared_preview_pane(right_container)

        def _build_nup_tab(self, parent: ttk.Frame) -> None:
            canvas = tk.Canvas(parent, highlightthickness=0)
            vscroll = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=canvas.yview)
            inner = ttk.Frame(canvas, padding=(2, 2, 8, 2))
            inner.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
            win_id = canvas.create_window((0, 0), window=inner, anchor="nw")
            canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win_id, width=e.width))
            canvas.configure(yscrollcommand=vscroll.set)

            canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            vscroll.pack(side=tk.RIGHT, fill=tk.Y)

            ttk.Label(inner, text="N-Up Imposition & Crop", style="Title.TLabel").grid(
                row=0, column=0, columnspan=3, sticky="w", pady=(0, 8)
            )

            self.var_src = tk.StringVar()
            self.var_out = tk.StringVar()
            self.var_cols = tk.IntVar(value=2)
            self.var_rows = tk.IntVar(value=1)
            self.var_paper = tk.StringVar(value="A4")
            self.var_orient = tk.StringVar(value="auto")
            self.var_margin = tk.DoubleVar(value=0.0)
            self.var_gutter = tk.DoubleVar(value=0.0)
            self.var_autocrop = tk.BooleanVar(value=False)
            self.var_ctop = tk.DoubleVar(value=0.0)
            self.var_cbot = tk.DoubleVar(value=0.0)
            self.var_cleft = tk.DoubleVar(value=0.0)
            self.var_cright = tk.DoubleVar(value=0.0)
            self.var_pages = tk.StringVar(value="")
            self.var_aspect = tk.BooleanVar(value=True)
            self.var_cutlines = tk.BooleanVar(value=False)
            self.var_pnum_mode = tk.StringVar(value="Off")
            self.var_pnum_pos = tk.StringVar(value="Bottom Center")
            self.var_pnum_size = tk.DoubleVar(value=7.0)
            self.var_status = tk.StringVar(value="Ready — 0pt sheet margin")

            ttk.Label(inner, text="Source PDF").grid(row=1, column=0, sticky="w", pady=3)
            ent_src = ttk.Entry(inner, textvariable=self.var_src)
            ent_src.grid(row=1, column=1, sticky="ew", padx=5)
            btn_browse = ttk.Button(inner, text="Browse", command=self._browse_source)
            btn_browse.grid(row=1, column=2, sticky="ew")
            QuickTooltip(btn_browse, "Select a PDF file to impose")

            ttk.Label(inner, text="Output PDF").grid(row=2, column=0, sticky="w", pady=3)
            ttk.Entry(inner, textvariable=self.var_out).grid(row=2, column=1, sticky="ew", padx=5)
            btn_save = ttk.Button(inner, text="Save As", command=self._browse_output)
            btn_save.grid(row=2, column=2, sticky="ew")
            QuickTooltip(btn_save, "Choose destination path and filename")

            ttk.Label(inner, text="Grid (C×R)").grid(row=3, column=0, sticky="w", pady=5)
            grid_row = ttk.Frame(inner)
            grid_row.grid(row=3, column=1, columnspan=2, sticky="ew", padx=5)
            for label, c, r in (("2x1", 2, 1), ("1x2", 1, 2), ("2x2", 2, 2), ("3x2", 3, 2)):
                b = ttk.Button(grid_row, text=label, width=4, command=lambda cc=c, rr=r: self._set_grid(cc, rr))
                b.pack(side=tk.LEFT, padx=(0, 3))
                QuickTooltip(b, f"{c} cols × {r} rows")
            ttk.Spinbox(grid_row, from_=1, to=12, width=3, textvariable=self.var_cols, command=self._schedule_refresh).pack(side=tk.LEFT, padx=(4, 2))
            ttk.Label(grid_row, text="×").pack(side=tk.LEFT)
            ttk.Spinbox(grid_row, from_=1, to=12, width=3, textvariable=self.var_rows, command=self._schedule_refresh).pack(side=tk.LEFT, padx=(2, 0))

            ttk.Label(inner, text="Paper & View").grid(row=4, column=0, sticky="w", pady=5)
            pv_row = ttk.Frame(inner)
            pv_row.grid(row=4, column=1, columnspan=2, sticky="ew", padx=5)
            cb_paper = ttk.Combobox(
                pv_row,
                textvariable=self.var_paper,
                values=list(PAPER_SIZES_PT.keys()) + ["Match Source"],
                width=11,
                state="readonly",
            )
            cb_paper.pack(side=tk.LEFT, padx=(0, 6))
            cb_paper.bind("<<ComboboxSelected>>", lambda _e: self._schedule_refresh())
            for val, text in (("auto", "Auto"), ("portrait", "Portrait"), ("landscape", "Landscape")):
                rb = ttk.Radiobutton(pv_row, text=text, value=val, variable=self.var_orient, command=self._schedule_refresh)
                rb.pack(side=tk.LEFT, padx=3)
            QuickTooltip(pv_row, "Auto chooses Portrait or Landscape for optimal fill")

            ttk.Label(inner, text="Sheet (pt)").grid(row=5, column=0, sticky="w", pady=5)
            mg_row = ttk.Frame(inner)
            mg_row.grid(row=5, column=1, columnspan=2, sticky="ew", padx=5)
            ttk.Label(mg_row, text="Margin:").pack(side=tk.LEFT)
            ttk.Spinbox(mg_row, from_=0, to=200, width=5, textvariable=self.var_margin, command=self._schedule_refresh).pack(side=tk.LEFT, padx=(3, 8))
            ttk.Label(mg_row, text="Gutter:").pack(side=tk.LEFT)
            ttk.Spinbox(mg_row, from_=0, to=200, width=5, textvariable=self.var_gutter, command=self._schedule_refresh).pack(side=tk.LEFT, padx=(3, 0))
            QuickTooltip(mg_row, "Outer sheet margin and inner cell spacing in points")

            ttk.Label(inner, text="Page Numbers").grid(row=6, column=0, sticky="w", pady=5)
            pn_row = ttk.Frame(inner)
            pn_row.grid(row=6, column=1, columnspan=2, sticky="ew", padx=5)
            cb_pnum = ttk.Combobox(pn_row, textvariable=self.var_pnum_mode, values=PAGE_NUMBER_MODES, width=13, state="readonly")
            cb_pnum.pack(side=tk.LEFT, padx=(0, 4))
            cb_pnum.bind("<<ComboboxSelected>>", lambda _e: self._schedule_refresh())
            cb_ppos = ttk.Combobox(pn_row, textvariable=self.var_pnum_pos, values=PAGE_NUMBER_POSITIONS, width=13, state="readonly")
            cb_ppos.pack(side=tk.LEFT, padx=(0, 4))
            cb_ppos.bind("<<ComboboxSelected>>", lambda _e: self._schedule_refresh())
            ttk.Spinbox(pn_row, from_=5, to=24, increment=0.5, width=4, textvariable=self.var_pnum_size, command=self._schedule_refresh).pack(side=tk.LEFT)
            QuickTooltip(pn_row, "Stamp printer-safe Sheet or Source Page numbers (7pt default)")

            ttk.Label(inner, text="Page Crop").grid(row=7, column=0, sticky="nw", pady=5)
            crop_box = ttk.Frame(inner)
            crop_box.grid(row=7, column=1, columnspan=2, sticky="ew", padx=5)
            chk_ac = ttk.Checkbutton(
                crop_box,
                text='Auto-crop whitespace (0.5" / 36pt border)',
                variable=self.var_autocrop,
                command=self._schedule_refresh,
            )
            chk_ac.pack(anchor="w")
            QuickTooltip(chk_ac, "Automatically trim excess outer whitespace")
            insets = ttk.Frame(crop_box)
            insets.pack(fill=tk.X, pady=(3, 0))
            for lbl, var in (("T:", self.var_ctop), ("B:", self.var_cbot), ("L:", self.var_cleft), ("R:", self.var_cright)):
                ttk.Label(insets, text=lbl).pack(side=tk.LEFT)
                ttk.Spinbox(insets, from_=0, to=400, width=4, textvariable=var, command=self._schedule_refresh).pack(side=tk.LEFT, padx=(2, 5))

            ttk.Label(inner, text="Pages").grid(row=8, column=0, sticky="w", pady=5)
            ent_pages = ttk.Entry(inner, textvariable=self.var_pages)
            ent_pages.grid(row=8, column=1, columnspan=2, sticky="ew", padx=5)
            ent_pages.bind("<KeyRelease>", lambda _e: self._schedule_refresh())
            QuickTooltip(ent_pages, "e.g. 1-10, 14, odd, even (blank = all)")

            opts_row = ttk.Frame(inner)
            opts_row.grid(row=9, column=1, columnspan=2, sticky="w", padx=5, pady=4)
            ttk.Checkbutton(opts_row, text="Keep aspect ratio", variable=self.var_aspect, command=self._schedule_refresh).pack(side=tk.LEFT, padx=(0, 10))
            ttk.Checkbutton(opts_row, text="Cut lines", variable=self.var_cutlines, command=self._schedule_refresh).pack(side=tk.LEFT)

            act_row = ttk.Frame(inner)
            act_row.grid(row=10, column=0, columnspan=3, sticky="ew", pady=(10, 4))
            act_row.columnconfigure(0, weight=2)
            act_row.columnconfigure(1, weight=1)
            btn_gen = ttk.Button(act_row, text="Save N-Up PDF", style="Primary.TButton", command=self._save_generated_pdf)
            btn_gen.grid(row=0, column=0, sticky="ew", padx=(0, 6))
            btn_batch = ttk.Button(act_row, text="Batch Folder...", command=self._batch_folder)
            btn_batch.grid(row=0, column=1, sticky="ew")
            QuickTooltip(btn_batch, "Apply current layout to all PDFs in a folder")

            ttk.Label(inner, textvariable=self.var_status, foreground="#2563eb").grid(
                row=11, column=0, columnspan=3, sticky="w", pady=(4, 0)
            )
            inner.columnconfigure(1, weight=1)

        def _build_merge_tab(self, parent: ttk.Frame) -> None:
            ttk.Label(parent, text="Merge PDFs", style="Title.TLabel").pack(anchor="w", pady=(0, 6))

            list_wrap = ttk.Frame(parent)
            list_wrap.pack(fill=tk.BOTH, expand=True, pady=4)
            self.merge_listbox = tk.Listbox(list_wrap, selectmode=tk.EXTENDED, font=("Segoe UI", 10), activestyle="none")
            sb = ttk.Scrollbar(list_wrap, orient=tk.VERTICAL, command=self.merge_listbox.yview)
            self.merge_listbox.configure(yscrollcommand=sb.set)
            self.merge_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            sb.pack(side=tk.RIGHT, fill=tk.Y)

            btns = ttk.Frame(parent)
            btns.pack(fill=tk.X, pady=5)
            b_add = ttk.Button(btns, text="+ Add PDFs", command=self._merge_add)
            b_add.pack(side=tk.LEFT, padx=(0, 4))
            QuickTooltip(b_add, "Add one or more PDFs to merge queue")
            ttk.Button(btns, text="↑", width=3, command=lambda: self._merge_move(-1)).pack(side=tk.LEFT, padx=2)
            ttk.Button(btns, text="↓", width=3, command=lambda: self._merge_move(1)).pack(side=tk.LEFT, padx=2)
            ttk.Button(btns, text="Remove", command=self._merge_remove).pack(side=tk.LEFT, padx=4)
            ttk.Button(btns, text="Clear", command=self._merge_clear).pack(side=tk.LEFT, padx=2)

            m_opts = ttk.Frame(parent)
            m_opts.pack(fill=tk.X, pady=4)
            self.var_merge_toc = tk.BooleanVar(value=True)
            self.var_merge_pnum = tk.StringVar(value="Off")
            self.var_merge_ppos = tk.StringVar(value="Bottom Center")

            ttk.Checkbutton(m_opts, text="Add file bookmarks", variable=self.var_merge_toc, command=self._refresh_merge_preview).pack(anchor="w")
            pn_line = ttk.Frame(m_opts)
            pn_line.pack(fill=tk.X, pady=(4, 0))
            ttk.Label(pn_line, text="Page Numbers:").pack(side=tk.LEFT)
            cb_mpn = ttk.Combobox(pn_line, textvariable=self.var_merge_pnum, values=["Off", "Sheet X of Y", "Sheet X"], width=12, state="readonly")
            cb_mpn.pack(side=tk.LEFT, padx=4)
            cb_mpn.bind("<<ComboboxSelected>>", lambda _e: self._refresh_merge_preview())
            cb_mpos = ttk.Combobox(pn_line, textvariable=self.var_merge_ppos, values=PAGE_NUMBER_POSITIONS, width=13, state="readonly")
            cb_mpos.pack(side=tk.LEFT)
            cb_mpos.bind("<<ComboboxSelected>>", lambda _e: self._refresh_merge_preview())

            self.var_merge_status = tk.StringVar(value="Add PDFs to preview & merge")
            ttk.Label(parent, textvariable=self.var_merge_status, foreground="#2563eb").pack(anchor="w", pady=(6, 4))

            ttk.Button(
                parent,
                text="Save Merged PDF...",
                style="Primary.TButton",
                command=self._merge_execute,
            ).pack(fill=tk.X, pady=(4, 0))

        def _build_shared_preview_pane(self, parent: ttk.Frame) -> None:
            top_bar = ttk.Frame(parent)
            top_bar.pack(fill=tk.X, pady=(0, 6))

            self.lbl_preview_title = ttk.Label(top_bar, text="Live Preview", style="Section.TLabel")
            self.lbl_preview_title.pack(side=tk.LEFT)

            self.var_preview_mode = tk.StringVar(value="output")
            self.rb_prev_out = ttk.Radiobutton(
                top_bar,
                text="Output Sheet",
                value="output",
                variable=self.var_preview_mode,
                command=self._on_preview_mode_change,
            )
            self.rb_prev_src = ttk.Radiobutton(
                top_bar,
                text="Source Page",
                value="source",
                variable=self.var_preview_mode,
                command=self._on_preview_mode_change,
            )
            self.rb_prev_src.pack(side=tk.RIGHT, padx=(6, 0))
            self.rb_prev_out.pack(side=tk.RIGHT)

            canvas_container = ttk.Frame(parent)
            canvas_container.pack(fill=tk.BOTH, expand=True)

            self.canvas = tk.Canvas(canvas_container, bg="#181b23", highlightthickness=0)
            vbar = ttk.Scrollbar(canvas_container, orient=tk.VERTICAL, command=self._on_desktop_vscroll)
            hbar = ttk.Scrollbar(canvas_container, orient=tk.HORIZONTAL, command=self.canvas.xview)
            self.canvas.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)

            self.canvas.grid(row=0, column=0, sticky="nsew")
            vbar.grid(row=0, column=1, sticky="ns")
            hbar.grid(row=1, column=0, sticky="ew")
            canvas_container.rowconfigure(0, weight=1)
            canvas_container.columnconfigure(0, weight=1)

            hud = tk.Frame(self.canvas, bg="#111621", bd=1, relief=tk.FLAT, padx=8, pady=4)
            tk.Button(hud, text="◀", bg="#1e293b", fg="#f8fafc", relief=tk.FLAT, command=self._prev_page).pack(side=tk.LEFT, padx=2)

            self.var_page_jump = tk.StringVar(value="0")
            ent_jump = tk.Entry(hud, textvariable=self.var_page_jump, width=4, justify="center", bg="#1e293b", fg="#ffffff", insertbackground="#ffffff", relief=tk.FLAT, font=("Segoe UI", 9, "bold"))
            ent_jump.pack(side=tk.LEFT, padx=(4, 2))
            ent_jump.bind("<Return>", self._on_page_jump_submit)

            self.lbl_sheet = tk.Label(hud, text="of 0", bg="#111621", fg="#f8fafc", font=("Segoe UI", 9, "bold"), padx=4)
            self.lbl_sheet.pack(side=tk.LEFT)
            tk.Button(hud, text="▶", bg="#1e293b", fg="#f8fafc", relief=tk.FLAT, command=self._next_page).pack(side=tk.LEFT, padx=2)

            tk.Frame(hud, width=12, bg="#111621").pack(side=tk.LEFT)
            tk.Button(hud, text="−", bg="#1e293b", fg="#f8fafc", relief=tk.FLAT, command=lambda: self._adjust_zoom(-0.2)).pack(side=tk.LEFT, padx=2)
            self.lbl_zoom = tk.Label(hud, text="Fit", bg="#111621", fg="#93c5fd", font=("Segoe UI", 9, "bold"), width=5)
            self.lbl_zoom.pack(side=tk.LEFT)
            tk.Button(hud, text="+", bg="#1e293b", fg="#f8fafc", relief=tk.FLAT, command=lambda: self._adjust_zoom(0.2)).pack(side=tk.LEFT, padx=2)
            tk.Button(hud, text="Fit", bg="#1e293b", fg="#60a5fa", relief=tk.FLAT, command=self._reset_zoom).pack(side=tk.LEFT, padx=(4, 0))
            hud.place(relx=0.5, rely=0.975, anchor="s")

            self.canvas.bind("<MouseWheel>", self._on_mousewheel)
            self.canvas.bind("<Configure>", self._on_canvas_configure)
            vbar.bind("<B1-Motion>", lambda _e: self.after_idle(self._update_active_page_from_scroll), add="+")
            vbar.bind("<ButtonRelease-1>", lambda _e: self.after_idle(self._update_active_page_from_scroll), add="+")

        def _on_canvas_configure(self, event: tk.Event) -> None:
            new_size = (int(event.width), int(event.height))
            if new_size == self._last_canvas_size:
                return
            self._last_canvas_size = new_size
            if self._resize_job is not None:
                self.after_cancel(self._resize_job)
            self._resize_job = self.after(90, self._render_active_preview)

        def _on_tab_changed(self, _event: tk.Event) -> None:
            idx = self.notebook.index(self.notebook.select())
            self.active_tab = "nup" if idx == 0 else "merge"
            self.preview_page_idx = 0
            if self.active_tab == "merge":
                self.lbl_preview_title.config(text="Merged PDF Preview")
                self.rb_prev_src.state(["disabled"])
                self.var_preview_mode.set("output")
                self._refresh_merge_preview()
            else:
                self.lbl_preview_title.config(text="N-Up Sheet Preview")
                self.rb_prev_src.state(["!disabled"])
                self._render_active_preview()

        def _on_preview_mode_change(self) -> None:
            self.preview_page_idx = 0
            self._render_active_preview()

        def _get_active_preview_target(self) -> Tuple[Optional[bytes], int, Optional[CropConfig]]:
            if self.active_tab == "merge":
                return self.merge_output_bytes, self.merge_total_pages, None

            if self.var_preview_mode.get() == "source" and self.nup_source_bytes and self.nup_summary:
                return self.nup_source_bytes, self.nup_summary.source_pages_total, self._current_config().crop

            if self.nup_output_bytes and self.nup_summary:
                return self.nup_output_bytes, self.nup_summary.output_sheets_count, None
            return None, 0, None

        def _ensure_open_doc(self, pdf_blob: bytes) -> fitz.Document:
            blob_id = id(pdf_blob)
            if self._active_fitz_doc is not None and self._active_doc_id == blob_id:
                return self._active_fitz_doc
            if self._active_fitz_doc is not None:
                try:
                    self._active_fitz_doc.close()
                except Exception:
                    pass
            self._active_fitz_doc = fitz.open(stream=pdf_blob, filetype="pdf")
            self._active_doc_id = blob_id
            return self._active_fitz_doc

        def _get_placeholder_photo(self, w: int, h: int) -> ImageTk.PhotoImage:
            key = (max(40, w), max(40, h))
            cached = self._placeholder_photos.get(key)
            if cached is not None:
                return cached
            img = Image.new("RGB", key, color=(238, 242, 246))
            draw = ImageDraw.Draw(img)
            draw.rectangle([0, 0, key[0] - 1, key[1] - 1], outline=(203, 213, 225), width=1)
            photo = ImageTk.PhotoImage(img)
            self._placeholder_photos[key] = photo
            return photo

        def _render_active_preview(self) -> None:
            self._resize_job = None
            if self._progressive_job is not None:
                self.after_cancel(self._progressive_job)
                self._progressive_job = None

            pdf_blob, total_count, _crop_overlay = self._get_active_preview_target()
            self.canvas.delete("all")
            self._window_photos.clear()
            self._placeholder_photos.clear()
            self._canvas_img_ids.clear()
            self._card_positions.clear()

            if not pdf_blob or total_count <= 0:
                self.var_page_jump.set("0")
                self.lbl_sheet.config(text="of 0")
                return

            self.preview_page_idx = max(0, min(total_count - 1, self.preview_page_idx))
            cw = max(200, self.canvas.winfo_width() - 36)
            ch = max(200, self.canvas.winfo_height() - 74)

            doc = self._ensure_open_doc(pdf_blob)
            gap = 16
            cur_y = 18
            max_card_w = 0

            for i in range(total_count):
                rect = doc[i].cropbox
                pw, ph = max(1.0, float(rect.width)), max(1.0, float(rect.height))
                fit_scale = min(cw / pw, ch / ph)
                effective_scale = fit_scale * self.zoom_factor
                card_w = max(40, int(pw * effective_scale))
                card_h = max(40, int(ph * effective_scale))
                max_card_w = max(max_card_w, card_w)

                placeholder = self._get_placeholder_photo(card_w, card_h)
                pad_x = max(18, (self.canvas.winfo_width() - card_w) // 2)
                img_id = self.canvas.create_image(pad_x, cur_y, anchor="nw", image=placeholder)
                self._canvas_img_ids[i] = img_id
                self._card_positions.append((pad_x, cur_y, card_w, card_h))
                cur_y += card_h + gap

            total_h = max(self.canvas.winfo_height(), cur_y + 56)
            total_w = max(self.canvas.winfo_width(), max_card_w + 36)
            self.canvas.configure(scrollregion=(0, 0, total_w, total_h))

            self.lbl_zoom.config(text="Fit" if abs(self.zoom_factor - 1.0) < 0.02 else f"{int(self.zoom_factor * 100)}%")
            self._scroll_to_card(self.preview_page_idx)
            self._sync_sliding_window()

        def _sync_sliding_window(self) -> None:
            """
            Strict +/- 2 sliding-window progressive renderer:
            Renders only [preview_page_idx - 2 .. preview_page_idx + 2] using the
            already-open fitz.Document and evicts distant pages back to placeholders.
            """
            pdf_blob, total_count, crop_overlay = self._get_active_preview_target()
            if not pdf_blob or total_count <= 0:
                return

            center = max(0, min(total_count - 1, self.preview_page_idx))
            self.var_page_jump.set(str(center + 1))
            self.lbl_sheet.config(text=f"of {total_count}")

            win_min = max(0, center - 2)
            win_max = min(total_count - 1, center + 2)

            # Evict pages outside [center - 2 .. center + 2]
            for idx in list(self._window_photos.keys()):
                if idx < win_min or idx > win_max:
                    del self._window_photos[idx]
                    if idx in self._canvas_img_ids and idx < len(self._card_positions):
                        _, _, cw, ch = self._card_positions[idx]
                        self.canvas.itemconfigure(self._canvas_img_ids[idx], image=self._get_placeholder_photo(cw, ch))

            candidates = [center + off for off in (0, 1, -1, 2, -2) if win_min <= center + off <= win_max]
            next_to_render = next((idx for idx in candidates if idx not in self._window_photos), None)
            if next_to_render is None:
                return

            doc = self._ensure_open_doc(pdf_blob)
            _, _, card_w, card_h = self._card_positions[next_to_render]
            png_bytes, _, _ = render_pdf_page_from_doc(
                doc,
                next_to_render,
                dpi=120,
                crop_box_preview=crop_overlay,
            )
            pil_img = Image.open(io.BytesIO(png_bytes)).resize((card_w, card_h), Image.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(pil_img)
            self._window_photos[next_to_render] = photo
            if next_to_render in self._canvas_img_ids:
                self.canvas.itemconfigure(self._canvas_img_ids[next_to_render], image=photo)

            self._progressive_job = self.after(12, self._sync_sliding_window)

        def _scroll_to_card(self, idx: int) -> None:
            if not self._card_positions:
                return
            idx = max(0, min(len(self._card_positions) - 1, idx))
            _, y, _, _ = self._card_positions[idx]
            sr = self.canvas.cget("scrollregion").split()
            if len(sr) == 4:
                total_h = max(1.0, float(sr[3]))
                self.canvas.yview_moveto(max(0.0, (y - 16) / total_h))

        def _update_active_page_from_scroll(self) -> None:
            if not self._card_positions:
                return
            view_top = self.canvas.canvasy(0)
            view_mid = view_top + self.canvas.winfo_height() * 0.42
            best_idx = self.preview_page_idx
            best_dist = float("inf")
            for idx, (_, y, _, h) in enumerate(self._card_positions):
                dist = abs((y + h * 0.5) - view_mid)
                if dist < best_dist:
                    best_dist = dist
                    best_idx = idx
            if best_idx != self.preview_page_idx:
                self.preview_page_idx = best_idx
                if self._progressive_job is not None:
                    self.after_cancel(self._progressive_job)
                    self._progressive_job = None
                self._sync_sliding_window()

        def _on_desktop_vscroll(self, *args: object) -> None:
            self.canvas.yview(*args)
            self._update_active_page_from_scroll()

        def _prev_page(self) -> None:
            if self.preview_page_idx > 0:
                self.preview_page_idx -= 1
                self._scroll_to_card(self.preview_page_idx)
                self._sync_sliding_window()

        def _next_page(self) -> None:
            _, total_count, _ = self._get_active_preview_target()
            if self.preview_page_idx < total_count - 1:
                self.preview_page_idx += 1
                self._scroll_to_card(self.preview_page_idx)
                self._sync_sliding_window()

        def _on_page_jump_submit(self, _event: tk.Event) -> None:
            _, total_count, _ = self._get_active_preview_target()
            if total_count <= 0:
                return
            try:
                target = int(self.var_page_jump.get().strip())
                self.preview_page_idx = max(0, min(total_count - 1, target - 1))
                self._scroll_to_card(self.preview_page_idx)
                self._sync_sliding_window()
            except ValueError:
                self.var_page_jump.set(str(self.preview_page_idx + 1))

        def _adjust_zoom(self, delta: float) -> None:
            self.zoom_factor = max(0.5, min(3.5, self.zoom_factor + delta))
            self._render_active_preview()

        def _reset_zoom(self) -> None:
            self.zoom_factor = 1.0
            self._render_active_preview()

        def _on_mousewheel(self, event: tk.Event) -> None:
            if event.state & 0x0004:
                self._adjust_zoom(0.15 if event.delta > 0 else -0.15)
            else:
                self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
                self._update_active_page_from_scroll()

        # ---- N-Up Tab Actions ----

        def _set_grid(self, cols: int, rows: int) -> None:
            self.var_cols.set(cols)
            self.var_rows.set(rows)
            self._schedule_refresh()

        def _browse_source(self) -> None:
            path = filedialog.askopenfilename(parent=self, filetypes=[("PDF Files", "*.pdf")])
            if not path:
                return
            self.var_src.set(path)
            p = Path(path)
            self.var_out.set(str(p.with_name(f"{p.stem}_nup.pdf")))
            self.nup_source_bytes = p.read_bytes()
            self.preview_page_idx = 0
            self._refresh_imposition()

        def _browse_output(self) -> None:
            path = filedialog.asksaveasfilename(parent=self, defaultextension=".pdf", filetypes=[("PDF Files", "*.pdf")])
            if path:
                self.var_out.set(path)

        def _schedule_refresh(self) -> None:
            if self._render_job is not None:
                self.after_cancel(self._render_job)
            self._render_job = self.after(160, self._refresh_imposition)

        def _current_config(self) -> NupConfig:
            return NupConfig(
                cols=self.var_cols.get(),
                rows=self.var_rows.get(),
                paper_size=self.var_paper.get(),
                orientation=self.var_orient.get(),
                margin_pt=self.var_margin.get(),
                gutter_pt=self.var_gutter.get(),
                keep_aspect_ratio=self.var_aspect.get(),
                cut_lines=self.var_cutlines.get(),
                page_range=self.var_pages.get(),
                crop=CropConfig(
                    auto_crop=self.var_autocrop.get(),
                    auto_padding_pt=36.0,
                    top_pt=self.var_ctop.get(),
                    bottom_pt=self.var_cbot.get(),
                    left_pt=self.var_cleft.get(),
                    right_pt=self.var_cright.get(),
                ),
                page_numbers=PageNumberConfig(
                    mode=self.var_pnum_mode.get(),
                    position=self.var_pnum_pos.get(),
                    font_size=self.var_pnum_size.get(),
                ),
            ).normalized()

        def _refresh_imposition(self) -> None:
            self._render_job = None
            if not self.nup_source_bytes:
                return
            try:
                cfg = self._current_config()
                self.nup_output_bytes, self.nup_summary = generate_nup_pdf(self.nup_source_bytes, cfg)
                self.var_status.set(
                    f"{self.nup_summary.selected_pages_count} pages → {self.nup_summary.output_sheets_count} sheets "
                    f"({self.nup_summary.cols}×{self.nup_summary.rows} {self.nup_summary.paper_size} {self.nup_summary.resolved_orientation})"
                )
                if self.active_tab == "nup":
                    self._render_active_preview()
            except Exception as err:
                self.var_status.set(f"Warning: {err}")

        def _save_generated_pdf(self) -> None:
            if not self.nup_output_bytes:
                messagebox.showinfo(APP_NAME, "Please select a Source PDF first.", parent=self)
                return
            out_path = self.var_out.get().strip() or filedialog.asksaveasfilename(parent=self, defaultextension=".pdf")
            if not out_path:
                return
            Path(out_path).write_bytes(self.nup_output_bytes)
            self.var_status.set(f"Saved: {out_path}")

        def _batch_folder(self) -> None:
            folder = filedialog.askdirectory(parent=self, title="Select Folder Containing PDFs")
            if not folder:
                return
            src_dir = Path(folder)
            out_dir = src_dir / "nup_output"
            out_dir.mkdir(exist_ok=True)
            cfg = self._current_config()
            count = 0
            for pdf_file in sorted(src_dir.glob("*.pdf")):
                out_bytes, _ = generate_nup_pdf(pdf_file.read_bytes(), cfg)
                (out_dir / f"{pdf_file.stem}_{cfg.cols}x{cfg.rows}_nup.pdf").write_bytes(out_bytes)
                count += 1
            self.var_status.set(f"Batch complete: {count} PDFs exported to {out_dir}")

        # ---- Merge Tab Actions (with Live Preview) ----

        def _merge_add(self) -> None:
            paths = filedialog.askopenfilenames(parent=self, filetypes=[("PDF Files", "*.pdf")])
            if not paths:
                return
            for p in paths:
                path_obj = Path(p)
                self.merge_files.append((path_obj.name, path_obj.read_bytes()))
                self.merge_listbox.insert(tk.END, f"{path_obj.name}  ({path_obj.stat().st_size / 1024:.1f} KB)")
            self._refresh_merge_preview()

        def _merge_move(self, direction: int) -> None:
            sel = list(self.merge_listbox.curselection())
            if not sel:
                return
            for idx in (sel if direction < 0 else reversed(sel)):
                target = idx + direction
                if 0 <= target < len(self.merge_files):
                    self.merge_files[idx], self.merge_files[target] = self.merge_files[target], self.merge_files[idx]
                    label = self.merge_listbox.get(idx)
                    self.merge_listbox.delete(idx)
                    self.merge_listbox.insert(target, label)
                    self.merge_listbox.selection_set(target)
            self._refresh_merge_preview()

        def _merge_remove(self) -> None:
            for idx in reversed(self.merge_listbox.curselection()):
                self.merge_listbox.delete(idx)
                del self.merge_files[idx]
            self._refresh_merge_preview()

        def _merge_clear(self) -> None:
            self.merge_listbox.delete(0, tk.END)
            self.merge_files.clear()
            self._refresh_merge_preview()

        def _refresh_merge_preview(self) -> None:
            if not self.merge_files:
                self.merge_output_bytes = None
                self.merge_total_pages = 0
                self.var_merge_status.set("Add PDFs to preview & merge")
                if self.active_tab == "merge":
                    self._render_active_preview()
                return

            pnum_cfg = PageNumberConfig(
                mode=self.var_merge_pnum.get(),
                position=self.var_merge_ppos.get(),
                font_size=7.0,
            )
            self.merge_output_bytes = merge_pdf_blobs(
                self.merge_files,
                add_bookmarks=self.var_merge_toc.get(),
                page_numbers=pnum_cfg,
            )
            self.merge_total_pages = len(inspect_pdf_pages(self.merge_output_bytes))

            kb = len(self.merge_output_bytes) / 1024.0
            self.var_merge_status.set(f"{len(self.merge_files)} files → {self.merge_total_pages} pages ({kb:.1f} KB)")
            if self.active_tab == "merge":
                self._render_active_preview()

        def _merge_execute(self) -> None:
            if not self.merge_output_bytes:
                messagebox.showinfo(APP_NAME, "Please add one or more PDFs first.", parent=self)
                return
            out_path = filedialog.asksaveasfilename(parent=self, defaultextension=".pdf", initialfile="merged.pdf")
            if not out_path:
                return
            Path(out_path).write_bytes(self.merge_output_bytes)
            self.var_merge_status.set(f"Saved: {out_path}")

    app = SheetCraftDesktopApp()
    app.mainloop()


# ==============================================================================
# 8. SELF-TEST SUITE & ENTRYPOINT ROUTING
# ==============================================================================

def run_self_tests() -> None:
    """Verify page ranges, grid geometry, auto-orientation, page numbers, and N-Up/Merge engines."""
    assert parse_page_ranges("1, 3-5, 8-", 10) == [0, 2, 3, 4, 7, 8, 9]
    assert parse_page_ranges("even", 6) == [1, 3, 5]
    assert parse_page_ranges("odd", 5) == [0, 2, 4]

    demo = fitz.open()
    for i in range(4):
        p = demo.new_page(width=612, height=792)
        p.insert_text((100, 120), f"Synthetic Page {i + 1}", fontsize=24)
    pdf_blob = demo.tobytes()
    demo.close()

    nup_blob, summary = generate_nup_pdf(
        pdf_blob,
        NupConfig(
            cols=2,
            rows=1,
            paper_size="A4",
            orientation="auto",
            cut_lines=True,
            page_numbers=PageNumberConfig(mode="Sheet X of Y", position="Bottom Center", font_size=7.0),
        ),
    )
    assert summary.output_sheets_count == 2
    assert summary.resolved_orientation == "landscape"
    assert len(nup_blob) > 200

    # Verify printer-safe inset (>= 16pt from physical edge) & text presence in output stream
    check_doc = fitz.open(stream=nup_blob, filetype="pdf")
    try:
        words = check_doc[0].get_text("words")
        sheet_word = [w for w in words if w[4] == "Sheet"]
        assert sheet_word, "Expected 'Sheet 1 of 2' stamp in imposed output"
        # Bottom edge of sheet is check_doc[0].rect.height; y1 must be at least 16pt above bottom
        assert check_doc[0].rect.height - sheet_word[0][3] >= 15.5
    finally:
        check_doc.close()

    merged = merge_pdf_blobs(
        [("a.pdf", pdf_blob), ("b.pdf", pdf_blob)],
        page_numbers=PageNumberConfig(mode="Sheet X of Y", position="Bottom Right", font_size=7.0),
    )
    m_sizes = inspect_pdf_pages(merged)
    assert len(m_sizes) == 8

    batch = render_pdf_batch_b64(nup_blob, dpi=96)
    assert len(batch) == 2 and len(str(batch[0]["b64"])) > 100
    print("All SheetCraft PDF self-tests passed!")


def _is_running_in_streamlit() -> bool:
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        return get_script_run_ctx() is not None
    except Exception:
        return False


if __name__ == "__main__":
    if _is_running_in_streamlit():
        run_streamlit_app()
    else:
        parser = argparse.ArgumentParser(description=APP_NAME)
        parser.add_argument("--test", action="store_true", help="Run built-in unit & engine tests")
        parser.add_argument("--desktop", action="store_true", help="Launch native Tkinter desktop GUI")
        args = parser.parse_args()

        if args.test:
            run_self_tests()
        else:
            run_desktop_app()