#!/usr/bin/env python3
"""Generate KM-202MD label PDF from CSV/XLSX (columns → vertical lines)."""

from __future__ import annotations

import argparse
import csv
import re
import sys
from pathlib import Path

import yaml
from reportlab.graphics.barcode import code128
from reportlab.lib.units import mm
from reportlab.lib.utils import simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

BARCODE_RE = re.compile(r"^(?:BARCODE|条码)[:：]\s*(.+)$", re.IGNORECASE)
KV_RE = re.compile(r"^(.+?)[:：]\s*(.*)$")
TRUTHY = {"1", "true", "yes", "y", "是", "加粗", "bold"}
ALIGN_MAP = {
    "left": "left",
    "center": "center",
    "right": "right",
    "l": "left",
    "c": "center",
    "r": "right",
    "左": "left",
    "居中": "center",
    "中": "center",
    "右": "right",
}


def load_settings(path: Path) -> dict:
    with path.open(encoding="utf-8") as handle:
        return yaml.safe_load(handle)


def cell_str(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def parse_bool(value: str) -> bool:
    return cell_str(value).lower() in TRUTHY


def parse_align(value: str, default: str = "left") -> str:
    return ALIGN_MAP.get(cell_str(value).lower(), default)


def parse_font_size(value: str, default: float) -> float:
    text = cell_str(value)
    if not text:
        return default
    try:
        return float(text)
    except ValueError:
        return default


def is_size_row(values: list[str]) -> bool:
    items = [cell_str(v) for v in values if cell_str(v)]
    if not items:
        return False
    for item in items:
        try:
            float(item)
        except ValueError:
            return False
    return True


def is_align_row(values: list[str]) -> bool:
    items = [cell_str(v) for v in values if cell_str(v)]
    return bool(items) and all(cell_str(v).lower() in ALIGN_MAP for v in items)


def is_bold_row(values: list[str]) -> bool:
    items = [cell_str(v) for v in values if cell_str(v)]
    if not items:
        return False
    allowed = TRUTHY | {"0", "false", "no", "n", "否", "不加粗"}
    return all(cell_str(v).lower() in allowed for v in items)


def read_sheet_rows(path: Path) -> list[list[str]]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as handle:
            return [row for row in csv.reader(handle)]
    if suffix in {".xlsx", ".xlsm"}:
        from openpyxl import load_workbook

        workbook = load_workbook(path, read_only=True, data_only=True)
        sheet = workbook.active
        rows = [[cell_str(v) for v in row] for row in sheet.iter_rows(values_only=True)]
        workbook.close()
        return rows
    raise ValueError(f"Unsupported data file: {path}")


def normalize_rows(raw_rows: list[list[str]]) -> tuple[list[str], list[str], list[str], list[str]]:
    rows = [[cell_str(c) for c in row] for row in raw_rows if any(cell_str(c) for c in row)]
    if not rows:
        raise ValueError("Data file is empty")
    if rows and rows[0] and rows[0][0] in {"说明", "备注"}:
        rows = rows[1:]
    if not rows:
        raise ValueError("No data rows found")

    labeled = rows[0][0] in {"内容", "content", "Content"}
    content_row = rows[0][1:] if labeled else rows[0]
    pending = rows[1:]

    size_row: list[str] = []
    bold_row: list[str] = []
    align_row: list[str] = []

    while pending:
        row = pending[0]
        label = row[0] if row else ""
        values = row[1:] if label in {"字号", "size", "Size", "加粗", "bold", "Bold", "对齐", "align", "Align"} else row

        if label in {"字号", "size", "Size"}:
            size_row = values
            pending.pop(0)
            continue
        if label in {"加粗", "bold", "Bold"}:
            bold_row = values
            pending.pop(0)
            continue
        if label in {"对齐", "align", "Align"}:
            align_row = values
            pending.pop(0)
            continue
        if not labeled:
            if not size_row and is_size_row(row):
                size_row = row
                pending.pop(0)
                continue
            if not bold_row and is_bold_row(row):
                bold_row = row
                pending.pop(0)
                continue
            if not align_row and is_align_row(row):
                align_row = row
                pending.pop(0)
                continue
        break

    max_cols = len(content_row)
    size_row += [""] * (max_cols - len(size_row))
    bold_row += [""] * (max_cols - len(bold_row))
    align_row += [""] * (max_cols - len(align_row))
    return content_row, size_row[:max_cols], bold_row[:max_cols], align_row[:max_cols]


def columns_to_items(
    content_row: list[str],
    size_row: list[str],
    bold_row: list[str],
    align_row: list[str],
    default_size: float,
) -> tuple[list[dict], dict | None]:
    items: list[dict] = []
    barcode_cfg: dict | None = None

    for index, raw in enumerate(content_row):
        text = cell_str(raw)
        if not text:
            continue

        match = BARCODE_RE.match(text)
        if match:
            barcode_cfg = {
                "enabled": True,
                "text": match.group(1).strip(),
                "align": parse_align(align_row[index] if index < len(align_row) else "", "center"),
            }
            continue

        kv_match = KV_RE.match(text)
        item = {
            "text": text,
            "font_size": parse_font_size(size_row[index] if index < len(size_row) else "", default_size),
            "bold": parse_bool(bold_row[index] if index < len(bold_row) else ""),
            "align": parse_align(align_row[index] if index < len(align_row) else "", "left"),
            "kind": "text",
        }
        if kv_match and item["align"] != "center":
            item["kind"] = "kv"
            item["label"] = kv_match.group(1).strip() + "："
            item["value"] = kv_match.group(2).strip()
        items.append(item)

    return items, barcode_cfg


def parse_data_file(path: Path, default_size: float) -> tuple[list[dict], dict | None]:
    raw_rows = read_sheet_rows(path)
    content_row, size_row, bold_row, align_row = normalize_rows(raw_rows)
    return columns_to_items(content_row, size_row, bold_row, align_row, default_size)


def register_fonts(style: dict) -> tuple[str, str]:
    regular_path = Path(style["font_regular"])
    bold_path = Path(style["font_bold"])
    if not regular_path.exists():
        raise FileNotFoundError(f"Font not found: {regular_path}")
    if not bold_path.exists():
        bold_path = regular_path
    pdfmetrics.registerFont(TTFont("LabelRegular", str(regular_path)))
    pdfmetrics.registerFont(TTFont("LabelBold", str(bold_path)))
    return "LabelRegular", "LabelBold"


def text_width(text: str, font_name: str, font_size: float) -> float:
    return pdfmetrics.stringWidth(text, font_name, font_size)


def fit_font_size(
    text: str,
    font_name: str,
    font_size: float,
    max_width: float,
    min_size: float,
) -> float:
    size = font_size
    while size > min_size and text_width(text, font_name, size) > max_width:
        size -= 0.5
    return size


def line_block_height(text: str, font_name: str, font_size: float, max_width: float) -> float:
    lines = simpleSplit(text, font_name, font_size, max_width)
    return len(lines) * font_size * 1.25 if lines else 0.0


def draw_single_line(
    c: canvas.Canvas,
    text: str,
    x: float,
    y: float,
    font_name: str,
    font_size: float,
) -> None:
    c.setFont(font_name, font_size)
    c.drawString(x, y, text)


def draw_wrapped(
    c: canvas.Canvas,
    text: str,
    x_left: float,
    x_right: float,
    y: float,
    font_name: str,
    font_size: float,
    align: str,
) -> float:
    c.setFont(font_name, font_size)
    width = x_right - x_left
    lines = simpleSplit(text, font_name, font_size, width)
    if not lines:
        return 0.0
    line_height = font_size * 1.25
    for index, line in enumerate(lines):
        line_y = y - index * line_height
        line_w = text_width(line, font_name, font_size)
        if align == "center":
            line_x = x_left + (width - line_w) / 2
        elif align == "right":
            line_x = x_right - line_w
        else:
            line_x = x_left
        c.drawString(line_x, line_y, line)
    return len(lines) * line_height


def measure_kv_label_width(items: list[dict], regular_font: str, bold_font: str, min_size: float) -> float:
    width = 0.0
    for item in items:
        if item.get("kind") != "kv":
            continue
        font_name = bold_font if item["bold"] else regular_font
        size = fit_font_size(item["label"], font_name, item["font_size"], 9999, min_size)
        width = max(width, text_width(item["label"], font_name, size))
    return width


def measure_item_height(
    item: dict,
    regular_font: str,
    bold_font: str,
    content_width: float,
    label_col_width: float,
    kv_gap: float,
    min_size: float,
) -> float:
    font_name = bold_font if item["bold"] else regular_font
    size = item["font_size"]

    if item.get("kind") == "kv":
        value_width = content_width - label_col_width - kv_gap
        size = fit_font_size(item["value"], font_name, size, value_width, min_size)
        label_size = fit_font_size(item["label"], font_name, size, label_col_width, min_size)
        return max(
            line_block_height(item["label"], font_name, label_size, label_col_width),
            line_block_height(item["value"], font_name, size, value_width),
        )

    size = fit_font_size(item["text"], font_name, size, content_width, min_size)
    return line_block_height(item["text"], font_name, size, content_width)


def measure_content(
    items: list[dict],
    barcode_cfg: dict | None,
    barcode_defaults: dict,
    regular_font: str,
    bold_font: str,
    line_spacing: float,
    content_width: float,
    label_col_width: float,
    kv_gap: float,
    min_size: float,
) -> float:
    total = 0.0
    for item in items:
        total += max(
            line_spacing,
            measure_item_height(
                item, regular_font, bold_font, content_width, label_col_width, kv_gap, min_size
            ),
        )
    if barcode_cfg and barcode_cfg.get("enabled") and barcode_cfg.get("text"):
        text_extra = 3 * mm if barcode_defaults.get("show_text", True) else 0
        total += 1.5 * mm + float(barcode_defaults.get("height_mm", 11)) * mm + text_extra + 1.5 * mm
    return total


def draw_kv_row(
    c: canvas.Canvas,
    item: dict,
    x_left: float,
    x_right: float,
    y: float,
    label_col_width: float,
    kv_gap: float,
    regular_font: str,
    bold_font: str,
    min_size: float,
) -> float:
    font_name = bold_font if item["bold"] else regular_font
    value_x = x_left + label_col_width + kv_gap
    value_width = x_right - value_x

    label_size = fit_font_size(item["label"], font_name, item["font_size"], label_col_width, min_size)
    value_size = fit_font_size(item["value"], font_name, item["font_size"], value_width, min_size)

    label_h = draw_wrapped(c, item["label"], x_left, x_left + label_col_width, y, font_name, label_size, "left")
    value_h = draw_wrapped(c, item["value"], value_x, x_right, y, font_name, value_size, "left")
    return max(label_h, value_h)


def build_scaled_barcode(text: str, height_mm: float, max_width: float):
    """Pick the thickest bar width that still fits, so the barcode spans the label."""
    bar_h = height_mm * mm
    best = None
    lo, hi = 0.12, 0.85
    while hi - lo > 0.008:
        mid = (lo + hi) / 2
        candidate = code128.Code128(text, barHeight=bar_h, barWidth=mid, humanReadable=False)
        if candidate.width <= max_width:
            best = candidate
            lo = mid
        else:
            hi = mid

    if best is not None:
        return best

    fallback = code128.Code128(text, barHeight=bar_h, barWidth=0.12, humanReadable=False)
    if fallback.width <= max_width:
        return fallback

    scale = max_width / fallback.width
    fallback.width *= scale
    fallback.height *= scale
    return fallback


def draw_barcode(
    c: canvas.Canvas,
    text: str,
    x_left: float,
    x_right: float,
    y: float,
    height_mm: float,
    align: str,
    max_width: float,
    show_text: bool = True,
    text_font_size: float = 7,
    regular_font: str = "LabelRegular",
) -> float:
    content_width = x_right - x_left
    limit = min(max_width, content_width)
    barcode = build_scaled_barcode(text, height_mm, limit)
    bar_h = barcode.height
    if align == "center":
        barcode_x = x_left + (content_width - barcode.width) / 2
    elif align == "right":
        barcode_x = x_right - barcode.width
    else:
        barcode_x = x_left
    barcode.drawOn(c, barcode_x, y - bar_h)

    used = bar_h + 1.5 * mm
    if show_text:
        c.setFont(regular_font, text_font_size)
        text_w = text_width(text, regular_font, text_font_size)
        text_x = x_left + (content_width - text_w) / 2
        text_y = y - bar_h - 2 * mm - text_font_size
        c.drawString(text_x, text_y, text)
        used += text_font_size + 2 * mm
    return used


def pick_font(text: str, tspl_cfg: dict, font_size: float) -> tuple[str, int, int]:
    return tspl_font(tspl_cfg)


def tspl_font(tspl_cfg: dict, text: str = "", available_dots: int = 0) -> tuple[str, int, int]:
    """Single font for all TSPL text: TSS24.BF2 at 1×1."""
    font = tspl_cfg.get("font_cn", "TSS24.BF2")
    xmul, ymul = 1, 1
    if available_dots > 0 and text:
        needed = len(text) * 24 * xmul
        while needed > available_dots and xmul > 1:
            xmul -= 1
            needed = len(text) * 24 * xmul
    return font, xmul, ymul


def pick_font_rotated(
    text: str,
    tspl_cfg: dict,
    font_size: float,
    bold: bool = False,
    available_dots: int = 0,
) -> tuple[str, int, int]:
    del font_size, bold  # bold/size apply to PDF preview only
    return tspl_font(tspl_cfg, text, available_dots)


def tspl_header(width_mm: float, height_mm: float, tspl_cfg: dict) -> list[bytes]:
    speed = tspl_cfg.get("print_speed", 3)
    density = tspl_cfg.get("print_density", 8)
    direction = int(tspl_cfg.get("direction", 1))
    return [
        f"SIZE {width_mm:g} mm, {height_mm:g} mm\r\n".encode("ascii"),
        b"GAP 2 mm, 0 mm\r\n",
        f"SPEED {speed}\r\n".encode("ascii"),
        f"DENSITY {density}\r\n".encode("ascii"),
        f"DIRECTION {direction}\r\n".encode("ascii"),
        b"REFERENCE 0,0\r\n",
        b"CLS\r\n",
    ]


def tspl_text_command(x: int, y: int, text: str, font: str, rotation: int, xmul: int, ymul: int) -> bytes:
    prefix = f'TEXT {x},{y},"{font}",{rotation},{xmul},{ymul},'.encode("ascii")
    payload = text.encode("gb18030", errors="replace")
    return prefix + b'"' + payload + b'"\r\n'


def estimate_code128_width_dots(content: str, narrow: int, wide: int) -> int:
    """Approximate CODE128 horizontal width in dots (conservative)."""
    modules = 11 * (len(content) + 2) + 13
    return modules * narrow


def fit_barcode_width(
    content: str,
    available_dots: int,
    height: int,
    narrow: int,
    wide: int,
) -> tuple[int, int, int]:
    """Pick narrow/wide so the barcode uses as much label width as possible."""
    best = (height, narrow, wide)
    best_width = 0
    for n, w in ((2, 5), (2, 4), (3, 6), (2, 3)):
        est = estimate_code128_width_dots(content, n, w)
        if est <= available_dots and est > best_width:
            best = (height, n, w)
            best_width = est
    return best


def tspl_barcode_command(
    x: int,
    y: int,
    content: str,
    height: int,
    human_readable: int,
    narrow: int,
    wide: int,
    rotation: int = 0,
) -> bytes:
    safe = content.replace('"', "")
    cmd = f'BARCODE {x},{y},"128",{height},{human_readable},{rotation},{narrow},{wide},"{safe}"\r\n'
    return cmd.encode("ascii")


def mm_to_dots(mm_val: float, dpi: int) -> int:
    return int(mm_val / 25.4 * dpi)


def plan_rotated_label(
    settings: dict,
    items: list[dict],
) -> list[tuple[float, dict]]:
    """Stack rows along 50mm axis; first row near top (large ly / tx)."""
    label = settings["label"]
    style = settings["style"]
    tspl_cfg = settings.get("tspl", {})

    page_w = label["feed_width_mm"]
    margin = label.get("margin_mm", 3.5)
    line_spacing = style.get("line_spacing_mm", 3.8)
    top_mm = float(tspl_cfg.get("landscape_stack_top_mm", page_w - margin - 1.5))

    y_mm = top_mm
    rows: list[tuple[float, dict]] = []
    for item in items:
        rows.append((y_mm, item))
        y_mm -= line_spacing

    return rows


def kv_label_col_dots(items: list[dict], dpi: int, kv_gap_mm: float, xmul: int = 1) -> int:
    """Width of label column for rot=90 text (extends along Y)."""
    max_len = 0
    for item in items:
        if item.get("kind") == "kv":
            max_len = max(max_len, len(item["label"]))
    if not max_len:
        return 0
    return max_len * 24 * xmul + mm_to_dots(kv_gap_mm, dpi)


def append_barcode_rot90(
    chunks: list[bytes],
    bc_text: str,
    bc_x: int,
    bc_y: int,
    available_len: int,
    tspl_cfg: dict,
    bc_h: int,
    bc_narrow: int,
    bc_wide: int,
    show_text: bool,
    line_spacing_dots: int,
) -> None:
    """Barcode row (rot=90); human-readable digits on the next row below, centered under bars."""
    bc_h, bc_narrow, bc_wide = fit_barcode_width(bc_text, available_len, bc_h, bc_narrow, bc_wide)
    bc_len = estimate_code128_width_dots(bc_text, bc_narrow, bc_wide)
    chunks.append(
        tspl_barcode_command(bc_x, bc_y, bc_text, bc_h, 0, bc_narrow, bc_wide, 90)
    )
    if show_text:
        font, xmul, ymul = tspl_font(tspl_cfg, bc_text, available_len)
        row_gap = int(tspl_cfg.get("barcode_text_row_gap_dots", line_spacing_dots + 10))
        text_tx = bc_x - row_gap
        char_w = 24 * xmul
        text_w = len(bc_text) * char_w
        text_ty = bc_y + max(0, (bc_len - text_w) // 2)
        chunks.append(tspl_text_command(text_tx, text_ty, bc_text, font, 90, xmul, ymul))


def append_barcode(
    chunks: list[bytes],
    bc_text: str,
    width_dots: int,
    height_dots: int,
    tspl_cfg: dict,
    bc_h: int,
    bc_narrow: int,
    bc_wide: int,
    bc_human: int,
    show_text: bool,
) -> None:
    bc_bottom = int(tspl_cfg.get("barcode_bottom_margin", 20))
    bc_side = int(tspl_cfg.get("barcode_side_margin", 10))
    text_gap = int(tspl_cfg.get("barcode_text_gap", 10))
    text_reserve = 28 if show_text and not bc_human else 0

    available = width_dots - 2 * bc_side
    bc_h, bc_narrow, bc_wide = fit_barcode_width(bc_text, available, bc_h, bc_narrow, bc_wide)
    bc_width = estimate_code128_width_dots(bc_text, bc_narrow, bc_wide)
    bc_x = bc_side + max(0, (available - bc_width) // 2)
    bc_y = height_dots - bc_h - bc_bottom - text_reserve

    chunks.append(
        tspl_barcode_command(bc_x, bc_y, bc_text, bc_h, 0, bc_narrow, bc_wide, 0)
    )
    if show_text and not bc_human:
        font, xmul, ymul = tspl_font(tspl_cfg, bc_text)
        text_x = bc_x + max(0, (bc_width - len(bc_text) * 24) // 2)
        chunks.append(tspl_text_command(text_x, bc_y + bc_h + text_gap, bc_text, font, 0, xmul, ymul))


def generate_tspl(
    settings_path: Path,
    data_path: Path,
    output_path: Path | None = None,
) -> Path:
    settings = load_settings(settings_path)
    label = settings["label"]
    style = settings["style"]
    tspl_cfg = settings.get("tspl", {})
    output_cfg = settings.get("output", {})

    default_size = float(style.get("default_font_size", 9))
    items, barcode_cfg = parse_data_file(data_path, default_size)

    if output_path is None:
        output_path = settings_path.parent / output_cfg.get("tspl", "output/label.tspl")
    output_path = output_path.resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    width_mm = label["feed_width_mm"]
    height_mm = label["feed_height_mm"]
    dpi = int(tspl_cfg.get("dpi", 203))
    width_dots = int(width_mm / 25.4 * dpi)
    height_dots = int(height_mm / 25.4 * dpi)
    orientation = tspl_cfg.get("orientation", "landscape")

    margin = int(tspl_cfg.get("x_margin", 20))
    bc_h = int(tspl_cfg.get("barcode_height_dots", 90))
    bc_human = int(tspl_cfg.get("barcode_human_readable", 0))
    bc_narrow = int(tspl_cfg.get("barcode_narrow", 2))
    bc_wide = int(tspl_cfg.get("barcode_wide", 4))
    show_bc_text = bool(settings.get("barcode", {}).get("show_text", True))

    chunks = tspl_header(width_mm, height_mm, tspl_cfg)

    if orientation == "landscape":
        # tx=ly: title at top; rot=90 along 80mm; barcode rot=90 below last row
        lx_mm = label.get("margin_mm", 3.5)
        line_spacing_mm = float(style.get("line_spacing_mm", 4.5))
        kv_gap_mm = float(style.get("kv_label_gap_mm", 1.5))
        rows = plan_rotated_label(settings, items)

        bc_h = int(tspl_cfg.get("barcode_height_dots", 70))
        ty_base = mm_to_dots(lx_mm, dpi)
        label_col = kv_label_col_dots(items, dpi, kv_gap_mm)
        value_ty = ty_base + label_col
        span = mm_to_dots(height_mm - 2 * lx_mm, dpi)
        char_step = 24
        line_spacing_dots = mm_to_dots(line_spacing_mm, dpi)
        value_span = height_dots - value_ty - ty_base

        for ly_mm, item in rows:
            tx = mm_to_dots(ly_mm, dpi)
            if item.get("kind") == "kv":
                label_font, lx, ly = pick_font_rotated(
                    item["label"], tspl_cfg, item["font_size"], item["bold"]
                )
                value_font, vx, vy = pick_font_rotated(
                    item["value"],
                    tspl_cfg,
                    item["font_size"],
                    item["bold"],
                    available_dots=value_span,
                )
                chunks.append(
                    tspl_text_command(tx, ty_base, item["label"], label_font, 90, lx, ly)
                )
                chunks.append(
                    tspl_text_command(tx, value_ty, item["value"], value_font, 90, vx, vy)
                )
            else:
                text = item["text"]
                font, xmul, ymul = pick_font_rotated(
                    text, tspl_cfg, item["font_size"], item["bold"], available_dots=span
                )
                ty = ty_base
                if item.get("align") == "center":
                    est = len(text) * char_step * xmul
                    ty = ty_base + max(0, (span - est) // 2)
                chunks.append(tspl_text_command(tx, ty, text, font, 90, xmul, ymul))

        if barcode_cfg and barcode_cfg.get("enabled") and barcode_cfg.get("text"):
            last_ly = rows[-1][0]
            gap_above_mm = float(
                tspl_cfg.get("barcode_above_gap_mm", 2 * line_spacing_mm)
            )
            bc_stack_mm = max(lx_mm + line_spacing_mm, last_ly - gap_above_mm)
            bc_x = mm_to_dots(bc_stack_mm, dpi)
            available_len = span
            append_barcode_rot90(
                chunks,
                barcode_cfg["text"],
                bc_x,
                ty_base,
                available_len,
                tspl_cfg,
                bc_h,
                bc_narrow,
                bc_wide,
                show_bc_text,
                line_spacing_dots,
            )
    else:
        y = int(tspl_cfg.get("y_start", 20))
        line_spacing = int(tspl_cfg.get("line_spacing_dots", 36))

        for item in items:
            if item.get("kind") == "kv":
                text = f"{item['label']}{item['value']}"
            else:
                text = item["text"]
            font, xmul, ymul = pick_font(text, tspl_cfg, item["font_size"])
            x = margin
            if item["align"] == "center":
                est_w = len(text) * 12 * xmul
                x = max(margin, (width_dots - est_w) // 2)
            chunks.append(tspl_text_command(x, y, text, font, 0, xmul, ymul))
            y += line_spacing

        if barcode_cfg and barcode_cfg.get("enabled") and barcode_cfg.get("text"):
            append_barcode(
                chunks,
                barcode_cfg["text"],
                width_dots,
                height_dots,
                tspl_cfg,
                bc_h,
                bc_narrow,
                bc_wide,
                bc_human,
                show_bc_text,
            )

    chunks.append(b"PRINT 1\r\n")
    output_path.write_bytes(b"".join(chunks))
    return output_path


def generate(
    settings_path: Path,
    data_path: Path,
    output_path: Path | None = None,
) -> Path:
    settings = load_settings(settings_path)
    label = settings["label"]
    style = settings["style"]
    barcode_defaults = settings.get("barcode", {})
    output_cfg = settings.get("output", {})

    default_size = float(style.get("default_font_size", 9))
    min_size = float(style.get("min_font_size", 7))
    items, barcode_cfg = parse_data_file(data_path, default_size)

    page_w = label["feed_width_mm"] * mm
    page_h = label["feed_height_mm"] * mm
    margin = label.get("margin_mm", 3.5) * mm
    line_spacing = style.get("line_spacing_mm", 3.8) * mm
    kv_gap = style.get("kv_label_gap_mm", 1.5) * mm

    regular_font, bold_font = register_fonts(style)

    if output_path is None:
        output_path = settings_path.parent / output_cfg.get("pdf", "output/label.pdf")
    output_path = output_path.resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    c = canvas.Canvas(str(output_path), pagesize=(page_w, page_h))
    c.setTitle("KM-202MD Label")
    c.setAuthor("KM-202MD Label Generator")

    c.saveState()
    c.translate(page_w, 0)
    c.rotate(90)

    content_width = page_h - 2 * margin
    content_height = page_w - 2 * margin
    x_left = margin
    x_right = page_h - margin

    label_col_width = measure_kv_label_width(items, regular_font, bold_font, min_size)
    if label_col_width:
        label_col_width += 1 * mm

    block_height = measure_content(
        items,
        barcode_cfg,
        barcode_defaults,
        regular_font,
        bold_font,
        line_spacing,
        content_width,
        label_col_width,
        kv_gap,
        min_size,
    )
    y = margin + (content_height + block_height) / 2

    for item in items:
        if item.get("kind") == "kv":
            used = draw_kv_row(
                c,
                item,
                x_left,
                x_right,
                y,
                label_col_width,
                kv_gap,
                regular_font,
                bold_font,
                min_size,
            )
        else:
            font_name = bold_font if item["bold"] else regular_font
            size = fit_font_size(item["text"], font_name, item["font_size"], content_width, min_size)
            used = draw_wrapped(
                c, item["text"], x_left, x_right, y, font_name, size, item["align"]
            )
        y -= max(line_spacing, used, item["font_size"] * 1.2)

    if barcode_cfg and barcode_cfg.get("enabled") and barcode_cfg.get("text"):
        y -= 1.5 * mm
        max_bar_width = content_width * float(barcode_defaults.get("max_width_ratio", 0.98))
        draw_barcode(
            c,
            barcode_cfg["text"],
            x_left,
            x_right,
            y,
            float(barcode_defaults.get("height_mm", 11)),
            barcode_cfg.get("align", barcode_defaults.get("align", "center")),
            max_bar_width,
            show_text=bool(barcode_defaults.get("show_text", True)),
            text_font_size=float(barcode_defaults.get("text_font_size", 7)),
            regular_font=regular_font,
        )

    c.restoreState()
    c.showPage()
    c.save()
    return output_path


def find_default_data(base: Path) -> Path:
    for name in ("label.xlsx", "label.csv"):
        candidate = base / name
        if candidate.exists():
            return candidate
    raise FileNotFoundError("No label.xlsx or label.csv found")


def create_template_xlsx(path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "标签内容"

    ws.append(
        [
            "内容",
            "物料标签",
            "客户：示例客户有限公司",
            "品牌：示例品牌",
            "物料名称：示例物料",
            "规格型号：EXAMPLE-MODEL-001",
            "物料编码：0.00.00.00000",
            "数量：100",
            "送货日期：2026/1/1",
            "BARCODE:0.00.00.00000",
        ]
    )
    ws.append(["字号", "13", "9", "9", "9", "9", "9", "9", "9", ""])
    ws.append(["加粗", "是", "否", "否", "否", "否", "否", "否", "否", ""])
    ws.append(["对齐", "居中", "左", "左", "左", "左", "左", "左", "左", ""])
    note = wb.create_sheet("使用说明")
    note["A1"] = "A列=行类型，B列起每列=标签一行，增删列自动调整"
    note["A2"] = "字段建议写 名称：值，程序会自动对齐冒号"
    note["A3"] = "条码列填 BARCODE:编码，打印时走 TSPL 原生条码（可扫描）"
    note["A4"] = "改完后: python3 generate_label.py && ./print_label.sh"

    label_fill = PatternFill("solid", fgColor="E2EFDA")
    for row in ws["A1:A4"]:
        row[0].font = Font(bold=True)
        row[0].fill = label_fill

    ws.column_dimensions["A"].width = 8
    for col in "BCDEFGHIJ":
        ws.column_dimensions[col].width = 24

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def create_template_csv(path: Path) -> None:
    rows = [
        [
            "内容",
            "物料标签",
            "客户：示例客户有限公司",
            "品牌：示例品牌",
            "物料名称：示例物料",
            "规格型号：EXAMPLE-MODEL-001",
            "物料编码：0.00.00.00000",
            "数量：100",
            "送货日期：2026/1/1",
            "BARCODE:0.00.00.00000",
        ],
        ["字号", "13", "9", "9", "9", "9", "9", "9", "9", ""],
        ["加粗", "是", "否", "否", "否", "否", "否", "否", "否", ""],
        ["对齐", "居中", "左", "左", "左", "左", "左", "左", "左", ""],
    ]
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        csv.writer(handle).writerows(rows)


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate KM-202MD label PDF from CSV/XLSX")
    parser.add_argument(
        "-s",
        "--settings",
        default=str(Path(__file__).with_name("settings.yaml")),
        help="Layout/settings YAML",
    )
    parser.add_argument(
        "-d",
        "--data",
        default=None,
        help="CSV or XLSX data file (default: label.xlsx or label.csv)",
    )
    parser.add_argument("-o", "--output", default=None, help="Output PDF path")
    parser.add_argument(
        "--init",
        action="store_true",
        help="Create label.xlsx and label.csv templates",
    )
    args = parser.parse_args()

    base = Path(__file__).resolve().parent
    if args.init:
        create_template_xlsx(base / "label.xlsx")
        create_template_csv(base / "label.csv")
        print(f"Created: {base / 'label.xlsx'}")
        print(f"Created: {base / 'label.csv'}")
        return 0

    settings_path = Path(args.settings).resolve()
    data_path = Path(args.data).resolve() if args.data else find_default_data(base)
    output_path = Path(args.output).resolve() if args.output else None
    pdf_path = generate(settings_path, data_path, output_path)
    tspl_path = generate_tspl(settings_path, data_path)
    print(f"Data: {data_path}")
    print(f"Generated PDF : {pdf_path}")
    print(f"Generated TSPL: {tspl_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
