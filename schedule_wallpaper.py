#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把“高二9班”课表渲染成 1920x1080 桌面壁纸。

数据来自 assets/高二课表.xls 的“原始课表”工作表；
该工作表里每个班级是一段连续区块，高二9班从“高二9班软件”标题行开始。
"""

from __future__ import annotations

import ctypes
import os
import sys
import winreg
from datetime import date, datetime, time as dt_time, timedelta
from pathlib import Path

APP_DIR = (Path(sys.executable).resolve().parent
           if getattr(sys, "frozen", False)
           else Path(__file__).resolve().parent)
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", APP_DIR))
VENDOR_DIR = RESOURCE_DIR / "vendor"
if str(VENDOR_DIR) not in sys.path:
    sys.path.insert(0, str(VENDOR_DIR))

import xlrd
from PIL import Image, ImageDraw, ImageFont

openpyxl = None
COLOR_INDEX = ()
get_column_letter = None

DEFAULT_XLS = RESOURCE_DIR / "assets" / "高二课表.xls"
DEFAULT_CLASS = "高二9班"
WALLPAPER_PATH = APP_DIR / "data" / "schedule_wallpaper.png"

CANVAS_W, CANVAS_H = 1920, 1080
MARGIN_X, MARGIN_TOP, MARGIN_BOTTOM = 72, 24, 24
BLOCK_ROWS = 19
BLOCK_COLS = 8
FONT_PATH = Path(r"C:\Windows\Fonts\msyh.ttc")
FONT_BOLD_PATH = Path(r"C:\Windows\Fonts\msyhbd.ttc")
FALLBACK_FONT = Path(r"C:\Windows\Fonts\simhei.ttf")
WHITE = (255, 255, 255)
BLACK = (10, 10, 10)
GRID = (0, 0, 0)
HIGHLIGHT = (230, 90, 20)
HIGHLIGHT_TINT = (255, 205, 80)

PERIOD_SLOTS = (
    ("早读", 2, (6, 0), (8, 0)),
    ("第一节", 3, (8, 0), (8, 45)),
    ("第二节", 4, (8, 55), (9, 40)),
    ("第三节", 5, (10, 5), (10, 50)),
    ("第四节", 6, (11, 0), (11, 45)),
    ("下午第一节", 8, (14, 0), (14, 45)),
    ("下午第二节", 9, (14, 55), (15, 40)),
    ("下午第三节", 10, (16, 5), (16, 50)),
    ("下午第四节", 11, (17, 0), (17, 40)),
    ("晚上第一节", 13, (18, 30), (19, 15)),
    ("晚上第二节", 14, (19, 25), (20, 10)),
    ("晚自习第一节", 15, (20, 20), (21, 0)),
    ("晚自习第二节", 16, (21, 10), (21, 40)),
)
WEEKDAY_LABELS = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")


def _to_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _fmt_height(book, sheet, row: int) -> float:
    info = sheet.rowinfo_map.get(row)
    twips = info.height if info else 255
    return max(1.0, twips / 20.0 * 96.0 / 72.0)


def _fmt_width(sheet, col: int) -> float:
    info = sheet.colinfo_map.get(col)
    units = info.width if info else 2048
    return max(1.0, units / 256.0 * 7.0 + 5.0)


def get_downloads_dir() -> Path:
    """读取 Windows 下载目录；读不到时退回用户目录下的 Downloads。"""
    try:
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders",
            0, winreg.KEY_READ,
        ) as key:
            value, _ = winreg.QueryValueEx(
                key, "{374DE290-123F-4565-9164-39C4925E467B}")
            expanded = Path(os.path.expandvars(str(value)))
            if expanded.is_dir():
                return expanded
    except OSError:
        pass
    for candidate in (Path.home() / "Downloads",
                      Path.home() / "OneDrive" / "Downloads"):
        if candidate.is_dir():
            return candidate
    return Path.home() / "Downloads"


def find_download_xls() -> list[Path]:
    """下载目录下以“高二课表”开头的 .xls，按修改时间从新到旧。"""
    folder = get_downloads_dir()
    try:
        files = [
            path for path in folder.iterdir()
            if path.is_file()
            and path.suffix.lower() == ".xls"
            and path.name.strip().startswith("高二课表")
            and not path.name.startswith("~$")
        ]
    except OSError:
        return []
    files.sort(key=lambda path: path.stat().st_mtime, reverse=True)
    return files


def _class_aliases(class_name: str) -> tuple[str, ...]:
    aliases = {class_name}
    digits = "零一二三四五六七八九"
    for i in range(1, 10):
        aliases.add(class_name.replace(str(i), digits[i]))
    return tuple(a for a in aliases if a)


def _is_header_row(values) -> bool:
    weekdays = {"一", "二", "三", "四", "五", "六", "日"}
    return sum(1 for v in values[1:8] if _to_text(v) in weekdays) >= 4


def _find_header_row(getter, nrows: int, start: int = 0):
    for r in range(max(0, start), nrows):
        if _is_header_row([getter(r, c) for c in range(BLOCK_COLS)]):
            return r
    return None


def _load_block(xls_path: Path, class_name: str):
    book = xlrd.open_workbook(str(xls_path), formatting_info=True)
    aliases = _class_aliases(class_name)
    sheet = None
    class_row = None
    for candidate in book.sheets():
        if any(a in candidate.name for a in aliases):
            sheet = candidate
            break
    if sheet is None:
        for candidate in book.sheets():
            for r in range(candidate.nrows):
                if any(_to_text(candidate.cell_value(r, 0)).startswith(a)
                       for a in aliases):
                    sheet = candidate
                    class_row = r
                    break
            if sheet is not None:
                break
    if sheet is None:
        for candidate in book.sheets():
            header = _find_header_row(
                lambda r, c, s=candidate: s.cell_value(r, c),
                candidate.nrows)
            if header is not None:
                sheet = candidate
                break
    if sheet is None:
        raise ValueError("工作簿里找不到课表")
    header_row = _find_header_row(
        lambda r, c: sheet.cell_value(r, c),
        sheet.nrows,
        class_row or 0)
    if header_row is None:
        if class_row is not None and class_row + 3 < sheet.nrows:
            header_row = class_row + 3
        else:
            raise ValueError("找不到“一、二、三……”表头")
    end_row = min(header_row + BLOCK_ROWS, sheet.nrows)

    merged = {}
    for rlo, rhi, clo, chi in sheet.merged_cells:
        for r in range(rlo, rhi):
            for c in range(clo, chi):
                merged[(r, c)] = (rlo, rhi, clo, chi)

    rows = []
    for r in range(header_row, end_row):
        cells = []
        for c in range(BLOCK_COLS):
            cell = sheet.cell(r, c)
            xf = book.xf_list[cell.xf_index]
            fill = xf.background
            fill_rgb = (book.colour_map.get(fill.pattern_colour_index)
                        if fill.fill_pattern else None)
            font = book.font_list[xf.font_index]
            text = _to_text(cell.value)
            span = merged.get((r, c))
            cells.append({
                "text": text,
                "fill": tuple(fill_rgb) if fill_rgb else WHITE,
                "font_color": book.colour_map.get(font.colour_index) or BLACK,
                "rowspan": (span[1] - span[0]) if span and span[0] == r else 1,
                "colspan": (span[3] - span[2]) if span and span[2] == c else 1,
                "skip": bool(span and (span[0] != r or span[2] != c)),
            })
        rows.append({
            "height": _fmt_height(book, sheet, r),
            "cells": cells,
        })

    col_widths = [_fmt_width(sheet, c) for c in range(BLOCK_COLS)]
    return {
        "class_row": class_row,
        "header_row": header_row,
        "col_widths": col_widths,
        "rows": rows,
    }


def _xlsx_rgb(color, default=WHITE):
    try:
        if color is None:
            return default
        if color.type == "rgb" and color.rgb:
            argb = str(color.rgb)
            if len(argb) == 8:
                return (int(argb[2:4], 16), int(argb[4:6], 16),
                        int(argb[6:8], 16))
        if color.type == "indexed" and color.indexed is not None:
            idx = int(color.indexed)
            if 0 <= idx < len(COLOR_INDEX):
                argb = str(COLOR_INDEX[idx])
                if len(argb) == 8:
                    return (int(argb[2:4], 16), int(argb[4:6], 16),
                            int(argb[6:8], 16))
    except (TypeError, ValueError):
        pass
    return default


def _load_block_xlsx(xlsx_path: Path, class_name: str):
    global openpyxl, COLOR_INDEX, get_column_letter
    if openpyxl is None:
        try:
            import openpyxl as openpyxl_module
            from openpyxl.styles.colors import COLOR_INDEX as color_index
            from openpyxl.utils import get_column_letter as column_letter
        except Exception as exc:
            raise RuntimeError(
                "缺少 openpyxl，无法读取 .xlsx；请改用 .xls") from exc
        openpyxl = openpyxl_module
        COLOR_INDEX = color_index
        get_column_letter = column_letter
    workbook = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    aliases = _class_aliases(class_name)
    sheet = None
    class_row = None
    for candidate in workbook.worksheets:
        if any(a in candidate.title for a in aliases):
            sheet = candidate
            break
    if sheet is None:
        for candidate in workbook.worksheets:
            for r in range(1, candidate.max_row + 1):
                value = _to_text(candidate.cell(r, 1).value)
                if any(value.startswith(a) for a in aliases):
                    sheet = candidate
                    class_row = r - 1
                    break
            if sheet is not None:
                break
    if sheet is None:
        for candidate in workbook.worksheets:
            header = _find_header_row(
                lambda r, c, s=candidate: s.cell(r + 1, c + 1).value,
                candidate.max_row)
            if header is not None:
                sheet = candidate
                break
    if sheet is None:
        raise ValueError("工作簿里找不到课表")
    header_row = _find_header_row(
        lambda r, c: sheet.cell(r + 1, c + 1).value,
        sheet.max_row,
        class_row or 0)
    if header_row is None:
        raise ValueError("找不到“一、二、三……”表头")
    end_row = min(header_row + BLOCK_ROWS, sheet.max_row)

    merged = {}
    for rng in sheet.merged_cells.ranges:
        for r in range(rng.min_row - 1, rng.max_row):
            for c in range(rng.min_col - 1, rng.max_col):
                merged[(r, c)] = (rng.min_row - 1, rng.max_row,
                                  rng.min_col - 1, rng.max_col)

    rows = []
    for r in range(header_row, end_row):
        cells = []
        for c in range(BLOCK_COLS):
            cell = sheet.cell(r + 1, c + 1)
            fill_rgb = (_xlsx_rgb(cell.fill.fgColor)
                        if cell.fill and cell.fill.patternType else WHITE)
            font_rgb = _xlsx_rgb(cell.font.color, BLACK)
            span = merged.get((r, c))
            cells.append({
                "text": _to_text(cell.value),
                "fill": fill_rgb,
                "font_color": font_rgb,
                "rowspan": (span[1] - span[0]) if span and span[0] == r else 1,
                "colspan": (span[3] - span[2]) if span and span[2] == c else 1,
                "skip": bool(span and (span[0] != r or span[2] != c)),
            })
        row_dim = sheet.row_dimensions[r + 1]
        row_height = (row_dim.height or 15.0) * 96.0 / 72.0
        rows.append({
            "height": max(1.0, row_height),
            "cells": cells,
        })

    col_widths = []
    for c in range(BLOCK_COLS):
        letter = get_column_letter(c + 1)
        width = sheet.column_dimensions[letter].width or 8.43
        col_widths.append(max(1.0, width * 7.0 + 5.0))

    return {
        "class_row": class_row,
        "header_row": header_row,
        "col_widths": col_widths,
        "rows": rows,
    }


def _cell_subject(data, row: int, col: int) -> str:
    if row < 0 or row >= len(data["rows"]):
        return ""
    cells = data["rows"][row]["cells"]
    if col < 0 or col >= len(cells):
        return ""
    return cells[col]["text"].strip()


def next_class(data, now: datetime | None = None) -> dict | None:
    """返回下一节有课的节次；时间按学校作息表计算。"""
    now = now or datetime.now()
    today = now.date()
    for offset in range(8):
        day = today + timedelta(days=offset)
        col = day.weekday() + 1  # 周一=1 ... 周日=7
        for name, row, start_hm, end_hm in PERIOD_SLOTS:
            start = datetime.combine(day, dt_time(*start_hm))
            if offset == 0 and start < now:
                continue
            subject = _cell_subject(data, row, col)
            if not subject:
                continue
            end = datetime.combine(day, dt_time(*end_hm))
            if day == today:
                day_label = "今天"
            elif day == today + timedelta(days=1):
                day_label = "明天"
            else:
                day_label = WEEKDAY_LABELS[day.weekday()]
            return {
                "date": day,
                "day_label": day_label,
                "slot": name,
                "row": row,
                "col": col,
                "subject": subject,
                "start": start,
                "end": end,
                "time_text": f"{start:%H:%M}–{end:%H:%M}",
            }
    return None


def next_class_for_source(source: Path, class_name: str = DEFAULT_CLASS,
                          now: datetime | None = None) -> dict | None:
    path = Path(source)
    if path.suffix.lower() == ".xlsx":
        data = _load_block_xlsx(path, class_name)
    else:
        data = _load_block(path, class_name)
    return next_class(data, now)


def highlight_key(info: dict | None) -> tuple:
    if info is None:
        return ("none",)
    return (info["date"].isoformat(), info["row"], info["col"],
            info["start"].isoformat())


def _blend(color, other, amount: float):
    return tuple(round(color[i] * (1 - amount) + other[i] * amount)
                 for i in range(3))


def generate_wallpaper(xls_path: Path = DEFAULT_XLS,
                       class_name: str = DEFAULT_CLASS,
                       output: Path = WALLPAPER_PATH,
                       highlight: bool = True) -> Path:
    path = Path(xls_path)
    if path.suffix.lower() == ".xlsx":
        data = _load_block_xlsx(path, class_name)
    elif path.suffix.lower() == ".xls":
        data = _load_block(path, class_name)
    else:
        raise ValueError("只支持 .xls 或 .xlsx 文件")
    info = next_class(data) if highlight else None
    scale = 2  # 先画 2 倍尺寸再缩小，文字和边框更清晰
    col_widths = data["col_widths"]
    row_heights = [row["height"] for row in data["rows"]]

    banner_h = 58 if info else 0
    banner_gap = 10 if info else 0
    content_top = MARGIN_TOP + banner_h + banner_gap
    table_w = sum(col_widths)
    table_h = sum(row_heights)
    avail_w = CANVAS_W - 2 * MARGIN_X
    avail_h = CANVAS_H - content_top - MARGIN_BOTTOM
    zoom = min(avail_w / table_w, avail_h / table_h)
    table_w *= zoom
    table_h *= zoom

    canvas_w, canvas_h = CANVAS_W * scale, CANVAS_H * scale
    img = Image.new("RGB", (canvas_w, canvas_h), WHITE)
    draw = ImageDraw.Draw(img)
    left = (CANVAS_W - table_w) / 2 * scale
    top = (content_top + (avail_h - table_h) / 2) * scale
    widths = [w * zoom * scale for w in col_widths]
    heights = [h * zoom * scale for h in row_heights]

    try:
        font_path = FONT_PATH if FONT_PATH.exists() else FALLBACK_FONT
        bold_path = (FONT_BOLD_PATH if FONT_BOLD_PATH.exists()
                     else font_path)
        base_font_size = max(20, int(heights[0] * 0.60))
        font_regular = ImageFont.truetype(str(font_path), base_font_size)
        font_bold = ImageFont.truetype(str(bold_path), base_font_size)
        banner_font = ImageFont.truetype(str(bold_path), 30 * scale)
    except OSError:
        font_regular = ImageFont.load_default()
        font_bold = font_regular
        banner_font = font_regular
        bold_path = str(font_path)

    # 逐格绘制
    highlight_rect = None
    y = top
    for r, row in enumerate(data["rows"]):
        h = heights[r]
        x = left
        for c, cell in enumerate(row["cells"]):
            w = sum(widths[c:c + cell["colspan"]])
            if not cell["skip"]:
                fill = cell["fill"]
                if info and r == info["row"] and c == info["col"]:
                    fill = _blend(fill, HIGHLIGHT_TINT, 0.34)
                    highlight_rect = (x, y, w, h)
                draw.rectangle((x, y, x + w, y + h), fill=fill)
                text = cell["text"]
                if text:
                    bold = (r == 0 or c == 0)
                    font_file = bold_path if bold else font_path
                    size = base_font_size
                    font = font_bold if bold else font_regular
                    while (size > 10
                           and draw.textlength(text, font=font) > w - 8 * scale):
                        size -= 1
                        font = ImageFont.truetype(str(font_file), size)
                    bbox = draw.textbbox((0, 0), text, font=font)
                    tw = bbox[2] - bbox[0]
                    th = bbox[3] - bbox[1]
                    tx = x + (w - tw) / 2 - bbox[0]
                    ty = y + (h - th) / 2 - bbox[1]
                    draw.text((tx, ty), text, font=font, fill=BLACK)
            x += widths[c]

        y += h

    # 网格线
    line_w = max(2, round(1.8 * scale))
    y = top
    for r in range(len(heights) + 1):
        draw.line((left, y, left + table_w * scale, y), fill=GRID, width=line_w)
        if r < len(heights):
            y += heights[r]
    x = left
    for c in range(len(widths) + 1):
        draw.line((x, top, x, top + table_h * scale), fill=GRID, width=line_w)
        if c < len(widths):
            x += widths[c]
    # 外框略粗
    draw.rectangle((left, top, left + table_w * scale, top + table_h * scale),
                   outline=GRID, width=max(2, line_w + 1))

    # 下一节高亮框
    if highlight_rect is not None:
        hx, hy, hw, hh = highlight_rect
        draw.rectangle((hx, hy, hx + hw, hy + hh),
                       outline=HIGHLIGHT, width=max(4, round(4 * scale)))

    # 顶部“下一节”提示
    if info is not None:
        bx = left
        by = MARGIN_TOP * scale
        bw = table_w * scale
        bh = banner_h * scale
        draw.rounded_rectangle(
            (bx, by, bx + bw, by + bh), radius=7 * scale,
            fill=(255, 247, 226), outline=HIGHLIGHT,
            width=max(2, round(2 * scale)))
        text = (f"下一节   {info['day_label']} {info['time_text']}"
                f"   {info['subject']}")
        size = 30 * scale
        font = banner_font
        while (size > 16 and draw.textlength(text, font=font)
               > bw - 36 * scale):
            size -= 1
            font = ImageFont.truetype(str(bold_path), size)
        bbox = draw.textbbox((0, 0), text, font=font)
        tw = bbox[2] - bbox[0]
        th = bbox[3] - bbox[1]
        draw.text((bx + (bw - tw) / 2 - bbox[0],
                   by + (bh - th) / 2 - bbox[1]),
                  text, font=font, fill=(110, 45, 0))

    img = img.resize((CANVAS_W, CANVAS_H), Image.LANCZOS)
    output.parent.mkdir(parents=True, exist_ok=True)
    img.save(output, "PNG", optimize=True)
    return output


def _desktop_key(write: bool = False):
    access = winreg.KEY_READ
    if write:
        access |= winreg.KEY_WRITE
    return winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Control Panel\Desktop",
                          0, access)


def get_current_wallpaper() -> str:
    try:
        with _desktop_key(False) as key:
            value, _ = winreg.QueryValueEx(key, "WallPaper")
            value = str(value)
            if value and Path(value).exists():
                return value
    except OSError:
        pass
    fallback = Path(os.path.expandvars(
        r"%APPDATA%\Microsoft\Windows\Themes\TranscodedWallpaper"))
    return str(fallback) if fallback.exists() else ""


def get_wallpaper_style() -> tuple[str, str]:
    try:
        with _desktop_key(False) as key:
            style, _ = winreg.QueryValueEx(key, "WallpaperStyle")
            tile, _ = winreg.QueryValueEx(key, "TileWallpaper")
            return str(style), str(tile)
    except OSError:
        return "6", "0"


def set_wallpaper(image_path: Path, style: str = "6",
                  tile: str = "0") -> bool:
    path = Path(image_path)
    if not path.exists():
        raise FileNotFoundError(path)
    try:
        with _desktop_key(True) as key:
            winreg.SetValueEx(key, "WallpaperStyle", 0, winreg.REG_SZ, style)
            winreg.SetValueEx(key, "TileWallpaper", 0, winreg.REG_SZ, tile)
            winreg.SetValueEx(key, "WallPaper", 0, winreg.REG_SZ, str(path))
    except OSError:
        # 某些受限环境不允许写注册表；仍尝试调用系统壁纸 API。
        pass
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.SystemParametersInfoW.argtypes = [ctypes.c_uint, ctypes.c_uint,
                                             ctypes.c_wchar_p, ctypes.c_uint]
    user32.SystemParametersInfoW.restype = ctypes.c_bool
    return bool(user32.SystemParametersInfoW(20, 0, str(path), 3))


def restore_wallpaper(path: str, style: str = "6", tile: str = "0") -> bool:
    if not path or not Path(path).exists():
        return False
    return set_wallpaper(Path(path), style, tile)


if __name__ == "__main__":
    out = generate_wallpaper()
    print(out)
