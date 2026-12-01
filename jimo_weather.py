#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""即墨天气 —— 青岛市即墨区桌面实时天气小组件。

无边框、可拖动、默认置顶，每 10 分钟自动刷新。
天气与空气质量数据来自 Open-Meteo（无需 API Key）。
"""

from __future__ import annotations

import ctypes
import json
import math
import os
import shutil
import sys
import threading
import time
import tkinter as tk
import tkinter.font as tkfont
import traceback
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox

try:
    import schedule_wallpaper
except Exception as exc:  # 缺少 Pillow/xlrd 时只禁用课表壁纸功能
    schedule_wallpaper = None
    _SCHEDULE_IMPORT_ERROR = f"{type(exc).__name__}: {exc}"
else:
    _SCHEDULE_IMPORT_ERROR = None

APP_NAME = "即墨天气"
APP_VERSION = "3.6"
FROZEN = bool(getattr(sys, "frozen", False))
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS",
                            Path(__file__).resolve().parent))
APP_DIR = (Path(sys.executable).resolve().parent if FROZEN
           else Path(__file__).resolve().parent)
DATA_DIR = APP_DIR / "data"
CONFIG_PATH = DATA_DIR / "config.json"
CACHE_PATH = DATA_DIR / "weather_cache.json"

LATITUDE = 36.3893
LONGITUDE = 120.4470
LOCATION_LABEL = "青岛 · 即墨区"

WEATHER_URL = "https://api.open-meteo.com/v1/forecast"
AIR_URL = "https://air-quality-api.open-meteo.com/v1/air-quality"

WIDTH, HEIGHT = 372, 600
CARD_X0, CARD_Y0 = 0, 0
CARD_X1, CARD_Y1 = WIDTH - 1, HEIGHT - 1

BG_TOP = "#0A1220"
BG_BOTTOM = "#111F34"
BORDER = "#2A405E"

TEXT = "#F3F7FD"
MUTED = "#9AAEC5"
DIM = "#6C8099"
FAINT = "#52657D"
ACCENT = "#5CC8FF"
GREEN = "#4ADE80"
AMBER = "#F59E0B"
BLUE = "#6FC9FF"

PANEL = "#111E31"
PANEL_LINE = "#1D3048"
DIVIDER = "#1B2B42"

BUTTON_BG = "#111D2F"
BUTTON_HOVER = "#1C314C"
CLOSE_HOVER = "#2A2638"
CLOSE_ICON = "#FB7185"
BADGE_BG = "#13233C"
BADGE_RING = "#223A56"
BADGE_OUTER = "#0D1929"
TOP_HIGHLIGHT = "#2B4A6D"
DAY_COND = "#D4DFEE"
SEP = "#16253A"
FOOTER_LINE = "#1E314A"
EMPTY_TEXT = "#5B7089"
EMPTY2 = "#4E637C"
MENU_BG = "#101C2D"
MENU_FG = "#E8F0FA"
MENU_ACTIVE = "#223A56"
MENU_ACTIVE_FG = "#FFFFFF"

THEMES = {
    "deep": {
        "label": "深蓝",
        "bg_top": "#0A1220", "bg_bottom": "#111F34", "border": "#2A405E",
        "text": "#F3F7FD", "muted": "#9AAEC5", "dim": "#6C8099",
        "faint": "#52657D", "accent": "#5CC8FF",
        "panel": "#111E31", "panel_line": "#1D3048", "divider": "#1B2B42",
        "button_bg": "#111D2F", "button_hover": "#1C314C",
        "close_hover": "#2A2638", "close_icon": "#FB7185",
        "badge_bg": "#13233C", "badge_ring": "#223A56",
        "badge_outer": "#0D1929", "top_highlight": "#2B4A6D",
        "day_cond": "#D4DFEE", "sep": "#16253A",
        "footer_line": "#1E314A", "empty_text": "#5B7089",
        "empty2": "#4E637C", "menu_bg": "#101C2D",
        "menu_fg": "#E8F0FA", "menu_active": "#223A56",
        "menu_active_fg": "#FFFFFF",
    },
    "cyan": {
        "label": "青色 #00FFFF",
        "bg_top": "#00FFFF", "bg_bottom": "#00D5E0", "border": "#007E88",
        "text": "#002B30", "muted": "#07545B", "dim": "#0C6970",
        "faint": "#287F86", "accent": "#003F46",
        "panel": "#C9FFFF", "panel_line": "#6ED9DF", "divider": "#35C9D2",
        "button_bg": "#BFFFFF", "button_hover": "#8FF5FA",
        "close_hover": "#FFD6D6", "close_icon": "#C00030",
        "badge_bg": "#003B42", "badge_ring": "#00FFFF",
        "badge_outer": "#005B62", "top_highlight": "#7CFFFF",
        "day_cond": "#003A40", "sep": "#22B9C2",
        "footer_line": "#0A9AA4", "empty_text": "#0B5B62",
        "empty2": "#167078", "menu_bg": "#E8FFFF",
        "menu_fg": "#002B30", "menu_active": "#9BEEF3",
        "menu_active_fg": "#001F23",
    },
    "graphite": {
        "label": "墨黑",        "bg_top": "#08090C", "bg_bottom": "#15171D", "border": "#343A45",
        "text": "#F4F6F8", "muted": "#ADB4C0", "dim": "#7F8795",
        "faint": "#5B6370", "accent": "#93C5FD",
        "panel": "#15171D", "panel_line": "#2A2F38", "divider": "#23262D",
        "button_bg": "#15171D", "button_hover": "#242830",
        "close_hover": "#3A2024", "close_icon": "#FB7185",
        "badge_bg": "#20242B", "badge_ring": "#3A4150",
        "badge_outer": "#0A0C10", "top_highlight": "#3A4150",
        "day_cond": "#D8DDE5", "sep": "#242830",
        "footer_line": "#2B3038", "empty_text": "#66707D",
        "empty2": "#4E5662", "menu_bg": "#121418",
        "menu_fg": "#F4F6F8", "menu_active": "#2A2F38",
        "menu_active_fg": "#FFFFFF",
    },
    "purple": {
        "label": "紫夜",
        "bg_top": "#120A20", "bg_bottom": "#25143A", "border": "#4B2F66",
        "text": "#F8F1FF", "muted": "#C7B5DA", "dim": "#947DA9",
        "faint": "#705B84", "accent": "#C084FC",
        "panel": "#1E1230", "panel_line": "#38224F", "divider": "#2A1A3C",
        "button_bg": "#1E1230", "button_hover": "#322047",
        "close_hover": "#3B203F", "close_icon": "#FB7185",
        "badge_bg": "#26143D", "badge_ring": "#583B78",
        "badge_outer": "#150B24", "top_highlight": "#4A2E66",
        "day_cond": "#E4D8F2", "sep": "#2A1A3C",
        "footer_line": "#33204A", "empty_text": "#705B84",
        "empty2": "#5C4A70", "menu_bg": "#180D29",
        "menu_fg": "#F8F1FF", "menu_active": "#3A2454",
        "menu_active_fg": "#FFFFFF",
    },
    "green": {
        "label": "森绿",
        "bg_top": "#07130F", "bg_bottom": "#10251D", "border": "#2C4A3B",
        "text": "#EFFAF4", "muted": "#A8C7B7", "dim": "#749A86",
        "faint": "#567A68", "accent": "#4ADE80",
        "panel": "#0E211A", "panel_line": "#1D3A2C", "divider": "#1A3328",
        "button_bg": "#0E211A", "button_hover": "#1B3A2C",
        "close_hover": "#2E2620", "close_icon": "#FB7185",
        "badge_bg": "#123326", "badge_ring": "#2F5A46",
        "badge_outer": "#08160F", "top_highlight": "#2F5A46",
        "day_cond": "#D3EADF", "sep": "#1A3328",
        "footer_line": "#1F3B2E", "empty_text": "#5F806E",
        "empty2": "#4A6B59", "menu_bg": "#0C1C15",
        "menu_fg": "#EFFAF4", "menu_active": "#1E4030",
        "menu_active_fg": "#FFFFFF",
    },
    "warm": {
        "label": "暖棕",
        "bg_top": "#1A0F08", "bg_bottom": "#2A1A10", "border": "#4E3523",
        "text": "#FFF6EB", "muted": "#D3B89C", "dim": "#A08264",
        "faint": "#7A5E45", "accent": "#F59E0B",
        "panel": "#22150D", "panel_line": "#3A2818", "divider": "#332214",
        "button_bg": "#22150D", "button_hover": "#3A2617",
        "close_hover": "#3A2420", "close_icon": "#FB7185",
        "badge_bg": "#2C1A0E", "badge_ring": "#5A3D25",
        "badge_outer": "#1A1008", "top_highlight": "#5A3D25",
        "day_cond": "#EAD8C4", "sep": "#332214",
        "footer_line": "#3B2718", "empty_text": "#80664F",
        "empty2": "#65503D", "menu_bg": "#1C110A",
        "menu_fg": "#FFF6EB", "menu_active": "#3D2818",
        "menu_active_fg": "#FFFFFF",
    },
    "light": {
        "label": "白昼",
        "bg_top": "#F7F9FC", "bg_bottom": "#DCE7F5", "border": "#B9C8DA",
        "text": "#162033", "muted": "#5F7188", "dim": "#7D8FA5",
        "faint": "#9AAABC", "accent": "#2563EB",
        "panel": "#FFFFFF", "panel_line": "#D6E1EE", "divider": "#D4E0ED",
        "button_bg": "#EDF3FA", "button_hover": "#DCE8F7",
        "close_hover": "#FDE2E2", "close_icon": "#DC2626",
        "badge_bg": "#1C2B45", "badge_ring": "#2F4664",
        "badge_outer": "#E5EDF7", "top_highlight": "#FFFFFF",
        "day_cond": "#334155", "sep": "#E1EAF3",
        "footer_line": "#C2D0E0", "empty_text": "#6B7C93",
        "empty2": "#8A9BB0", "menu_bg": "#FFFFFF",
        "menu_fg": "#162033", "menu_active": "#DBEAFE",
        "menu_active_fg": "#0F172A",
    },
}

_THEME_KEYS = tuple(THEMES["deep"].keys() - {"label"})


def apply_theme(name: str) -> str:
    palette = THEMES.get(name, THEMES["deep"])
    globals_ = globals()
    for key in _THEME_KEYS:
        globals_[key.upper()] = palette[key]
    globals_["BLUE"] = palette["accent"]
    return name if name in THEMES else "deep"


apply_theme("deep")

REFRESH_MS = 10 * 60 * 1000
RETRY_MS = 60 * 1000

WEEKDAYS = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
WIND_DIRS = ("北", "东北", "东", "东南", "南", "西南", "西", "西北")


class WindowRect(ctypes.Structure):
    _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                ("right", ctypes.c_long), ("bottom", ctypes.c_long)]

WMO_TEXT = {
    0: "晴",
    1: "晴间多云",
    2: "多云",
    3: "阴",
    45: "雾",
    48: "雾凇",
    51: "小毛毛雨",
    53: "毛毛雨",
    55: "大毛毛雨",
    56: "冻毛毛雨",
    57: "强冻毛毛雨",
    61: "小雨",
    63: "中雨",
    65: "大雨",
    66: "冻雨",
    67: "强冻雨",
    71: "小雪",
    73: "中雪",
    75: "大雪",
    77: "米雪",
    80: "阵雨",
    81: "强阵雨",
    82: "暴阵雨",
    85: "阵雪",
    86: "强阵雪",
    95: "雷阵雨",
    96: "雷阵雨伴冰雹",
    99: "强雷暴伴冰雹",
}


# --------------------------------------------------------------------------- #
# 工具函数
# --------------------------------------------------------------------------- #

def mix_color(c1: str, c2: str, t: float) -> str:
    """在两个 #RRGGBB 颜色之间插值。"""
    t = max(0.0, min(1.0, t))
    a = tuple(int(c1[i:i + 2], 16) for i in (1, 3, 5))
    b = tuple(int(c2[i:i + 2], 16) for i in (1, 3, 5))
    return "#%02x%02x%02x" % tuple(
        round(a[i] + (b[i] - a[i]) * t) for i in range(3)
    )


def weather_code_kind(code: int) -> str:
    if code == 0:
        return "clear"
    if code in (1, 2):
        return "partly"
    if code == 3:
        return "cloudy"
    if code in (45, 48):
        return "fog"
    if code in (51, 53, 55, 56, 57):
        return "drizzle"
    if code in (61, 63, 65, 66, 67):
        return "rain"
    if code in (71, 73, 75, 77):
        return "snow"
    if code in (80, 81, 82):
        return "showers"
    if code in (85, 86):
        return "snow"
    if code in (95, 96, 99):
        return "storm"
    return "cloudy"


def wind_direction(degrees: float | None) -> str:
    if degrees is None:
        return "风向未知"
    idx = int((float(degrees) + 22.5) // 45) % 8
    return WIND_DIRS[idx] + "风"


def aqi_level(value: float | None) -> tuple[str, str]:
    """美国 AQI 分级，返回 (等级文字, 颜色)。"""
    if value is None:
        return "--", DIM
    if value <= 50:
        return "优", "#4ADE80"
    if value <= 100:
        return "良", "#FACC15"
    if value <= 150:
        return "轻度污染", "#FB923C"
    if value <= 200:
        return "中度污染", "#F87171"
    if value <= 300:
        return "重度污染", "#C084FC"
    return "严重污染", "#FB7185"


def format_update_time(value: str | None) -> str:
    if not value:
        return "--:--"
    try:
        dt = datetime.fromisoformat(value)
    except ValueError:
        return "--:--"
    if dt.date() != date.today():
        return f"{dt.month}月{dt.day}日 {dt:%H:%M}"
    return dt.strftime("%H:%M")


def temp_text(value: float | None, suffix: str = "°") -> str:
    if value is None:
        return f"--{suffix}"
    return f"{int(round(float(value)))}{suffix}"


def short_error(exc: BaseException) -> str:
    if isinstance(exc, urllib.error.HTTPError):
        return f"服务返回 HTTP {exc.code}"
    if isinstance(exc, urllib.error.URLError):
        reason = getattr(exc, "reason", exc)
        if isinstance(reason, TimeoutError) or "timed out" in str(reason).lower():
            return "连接超时"
        return "网络连接失败"
    if isinstance(exc, TimeoutError):
        return "连接超时"
    if isinstance(exc, (json.JSONDecodeError, ValueError)):
        return "天气数据解析失败"
    return "天气服务暂时不可用"


def request_json(url: str, params: dict | None = None,
                 timeout: float = 10.0, attempts: int = 1) -> dict:
    if params is None:
        full_url = url
    else:
        full_url = f"{url}?{urllib.parse.urlencode(params, doseq=True)}"
    last_error: BaseException | None = None
    for attempt in range(attempts):
        request = urllib.request.Request(
            full_url,
            headers={
                "User-Agent": f"JimoWeatherWidget/{APP_VERSION} (desktop widget)",
                "Accept": "application/json",
            },
        )
        try:
            with urllib.request.urlopen(request, timeout=timeout) as response:
                raw = response.read()
            return json.loads(raw.decode("utf-8"))
        except Exception as exc:  # noqa: BLE001 - 统一转成界面提示
            last_error = exc
            if attempt + 1 < attempts:
                time.sleep(0.5)
    assert last_error is not None
    raise last_error


WWI_TO_WMO = {
    113: 0, 116: 2, 119: 3, 122: 3, 143: 45, 176: 80, 179: 85,
    182: 66, 185: 51, 200: 95, 227: 75, 230: 75, 248: 45, 260: 48,
    263: 51, 266: 51, 281: 56, 284: 57, 293: 61, 296: 61, 299: 63,
    302: 65, 305: 65, 308: 65, 311: 66, 314: 67, 317: 66, 320: 67,
    323: 71, 326: 71, 329: 73, 332: 73, 335: 75, 338: 75, 350: 77,
    353: 80, 356: 81, 359: 82, 362: 66, 365: 67, 368: 85, 371: 86,
    374: 77, 377: 77, 386: 95, 389: 96, 392: 95, 395: 96,
}


def _wwi_code(value) -> int:
    try:
        return WWI_TO_WMO.get(int(value), 3)
    except (TypeError, ValueError):
        return 3


def _wttr_clock(text: str):
    try:
        return datetime.strptime(text.strip(), "%I:%M %p").time()
    except (TypeError, ValueError):
        return None


def _wttr_is_day(moment: datetime, sunrise, sunset) -> bool:
    if sunrise is None or sunset is None:
        return 6 <= moment.hour < 18
    return sunrise <= moment.time() < sunset


def fetch_wttr_payload() -> dict:
    """备用天气源；Open-Meteo 握手超时时使用。"""
    data = request_json("https://wttr.in/Jimo?format=j1", None,
                        timeout=10.0, attempts=1)
    now = datetime.now()
    cur = (data.get("current_condition") or [{}])[0]
    days = data.get("weather") or []
    today = days[0] if days else {}
    astronomy = (today.get("astronomy") or [{}])[0]
    sunrise = _wttr_clock(astronomy.get("sunrise", ""))
    sunset = _wttr_clock(astronomy.get("sunset", ""))

    daily = {
        "time": [], "weather_code": [], "temperature_2m_max": [],
        "temperature_2m_min": [], "precipitation_probability_max": [],
        "sunrise": [], "sunset": [],
    }
    hourly = {
        "time": [], "temperature_2m": [], "weather_code": [],
        "precipitation_probability": [], "is_day": [],
    }
    for day in days:
        date_text = day.get("date")
        if not date_text:
            continue
        day_astro = (day.get("astronomy") or [{}])[0]
        sr = _wttr_clock(day_astro.get("sunrise", ""))
        ss = _wttr_clock(day_astro.get("sunset", ""))
        entries = sorted(day.get("hourly") or [],
                         key=lambda item: int(item.get("time", "0")))
        midday = next((h for h in entries if h.get("time") == "1200"),
                      entries[0] if entries else {})
        daily["time"].append(date_text)
        daily["weather_code"].append(_wwi_code(midday.get("weatherCode")))
        daily["temperature_2m_max"].append(
            float(day.get("maxtempC", 0) or 0))
        daily["temperature_2m_min"].append(
            float(day.get("mintempC", 0) or 0))
        daily["precipitation_probability_max"].append(
            max((int(h.get("chanceofrain", 0) or 0) for h in entries),
                default=0))
        daily["sunrise"].append(
            f"{date_text}T{sr:%H:%M}" if sr else "")
        daily["sunset"].append(
            f"{date_text}T{ss:%H:%M}" if ss else "")
        for entry in entries:
            try:
                hour = int(entry.get("time", "0")) // 100
                moment = datetime.fromisoformat(
                    f"{date_text}T{hour:02d}:00:00")
            except (TypeError, ValueError):
                continue
            hourly["time"].append(moment.isoformat())
            hourly["temperature_2m"].append(
                float(entry.get("tempC", 0) or 0))
            hourly["weather_code"].append(
                _wwi_code(entry.get("weatherCode")))
            hourly["precipitation_probability"].append(
                int(entry.get("chanceofrain", 0) or 0))
            hourly["is_day"].append(1 if _wttr_is_day(moment, sr, ss) else 0)

    current = {
        "time": now.isoformat(timespec="minutes"),
        "temperature_2m": float(cur.get("temp_C", 0) or 0),
        "relative_humidity_2m": float(cur.get("humidity", 0) or 0),
        "apparent_temperature": float(cur.get("FeelsLikeC", 0) or 0),
        "is_day": 1 if _wttr_is_day(now, sunrise, sunset) else 0,
        "precipitation": float(cur.get("precipMM", 0) or 0),
        "weather_code": _wwi_code(cur.get("weatherCode")),
        "cloud_cover": float(cur.get("cloudcover", 0) or 0),
        "wind_speed_10m": float(cur.get("windspeedKmph", 0) or 0),
        "wind_direction_10m": float(cur.get("winddirDegree", 0) or 0),
        "wind_gusts_10m": 0,
    }
    return {
        "weather": {
            "current": current,
            "hourly": hourly,
            "daily": daily,
        },
        "air": None,
        "air_error": "备用天气源不含空气质量",
        "source": "wttr.in",
        "fetched_at": datetime.now().astimezone().isoformat(timespec="seconds"),
    }


SEVEN_TIMER_CODES = {
    "clear": 0, "pcloudy": 2, "mcloudy": 2, "cloudy": 3,
    "humid": 45, "fog": 45, "lightrain": 61, "oshower": 80,
    "ishower": 80, "rain": 63, "heavyrain": 65,
    "lightsnow": 71, "snow": 73, "rainsnow": 66,
    "thunderstorm": 95, "ts": 95,
}
WIND_DEGREES = {
    "N": 0, "NNE": 22.5, "NE": 45, "ENE": 67.5,
    "E": 90, "ESE": 112.5, "SE": 135, "SSE": 157.5,
    "S": 180, "SSW": 202.5, "SW": 225, "WSW": 247.5,
    "W": 270, "WNW": 292.5, "NW": 315, "NNW": 337.5,
}


def _7timer_code(weather: str) -> int:
    value = (weather or "").lower()
    if value.endswith("night"):
        value = value[:-5]
    elif value.endswith("day"):
        value = value[:-3]
    return SEVEN_TIMER_CODES.get(value, 3)


def fetch_7timer_payload() -> dict:
    """第三个备用源：7Timer，3 小时间隔，无空气质量。"""
    url = ("https://www.7timer.info/bin/api.pl"
           "?lon=120.4470&lat=36.3893&product=civil&output=json")
    data = request_json(url, None, timeout=12.0, attempts=1)
    init = datetime.strptime(str(data["init"]), "%Y%m%d%H")
    base = init + timedelta(hours=8)  # 7Timer init 为 UTC
    now = datetime.now()
    series = []
    for entry in data.get("dataseries") or []:
        moment = base + timedelta(hours=int(entry.get("timepoint", 0)))
        series.append((moment, entry))
    if not series:
        raise ValueError("7Timer 没有返回预报")
    series.sort(key=lambda item: item[0])
    current_moment, current = min(series,
                                  key=lambda item: abs(item[0] - now))
    rh = str(current.get("rh2m", "0")).replace("%", "")
    try:
        humidity = int(float(rh))
    except ValueError:
        humidity = 0
    wind = current.get("wind10m") or {}
    wind_speed = float(wind.get("speed", 0) or 0) * 3.6
    wind_dir = WIND_DEGREES.get(str(wind.get("direction", "N")), 0)
    code = _7timer_code(str(current.get("weather", "")))
    is_day = 1 if str(current.get("weather", "")).endswith("day") else (
        1 if 6 <= current_moment.hour < 18 else 0)
    current_payload = {
        "time": current_moment.isoformat(timespec="minutes"),
        "temperature_2m": float(current.get("temp2m", 0) or 0),
        "relative_humidity_2m": humidity,
        "apparent_temperature": float(current.get("temp2m", 0) or 0),
        "is_day": is_day,
        "precipitation": float(current.get("prec_amount", 0) or 0),
        "weather_code": code,
        "cloud_cover": float(current.get("cloudcover", 0) or 0) * 11,
        "wind_speed_10m": wind_speed,
        "wind_direction_10m": wind_dir,
        "wind_gusts_10m": wind_speed,
    }

    hourly = {
        "time": [], "temperature_2m": [], "weather_code": [],
        "precipitation_probability": [], "is_day": [],
    }
    for moment, entry in series:
        code = _7timer_code(str(entry.get("weather", "")))
        hourly["time"].append(moment.isoformat(timespec="minutes"))
        hourly["temperature_2m"].append(
            float(entry.get("temp2m", 0) or 0))
        hourly["weather_code"].append(code)
        hourly["precipitation_probability"].append(
            70 if code in (61, 63, 65, 80, 81, 82, 95, 96) else 0)
        hourly["is_day"].append(
            1 if str(entry.get("weather", "")).endswith("day")
            else (1 if 6 <= moment.hour < 18 else 0))

    days: dict[str, list] = {}
    for moment, entry in series:
        days.setdefault(moment.date().isoformat(), []).append((moment, entry))
    daily = {
        "time": [], "weather_code": [], "temperature_2m_max": [],
        "temperature_2m_min": [], "precipitation_probability_max": [],
        "sunrise": [], "sunset": [],
    }
    for day_text in sorted(days):
        entries = days[day_text]
        temps = [float(e.get("temp2m", 0) or 0) for _, e in entries]
        noon = min(entries, key=lambda item: abs(item[0].hour - 12))[1]
        code = _7timer_code(str(noon.get("weather", "")))
        daily["time"].append(day_text)
        daily["weather_code"].append(code)
        daily["temperature_2m_max"].append(max(temps))
        daily["temperature_2m_min"].append(min(temps))
        daily["precipitation_probability_max"].append(
            70 if code in (61, 63, 65, 80, 81, 82, 95, 96) else 0)
        daily["sunrise"].append("")
        daily["sunset"].append("")

    return {
        "weather": {"current": current_payload, "hourly": hourly,
                    "daily": daily},
        "air": None,
        "air_error": "7Timer 不含空气质量",
        "source": "7Timer",
        "fetched_at": datetime.now().astimezone().isoformat(timespec="seconds"),
    }


def fetch_weather_payload() -> dict:
    """并行拉取天气和空气质量；Open-Meteo 失败时回退到 wttr.in。"""
    weather_params = {
        "latitude": LATITUDE,
        "longitude": LONGITUDE,
        "current": (
            "temperature_2m,relative_humidity_2m,apparent_temperature,is_day,"
            "precipitation,weather_code,cloud_cover,wind_speed_10m,"
            "wind_direction_10m,wind_gusts_10m"
        ),
        "hourly": (
            "temperature_2m,weather_code,precipitation_probability,is_day"
        ),
        "daily": (
            "weather_code,temperature_2m_max,temperature_2m_min,"
            "precipitation_probability_max,sunrise,sunset"
        ),
        "timezone": "Asia/Shanghai",
        "forecast_days": 7,
        "wind_speed_unit": "kmh",
    }
    air_params = {
        "latitude": LATITUDE,
        "longitude": LONGITUDE,
        "current": "us_aqi,pm2_5,pm10",
        "timezone": "Asia/Shanghai",
    }

    executor = ThreadPoolExecutor(max_workers=2)
    weather_future = executor.submit(
        request_json, WEATHER_URL, weather_params, 10.0, 1)
    air_future = executor.submit(
        request_json, AIR_URL, air_params, 5.0, 1)
    weather = None
    weather_error = None
    try:
        weather = weather_future.result(timeout=12.0)
    except Exception as exc:  # noqa: BLE001
        weather_error = exc
    if weather is None:
        executor.shutdown(wait=False, cancel_futures=True)
        errors = [short_error(weather_error)]
        for name, fetcher in (("wttr.in", fetch_wttr_payload),
                              ("7Timer", fetch_7timer_payload)):
            try:
                payload = fetcher()
                payload["open_meteo_error"] = short_error(weather_error)
                return payload
            except Exception as fallback_exc:  # noqa: BLE001
                errors.append(f"{name}：{short_error(fallback_exc)}")
        raise RuntimeError("所有天气源均失败：" + "；".join(errors))

    air = None
    air_error = None
    try:
        air = air_future.result(timeout=2.0)
    except Exception as exc:  # noqa: BLE001
        air_error = short_error(exc)
    executor.shutdown(wait=False, cancel_futures=True)
    return {
        "weather": weather,
        "air": air,
        "air_error": air_error,
        "source": "open-meteo",
        "fetched_at": datetime.now().astimezone().isoformat(timespec="seconds"),
    }


# --------------------------------------------------------------------------- #
# 主窗口
# --------------------------------------------------------------------------- #

class WeatherWidget:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.config = self._load_config()
        self._theme = apply_theme(self.config.get("theme", "deep"))
        self.payload: dict | None = None
        self.error: str | None = None
        self.error_detail: str | None = None
        self.loading = False
        self._closed = False
        self._drag: tuple[int, int, int, int] | None = None
        self._moved = False
        self._hover: str | None = None
        self._timer_id: str | None = None
        self._pulse_on = True
        self._bottom = bool(self.config.get("bottom", True))
        self._hwnd: int | None = None
        self._bottom_tick_id: str | None = None
        self._visible_tick_id: str | None = None
        self._last_desktop_check = 0.0
        self._desktop_block_reason = None
        self._desktop_mode = self._desktop_is_clear()
        self._menu_open = False
        self._schedule_key = None
        self._schedule_generating = False
        self._last_position = None
        try:
            self._user32 = ctypes.WinDLL("user32", use_last_error=True)
            self._user32.IsIconic.argtypes = [ctypes.c_void_p]
            self._user32.IsIconic.restype = ctypes.c_bool
            self._user32.ShowWindow.argtypes = [ctypes.c_void_p, ctypes.c_int]
        except OSError:
            self._user32 = None
        try:
            opacity = float(self.config.get("opacity", 1.0))
        except (TypeError, ValueError):
            opacity = 1.0
        self._opacity = max(0.5, min(1.0, opacity))
        self._opacity_values = (100, 90, 80, 70, 60, 50)

        cached = self._load_cache()
        if cached:
            self.payload = cached

        self._setup_window()
        self._setup_fonts()
        self._build_canvas()
        self._build_menu()
        self._bind_events()
        self._render()

        self.root.after(160, self.refresh)
        self.root.after(1800, self._pulse)
        self.root.after(120, self._apply_zorder)
        self.root.after(700, self._bottom_tick)
        self.root.after(100, self._keep_visible)
        self.root.after(80, self._apply_background_style)
        self.root.after(1500, self._schedule_highlight_tick)
        self._last_position = (self.root.winfo_x(), self.root.winfo_y())
        self.root.after(1000, self._position_tick)

    # ------------------------------------------------------------------ 窗口
    def _setup_window(self) -> None:
        self.root.title(APP_NAME)
        self.root.overrideredirect(True)
        try:
            self.root.attributes("-toolwindow", True)
        except tk.TclError:
            pass
        self.root.configure(bg=BG_TOP)
        self.root.attributes("-topmost", False)
        self.root.attributes("-alpha", self._opacity)
        self.root.resizable(False, False)

        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        x = self.config.get("x")
        y = self.config.get("y")
        if not isinstance(x, int) or not isinstance(y, int):
            x = screen_w - WIDTH - 34
            y = 88
        x = max(0, min(x, max(0, screen_w - 60)))
        y = max(0, min(y, max(0, screen_h - 60)))
        if y + HEIGHT > screen_h:
            y = max(0, screen_h - HEIGHT - 24)
        self.root.geometry(f"{WIDTH}x{HEIGHT}+{x}+{y}")
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        _log(f"window geometry +{x}+{y}")

    def _apply_background_style(self) -> None:
        """隐藏任务栏按钮和 Alt+Tab 条目，作为后台桌面组件运行。"""
        if self._closed or os.name != "nt":
            return
        try:
            user32 = ctypes.WinDLL("user32", use_last_error=True)
            get_long = user32.GetWindowLongW
            get_long.argtypes = [ctypes.c_void_p, ctypes.c_int]
            get_long.restype = ctypes.c_long
            set_long = user32.SetWindowLongW
            set_long.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_long]
            set_long.restype = ctypes.c_long
            set_pos = user32.SetWindowPos
            set_pos.argtypes = [ctypes.c_void_p, ctypes.c_void_p,
                                ctypes.c_int, ctypes.c_int, ctypes.c_int,
                                ctypes.c_int, ctypes.c_uint]
            hwnd = self._get_hwnd()
            style = get_long(hwnd, -20)  # GWL_EXSTYLE
            new_style = (style | 0x00000080) & ~0x00040000
            if new_style != style:
                set_long(hwnd, -20, new_style)
            # SWP_FRAMECHANGED | NOMOVE | NOSIZE | NOZORDER | NOACTIVATE
            set_pos(hwnd, 0, 0, 0, 0, 0, 0x0037)
            _log("background style applied")
        except Exception:
            _log("background style failed:\n" + traceback.format_exc())

    def _get_hwnd(self) -> int:
        if self._hwnd is None:
            user32 = ctypes.WinDLL("user32", use_last_error=True)
            get_parent = user32.GetParent
            get_parent.argtypes = [ctypes.c_void_p]
            get_parent.restype = ctypes.c_void_p
            self._hwnd = int(get_parent(self.root.winfo_id())
                             or self.root.winfo_id())
        return self._hwnd

    @staticmethod
    def _foreground_info() -> tuple[int, str, str]:
        if os.name != "nt":
            return 0, "", ""
        try:
            user32 = ctypes.WinDLL("user32", use_last_error=True)
            get_foreground = user32.GetForegroundWindow
            get_foreground.restype = ctypes.c_void_p
            fg = int(get_foreground() or 0)
            cls = ctypes.create_unicode_buffer(128)
            user32.GetClassNameW.argtypes = [ctypes.c_void_p,
                                             ctypes.c_wchar_p, ctypes.c_int]
            user32.GetClassNameW(fg, cls, 128)
            title = ctypes.create_unicode_buffer(256)
            user32.GetWindowTextW.argtypes = [ctypes.c_void_p,
                                              ctypes.c_wchar_p, ctypes.c_int]
            user32.GetWindowTextW(fg, title, 256)
            return fg, cls.value, title.value
        except (OSError, ValueError):
            return 0, "", ""

    def _foreground_is_app(self) -> bool:
        fg, fg_cls, fg_title = self._foreground_info()
        if not fg or self._hwnd is None or fg == self._hwnd:
            return False
        return (fg_cls not in ("WorkerW", "Progman", "Shell_TrayWnd")
                and not fg_title.strip().lower().startswith("dsh-pet"))

    def _note_desktop_block(self, reason: str) -> None:
        if reason != self._desktop_block_reason:
            self._desktop_block_reason = reason
            _log(f"desktop blocked: {reason}")

    def _desktop_is_clear(self) -> bool:
        """桌面上是否没有正在显示的普通应用窗口。"""
        if os.name != "nt":
            return False
        fg, fg_cls, fg_title = self._foreground_info()
        if fg and self._hwnd is not None and fg != self._hwnd:
            if (fg_cls not in ("WorkerW", "Progman", "Shell_TrayWnd")
                    and not fg_title.strip().lower().startswith("dsh-pet")):
                # 任何普通应用在前台，立即视为“非桌面”。
                self._note_desktop_block(
                    f"foreground {fg_cls} {fg_title!r}")
                return False
        try:
            user32 = ctypes.WinDLL("user32", use_last_error=True)
            dwmapi = ctypes.WinDLL("dwmapi", use_last_error=True)
            enum_windows = user32.EnumWindows
            enum_proc = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p,
                                           ctypes.c_void_p)
            get_class = user32.GetClassNameW
            get_class.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p,
                                  ctypes.c_int]
            get_text = user32.GetWindowTextW
            get_text.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p,
                                 ctypes.c_int]
            is_visible = user32.IsWindowVisible
            is_visible.argtypes = [ctypes.c_void_p]
            is_visible.restype = ctypes.c_bool
            is_iconic = user32.IsIconic
            is_iconic.argtypes = [ctypes.c_void_p]
            is_iconic.restype = ctypes.c_bool
            dwm_get = dwmapi.DwmGetWindowAttribute
            dwm_get.argtypes = [ctypes.c_void_p, ctypes.c_uint,
                                ctypes.c_void_p, ctypes.c_uint]
            get_rect = user32.GetWindowRect
            get_rect.argtypes = [ctypes.c_void_p, ctypes.POINTER(WindowRect)]

            screen_w = self.root.winfo_screenwidth()
            screen_h = self.root.winfo_screenheight()
            skip_classes = {
                "WorkerW", "Progman", "Shell_TrayWnd", "TrayNotifyWnd",
                "Shell_SecondaryTrayWnd", "tooltips_class32",
                "ForegroundStaging", "NativeHWNDHost",
                "TaskListThumbnailWnd", "NotifyIconOverflowWindow",
                "SystemTray_Main", "MSCTFIME UI", "IME",
                "Windows.UI.Core.CoreWindow", "DummyDWMListenerWindow",
                "EdgeUiInputTopWndClass", "NarratorHelperWindow",
            }
            rows = []

            def callback(hwnd, _lparam):
                if not is_visible(hwnd):
                    return True
                cls = ctypes.create_unicode_buffer(128)
                get_class(hwnd, cls, 128)
                title = ctypes.create_unicode_buffer(256)
                get_text(hwnd, title, 256)
                rect = WindowRect()
                get_rect(hwnd, ctypes.byref(rect))
                cloaked = ctypes.c_int(0)
                dwm_get(hwnd, 14, ctypes.byref(cloaked),
                        ctypes.sizeof(cloaked))
                rows.append({
                    "hwnd": int(hwnd),
                    "cls": cls.value,
                    "text": title.value.strip(),
                    "iconic": bool(is_iconic(hwnd)),
                    "rect": (rect.left, rect.top, rect.right, rect.bottom),
                    "cloaked": bool(cloaked.value),
                })
                return True

            enum_windows(enum_proc(callback), None)

            # 找到 z 序中第一个可见的全屏 WorkerW/Progman，也就是壁纸层。
            anchor_index = None
            for i, row in enumerate(rows):
                if row["cls"] not in ("WorkerW", "Progman"):
                    continue
                left, top, right, bottom = row["rect"]
                if ((right - left) >= screen_w * 0.75
                        and (bottom - top) >= screen_h * 0.75):
                    anchor_index = i
                    break
            if anchor_index is None:
                self._note_desktop_block("no wallpaper anchor")
                return False

            # 只有排在壁纸层“上方”的窗口才算遮挡；Win+D 后应用会被压到壁纸层下面。
            for row in rows[:anchor_index]:
                if self._hwnd is not None and row["hwnd"] == self._hwnd:
                    continue
                if row["iconic"] or row["cloaked"]:
                    continue
                if row["cls"] in skip_classes:
                    continue
                text = row["text"]
                if text.lower().startswith("dsh-pet"):
                    continue
                if row["cls"] == "TkTopLevel" and text == APP_NAME:
                    continue
                left, top, right, bottom = row["rect"]
                area = max(0, right - left) * max(0, bottom - top)
                if not text and area < screen_w * screen_h * 0.01:
                    continue
                self._note_desktop_block(
                    f"window above wallpaper {row['cls']} {text!r}")
                return False

            self._desktop_block_reason = None
            return True
        except Exception:
            _log("desktop check failed:\n" + traceback.format_exc())
            return False

    def _apply_zorder(self) -> None:
        """桌面干净时浮到最前（壁纸之上）；有应用时压到应用下面。"""
        if (self._closed or not self._bottom or self._drag is not None
                or self._menu_open or os.name != "nt"):
            return
        try:
            user32 = ctypes.WinDLL("user32", use_last_error=True)
            set_pos = user32.SetWindowPos
            set_pos.argtypes = [
                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_int, ctypes.c_int,
                ctypes.c_int, ctypes.c_int, ctypes.c_uint,
            ]
            set_pos.restype = ctypes.c_bool
            get_long = user32.GetWindowLongW
            get_long.argtypes = [ctypes.c_void_p, ctypes.c_int]
            get_long.restype = ctypes.c_long
            set_long = user32.SetWindowLongW
            set_long.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_long]
            set_long.restype = ctypes.c_long

            hwnd = self._get_hwnd()
            style = get_long(hwnd, -20)  # GWL_EXSTYLE
            if style & 0x00000008:       # WS_EX_TOPMOST
                set_long(hwnd, -20, style & ~0x00000008)

            if self._desktop_mode:
                # Win+D 后壁纸层可能是 topmost，必须临时置顶才看得到。
                set_pos(hwnd, ctypes.c_void_p(-1), 0, 0, 0, 0, 0x0013)
            else:
                # 有应用窗口时退到最底层（壁纸之后），绝不遮挡应用。
                set_pos(hwnd, 1, 0, 0, 0, 0, 0x0013)  # HWND_BOTTOM
        except Exception:
            _log("zorder failed:\n" + traceback.format_exc())

    def _update_desktop_mode(self) -> None:
        if self._menu_open:
            return
        desktop = self._desktop_is_clear()
        if desktop != self._desktop_mode:
            self._desktop_mode = desktop
            _log(f"desktop mode={desktop}")
            self._apply_zorder()

    def _keep_visible(self) -> None:
        """Win+D 会最小化/压住桌面组件；恢复并重新放到桌面层。"""
        if self._closed:
            return
        if self._bottom and os.name == "nt":
            try:
                if not self._menu_open:
                    now = time.monotonic()
                    # 应用切换用轻量前台检查，完整 z 序扫描降到每秒一次。
                    if self._desktop_mode and self._foreground_is_app():
                        self._desktop_mode = False
                        self._note_desktop_block("foreground application")
                        self._apply_zorder()
                    elif now - self._last_desktop_check >= 1.0:
                        self._last_desktop_check = now
                        self._update_desktop_mode()
                    hwnd = self._get_hwnd()
                    if (self._user32 is not None
                            and self._user32.IsIconic(hwnd)):
                        # SW_SHOWNOACTIVATE：恢复显示，但不抢当前焦点。
                        self._user32.ShowWindow(hwnd, 4)
                        if self._user32.IsIconic(hwnd):
                            self._user32.ShowWindow(hwnd, 9)
                        self._apply_zorder()
            except Exception:
                _log("keep-visible failed:\n" + traceback.format_exc())
        self._visible_tick_id = self.root.after(200, self._keep_visible)

    def _bottom_tick(self) -> None:
        if self._closed:
            return
        # 只定期重申层级；桌面状态检测由 _keep_visible 以较低频率完成。
        if self._bottom and self._drag is None and not self._menu_open:
            self._apply_zorder()
        self._bottom_tick_id = self.root.after(2500, self._bottom_tick)

    def _setup_fonts(self) -> None:
        families = set(tkfont.families(self.root))
        ui = next(
            (name for name in (
                "Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC",
                "Noto Sans CJK SC", "SimHei",
            ) if name in families),
            "TkDefaultFont",
        )
        num = next(
            (name for name in ("Segoe UI Light", "Segoe UI", "Arial")
             if name in families),
            "TkDefaultFont",
        )
        sym = next(
            (name for name in ("Segoe UI Symbol", "Segoe UI", "Arial")
             if name in families),
            "TkDefaultFont",
        )

        def font(family: str, size: int, weight: str = "normal") -> tkfont.Font:
            return tkfont.Font(root=self.root, family=family, size=size,
                               weight=weight)

        self.f = {
            "city": font(ui, 12, "bold"),
            "sub": font(ui, 8),
            "temp": font(num, 52),
            "degree": font(num, 23),
            "cond": font(ui, 14, "bold"),
            "small": font(ui, 9),
            "tiny": font(ui, 8),
            "stat_value": font(ui, 15, "bold"),
            "stat_label": font(ui, 8),
            "section": font(ui, 10, "bold"),
            "hour_time": font(ui, 8),
            "hour_temp": font(ui, 10, "bold"),
            "hour_rain": font(ui, 7),
            "day_name": font(ui, 10),
            "day_cond": font(ui, 9),
            "day_temp": font(ui, 10),
            "day_rain": font(ui, 8),
            "footer": font(ui, 8),
            "button": font(sym, 14),
            "close": font(sym, 10),
            "menu": font(ui, 9),
        }

    def _build_canvas(self) -> None:
        self.canvas = tk.Canvas(
            self.root, width=WIDTH, height=HEIGHT, bg=BG_TOP,
            highlightthickness=0, bd=0,
        )
        self.canvas.pack(fill="both", expand=True)

    def _build_menu(self) -> None:
        self.menu = tk.Menu(
            self.root, tearoff=0, font=self.f["menu"],
            bg=MENU_BG, fg=MENU_FG, activebackground=MENU_ACTIVE,
            activeforeground=MENU_ACTIVE_FG, bd=0, relief="flat",
        )
        self.menu.add_command(label="刷新天气        Ctrl+R",
                              command=lambda: self.refresh(manual=True))
        self.menu.add_command(label="", command=self._toggle_bottom)
        self.menu.add_command(label="", command=self._toggle_startup)

        self.opacity_menu = tk.Menu(
            self.menu, tearoff=0, font=self.f["menu"],
            bg=MENU_BG, fg=MENU_FG, activebackground=MENU_ACTIVE,
            activeforeground=MENU_ACTIVE_FG, bd=0, relief="flat",
        )
        for pct in self._opacity_values:
            self.opacity_menu.add_command(
                label=f"{pct}%",
                command=lambda value=pct: self._set_opacity(value),
            )
        self.menu.add_cascade(label="透明度", menu=self.opacity_menu)

        self.schedule_menu = tk.Menu(
            self.menu, tearoff=0, font=self.f["menu"],
            bg=MENU_BG, fg=MENU_FG, activebackground=MENU_ACTIVE,
            activeforeground=MENU_ACTIVE_FG, bd=0, relief="flat",
        )
        self.schedule_menu.add_command(
            label="当前：内置课表", state="disabled")
        self.schedule_menu.add_command(
            label="自动使用下载目录最新 高二课表*.XLS",
            command=self._toggle_auto_download)
        self.schedule_menu.add_command(
            label="设为当前课表壁纸",
            command=self._set_schedule_wallpaper)
        self.schedule_menu.add_command(
            label="选择课表源文件…",
            command=self._choose_schedule_source)
        self.schedule_menu.add_command(
            label="使用内置课表",
            command=self._use_builtin_schedule)
        self.schedule_menu.add_separator()
        self.schedule_menu.add_command(
            label="恢复原壁纸",
            command=self._restore_original_wallpaper)
        self.menu.add_cascade(label="课表壁纸", menu=self.schedule_menu)

        self.theme_menu = tk.Menu(
            self.menu, tearoff=0, font=self.f["menu"],
            bg=MENU_BG, fg=MENU_FG, activebackground=MENU_ACTIVE,
            activeforeground=MENU_ACTIVE_FG, bd=0, relief="flat",
        )
        for key, palette in THEMES.items():
            self.theme_menu.add_command(
                label=palette["label"],
                command=lambda value=key: self._set_theme(value))
        self.menu.add_cascade(label="颜色主题", menu=self.theme_menu)

        self.menu.add_command(label="记住当前位置",
                              command=self._remember_position)
        self.menu.add_separator()
        self.menu.add_command(label="关于", command=self._show_about)
        self.menu.add_command(label="退出", command=self._on_close)
        self.menu.bind("<Unmap>", self._menu_closed, add="+")

    def _bind_events(self) -> None:
        self.canvas.bind("<ButtonPress-1>", self._on_press)
        self.canvas.bind("<B1-Motion>", self._on_motion)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)
        self.canvas.bind("<Motion>", self._on_hover)
        self.canvas.bind("<Button-3>", self._show_menu)
        self.root.bind("<Control-r>", lambda _event: self.refresh(manual=True))
        self.root.bind("<Control-q>", lambda _event: self._on_close())

    # ------------------------------------------------------------------ 交互
    def _on_press(self, event: tk.Event) -> None:
        self.root.focus_force()
        tags = self.canvas.gettags("current")
        if "btn_refresh" in tags:
            self.refresh(manual=True)
            return
        if "btn_close" in tags:
            self._on_close()
            return
        self._drag = (
            event.x_root, event.y_root,
            self.root.winfo_x(), self.root.winfo_y(),
        )
        self._moved = False

    def _on_motion(self, event: tk.Event) -> None:
        if self._drag is None:
            return
        sx, sy, wx, wy = self._drag
        dx, dy = event.x_root - sx, event.y_root - sy
        if not self._moved and abs(dx) + abs(dy) < 4:
            return
        self._moved = True
        self.root.geometry(f"+{wx + dx}+{wy + dy}")

    def _on_release(self, _event: tk.Event) -> None:
        if self._drag is not None and self._moved:
            self._save_config()
        self._drag = None
        self._moved = False
        self._apply_zorder()

    def _on_hover(self, _event: tk.Event) -> None:
        if self._drag is not None:
            return
        tags = self.canvas.gettags("current")
        hover = None
        if "btn_refresh" in tags:
            hover = "refresh"
        elif "btn_close" in tags:
            hover = "close"
        if hover == self._hover:
            return
        self._hover = hover
        self.canvas.configure(cursor="hand2" if hover else "")
        refresh_bg = BUTTON_HOVER if hover == "refresh" else BUTTON_BG
        close_bg = CLOSE_HOVER if hover == "close" else BUTTON_BG
        self.canvas.itemconfigure("refresh_bg", fill=refresh_bg)
        self.canvas.itemconfigure("close_bg", fill=close_bg)
        self.canvas.itemconfigure(
            "refresh_icon", fill=ACCENT if hover == "refresh" else MUTED)
        self.canvas.itemconfigure(
            "close_icon", fill=CLOSE_ICON if hover == "close" else MUTED)

    def _show_menu(self, event: tk.Event) -> None:
        try:
            self.menu.entryconfigure(
                1, label="取消始终置底" if self._bottom else "始终置于底层")
            self.menu.entryconfigure(
                2, label="关闭开机自启动" if self._startup_enabled()
                else "开机自动启动")
            self.menu.entryconfigure(
                3, label=f"透明度（{int(round(self._opacity * 100))}%）")
            current = int(round(self._opacity * 100))
            for i, pct in enumerate(self._opacity_values):
                mark = "✓ " if pct == current else "   "
                self.opacity_menu.entryconfigure(i, label=f"{mark}{pct}%")
            active = False
            if schedule_wallpaper is not None:
                try:
                    current_wallpaper = (
                        schedule_wallpaper.get_current_wallpaper())
                    if current_wallpaper:
                        active = (Path(current_wallpaper).resolve()
                                  == schedule_wallpaper.WALLPAPER_PATH.resolve())
                except (OSError, ValueError):
                    active = False
            self.menu.entryconfigure(
                4, label="课表壁纸（已设置）" if active else "课表壁纸")
            source = self._schedule_source_path()
            auto = self._auto_download_enabled()
            downloads = (schedule_wallpaper.find_download_xls()
                         if auto and schedule_wallpaper is not None else [])
            self.schedule_menu.entryconfigure(
                0, label=("下载目录最新：" if downloads else "当前：")
                + (source.name or "内置课表"))
            self.schedule_menu.entryconfigure(
                1, label=("✓ 自动使用下载目录最新 高二课表*.XLS" if auto
                          else "   自动使用下载目录最新 高二课表*.XLS"))
            self.schedule_menu.entryconfigure(
                4, state="normal" if self.config.get("schedule_source")
                else "disabled")
            self.schedule_menu.entryconfigure(
                6, state="normal" if self.config.get("original_wallpaper")
                else "disabled")
            for i, key in enumerate(THEMES):
                mark = "✓ " if key == self._theme else "   "
                self.theme_menu.entryconfigure(
                    i, label=f"{mark}{THEMES[key]['label']}")
            self.menu.entryconfigure(
                5, label=f"颜色主题（{THEMES[self._theme]['label']}）")
        except Exception:
            _log("menu config failed:\n" + traceback.format_exc())
        self._menu_open = True
        self.root.lift()
        try:
            self.menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.menu.grab_release()
        # 某些 Tk 版本不会触发 <Unmap>，兜底恢复层级。
        self.root.after(30_000, self._menu_closed)

    def _menu_closed(self, _event=None) -> None:
        if not self._menu_open:
            return
        self._menu_open = False
        self.root.after(120, self._apply_zorder)

    def _set_theme(self, key: str) -> None:
        self._theme = apply_theme(key)
        self.config["theme"] = self._theme
        self.root.configure(bg=BG_TOP)
        self.canvas.configure(bg=BG_TOP)
        for menu in (self.menu, self.opacity_menu, self.schedule_menu,
                     self.theme_menu):
            menu.configure(bg=MENU_BG, fg=MENU_FG,
                           activebackground=MENU_ACTIVE,
                           activeforeground=MENU_ACTIVE_FG)
        self._render()
        self._save_config()
        _log(f"theme={self._theme}")

    def _set_opacity(self, percent: int) -> None:
        value = max(0.5, min(1.0, percent / 100.0))
        self._opacity = value
        try:
            self.root.attributes("-alpha", value)
        except tk.TclError:
            pass
        self.config["opacity"] = value
        _log(f"opacity={percent}%")
        self._save_config()

    def _toggle_bottom(self) -> None:
        self._bottom = not self._bottom
        self.config["bottom"] = self._bottom
        self.config.pop("topmost", None)
        if self._bottom:
            self.root.attributes("-topmost", False)
            self._apply_zorder()
        else:
            self.root.attributes("-topmost", False)
            self.root.lift()
            self.root.focus_force()
        self._save_config()

    def _schedule_wallpaper_active(self) -> bool:
        if schedule_wallpaper is None:
            return False
        try:
            current = schedule_wallpaper.get_current_wallpaper()
            return bool(current) and (Path(current).resolve()
                                      == schedule_wallpaper.WALLPAPER_PATH.resolve())
        except (OSError, ValueError):
            return False

    def _schedule_highlight_tick(self) -> None:
        if self._closed:
            return
        if (schedule_wallpaper is not None
                and not self._schedule_generating
                and self._schedule_wallpaper_active()):
            source = self._schedule_source_path()
            self._schedule_generating = True
            threading.Thread(target=self._highlight_worker,
                             args=(source,), daemon=True).start()
        self.root.after(60_000, self._schedule_highlight_tick)

    def _highlight_worker(self, source: Path) -> None:
        try:
            info = schedule_wallpaper.next_class_for_source(source)
            key = schedule_wallpaper.highlight_key(info)
            if key == self._schedule_key:
                self._ui_call(self._finish_highlight_worker)
                return
            png = schedule_wallpaper.generate_wallpaper(source)
        except Exception:
            _log("highlight update failed:\n" + traceback.format_exc())
            self._ui_call(self._finish_highlight_worker)
            return
        self._ui_call(self._apply_highlight_worker, png, key)

    def _finish_highlight_worker(self) -> None:
        self._schedule_generating = False

    def _apply_highlight_worker(self, png: Path, key: tuple) -> None:
        try:
            self._apply_schedule_wallpaper_image(png)
            self._schedule_key = key
            _log(f"highlight updated: {key}")
        except Exception:
            _log("highlight apply failed:\n" + traceback.format_exc())
        finally:
            self._schedule_generating = False

    def _auto_download_enabled(self) -> bool:
        return bool(self.config.get("auto_download_latest", True))

    def _configured_source_path(self) -> Path:
        if schedule_wallpaper is None:
            return Path(".")
        configured = self.config.get("schedule_source")
        if configured:
            path = Path(configured)
            if path.exists():
                return path
        return schedule_wallpaper.DEFAULT_XLS

    def _schedule_source_path(self) -> Path:
        if schedule_wallpaper is None:
            return Path(".")
        if self._auto_download_enabled():
            downloads = schedule_wallpaper.find_download_xls()
            if downloads:
                return downloads[0]
        return self._configured_source_path()

    def _apply_schedule_wallpaper_image(self, png: Path) -> None:
        current = schedule_wallpaper.get_current_wallpaper()
        current_path = Path(current).resolve() if current else None
        generated_path = png.resolve()
        if (not self.config.get("original_wallpaper")
                and current_path != generated_path):
            style, tile = schedule_wallpaper.get_wallpaper_style()
            self.config["original_wallpaper"] = current
            self.config["original_wallpaper_style"] = style
            self.config["original_wallpaper_tile"] = tile
        if not schedule_wallpaper.set_wallpaper(png):
            raise RuntimeError("Windows 没有接受壁纸设置")
        self.config["schedule_wallpaper"] = str(png)
        self._save_config()
        _log("schedule wallpaper set")

    def _remember_auto_source(self, source: Path) -> Path:
        """把下载目录里选中的最新文件复制到 assets，避免源文件被清理。"""
        asset_dir = APP_DIR / "assets"
        asset_dir.mkdir(parents=True, exist_ok=True)
        saved = asset_dir / "custom_schedule.xls"
        try:
            shutil.copy2(source, saved)
        except OSError:
            _log("copy auto schedule failed:\n" + traceback.format_exc())
            return source
        self.config["schedule_source"] = str(saved)
        self._save_config()
        return saved

    def _set_schedule_wallpaper(self) -> None:
        if schedule_wallpaper is None:
            messagebox.showerror(
                "课表壁纸",
                "课表壁纸组件加载失败。\n\n"
                f"{_SCHEDULE_IMPORT_ERROR or '缺少 Pillow 或 xlrd'}",
                parent=self.root)
            return
        try:
            used_source = None
            png = None
            if self._auto_download_enabled():
                for candidate in schedule_wallpaper.find_download_xls():
                    try:
                        png = schedule_wallpaper.generate_wallpaper(candidate)
                        used_source = candidate
                        _log(f"auto schedule source: {candidate}")
                        break
                    except Exception:
                        _log(f"skip invalid schedule: {candidate}\n"
                             + traceback.format_exc())
            if png is None:
                used_source = self._configured_source_path()
                png = schedule_wallpaper.generate_wallpaper(used_source)
            if (self._auto_download_enabled() and used_source is not None
                    and used_source.parent == schedule_wallpaper.get_downloads_dir()):
                used_source = self._remember_auto_source(used_source)
            self._apply_schedule_wallpaper_image(png)
        except Exception as exc:
            _log("schedule wallpaper failed:\n" + traceback.format_exc())
            messagebox.showerror(
                "课表壁纸设置失败",
                f"{exc}\n\n源文件：{self._schedule_source_path()}",
                parent=self.root)

    def _toggle_auto_download(self) -> None:
        value = not self._auto_download_enabled()
        self.config["auto_download_latest"] = value
        self._save_config()
        _log(f"auto download latest={value}")

    def _choose_schedule_source(self) -> None:
        if schedule_wallpaper is None:
            messagebox.showerror("课表壁纸", "课表壁纸组件加载失败。",
                                 parent=self.root)
            return
        selected = filedialog.askopenfilename(
            parent=self.root,
            title="选择课表 Excel 文件",
            filetypes=[("Excel 文件", "*.xls *.xlsx"),
                       ("Excel 97-2003", "*.xls"),
                       ("Excel 工作簿", "*.xlsx"),
                       ("所有文件", "*.*")],
        )
        if not selected:
            return
        source = Path(selected)
        if source.suffix.lower() not in (".xls", ".xlsx"):
            messagebox.showerror("课表壁纸", "请选择 .xls 或 .xlsx 文件。",
                                 parent=self.root)
            return
        try:
            png = schedule_wallpaper.generate_wallpaper(source)
        except Exception as exc:
            _log("custom schedule source failed:\n" + traceback.format_exc())
            messagebox.showerror(
                "无法读取课表",
                f"{exc}\n\n文件：{source}",
                parent=self.root)
            return

        asset_dir = APP_DIR / "assets"
        asset_dir.mkdir(parents=True, exist_ok=True)
        saved = asset_dir / f"custom_schedule{source.suffix.lower()}"
        try:
            shutil.copy2(source, saved)
        except OSError as exc:
            messagebox.showerror("保存课表失败", str(exc), parent=self.root)
            return
        self.config["schedule_source"] = str(saved)
        self.config["auto_download_latest"] = False
        self._save_config()
        try:
            self._apply_schedule_wallpaper_image(png)
        except Exception as exc:
            _log("custom schedule wallpaper failed:\n"
                 + traceback.format_exc())
            messagebox.showerror("课表壁纸设置失败", str(exc),
                                 parent=self.root)

    def _use_builtin_schedule(self) -> None:
        if schedule_wallpaper is None:
            return
        self.config.pop("schedule_source", None)
        self.config["auto_download_latest"] = False
        self._save_config()
        try:
            png = schedule_wallpaper.generate_wallpaper()
            self._apply_schedule_wallpaper_image(png)
        except Exception as exc:
            _log("builtin schedule failed:\n" + traceback.format_exc())
            messagebox.showerror("课表壁纸设置失败", str(exc),
                                 parent=self.root)

    def _restore_original_wallpaper(self) -> None:
        if schedule_wallpaper is None:
            messagebox.showerror("恢复壁纸", "课表壁纸组件加载失败。",
                                 parent=self.root)
            return
        original = self.config.get("original_wallpaper")
        if not original:
            messagebox.showinfo(
                "恢复壁纸",
                "没有保存的原壁纸。\n\n"
                "只有通过本组件设置过课表壁纸后，才能恢复原壁纸。",
                parent=self.root)
            return
        try:
            style = self.config.get("original_wallpaper_style", "6")
            tile = self.config.get("original_wallpaper_tile", "0")
            if not schedule_wallpaper.restore_wallpaper(original, style, tile):
                raise RuntimeError(f"原壁纸文件不存在：{original}")
            _log("original wallpaper restored")
        except Exception as exc:
            _log("restore wallpaper failed:\n" + traceback.format_exc())
            messagebox.showerror("恢复壁纸失败", str(exc), parent=self.root)

    def _show_about(self) -> None:
        messagebox.showinfo(
            f"关于 {APP_NAME}",
            f"{APP_NAME} v{APP_VERSION}\n\n"
            f"地点：山东省青岛市即墨区\n"
            f"坐标：{LATITUDE:.2f}°N, {LONGITUDE:.2f}°E\n"
            "数据：Open-Meteo（天气 + 空气质量）\n\n"
            "左键拖动 · 右键菜单 · Ctrl+R 刷新\n"
            "右键菜单可调整透明度（50%～100%）和颜色主题\n"
            "右键 → 课表壁纸 可将高二9班课表设为桌面壁纸\n"
            "默认始终置于桌面底层，每 10 分钟自动更新。",
            parent=self.root,
        )

    # ------------------------------------------------------------------ 数据
    def refresh(self, manual: bool = False) -> None:
        if self._closed or self.loading:
            return
        if self._timer_id is not None:
            try:
                self.root.after_cancel(self._timer_id)
            except tk.TclError:
                pass
            self._timer_id = None
        self.loading = True
        self.error = None
        self.error_detail = None
        self._render()
        threading.Thread(target=self._fetch_worker, daemon=True).start()

    def _fetch_worker(self) -> None:
        try:
            payload = fetch_weather_payload()
        except Exception as exc:  # noqa: BLE001
            self._ui_call(self._handle_error, exc)
        else:
            self._ui_call(self._handle_data, payload)

    def _ui_call(self, func, *args) -> None:
        if self._closed:
            return
        try:
            self.root.after(0, lambda: func(*args))
        except tk.TclError:
            pass

    def _handle_data(self, payload: dict) -> None:
        if self._closed:
            return
        self.payload = payload
        self.loading = False
        self.error = None
        self.error_detail = None
        self._write_cache(payload)
        self._render()
        self._schedule(REFRESH_MS)

    def _handle_error(self, exc: BaseException) -> None:
        if self._closed:
            return
        self.loading = False
        self.error = short_error(exc)
        self.error_detail = f"{type(exc).__name__}: {exc}"
        if sys.stderr is not None:
            try:
                print(f"[{APP_NAME}] {self.error_detail}", file=sys.stderr)
            except (OSError, ValueError):
                pass
        self._render()
        self._schedule(RETRY_MS)

    def _schedule(self, delay_ms: int) -> None:
        if self._closed:
            return
        if self._timer_id is not None:
            try:
                self.root.after_cancel(self._timer_id)
            except tk.TclError:
                pass
        self._timer_id = self.root.after(delay_ms, self.refresh)

    # ------------------------------------------------------------- 配置/缓存
    def _load_config(self) -> dict:
        try:
            with CONFIG_PATH.open("r", encoding="utf-8-sig") as fh:
                data = json.load(fh)
            return data if isinstance(data, dict) else {}
        except (OSError, ValueError):
            return {}

    def _save_config(self) -> None:
        if self._closed:
            return
        try:
            self.config["x"] = self.root.winfo_x()
            self.config["y"] = self.root.winfo_y()
            self.config["bottom"] = self._bottom
            self.config["opacity"] = self._opacity
            self.config["theme"] = self._theme
            self.config.pop("topmost", None)
            self._last_position = (self.config["x"], self.config["y"])
            DATA_DIR.mkdir(parents=True, exist_ok=True)
            tmp = CONFIG_PATH.with_suffix(".tmp")
            with tmp.open("w", encoding="utf-8") as fh:
                json.dump(self.config, fh, ensure_ascii=False, indent=2)
            os.replace(tmp, CONFIG_PATH)
        except OSError:
            pass

    def _position_tick(self) -> None:
        """拖动或系统移动后自动保存当前位置，启动时恢复。"""
        if self._closed:
            return
        if self._drag is None:
            position = (self.root.winfo_x(), self.root.winfo_y())
            if position != self._last_position:
                self._last_position = position
                self._save_config()
        self.root.after(2000, self._position_tick)

    def _remember_position(self) -> None:
        self._save_config()
        _log(f"position remembered: {self.root.winfo_x()},"
             f"{self.root.winfo_y()}")

    def _load_cache(self) -> dict | None:
        try:
            with CACHE_PATH.open("r", encoding="utf-8-sig") as fh:
                obj = json.load(fh)
            if isinstance(obj, dict) and isinstance(obj.get("payload"), dict):
                payload = obj["payload"]
                if "weather" in payload and "current" in payload["weather"]:
                    return payload
        except (OSError, ValueError):
            pass
        return None

    def _write_cache(self, payload: dict) -> None:
        try:
            DATA_DIR.mkdir(parents=True, exist_ok=True)
            tmp = CACHE_PATH.with_suffix(".tmp")
            with tmp.open("w", encoding="utf-8") as fh:
                json.dump({"version": 1, "payload": payload}, fh,
                          ensure_ascii=False)
            os.replace(tmp, CACHE_PATH)
        except OSError:
            pass

    # ---------------------------------------------------------------- 开机自启
    def _startup_path(self) -> Path | None:
        appdata = os.environ.get("APPDATA")
        if not appdata:
            return None
        return (Path(appdata) / "Microsoft" / "Windows" / "Start Menu"
                / "Programs" / "Startup" / f"{APP_NAME}.vbs")

    def _startup_enabled(self) -> bool:
        path = self._startup_path()
        return bool(path and path.exists())

    def _toggle_startup(self) -> None:
        path = self._startup_path()
        if path is None:
            messagebox.showwarning(APP_NAME, "无法定位 Windows 启动目录。",
                                   parent=self.root)
            return
        try:
            if path.exists():
                path.unlink()
                messagebox.showinfo(APP_NAME, "已关闭开机自动启动。",
                                    parent=self.root)
            else:
                path.parent.mkdir(parents=True, exist_ok=True)
                if FROZEN:
                    target = Path(sys.executable).resolve()
                    content = (
                        'Set sh = CreateObject("WScript.Shell")\r\n'
                        f'sh.CurrentDirectory = '
                        f'{self._vbs_string(str(APP_DIR))}\r\n'
                        f'sh.Run Chr(34) & {self._vbs_string(str(target))} '
                        f'& Chr(34), 0, False\r\n'
                    )
                else:
                    python = Path(os.sys.executable)
                    pythonw = python.with_name("pythonw.exe")
                    if pythonw.exists():
                        python = pythonw
                    script = Path(__file__).resolve()
                    content = (
                        'Set sh = CreateObject("WScript.Shell")\r\n'
                        f'sh.CurrentDirectory = '
                        f'{self._vbs_string(str(APP_DIR))}\r\n'
                        f'sh.Run Chr(34) & {self._vbs_string(str(python))} & '
                        f'Chr(34) & " " & Chr(34) & '
                        f'{self._vbs_string(str(script))} & Chr(34), 0, False\r\n'
                    )
                path.write_text(content, encoding="utf-8")
                messagebox.showinfo(APP_NAME, "已加入开机启动。下次登录 Windows "
                                    "时会自动显示天气。", parent=self.root)
        except OSError as exc:
            messagebox.showerror(APP_NAME, f"设置开机启动失败：\n{exc}",
                                 parent=self.root)

    @staticmethod
    def _vbs_string(value: str) -> str:
        return '"' + value.replace('"', '""') + '"'

    # ------------------------------------------------------------------ 绘制
    def _bg_at(self, y: int) -> str:
        span = max(1, CARD_Y1 - CARD_Y0)
        return mix_color(BG_TOP, BG_BOTTOM, (y - CARD_Y0) / span)

    def _render(self) -> None:
        if self._closed:
            return
        self.canvas.delete("all")
        self._hover = None
        self.canvas.configure(cursor="")
        self._draw_card()
        self._draw_header()
        if self.payload is not None:
            self._draw_data()
        else:
            self._draw_empty()
        self._draw_footer()

    def _draw_card(self) -> None:
        c = self.canvas
        height = CARD_Y1 - CARD_Y0 + 1
        for y in range(CARD_Y0, CARD_Y1 + 1):
            color = mix_color(BG_TOP, BG_BOTTOM, (y - CARD_Y0) / (height - 1))
            c.create_line(CARD_X0, y, CARD_X1, y,
                          fill=color, tags=("card",))

        c.create_rectangle(CARD_X0, CARD_Y0, CARD_X1, CARD_Y1,
                           outline=BORDER, width=1)
        c.create_line(CARD_X0 + 32, CARD_Y0 + 1, CARD_X1 - 32, CARD_Y0 + 1,
                      fill=TOP_HIGHLIGHT, width=1)

    def _draw_header(self) -> None:
        c = self.canvas
        c.create_text(40, 18, text=LOCATION_LABEL, anchor="nw",
                      font=self.f["city"], fill=TEXT)
        c.create_text(40, 40, text="实时天气 · 每 10 分钟刷新", anchor="nw",
                      font=self.f["sub"], fill=DIM)

        c.create_oval(23, 28, 36, 41, fill="#0E3028", outline="",
                      tags=("live_glow",))
        c.create_oval(27, 32, 32, 37, fill=GREEN, outline="",
                      tags=("live_dot",))

        c.create_oval(297, 18, 321, 42, fill=BUTTON_BG, outline="",
                      tags=("btn_refresh", "refresh_bg"))
        c.create_text(309, 30, text="↻", font=self.f["button"], fill=MUTED,
                      tags=("btn_refresh", "refresh_icon"))
        c.create_oval(327, 18, 351, 42, fill=BUTTON_BG, outline="",
                      tags=("btn_close", "close_bg"))
        c.create_text(339, 31, text="✕", font=self.f["close"], fill=MUTED,
                      tags=("btn_close", "close_icon"))

        c.create_line(22, 60, 350, 60, fill=DIVIDER, width=1)

    def _draw_data(self) -> None:
        payload = self.payload or {}
        weather = payload.get("weather") or {}
        current = weather.get("current") or {}
        daily = weather.get("daily") or {}
        hourly = weather.get("hourly") or {}
        air_current = (payload.get("air") or {}).get("current") or {}

        raw_code = current.get("weather_code")
        code = int(raw_code) if raw_code is not None else 3
        is_day = bool(current.get("is_day", 1))
        description = WMO_TEXT.get(code, "多云")
        now = datetime.now()
        hour_index, hour_rows = self._hour_rows(hourly, now)
        today_index = self._today_index(daily, now)

        # 大号温度
        value = current.get("temperature_2m")
        temperature = temp_text(value, "")
        c = self.canvas
        c.create_text(26, 56, text=temperature, anchor="nw",
                      font=self.f["temp"], fill=TEXT)
        width = self.f["temp"].measure(temperature)
        c.create_text(26 + width + 3, 64, text="°", anchor="nw",
                      font=self.f["degree"], fill=TEXT)

        c.create_text(28, 150, text=description, anchor="nw",
                      font=self.f["cond"], fill=TEXT)

        feels = temp_text(current.get("apparent_temperature"))
        rain_prob_now = 0
        if hour_rows:
            rain_prob_now = int(hour_rows[0].get("precip_prob") or 0)
        details = f"体感 {feels}   ·   降水概率 {rain_prob_now}%"
        c.create_text(29, 178, text=details, anchor="nw",
                      font=self.f["small"], fill=MUTED)

        high = daily.get("temperature_2m_max", [])
        low = daily.get("temperature_2m_min", [])
        hi = high[today_index] if today_index < len(high) else None
        lo = low[today_index] if today_index < len(low) else None
        c.create_text(29, 198, text=f"今天  {temp_text(hi)} / {temp_text(lo)}",
                      anchor="nw", font=self.f["small"], fill=DIM)

        # 天气图标
        c.create_oval(250, 62, 342, 154, fill=BADGE_OUTER, outline="")
        c.create_oval(254, 66, 338, 150, fill=BADGE_BG, outline=BADGE_RING,
                      width=1)
        self._draw_icon(296, 108, 62, code, is_day, BADGE_BG)

        self._draw_stats(current, air_current)
        self._draw_hourly(hour_rows)
        self._draw_daily(daily, today_index)

    def _draw_empty(self) -> None:
        c = self.canvas
        c.create_text(26, 56, text="--", anchor="nw",
                      font=self.f["temp"], fill=EMPTY_TEXT)
        c.create_text(28, 150, text="正在获取天气", anchor="nw",
                      font=self.f["cond"], fill=TEXT)
        c.create_text(29, 178, text=LOCATION_LABEL, anchor="nw",
                      font=self.f["small"], fill=MUTED)
        c.create_text(29, 198, text="青岛市即墨区 · 实时天气", anchor="nw",
                      font=self.f["small"], fill=DIM)
        c.create_oval(250, 62, 342, 154, fill=BADGE_OUTER, outline="")
        c.create_oval(254, 66, 338, 150, fill=BADGE_BG, outline=BADGE_RING,
                      width=1)
        self._draw_icon(296, 108, 62, 3, True, BADGE_BG)

        self._stat_panel()
        self._draw_section_title("未来 6 小时", 286, "逐小时")
        c.create_line(22, 304, 350, 304, fill=DIVIDER, width=1)
        for i in range(6):
            cx = 51 + i * 54
            c.create_text(cx, 322, text="--", font=self.f["hour_time"],
                          fill=FAINT, anchor="center")
            c.create_text(cx, 358, text="--°", font=self.f["hour_temp"],
                          fill=EMPTY2, anchor="center")
        self._draw_section_title("未来 4 天", 394, "最高 / 最低")
        c.create_line(22, 414, 350, 414, fill=DIVIDER, width=1)
        for i, label in enumerate(("今天", "明天", "--", "--")):
            y = 436 + i * 31
            c.create_text(24, y, text=label, font=self.f["day_name"],
                          fill=DIM, anchor="w")
            c.create_text(214, y, text="--", font=self.f["day_rain"],
                          fill=FAINT, anchor="w")
            c.create_text(320, y, text="--°", font=self.f["day_temp"],
                          fill=EMPTY2, anchor="e")
            c.create_text(352, y, text="--°", font=self.f["day_temp"],
                          fill=EMPTY2, anchor="e")

    def _stat_panel(self) -> None:
        c = self.canvas
        x0, y0, x1, y1 = 18, 214, 354, 276
        c.create_rectangle(x0, y0, x1, y1, fill=PANEL,
                           outline=PANEL_LINE, width=1)
        c.create_line(130, y0 + 12, 130, y1 - 12, fill=PANEL_LINE)
        c.create_line(242, y0 + 12, 242, y1 - 12, fill=PANEL_LINE)

    def _draw_stats(self, current: dict, air_current: dict) -> None:
        self._stat_panel()
        c = self.canvas
        humidity = current.get("relative_humidity_2m")
        wind_speed = current.get("wind_speed_10m")
        wind_dir = wind_direction(current.get("wind_direction_10m"))
        aqi_value = air_current.get("us_aqi")
        aqi_text, aqi_color = aqi_level(aqi_value)

        values = (
            (74, "41%" if humidity is None else f"{int(round(humidity))}%",
             TEXT, "相对湿度"),
            (186, "--" if wind_speed is None else f"{wind_speed:.1f}",
             TEXT, f"{wind_dir} · km/h"),
            (298, aqi_text, aqi_color,
             "AQI" if aqi_value is None else f"AQI {int(round(aqi_value))}"),
        )
        for cx, value, color, label in values:
            c.create_text(cx, 233, text=value, font=self.f["stat_value"],
                          fill=color, anchor="center")
            c.create_text(cx, 256, text=label, font=self.f["stat_label"],
                          fill=DIM, anchor="center")

    def _draw_section_title(self, title: str, y: int, right: str) -> None:
        c = self.canvas
        c.create_text(24, y, text=title, anchor="nw",
                      font=self.f["section"], fill=TEXT)
        c.create_text(348, y + 1, text=right, anchor="ne",
                      font=self.f["tiny"], fill=DIM)

    def _draw_hourly(self, rows: list[dict]) -> None:
        c = self.canvas
        self._draw_section_title("未来 6 小时", 286, "逐小时")
        c.create_line(22, 304, 350, 304, fill=DIVIDER, width=1)
        if not rows:
            return
        for i, row in enumerate(rows):
            cx = 51 + i * 54
            c.create_text(cx, 318, text=row["label"], anchor="center",
                          font=self.f["hour_time"],
                          fill=ACCENT if i == 0 else MUTED)
            bg = self._bg_at(316)
            self._draw_icon(cx, 340, 28, row["code"], row["is_day"], bg)
            c.create_text(cx, 362, text=temp_text(row["temp"]), anchor="center",
                          font=self.f["hour_temp"], fill=TEXT)
            probability = row.get("precip_prob")
            if probability is not None and probability >= 20:
                c.create_text(cx, 375, text=f"{int(round(probability))}%",
                              anchor="center", font=self.f["hour_rain"],
                              fill=BLUE)

    def _draw_daily(self, daily: dict, today_index: int) -> None:
        c = self.canvas
        self._draw_section_title("未来 4 天", 394, "最高 / 最低")
        c.create_line(22, 414, 350, 414, fill=DIVIDER, width=1)
        dates = daily.get("time") or []
        codes = daily.get("weather_code") or []
        highs = daily.get("temperature_2m_max") or []
        lows = daily.get("temperature_2m_min") or []
        rains = daily.get("precipitation_probability_max") or []

        today = date.today()
        day_count = min(4, max(len(dates), len(codes), len(highs),
                               len(lows), 1))
        for i in range(day_count):
            y = 436 + i * 31
            day_code = int(codes[i]) if i < len(codes) and codes[i] is not None else 3
            try:
                day = date.fromisoformat(dates[i])
            except (ValueError, IndexError):
                day = today + timedelta(days=i)
            if day == today:
                name = "今天"
            elif day == today + timedelta(days=1):
                name = "明天"
            else:
                name = WEEKDAYS[day.weekday()]

            c.create_text(24, y, text=name, anchor="w",
                          font=self.f["day_name"],
                          fill=ACCENT if i == today_index else TEXT)
            self._draw_icon(87, y, 24, day_code, True, self._bg_at(y))
            c.create_text(106, y, text=WMO_TEXT.get(day_code, "多云"),
                          anchor="w", font=self.f["day_cond"], fill=DAY_COND)
            if i < len(rains) and rains[i] is not None:
                rain = int(round(rains[i]))
                c.create_text(212, y, text=f"降水 {rain}%", anchor="w",
                              font=self.f["day_rain"],
                              fill=BLUE if rain >= 40 else DIM)
            c.create_text(320, y, text=temp_text(highs[i] if i < len(highs) else None),
                          anchor="e", font=self.f["day_temp"], fill=TEXT)
            c.create_text(352, y, text=temp_text(lows[i] if i < len(lows) else None),
                          anchor="e", font=self.f["day_temp"], fill=MUTED)
            if i < 3:
                c.create_line(24, y + 16, 348, y + 16, fill=SEP,
                              width=1)

    def _draw_footer(self) -> None:
        c = self.canvas
        c.create_line(22, 552, 350, 552, fill=FOOTER_LINE, width=1)

        if self.loading:
            if self.payload is not None:
                left = f"更新于 {format_update_time(self._fetched_at())} · 更新中"
            else:
                left = "正在连接天气服务…"
            color = AMBER
        elif self.error:
            if self.payload is not None:
                left = f"网络异常 · 上次 {format_update_time(self._fetched_at())}"
            else:
                left = f"{self.error} · 稍后重试"
            color = AMBER
        elif self.payload is not None:
            left = f"更新于 {format_update_time(self._fetched_at())}"
            color = DIM
        else:
            left = "等待更新"
            color = DIM

        c.create_text(24, 567, text=left, anchor="nw",
                      font=self.f["footer"], fill=color)
        source = "wttr.in" if (self.payload or {}).get("source") == "wttr.in" \
            else "Open-Meteo"
        c.create_text(348, 567, text=f"{source} · v{APP_VERSION}",
                      anchor="ne", font=self.f["footer"], fill=FAINT)

    def _fetched_at(self) -> str | None:
        if not self.payload:
            return None
        return self.payload.get("fetched_at")

    # ------------------------------------------------------------ 数据整理
    def _hour_rows(self, hourly: dict, now: datetime) -> tuple[int, list[dict]]:
        times = hourly.get("time") or []
        temps = hourly.get("temperature_2m") or []
        codes = hourly.get("weather_code") or []
        rains = hourly.get("precipitation_probability") or []
        is_days = hourly.get("is_day") or []
        if not times:
            return 0, []

        now_hour = now.replace(minute=0, second=0, microsecond=0)
        start = None
        for i, raw in enumerate(times):
            try:
                moment = datetime.fromisoformat(raw)
            except ValueError:
                continue
            if moment >= now_hour:
                start = i
                break
        if start is None:
            start = max(0, len(times) - 6)

        rows: list[dict] = []
        for i in range(start, min(len(times), start + 6)):
            try:
                moment = datetime.fromisoformat(times[i])
            except ValueError:
                moment = now_hour
            if (moment.date() == now.date() and moment.hour == now.hour
                    and i == start):
                label = "现在"
            else:
                label = f"{moment.hour}时"
            rows.append({
                "label": label,
                "temp": temps[i] if i < len(temps) else None,
                "code": int(codes[i]) if i < len(codes) and codes[i] is not None else 3,
                "is_day": bool(is_days[i]) if i < len(is_days) else True,
                "precip_prob": rains[i] if i < len(rains) else None,
            })
        return start, rows

    @staticmethod
    def _today_index(daily: dict, now: datetime) -> int:
        dates = daily.get("time") or []
        for i, raw in enumerate(dates):
            if raw == now.date().isoformat():
                return i
        return 0

    # ------------------------------------------------------------------ 图标
    def _draw_icon(self, cx: float, cy: float, size: float, code: int,
                   is_day: bool, bg: str) -> None:
        c = self.canvas
        s = size / 64.0
        kind = weather_code_kind(code)

        def x(value: float) -> float:
            return cx + (value - 32) * s

        def y(value: float) -> float:
            return cy + (value - 32) * s

        def line(x0, y0, x1, y1, fill, width=2.0):
            c.create_line(x(x0), y(y0), x(x1), y(y1), fill=fill,
                          width=max(1.0, width * s), capstyle="round")

        def oval(x0, y0, x1, y1, fill, outline=""):
            c.create_oval(x(x0), y(y0), x(x1), y(y1), fill=fill,
                          outline=outline, width=max(1.0, s))

        def sun(sx=32, sy=32, radius=13):
            oval(sx - radius, sy - radius, sx + radius, sy + radius, "#FFC857")
            for degrees in range(0, 360, 45):
                angle = math.radians(degrees)
                r1, r2 = radius + 4, radius + 10
                line(sx + math.cos(angle) * r1, sy + math.sin(angle) * r1,
                     sx + math.cos(angle) * r2, sy + math.sin(angle) * r2,
                     "#FFD77A", 2.4)

        def moon(sx=32, sy=30, radius=14):
            oval(sx - radius, sy - radius, sx + radius, sy + radius, "#E5ECFF")
            oval(sx - radius + 9, sy - radius - 7,
                 sx + radius + 9, sy + radius - 7, bg)
            oval(49, 15, 52, 18, "#AFC8FF")
            oval(55, 25, 57, 27, "#8FADEF")

        def cloud(dx=0.0, dy=3.0, sc=1.0, fill="#DCE7F7",
                  shade="#B7C7DC") -> None:
            def tx(value: float) -> float:
                return cx + ((value - 32) * sc + dx) * s

            def ty(value: float) -> float:
                return cy + ((value - 32) * sc + dy) * s

            def co(x0, y0, x1, y1):
                return tx(x0), ty(y0), tx(x1), ty(y1)

            c.create_rectangle(*co(15, 39, 51, 49), fill=fill, outline="")
            c.create_oval(*co(8, 33, 31, 50), fill=fill, outline="")
            c.create_oval(*co(20, 24, 43, 47), fill=fill, outline="")
            c.create_oval(*co(33, 29, 56, 47), fill=fill, outline="")
            c.create_line(tx(17), ty(48), tx(50), ty(48), fill=shade,
                          width=max(1.0, 1.4 * s))

        if kind == "clear":
            if is_day:
                sun()
            else:
                moon()
        elif kind == "partly":
            if is_day:
                sun(21, 20, 8)
            else:
                moon(20, 19, 9)
            cloud(dx=7, dy=11, sc=0.74)
        elif kind == "cloudy":
            cloud(dx=0, dy=2, fill="#B8C7DB", shade="#91A5BE")
        elif kind in ("rain", "showers", "drizzle"):
            cloud(dx=0, dy=-2, fill="#C9D7E9", shade="#A4B7CE")
            length = 5 if kind == "drizzle" else (9 if kind == "rain" else 8)
            xs = (22, 32, 42) if kind != "showers" else (18, 27, 36, 45)
            for drop_x in xs:
                line(drop_x + 1.5, 50, drop_x - 1.5, 50 + length,
                     "#6FC9FF", 2.4 if kind != "drizzle" else 1.8)
        elif kind == "snow":
            cloud(dx=0, dy=-3, fill="#D5E1F0", shade="#AFC0D6")
            for fx, fy in ((22, 55), (32, 59), (42, 55)):
                for angle in (0, 60, 120):
                    rad = math.radians(angle)
                    line(fx - math.cos(rad) * 3, fy - math.sin(rad) * 3,
                         fx + math.cos(rad) * 3, fy + math.sin(rad) * 3,
                         "#CFE9FF", 1.4)
        elif kind == "storm":
            cloud(dx=0, dy=-4, fill="#AFC0D6", shade="#8FA5BF")
            c.create_polygon(
                x(34), y(43), x(24), y(57), x(31), y(57),
                x(27), y(64), x(40), y(49), x(33), y(49),
                fill="#FFD166", outline="",
            )
        elif kind == "fog":
            cloud(dx=0, dy=-8, fill="#C6D4E5", shade="#A9BBD0")
            for i, (a, b) in enumerate(((12, 52), (17, 47), (22, 42))):
                line(a, 51 + i * 5, b, 51 + i * 5, "#B8C7DB", 2.0)
        else:
            cloud()

    # ------------------------------------------------------------------ 动画
    def _pulse(self) -> None:
        if self._closed:
            return
        self._pulse_on = not self._pulse_on
        try:
            if self.payload is not None and not self.error and not self.loading:
                if self._pulse_on:
                    self.canvas.coords("live_glow", 23, 28, 36, 41)
                    self.canvas.itemconfigure("live_glow", fill="#0E3028")
                    self.canvas.itemconfigure("live_dot", fill=GREEN)
                else:
                    self.canvas.coords("live_glow", 25, 30, 34, 39)
                    self.canvas.itemconfigure("live_glow", fill="#0A221C")
                    self.canvas.itemconfigure("live_dot", fill="#86EFAC")
            elif self.loading:
                self.canvas.itemconfigure("live_glow", fill="#3B2A0B")
                self.canvas.itemconfigure("live_dot", fill="#FBBF24")
            elif self.error:
                self.canvas.itemconfigure("live_glow", fill="#3A2410")
                self.canvas.itemconfigure("live_dot", fill=AMBER)
        except tk.TclError:
            pass
        self.root.after(1800, self._pulse)

    # ------------------------------------------------------------------ 关闭
    def _on_close(self) -> None:
        if self._closed:
            return
        _log("closing")
        self._save_config()
        self._closed = True
        try:
            self.root.destroy()
        except tk.TclError:
            pass


def _log(message: str) -> None:
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        path = DATA_DIR / "startup.log"
        if path.exists() and path.stat().st_size > 200_000:
            path.unlink()
        with path.open("a", encoding="utf-8") as fh:
            fh.write(f"{datetime.now():%Y-%m-%d %H:%M:%S} "
                     f"[{os.getpid()}] {message}\n")
    except OSError:
        pass


def _show_fatal(message: str) -> None:
    try:
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        user32.MessageBoxW(0, message[-1800:], f"{APP_NAME} 启动失败", 0x10)
    except (OSError, ValueError):
        if sys.stderr is not None:
            print(message, file=sys.stderr)


def claim_single_instance(timeout: float = 3.0) -> bool:
    """只允许一个天气组件实例；旧实例退出期间会短暂重试。"""
    global _MUTEX_HANDLE
    if os.name != "nt":
        return True
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        create_mutex = kernel32.CreateMutexW
        create_mutex.argtypes = [ctypes.c_void_p, ctypes.c_bool,
                                 ctypes.c_wchar_p]
        create_mutex.restype = ctypes.c_void_p
        close_handle = kernel32.CloseHandle
        close_handle.argtypes = [ctypes.c_void_p]
        close_handle.restype = ctypes.c_bool

        deadline = time.monotonic() + timeout
        while True:
            handle = create_mutex(
                None, False, "Local\\JimoWeatherWidget.SingleInstance")
            if ctypes.get_last_error() != 183:  # ERROR_ALREADY_EXISTS
                _MUTEX_HANDLE = handle
                return True
            if handle:
                close_handle(handle)
            if time.monotonic() >= deadline:
                _log("mutex still held after timeout")
                return False
            time.sleep(0.1)
    except Exception:
        _log("mutex check failed:\n" + traceback.format_exc())
        return True


def _close_running_widgets() -> None:
    """启动时关闭同名的旧实例，确保更新后的代码立即生效。"""
    if os.name != "nt":
        return
    try:
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        enum_windows = user32.EnumWindows
        enum_proc = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p,
                                       ctypes.c_void_p)
        get_text = user32.GetWindowTextW
        get_text.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_int]
        get_class = user32.GetClassNameW
        get_class.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_int]
        post_message = user32.PostMessageW
        post_message.argtypes = [ctypes.c_void_p, ctypes.c_uint,
                                 ctypes.c_size_t, ctypes.c_size_t]

        matches: list[int] = []

        def collect(_hwnd, _lparam):
            title = ctypes.create_unicode_buffer(256)
            cls = ctypes.create_unicode_buffer(128)
            get_text(_hwnd, title, 256)
            get_class(_hwnd, cls, 128)
            if cls.value == "TkTopLevel" and title.value == APP_NAME:
                matches.append(int(_hwnd))
            return True

        enum_windows(enum_proc(collect), None)
        if matches:
            _log(f"closing {len(matches)} old instance(s)")
            for hwnd in matches:
                post_message(hwnd, 0x0010, 0, 0)  # WM_CLOSE
            time.sleep(1.0)
    except (OSError, ValueError):
        _log("close old instance failed:\n" + traceback.format_exc())


def main() -> None:
    _log("starting")
    try:
        _close_running_widgets()
        if not claim_single_instance():
            _show_fatal("天气组件已有实例在运行，但旧实例没有及时退出。\n\n"
                        "请稍等几秒后再双击桌面快捷方式。")
            return
        _log("mutex acquired")
        root = tk.Tk()
        WeatherWidget(root)
        _log("widget created")
        root.mainloop()
        _log("mainloop ended")
    except Exception:
        detail = traceback.format_exc()
        _log("fatal:\n" + detail)
        _show_fatal(f"程序启动失败：\n\n{detail}")


if __name__ == "__main__":
    main()
