# -*- coding: utf-8 -*-
"""
Post-processing module for history slides.

This module appends history pages after the base report is generated.
"""

import os
import re
from datetime import datetime
from functools import lru_cache

import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(SCRIPT_DIR, "data")
_HISTORY_EXCEL_CACHE = {}


@lru_cache(maxsize=1)
def _select_korean_font_name():
    """Detect the best available Korean font once per process."""
    font_candidates = ["Noto Sans KR", "Noto Sans CJK KR", "Malgun Gothic", "Dotum"]
    system_fonts = {f.name for f in fm.fontManager.ttflist}
    for cand in font_candidates:
        if cand in system_fonts:
            return cand
    return "Malgun Gothic"


def setup_korean_font():
    """Set Korean-capable font for matplotlib trend charts."""
    plt.rcParams["font.family"] = _select_korean_font_name()
    plt.rcParams["axes.unicode_minus"] = False


SECTION_ORDER = ["countermovement", "propulsion", "takeoff_flight"]
SECTION_TITLES = {
    "countermovement": "히스토리 비교 - 반동 구간",
    "propulsion": "히스토리 비교 - 추진 구간",
    "takeoff_flight": "히스토리 비교 - 이륙/비행/착지",
}

SECTION_TABLE_STYLE = {
    "countermovement": {
        "header": (46, 134, 222),
        "label": (222, 236, 255),
        "body": (240, 247, 255),
    },
    "propulsion": {
        "header": (16, 172, 132),
        "label": (210, 241, 230),
        "body": (233, 248, 242),
    },
    "takeoff_flight": {
        "header": (243, 156, 18),
        "label": (255, 229, 184),
        "body": (255, 245, 224),
    },
}


METRIC_DEFINITIONS = [
    # 반동
    {"key": "com_descent", "header": "무게중심하강량(m)", "section": "countermovement"},
    {"key": "com_descent_velocity_max", "header": "하강속도(m/s)", "section": "countermovement"},
    {"key": "hip_angle_takeoff_converted", "header": "Hip최저각도_변환(°)", "section": "countermovement"},
    {"key": "knee_angle_takeoff_converted", "header": "Knee최저각도_변환(°)", "section": "countermovement"},
    {"key": "ankle_angle_takeoff_converted", "header": "Ankle최저각도_변환(°)", "section": "countermovement"},
    {"key": "arm_backswing_angle_max", "header": "팔백스윙각도(°)", "section": "countermovement"},
    {"key": "arm_backswing_velocity_max", "header": "팔백스윙속도(°/s)", "section": "countermovement"},
    # 추진
    {"key": "hip_angvel_max", "header": "Hip최대각속도(°/s)", "section": "propulsion"},
    {"key": "knee_angvel_max", "header": "Knee최대각속도(°/s)", "section": "propulsion"},
    {"key": "ankle_angvel_max", "header": "Ankle최대각속도(°/s)", "section": "propulsion"},
    {"key": "hip_angle_at_takeoff_converted", "header": "Hip이륙각도_변환(°)", "section": "propulsion"},
    {"key": "knee_angle_at_takeoff_converted", "header": "Knee이륙각도_변환(°)", "section": "propulsion"},
    {"key": "ankle_angle_at_takeoff_converted", "header": "Ankle이륙각도_변환(°)", "section": "propulsion"},
    {"key": "arm_forward_velocity_max", "header": "팔스윙최고속도(°/s)", "section": "propulsion"},
    {"key": "amortization_time", "header": "도약전환시간(s)", "section": "propulsion"},
    # 이륙/비행
    {"key": "takeoff_vertical_vel", "header": "수직속도(m/s)", "section": "takeoff_flight"},
    {"key": "takeoff_horizontal_vel", "header": "수평속도(m/s)", "section": "takeoff_flight"},
    {"key": "takeoff_angle", "header": "이륙각도(°)", "section": "takeoff_flight"},
    {"key": "hip_angvel_flight_max", "header": "비행Hip각속도(°/s)", "section": "takeoff_flight"},
    {"key": "hip_angle_flight_min", "header": "비행Hip최저각도(°)", "section": "takeoff_flight"},
    {"key": "knee_angle_flight_min", "header": "비행Knee최저각도(°)", "section": "takeoff_flight"},
    {"key": "hip_angle_max_converted", "header": "엉덩이최대각도변환(°)", "section": "takeoff_flight"},
    {"key": "knee_angle_max_converted", "header": "무릎최대각도변환(°)", "section": "takeoff_flight"},
    # 착지(이륙/비행 페이지에 통합)
    {"key": "landing_ankle_offset", "header": "무게중심발거리(cm)", "section": "takeoff_flight"},
]


ALL_METRIC_KEYS = [m["key"] for m in METRIC_DEFINITIONS]
KEY_TO_LABEL = {m["key"]: m["header"].replace("_변환", "") for m in METRIC_DEFINITIONS}
KEY_TO_SECTION = {m["key"]: m["section"] for m in METRIC_DEFINITIONS}
HEADER_TO_KEY = {m["header"]: m["key"] for m in METRIC_DEFINITIONS}

# excel_manager.py append_data() column order (0-based)
EXCEL_COL_INDEX_TO_KEY = {
    3: "com_descent",
    4: "com_descent_velocity_max",
    8: "hip_angle_takeoff_converted",
    9: "knee_angle_takeoff_converted",
    10: "ankle_angle_takeoff_converted",
    11: "arm_backswing_angle_max",
    12: "arm_backswing_velocity_max",
    13: "hip_angvel_max",
    14: "knee_angvel_max",
    15: "ankle_angvel_max",
    19: "hip_angle_at_takeoff_converted",
    20: "knee_angle_at_takeoff_converted",
    21: "ankle_angle_at_takeoff_converted",
    22: "arm_forward_velocity_max",
    23: "amortization_time",
    24: "takeoff_vertical_vel",
    25: "takeoff_horizontal_vel",
    26: "takeoff_angle",
    27: "hip_angvel_flight_max",
    28: "hip_angle_flight_min",
    29: "knee_angle_flight_min",
    30: "hip_angle_max_converted",
    31: "knee_angle_max_converted",
    32: "landing_ankle_offset",
}


SUMMARY_BANNED_KEYS = {"com_descent_velocity_max", "arm_backswing_velocity_max"}

PRIORITY_KEYS = [
    "hip_angle_flight_min",
    "takeoff_vertical_vel",
    "takeoff_horizontal_vel",
    "takeoff_angle",
    "landing_ankle_offset",
    "arm_forward_velocity_max",
    "com_descent",
]
PRIORITY_INDEX = {k: i for i, k in enumerate(PRIORITY_KEYS)}

# History table emphasis targets requested by user.
IMPORTANT_METRIC_KEYS = {
    "com_descent",
    "arm_forward_velocity_max",
    "amortization_time",
    "takeoff_vertical_vel",
    "takeoff_horizontal_vel",
    "takeoff_angle",
    "hip_angle_flight_min",
    "landing_ankle_offset",
}


def _safe_float(value):
    if value is None:
        return None
    try:
        if pd.isna(value):
            return None
    except Exception:
        pass
    try:
        return float(value)
    except Exception:
        return None


def _normalize_date(date_value):
    if date_value is None:
        return datetime.now().strftime("%Y-%m-%d")
    if isinstance(date_value, datetime):
        return date_value.strftime("%Y-%m-%d")

    text = str(date_value).strip()
    if not text:
        return datetime.now().strftime("%Y-%m-%d")
    text = text.replace(".", "-").replace("/", "-")
    if len(text) == 8 and text.isdigit():
        return f"{text[:4]}-{text[4:6]}-{text[6:]}"

    try:
        return pd.to_datetime(text).strftime("%Y-%m-%d")
    except Exception:
        return text


def _normalize_session(session_value):
    """Normalize session token to a comparable string."""
    if session_value is None:
        return ""
    text = str(session_value).strip()
    if not text:
        return ""
    if text.isdigit():
        return str(int(text))
    return text


def _session_sort_value(session_value):
    text = _normalize_session(session_value)
    if text.isdigit():
        return int(text)
    return 0


def format_value(value, digits=3):
    f = _safe_float(value)
    if f is None:
        return "-"
    return f"{f:.{digits}f}"


def _display_metric_header(header):
    return str(header).replace("_변환", "")


def _extract_unit_from_header(header):
    m = re.search(r"\(([^)]+)\)\s*$", str(header))
    return m.group(1) if m else ""


def _format_value_with_unit(value, unit="", digits=3, signed=False):
    f = _safe_float(value)
    if f is None:
        return "-"
    num = f"{f:+.{digits}f}" if signed else f"{f:.{digits}f}"
    return f"{num} {unit}" if unit else num


def _to_numeric_columns(df, cols):
    for c in cols:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


def _load_history_excel_cached(excel_path):
    """Load history excel with file-stat based cache."""
    try:
        stat = os.stat(excel_path)
    except OSError:
        return None, "file stat failed"

    cache_key = (excel_path, stat.st_mtime_ns, stat.st_size)
    cached = _HISTORY_EXCEL_CACHE.get(excel_path)
    if cached and cached.get("key") == cache_key:
        return cached.get("df").copy(), None

    try:
        df = pd.read_excel(excel_path, header=1)
    except Exception as e:
        return None, str(e)

    _HISTORY_EXCEL_CACHE[excel_path] = {"key": cache_key, "df": df}
    return df.copy(), None


def load_student_history(affiliation, student_name):
    """Load student's historical records from organization excel."""
    excel_path = os.path.join(DATA_DIR, f"{affiliation}.xlsx")
    base_cols = ["measurement_date", "measurement_session"] + ALL_METRIC_KEYS

    if not os.path.exists(excel_path):
        return pd.DataFrame(columns=base_cols)

    df, load_error = _load_history_excel_cached(excel_path)
    if df is None:
        print(f"  [HISTORY][WARN] history load failed: {load_error}")
        return pd.DataFrame(columns=base_cols)

    name_col = "이름" if "이름" in df.columns else (df.columns[0] if len(df.columns) > 0 else None)
    if "측정일자" in df.columns:
        date_col = "측정일자"
    elif "측정날짜" in df.columns:
        date_col = "측정날짜"
    else:
        date_col = df.columns[2] if len(df.columns) > 2 else None
    session_col = "회차" if "회차" in df.columns else None
    if name_col is None or date_col is None:
        print("  [HISTORY][WARN] invalid history excel format")
        return pd.DataFrame(columns=base_cols)

    df = df[df[name_col].astype(str) == str(student_name)].copy()
    if df.empty:
        return pd.DataFrame(columns=base_cols)

    renamed = {}
    for header, key in HEADER_TO_KEY.items():
        if header in df.columns:
            renamed[header] = key
    df = df.rename(columns=renamed)

    # Positional fallback mapping
    for idx, key in EXCEL_COL_INDEX_TO_KEY.items():
        if key not in df.columns and idx < len(df.columns):
            df[key] = df.iloc[:, idx]

    df["measurement_date"] = df[date_col].apply(_normalize_date)
    if session_col and session_col in df.columns:
        df["measurement_session"] = df[session_col].apply(_normalize_session)
    else:
        df["measurement_session"] = ""
    df = _to_numeric_columns(df, ALL_METRIC_KEYS)

    keep = ["measurement_date", "measurement_session"] + [c for c in ALL_METRIC_KEYS if c in df.columns]
    df = df[keep].copy()
    df["_session_order"] = df["measurement_session"].apply(_session_sort_value)
    df = df.sort_values(["measurement_date", "_session_order"]).drop(columns=["_session_order"]).reset_index(drop=True)
    return df


def _compute_descent_ratio_pct(result_data):
    """Compute descent ratio (%) using current measurement only."""
    variables = result_data.get("variables", {}) or {}
    ratio_from_vars = _safe_float(variables.get("com_descent_ratio_pct"))
    if ratio_from_vars is not None:
        return ratio_from_vars

    com_descent = _safe_float(variables.get("com_descent"))
    trc_df = result_data.get("trc_df")
    events = result_data.get("events", {}) or {}
    cm_start_idx = events.get("countermovement_start")
    if com_descent is None or trc_df is None or cm_start_idx is None:
        return None
    try:
        hip_y_start = float(trc_df["Hip_Y"].values[int(cm_start_idx)])
    except Exception:
        return None
    if abs(hip_y_start) < 1e-9:
        return None
    return (com_descent / hip_y_start) * 100.0


def build_current_record(result_data):
    """Build record from current result_data variables."""
    student_info = result_data.get("student_info", {}) or {}
    variables = result_data.get("variables", {}) or {}

    record = {
        "name": student_info.get("name", ""),
        "affiliation": student_info.get("affiliation", "미분류"),
        "measurement_date": _normalize_date(student_info.get("measurement_date")),
        "measurement_session": _normalize_session(student_info.get("measurement_session")),
    }
    for key in ALL_METRIC_KEYS:
        record[key] = _safe_float(variables.get(key))
    record["com_descent_ratio_pct"] = _compute_descent_ratio_pct(result_data)
    return record


def merge_current_record(history_df, current_record):
    """Merge historical dataframe with current record and keep latest duplicate date/session."""
    current_df = pd.DataFrame([
        {
            "measurement_date": current_record["measurement_date"],
            "measurement_session": _normalize_session(current_record.get("measurement_session")),
            **{k: current_record.get(k) for k in ALL_METRIC_KEYS},
        }
    ])
    if history_df is None or history_df.empty:
        merged = current_df.copy()
    else:
        merged = pd.concat([history_df.copy(), current_df], ignore_index=True)

    merged["measurement_date"] = merged["measurement_date"].apply(_normalize_date)
    if "measurement_session" in merged.columns:
        merged["measurement_session"] = merged["measurement_session"].apply(_normalize_session)
    else:
        merged["measurement_session"] = ""
    merged = _to_numeric_columns(merged, ALL_METRIC_KEYS)
    merged["_session_order"] = merged["measurement_session"].apply(_session_sort_value)
    merged = merged.sort_values(["measurement_date", "_session_order"])
    merged = merged.drop_duplicates(subset=["measurement_date", "measurement_session"], keep="last")
    merged = merged.drop(columns=["_session_order"])
    merged = merged.reset_index(drop=True)
    return merged


def _signed_rate(cur, prev):
    cur_f = _safe_float(cur)
    prev_f = _safe_float(prev)
    if cur_f is None or prev_f is None:
        return None
    if abs(prev_f) < 1e-9:
        return None
    return (cur_f - prev_f) / abs(prev_f) * 100.0


def _signed_delta(cur, prev):
    cur_f = _safe_float(cur)
    prev_f = _safe_float(prev)
    if cur_f is None or prev_f is None:
        return None
    return cur_f - prev_f


def _performance_direction(key):
    if key == "amortization_time":
        return "lower"
    if "angle" in key:
        return "neutral"
    return "higher"


def _decline_pct(key, cur, prev):
    cur_f = _safe_float(cur)
    prev_f = _safe_float(prev)
    if cur_f is None or prev_f is None or abs(prev_f) < 1e-9:
        return None

    direction = _performance_direction(key)
    if direction == "higher":
        return max(0.0, (prev_f - cur_f) / abs(prev_f) * 100.0)
    if direction == "lower":
        return max(0.0, (cur_f - prev_f) / abs(prev_f) * 100.0)
    return 0.0


def _priority_sort_key(key, score):
    return (PRIORITY_INDEX.get(key, 999), -abs(score))


def _build_major_changes(current, prev1, change_rates):
    if prev1 is None:
        return []

    def collect(threshold):
        out = []
        for key in ALL_METRIC_KEYS:
            if key in SUMMARY_BANNED_KEYS:
                continue
            rate = change_rates.get(key)
            if rate is None:
                continue
            if abs(rate) >= threshold:
                out.append((key, rate))
        return out

    candidates = collect(10.0)
    if not candidates:
        candidates = collect(5.0)
    if not candidates:
        return []

    candidates.sort(key=lambda x: _priority_sort_key(x[0], x[1]))
    picked = candidates[:5]

    result = []
    for key, rate in picked:
        cur = _safe_float(current.get(key))
        prev = _safe_float(prev1.get(key))
        if cur is None or prev is None:
            continue
        text = f"{KEY_TO_LABEL.get(key, key)}: {prev:.3f} -> {cur:.3f} ({rate:+.1f}%)"
        result.append({"key": key, "section": KEY_TO_SECTION.get(key), "text": text})
    return result


def _recommendation_tasks(current):
    tasks = []

    ratio = _safe_float(current.get("com_descent_ratio_pct"))
    if ratio is not None and ratio < 40.0:
        tasks.append({
            "key": "com_descent",
            "section": "countermovement",
            "text": f"무게중심하강 비율 {ratio:.1f}% -> 권장 40% 이상",
        })

    backswing_angle = _safe_float(current.get("arm_backswing_angle_max"))
    if backswing_angle is not None and not (-110.0 <= backswing_angle <= -90.0):
        tasks.append({
            "key": "arm_backswing_angle_max",
            "section": "countermovement",
            "text": f"팔백스윙각도 {backswing_angle:.1f}° -> 권장 -110°~-90°",
        })

    v_y = _safe_float(current.get("takeoff_vertical_vel"))
    if v_y is not None and v_y >= 1.0:
        tasks.append({
            "key": "takeoff_vertical_vel",
            "section": "takeoff_flight",
            "text": f"수직속도 {v_y:.3f} m/s -> 권장 1.0 m/s 미만",
        })

    v_x = _safe_float(current.get("takeoff_horizontal_vel"))
    if v_x is not None and v_x < 4.0:
        tasks.append({
            "key": "takeoff_horizontal_vel",
            "section": "takeoff_flight",
            "text": f"수평속도 {v_x:.3f} m/s -> 권장 4.0 m/s 이상",
        })

    angle = _safe_float(current.get("takeoff_angle"))
    if angle is not None and not (18.0 <= angle <= 24.0):
        tasks.append({
            "key": "takeoff_angle",
            "section": "takeoff_flight",
            "text": f"이륙각도 {angle:.1f}° -> 권장 18°~24°",
        })

    return tasks


def _fallback_goal_text(key, current, prev1):
    cur = _safe_float(current.get(key))
    prev = _safe_float(prev1.get(key)) if prev1 is not None else None
    label = KEY_TO_LABEL.get(key, key)

    if key == "amortization_time":
        if prev is None:
            return f"{label}: 다음 측정 목표 -0.03초"
        target = prev - 0.03
        return f"{label}: 직전 {prev:.3f}s -> 목표 {target:.3f}s (-0.03s)"

    if key == "takeoff_vertical_vel":
        return f"{label}: 권장 1.0 m/s 미만 진입"
    if key == "takeoff_horizontal_vel":
        return f"{label}: 권장 4.0 m/s 이상 진입"
    if key == "takeoff_angle":
        return f"{label}: 권장 18°~24° 진입"

    if key == "com_descent":
        ratio = _safe_float(current.get("com_descent_ratio_pct"))
        if ratio is not None:
            return f"무게중심하강 비율 현재 {ratio:.1f}% -> 40% 이상"
        return "무게중심하강 비율 40% 이상 목표"

    if cur is None:
        return f"{label}: 다음 측정 +3% 개선 목표"
    target = cur * 1.03
    return f"{label}: 현재 {cur:.3f} -> 목표 {target:.3f} (+3%)"


def _build_tasks(current, prev1, change_rates):
    tasks = []
    used = set()

    if prev1 is not None:
        declines = []
        for key in ALL_METRIC_KEYS:
            if key in SUMMARY_BANNED_KEYS:
                continue
            d = _decline_pct(key, current.get(key), prev1.get(key))
            if d is not None and d >= 10.0:
                declines.append((key, d))
        declines.sort(key=lambda x: _priority_sort_key(x[0], x[1]))
        for key, d in declines:
            cur = _safe_float(current.get(key))
            prev = _safe_float(prev1.get(key))
            if cur is None or prev is None:
                continue
            tasks.append({
                "key": key,
                "section": KEY_TO_SECTION.get(key),
                "text": f"{KEY_TO_LABEL.get(key, key)}: 직전 대비 성능 하락 {d:.1f}% ({prev:.3f} -> {cur:.3f})",
            })
            used.add(key)

    for rec in _recommendation_tasks(current):
        if rec["key"] in SUMMARY_BANNED_KEYS:
            continue
        if rec["key"] not in used:
            tasks.append(rec)
            used.add(rec["key"])

    if not tasks:
        for key in PRIORITY_KEYS:
            if key in SUMMARY_BANNED_KEYS:
                continue
            tasks.append({
                "key": key,
                "section": KEY_TO_SECTION.get(key),
                "text": _fallback_goal_text(key, current, prev1),
            })
            if len(tasks) >= 5:
                break

    return tasks[:5]


def build_change_summary(merged_df, current_record):
    """Build summary for tables/insight boxes."""
    if merged_df.empty:
        merged_df = pd.DataFrame([
            {
                "measurement_date": current_record["measurement_date"],
                "measurement_session": _normalize_session(current_record.get("measurement_session")),
                **{k: current_record.get(k) for k in ALL_METRIC_KEYS},
            }
        ])

    if "measurement_session" not in merged_df.columns:
        merged_df["measurement_session"] = ""
    merged_df["measurement_session"] = merged_df["measurement_session"].apply(_normalize_session)
    merged_df["_session_order"] = merged_df["measurement_session"].apply(_session_sort_value)
    merged_df = merged_df.sort_values(["measurement_date", "_session_order"]).drop(columns=["_session_order"]).reset_index(drop=True)
    current = merged_df.iloc[-1].to_dict()
    prev1 = merged_df.iloc[-2].to_dict() if len(merged_df) >= 2 else None
    prev2 = merged_df.iloc[-3].to_dict() if len(merged_df) >= 3 else None
    prev3 = merged_df.iloc[-4].to_dict() if len(merged_df) >= 4 else None

    change_rates = {}
    delta_values = {}
    for key in ALL_METRIC_KEYS:
        if prev1 is None:
            change_rates[key] = None
            delta_values[key] = None
        else:
            change_rates[key] = _signed_rate(current.get(key), prev1.get(key))
            delta_values[key] = _signed_delta(current.get(key), prev1.get(key))

    major = _build_major_changes(current, prev1, change_rates)
    tasks = _build_tasks(current, prev1, change_rates)

    return {
        "current": current,
        "prev1": prev1,
        "prev2": prev2,
        "prev3": prev3,
        "change_rates": change_rates,
        "delta_values": delta_values,
        "major_changes": major,
        "tasks": tasks,
    }


def _items_for_section(items, section):
    section_items = [x["text"] for x in items if x.get("section") == section]
    if section_items:
        return section_items[:5]
    return [x["text"] for x in items[:5]]


def _set_cell_style(cell, font_size=10, bold=False, align_center=True):
    for paragraph in cell.text_frame.paragraphs:
        paragraph.alignment = PP_ALIGN.CENTER if align_center else PP_ALIGN.LEFT
        for run in paragraph.runs:
            run.font.name = "Noto Sans KR"
            run.font.size = Pt(font_size)
            run.font.bold = bold


def _set_metric_label_cell(cell, key, header):
    """Render metric label with optional highlighted importance marker."""
    tf = cell.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT

    main_run = p.add_run()
    main_run.text = _display_metric_header(header)
    main_run.font.name = "Noto Sans KR"
    main_run.font.size = Pt(9)
    main_run.font.bold = False
    main_run.font.color.rgb = RGBColor(0, 0, 0)

    if key in IMPORTANT_METRIC_KEYS:
        star_run = p.add_run()
        star_run.text = "  ★"
        star_run.font.name = "Noto Sans KR"
        star_run.font.size = Pt(9)
        star_run.font.bold = True
        star_run.font.color.rgb = RGBColor(255, 193, 7)

        tag_run = p.add_run()
        tag_run.text = " 중요"
        tag_run.font.name = "Noto Sans KR"
        tag_run.font.size = Pt(9)
        tag_run.font.bold = True
        tag_run.font.color.rgb = RGBColor(0, 0, 0)


def _pick_slide_layout(prs):
    """Prefer blank-like layout, fallback to first layout."""
    for layout in prs.slide_layouts:
        try:
            if len(layout.placeholders) == 0:
                return layout
        except Exception:
            continue
    return prs.slide_layouts[0]


def _is_history_slide(slide):
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False):
            try:
                txt = (shape.text_frame.text or "").strip()
            except Exception:
                txt = ""
            if "히스토리 비교" in txt or "히스토리 추이 그래프" in txt:
                return True
    return False


def _remove_slide(prs, slide_index):
    sld_id_lst = prs.slides._sldIdLst
    sld_ids = list(sld_id_lst)
    sld = sld_ids[slide_index]
    rel_id = sld.rId
    prs.part.drop_rel(rel_id)
    sld_id_lst.remove(sld)


def remove_existing_history_slides(prs):
    remove_indices = [i for i, slide in enumerate(prs.slides) if _is_history_slide(slide)]
    for idx in reversed(remove_indices):
        _remove_slide(prs, idx)
    return len(remove_indices)


def add_section_table_slide(prs, section_key, summary, compare_count=3, show_summary_boxes=True):
    metrics = [m for m in METRIC_DEFINITIONS if m["section"] == section_key]
    if not metrics:
        return 0

    compare_count = max(1, min(3, int(compare_count)))
    slide = prs.slides.add_slide(_pick_slide_layout(prs))
    slide_w = prs.slide_width
    slide_h = prs.slide_height

    title_box = slide.shapes.add_textbox(Inches(0.4), Inches(0.15), slide_w - Inches(0.8), Inches(0.45))
    title_tf = title_box.text_frame
    title_tf.text = SECTION_TITLES.get(section_key, "히스토리 비교")
    for p in title_tf.paragraphs:
        p.alignment = PP_ALIGN.LEFT
        for r in p.runs:
            r.font.name = "Noto Sans KR"
            r.font.size = Pt(22)
            r.font.bold = True

    left = Inches(0.35)
    top = Inches(0.75)
    width = slide_w - Inches(0.7)
    height = Inches(3.8)
    rows = len(metrics) + 1
    cols = 2 + compare_count + 1
    table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    table = table_shape.table
    style = SECTION_TABLE_STYLE.get(
        section_key,
        {"header": (68, 114, 196), "label": (234, 240, 252), "body": (248, 250, 255)},
    )
    header_rgb = RGBColor(*style["header"])
    label_rgb = RGBColor(*style["label"])
    body_rgb = RGBColor(*style["body"])

    first_col_w = Inches(3.4)
    remain_w = width - first_col_w
    other_col_w = int(remain_w / (cols - 1))
    table.columns[0].width = first_col_w
    for i in range(1, cols):
        table.columns[i].width = other_col_w

    current = summary.get("current", {})
    prev_rows = [
        summary.get("prev1", {}),
        summary.get("prev2", {}),
        summary.get("prev3", {}),
    ]
    delta_values = summary.get("delta_values", {})

    current_date = str(current.get("measurement_date", "") or "")
    prev_dates = []
    for i in range(compare_count):
        prev = prev_rows[i] if i < len(prev_rows) else {}
        prev_date = str((prev or {}).get("measurement_date", "") or "")
        prev_dates.append(prev_date if prev_date else "-")

    headers = ["변인", f"현재({current_date})" if current_date else "현재"] + prev_dates + ["변화값"]
    for c, h in enumerate(headers):
        table.cell(0, c).text = h
        table.cell(0, c).fill.solid()
        table.cell(0, c).fill.fore_color.rgb = header_rgb
        table.cell(0, c).text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
        _set_cell_style(table.cell(0, c), font_size=11, bold=True, align_center=True)

    for r, metric in enumerate(metrics, start=1):
        key = metric["key"]
        unit = _extract_unit_from_header(metric["header"])
        label_cell = table.cell(r, 0)
        label_cell.fill.solid()
        label_cell.fill.fore_color.rgb = label_rgb
        _set_metric_label_cell(label_cell, key, metric["header"])

        values = [_format_value_with_unit(current.get(key), unit)]
        for i in range(compare_count):
            prev = prev_rows[i] if i < len(prev_rows) else {}
            values.append(_format_value_with_unit(prev.get(key) if prev else None, unit))

        for c, txt in enumerate(values, start=1):
            table.cell(r, c).text = txt
            table.cell(r, c).fill.solid()
            table.cell(r, c).fill.fore_color.rgb = body_rgb
            _set_cell_style(table.cell(r, c), font_size=9, bold=(c == 1), align_center=True)

        delta = delta_values.get(key)
        rate_txt = _format_value_with_unit(delta, unit, signed=True)
        rate_col = cols - 1
        table.cell(r, rate_col).text = rate_txt
        table.cell(r, rate_col).fill.solid()
        table.cell(r, rate_col).fill.fore_color.rgb = body_rgb
        _set_cell_style(table.cell(r, rate_col), font_size=9, bold=False, align_center=True)

    if show_summary_boxes:
        box_top = Inches(4.75)
        box_height = slide_h - box_top - Inches(0.3)
        gap = Inches(0.2)
        box_width = int((slide_w - Inches(0.7) - gap) / 2)

        major_items = _items_for_section(summary.get("major_changes", []), section_key)
        task_items = _items_for_section(summary.get("tasks", []), section_key)

        def add_box(x, title, lines, color_rgb):
            box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, box_top, box_width, box_height)
            box.fill.solid()
            box.fill.fore_color.rgb = RGBColor(*color_rgb)
            box.line.color.rgb = RGBColor(180, 180, 180)

            tf = box.text_frame
            tf.clear()
            p0 = tf.paragraphs[0]
            p0.text = title
            p0.alignment = PP_ALIGN.LEFT
            for r in p0.runs:
                r.font.name = "Noto Sans KR"
                r.font.size = Pt(13)
                r.font.bold = True
                r.font.color.rgb = RGBColor(0, 0, 0)

            for line in lines[:5]:
                p = tf.add_paragraph()
                p.text = f"- {line}"
                p.alignment = PP_ALIGN.LEFT
                for r in p.runs:
                    r.font.name = "Noto Sans KR"
                    r.font.size = Pt(10)
                    r.font.color.rgb = RGBColor(0, 0, 0)

        add_box(
            Inches(0.35),
            "주요 변화",
            major_items if major_items else ["변화율 기준 충족 항목 없음"],
            (235, 244, 255),
        )
        add_box(
            Inches(0.35) + box_width + gap,
            "다음 과제",
            task_items if task_items else ["과제 항목 없음"],
            (255, 241, 236),
        )

    return 1


def add_trend_chart_slides(prs, merged_df, charts_dir, per_slide=4):
    os.makedirs(charts_dir, exist_ok=True)
    total_added = 0

    if merged_df.empty:
        return total_added

    setup_korean_font()
    per_slide = max(1, min(4, int(per_slide)))

    if "measurement_session" not in merged_df.columns:
        merged_df["measurement_session"] = ""
    merged_df["measurement_session"] = merged_df["measurement_session"].apply(_normalize_session)
    merged_df["_session_order"] = merged_df["measurement_session"].apply(_session_sort_value)
    merged_df = merged_df.sort_values(["measurement_date", "_session_order"]).drop(columns=["_session_order"]).reset_index(drop=True)

    x_labels = [str(row.get("measurement_date", "") or "") for _, row in merged_df.iterrows()]
    x = np.arange(len(x_labels))

    chunks = [METRIC_DEFINITIONS[i:i + per_slide] for i in range(0, len(METRIC_DEFINITIONS), per_slide)]
    for page_idx, metrics in enumerate(chunks, start=1):
        fig, axes = plt.subplots(2, 2, figsize=(13.33, 7.5), facecolor="white")
        axes = axes.flatten()

        for ax_idx, ax in enumerate(axes):
            if ax_idx >= len(metrics):
                ax.axis("off")
                continue

            metric = metrics[ax_idx]
            key = metric["key"]
            y = pd.to_numeric(merged_df.get(key, pd.Series([np.nan] * len(x))), errors="coerce")

            ax.plot(x, y, color="#2E86DE", linewidth=2.0)
            if len(x) > 0 and not pd.isna(y.iloc[-1]):
                ax.scatter([x[-1]], [y.iloc[-1]], color="#EE5A6F", s=45, zorder=10, label=f"최신: {y.iloc[-1]:.3f}")
                ax.legend(loc="best", framealpha=0.9, fontsize=9)

            ax.set_title(_display_metric_header(metric["header"]), fontsize=11, fontweight="bold")
            ax.set_xticks(x)
            ax.set_xticklabels(x_labels, rotation=45, ha="right", fontsize=8)
            ax.grid(True, linestyle="--", alpha=0.3)

        fig.tight_layout()
        chart_path = os.path.join(charts_dir, f"history_trend_page_{page_idx}.png")
        fig.savefig(chart_path, dpi=150, bbox_inches="tight", facecolor="white")
        plt.close(fig)

        slide = prs.slides.add_slide(_pick_slide_layout(prs))
        title_box = slide.shapes.add_textbox(Inches(0.4), Inches(0.15), prs.slide_width - Inches(0.8), Inches(0.45))
        title_tf = title_box.text_frame
        title_tf.text = f"히스토리 추이 그래프 ({page_idx}/{len(chunks)})"
        for p in title_tf.paragraphs:
            p.alignment = PP_ALIGN.LEFT
            for r in p.runs:
                r.font.name = "Noto Sans KR"
                r.font.size = Pt(20)
                r.font.bold = True

        slide.shapes.add_picture(chart_path, Inches(0.35), Inches(0.75), prs.slide_width - Inches(0.7), prs.slide_height - Inches(1.05))
        total_added += 1

    return total_added


def _filter_history_before_current(
    history_df,
    current_date,
    current_session="",
    exclude_same_date=True,
):
    """Keep records before current report, optionally excluding same-date sessions."""
    if history_df is None or history_df.empty:
        return history_df

    cur_dt = pd.to_datetime(current_date, errors="coerce")
    if pd.isna(cur_dt):
        return history_df.copy()

    df = history_df.copy()
    df["_dt"] = pd.to_datetime(df["measurement_date"], errors="coerce")
    if "measurement_session" not in df.columns:
        df["measurement_session"] = ""
    df["measurement_session"] = df["measurement_session"].apply(_normalize_session)
    df["_session_order"] = df["measurement_session"].apply(_session_sort_value)

    older_mask = df["_dt"] < cur_dt
    if exclude_same_date:
        df = df[older_mask].copy()
    else:
        current_session_order = _session_sort_value(current_session)
        same_day_prior_session = (df["_dt"] == cur_dt) & (df["_session_order"] < current_session_order)
        df = df[older_mask | same_day_prior_session].copy()
    df = df.drop(columns=["_dt", "_session_order"])
    return df.reset_index(drop=True)


def append_history_pages(ppt_path, result_data, charts_dir, options=None):
    """Append history pages to existing ppt. Returns stats dict."""
    options = options or {}
    compare_count = max(1, min(3, int(options.get("history_compare_count", 3))))
    per_slide = max(1, min(4, int(options.get("mini_charts_per_slide", 4))))
    exclude_same_date_history = bool(options.get("exclude_same_date_history", True))

    student_info = result_data.get("student_info", {}) or {}
    name = student_info.get("name")
    affiliation = student_info.get("affiliation", "미분류")
    if not name:
        print("  [HISTORY][WARN] missing student name, skip history pages")
        return {"table_slides": 0, "trend_slides": 0}

    current_record = build_current_record(result_data)
    history_df = load_student_history(affiliation, name)
    history_df = _filter_history_before_current(
        history_df,
        current_record["measurement_date"],
        current_record.get("measurement_session", ""),
        exclude_same_date=exclude_same_date_history,
    )
    prs = Presentation(ppt_path)
    removed = remove_existing_history_slides(prs)

    # No prior-date records: keep report without history pages.
    if history_df is None or history_df.empty:
        prs.save(ppt_path)
        print(
            "  [HISTORY] skipped: no prior-date history "
            f"(exclude_same_date_history={exclude_same_date_history})"
        )
        return {"table_slides": 0, "trend_slides": 0, "removed_old": removed, "skipped": True}

    merged_df = merge_current_record(history_df, current_record)
    summary = build_change_summary(merged_df, current_record)

    print(
        "  [RULE] major_changes=%d, tasks=%d, history_rows=%d, exclude_same_date=%s"
        % (
            len(summary.get("major_changes", [])),
            len(summary.get("tasks", [])),
            len(merged_df),
            str(exclude_same_date_history),
        )
    )

    table_added = 0
    for idx, section in enumerate(SECTION_ORDER):
        show_summary_boxes = True
        table_added += add_section_table_slide(
            prs,
            section,
            summary,
            compare_count=compare_count,
            show_summary_boxes=show_summary_boxes,
        )
    trend_added = add_trend_chart_slides(prs, merged_df, charts_dir, per_slide=per_slide)

    prs.save(ppt_path)
    print(f"  [HISTORY] removed_old={removed}, table_slides={table_added}, trend_slides={trend_added}")
    return {"table_slides": table_added, "trend_slides": trend_added, "removed_old": removed, "skipped": False}
