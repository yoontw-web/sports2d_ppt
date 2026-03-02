# -*- coding: utf-8 -*-
"""Utilities for parsing and formatting measurement naming conventions."""

from __future__ import annotations

import re
from typing import Dict


def is_date_token(token: str) -> bool:
    """Return True when token is YYYYMMDD."""
    return bool(token) and len(token) == 8 and token.isdigit()


def is_session_token(token: str) -> bool:
    """Return True when token is a numeric session index."""
    return bool(token) and token.isdigit()


def normalize_session_token(token) -> str:
    """Normalize session token to string (e.g. 2, '02' -> '2')."""
    if token is None:
        return ""
    text = str(token).strip()
    if not text:
        return ""
    if text.isdigit():
        return str(int(text))
    return text


def is_offset_tag_token(token: str) -> bool:
    """Return True when token is an offset tag like i-4 / i3."""
    return bool(token) and bool(re.fullmatch(r"i[+-]?\d+", str(token).strip().lower()))


def normalize_offset_tag(token) -> str:
    """Normalize offset tag to i<signed-int> form (e.g. -4 -> i-4)."""
    if token is None:
        return ""
    text = str(token).strip().lower()
    if not text:
        return ""
    if is_offset_tag_token(text):
        return f"i{int(text[1:])}"
    if re.fullmatch(r"[+-]?\d+", text):
        return f"i{int(text)}"
    return text


def format_measurement_date(date_yyyymmdd: str) -> str:
    """Convert YYYYMMDD to YYYY-MM-DD."""
    if not is_date_token(date_yyyymmdd):
        return ""
    return f"{date_yyyymmdd[:4]}-{date_yyyymmdd[4:6]}-{date_yyyymmdd[6:]}"


def parse_measurement_folder_name(folder_name: str) -> Dict[str, str]:
    """
    Parse folder names in either format:
    - name_YYYYMMDD
    - name_YYYYMMDD_session
    """
    parts = (folder_name or "").split("_")
    parsed = {
        "folder_name": folder_name or "",
        "student_name": folder_name or "",
        "date_yyyymmdd": "",
        "measurement_date": "",
        "session": "",
        "has_date": False,
        "has_session": False,
    }

    if len(parts) >= 3 and is_date_token(parts[-2]) and is_session_token(parts[-1]):
        parsed["student_name"] = "_".join(parts[:-2]) or (folder_name or "")
        parsed["date_yyyymmdd"] = parts[-2]
        parsed["measurement_date"] = format_measurement_date(parts[-2])
        parsed["session"] = normalize_session_token(parts[-1])
        parsed["has_date"] = True
        parsed["has_session"] = bool(parsed["session"])
        return parsed

    if len(parts) >= 2 and is_date_token(parts[-1]):
        parsed["student_name"] = "_".join(parts[:-1]) or (folder_name or "")
        parsed["date_yyyymmdd"] = parts[-1]
        parsed["measurement_date"] = format_measurement_date(parts[-1])
        parsed["has_date"] = True
        return parsed

    return parsed


def build_measurement_folder_name(student_name: str, date_yyyymmdd: str, session: str = "") -> str:
    """Build folder name in name_YYYYMMDD[_session] format."""
    if not is_date_token(date_yyyymmdd):
        return student_name
    session_norm = normalize_session_token(session)
    if session_norm:
        return f"{student_name}_{date_yyyymmdd}_{session_norm}"
    return f"{student_name}_{date_yyyymmdd}"


def build_report_filename(
    student_name: str,
    organization: str,
    date_yyyymmdd: str = "",
    session: str = "",
    fallback_name: str = "",
    offset_tag: str = "",
) -> str:
    """
    Build report filename.
    New format:
      <name>_<organization>_<YYYYMMDD>_<session>[_i-4]_분석보고서.pptx
    Backward compatible (no date):
      <fallback_name or name>_<organization>[_i-4]_분석보고서.pptx
    """
    offset_norm = normalize_offset_tag(offset_tag)

    if is_date_token(date_yyyymmdd):
        parts = [student_name, organization, date_yyyymmdd]
        session_norm = normalize_session_token(session)
        if session_norm:
            parts.append(session_norm)
        if offset_norm:
            parts.append(offset_norm)
        return f"{'_'.join(parts)}_분석보고서.pptx"

    base_name = fallback_name or student_name
    parts = [base_name, organization]
    if offset_norm:
        parts.append(offset_norm)
    return f"{'_'.join(parts)}_분석보고서.pptx"


def parse_report_stem(stem_without_suffix: str, organization: str) -> Dict[str, str]:
    """
    Parse report stem (without '_분석보고서') and return folder-like metadata.
    Supports:
    - <name>_<org>_<YYYYMMDD>
    - <name>_<org>_<YYYYMMDD>_<session>
    - <name>_<org>_<YYYYMMDD>_<session>_<i-4>
    - legacy: <name>_<YYYYMMDD>[_<session>]_<org>
    """
    stem = stem_without_suffix or ""
    org = organization or "미분류"

    offset_tag = ""
    stem_core = stem
    stem_parts = stem.split("_")
    if stem_parts:
        maybe_offset = normalize_offset_tag(stem_parts[-1])
        if is_offset_tag_token(maybe_offset):
            offset_tag = maybe_offset
            stem_core = "_".join(stem_parts[:-1])

    parsed = None
    marker = f"_{org}_"
    if marker in stem_core:
        student_name, right = stem_core.rsplit(marker, 1)
        candidate = parse_measurement_folder_name(f"{student_name}_{right}")
        if candidate.get("has_date"):
            parsed = candidate

    if parsed is None:
        suffix = f"_{org}"
        if stem_core.endswith(suffix):
            legacy_candidate = stem_core[: -len(suffix)]
            candidate = parse_measurement_folder_name(legacy_candidate)
            if candidate.get("has_date"):
                parsed = candidate

    if parsed is None:
        parsed = parse_measurement_folder_name(stem_core)

    parsed["offset_tag"] = offset_tag
    parsed["has_offset"] = bool(offset_tag)
    return parsed
