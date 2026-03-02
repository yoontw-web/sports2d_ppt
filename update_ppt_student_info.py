# -*- coding: utf-8 -*-
"""Update student metadata text in generated report PPT files."""

from __future__ import annotations

import os
import re
import sys
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.util import Pt

from naming_utils import (
    build_measurement_folder_name,
    parse_measurement_folder_name,
    parse_report_stem,
)


SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = SCRIPT_DIR

CONFIG = {
    "input_dir": os.path.join(PROJECT_ROOT, "input"),
    "output_ppt_dir": os.path.join(PROJECT_ROOT, "output_ppt"),
    "student_info_path": os.path.join(PROJECT_ROOT, "student_info.csv"),
}


def configure_console_utf8():
    """Force UTF-8 console output where supported."""
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _normalize_shape_name(name: str) -> str:
    return (name or "").strip().lower().replace(" ", "_").replace("-", "_")


def extract_folder_info(input_dir: str, folder_name: str):
    """Find matching input folder and return parsed student metadata."""
    input_path = Path(input_dir)
    parsed = parse_measurement_folder_name(folder_name)

    for item in input_path.rglob("*"):
        if item.is_dir() and item.name == folder_name:
            parent_name = item.parent.name
            affiliation = parent_name if parent_name != "input" else "미분류"
            return {
                "name": parsed.get("student_name", folder_name),
                "full_name": folder_name,
                "affiliation": affiliation,
                "measurement_date": parsed.get("measurement_date", ""),
                "measurement_session": parsed.get("session", ""),
                "folder_path": str(item),
            }
    return None


def load_student_info_csv():
    """Load student_info.csv with encoding fallback."""
    for enc in ("utf-8", "utf-8-sig", "cp949", "euc-kr"):
        try:
            return pd.read_csv(CONFIG["student_info_path"], encoding=enc)
        except FileNotFoundError:
            return pd.DataFrame()
        except UnicodeDecodeError:
            continue
        except Exception:
            return pd.DataFrame()
    return pd.DataFrame()


def _capture_shape_text_style(shape, default_size_pt):
    font_name = "Noto Sans KR"
    font_size = Pt(default_size_pt)
    font_bold = False
    font_color = None

    try:
        if shape.text_frame.paragraphs and shape.text_frame.paragraphs[0].runs:
            run = shape.text_frame.paragraphs[0].runs[0]
            if run.font.name:
                font_name = run.font.name
            if run.font.size:
                font_size = run.font.size
            if run.font.bold is not None:
                font_bold = run.font.bold
            try:
                if run.font.color and run.font.color.type == 1:
                    font_color = run.font.color.rgb
            except Exception:
                pass
    except Exception:
        pass

    return font_name, font_size, font_bold, font_color


def _set_shape_text(shape, text, default_size_pt):
    font_name, font_size, font_bold, font_color = _capture_shape_text_style(shape, default_size_pt)
    shape.text_frame.clear()
    p = shape.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = font_size
    run.font.bold = font_bold
    if font_color is not None:
        try:
            run.font.color.rgb = font_color
        except Exception:
            pass


def check_if_already_updated(ppt_path, expected_name, expected_affiliation, expected_date):
    """Check whether slide 1 already has expected name/affiliation/date."""
    try:
        prs = Presentation(ppt_path)
        if not prs.slides:
            return False

        current_values = {"name": None, "school": None, "date": None}
        for shape in prs.slides[0].shapes:
            if not getattr(shape, "has_text_frame", False):
                continue
            shape_name = _normalize_shape_name(getattr(shape, "name", ""))
            text = (shape.text or "").strip()
            if "name" in shape_name:
                current_values["name"] = text
            elif "school" in shape_name:
                current_values["school"] = text
            elif "date" in shape_name:
                current_values["date"] = text

        return (
            current_values["name"] == expected_name
            and current_values["school"] == expected_affiliation
            and current_values["date"] == expected_date
        )
    except Exception:
        return False


def update_slide1_text_boxes(ppt_path, student_name, affiliation, measurement_date):
    """Update slide 1 (name/school/date)."""
    prs = Presentation(ppt_path)
    if not prs.slides:
        return False

    updated = {"name": False, "school": False, "date": False}
    slide = prs.slides[0]

    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        shape_name = _normalize_shape_name(getattr(shape, "name", ""))
        if "name" in shape_name:
            _set_shape_text(shape, student_name, default_size_pt=14)
            updated["name"] = True
        elif "school" in shape_name:
            _set_shape_text(shape, affiliation, default_size_pt=14)
            updated["school"] = True
        elif "date" in shape_name:
            _set_shape_text(shape, measurement_date, default_size_pt=14)
            updated["date"] = True

    prs.save(ppt_path)
    return any(updated.values())


def update_header_slides(ppt_path, student_name, affiliation, measurement_date, start_slide_index=2):
    """Update right-top headers from slide 3(index 2) to last slide."""
    prs = Presentation(ppt_path)
    if len(prs.slides) <= start_slide_index:
        return

    date_text = f"측정일자: {measurement_date.replace('-', '.')}" if measurement_date else "측정일자:"
    name_text = f"{student_name}/{affiliation}" if affiliation else student_name

    for slide_idx in range(start_slide_index, len(prs.slides)):
        slide = prs.slides[slide_idx]
        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue

            shape_name = _normalize_shape_name(getattr(shape, "name", ""))
            current_text = (shape.text or "").strip()
            lowered = current_text.lower()

            if "date" in shape_name:
                _set_shape_text(shape, date_text, default_size_pt=10)
                continue
            if "name" in shape_name or "school" in shape_name:
                _set_shape_text(shape, name_text, default_size_pt=10)
                continue

            if current_text.startswith("측정일자:") or current_text.startswith("Measurement Date:"):
                _set_shape_text(shape, date_text, default_size_pt=10)
                continue
            if "/" in current_text and ("name" in lowered or "school" in lowered or len(current_text) <= 80):
                _set_shape_text(shape, name_text, default_size_pt=10)

    prs.save(ppt_path)


def _infer_folder_name_from_ppt(ppt_file: Path, output_dir: Path):
    """Infer measurement folder name from report filename."""
    organization = ppt_file.parent.name if ppt_file.parent != output_dir else "미분류"

    stem = ppt_file.stem
    stem = re.sub(r"_(?:분석보고서|analysis_report)$", "", stem, flags=re.IGNORECASE)
    parsed = parse_report_stem(stem, organization)

    student_name = parsed.get("student_name", stem)
    measurement_date = parsed.get("measurement_date", "")
    measurement_session = parsed.get("session", "")

    if parsed.get("has_date"):
        folder_name = build_measurement_folder_name(
            student_name,
            parsed.get("date_yyyymmdd", ""),
            measurement_session,
        )
    else:
        folder_name = stem

    return organization, parsed, folder_name, measurement_date


def process_all_ppts():
    """Process report PPT files under output_ppt."""
    print("=" * 70)
    print("PPT 학생 정보 업데이트")
    print("=" * 70)

    output_dir = Path(CONFIG["output_ppt_dir"])
    if not output_dir.exists():
        print(f"[ERROR] output_ppt 폴더 없음: {CONFIG['output_ppt_dir']}")
        return

    _ = load_student_info_csv()  # keep compatibility with prior flow

    ppt_files = []
    for p in output_dir.rglob("*.pptx"):
        stem_lower = p.stem.lower()
        if ("분석보고서" in p.stem) or ("analysis_report" in stem_lower):
            ppt_files.append(p)

    if not ppt_files:
        print("[ERROR] 보고서 PPT 파일을 찾지 못했습니다.")
        return

    print(f"\n대상 PPT: {len(ppt_files)}개\n")
    success_count = 0
    fail_count = 0

    for idx, ppt_file in enumerate(sorted(ppt_files), 1):
        organization, parsed, folder_name, parsed_date = _infer_folder_name_from_ppt(ppt_file, output_dir)
        student_name = parsed.get("student_name", ppt_file.stem)
        measurement_session = parsed.get("session", "")
        print(
            f"[{idx}/{len(ppt_files)}] {student_name} "
            f"(조직={organization}, 날짜={parsed_date or '-'}, 회차={measurement_session or '-'})"
        )

        folder_info = extract_folder_info(CONFIG["input_dir"], folder_name)
        if not folder_info and parsed.get("has_date") and measurement_session:
            fallback_folder = build_measurement_folder_name(
                student_name,
                parsed.get("date_yyyymmdd", ""),
                "",
            )
            folder_info = extract_folder_info(CONFIG["input_dir"], fallback_folder)

        if not folder_info:
            print(f"  [ERROR] input 폴더를 찾지 못함: {folder_name}")
            fail_count += 1
            continue

        student_name = folder_info["name"]
        affiliation = organization
        measurement_date = folder_info.get("measurement_date", parsed_date)

        if check_if_already_updated(str(ppt_file), student_name, affiliation, measurement_date):
            print("  [SKIP] 이미 반영됨")
            success_count += 1
            continue

        try:
            slide1_updated = update_slide1_text_boxes(
                str(ppt_file),
                student_name,
                affiliation,
                measurement_date,
            )
            update_header_slides(
                str(ppt_file),
                student_name,
                affiliation,
                measurement_date,
                start_slide_index=2,  # include page 3
            )

            if slide1_updated:
                print(f"  [OK] 업데이트 완료: {student_name}, {affiliation}, {measurement_date}")
                success_count += 1
            else:
                print("  [WARN] 슬라이드 1 대상 텍스트 박스를 찾지 못함")
                fail_count += 1
        except Exception as exc:
            print(f"  [ERROR] 업데이트 실패: {exc}")
            import traceback

            traceback.print_exc()
            fail_count += 1

    print("\n" + "=" * 70)
    print("완료")
    print("=" * 70)
    print(f"성공: {success_count}")
    print(f"실패: {fail_count}")
    print("=" * 70)


if __name__ == "__main__":
    configure_console_utf8()
    process_all_ppts()
