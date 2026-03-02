# -*- coding: utf-8 -*-
"""Export jump-analysis variables to organization Excel files."""

from __future__ import annotations

import os
import sys
from pathlib import Path

import pandas as pd

from excel_manager import ExcelManager
from jump_analysis import process_student
from naming_utils import parse_measurement_folder_name


SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = SCRIPT_DIR

CONFIG = {
    "input_dir": os.path.join(PROJECT_ROOT, "input"),
    "student_info_path": os.path.join(PROJECT_ROOT, "student_info.csv"),
    "data_dir": os.path.join(PROJECT_ROOT, "data"),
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


def load_student_info():
    """Load student_info.csv with encoding fallback."""
    for enc in ("utf-8", "utf-8-sig", "cp949", "euc-kr"):
        try:
            return pd.read_csv(CONFIG["student_info_path"], encoding=enc)
        except FileNotFoundError:
            print(f"[ERROR] student_info.csv not found: {CONFIG['student_info_path']}")
            return pd.DataFrame()
        except UnicodeDecodeError:
            continue
        except Exception as exc:
            print(f"[ERROR] student_info.csv load failed ({enc}): {exc}")
            return pd.DataFrame()
    print("[ERROR] student_info.csv encoding detection failed")
    return pd.DataFrame()


def get_student_folders():
    """Return student folders that contain *_m_*.trc files."""
    input_dir = Path(CONFIG["input_dir"])
    if not input_dir.exists():
        print(f"[ERROR] input folder not found: {CONFIG['input_dir']}")
        return []

    folders = []
    for item in input_dir.iterdir():
        if not item.is_dir():
            continue
        if list(item.glob("*_m_*.trc")):
            folders.append(item)
            continue

        for sub in item.iterdir():
            if sub.is_dir() and list(sub.glob("*_m_*.trc")):
                folders.append(sub)

    return sorted(folders)


def _organization_from_folder(folder: Path) -> str:
    parent = folder.parent.name
    return parent if parent and parent != "input" else "미분류"


def export_all_to_excel():
    """Run analysis for all folders and append results to Excel."""
    print("=" * 70)
    print("엑셀 데이터 축적 시작")
    print("=" * 70)

    excel_mgr = ExcelManager(data_dir=CONFIG["data_dir"])
    student_info_df = load_student_info()
    student_folders = get_student_folders()

    if not student_folders:
        print("[ERROR] 처리할 학생 폴더가 없습니다.")
        return

    print(f"\n총 {len(student_folders)}개 폴더 발견")
    print(f"student_info.csv 행 수: {len(student_info_df)}\n")

    ok = 0
    fail = 0
    processed_orgs = set()

    for idx, folder in enumerate(student_folders, 1):
        folder_name = folder.name
        folder_path = str(folder)
        org = _organization_from_folder(folder)

        parsed = parse_measurement_folder_name(folder_name)
        student_name = parsed.get("student_name", folder_name)
        measurement_date = parsed.get("measurement_date", "")
        measurement_session = parsed.get("session", "")

        print(
            f"[{idx}/{len(student_folders)}] "
            f"{student_name} (조직={org}, 날짜={measurement_date}, 회차={measurement_session or '-'})"
        )

        try:
            student_info = {"name": student_name, "affiliation": org}
            if measurement_date:
                student_info["measurement_date"] = measurement_date
            if measurement_session:
                student_info["measurement_session"] = measurement_session

            if not student_info_df.empty and "name" in student_info_df.columns:
                match = student_info_df[student_info_df["name"] == student_name]
                if not match.empty:
                    from_csv = match.iloc[0].to_dict()
                    from_csv["affiliation"] = org
                    if measurement_date:
                        from_csv["measurement_date"] = measurement_date
                    if measurement_session:
                        from_csv["measurement_session"] = measurement_session
                    student_info = from_csv

            result, errors = process_student(folder_path, student_info)
            if not result:
                print(f"  [FAIL] 분석 실패: {errors}")
                fail += 1
                continue

            payload_info = dict(result.get("student_info", {}) or {})
            payload_info.setdefault("name", student_name)
            payload_info["affiliation"] = org
            if measurement_date:
                payload_info["measurement_date"] = measurement_date
            if measurement_session:
                payload_info["measurement_session"] = measurement_session
            if "landing_offset_frames" in student_info:
                payload_info["landing_offset_frames"] = student_info["landing_offset_frames"]

            variables = dict(result.get("variables", {}) or {})
            excel_mgr.append_data(payload_info, variables)
            processed_orgs.add(org)
            ok += 1
        except Exception as exc:
            print(f"  [ERROR] 처리 중 예외: {exc}")
            import traceback

            traceback.print_exc()
            fail += 1

    if processed_orgs:
        print("\n" + "=" * 70)
        print("엑셀 정렬")
        print("=" * 70)
        for org in sorted(processed_orgs):
            try:
                excel_mgr.sort_excel_data(org)
            except Exception as exc:
                print(f"  [WARN] 정렬 실패 ({org}): {exc}")

    print("\n" + "=" * 70)
    print("처리 완료")
    print("=" * 70)
    print(f"성공: {ok}")
    print(f"실패: {fail}")
    print(f"저장 위치: {CONFIG['data_dir']}")
    print("=" * 70)


if __name__ == "__main__":
    configure_console_utf8()
    export_all_to_excel()
