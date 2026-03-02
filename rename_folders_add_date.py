# -*- coding: utf-8 -*-
"""
기존 학생 폴더에 측정일자 추가
student_1 → student_1_20260203
"""

import os
from pathlib import Path

INHA_DIR = r'c:\Users\yto11\Desktop\sports2d_PPT\input\inha'
DATE_SUFFIX = '20260203'  # 측정일자

def rename_folders_with_date():
    """모든 학생 폴더에 날짜 추가"""
    inha_path = Path(INHA_DIR)

    if not inha_path.exists():
        print(f"[ERROR] 폴더가 존재하지 않습니다: {INHA_DIR}")
        return

    renamed_count = 0
    skipped_count = 0

    # 폴더 목록 가져오기
    folders = [f for f in inha_path.iterdir() if f.is_dir()]

    print(f"총 {len(folders)}개 폴더 발견")
    print("="*70)

    for folder in sorted(folders):
        old_name = folder.name

        # 이미 날짜가 포함된 폴더는 건너뛰기
        if '_' in old_name and len(old_name.split('_')[-1]) == 8:
            print(f"[SKIP] {old_name} (이미 날짜 포함됨)")
            skipped_count += 1
            continue

        # 새 이름: student_X_20260203
        new_name = f"{old_name}_{DATE_SUFFIX}"
        new_path = folder.parent / new_name

        # 이름 변경
        try:
            folder.rename(new_path)
            print(f"[OK] {old_name} -> {new_name}")
            renamed_count += 1
        except Exception as e:
            print(f"[ERROR] {old_name} rename failed: {e}")

    print("="*70)
    print(f"완료: {renamed_count}개 변경, {skipped_count}개 건너뜀")


if __name__ == "__main__":
    print("input/inha 폴더의 학생 폴더에 측정일자 추가")
    print("="*70)
    rename_folders_with_date()
