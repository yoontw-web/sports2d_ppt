# -*- coding: utf-8 -*-
"""
inha_2 폴더 일괄 이름 변경
생성 시간 순서대로 t1_20260220, t2_20260220, ... 형식으로 변경
"""

import os
from pathlib import Path

def rename_folders():
    # 설정
    base_dir = r'c:\Users\yto11\Desktop\sports2d_PPT\input\inha_2'
    date_suffix = '20260220'

    # 폴더 목록을 생성 시간 순으로 정렬
    folders = []
    for item in os.listdir(base_dir):
        item_path = os.path.join(base_dir, item)
        if os.path.isdir(item_path):
            folders.append((item, os.path.getctime(item_path)))

    # 생성 시간 순으로 정렬 (오래된 것부터)
    folders.sort(key=lambda x: x[1])

    # 실제 변경
    print("=" * 80)
    print(f"총 {len(folders)}개 폴더 이름 변경 중...")
    print("=" * 80)
    print("\n폴더명 변경 중...")
    success_count = 0
    error_count = 0

    for i, (folder_name, _) in enumerate(folders, 1):
        old_path = os.path.join(base_dir, folder_name)
        new_name = f't{i}_{date_suffix}'
        new_path = os.path.join(base_dir, new_name)

        try:
            os.rename(old_path, new_path)
            print(f"[OK] [{i:2}/{len(folders)}] {new_name}")
            success_count += 1
        except Exception as e:
            print(f"[ERR] [{i:2}/{len(folders)}] {folder_name} -> {e}")
            error_count += 1

    # 결과 요약
    print("\n" + "=" * 80)
    print(f"완료! 성공: {success_count}개, 실패: {error_count}개")
    print("=" * 80)

if __name__ == '__main__':
    rename_folders()
