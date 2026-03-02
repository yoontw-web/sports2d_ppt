# -*- coding: utf-8 -*-
"""
영상 좌우반전 도구
왼쪽을 바라보고 점프하는 영상을 오른쪽 방향으로 반전시킵니다.

사용법:
    python flip_videos.py
    
    또는 폴더 지정:
    python flip_videos.py --input ./my_videos --output ./flipped
"""
import cv2
import os
import argparse
from pathlib import Path


def flip_video(input_path, output_path):
    """영상을 좌우반전하여 저장"""
    print(f"  반전 중: {os.path.basename(input_path)}")
    
    cap = cv2.VideoCapture(input_path)
    if not cap.isOpened():
        print(f"    [ERROR] 영상을 열 수 없음: {input_path}")
        return False
    
    # 영상 정보
    fps = cap.get(cv2.CAP_PROP_FPS)
    width = int(cap.get(cv2.CAP_PROP_FRAME_WIDTH))
    height = int(cap.get(cv2.CAP_PROP_FRAME_HEIGHT))
    total_frames = int(cap.get(cv2.CAP_PROP_FRAME_COUNT))
    
    # 출력 설정 (mp4 코덱)
    fourcc = cv2.VideoWriter_fourcc(*'mp4v')
    out = cv2.VideoWriter(output_path, fourcc, fps, (width, height))
    
    frame_count = 0
    while True:
        ret, frame = cap.read()
        if not ret:
            break
        
        # 좌우반전 (1 = horizontal flip)
        flipped = cv2.flip(frame, 1)
        out.write(flipped)
        frame_count += 1
        
        # 진행률 표시 (10% 단위)
        if frame_count % (total_frames // 10 + 1) == 0:
            progress = (frame_count / total_frames) * 100
            print(f"    진행: {progress:.0f}%")
    
    cap.release()
    out.release()
    print(f"    완료: {os.path.basename(output_path)}")
    return True


def process_folder(input_folder, output_folder):
    """폴더 내 모든 영상 처리"""
    # 지원 형식
    video_extensions = {'.mp4', '.mov', '.avi', '.mkv', '.wmv'}
    
    # 출력 폴더 생성
    os.makedirs(output_folder, exist_ok=True)
    
    # 영상 파일 찾기
    input_path = Path(input_folder)
    video_files = [f for f in input_path.iterdir() 
                   if f.suffix.lower() in video_extensions]
    
    if not video_files:
        print(f"영상 파일이 없습니다: {input_folder}")
        return
    
    print(f"\n{'='*50}")
    print(f"영상 좌우반전 시작")
    print(f"입력: {input_folder}")
    print(f"출력: {output_folder}")
    print(f"파일 수: {len(video_files)}개")
    print(f"{'='*50}\n")
    
    success_count = 0
    for video_file in video_files:
        # 출력 파일명 (확장자는 .mp4로 통일)
        output_name = video_file.stem + "_flipped.mp4"
        output_path = os.path.join(output_folder, output_name)
        
        if flip_video(str(video_file), output_path):
            success_count += 1
    
    print(f"\n{'='*50}")
    print(f"완료: {success_count}/{len(video_files)}개 반전됨")
    print(f"출력 폴더: {output_folder}")
    print(f"{'='*50}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="영상 좌우반전 도구")
    parser.add_argument("--input", "-i", default="./videos_to_flip",
                        help="입력 폴더 (기본: ./videos_to_flip)")
    parser.add_argument("--output", "-o", default="./flipped_videos",
                        help="출력 폴더 (기본: ./flipped_videos)")
    
    args = parser.parse_args()
    process_folder(args.input, args.output)
