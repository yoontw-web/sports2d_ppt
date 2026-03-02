# -*- coding: utf-8 -*-
"""
Main entry point for Sports2D PPT Automation
"""
import os
import gc
import sys
import pandas as pd
import numpy as np
from scipy.interpolate import interp1d
from multiprocessing import Pool, cpu_count

# GUI 없는 백엔드 설정 (병렬 처리 호환성)
import matplotlib
matplotlib.use('Agg')

# Use direct imports to avoid potential circular issues
import jump_analysis
import graph_generator
import ppt_generator
from excel_manager import ExcelManager
from naming_utils import parse_measurement_folder_name, build_report_filename, normalize_offset_tag

# Configuration
INPUT_DIR = './input'
TEMPLATE_PATH = './template/master_tamplate.pptx'
OUTPUT_PPT_DIR = './output_ppt'
STUDENT_INFO_CSV = './student_info.csv'
DATA_DIR = './data'
FULL_BATCH_LANDING_OFFSETS = [-4, -3, -2, -1]


def configure_console_utf8():
    """Force UTF-8 console output when runtime supports stream reconfigure."""
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def get_organization_from_folder(folder_path):
    """학생 폴더 경로에서 조직(학원)명 추출."""
    parent_name = os.path.basename(os.path.dirname(folder_path))
    if parent_name and parent_name != 'input':
        return parent_name
    return '미분류'


def get_output_charts_dir(output_ppt_dir, folder_path, offset_tag: str = ""):
    """output_ppt 하위 학원별 이미지 저장 경로 반환."""
    organization = get_organization_from_folder(folder_path)
    folder_name = os.path.basename(folder_path)
    base_dir = os.path.join(output_ppt_dir, organization, '_images', folder_name)
    offset_norm = normalize_offset_tag(offset_tag)
    if offset_norm:
        return os.path.join(base_dir, offset_norm)
    return base_dir


def generate_ppt_filename(folder_path, folder_name, offset_tag: str = ""):
    """
    PPT 파일명 생성:
    - 신규: student_1_inha_20260203_2_분석보고서.pptx
    - 구형: student_1_inha_20260203_분석보고서.pptx

    Args:
        folder_path: 전체 경로 (c:/.../input/inha/student_1_20260203)
        folder_name: 폴더명 (student_1_20260203)

    Returns:
        str: PPT 파일명
    """
    # 조직명 추출
    organization = get_organization_from_folder(folder_path)
    parsed = parse_measurement_folder_name(folder_name)

    return build_report_filename(
        student_name=parsed.get('student_name', folder_name),
        organization=organization,
        date_yyyymmdd=parsed.get('date_yyyymmdd', ''),
        session=parsed.get('session', ''),
        fallback_name=folder_name,
        offset_tag=offset_tag,
    )


def generate_all_charts(student_folder, output_dir, student_info=None, threshold=0.045, landing_offset_frames=-1):
    """Generates all required charts for a student"""
    os.makedirs(output_dir, exist_ok=True)

    # Process data
    result, errors = jump_analysis.process_student(
        student_folder,
        student_info or {},
        threshold=threshold,
        landing_offset_frames=landing_offset_frames
    )
    if not result:
        print(f"      [Error] Analysis failed: {errors}")
        return None
    
    trc_df = result['trc_df']
    mot_df = result['mot_df']
    events = result['events']
    variables = result['variables']
    time = trc_df['Time'].values
    total_frames = len(trc_df)
    
    events_pct = jump_analysis.normalize_events_to_percentage(events, total_frames)
    start_idx = events['jump_region_start']
    end_idx = events['jump_region_end']
    
    print(f"      [Range] Frames {start_idx} to {end_idx}")
    
    hip_y = jump_analysis.smooth_data(trc_df['Hip_Y'].values)
    hip_velocity = jump_analysis.calculate_velocity(hip_y, time)
    
    def normalize_segment(data_array, s_idx, e_idx, target_len=101):
        try:
            segment = data_array[s_idx:e_idx+1]
            if len(segment) < 2: return np.zeros(target_len)
            x_original = np.linspace(0, 100, len(segment))
            x_new = np.linspace(0, 100, target_len)
            interp_func = interp1d(x_original, segment, kind='linear', fill_value="extrapolate")
            return interp_func(x_new)
        except: return np.zeros(target_len)

    hip_y_norm = normalize_segment(hip_y, start_idx, end_idx)
    hip_v_norm = normalize_segment(hip_velocity, start_idx, end_idx)
    
    def find_column(df, candidates):
        for c in candidates:
            if c in df.columns:
                return df[c].values
        return np.zeros(len(df))

    # Shoulder Candidates (Exclusively shoulder)
    shoulder_candidates_r = ['shoulder_flex_r', 'right shoulder', 'shoulder_r']
    shoulder_candidates_l = ['shoulder_flex_l', 'left shoulder', 'shoulder_l']
    
    hip_ang_raw = find_column(mot_df, ['hip_flexion_r', 'right hip', 'hip_r'])
    knee_ang_raw = find_column(mot_df, ['knee_angle_r', 'right knee', 'knee_r'])
    ankle_ang_raw = find_column(mot_df, ['ankle_angle_r', 'right ankle', 'ankle_r'])
    arm_ang_raw = find_column(mot_df, shoulder_candidates_r)
    
    # 자동 다리/팔 선택
    leg_used = variables.get('leg_used', 'Right')
    if leg_used == 'Left':
        hip_ang_raw = find_column(mot_df, ['hip_flexion_l', 'left hip', 'hip_l'])
        knee_ang_raw = find_column(mot_df, ['knee_angle_l', 'left knee', 'knee_l'])
        ankle_ang_raw = find_column(mot_df, ['ankle_angle_l', 'left ankle', 'ankle_l'])
        
    arm_used = variables.get('arm_used', 'Right')
    if arm_used == 'Left':
        arm_ang_raw = find_column(mot_df, shoulder_candidates_l)
    
    hip_ang_norm = normalize_segment(hip_ang_raw, start_idx, end_idx)
    knee_ang_norm = normalize_segment(knee_ang_raw, start_idx, end_idx)
    ankle_ang_norm = normalize_segment(ankle_ang_raw, start_idx, end_idx)
    
    hip_av_norm = normalize_segment(jump_analysis.calculate_velocity(hip_ang_raw, time), start_idx, end_idx)
    knee_av_norm = normalize_segment(jump_analysis.calculate_velocity(knee_ang_raw, time), start_idx, end_idx)
    ankle_av_norm = normalize_segment(jump_analysis.calculate_velocity(ankle_ang_raw, time), start_idx, end_idx)
    
    arm_angle_norm = normalize_segment(arm_ang_raw, start_idx, end_idx)
    arm_velocity_raw = jump_analysis.calculate_velocity(arm_ang_raw, time)
    arm_velocity_norm = normalize_segment(arm_velocity_raw, start_idx, end_idx)
    arm_accel_norm = normalize_segment(jump_analysis.calculate_velocity(arm_velocity_raw, time), start_idx, end_idx)
    
    # 몸통 및 수평 속도 정규화 추가 (101프레임 통합용)
    trunk_ang_raw = jump_analysis.smooth_data(jump_analysis.find_column(mot_df, ['trunk_angle', 'trunk'], 'trunk'))
    trunk_ang_norm = normalize_segment(trunk_ang_raw, start_idx, end_idx)
    hip_v_x_raw = jump_analysis.calculate_velocity(trc_df['Hip_X'].values, time)
    hip_v_x_norm = normalize_segment(hip_v_x_raw, start_idx, end_idx)
    
    # --- Landing Heel Reach 추가 ---
    # 뒷꿈치(Heel)와 엉덩이(Hip) X좌표 추출
    heel_x_raw = jump_analysis.find_column(trc_df, ['RHeel_X', 'LHeel_X', 'Heel_X'])
    hip_x_raw = trc_df['Hip_X'].values
    
    # 101프레임 정규화
    heel_x_norm = normalize_segment(heel_x_raw, start_idx, end_idx)
    hip_x_norm = normalize_segment(hip_x_raw, start_idx, end_idx)
    
    # 착지 시점(landing_pct) 인덱스
    land_idx_norm = min(100, int(events_pct.get('landing_pct', 80)))
    
    # 리치 계산 (Heel - Hip), 단위 변환 (m -> cm)
    # 발이 엉덩이보다 앞에 있으므로 (오른쪽 방향이 더 큰 값) 양수가 나옴
    heel_reach_cm = (heel_x_norm[land_idx_norm] - hip_x_norm[land_idx_norm]) * 100
    # variables['ankle_offset_cm'] = max(0, heel_reach_cm)  # 삭제: jump_analysis.py의 정확한 값 사용
    
    # 백스윙 피크/속도 피크 지점의 퍼센티지 계산
    arm_bs_point = variables['arm_backswing_point']
    arm_bsv_point = variables['arm_backswing_velocity_point']
    start_idx = events['jump_region_start']
    end_idx = events['jump_region_end']
    
    range_idx = end_idx - start_idx
    backswing_pct = (arm_bs_point - start_idx) / range_idx * 100 if range_idx > 0 else 0
    backswing_vel_pct = (arm_bsv_point - start_idx) / range_idx * 100 if range_idx > 0 else 0
    
    # ═══════════════════════════════════════════════════════════
    # 모든 수치를 101프레임 정규화 데이터 기반으로 재산출 (표/그래프 동기화)
    # ═══════════════════════════════════════════════════════════
    low_idx_norm = min(100, int(events_pct['lowest_point_pct']))
    to_idx_norm = min(100, int(events_pct['takeoff_pct']))
    
    # Slide 5 (반동 단계 - 최저점) 수치 업데이트
    variables['trunk_angle_takeoff'] = trunk_ang_norm[low_idx_norm]
    variables['hip_angle_takeoff'] = hip_ang_norm[low_idx_norm]
    variables['knee_angle_takeoff'] = knee_ang_norm[low_idx_norm]
    variables['ankle_angle_takeoff'] = ankle_ang_norm[low_idx_norm]

    # 팔 백스윙 각도/속도 (정규화 데이터 기준으로 통일 - PPT 그래프와 엑셀 동기화)
    cm_start_idx = int(events_pct.get('countermovement_start_pct', 0) / 100 * 100)
    lowest_idx = int(events_pct.get('lowest_point_pct', 40) / 100 * 100)

    if lowest_idx > cm_start_idx:
        # 팔 백스윙 각도 (반동 구간 내 최솟값, lowest 포함)
        arm_backswing_segment = arm_angle_norm[cm_start_idx:lowest_idx+1]
        variables['arm_backswing_angle_max'] = np.min(arm_backswing_segment)

        # 팔 백스윙 속도 (반동 구간 내 최솟값, lowest 포함)
        arm_velocity_segment = arm_velocity_norm[cm_start_idx:lowest_idx+1]
        variables['arm_backswing_velocity_max'] = np.min(arm_velocity_segment)

    # Slide 9 (이륙 지표 - 이륙 시점) 수치 업데이트
    variables['takeoff_vertical_vel'] = hip_v_norm[to_idx_norm]
    variables['takeoff_horizontal_vel'] = hip_v_x_norm[to_idx_norm]
    # 각도는 속도를 기반으로 재계산
    v_y = variables['takeoff_vertical_vel']
    v_x = variables['takeoff_horizontal_vel']
    variables['takeoff_angle'] = np.degrees(np.arctan2(v_y, v_x)) if v_x != 0 else 90.0
    
    print(f"    - Creating chart files...")
    try:
        print("      * COM Descent")
        graph_generator.create_com_descent_graph(None, hip_y_norm, events_pct, f"{output_dir}/chart_com_descent.png")
        print("      * COM Velocity")
        graph_generator.create_com_velocity_graph(None, hip_v_norm, events_pct, f"{output_dir}/chart_com_velocity.png")
        print("      * Arm Backswing Angle")
        graph_generator.create_arm_backswing_angle_single(arm_angle_norm, events_pct, backswing_pct, f"{output_dir}/chart_arm_backswing_angle.png")
        print("      * Arm Backswing Velocity")
        graph_generator.create_arm_backswing_vel_single(arm_velocity_norm, events_pct, backswing_vel_pct, f"{output_dir}/chart_arm_backswing_vel.png")
        print("      * Lower Limb Angvel")
        graph_generator.create_lower_limb_angvel_graph(None, hip_av_norm, knee_av_norm, ankle_av_norm, events_pct, f"{output_dir}/chart_lower_limb_angvel.png")
        
        print("      * Max Angles")
        graph_generator.create_max_angles_bar_graph(hip_ang_norm, knee_ang_norm, ankle_ang_norm, events_pct, f"{output_dir}/chart_max_angles.png")
        
        print("      * Arm Swing Speed")
        prop_mid_pct = (events_pct['lowest_point_pct'] + events_pct['takeoff_pct']) / 2
        graph_generator.create_arm_swing_speed_graph(None, arm_velocity_norm, arm_accel_norm, backswing_pct, prop_mid_pct, events_pct, f"{output_dir}/chart_arm_swing_speed.png")
        
        print("      * Amortization Time")
        graph_generator.create_amortization_time_graph(None, hip_y_norm, events_pct, events['amortization_time'], f"{output_dir}/chart_amortization_time.png")
        print("      * Takeoff Vector")
        graph_generator.create_takeoff_vector_graph(variables['takeoff_horizontal_vel'], variables['takeoff_vertical_vel'], variables['takeoff_angle'], f"{output_dir}/chart_takeoff_vector.png")
        print("      * Hip Angvel")
        graph_generator.create_hip_angvel_single(hip_av_norm, events_pct, f"{output_dir}/chart_hip_angvel.png")
        print("      * Hip/Knee Angle")
        # 이 그래프는 요청 규칙으로 변환: 180 - 원본값
        # 음수면 180 초과 허용 (예: -6 -> 186)
        hip_ang_internal = 180 - hip_ang_norm
        knee_ang_internal = 180 - knee_ang_norm
        graph_generator.create_hip_knee_angle_single(hip_ang_internal, knee_ang_internal, events_pct, f"{output_dir}/chart_hip_knee_angle.png")
        print("      * Landing Offset")
        # 신규 착지 리치 그래프 생성 (양수값 기준)
        graph_generator.create_landing_offset_bar(variables['ankle_offset_cm'], f"{output_dir}/chart_landing_offset.png")
        
        # Frame Capture
        print("      * Frame Capture")
        video_exts = ('.mp4', '.mov', '.avi', '.mkv', '.m4v')
        video_files = [f for f in os.listdir(student_folder) if f.lower().endswith(video_exts)]
        video_files.sort(key=lambda name: (0 if '_m_' in name.lower() else 1, name.lower()))
        if video_files:
            captured = 0
            selected_video = None
            for video_file in video_files:
                selected_video = video_file
                captured = jump_analysis.capture_video_frames(
                    os.path.abspath(os.path.join(student_folder, video_file)),
                    events,
                    output_dir,
                )
                if captured > 0:
                    break
            if captured <= 0:
                print(f"      [Warning] Frame capture failed from all videos ({len(video_files)}): {selected_video}")
        else:
            print("      [Warning] No video file found for frame capture (.mp4/.mov/.avi/.mkv/.m4v)")
            
    except Exception as e:
        print(f"      [ERROR] Chart error: {e}")

    return result


def process_single_student(args):
    """
    단일 학생 처리 Worker 함수 (병렬 처리용)
    각 프로세스에서 독립적으로 실행됨

    Args:
        args: (
            folder,
            student_info,
            template_path,
            output_ppt_dir,
            skip_ppt,
            threshold,
            landing_offset_frames,
            offset_tag,
        )
    """
    (
        folder,
        student_info,
        template_path,
        output_ppt_dir,
        skip_ppt,
        threshold,
        landing_offset_frames,
        offset_tag,
    ) = args
    folder_name = os.path.basename(folder)
    offset_norm = normalize_offset_tag(offset_tag)

    try:
        organization = get_organization_from_folder(folder)
        charts_dir = get_output_charts_dir(output_ppt_dir, folder, offset_norm)
        os.makedirs(charts_dir, exist_ok=True)

        # 분석 및 그래프 생성 (Excel 데이터 필요하므로 항상 실행)
        result = generate_all_charts(
            folder,
            charts_dir,
            student_info,
            threshold=threshold,
            landing_offset_frames=landing_offset_frames,
        )

        if not result:
            return (
                folder_name,
                'fail',
                "분석 데이터(TRC/MOT) 처리 실패",
                None,
                None,
                None,
                charts_dir,
                landing_offset_frames,
                offset_norm,
            )

        # 조직명 일관성 고정
        result_student_info = dict(result.get('student_info', {}) or {})
        result_student_info['affiliation'] = organization
        result_student_info['landing_offset_frames'] = landing_offset_frames
        if 'name' not in result_student_info:
            result_student_info['name'] = student_info.get('name', folder_name)
        result['student_info'] = result_student_info

        # PPT 경로 계산 (skip인 경우에도 기존 파일 후처리용으로 사용)
        output_filename = generate_ppt_filename(folder, folder_name, offset_norm)
        org_output_dir = os.path.join(output_ppt_dir, organization)
        os.makedirs(org_output_dir, exist_ok=True)
        output_pptx = os.path.join(org_output_dir, output_filename)

        # PPT 생성 (skip_ppt=False인 경우만)
        ppt_status = 'skipped'
        if not skip_ppt:
            ppt_generator.generate_ppt(
                result,
                output_pptx,
                template_path,
                charts_dir,
                append_history=False,
            )
            ppt_status = 'ppt_generated'

        return (
            folder_name,
            'success',
            ppt_status,
            result.get('student_info', student_info),
            result.get('variables', {}),
            output_pptx,
            charts_dir,
            landing_offset_frames,
            offset_norm,
        )

    except Exception as e:
        return (folder_name, 'fail', str(e), None, None, None, None, landing_offset_frames, offset_norm)


def main():
    print("======================================================================")
    print("제자리멀리뛰기 분석 자동화 시스템 (병렬 처리 모드)")
    print("======================================================================")
    
    os.makedirs(OUTPUT_PPT_DIR, exist_ok=True)
    
    # student_info.csv 로드
    candidate_encodings = ['utf-8', 'cp949', 'euc-kr', 'utf-8-sig']
    student_info_df = pd.DataFrame()
    if os.path.exists(STUDENT_INFO_CSV):
        for enc in candidate_encodings:
            try:
                student_info_df = pd.read_csv(STUDENT_INFO_CSV, encoding=enc)
                print(f"  [Info] Loaded student_info.csv with {enc} encoding")
                break
            except:
                continue
    else:
        print("Warning: student_info.csv not found.")
    
    # 학생 폴더 목록 (재귀적으로 검색: input/inha/student_1 같은 구조 지원)
    from pathlib import Path
    input_path = Path(INPUT_DIR)
    student_folders = []

    for item in input_path.iterdir():
        if item.is_dir():
            # m 단위 TRC(*_m_*.trc)가 있으면 학생 폴더로 간주
            if list(item.glob('*_m_*.trc')):
                student_folders.append(str(item))
            else:
                # m 단위 TRC 파일이 없으면 하위 폴더 검색 (예: input/inha/student_1)
                for subfolder in item.iterdir():
                    if subfolder.is_dir() and list(subfolder.glob('*_m_*.trc')):
                        student_folders.append(str(subfolder))

    student_folders = sorted(student_folders)

    # 처리 대상 수집 (PPT 존재 시에도 분석/Excel 업데이트 수행)
    folders_to_process = []
    ppt_skip_count = 0
    total_variants = 0
    for folder in student_folders:
        folder_name = os.path.basename(folder)

        # student_info 매칭
        student_info = {}

        # 폴더명 파싱
        # 예: student_1_20260203_2 -> student_1, 2026-02-03, 회차 2
        parsed = parse_measurement_folder_name(folder_name)
        student_name = parsed.get('student_name', folder_name)
        measurement_date = parsed.get('measurement_date', '')
        measurement_session = parsed.get('session', '')

        # CSV에서 학생명으로 매칭
        if not student_info_df.empty:
            match = student_info_df[student_info_df['name'] == student_name]
            if not match.empty:
                student_info = match.iloc[0].to_dict()

        # 폴더명 날짜를 항상 추가 (CSV 날짜보다 우선)
        if measurement_date:
            student_info['measurement_date'] = measurement_date
        if measurement_session:
            student_info['measurement_session'] = measurement_session
        # CSV에 없는 학생도 최소한 name은 설정
        if 'name' not in student_info:
            student_info['name'] = student_name

        # affiliation은 폴더 기준으로 고정 (CSV 값과 충돌 방지)
        parent_folder_name = os.path.basename(os.path.dirname(folder))
        if parent_folder_name and parent_folder_name != 'input':
            student_info['affiliation'] = parent_folder_name
        else:
            student_info['affiliation'] = '미분류'

        # 전체 실행은 고정 4오프셋으로 fan-out
        for landing_offset_frames in FULL_BATCH_LANDING_OFFSETS:
            offset_tag = normalize_offset_tag(landing_offset_frames)
            ppt_filename = generate_ppt_filename(folder, folder_name, offset_tag=offset_tag)
            organization = get_organization_from_folder(folder)
            ppt_path = os.path.join(OUTPUT_PPT_DIR, organization, ppt_filename)
            if os.path.exists(ppt_path):
                ppt_skip_count += 1
            total_variants += 1
            folders_to_process.append(
                (
                    folder,
                    dict(student_info),
                    TEMPLATE_PATH,
                    OUTPUT_PPT_DIR,
                    False,
                    0.045,
                    landing_offset_frames,
                    offset_tag,
                )
            )

    total_count = len(student_folders)
    to_process_count = len(folders_to_process)

    print(
        f"  [Info] 전체 {total_count}명 처리 예정 "
        f"(오프셋 버전: {len(FULL_BATCH_LANDING_OFFSETS)}개, 총 작업: {total_variants}개, "
        f"기존 PPT 존재: {ppt_skip_count}개)"
    )

    if to_process_count == 0:
        print("  [Info] 처리할 대상이 없습니다.")
        return

    # 병렬 처리 설정
    num_workers = max(1, cpu_count() - 1)  # 최소 1개, 시스템 안정성 위해 1개 코어 여유
    print(f"  [Info] 병렬 처리 시작 (워커 수: {num_workers})")
    print("="*70)

    success_count = 0
    failure_list = []
    ppt_generated_count = 0
    ppt_skipped_count = 0
    excel_updated_count = 0
    history_updated_count = 0
    excel_mgr = ExcelManager(data_dir=DATA_DIR)
    processed_organizations = set()
    history_targets = {}

    # Pool을 이용한 병렬 처리
    with Pool(processes=num_workers) as pool:
        for i, result in enumerate(pool.imap_unordered(process_single_student, folders_to_process), 1):
            (
                folder_name,
                status,
                msg,
                student_payload,
                variables,
                output_pptx,
                charts_dir,
                landing_offset_frames,
                offset_tag,
            ) = result
            offset_display = offset_tag or normalize_offset_tag(landing_offset_frames)

            if status == 'success':
                success_count += 1
                # 상태 메시지 파싱
                if 'ppt_generated' in msg:
                    ppt_generated_count += 1
                    status_icon = "[PPT+Excel]"
                elif 'skipped' in msg:
                    ppt_skipped_count += 1
                    status_icon = "[Excel]"

                # Excel 자동 누적(부모 프로세스에서 순차 처리)
                try:
                    if student_payload and variables:
                        excel_payload = dict(student_payload)
                        excel_payload['landing_offset_frames'] = landing_offset_frames
                        excel_mgr.append_data(excel_payload, variables)
                        organization = student_payload.get('affiliation', '미분류')
                        processed_organizations.add(organization)
                        excel_updated_count += 1
                        print(f"  [EXCEL][AUTO] {folder_name}({offset_display}) -> {organization}.xlsx")
                except Exception as e:
                    print(f"  [EXCEL][WARN] {folder_name} 자동 누적 실패: {e}")

                # 히스토리 후처리 대상 수집 (마지막에 1회 반영)
                try:
                    if output_pptx and os.path.exists(output_pptx):
                        history_targets[output_pptx] = (
                            student_payload or {},
                            variables or {},
                            charts_dir,
                        )
                except Exception:
                    pass

                print(f"[{i}/{to_process_count}] {status_icon} {folder_name}({offset_display}) - {msg}")
            else:
                failure_list.append((folder_name, msg))
                print(f"[{i}/{to_process_count}] [FAIL] {folder_name}({offset_display}) - {msg}")

            # 50명마다 메모리 정리 (병렬이므로 더 자주)
            if i % 50 == 0:
                gc.collect()
                print(f"  [Memory Cleanup] {i}명 처리 완료")

    # 조직별 정렬
    for organization in sorted(processed_organizations):
        try:
            excel_mgr.sort_excel_data(organization)
        except Exception as e:
            print(f"  [EXCEL][WARN] {organization} 정렬 실패: {e}")

    # 히스토리 슬라이드 최종 반영(엑셀 누적/정렬 완료 후)
    if history_targets:
        try:
            from history_postprocessor import append_history_pages

            for ppt_path in sorted(history_targets.keys()):
                student_payload, variables, charts_dir = history_targets[ppt_path]
                try:
                    append_history_pages(
                        ppt_path,
                        {
                            "student_info": student_payload,
                            "variables": variables,
                        },
                        charts_dir,
                        options={
                            "history_compare_count": 3,
                            "mini_charts_per_slide": 4,
                            "exclude_same_date_history": True,
                        },
                    )
                    history_updated_count += 1
                    print(f"  [HISTORY] updated: {os.path.basename(ppt_path)}")
                except Exception as e:
                    print(f"  [HISTORY][WARN] {os.path.basename(ppt_path)} 후처리 실패: {e}")
        except Exception as e:
            print(f"  [HISTORY][WARN] 후처리 모듈 로드 실패: {e}")
    
    # 최종 요약
    print("\n" + "="*70)
    print(" 최종 분석 결과 요약")
    print("="*70)
    print(f"  - 전체 대상: {total_count}명")
    print(f"  - 총 작업(오프셋 포함): {to_process_count}개")
    print(f"  - 성공: {success_count}명")
    print(f"    ∙ PPT 생성: {ppt_generated_count}명")
    print(f"    ∙ PPT Skip (Excel만): {ppt_skipped_count}명")
    print(f"    ∙ Excel 업데이트: {excel_updated_count}명")
    print(f"    ∙ History 후처리: {history_updated_count}명")
    print(f"  - 실패: {len(failure_list)}명")

    if failure_list:
        print("\n[FAIL] 실패 명단 및 사유:")
        for name, reason in failure_list:
            print(f"  - {name}: {reason}")
    
    print("="*70)
    print(f"완료! 출력 폴더: {os.path.abspath(OUTPUT_PPT_DIR)}")
    print("="*70)


if __name__ == '__main__':
    configure_console_utf8()
    main()

