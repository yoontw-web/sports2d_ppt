# -*- coding: utf-8 -*-
"""
제자리멀리뛰기 분석 자동화 시스템
Standing Long Jump Analysis Automation

Main script for processing TRC/MOT files and generating PPT reports.
"""

import os
import glob
import pandas as pd
import numpy as np
import cv2
import tempfile
import shutil
import uuid

def _open_video_capture(video_path):
    """Open VideoCapture with unicode-path fallback by copying to temp ASCII path."""
    cap = cv2.VideoCapture(video_path)
    if cap.isOpened():
        return cap, None
    cap.release()

    temp_copy_path = None
    try:
        ext = os.path.splitext(video_path)[1] or ".mp4"
        temp_copy_path = os.path.join(tempfile.gettempdir(), f"sports2d_video_{uuid.uuid4().hex}{ext}")
        shutil.copy2(video_path, temp_copy_path)
        cap = cv2.VideoCapture(temp_copy_path)
        if cap.isOpened():
            return cap, temp_copy_path
        cap.release()
    except Exception:
        pass
    return None, temp_copy_path


def _imwrite_unicode(path, frame):
    """Write image to unicode path safely on Windows/OpenCV."""
    ext = os.path.splitext(path)[1] or ".png"
    ok, encoded = cv2.imencode(ext, frame)
    if not ok:
        return False
    try:
        encoded.tofile(path)
        return True
    except Exception:
        return False


def capture_video_frames(video_path, events, output_dir):
    """Capture key event frames from a video. Returns number of saved images."""
    if not os.path.exists(video_path):
        print(f"      [Warning] Video not found: {video_path}")
        return 0

    os.makedirs(output_dir, exist_ok=True)

    # Map events to image filenames
    # Use lowest_point for countermovement frame (consistent with arm angle constraint)
    mapping = {
        'lowest_point': 'frame_countermovement.png',
        'propulsion_mid': 'frame_propulsion.png',
        'takeoff': 'frame_takeoff.png',
        'flight_capture': 'frame_flight.png',
        'landing': 'frame_landing.png'
    }

    targets = []
    for event_key, filename in mapping.items():
        if event_key in events:
            try:
                frame_idx = int(events[event_key])
            except Exception:
                continue
            if frame_idx >= 0:
                targets.append((frame_idx, event_key, filename))

    if not targets:
        return 0

    targets.sort(key=lambda x: x[0])

    cap, temp_copy_path = _open_video_capture(video_path)
    if cap is None:
        print(f"      [Warning] Could not open video: {video_path}")
        return 0

    total_frames = int(cap.get(cv2.CAP_PROP_FRAME_COUNT) or 0)
    if total_frames > 0:
        max_idx = max(0, total_frames - 1)
        targets = [(min(max(0, idx), max_idx), key, fn) for idx, key, fn in targets]

    targets_by_idx = {}
    for frame_idx, event_key, filename in targets:
        targets_by_idx.setdefault(frame_idx, []).append((event_key, filename))
    ordered_indices = sorted(targets_by_idx.keys())

    current_idx = -1
    current_frame = None
    saved_count = 0
    first_decoded_frame = None
    try:
        for target_idx in ordered_indices:
            ret = False
            while current_idx < target_idx:
                ret, frame = cap.read()
                if not ret:
                    break
                current_idx += 1
                current_frame = frame
                if first_decoded_frame is None and frame is not None:
                    first_decoded_frame = frame

            if not ret or current_idx != target_idx or current_frame is None:
                # Fallback to direct random access for codecs with weak sequential seek behavior.
                try:
                    cap.set(cv2.CAP_PROP_POS_FRAMES, float(max(0, target_idx)))
                    ok, frame = cap.read()
                except Exception:
                    ok, frame = False, None
                if ok and frame is not None:
                    current_frame = frame
                    current_idx = target_idx
                    ret = True
                    if first_decoded_frame is None:
                        first_decoded_frame = frame

            if ret and current_idx == target_idx and current_frame is not None:
                for event_key, filename in targets_by_idx[target_idx]:
                    out_path = os.path.join(output_dir, filename)
                    if _imwrite_unicode(out_path, current_frame):
                        saved_count += 1
                    else:
                        print(f"      [Warning] Failed to save frame image: {out_path}")
            else:
                for event_key, _filename in targets_by_idx[target_idx]:
                    print(f"      [Warning] Failed to capture frame {target_idx} for {event_key}")

        # Ensure slide-2 frame files exist whenever at least one frame was decoded.
        if first_decoded_frame is not None:
            for filename in mapping.values():
                out_path = os.path.join(output_dir, filename)
                if not os.path.exists(out_path):
                    if _imwrite_unicode(out_path, first_decoded_frame):
                        saved_count += 1
                        print(f"      [Warning] Filled missing frame with fallback image: {filename}")
    finally:
        cap.release()
        if temp_copy_path and os.path.exists(temp_copy_path):
            try:
                os.remove(temp_copy_path)
            except Exception:
                pass
    return saved_count
from scipy import signal
from scipy.interpolate import interp1d
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
import warnings
from datetime import datetime

warnings.filterwarnings('ignore')

# Configure matplotlib for Korean font
plt.rcParams['font.family'] = 'Noto Sans KR'
plt.rcParams['axes.unicode_minus'] = False

# ==============================================================================
# CONFIGURATION
# ==============================================================================

# 스크립트 위치 기준 상대 경로 (이식성)
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = SCRIPT_DIR  # jump_analysis.py는 프로젝트 루트에 있음

CONFIG = {
    'input_dir': os.path.join(PROJECT_ROOT, 'input'),
    'output_dir': os.path.join(PROJECT_ROOT, 'output_ppt'),
    'template_path': os.path.join(PROJECT_ROOT, 'template', 'master_tamplate.pptx'),
    'student_info_path': os.path.join(PROJECT_ROOT, 'student_info.csv'),
    'fps': 60,  # Frame rate
    'normalized_frames': 101,  # Normalize jump to 101 frames (0-100%)
}

# ==============================================================================
# DATA PARSERS
# ==============================================================================

def parse_trc(filepath):
    """Parse TRC file and return DataFrame with marker coordinates."""
    try:
        # Try different encodings
        for encoding in ['utf-8', 'cp949', 'euc-kr', 'latin-1']:
            try:
                with open(filepath, 'r', encoding=encoding) as f:
                    lines = f.readlines()
                break
            except UnicodeDecodeError:
                continue
        
        # Line 4 contains marker names (tab-separated)
        marker_line = lines[3].strip().split('\t')
        markers = [m for m in marker_line[2:] if m]  # Skip Frame# and Time
        
        # Read data starting from line 6
        df = pd.read_csv(filepath, sep='\t', skiprows=5, header=None, encoding=encoding)
        
        # Build column names: Frame, Time, then X, Y, Z for each marker
        columns = ['Frame', 'Time']
        for marker in markers:
            columns.extend([f'{marker}_X', f'{marker}_Y', f'{marker}_Z'])
        
        # Trim columns to match data
        df = df.iloc[:, :len(columns)]
        df.columns = columns

        # NaN 값 처리: 첫 NaN이 나타나는 행 이전까지만 사용
        if df.isnull().any().any():  # NaN이 존재하는 경우
            # 각 행별로 NaN 존재 여부 확인
            has_nan = df.isnull().any(axis=1)
            # 첫 NaN이 나타나는 행 인덱스 찾기
            first_nan_idx = has_nan.idxmax() if has_nan.any() else len(df)
            # 첫 NaN 이전까지만 자르기
            if first_nan_idx > 0:
                df = df.iloc[:first_nan_idx].copy()
                print(f"  [TRC] NaN detected at frame {first_nan_idx}, truncated to {len(df)} frames")

        return df
    except Exception as e:
        print(f"[ERROR] Failed to parse TRC: {filepath} - {e}")
        return None


def parse_mot(filepath):
    """Parse MOT file and return DataFrame with joint angles."""
    try:
        # Try different encodings
        encoding = 'utf-8'
        for enc in ['utf-8', 'cp949', 'euc-kr', 'latin-1']:
            try:
                with open(filepath, 'r', encoding=enc) as f:
                    lines = f.readlines()
                encoding = enc
                break
            except UnicodeDecodeError:
                continue
        
        # Find header line (containing 'time') and end of header
        header_idx = -1
        for i, line in enumerate(lines):
            if 'time' in line.lower():
                header_idx = i
                break
        
        if header_idx == -1:
            return None
            
        # Column names are the tab-separated values on the header line
        col_line = lines[header_idx].strip().split('\t')
        
        # Read data skipping everything up to and including the header line
        df = pd.read_csv(filepath, sep='\t', skiprows=header_idx + 1, header=None, encoding=encoding)
        df.columns = col_line[:df.shape[1]]

        # NaN 값 처리: 첫 NaN이 나타나는 행 이전까지만 사용
        if df.isnull().any().any():  # NaN이 존재하는 경우
            # 각 행별로 NaN 존재 여부 확인
            has_nan = df.isnull().any(axis=1)
            # 첫 NaN이 나타나는 행 인덱스 찾기
            first_nan_idx = has_nan.idxmax() if has_nan.any() else len(df)
            # 첫 NaN 이전까지만 자르기
            if first_nan_idx > 0:
                df = df.iloc[:first_nan_idx].copy()
                print(f"  [MOT] NaN detected at frame {first_nan_idx}, truncated to {len(df)} frames")

        return df
    except Exception as e:
        print(f"[ERROR] Failed to parse MOT: {filepath} - {e}")
        return None


def find_column(df, candidates, default_name=None):
    """Find a column in DataFrame from candidates."""
    for c in candidates:
        if c in df.columns:
            return df[c].values
    # 만약 하나도 없으면 0으로 채운 더미 데이터 반환
    return np.zeros(len(df))


def safe_op(func, data, default=0):
    """Helper for safe numpy operations."""
    if len(data) > 0:
        return func(data)
    return default


# ==============================================================================
# VELOCITY AND ACCELERATION CALCULATIONS
# ==============================================================================

def calculate_velocity(data, time, method='central'):
    """Calculate velocity using central difference method with outlier removal."""
    if len(data) < 3:
        return np.zeros_like(data)
    
    dt = np.diff(time)
    velocity = np.zeros_like(data)
    
    if method == 'central':
        # Central difference for interior points
        for i in range(1, len(data) - 1):
            dv = (data[i + 1] - data[i - 1]) / (time[i + 1] - time[i - 1])
            # Suppress extreme outliers (likely from wrap-around or tracking errors)
            if abs(dv) > 5000:
                dv = 0
            velocity[i] = dv
        # Forward/backward difference for endpoints
        v0 = (data[1] - data[0]) / dt[0] if dt[0] > 0 else 0
        velocity[0] = v0 if abs(v0) < 5000 else 0
        vn = (data[-1] - data[-2]) / dt[-1] if dt[-1] > 0 else 0
        velocity[-1] = vn if abs(vn) < 5000 else 0
    
    return velocity


def calculate_acceleration(data, time):
    """Calculate acceleration (second derivative)."""
    velocity = calculate_velocity(data, time)
    acceleration = calculate_velocity(velocity, time)
    return acceleration


def smooth_data(data, window=5):
    """Apply Savitzky-Golay filter for smoothing."""
    if len(data) < window:
        return data
    return signal.savgol_filter(data, window, 3)


def calculate_fps_from_time(time_array, fallback_fps=60):
    """
    TRC 파일의 Time 배열에서 실제 FPS를 안정적으로 계산.

    Parameters:
    -----------
    time_array : np.ndarray
        TRC 파일의 Time 컬럼 데이터
    fallback_fps : float
        계산 실패 시 사용할 기본값

    Returns:
    --------
    float: 계산된 FPS (10~120 범위로 제한)
    """
    try:
        if time_array is None or len(time_array) < 2:
            return fallback_fps

        # 첫 프레임 간격으로 계산
        dt = time_array[1] - time_array[0]

        # 0이거나 음수면 fallback
        if dt <= 0:
            return fallback_fps

        fps = 1.0 / dt

        # Sanity check: 일반적인 영상 fps 범위 (10~120)
        if fps < 10 or fps > 120:
            # 여러 프레임의 평균으로 재계산 시도
            if len(time_array) >= 10:
                dt_avg = (time_array[9] - time_array[0]) / 9
                if dt_avg > 0:
                    fps = 1.0 / dt_avg

        # 최종 범위 제한
        fps = max(10.0, min(120.0, fps))

        return fps

    except Exception:
        return fallback_fps


# ==============================================================================
# MULTI-JUMP DETECTION HELPERS
# ==============================================================================

def find_all_flight_peaks(toe_y_smooth, ground_level, fps=60):
    """
    Detect all potential flight peaks (jump apexes) in the data.
    Uses scipy.signal.find_peaks with constraints to filter warm-up jumps.

    Returns list of dicts with peak_idx, peak_height, prominence.
    """
    from scipy.signal import find_peaks

    # Minimum height above ground for valid flight (5cm threshold)
    min_flight_height = ground_level + 0.05

    # Minimum frames between peaks (~0.5s at 60fps)
    min_distance = max(int(fps * 0.5), len(toe_y_smooth) // 10)

    # Find peaks with constraints
    peaks, properties = find_peaks(
        toe_y_smooth,
        height=min_flight_height,
        distance=min_distance,
        prominence=0.05  # 5cm minimum prominence
    )

    if len(peaks) == 0:
        # Fallback: return global maximum
        max_idx = np.argmax(toe_y_smooth)
        return [{
            'peak_idx': max_idx,
            'peak_height': toe_y_smooth[max_idx],
            'prominence': toe_y_smooth[max_idx] - ground_level
        }]

    # Build list of peak candidates
    candidates = []
    for i, peak_idx in enumerate(peaks):
        candidates.append({
            'peak_idx': peak_idx,
            'peak_height': toe_y_smooth[peak_idx],
            'prominence': properties['prominences'][i]
        })

    return candidates


def detect_landing_with_stabilization(landing_marker_priority, peak_idx, time, data_len, ground_level, takeoff_idx=None):
    """
    Detect landing frame using strict marker priority:
    1) Right heel -> 2) Left heel -> 3) Toes

    Landing logic for the selected marker:
    1) Find first baseline contact frame.
    2) If marker drops meaningfully below baseline (>= 3cm) within 5 frames
       after contact, shift landing to the valley minimum of that segment.
    3) If no baseline contact exists, use the first post-takeoff descent
       valley minimum.

    Args:
        landing_marker_priority: List of tuples (name, marker_y, marker_ground)
        peak_idx: Flight peak frame
        time: Time array (kept for compatibility)
        data_len: Data length
        ground_level: Global fallback ground level
        takeoff_idx: Takeoff frame (optional)

    Returns:
        int: landing frame
    """
    # Contact threshold above marker baseline.
    CONTACT_TOLERANCE = 0.003  # 3 mm
    # Extra meaningful drop below baseline to trigger landing-point correction.
    SIGNIFICANT_DROP = 0.03  # 3 cm
    # Ensure contact search starts after clear descent from peak.
    MIN_DESCENT_FROM_PEAK = 0.15  # 15 cm
    # Noise guards.
    DESCENT_EPS = 0.001
    RISE_EPS = 0.001
    RISE_CONFIRM_FRAMES = 3

    # Search windows (frame counts at ~60fps).
    NO_CONTACT_WINDOW = 120
    POST_CONTACT_WINDOW = 5

    def _find_first_descent_start(series, start_idx, end_idx):
        for idx in range(start_idx + 1, end_idx + 1):
            if series[idx] < series[idx - 1] - DESCENT_EPS:
                return idx - 1
        return None

    def _find_valley_min(series, start_idx, end_idx):
        """Find first valley minimum: descend then sustained rise."""
        if start_idx >= end_idx:
            return start_idx

        min_idx = start_idx
        rise_run = 0

        for idx in range(start_idx + 1, end_idx + 1):
            if series[idx] < series[min_idx]:
                min_idx = idx

            if series[idx] > series[idx - 1] + RISE_EPS:
                rise_run += 1
            else:
                rise_run = 0

            if idx > min_idx and rise_run >= RISE_CONFIRM_FRAMES:
                return min_idx

        return min_idx

    if not landing_marker_priority:
        print(f"  [WARNING] Landing markers unavailable -> fallback to end frame")
        return data_len - 1

    search_start = peak_idx + 5
    if takeoff_idx is not None:
        search_start = max(search_start, takeoff_idx + 1)
    search_start = min(max(0, search_start), data_len - 1)

    for marker_name, marker_y, marker_ground in landing_marker_priority:
        peak_height = marker_y[peak_idx]
        descent_threshold = peak_height - MIN_DESCENT_FROM_PEAK
        contact_threshold = marker_ground + CONTACT_TOLERANCE
        search_end = min(data_len - 1, search_start + NO_CONTACT_WINDOW)

        # Step 1: first baseline contact.
        contact_idx = None
        for idx in range(search_start, search_end + 1):
            if marker_y[idx] < descent_threshold and marker_y[idx] <= contact_threshold:
                contact_idx = idx
                break

        if contact_idx is not None:
            post_end = min(data_len - 1, contact_idx + POST_CONTACT_WINDOW)
            significant_threshold = marker_ground - SIGNIFICANT_DROP

            # Step 2: if significantly below baseline, use valley minimum.
            significant_idx = None
            for idx in range(contact_idx, post_end + 1):
                if marker_y[idx] <= significant_threshold:
                    significant_idx = idx
                    break

            if significant_idx is not None:
                landing_idx = _find_valley_min(marker_y, significant_idx, post_end)
                print(
                    f"  [LANDING-{marker_name}] contact={contact_idx}, "
                    f"significant_drop={significant_idx}, window_end={post_end}, min={landing_idx} "
                    f"(min_val={marker_y[landing_idx]:.4f})"
                )
                return landing_idx

            print(
                f"  [LANDING-{marker_name}] contact at Frame {contact_idx} "
                f"(value={marker_y[contact_idx]:.4f}, thr={contact_threshold:.4f})"
            )
            return contact_idx

        # Step 3: no baseline contact -> use first descent valley minimum.
        descent_start = _find_first_descent_start(marker_y, search_start, search_end)
        if descent_start is not None:
            valley_idx = _find_valley_min(marker_y, descent_start, search_end)
            print(
                f"  [LANDING-{marker_name}] no baseline contact -> valley min Frame {valley_idx} "
                f"(value={marker_y[valley_idx]:.4f})"
            )
            return valley_idx

        print(f"  [LANDING-{marker_name}] no contact/valley found")

    # Final fallback: global minimum in search window of highest-priority available marker.
    marker_name, marker_y, _ = landing_marker_priority[0]
    search_end = min(data_len - 1, search_start + NO_CONTACT_WINDOW)
    fallback_idx_rel = int(np.argmin(marker_y[search_start:search_end + 1]))
    fallback_idx = search_start + fallback_idx_rel
    print(
        f"  [WARNING] Landing fallback ({marker_name}) -> Frame {fallback_idx} "
        f"(value={marker_y[fallback_idx]:.4f}, ground={ground_level:.4f})"
    )
    return fallback_idx


def identify_takeoff_landing_for_peak(peak_idx, valid_foot_markers, landing_marker_priority, ground_level, time, data_len, threshold=0.045):
    """
    For a given flight peak, find the corresponding takeoff and landing frames.

    - Takeoff: backward search for foot at ground level
    - Landing: forward search using height OR velocity impact (hybrid: heel + toe fallback)
    """
    # Find takeoff (search backwards from peak, limited to 3 seconds)
    takeoff = peak_idx
    fps = 60
    search_limit = max(0, peak_idx - int(fps * 3))  # 최대 3초 전까지만 탐색

    print(f"  [TAKEOFF DEBUG] Peak={peak_idx}, Search range={peak_idx}→{search_limit}, "
          f"Ground={ground_level:.4f}m, Threshold={ground_level+threshold:.4f}m")

    for i in range(peak_idx, search_limit, -1):
        at_ground = False
        foot_values = []
        for m_idx, m in enumerate(valid_foot_markers):
            foot_values.append(f"F{m_idx}:{m[i]:.4f}")
            # 이륙 판단: 지면 + threshold
            if m[i] <= ground_level + threshold:
                at_ground = True
                print(f"  [TAKEOFF DEBUG] Frame {i}: {', '.join(foot_values)} → at_ground (F{m_idx})")
                break
        if at_ground:
            takeoff = i
            break

    # Find landing using hybrid method (heel-based + toe fallback)
    landing = detect_landing_with_stabilization(
        landing_marker_priority,
        peak_idx,
        time,
        data_len,
        ground_level,
        takeoff_idx=takeoff
    )

    return {'takeoff': takeoff, 'landing': landing}


def score_jump_candidate(takeoff, landing, peak_idx, hip_x, toe_y_smooth, ground_level):
    """
    Score a jump candidate based on horizontal distance and flight height.

    Primary criterion: Horizontal displacement (Distance)
    Secondary criterion: Maximum flight height

    Returns dict with distance_m, height_m, is_valid, score.
    """
    # Calculate horizontal displacement using Hip_X
    distance_m = abs(hip_x[landing] - hip_x[takeoff])

    # Calculate flight height above ground
    height_m = toe_y_smooth[peak_idx] - ground_level

    # Validity check: Distance >= 70cm and Height >= 10cm
    MIN_DISTANCE_M = 0.70  # 70cm (착지 후 작은 점프 제거)
    MIN_HEIGHT_M = 0.20    # 20cm (작은 점프 및 준비동작 제거, 기존 10cm에서 상향)
    is_valid = (distance_m >= MIN_DISTANCE_M and height_m >= MIN_HEIGHT_M)

    # Composite score: Primary = distance, Secondary = height
    # Weight distance heavily (1000x) to ensure it's the primary factor
    score = (distance_m * 1000) + height_m

    return {
        'distance_m': distance_m,
        'height_m': height_m,
        'is_valid': is_valid,
        'score': score
    }


def select_best_jump(trc_df, toe_y_smooth, valid_foot_markers, landing_marker_priority, ground_level, fps, threshold=0.045):
    """
    Main jump selection logic using Hybrid Approach:
    1. Detect all flight peaks using scipy.signal.find_peaks()
    2. For each peak, identify tentative takeoff and landing
    3. Calculate Distance = Hip_X_Landing - Hip_X_Takeoff
    4. Filter candidates with Distance < 50cm
    5. Select candidate with max Distance (primary) and max Height (secondary)

    Returns best candidate dict or None.
    """
    time = trc_df['Time'].values
    hip_x = trc_df['Hip_X'].values
    data_len = len(toe_y_smooth)

    # Step 1: Find all flight peaks
    all_peaks = find_all_flight_peaks(toe_y_smooth, ground_level, fps)
    print(f"  [DEBUG] Found {len(all_peaks)} flight peaks: {[p['peak_idx'] for p in all_peaks]}")

    # Step 2 & 3: For each peak, identify takeoff/landing and score
    candidates = []
    for peak_info in all_peaks:
        peak_idx = peak_info['peak_idx']

        # Get takeoff and landing for this peak
        events = identify_takeoff_landing_for_peak(
            peak_idx, valid_foot_markers, landing_marker_priority,
            ground_level, time, data_len,
            threshold=threshold
        )

        if events is None:
            continue

        takeoff = events['takeoff']
        landing = events['landing']

        # Score this candidate
        score_info = score_jump_candidate(
            takeoff, landing, peak_idx,
            hip_x, toe_y_smooth, ground_level
        )

        candidate = {
            'peak_idx': peak_idx,
            'takeoff': takeoff,
            'landing': landing,
            **score_info
        }
        candidates.append(candidate)
        print(f"  [DEBUG] Candidate - Peak:{peak_idx}, Takeoff:{takeoff}, Landing:{landing}, "
              f"Distance:{score_info['distance_m']*100:.1f}cm, Height:{score_info['height_m']*100:.1f}cm, "
              f"Valid:{score_info['is_valid']}, Score:{score_info['score']:.2f}")

    if not candidates:
        return None

    # Step 4: Filter invalid candidates (distance < 70cm or height < 10cm)
    valid_candidates = [c for c in candidates if c['is_valid']]
    print(f"  [DEBUG] Valid candidates: {len(valid_candidates)}/{len(candidates)}")

    # Step 5: Select best candidate
    if valid_candidates:
        # 시간순 정렬 후 첫 번째 선택 (가장 먼저 나타난 유효한 점프)
        valid_candidates.sort(key=lambda x: x['peak_idx'])
        best = valid_candidates[0]
        print(f"  [DEBUG] Selected FIRST valid candidate: Peak {best['peak_idx']}")
    else:
        # Fallback: If no valid candidates (거리 < 70cm or 높이 < 10cm)
        if candidates:
            # 기존 방식: 점수 기준 (거리 우선)
            best = max(candidates, key=lambda x: x['score'])
            print(f"  [DEBUG] FALLBACK triggered - Selected by max score: Peak {best['peak_idx']}")
            print(f"  [WARNING] No jumps >= 70cm and >= 10cm found. Using best available: "
                  f"{best['distance_m']*100:.1f}cm, {best['height_m']*100:.1f}cm")
        else:
            print(f"  [WARNING] No jump candidates found.")
            return None

    return best


def find_velocity_stabilization_point(hip_velocity, search_start, takeoff, threshold=0.1, min_frames=3):
    """
    COM 속도가 threshold 이하로 min_frames 동안 유지되는 첫 프레임 찾기.
    도약전환시간 계산을 위한 속도 안정화 시점 감지.

    Parameters:
    -----------
    hip_velocity : np.ndarray
        Hip Y 속도 데이터
    search_start : int
        검색 시작 프레임 (보통 lowest_point)
    takeoff : int
        이륙 프레임
    threshold : float
        속도 임계값 (기본 0.2 m/s)
    min_frames : int
        연속 유지 프레임 수 (기본 3프레임)

    Returns:
    --------
    int: 속도 안정화 시점 프레임 인덱스
    """
    for i in range(search_start, takeoff - min_frames + 1):
        # min_frames 연속으로 속도가 threshold 이하인지 확인
        stable = True
        for j in range(min_frames):
            if abs(hip_velocity[i + j]) > threshold:
                stable = False
                break
        if stable:
            return i

    # 못 찾으면 기존 search_start(lowest_point) 반환 (fallback)
    return search_start


def find_secondary_descent(hip_y, hip_velocity, initial_lowest, takeoff, velocity_threshold=-0.05):
    """
    1차 최저점 이후 2차 하강이 있는지 탐지 (속도 전환 방식).
    Double-dip 패턴: 최저점 이후 약간 상승했다가 다시 하강하는 경우.

    Parameters:
    -----------
    hip_y : np.ndarray
        무게중심 Y 좌표 (높이)
    hip_velocity : np.ndarray
        무게중심 Y 속도
    initial_lowest : int
        1차 최저점 프레임
    takeoff : int
        이륙 프레임
    velocity_threshold : float
        노이즈 필터링용 속도 임계값 (기본 -0.05 m/s)
        속도가 이 값 이하로 떨어져야 "진짜 하강"으로 인정

    Returns:
    --------
    int or None
        2차 최저점 프레임 (없으면 None)
    """
    search_start = initial_lowest
    search_end = takeoff

    # 검색 구간이 너무 짧으면 패스 (최소 6프레임 = 0.1초)
    if search_end - search_start < 6:
        return None

    # Step 1: 속도가 양수→음수로 전환되는 시점 찾기 (zero-crossing)
    descent_start = None
    for i in range(search_start, search_end - 1):
        # 현재 프레임: 양수 또는 0, 다음 프레임: 의미있는 음수
        if hip_velocity[i] >= 0 and hip_velocity[i + 1] < velocity_threshold:
            descent_start = i + 1
            break

    if descent_start is None:
        return None  # 속도 전환 없음 → double-dip 아님

    # Step 2: 재하강 구간에서 2차 최저점 찾기
    search_slice = hip_y[descent_start:takeoff]
    if len(search_slice) == 0:
        return None

    secondary_lowest_relative = np.argmin(search_slice)
    secondary_lowest = descent_start + secondary_lowest_relative

    # 재하강 높이 체크: 최소 10cm 이상 하강해야 2차 골짜기로 인정
    descent_height = hip_y[descent_start] - hip_y[secondary_lowest]
    MIN_DESCENT_HEIGHT = 0.10  # 10cm (meters)

    if descent_height < MIN_DESCENT_HEIGHT:
        return None  # 얕은 재하강 무시

    return secondary_lowest


# ==============================================================================
# EVENT DETECTION
# ==============================================================================

def detect_events(trc_df, mot_df, threshold=0.045, landing_offset_frames=-1):
    """
    Detect key events in the jump:
    - countermovement_start: COM starts descending
    - lowest_point: COM reaches lowest point
    - takeoff: Toe leaves ground
    - landing: prioritized foot contact (R heel -> L heel -> toes)
    """
    events = {}

    time = trc_df['Time'].values
    # Calculate actual fps from time data (robust calculation)
    fps = calculate_fps_from_time(time, CONFIG['fps'])

    # Get Hip Y (COM proxy) and Foot markers
    hip_y = trc_df['Hip_Y'].values
    r_toe_y = find_column(trc_df, ['RBigToe_Y'], 'r_toe_y')
    l_toe_y = find_column(trc_df, ['LBigToe_Y'], 'l_toe_y')
    r_heel_y = find_column(trc_df, ['RHeel_Y'], 'r_heel_y')
    l_heel_y = find_column(trc_df, ['LHeel_Y'], 'l_heel_y')

    # Smooth the data
    hip_y_smooth = smooth_data(hip_y, window=11)
    r_toe_y_s = smooth_data(r_toe_y, window=11)
    l_toe_y_s = smooth_data(l_toe_y, window=11)
    r_heel_y_s = smooth_data(r_heel_y, window=11)
    l_heel_y_s = smooth_data(l_heel_y, window=11)

    # Ground level: average of first 10 frames of all foot markers
    foot_markers_s = [r_toe_y_s, l_toe_y_s, r_heel_y_s, l_heel_y_s]
    # Filter out dummy (zero) markers if any
    valid_foot_markers = [m for m in foot_markers_s if not np.all(m == 0)]

    # Landing marker priority: Right heel -> Left heel -> Right toe -> Left toe
    landing_marker_priority = []
    ordered_markers = [
        ('RHeel', r_heel_y_s),
        ('LHeel', l_heel_y_s),
        ('RToe', r_toe_y_s),
        ('LToe', l_toe_y_s),
    ]
    for marker_name, marker_data in ordered_markers:
        if np.all(marker_data == 0):
            continue
        marker_ground = np.percentile(marker_data[:30], 5)
        landing_marker_priority.append((marker_name, marker_data, marker_ground))


    if valid_foot_markers:
        # 더 견고한 지면 높이 계산: 30프레임 사용 + 하위 5% percentile
        ground_candidates = []
        for m in valid_foot_markers:
            ground_candidates.extend(m[:30])  # 처음 30프레임 사용
        ground_level = np.percentile(ground_candidates, 5)  # 하위 5% 사용 (이상치 제거)
    else:
        # Fallback: 단일 마커만 있을 때도 동일한 방식
        ground_level = np.percentile(r_toe_y_s[:30], 5)

    print(f"  [DEBUG] Ground level: {ground_level:.4f}m, Smoothing window: 11")

    # Initial hip height
    initial_hip = np.mean(hip_y_smooth[:10])

    # print(f"  [DEBUG] Data len: {len(hip_y_smooth)}, Initial hip: {initial_hip:.3f}")

    # 1. --- Find Flight Peak (Multi-Jump Detection with Warm-up Filtering) ---
    # Use hybrid approach to select the best (main) jump from multiple candidates
    best_jump = select_best_jump(trc_df, r_toe_y_s, valid_foot_markers, landing_marker_priority, ground_level, fps, threshold=threshold)

    if best_jump:
        max_flight_frame = best_jump['peak_idx']
        precomputed_takeoff = best_jump['takeoff']
        precomputed_landing = best_jump['landing']
        print(f"  [JUMP SELECTION] peak={max_flight_frame}, "
              f"distance={best_jump['distance_m']*100:.1f}cm, "
              f"height={best_jump['height_m']*100:.1f}cm")
    else:
        # Fallback: Original single-peak method
        max_flight_frame = np.argmax(r_toe_y_s)
        precomputed_takeoff = None
        precomputed_landing = None
        print(f"  [JUMP SELECTION] Fallback to single peak: frame={max_flight_frame}")

    # 2. --- Takeoff Detection (Improved) ---
    if precomputed_takeoff is not None:
        takeoff = precomputed_takeoff
    else:
        # 거꾸로 탐색: 모든 발이 지면에 있는 마지막 프레임 찾기
        # (생체역학적 제약: 비행 피크에서 최대 2초 이내)
        search_start = max(0, max_flight_frame - int(fps * 2))
        takeoff = max_flight_frame
        TAKEOFF_THRESHOLD = 0.03  # 3cm (2cm에서 증가, 더 견고한 감지)

        for i in range(max_flight_frame, search_start, -1):
            # 모든 발 마커가 지면에 있는지 확인 (ANY → ALL로 변경)
            all_on_ground = True
            for m in valid_foot_markers:
                if m[i] > ground_level + TAKEOFF_THRESHOLD:
                    all_on_ground = False
                    break

            if all_on_ground:
                # 모든 발이 지면에 있는 마지막 프레임
                # 다음 프레임이 이륙!
                takeoff = min(i + 1, max_flight_frame)
                break

        # 추가 검증: 수직 속도 확인 (이륙 시점에 하강 중이면 조정)
        hip_velocity_temp = calculate_velocity(hip_y_smooth, time)
        if takeoff < len(hip_velocity_temp):
            if hip_velocity_temp[takeoff] < 0:
                # 양수 속도를 찾을 때까지 앞으로 이동
                for j in range(takeoff, min(takeoff + 10, len(hip_velocity_temp))):
                    if hip_velocity_temp[j] > 0.3:  # 0.3 m/s 이상
                        takeoff = j
                        break

    events['takeoff'] = takeoff

    # 3 & 4. --- Lowest Point & Countermovement Start ---
    # Search backwards from takeoff to find the FIRST significant local minimum (valley)
    # followed by a significant local maximum (peak). Threshold = 10cm.

    lowest_point = takeoff
    cm_start = 0
    THRESHOLD = 0.10  # 10cm (0.1m)

    # Backward search for peak-valley pairs - collect ALL candidates
    found = False
    search_start = max(0, takeoff - int(fps * 1.5))  # 1.5s window
    candidates = []

    for i in range(takeoff - 1, search_start, -1):
        # Local minimum check (with bounds check)
        if i > 0 and i < len(hip_y_smooth) - 1:
            if hip_y_smooth[i] <= hip_y_smooth[i-1] and hip_y_smooth[i] <= hip_y_smooth[i+1]:
                v_idx = i
                v_val = hip_y_smooth[i]

                # Find the local maximum preceding this valley
                p_idx = v_idx
                p_val = v_val
                for j in range(v_idx - 1, search_start, -1):
                    if j > 0 and j < len(hip_y_smooth) - 1:
                        if hip_y_smooth[j] >= hip_y_smooth[j-1] and hip_y_smooth[j] >= hip_y_smooth[j+1]:
                            p_idx = j
                            p_val = hip_y_smooth[j]
                            break

                # Check if this descent is significant enough (> 10cm)
                descent = p_val - v_val
                if descent >= THRESHOLD:
                    candidates.append({
                        'valley_idx': v_idx,
                        'peak_idx': p_idx,
                        'descent': descent,
                        'distance_to_takeoff': takeoff - v_idx
                    })
                    # Continue searching - do NOT break

    # Select the valley closest to takeoff
    if candidates:
        # Debug: print all candidates
        print(f"  [DEBUG] Found {len(candidates)} candidate(s):")
        for c in candidates:
            print(f"    Valley={c['valley_idx']}, Peak={c['peak_idx']}, "
                  f"Descent={c['descent']*100:.1f}cm, Distance={c['distance_to_takeoff']} frames")

        best = min(candidates, key=lambda x: x['distance_to_takeoff'])
        lowest_point = best['valley_idx']
        cm_start = best['peak_idx']
        found = True
        print(f"  [DEBUG] Selected: Valley={lowest_point}, Distance={takeoff - lowest_point} frames")

    if not found:
        # Fallback: find absolute minimum in a 1.0s window if no significant extreme found
        search_start_fb = max(0, takeoff - int(fps * 1.0))
        lowest_point = np.argmin(hip_y_smooth[search_start_fb:takeoff]) + search_start_fb if takeoff > search_start_fb else takeoff

        search_start_cm = max(0, lowest_point - int(fps * 1.5))
        cm_start = np.argmax(hip_y_smooth[search_start_cm:lowest_point]) + search_start_cm if lowest_point > search_start_cm else 0

    # Double-dip 감지: 1차 최저점 이후 2차 하강이 있는지 확인
    initial_lowest = lowest_point  # 1차 최저점 저장
    hip_velocity_temp = calculate_velocity(hip_y_smooth, time)
    secondary_lowest = find_secondary_descent(
        hip_y_smooth, hip_velocity_temp, lowest_point, takeoff,
        velocity_threshold=-0.03
    )
    if secondary_lowest is not None:
        print(f"  [Double-dip 감지] 1차 최저점: {initial_lowest}, 2차 최저점: {secondary_lowest}")
        lowest_point = secondary_lowest

        # absolute_lowest: 1차와 2차 중 더 낮은 쪽 (높이가 더 낮은 프레임)
        if hip_y_smooth[initial_lowest] <= hip_y_smooth[secondary_lowest]:
            absolute_lowest = initial_lowest
        else:
            absolute_lowest = secondary_lowest
    else:
        absolute_lowest = lowest_point

    # --- Apply arm backswing angle constraint ---
    # Load shoulder flexion angle
    l_shoulder_flex = mot_df.get('left shoulder', pd.Series())
    r_shoulder_flex = mot_df.get('right shoulder', pd.Series())

    arm_backswing_angle = None
    arm_side = None

    # Determine which side to use (same logic as calculate_variables)
    # Default: Right
    if not r_shoulder_flex.empty:
        shoulder_flex_r = r_shoulder_flex.values
        shoulder_flex_l = l_shoulder_flex.values if not l_shoulder_flex.empty else np.zeros_like(shoulder_flex_r)

        # Check if Right is empty
        is_r_empty = np.all(shoulder_flex_r == 0) or len(np.unique(shoulder_flex_r)) <= 1

        # Check if Right is awkward (use search range for checking)
        search_range = max(0, lowest_point - int(fps * 2.0))
        shoulder_r_check = shoulder_flex_r[search_range:lowest_point+1] if lowest_point < len(shoulder_flex_r) else shoulder_flex_r
        is_r_awkward = len(shoulder_r_check) > 0 and (
            np.min(shoulder_r_check) < -120 or
            np.min(shoulder_r_check) > 40
        )

        is_l_valid = not (np.all(shoulder_flex_l == 0) or len(np.unique(shoulder_flex_l)) <= 1)

        # Switch to Left if Right is empty OR awkward, and Left is valid
        if (is_r_empty or is_r_awkward) and is_l_valid:
            shoulder_flex = shoulder_flex_l
            arm_side = 'Left'
        else:
            shoulder_flex = shoulder_flex_r
            arm_side = 'Right'
    elif not l_shoulder_flex.empty:
        shoulder_flex = l_shoulder_flex.values
        arm_side = 'Left'
    else:
        shoulder_flex = None

    # Smooth shoulder angle if available
    if shoulder_flex is not None and len(shoulder_flex) > 0:
        try:
            window_len = min(11, len(shoulder_flex) if len(shoulder_flex) % 2 == 1 else len(shoulder_flex) - 1)
            if window_len >= 3:
                arm_backswing_angle = signal.savgol_filter(shoulder_flex, window_length=window_len, polyorder=2)
                print(f"  [INFO] 팔 각도 제약 활성화 ({arm_side})")
        except Exception as e:
            print(f"  [WARNING] 팔 각도 스무딩 실패: {e}")
            arm_backswing_angle = None

    # Apply arm angle constraint if data available
    if arm_backswing_angle is not None and lowest_point < len(arm_backswing_angle):
        # 🔴 비활성화: 팔 각도 제약 조건 주석 처리
        # 나중에 되돌리기 위해 주석으로 보존
        # Reason: This constraint was overriding the improved valley selection logic (Line 698-720)
        # 되돌리기 방법: 아래 주석(""")을 제거하고 pass를 삭제
        pass

        """
        original_lowest = lowest_point
        arm_angle_at_lowest = arm_backswing_angle[lowest_point]

        # Check if arm is forward (positive angle) at lowest point
        if arm_angle_at_lowest > 0:
            print(f"  [WARNING] Frame {lowest_point}: 팔이 앞쪽 (각도={arm_angle_at_lowest:.1f}°) - 제외")

            # Search for alternative valley with arm backwards
            alternative_found = False

            # Search backwards from original lowest point
            search_start_arm = max(0, lowest_point - int(fps * 2.0))

            for i in range(lowest_point - 1, search_start_arm, -1):
                if i < len(arm_backswing_angle) and i < len(hip_y_smooth):
                    if arm_backswing_angle[i] <= 0:  # Arm backwards (negative or zero)
                        # Check if this is a valid valley (local minimum)
                        if i > 0 and i < len(hip_y_smooth) - 1:
                            if hip_y_smooth[i] <= hip_y_smooth[i - 1] and hip_y_smooth[i] <= hip_y_smooth[i + 1]:
                                lowest_point = i
                                alternative_found = True
                                print(f"  [INFO] 대체 최저점 발견: Frame {i} (팔 뒤쪽, 각도={arm_backswing_angle[i]:.1f}°)")
                                break

            if not alternative_found:
                # Fallback: find absolute minimum where arm is backwards
                min_height = float('inf')
                fallback_idx = original_lowest

                search_range_start = max(0, original_lowest - int(fps * 2.0))
                search_range_end = min(len(hip_y_smooth), original_lowest + int(fps * 0.5))

                for i in range(search_range_start, search_range_end):
                    if i < len(arm_backswing_angle) and i < len(hip_y_smooth):
                        if arm_backswing_angle[i] <= 0:  # Arm backwards
                            if hip_y_smooth[i] < min_height:
                                min_height = hip_y_smooth[i]
                                fallback_idx = i

                if fallback_idx != original_lowest:
                    lowest_point = fallback_idx
                    print(f"  [INFO] Fallback 최저점: Frame {fallback_idx} (팔 뒤쪽, 각도={arm_backswing_angle[fallback_idx]:.1f}°)")
                else:
                    print(f"  [WARNING] 팔이 뒤쪽인 프레임 없음 - 기존 최저점 유지")

            if lowest_point != original_lowest:
                print(f"  [INFO] 팔 각도 제약으로 최저점 변경: Frame {original_lowest} → {lowest_point}")

                # Recalculate countermovement start for new lowest point
                search_start_cm = max(0, lowest_point - int(fps * 1.5))
                if lowest_point > search_start_cm:
                    cm_start = np.argmax(hip_y_smooth[search_start_cm:lowest_point]) + search_start_cm
                else:
                    cm_start = 0
        """
    else:
        if arm_backswing_angle is None:
            print(f"  [WARNING] 팔 각도 데이터 없음 - 팔 제약 비활성화")

    events['lowest_point'] = lowest_point
    events['absolute_lowest'] = absolute_lowest
    events['countermovement_start'] = cm_start
    
    # 5. --- Landing (Use precomputed or search forwards from flight peak) ---
    if precomputed_landing is not None:
        landing = precomputed_landing
    else:
        # Use hybrid landing detection (heel-based + toe fallback for long flights)
        landing = detect_landing_with_stabilization(
            landing_marker_priority,
            max_flight_frame,
            time,
            len(hip_y_smooth),
            ground_level,
            takeoff_idx=takeoff
        )
    # Apply configurable global landing offset (no clamp).
    landing = landing + int(landing_offset_frames)
    events['landing'] = landing
    
    # --- Propulsion Midpoint ---
    events['propulsion_mid'] = (lowest_point + takeoff) // 2
    
    # --- Flight Midpoint (for frame capture: 20 frames before landing) ---
    events['flight_capture'] = max(takeoff, landing - 10)
    
    # --- Amortization Time (도약전환시간) ---
    # 새로운 방식: 속도 안정화 시점 ~ 이륙
    # COM 수직 속도가 0.2 m/s 이하로 3프레임 연속 유지되는 시점부터 측정
    hip_velocity_for_amort = calculate_velocity(hip_y_smooth, time)
    stabilization_point = find_velocity_stabilization_point(
        hip_velocity_for_amort, lowest_point, takeoff,
        threshold=0.1, min_frames=3
    )
    events['velocity_stabilization_point'] = stabilization_point
    amortization_time = (takeoff - stabilization_point) / fps
    events['amortization_time'] = amortization_time

    # Validation: Check if amortization time is within expected range
    if amortization_time < 0.1:
        print(f"  [WARNING] 매우 짧은 도약전환시간: {amortization_time:.3f}s (Frame {lowest_point} → {takeoff})")
        print(f"  [WARNING] 최저점 감지 오류 가능성 - 수동 확인 권장")

    if amortization_time > 0.8:
        print(f"  [WARNING] 매우 긴 도약전환시간: {amortization_time:.3f}s")
        print(f"  [WARNING] 이륙 감지 오류 가능성 - 수동 확인 권장")

    # --- Jump Region (For Graph Visualization Range) ---
    # Consistent with existing system: 30 frames before/after
    jump_start = max(0, cm_start - 30)
    jump_end = min(len(hip_y_smooth) - 1, landing + 15) # Increased end buffer slightly
    
    # Safety: Ensure start is always before end
    if jump_start >= jump_end:
        jump_start = 0
        jump_end = len(toe_y_smooth) - 1
        
    events['jump_region_start'] = jump_start
    events['jump_region_end'] = jump_end
    
    return events


# ==============================================================================
# VARIABLES CALCULATION
# ==============================================================================

def calculate_variables(trc_df, mot_df, events):
    """Calculate all biomechanical variables."""
    # print(f"    - Calculating variables...")
    variables = {}

    time = trc_df['Time'].values
    # Calculate actual fps from time data (robust calculation)
    fps = calculate_fps_from_time(time, CONFIG['fps'])
    
    to_idx = events['takeoff']
    land_idx = events['landing']
    low_idx = events['lowest_point']
    
    # Check if indices are valid
    if to_idx >= len(trc_df): to_idx = len(trc_df)-1
    if land_idx >= len(trc_df): land_idx = len(trc_df)-1
    
    # 1. Takeoff Metrics
    # COM velocity at takeoff
    # Takeoff moment: frame 'takeoff'
    hip_y = trc_df['Hip_Y'].values
    hip_x = trc_df['Hip_X'].values
    
    # Get velocity just before takeoff
    hip_v_y = calculate_velocity(hip_y, time)
    hip_v_x = calculate_velocity(hip_x, time)
    
    v_y_to = hip_v_y[to_idx]
    v_x_to = hip_v_x[to_idx]
    
    variables['takeoff_vertical_vel'] = v_y_to
    variables['takeoff_horizontal_vel'] = v_x_to
    variables['takeoff_angle'] = np.degrees(np.arctan2(v_y_to, v_x_to)) if v_x_to != 0 else 90.0
    
    # 2. Flight Metrics
    variables['flight_time_s'] = (land_idx - to_idx) / fps
    
    # 3. Jump Distance (Proxy)
    variables['jump_distance_m'] = np.abs(hip_x[land_idx] - hip_x[to_idx])
    
    # 4. Landing Metrics
    heel_y = find_column(trc_df, ['RHeel_Y', 'LHeel_Y', 'Heel_Y'])
    heel_x = find_column(trc_df, ['RHeel_X', 'LHeel_X', 'Heel_X'])

    # Offset between hip and heel at landing (뒤꿈치 기준)
    variables['ankle_offset_cm'] = np.abs(hip_x[land_idx] - heel_x[land_idx]) * 100
    
    # Get key data
    hip_y = smooth_data(trc_df['Hip_Y'].values)
    hip_x = smooth_data(trc_df['Hip_X'].values)
    toe_y = trc_df['RBigToe_Y'].values
    ankle_x = trc_df['RAnkle_X'].values
    
    # Get angles from MOT (지원되는 여러 컬럼명 확인)
    hip_angle = smooth_data(find_column(mot_df, ['hip_flexion_r', 'right hip', 'hip_r'], 'hip'))
    knee_angle = smooth_data(find_column(mot_df, ['knee_angle_r', 'right knee', 'knee_r'], 'knee'))
    ankle_angle = smooth_data(find_column(mot_df, ['ankle_angle_r', 'right ankle', 'ankle_r'], 'ankle'))
    
    # --- Shoulder Angle Selection ---
    # Candidates exclusively use 'shoulder'
    shoulder_candidates_r = ['shoulder_flex_r', 'right shoulder', 'shoulder_r']
    shoulder_candidates_l = ['shoulder_flex_l', 'left shoulder', 'shoulder_l']
    
    arm_angle_r_raw = find_column(mot_df, shoulder_candidates_r, 'arm_r')
    arm_angle_l_raw = find_column(mot_df, shoulder_candidates_l, 'arm_l')
    
    # Decide which side to use (Side Selection Logic)
    # Default: Right
    arm_used = 'Right'
    arm_angle_raw = arm_angle_r_raw
    cm_start = events['countermovement_start']
    lowest = events['lowest_point']
    
    # Check if Right is missing/zeros
    is_r_empty = np.all(arm_angle_r_raw == 0) or len(np.unique(arm_angle_r_raw)) <= 1
    
    # New Condition: Check for extreme values in backswing
    # - Min < -120: potentially flipped/incorrect tracking
    # - Min > 40: abnormally high values (backswing should go negative, not stay above 40°)
    arm_angle_r_backswing = arm_angle_r_raw[cm_start:lowest]
    is_r_awkward = len(arm_angle_r_backswing) > 0 and (
        np.min(arm_angle_r_backswing) < -120 or
        np.min(arm_angle_r_backswing) > 40
    )
    
    is_l_valid = not (np.all(arm_angle_l_raw == 0) or len(np.unique(arm_angle_l_raw)) <= 1)
    
    # Switch to Left if Right is empty OR awkward, and Left is valid
    if (is_r_empty or is_r_awkward) and is_l_valid:
        arm_used = 'Left'
        arm_angle_raw = arm_angle_l_raw
    
    variables['arm_used'] = arm_used
    arm_angle = smooth_data(arm_angle_raw)
    trunk_angle = smooth_data(find_column(mot_df, ['trunk_angle', 'trunk'], 'trunk'))
    
    # Event indices
    cm_start = events['countermovement_start']
    lowest = events['lowest_point']
    takeoff = events['takeoff']
    landing = events['landing']
    
    # --- 1. COM Descent ---
    # Use the height at the start of the final descent phase as the reference
    variables['com_descent'] = hip_y[cm_start] - hip_y[lowest]
    
    # --- 2. COM Descent Velocity ---
    hip_velocity = calculate_velocity(hip_y, time)
    variables['com_descent_velocity_max'] = safe_op(np.max, np.abs(hip_velocity[cm_start:lowest]))
    
    # --- 3. Arm Backswing Angle ---
    # 반동 구간만 검색 (cm_start to lowest) - 백스윙은 반동 구간에서 발생
    arm_angle_slice = arm_angle[cm_start:lowest]
    variables['arm_backswing_angle_max'] = safe_op(np.min, arm_angle_slice, 180)
    arm_backswing_idx = np.argmin(arm_angle_slice) + cm_start if len(arm_angle_slice) > 0 else cm_start
    variables['arm_backswing_point'] = arm_backswing_idx

    # --- 4. Arm Backswing Velocity ---
    arm_velocity = calculate_velocity(arm_angle, time)
    # 반동구간 내에서만 백스윙 속도 탐색 (cm_start to lowest)
    arm_vel_slice = arm_velocity[cm_start:lowest]
    variables['arm_backswing_velocity_max'] = safe_op(np.min, arm_vel_slice, 0)
    variables['arm_backswing_velocity_point'] = (np.argmin(arm_vel_slice) + cm_start) if len(arm_vel_slice) > 0 else cm_start
    
    # --- 5. Lower-limb Angular Velocity (at takeoff) ---
    # 자동 다리 선택: Right 먼저 체크, 노이즈 심하면 Left 사용
    hip_angvel_r = calculate_velocity(hip_angle, time)
    knee_angvel_r = calculate_velocity(knee_angle, time)
    ankle_angvel_r = calculate_velocity(ankle_angle, time)
    
    # Left 다리 데이터 가져오기
    hip_angle_l = smooth_data(find_column(mot_df, ['hip_flexion_l', 'left hip', 'hip_l'], 'hip'))
    knee_angle_l = smooth_data(find_column(mot_df, ['knee_angle_l', 'left knee', 'knee_l'], 'knee'))
    ankle_angle_l = smooth_data(find_column(mot_df, ['ankle_angle_l', 'left ankle', 'ankle_l'], 'ankle'))
    
    hip_angvel_l = calculate_velocity(hip_angle_l, time)
    knee_angvel_l = calculate_velocity(knee_angle_l, time)
    ankle_angvel_l = calculate_velocity(ankle_angle_l, time)
    
    # 노이즈 판단: Right 다리 최대 속도가 1000 초과하면 Left 사용
    max_knee_vel_r = np.max(np.abs(knee_angvel_r)) if len(knee_angvel_r) > 0 else 0
    max_knee_vel_l = np.max(np.abs(knee_angvel_l)) if len(knee_angvel_l) > 0 else 0
    
    if max_knee_vel_r > 1000 and max_knee_vel_l < max_knee_vel_r:
        # Left 다리 사용
        hip_angvel = hip_angvel_l
        knee_angvel = knee_angvel_l
        ankle_angvel = ankle_angvel_l
        variables['leg_used'] = 'Left'
    else:
        # Right 다리 사용
        hip_angvel = hip_angvel_r
        knee_angvel = knee_angvel_r
        ankle_angvel = ankle_angvel_r
        variables['leg_used'] = 'Right'
    
    variables['hip_angvel_max'] = safe_op(np.max, np.abs(hip_angvel[lowest:takeoff]))
    variables['knee_angvel_max'] = safe_op(np.max, np.abs(knee_angvel[lowest:takeoff]))
    variables['ankle_angvel_max'] = safe_op(np.max, np.abs(ankle_angvel[lowest:takeoff]))
    
    # --- 6. Joint Angles at Lowest point (flexion) ---
    # Slide 5 requires maximum flexion angles at the lowest COM point.
    # Use absolute_lowest for maximum flexion (may differ from lowest_point in double-dip cases)
    idx = events.get('absolute_lowest', lowest)
    variables['trunk_angle_takeoff'] = trunk_angle[idx] if idx < len(trunk_angle) else 0
    variables['hip_angle_takeoff'] = hip_angle[idx] if idx < len(hip_angle) else 0
    variables['knee_angle_takeoff'] = knee_angle[idx] if idx < len(knee_angle) else 0
    variables['ankle_angle_takeoff'] = ankle_angle[idx] if idx < len(ankle_angle) else 0
    
    # --- 7. Amortization Time ---
    variables['amortization_time'] = events['amortization_time']
    
    # --- 8. Takeoff Velocity ---
    hip_vel_x = calculate_velocity(hip_x, time)
    hip_vel_y = calculate_velocity(hip_y, time)
    
    variables['takeoff_horizontal_vel'] = hip_vel_x[takeoff] if takeoff < len(hip_vel_x) else 0
    variables['takeoff_vertical_vel'] = hip_vel_y[takeoff] if takeoff < len(hip_vel_y) else 0
    variables['takeoff_angle'] = np.degrees(np.arctan2(
        variables['takeoff_vertical_vel'], 
        variables['takeoff_horizontal_vel']
    )) if variables['takeoff_horizontal_vel'] != 0 else 90.0
    
    # --- 9. Landing Ankle Offset ---
    # Use same calculation as ankle_offset_cm (toe-based, absolute value)
    variables['landing_ankle_offset'] = variables.get('ankle_offset_cm', 0)
    
    # --- 10. Arm Forward Swing Velocity ---
    arm_forward_slice = arm_velocity[lowest:takeoff]
    variables['arm_forward_velocity_max'] = safe_op(np.max, arm_forward_slice)
    variables['arm_forward_velocity_point'] = (np.argmax(arm_forward_slice) + lowest) if len(arm_forward_slice) > 0 else lowest
    
    # --- 11. Hip Angular Velocity in Flight ---
    if landing > takeoff:
        variables['hip_angvel_flight_max'] = safe_op(np.max, np.abs(hip_angvel[takeoff:landing]))
    else:
        variables['hip_angvel_flight_max'] = 0

    # --- 12. Joint Angles at Takeoff Moment (추진단계 종료 시점) ---
    idx_to = events['takeoff']
    variables['hip_angle_at_takeoff'] = hip_angle[idx_to] if idx_to < len(hip_angle) else 0
    variables['knee_angle_at_takeoff'] = knee_angle[idx_to] if idx_to < len(knee_angle) else 0
    variables['ankle_angle_at_takeoff'] = ankle_angle[idx_to] if idx_to < len(ankle_angle) else 0

    # --- 13. Minimum Joint Angles in Flight (비행 구간 최저 각도) ---
    if landing > takeoff:
        flight_hip_angles = hip_angle[takeoff:landing]
        flight_knee_angles = knee_angle[takeoff:landing]

        variables['hip_angle_flight_min'] = safe_op(np.min, flight_hip_angles)
        variables['knee_angle_flight_min'] = safe_op(np.min, flight_knee_angles)
    else:
        variables['hip_angle_flight_min'] = 0
        variables['knee_angle_flight_min'] = 0

    # --- 14. Maximum Joint Angles Converted (원본 전체에서 최대 각도 변환: 180 - max) ---
    variables['hip_angle_max_converted'] = 180 - safe_op(np.max, hip_angle)
    variables['knee_angle_max_converted'] = 180 - safe_op(np.max, knee_angle)

    # --- 15. 각도 변환 (외각 → 내각, 발목 특수 변환) ---
    # 반동 구간 각도 변환 (최저점)
    hip_takeoff = variables['hip_angle_takeoff']
    knee_takeoff = variables['knee_angle_takeoff']
    ankle_takeoff = variables['ankle_angle_takeoff']

    variables['hip_angle_takeoff_converted'] = 180 - abs(hip_takeoff)
    variables['knee_angle_takeoff_converted'] = 180 - abs(knee_takeoff)
    variables['ankle_angle_takeoff_converted'] = (90 + abs(ankle_takeoff)) if ankle_takeoff < 0 else (90 - ankle_takeoff)

    # 추진 구간 각도 변환 (이륙 시점)
    hip_at_takeoff = variables['hip_angle_at_takeoff']
    knee_at_takeoff = variables['knee_angle_at_takeoff']
    ankle_at_takeoff = variables['ankle_angle_at_takeoff']

    variables['hip_angle_at_takeoff_converted'] = 180 - abs(hip_at_takeoff)
    variables['knee_angle_at_takeoff_converted'] = 180 - abs(knee_at_takeoff)
    variables['ankle_angle_at_takeoff_converted'] = (90 + abs(ankle_at_takeoff)) if ankle_at_takeoff < 0 else (90 - ankle_at_takeoff)

    return variables


# ==============================================================================
# DATA NORMALIZATION
# ==============================================================================

def normalize_to_frames(data, start_idx, end_idx, target_frames=101):
    """Normalize data segment to target number of frames."""
    segment = data[start_idx:end_idx+1]
    if len(segment) < 2:
        return np.zeros(target_frames)
    
    x_orig = np.linspace(0, 100, len(segment))
    x_new = np.linspace(0, 100, target_frames)
    f = interp1d(x_orig, segment, kind='linear', fill_value="extrapolate")
    return f(x_new)

def normalize_events_to_percentage(events, total_frames):
    """Convert frame indices to percentage based on the jump region."""
    start_idx = events['jump_region_start']
    end_idx = events['jump_region_end']
    range_frames = end_idx - start_idx
    
    if range_frames <= 0:
        return {k + '_pct': 0 for k in events if isinstance(events[k], int)}
        
    events_pct = {}
    for key, value in events.items():
        if isinstance(value, (int, np.integer)) and key != 'jump_region_start' and key != 'jump_region_end':
            pct = (value - start_idx) / range_frames * 100
            events_pct[key + '_pct'] = max(0, min(100, pct))
            
    return events_pct


# ==============================================================================
# MAIN PROCESSING
# ==============================================================================

def process_student(folder_path, student_info, threshold=0.045, landing_offset_frames=-1):
    """Process a single student's data."""
    folder_name = os.path.basename(folder_path)
    print(f"\n{'='*50}")
    print(f"Processing: {folder_name}")
    print(f"{'='*50}")

    errors = []

    # Find TRC and MOT files (파일명에 상관없이 확장자로 검색)
    trc_all_files = sorted(glob.glob(os.path.join(folder_path, '*.trc')))
    trc_files = [p for p in trc_all_files if '_m_' in os.path.basename(p).lower()]
    trc_px_files = [p for p in trc_all_files if '_px_' in os.path.basename(p).lower()]
    mot_files = sorted(glob.glob(os.path.join(folder_path, '*.mot')))

    if not trc_files:
        if trc_px_files:
            errors.append(
                f"Meter TRC (*_m_*.trc) not found in {folder_name}. "
                f"Pixel TRC (*_px_*.trc) is not allowed."
            )
        else:
            errors.append(f"TRC file not found in {folder_name} (required: *_m_*.trc)")
        return None, errors

    if not mot_files:
        errors.append(f"MOT file not found in {folder_name}")
        return None, errors

    trc_path = trc_files[0]
    mot_path = mot_files[0]

    print(f"  TRC: {os.path.basename(trc_path)}")
    print(f"  MOT: {os.path.basename(mot_path)}")
    if trc_px_files:
        print(f"  [TRC] Ignoring {len(trc_px_files)} px TRC file(s)")

    # Parse files
    trc_df = parse_trc(trc_path)
    mot_df = parse_mot(mot_path)

    if trc_df is None or mot_df is None:
        errors.append(f"Failed to parse data files for {folder_name}")
        return None, errors

    # Synchronize TRC and MOT lengths (NaN 처리 후 길이가 달라질 수 있음)
    min_len = min(len(trc_df), len(mot_df))
    if len(trc_df) != len(mot_df):
        print(f"  [SYNC] Trimming to {min_len} frames (TRC: {len(trc_df)}, MOT: {len(mot_df)})")
        trc_df = trc_df.iloc[:min_len].copy()
        mot_df = mot_df.iloc[:min_len].copy()

    # Detect events
    events = detect_events(
        trc_df,
        mot_df,
        threshold=threshold,
        landing_offset_frames=landing_offset_frames
    )
    print(f"  Events detected:")
    print(f"    - Countermovement start: Frame {events['countermovement_start']}")
    print(f"    - Lowest point: Frame {events['lowest_point']}")
    print(f"    - Takeoff: Frame {events['takeoff']}")
    print(
        f"    - Landing: Frame {events['landing']} "
        f"(offset {int(landing_offset_frames):+d} applied)"
    )
    print(f"    - Amortization time: {events['amortization_time']:.3f}s")
    
    # Calculate variables
    variables = calculate_variables(trc_df, mot_df, events)
    print(f"  Variables calculated:")
    for key, value in variables.items():
        if isinstance(value, float):
            print(f"    - {key}: {value:.3f}")
    
    return {
        'folder_name': folder_name,
        'student_info': student_info,
        'trc_df': trc_df,
        'mot_df': mot_df,
        'events': events,
        'variables': variables,
        'trc_path': trc_path,
        'mot_path': mot_path,
    }, errors


def main():
    """Main entry point."""
    print("="*60)
    print("제자리멀리뛰기 분석 자동화 시스템")
    print("Standing Long Jump Analysis Automation")
    print("="*60)
    print(f"Start time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    
    # Create output directory
    os.makedirs(CONFIG['output_dir'], exist_ok=True)
    
    # Load student info with encoding fallback
    for enc in ['utf-8', 'cp949', 'euc-kr', 'utf-8-sig']:
        try:
            student_info_df = pd.read_csv(CONFIG['student_info_path'], encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    print(f"\nLoaded {len(student_info_df)} students from student_info.csv")
    
    # Get all student folders
    student_folders = [
        d for d in os.listdir(CONFIG['input_dir']) 
        if os.path.isdir(os.path.join(CONFIG['input_dir'], d))
    ]
    
    print(f"Found {len(student_folders)} student folders")
    
    all_results = []
    all_errors = []
    
    for folder_name in student_folders:
        folder_path = os.path.join(CONFIG['input_dir'], folder_name)
        
        # Find student info
        student_row = student_info_df[student_info_df['folder_name'] == folder_name]
        if student_row.empty:
            student_info = {
                'name': folder_name,
                'birth_date': 'N/A',
                'affiliation': 'N/A',
                'measurement_date': 'N/A',
            }
            all_errors.append(f"Student info not found for {folder_name}, using folder name")
        else:
            student_info = student_row.iloc[0].to_dict()
        
        result, errors = process_student(folder_path, student_info)
        
        if result:
            all_results.append(result)
        all_errors.extend(errors)
    
    # Print summary
    print("\n" + "="*60)
    print("PROCESSING COMPLETE")
    print("="*60)
    print(f"Successfully processed: {len(all_results)}/{len(student_folders)} students")
    
    if all_errors:
        print(f"\nErrors encountered ({len(all_errors)}):")
        for error in all_errors:
            print(f"  - {error}")
    
    return all_results, all_errors

if __name__ == '__main__':
    pass
