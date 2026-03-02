# -*- coding: utf-8 -*-
"""
AI 기반 동작 분석 평가 코멘트 생성
Gemini 1.5 Flash 사용
"""

import os
import time
import google.generativeai as genai
from typing import Dict

# API 설정
GEMINI_API_KEY = 'AIzaSyBgWniULG17DLu9ZOlavwxa73x9iqawACY'
genai.configure(api_key=GEMINI_API_KEY)

# Rate limiting (분당 15 requests)
_last_request_time = 0
_min_interval = 4.0  # 초 (안전하게 4초마다 1회)


def generate_comment(variables: Dict) -> Dict[str, str]:
    """
    분석 데이터를 기반으로 AI 평가 코멘트 생성

    Args:
        variables: 분석 결과 딕셔너리
            - takeoff_angle: 이륙 각도
            - takeoff_horizontal_vel: 수평 속도
            - takeoff_vertical_vel: 수직 속도
            - jump_distance_m: 점프 거리
            - amortization_time: 반동 시간
            - arm_forward_velocity_max: 팔 스윙 속도
            - hip_angle_takeoff_converted: 엉덩이 각도
            - knee_angle_takeoff_converted: 무릎 각도
            - com_descent: 무게중심 하강량
            등...

    Returns:
        {
            'strengths': '강점 1\\n강점 2',
            'improvements': '개선사항 1\\n개선사항 2'
        }
    """
    global _last_request_time

    # Rate limiting
    elapsed = time.time() - _last_request_time
    if elapsed < _min_interval:
        time.sleep(_min_interval - elapsed)

    try:
        # 프롬프트 생성
        prompt = _build_prompt(variables)

        # Gemini API 호출
        model = genai.GenerativeModel('gemini-2.5-flash')

        # GenerationConfig 객체 명시적 생성
        generation_config = genai.GenerationConfig(
            temperature=0.7,
            max_output_tokens=8192,  # 최대로 증가
        )

        response = model.generate_content(
            prompt,
            generation_config=generation_config,
            safety_settings=[
                {"category": "HARM_CATEGORY_HARASSMENT", "threshold": "BLOCK_NONE"},
                {"category": "HARM_CATEGORY_HATE_SPEECH", "threshold": "BLOCK_NONE"},
                {"category": "HARM_CATEGORY_SEXUALLY_EXPLICIT", "threshold": "BLOCK_NONE"},
                {"category": "HARM_CATEGORY_DANGEROUS_CONTENT", "threshold": "BLOCK_NONE"},
            ]
        )

        _last_request_time = time.time()

        # 디버그: AI 원본 응답 출력
        print(f"  [DEBUG] AI 응답 메타데이터:")
        print(f"    - Candidates: {len(response.candidates)}")
        if response.candidates:
            print(f"    - Finish Reason: {response.candidates[0].finish_reason}")
        if hasattr(response, 'prompt_feedback'):
            print(f"    - Prompt Feedback: {response.prompt_feedback}")

        print(f"  [DEBUG] AI 원본 응답:")
        print("=" * 60)
        print(response.text)
        print("=" * 60)

        # 전체 응답 구조 확인
        if response.candidates:
            full_text = ""
            for part in response.candidates[0].content.parts:
                full_text += part.text
            print(f"  [DEBUG] Parts에서 추출한 전체 텍스트:")
            print("=" * 60)
            print(full_text)
            print("=" * 60)
            # Parts에서 추출한 전체 텍스트 사용
            response_text = full_text
        else:
            response_text = response.text

        # 응답 파싱
        comment = _parse_response(response_text)

        # 디버그: 파싱 결과 출력
        print(f"  [DEBUG] 파싱 후 강점: {comment['strengths'][:100]}...")
        print(f"  [DEBUG] 파싱 후 개선: {comment['improvements'][:100]}...")

        return comment

    except Exception as e:
        print(f"  [Warning] AI 코멘트 생성 실패: {e}")
        return _get_fallback_comment()


def _build_prompt(variables: Dict) -> str:
    """AI 프롬프트 생성"""

    # 단위 변환
    com_descent_cm = variables.get('com_descent', 0) * 100
    jump_distance_cm = variables.get('jump_distance_m', 0) * 100

    prompt = f"""제자리멀리뛰기 분석 데이터:
- 이륙각: {variables.get('takeoff_angle', 'N/A'):.1f}도, 수평속도: {variables.get('takeoff_horizontal_vel', 'N/A'):.2f}m/s, 수직속도: {variables.get('takeoff_vertical_vel', 'N/A'):.2f}m/s
- 점프거리: {jump_distance_cm:.1f}cm, 반동시간: {variables.get('amortization_time', 'N/A'):.3f}초
- 팔스윙속도: {variables.get('arm_forward_velocity_max', 'N/A'):.1f}deg/s, COM하강: {com_descent_cm:.1f}cm
- 엉덩이각: {variables.get('hip_angle_takeoff_converted', 'N/A'):.1f}도, 무릎각: {variables.get('knee_angle_takeoff_converted', 'N/A'):.1f}도

위 데이터로 강점 2-3개, 개선사항 2-3개를 각 50-80자로 작성하세요.

출력 형식:
핵심 강점:
- [강점1]
- [강점2]
- [강점3]

개선 필요 사항:
- [개선사항1]
- [개선사항2]
- [개선사항3]
"""

    return prompt


def _parse_response(response_text: str) -> Dict[str, str]:
    """AI 응답 파싱"""

    strengths_lines = []
    improvements_lines = []

    current_section = None

    for line in response_text.split('\n'):
        line = line.strip()

        if '핵심 강점' in line or 'Strengths' in line or '강점' in line:
            current_section = 'strengths'
        elif '개선 필요' in line or 'Improvements' in line or '개선' in line:
            current_section = 'improvements'
        elif line.startswith('-') or line.startswith('•') or line.startswith('*'):
            # 불릿 포인트 제거
            content = line.lstrip('-•*').strip()
            if content:
                if current_section == 'strengths':
                    strengths_lines.append(content)
                elif current_section == 'improvements':
                    improvements_lines.append(content)

    return {
        'strengths': '\n'.join(strengths_lines[:3]),  # 최대 3개
        'improvements': '\n'.join(improvements_lines[:3])  # 최대 3개
    }


def _get_fallback_comment() -> Dict[str, str]:
    """API 실패 시 기본 코멘트"""
    return {
        'strengths': '동작 분석이 완료되었습니다.\n상세 피드백은 담당자에게 문의하세요.',
        'improvements': '개별 맞춤 피드백은 담당자와 상담하세요.'
    }
