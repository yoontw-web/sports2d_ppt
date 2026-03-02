# -*- coding: utf-8 -*-
"""PPT generation module for jump analysis reports."""

from __future__ import annotations

import os
from typing import Dict, Iterable, Tuple

from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

from ai_comment_generator import generate_comment


def normalize_shape_name(name: str) -> str:
    """Normalize shape names so matching is robust to template naming differences."""
    return (name or "").strip().lower().replace(" ", "_").replace("-", "_")


def _build_shape_index(prs: Presentation) -> Dict[str, Tuple[int, object, object]]:
    """Build a normalized shape-name index once per presentation."""
    index: Dict[str, Tuple[int, object, object]] = {}
    for slide_idx, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            key = normalize_shape_name(getattr(shape, "name", ""))
            if key and key not in index:
                index[key] = (slide_idx, slide, shape)
    return index


def _find_shape(
    prs: Presentation,
    shape_name: str,
    shape_index: Dict[str, Tuple[int, object, object]] | None = None,
):
    target = normalize_shape_name(shape_name)
    if shape_index and target in shape_index:
        return shape_index[target]

    for slide_idx, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            if normalize_shape_name(getattr(shape, "name", "")) == target:
                return slide_idx, slide, shape
    return None, None, None


def _insert_image_on_shape(slide, shape, shape_name: str, image_path: str) -> bool:
    """Overlay image on target shape bounds."""
    try:
        left, top, width, height = shape.left, shape.top, shape.width, shape.height
        if hasattr(shape, "fill"):
            try:
                shape.fill.background()
            except Exception:
                pass
        slide.shapes.add_picture(image_path, left, top, width, height)
        print(f"    [OK] {shape_name} <- {os.path.basename(image_path)}")
        return True
    except Exception as exc:
        print(f"    [FAIL] {shape_name}: {exc}")
        return False


def insert_image_to_named_shape(
    prs: Presentation,
    shape_name: str,
    image_path: str,
    shape_index: Dict[str, Tuple[int, object, object]] | None = None,
):
    """
    Try to insert image to a named shape.

    Returns:
        (ok: bool, reason: str)
        reason in {"ok", "missing_image", "missing_shape", "insert_error"}
    """
    if not os.path.exists(image_path):
        print(f"    [MISS][IMG] {shape_name}: {image_path}")
        return False, "missing_image"

    _slide_idx, slide, shape = _find_shape(prs, shape_name, shape_index=shape_index)
    if slide is None or shape is None:
        print(f"    [MISS][SHAPE] {shape_name}")
        return False, "missing_shape"

    if _insert_image_on_shape(slide, shape, shape_name, image_path):
        return True, "ok"
    return False, "insert_error"


def get_slide_from_anchor(
    prs: Presentation,
    anchor_shape_name: str,
    offset: int = 0,
    shape_index: Dict[str, Tuple[int, object, object]] | None = None,
):
    """Get slide index by finding an anchor shape then applying offset."""
    slide_idx, _slide, _shape = _find_shape(prs, anchor_shape_name, shape_index=shape_index)
    if slide_idx is None:
        return None
    target = slide_idx + offset
    if 0 <= target < len(prs.slides):
        return prs.slides[target]
    return None


def _replace_text_in_paragraph(paragraph, replacements: Dict[str, str]) -> None:
    full_text = paragraph.text or ""
    if not full_text:
        return

    new_text = full_text
    for key, value in replacements.items():
        if key.startswith("_"):
            if key in new_text:
                new_text = new_text.replace(key, str(value))
        else:
            placeholder = f"{{{{{key}}}}}"
            if placeholder in new_text:
                new_text = new_text.replace(placeholder, str(value))

    if new_text != full_text:
        for run in paragraph.runs[:]:
            run.text = ""
        if paragraph.runs:
            paragraph.runs[0].text = new_text
        else:
            paragraph.add_run().text = new_text


def _replace_text_in_shape(shape, replacements: Dict[str, str]) -> None:
    if hasattr(shape, "shapes"):
        for sub_shape in shape.shapes:
            _replace_text_in_shape(sub_shape, replacements)

    if getattr(shape, "has_text_frame", False) and shape.text_frame:
        for paragraph in shape.text_frame.paragraphs:
            _replace_text_in_paragraph(paragraph, replacements)

    if getattr(shape, "has_table", False) and shape.table:
        for row in shape.table.rows:
            for cell in row.cells:
                if cell.text_frame:
                    for paragraph in cell.text_frame.paragraphs:
                        _replace_text_in_paragraph(paragraph, replacements)


def replace_text_in_shapes(prs: Presentation, replacements: Dict[str, str]) -> None:
    """Replace text placeholders in all slides/shapes/tables."""
    for slide in prs.slides:
        for shape in slide.shapes:
            _replace_text_in_shape(shape, replacements)


def _capture_shape_text_style(shape, default_size_pt: int):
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


def _set_shape_text(shape, text: str, default_size_pt: int = 10):
    font_name, font_size, font_bold, font_color = _capture_shape_text_style(shape, default_size_pt)
    shape.text_frame.clear()
    paragraph = shape.text_frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = font_size
    run.font.bold = font_bold
    if font_color is not None:
        try:
            run.font.color.rgb = font_color
        except Exception:
            pass


def _update_header_slides(
    prs: Presentation,
    student_name: str,
    affiliation: str,
    measurement_date: str,
    start_slide_index: int = 2,
):
    """Apply right-top header text from slide index 2 (page 3) onwards."""
    if len(prs.slides) <= start_slide_index:
        return

    date_dot = (measurement_date or "").replace("-", ".")
    date_text = f"측정일자: {date_dot}" if date_dot else "측정일자:"
    name_text = f"{student_name}/{affiliation}" if affiliation else student_name

    for slide_idx in range(start_slide_index, len(prs.slides)):
        slide = prs.slides[slide_idx]
        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue

            shape_name = normalize_shape_name(getattr(shape, "name", ""))
            current_text = (shape.text or "").strip()
            lower_text = current_text.lower()

            if "date" in shape_name:
                _set_shape_text(shape, date_text, default_size_pt=10)
                continue

            if "name" in shape_name or "school" in shape_name:
                _set_shape_text(shape, name_text, default_size_pt=10)
                continue

            if current_text.startswith("측정일자:") or current_text.startswith("Measurement Date:"):
                _set_shape_text(shape, date_text, default_size_pt=10)
                continue

            if "/" in current_text and (
                "name" in lower_text or "school" in lower_text or len(current_text) <= 80
            ):
                _set_shape_text(shape, name_text, default_size_pt=10)


def _insert_mapping(
    prs: Presentation,
    shape_index: Dict[str, Tuple[int, object, object]],
    charts_dir: str,
    mapping: Dict[str, str],
    title: str,
) -> int:
    print(f"\n  [{title}]")
    inserted = 0
    for shape_name, image_file in mapping.items():
        image_path = os.path.join(charts_dir, image_file)
        ok, _reason = insert_image_to_named_shape(prs, shape_name, image_path, shape_index=shape_index)
        if ok:
            inserted += 1
    return inserted


def _fill_takeoff_joint_table(slide, variables: Dict[str, float]) -> None:
    for shape in slide.shapes:
        if not getattr(shape, "has_table", False):
            continue

        table = shape.table
        if len(table.rows) < 3:
            continue

        row_cur = table.rows[2]
        hip_val = float(variables.get("hip_angle_takeoff", 0))
        knee_val = float(variables.get("knee_angle_takeoff", 0))
        ankle_val = float(variables.get("ankle_angle_takeoff", 0))

        hip_converted = 180 - abs(hip_val)
        knee_converted = 180 - abs(knee_val)
        ankle_converted = 90 + abs(ankle_val) if ankle_val < 0 else 90 - ankle_val

        values = [
            "",
            f"{float(variables.get('trunk_angle_takeoff', 0)):.1f}",
            f"{hip_converted:.1f}",
            f"{knee_converted:.1f}",
            f"{ankle_converted:.1f}",
        ]

        for col_idx, cell in enumerate(row_cur.cells):
            if 0 < col_idx < len(values):
                cell.text = values[col_idx]
                for paragraph in cell.text_frame.paragraphs:
                    paragraph.alignment = PP_ALIGN.CENTER
                    for run in paragraph.runs:
                        run.font.name = "Noto Sans KR"
                        run.font.size = Pt(12)
        print("    [OK] 관절 각도 표 채움")
        return


def _fill_takeoff_metric_table(slide, variables: Dict[str, float]) -> None:
    for shape in slide.shapes:
        if not getattr(shape, "has_table", False):
            continue

        table = shape.table
        if len(table.rows) < 2:
            continue

        target_row = None
        for row_idx in range(1, len(table.rows)):
            row = table.rows[row_idx]
            first = row.cells[0].text.strip() if row.cells else ""
            if ("현재" in first) or ("Current" in first):
                target_row = row
                break
        if target_row is None:
            target_row = table.rows[1]

        if len(target_row.cells) < 4:
            continue

        values = [
            f"{abs(float(variables.get('takeoff_vertical_vel', 0))):.2f}",
            f"{abs(float(variables.get('takeoff_horizontal_vel', 0))):.2f}",
            f"{abs(float(variables.get('takeoff_angle', 0))):.1f}",
        ]
        for idx, value in enumerate(values, start=1):
            cell = target_row.cells[idx]
            cell.text = value
            for paragraph in cell.text_frame.paragraphs:
                paragraph.alignment = PP_ALIGN.CENTER
                for run in paragraph.runs:
                    run.font.name = "Noto Sans KR"
                    run.font.size = Pt(12)
        print("    [OK] 이륙지표 요약 표 채움")
        return


def generate_ppt(
    result_data,
    output_path,
    template_path,
    charts_dir,
    use_ai_comment=True,
    append_history=True,
    ai_disabled_text_strengths="AI 코멘트 비활성화",
    ai_disabled_text_improvements="AI 코멘트 비활성화",
):
    """Generate a report PPT from template and chart assets."""
    folder_name = result_data.get("folder_name", "")
    student_info = result_data.get("student_info", {}) or {}
    variables = result_data.get("variables", {}) or {}

    print(f"\n  Generating PPT for {folder_name}...")

    prs = Presentation(template_path)
    shape_index = _build_shape_index(prs)
    inserted_count = 0

    # Page 2 frame insertion + diagnostics (5-frame lock).
    frame_mapping = {
        "Img_Countermovement": "frame_countermovement.png",
        "Img_Propulsion": "frame_propulsion.png",
        "Img_Takeoff": "frame_takeoff.png",
        "Img_Flight": "frame_flight.png",
        "Img_Landing": "frame_landing.png",
    }
    print("\n  [슬라이드 2] 동작 프레임")
    missing_images = []
    missing_shapes = []
    insert_errors = []
    frame_ok = 0
    for shape_name, image_file in frame_mapping.items():
        image_path = os.path.join(charts_dir, image_file)
        ok, reason = insert_image_to_named_shape(prs, shape_name, image_path, shape_index=shape_index)
        if ok:
            frame_ok += 1
            inserted_count += 1
            continue
        if reason == "missing_image":
            missing_images.append(image_file)
        elif reason == "missing_shape":
            missing_shapes.append(shape_name)
        else:
            insert_errors.append(shape_name)
    print(
        f"    [FRAME_SUMMARY] inserted={frame_ok}/5, "
        f"missing_images={len(missing_images)}, missing_shapes={len(missing_shapes)}, errors={len(insert_errors)}"
    )
    if missing_images:
        print(f"    [DIAG][FRAME] image missing -> {', '.join(missing_images)}")
    if missing_shapes:
        print(f"    [DIAG][FRAME] template shape missing -> {', '.join(missing_shapes)}")
    if insert_errors:
        print(f"    [DIAG][FRAME] insert failed -> {', '.join(insert_errors)}")

    inserted_count += _insert_mapping(
        prs,
        shape_index,
        charts_dir,
        {
            "Chart_Countermovement_COM Descent": "chart_com_descent.png",
            "Countermovement_COM Descent Velocity": "chart_com_velocity.png",
        },
        "슬라이드 3 COM 그래프",
    )

    print("\n  [슬라이드 4] 반동 이미지 + 관절 각도 표")
    ok, _reason = insert_image_to_named_shape(
        prs,
        "Img_Countermovement_2",
        os.path.join(charts_dir, "frame_countermovement.png"),
        shape_index=shape_index,
    )
    if ok:
        inserted_count += 1

    slide_5 = get_slide_from_anchor(prs, "Chart_Countermovement_COM Descent", offset=1, shape_index=shape_index)
    if slide_5 is None and len(prs.slides) >= 5:
        slide_5 = prs.slides[4]
    if slide_5 is not None:
        _fill_takeoff_joint_table(slide_5, variables)

    inserted_count += _insert_mapping(
        prs,
        shape_index,
        charts_dir,
        {
            "chart_Countermovement_Arm Backswing Angle": "chart_arm_backswing_angle.png",
            "chart_Countermovement_Arm Backswing Vel": "chart_arm_backswing_vel.png",
        },
        "슬라이드 5 팔 백스윙",
    )

    inserted_count += _insert_mapping(
        prs,
        shape_index,
        charts_dir,
        {
            "chart_propulsion_angvel": "chart_lower_limb_angvel.png",
            "chart_propulsion_angle": "chart_max_angles.png",
        },
        "슬라이드 6 하지 각속도/각도",
    )

    inserted_count += _insert_mapping(
        prs,
        shape_index,
        charts_dir,
        {
            "chart_propulsion_arm forward swing accel": "chart_arm_swing_speed.png",
            "chart_propulsion_jump_transition_time": "chart_amortization_time.png",
        },
        "슬라이드 7 팔스윙/완충전환",
    )

    print("\n  [슬라이드 8] 이륙 벡터")
    for shape_name, image_file in (
        ("chart_takeoff_velocity_vector", "chart_takeoff_vector.png"),
        ("Img_Propulsion_2", "frame_propulsion.png"),
    ):
        ok, _reason = insert_image_to_named_shape(
            prs,
            shape_name,
            os.path.join(charts_dir, image_file),
            shape_index=shape_index,
        )
        if ok:
            inserted_count += 1
    slide_9 = get_slide_from_anchor(prs, "chart_takeoff_velocity_vector", offset=0, shape_index=shape_index)
    if slide_9 is None and len(prs.slides) >= 9:
        slide_9 = prs.slides[8]
    if slide_9 is not None:
        _fill_takeoff_metric_table(slide_9, variables)

    inserted_count += _insert_mapping(
        prs,
        shape_index,
        charts_dir,
        {
            "chart_propulsion_hip_angvel": "chart_hip_angvel.png",
            "chart_hip_knee_angle": "chart_hip_knee_angle.png",
        },
        "슬라이드 9 비행 구간",
    )

    print("\n  [슬라이드 10] 착지 오프셋")
    ok, _reason = insert_image_to_named_shape(
        prs,
        "landing_ankle_offset",
        os.path.join(charts_dir, "chart_landing_offset.png"),
        shape_index=shape_index,
    )
    if ok:
        inserted_count += 1

    print("\n  [AI 코멘트 생성]")
    if use_ai_comment:
        try:
            ai_comment = generate_comment(variables)
            print("    [OK] AI 코멘트 생성 완료")
        except Exception as exc:
            print(f"    [WARN] AI 코멘트 생성 실패, 기본값 사용: {exc}")
            ai_comment = {"strengths": "동작 분석 완료", "improvements": "현장 코치 피드백 권장"}
    else:
        print("    [INFO] AI 코멘트 비활성화")
        ai_comment = {
            "strengths": ai_disabled_text_strengths,
            "improvements": ai_disabled_text_improvements,
        }

    student_name = student_info.get("name", folder_name)
    affiliation = student_info.get("affiliation", "N/A")
    measurement_date = student_info.get("measurement_date", "N/A")

    replacements = {
        "STUDENT_NAME": student_name,
        "AFFILIATION": affiliation,
        "MEASUREMENT_DATE": measurement_date,
        "_소속명": f"{affiliation}_소속명",
        "STRENGTHS": ai_comment.get("strengths", ""),
        "IMPROVEMENTS": ai_comment.get("improvements", ""),
        "TAKEOFF_VY_M_PER_S": f"{float(variables.get('takeoff_vertical_vel', 0)):.2f}",
        "TAKEOFF_VX_M_PER_S": f"{float(variables.get('takeoff_horizontal_vel', 0)):.2f}",
        "TAKEOFF_ANGLE_DEG": f"{float(variables.get('takeoff_angle', 0)):.1f}",
        "JUMP_TRANSITION_TIME": f"{float(variables.get('amortization_time', 0)):.2f}",
        "TRUNK_ANGLE": f"{float(variables.get('trunk_angle_takeoff', 0)):.1f}",
        "HIP_ANGLE": f"{float(variables.get('hip_angle_takeoff', 0)):.1f}",
        "KNEE_ANGLE": f"{float(variables.get('knee_angle_takeoff', 0)):.1f}",
        "ANKLE_ANGLE": f"{float(variables.get('ankle_angle_takeoff', 0)):.1f}",
    }
    replace_text_in_shapes(prs, replacements)

    # Safety patch: ensure slide 3 (index 2) header is updated too.
    _update_header_slides(
        prs,
        student_name=student_name,
        affiliation=affiliation,
        measurement_date=measurement_date,
        start_slide_index=2,
    )

    prs.save(output_path)
    print(f"\n    [SAVE] {output_path}")
    print(f"    [INSERTED] {inserted_count} images")

    if append_history:
        try:
            from history_postprocessor import append_history_pages

            append_history_pages(
                output_path,
                result_data,
                charts_dir,
                options={
                    "history_compare_count": 3,
                    "mini_charts_per_slide": 4,
                    "exclude_same_date_history": True,
                },
            )
        except Exception as exc:
            print(f"  [HISTORY][WARN] post-processing skipped: {exc}")

    return output_path, inserted_count, 0


if __name__ == "__main__":
    print("PPT generator module loaded successfully")
