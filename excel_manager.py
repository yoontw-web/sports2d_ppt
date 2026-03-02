# -*- coding: utf-8 -*-
"""Excel accumulation manager for jump analysis results."""

import os
from copy import copy
from datetime import datetime

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill


HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
CATEGORY_FONT = Font(bold=True, size=12)
CATEGORY_FILL = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
CENTER_ALIGN = Alignment(horizontal="center", vertical="center")


HEADERS = [
    "이름",
    "소속",
    "측정일자",
    "무게중심하강량(m)",
    "하강속도(m/s)",
    "Hip최저각도(°)",
    "Knee최저각도(°)",
    "Ankle최저각도(°)",
    "Hip최저각도_변환(°)",
    "Knee최저각도_변환(°)",
    "Ankle최저각도_변환(°)",
    "팔백스윙각도(°)",
    "팔백스윙속도(°/s)",
    "Hip최대각속도(°/s)",
    "Knee최대각속도(°/s)",
    "Ankle최대각속도(°/s)",
    "Hip이륙각도(°)",
    "Knee이륙각도(°)",
    "Ankle이륙각도(°)",
    "Hip이륙각도_변환(°)",
    "Knee이륙각도_변환(°)",
    "Ankle이륙각도_변환(°)",
    "팔스윙최고속도(°/s)",
    "도약전환시간(s)",
    "수직속도(m/s)",
    "수평속도(m/s)",
    "이륙각도(°)",
    "비행Hip각속도(°/s)",
    "비행Hip최저각도(°)",
    "비행Knee최저각도(°)",
    "엉덩이최대각도변환(°)",
    "무릎최대각도변환(°)",
    "무게중심발거리(cm)",
    "회차",
    "landing_offset_frames",
]


CATEGORY_GROUPS = [
    ("기본정보", 3),
    ("반동 구간", 10),
    ("추진 구간", 11),
    ("이륙 및 비행", 8),
    ("착지", 1),
    ("메타정보", 2),
]


SESSION_HEADER = "회차"
LANDING_OFFSET_HEADER = "landing_offset_frames"
SESSION_COL_INDEX = HEADERS.index(SESSION_HEADER) + 1  # 1-based
LANDING_OFFSET_COL_INDEX = HEADERS.index(LANDING_OFFSET_HEADER) + 1  # 1-based
FIRST_NUMERIC_COL = 4
LAST_NUMERIC_COL = 33


class ExcelManager:
    def __init__(self, data_dir="./data"):
        self.data_dir = data_dir
        os.makedirs(data_dir, exist_ok=True)

    def get_organization(self, student_info):
        return student_info.get("affiliation", "미분류")

    def get_excel_path(self, organization):
        return os.path.join(self.data_dir, f"{organization}.xlsx")

    @staticmethod
    def _normalize_date_text(value):
        if value is None:
            return ""
        if isinstance(value, datetime):
            return value.strftime("%Y-%m-%d")

        text = str(value).strip()
        if not text:
            return ""

        text = text.replace(".", "-").replace("/", "-")
        if len(text) == 8 and text.isdigit():
            return f"{text[:4]}-{text[4:6]}-{text[6:]}"

        try:
            return datetime.fromisoformat(text).strftime("%Y-%m-%d")
        except Exception:
            return text

    @staticmethod
    def _normalize_session_text(value):
        if value is None:
            return ""
        text = str(value).strip()
        if not text:
            return ""
        if text.isdigit():
            return str(int(text))
        return text

    @staticmethod
    def _normalize_landing_offset_text(value):
        if value is None:
            return ""
        text = str(value).strip().lower()
        if not text:
            return ""
        if text.startswith("i") and len(text) > 1:
            text = text[1:]
        try:
            return str(int(float(text)))
        except Exception:
            return text

    @staticmethod
    def _format_offset_tag(offset_text):
        if not offset_text:
            return ""
        try:
            return f"i{int(offset_text)}"
        except Exception:
            return str(offset_text)

    @staticmethod
    def _find_header_col(ws, header_name):
        for col_idx in range(1, ws.max_column + 1):
            header = ws.cell(2, col_idx).value
            if str(header).strip() == header_name:
                return col_idx
        return None

    def _ensure_column(self, ws, header_name, category_name="메타정보", width=14):
        existing = self._find_header_col(ws, header_name)
        if existing:
            return existing

        col_idx = ws.max_column + 1
        ws.cell(2, col_idx).value = header_name

        if col_idx > 1:
            ref_header = ws.cell(2, col_idx - 1)
            target_header = ws.cell(2, col_idx)
            try:
                target_header.font = copy(ref_header.font)
                target_header.fill = copy(ref_header.fill)
                target_header.alignment = copy(ref_header.alignment)
                target_header.number_format = ref_header.number_format
            except Exception:
                target_header.font = HEADER_FONT
                target_header.fill = HEADER_FILL
                target_header.alignment = CENTER_ALIGN

        ws.cell(1, col_idx).value = category_name
        ws.cell(1, col_idx).font = CATEGORY_FONT
        ws.cell(1, col_idx).fill = CATEGORY_FILL
        ws.cell(1, col_idx).alignment = CENTER_ALIGN
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width
        return col_idx

    def _ensure_session_column(self, ws):
        return self._ensure_column(ws, SESSION_HEADER, category_name="메타정보", width=10)

    def _ensure_landing_offset_column(self, ws):
        return self._ensure_column(ws, LANDING_OFFSET_HEADER, category_name="메타정보", width=16)

    def create_new_workbook(self, excel_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "분석 데이터"

        col_idx = 1
        for category, count in CATEGORY_GROUPS:
            start_col = col_idx
            end_col = col_idx + count - 1
            ws.merge_cells(
                start_row=1,
                start_column=start_col,
                end_row=1,
                end_column=end_col,
            )
            cell = ws.cell(1, start_col)
            cell.value = category
            cell.font = CATEGORY_FONT
            cell.alignment = CENTER_ALIGN
            cell.fill = CATEGORY_FILL
            col_idx += count

        for idx, header in enumerate(HEADERS, start=1):
            cell = ws.cell(2, idx)
            cell.value = header
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = CENTER_ALIGN

        for col_idx in range(1, len(HEADERS) + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 16
        ws.column_dimensions[openpyxl.utils.get_column_letter(SESSION_COL_INDEX)].width = 10
        ws.column_dimensions[openpyxl.utils.get_column_letter(LANDING_OFFSET_COL_INDEX)].width = 16

        wb.save(excel_path)
        return wb

    def append_data(self, student_info, variables):
        organization = self.get_organization(student_info)
        excel_path = self.get_excel_path(organization)

        if os.path.exists(excel_path):
            wb = openpyxl.load_workbook(excel_path)
            ws = wb.active
        else:
            wb = self.create_new_workbook(excel_path)
            ws = wb.active

        session_col_idx = self._ensure_session_column(ws)
        landing_col_idx = self._ensure_landing_offset_column(ws)

        student_name = student_info.get("name", "이름없음")
        today = datetime.now().strftime("%Y-%m-%d")
        measurement_date = self._normalize_date_text(student_info.get("measurement_date", today)) or today
        measurement_session = self._normalize_session_text(student_info.get("measurement_session", ""))
        landing_offset_frames = self._normalize_landing_offset_text(student_info.get("landing_offset_frames", ""))

        update_row = None
        for row_idx in range(3, ws.max_row + 1):
            existing_name = ws.cell(row_idx, 1).value
            existing_date = self._normalize_date_text(ws.cell(row_idx, 3).value)
            existing_session = self._normalize_session_text(ws.cell(row_idx, session_col_idx).value)
            existing_offset = self._normalize_landing_offset_text(ws.cell(row_idx, landing_col_idx).value)
            if (
                existing_name == student_name
                and existing_date == measurement_date
                and existing_session == measurement_session
                and existing_offset == landing_offset_frames
            ):
                update_row = row_idx
                break

        session_text = f" #{measurement_session}" if measurement_session else ""
        offset_text = f" ({self._format_offset_tag(landing_offset_frames)})" if landing_offset_frames else ""
        if update_row:
            print(f"  [UPDATE] {student_name} - {measurement_date}{session_text}{offset_text}")
            target_row = update_row
        else:
            print(f"  [NEW] {student_name} - {measurement_date}{session_text}{offset_text}")
            target_row = ws.max_row + 1

        row_data = [
            student_name,
            organization,
            measurement_date,
            variables.get("com_descent", 0),
            variables.get("com_descent_velocity_max", 0),
            variables.get("hip_angle_takeoff", 0),
            variables.get("knee_angle_takeoff", 0),
            variables.get("ankle_angle_takeoff", 0),
            variables.get("hip_angle_takeoff_converted", 0),
            variables.get("knee_angle_takeoff_converted", 0),
            variables.get("ankle_angle_takeoff_converted", 0),
            variables.get("arm_backswing_angle_max", 0),
            variables.get("arm_backswing_velocity_max", 0),
            variables.get("hip_angvel_max", 0),
            variables.get("knee_angvel_max", 0),
            variables.get("ankle_angvel_max", 0),
            variables.get("hip_angle_at_takeoff", 0),
            variables.get("knee_angle_at_takeoff", 0),
            variables.get("ankle_angle_at_takeoff", 0),
            variables.get("hip_angle_at_takeoff_converted", 0),
            variables.get("knee_angle_at_takeoff_converted", 0),
            variables.get("ankle_angle_at_takeoff_converted", 0),
            variables.get("arm_forward_velocity_max", 0),
            variables.get("amortization_time", 0),
            variables.get("takeoff_vertical_vel", 0),
            variables.get("takeoff_horizontal_vel", 0),
            variables.get("takeoff_angle", 0),
            variables.get("hip_angvel_flight_max", 0),
            variables.get("hip_angle_flight_min", 0),
            variables.get("knee_angle_flight_min", 0),
            variables.get("hip_angle_max_converted", 0),
            variables.get("knee_angle_max_converted", 0),
            variables.get("landing_ankle_offset", 0),
            measurement_session,
            landing_offset_frames,
        ]

        for col_idx, value in enumerate(row_data, start=1):
            ws.cell(target_row, col_idx).value = value

        for col_idx in range(FIRST_NUMERIC_COL, LAST_NUMERIC_COL + 1):
            ws.cell(target_row, col_idx).number_format = "0.000"

        wb.save(excel_path)
        print(f"  [EXCEL] saved: {organization}.xlsx")

    def sort_excel_data(self, organization):
        excel_path = self.get_excel_path(organization)
        if not os.path.exists(excel_path):
            print(f"  [SKIP] {organization}.xlsx not found")
            return

        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
        if ws.max_row < 3:
            wb.close()
            print(f"  [SKIP] {organization}.xlsx has no data rows")
            return

        session_col_idx = self._ensure_session_column(ws)
        landing_col_idx = self._ensure_landing_offset_column(ws)

        data_rows = []
        for row_idx in range(3, ws.max_row + 1):
            row_data = []
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row_idx, col_idx)
                row_data.append({"value": cell.value, "number_format": cell.number_format})
            data_rows.append(row_data)

        def sort_key(row):
            name = str(row[0]["value"] or "")
            date_text = self._normalize_date_text(row[2]["value"])

            session_val = ""
            if session_col_idx and (session_col_idx - 1) < len(row):
                session_val = self._normalize_session_text(row[session_col_idx - 1]["value"])
            session_num = int(session_val) if session_val.isdigit() else 0

            offset_val = ""
            if landing_col_idx and (landing_col_idx - 1) < len(row):
                offset_val = self._normalize_landing_offset_text(row[landing_col_idx - 1]["value"])
            offset_num = int(offset_val) if offset_val.lstrip("-").isdigit() else 0

            return date_text, name, session_num, session_val, offset_num, offset_val

        data_rows.sort(key=sort_key)

        for row_idx, row_data in enumerate(data_rows, start=3):
            for col_idx, cell_data in enumerate(row_data, start=1):
                cell = ws.cell(row_idx, col_idx)
                cell.value = cell_data["value"]
                cell.number_format = cell_data["number_format"]

        wb.save(excel_path)
        print(f"  [SORT] sorted: {organization}.xlsx")
