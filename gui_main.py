# -*- coding: utf-8 -*-
"""Tkinter GUI for jump analysis and PPT generation."""

from __future__ import annotations

import glob
import json
import os
import sys
import threading
import traceback
import uuid
from queue import Empty, Queue

import pandas as pd
import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, scrolledtext, ttk

import ppt_generator
from excel_manager import ExcelManager
from jump_analysis import CONFIG
from main import (
    FULL_BATCH_LANDING_OFFSETS,
    generate_all_charts,
    generate_ppt_filename,
    get_organization_from_folder,
    get_output_charts_dir,
)
from naming_utils import normalize_offset_tag, parse_measurement_folder_name


PRESET_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "gui_presets.json")
DEFAULT_PRESET_DATA = {
    "presets": [{"name": "Default i-4", "threshold_cm": 5.0, "landing_offsets": [-4]}]
}


def configure_console_utf8():
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def configure_default_font(root):
    try:
        families = set(tkfont.families(root))
    except Exception:
        families = set()
    preferred = ["맑은 고딕", "Malgun Gothic", "Noto Sans KR", "나눔고딕", "NanumGothic", "AppleGothic"]
    family = next((f for f in preferred if f in families), None)
    if not family:
        return
    for name in (
        "TkDefaultFont",
        "TkTextFont",
        "TkMenuFont",
        "TkHeadingFont",
        "TkCaptionFont",
        "TkSmallCaptionFont",
        "TkIconFont",
        "TkTooltipFont",
    ):
        try:
            f = tkfont.nametofont(name)
            f.configure(family=family, size=10)
        except Exception:
            pass


def load_student_info_df(path):
    for enc in ("utf-8", "utf-8-sig", "cp949", "euc-kr"):
        try:
            return pd.read_csv(path, encoding=enc)
        except Exception:
            continue
    return pd.DataFrame()


def discover_student_folders(input_dir):
    rows = []
    if not os.path.isdir(input_dir):
        return rows
    for d in sorted(os.listdir(input_dir)):
        p = os.path.join(input_dir, d)
        if not os.path.isdir(p) or d == "charts":
            continue
        if glob.glob(os.path.join(p, "*_m_*.trc")):
            rows.append(p)
            continue
        for sub in sorted(os.listdir(p)):
            sp = os.path.join(p, sub)
            if os.path.isdir(sp) and sub != "charts" and glob.glob(os.path.join(sp, "*_m_*.trc")):
                rows.append(sp)
    return sorted(rows)


def build_student_info(folder_path, student_info_df):
    folder_name = os.path.basename(folder_path)
    parsed = parse_measurement_folder_name(folder_name)
    student_name = parsed.get("student_name", folder_name)
    org = get_organization_from_folder(folder_path)
    info = {"name": student_name, "affiliation": org}
    if parsed.get("measurement_date"):
        info["measurement_date"] = parsed["measurement_date"]
    if parsed.get("session"):
        info["measurement_session"] = parsed["session"]
    if student_info_df is not None and not student_info_df.empty and "name" in student_info_df.columns:
        try:
            m = student_info_df[student_info_df["name"] == student_name]
            if not m.empty:
                info = m.iloc[0].to_dict()
                info["affiliation"] = org
                if parsed.get("measurement_date"):
                    info["measurement_date"] = parsed["measurement_date"]
                if parsed.get("session"):
                    info["measurement_session"] = parsed["session"]
        except Exception:
            pass
    return info


class JumpAnalysisGUI:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("제자리멀리뛰기 분석 GUI")
        self.root.geometry("1280x850")
        self.root.minsize(1120, 740)
        configure_default_font(self.root)

        self.input_dir = tk.StringVar(value=CONFIG["input_dir"])
        self.output_dir = tk.StringVar(value=CONFIG["output_dir"])
        self.ai_enabled = tk.BooleanVar(value=True)
        self.full_threshold_cm = tk.DoubleVar(value=5.0)
        self.selected_landing_offset = tk.DoubleVar(value=-4.0)
        self.search_var = tk.StringVar(value="")
        self.preset_name = tk.StringVar(value="")
        self.preset_info = tk.StringVar(value="")
        self.progress_text = tk.StringVar(value="진행률: 0/0 (0.0%)")
        self.current_job_text = tk.StringVar(value="현재 작업: 대기")
        self.summary_text = tk.StringVar(value="총 0개 | 성공 0 | 실패 0")

        self.result_queue = Queue()
        self.processing = False
        self.students = []
        self.student_item_to_path = {}
        self.queue_item_by_job = {}
        self.queue_meta = {}

        self.presets = self._load_presets()
        if self.presets:
            self.preset_name.set(self.presets[0]["name"])

        self._build_ui()
        self._on_selected_landing_change(None)
        self._refresh_presets_ui()
        self.scan_students()

    def _load_presets(self):
        if not os.path.exists(PRESET_FILE):
            self._save_default_presets()
        try:
            with open(PRESET_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception:
            data = DEFAULT_PRESET_DATA
        out = []
        for p in data.get("presets", []):
            n = self._normalize_preset(p)
            if n:
                out.append(n)
        if not out:
            out = [self._normalize_preset(DEFAULT_PRESET_DATA["presets"][0])]
            self._save_default_presets()
        return out

    def _save_default_presets(self):
        try:
            with open(PRESET_FILE, "w", encoding="utf-8") as f:
                json.dump(DEFAULT_PRESET_DATA, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    @staticmethod
    def _normalize_preset(item):
        if not isinstance(item, dict):
            return None
        name = str(item.get("name", "")).strip() or "Preset"
        try:
            threshold_cm = float(item.get("threshold_cm", 5.0))
        except Exception:
            threshold_cm = 5.0
        offsets = item.get("landing_offsets", [-4])
        if not isinstance(offsets, list):
            offsets = [-4]
        normalized = []
        for v in offsets:
            try:
                iv = int(round(float(v)))
                if iv not in normalized:
                    normalized.append(iv)
            except Exception:
                continue
        if not normalized:
            normalized = [-4]
        return {"name": name, "threshold_cm": threshold_cm, "landing_offsets": normalized}

    def _selected_preset(self):
        name = self.preset_name.get().strip()
        for p in self.presets:
            if p["name"] == name:
                return p
        return self.presets[0]

    def _refresh_presets_ui(self):
        vals = [p["name"] for p in self.presets]
        self.preset_combo["values"] = vals
        if vals and self.preset_name.get() not in vals:
            self.preset_name.set(vals[0])
        p = self._selected_preset()
        self.preset_info.set(
            f"Threshold={p['threshold_cm']:.1f}cm | landing_offsets={', '.join(normalize_offset_tag(v) for v in p['landing_offsets'])}"
        )

    def _build_ui(self):
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(2, weight=1)
        self.root.rowconfigure(3, weight=1)
        self.root.rowconfigure(4, weight=1)

        top = ttk.Frame(self.root, padding=10)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(0, weight=1)
        top.columnconfigure(1, weight=1)

        s = ttk.LabelFrame(top, text="기본 설정", padding=10)
        s.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        s.columnconfigure(1, weight=1)
        ttk.Label(s, text="Input 폴더").grid(row=0, column=0, sticky="w")
        ttk.Entry(s, textvariable=self.input_dir).grid(row=0, column=1, sticky="ew", padx=4)
        ttk.Button(s, text="찾아보기", command=self.browse_input).grid(row=0, column=2)
        ttk.Label(s, text="Output 폴더").grid(row=1, column=0, sticky="w")
        ttk.Entry(s, textvariable=self.output_dir).grid(row=1, column=1, sticky="ew", padx=4)
        ttk.Button(s, text="찾아보기", command=self.browse_output).grid(row=1, column=2)
        ttk.Label(s, text="전체실행 Threshold (cm)").grid(row=2, column=0, sticky="w")
        sc = ttk.Scale(s, from_=4.0, to=15.0, variable=self.full_threshold_cm, command=self._on_threshold_change)
        sc.grid(row=2, column=1, sticky="ew", padx=4)
        self.th_label = ttk.Label(s, text=f"{self.full_threshold_cm.get():.1f}")
        self.th_label.grid(row=2, column=2, sticky="e")
        ttk.Label(s, text="선택실행 착지 오프셋 (i)").grid(row=3, column=0, sticky="w")
        self.selected_landing_scale = ttk.Scale(
            s,
            from_=-5.0,
            to=5.0,
            variable=self.selected_landing_offset,
            command=self._on_selected_landing_change,
        )
        self.selected_landing_scale.grid(row=3, column=1, sticky="ew", padx=4)
        self.selected_landing_label = ttk.Label(s, text=f"i{int(round(self.selected_landing_offset.get()))}")
        self.selected_landing_label.grid(row=3, column=2, sticky="e")
        ttk.Checkbutton(s, text="AI 코멘트 사용", variable=self.ai_enabled).grid(row=4, column=0, columnspan=3, sticky="w")

        p = ttk.LabelFrame(top, text="프리셋", padding=10)
        p.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        p.columnconfigure(1, weight=1)
        ttk.Label(p, text="선택").grid(row=0, column=0, sticky="w")
        self.preset_combo = ttk.Combobox(p, textvariable=self.preset_name, state="readonly")
        self.preset_combo.grid(row=0, column=1, sticky="ew", padx=4)
        self.preset_combo.bind("<<ComboboxSelected>>", lambda _e: self._refresh_presets_ui())
        ttk.Button(p, text="다시읽기", command=self.reload_presets).grid(row=0, column=2)
        ttk.Label(p, textvariable=self.preset_info).grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))

        run = ttk.LabelFrame(self.root, text="실행", padding=10)
        run.grid(row=1, column=0, sticky="ew", padx=10, pady=(0, 6))
        run.columnconfigure(6, weight=1)
        self.scan_btn = ttk.Button(run, text="학생 스캔", command=self.scan_students)
        self.scan_btn.grid(row=0, column=0, padx=3)
        self.all_btn = ttk.Button(run, text="전체 실행 (4버전)", command=self.process_all)
        self.all_btn.grid(row=0, column=1, padx=3)
        self.sel_btn = ttk.Button(run, text="선택 실행 (프리셋)", command=self.process_selected)
        self.sel_btn.grid(row=0, column=2, padx=3)
        self.retry_btn = ttk.Button(run, text="실패 선택 재처리", command=self.retry_failed_selected)
        self.retry_btn.grid(row=0, column=3, padx=3)
        ttk.Label(run, text="검색").grid(row=0, column=5, sticky="e")
        se = ttk.Entry(run, textvariable=self.search_var, width=24)
        se.grid(row=0, column=6, sticky="w", padx=5)
        se.bind("<KeyRelease>", lambda _e: self.apply_student_filter(log=False))
        self.progress = ttk.Progressbar(run, mode="determinate")
        self.progress.grid(row=1, column=0, columnspan=7, sticky="ew", pady=(8, 2))
        ttk.Label(run, textvariable=self.progress_text).grid(row=2, column=0, columnspan=3, sticky="w")
        ttk.Label(run, textvariable=self.current_job_text).grid(row=2, column=3, columnspan=4, sticky="w")
        ttk.Label(run, textvariable=self.summary_text).grid(row=3, column=0, columnspan=7, sticky="w")

        st = ttk.LabelFrame(self.root, text="학생 목록 (다중선택)", padding=10)
        st.grid(row=2, column=0, sticky="nsew", padx=10, pady=(0, 6))
        st.rowconfigure(1, weight=1)
        st.columnconfigure(0, weight=1)
        bf = ttk.Frame(st)
        bf.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ttk.Button(bf, text="전체선택", command=self.select_all_students).pack(side="left", padx=(0, 4))
        ttk.Button(bf, text="전체해제", command=self.clear_student_selection).pack(side="left")
        self.student_tree = ttk.Treeview(
            st,
            columns=("folder", "org", "date", "session", "path"),
            show="headings",
            selectmode="extended",
            height=10,
        )
        for col, txt, w in (
            ("folder", "폴더명", 250),
            ("org", "조직", 140),
            ("date", "측정일자", 120),
            ("session", "회차", 70),
            ("path", "경로", 520),
        ):
            self.student_tree.heading(col, text=txt)
            self.student_tree.column(col, width=w, anchor="w")
        sy = ttk.Scrollbar(st, orient="vertical", command=self.student_tree.yview)
        sx = ttk.Scrollbar(st, orient="horizontal", command=self.student_tree.xview)
        self.student_tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        self.student_tree.grid(row=1, column=0, sticky="nsew")
        sy.grid(row=1, column=1, sticky="ns")
        sx.grid(row=2, column=0, sticky="ew")

        qf = ttk.LabelFrame(self.root, text="실행 큐 / 상태표", padding=10)
        qf.grid(row=3, column=0, sticky="nsew", padx=10, pady=(0, 6))
        qf.rowconfigure(0, weight=1)
        qf.columnconfigure(0, weight=1)
        self.queue_tree = ttk.Treeview(
            qf,
            columns=("student", "mode", "offset", "status", "message"),
            show="headings",
            selectmode="extended",
            height=8,
        )
        for col, txt, w in (
            ("student", "학생", 220),
            ("mode", "모드", 180),
            ("offset", "오프셋", 80),
            ("status", "상태", 80),
            ("message", "메시지", 680),
        ):
            self.queue_tree.heading(col, text=txt)
            self.queue_tree.column(col, width=w, anchor="w")
        self.queue_tree.tag_configure("wait", foreground="#666")
        self.queue_tree.tag_configure("running", foreground="#1d4ed8")
        self.queue_tree.tag_configure("success", foreground="#15803d")
        self.queue_tree.tag_configure("fail", foreground="#b91c1c")
        qy = ttk.Scrollbar(qf, orient="vertical", command=self.queue_tree.yview)
        qx = ttk.Scrollbar(qf, orient="horizontal", command=self.queue_tree.xview)
        self.queue_tree.configure(yscrollcommand=qy.set, xscrollcommand=qx.set)
        self.queue_tree.grid(row=0, column=0, sticky="nsew")
        qy.grid(row=0, column=1, sticky="ns")
        qx.grid(row=1, column=0, sticky="ew")

        lg = ttk.LabelFrame(self.root, text="로그", padding=10)
        lg.grid(row=4, column=0, sticky="nsew", padx=10, pady=(0, 10))
        lg.rowconfigure(0, weight=1)
        lg.columnconfigure(0, weight=1)
        self.log_text = scrolledtext.ScrolledText(lg, state="disabled", height=8)
        self.log_text.grid(row=0, column=0, sticky="nsew")

    def _on_threshold_change(self, _):
        self.th_label.configure(text=f"{self.full_threshold_cm.get():.1f}")

    def _current_selected_landing_offset(self):
        try:
            value = int(round(float(self.selected_landing_offset.get())))
        except Exception:
            value = -4
        return max(-5, min(5, value))

    def _on_selected_landing_change(self, _):
        value = self._current_selected_landing_offset()
        self.selected_landing_offset.set(float(value))
        if hasattr(self, "selected_landing_label"):
            self.selected_landing_label.configure(text=f"i{value}")

    def browse_input(self):
        p = filedialog.askdirectory(initialdir=self.input_dir.get())
        if p:
            self.input_dir.set(p)
            self.scan_students()

    def browse_output(self):
        p = filedialog.askdirectory(initialdir=self.output_dir.get())
        if p:
            self.output_dir.set(p)

    def reload_presets(self):
        self.presets = self._load_presets()
        self._refresh_presets_ui()
        self.update_log("프리셋을 다시 읽었습니다.", "INFO")

    def update_log(self, msg, level="INFO"):
        self.log_text.configure(state="normal")
        prefix = "[INFO]"
        if level == "ERROR":
            prefix = "[FAIL]"
        elif level == "SUCCESS":
            prefix = "[OK]"
        self.log_text.insert(tk.END, f"{prefix} {msg}\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state="disabled")
        self.root.update_idletasks()

    def scan_students(self):
        folders = discover_student_folders(self.input_dir.get().strip())
        self.students = []
        for path in folders:
            n = os.path.basename(path)
            p = parse_measurement_folder_name(n)
            self.students.append(
                {
                    "path": path,
                    "folder_name": n,
                    "organization": get_organization_from_folder(path),
                    "measurement_date": p.get("measurement_date", ""),
                    "measurement_session": p.get("session", ""),
                }
            )
        self.apply_student_filter(log=False)
        self.update_log(f"학생 폴더 스캔 완료: {len(self.students)}개", "INFO")

    def apply_student_filter(self, log=True):
        k = self.search_var.get().strip().lower()
        self.student_item_to_path = {}
        self.student_tree.delete(*self.student_tree.get_children())
        shown = 0
        for s in self.students:
            hay = " ".join(
                [s["folder_name"], s["organization"], s["measurement_date"], str(s["measurement_session"]), s["path"]]
            ).lower()
            if k and k not in hay:
                continue
            iid = self.student_tree.insert(
                "",
                "end",
                values=(s["folder_name"], s["organization"], s["measurement_date"], s["measurement_session"], s["path"]),
            )
            self.student_item_to_path[iid] = s["path"]
            shown += 1
        if log:
            self.update_log(f"학생 목록 표시: {shown}개", "INFO")

    def select_all_students(self):
        self.student_tree.selection_set(self.student_tree.get_children())

    def clear_student_selection(self):
        self.student_tree.selection_remove(self.student_tree.selection())

    def _selected_student_paths(self):
        out = []
        for iid in self.student_tree.selection():
            p = self.student_item_to_path.get(iid)
            if p:
                out.append(p)
        return sorted(set(out))

    def _build_jobs(self, paths, threshold_cm, offsets, mode):
        jobs = []
        tm = float(threshold_cm) / 100.0
        for path in paths:
            name = os.path.basename(path)
            for o in offsets:
                oi = int(round(float(o)))
                jobs.append(
                    {
                        "job_id": uuid.uuid4().hex,
                        "folder_path": path,
                        "folder_name": name,
                        "mode": mode,
                        "threshold_cm": float(threshold_cm),
                        "threshold": tm,
                        "landing_offset": oi,
                        "offset_tag": normalize_offset_tag(oi),
                    }
                )
        return jobs

    def process_all(self):
        if self.processing:
            return
        if not self.students:
            self.scan_students()
        paths = [s["path"] for s in self.students]
        if not paths:
            self.update_log("처리할 학생이 없습니다.", "ERROR")
            return
        jobs = self._build_jobs(paths, self.full_threshold_cm.get(), FULL_BATCH_LANDING_OFFSETS, "전체(4버전)")
        self.update_log("전체 실행 시작: i-4, i-3, i-2, i-1", "INFO")
        self._start_jobs(jobs)

    def process_selected(self):
        if self.processing:
            return
        paths = self._selected_student_paths()
        if not paths:
            self.update_log("선택 실행할 학생을 먼저 선택하세요.", "ERROR")
            return
        p = self._selected_preset()
        selected_offset = self._current_selected_landing_offset()
        jobs = self._build_jobs(paths, p["threshold_cm"], [selected_offset], f"선택({p['name']})")
        self.update_log(
            f"선택 실행 시작: {len(paths)}명, 프리셋={p['name']}, offset={normalize_offset_tag(selected_offset)}",
            "INFO",
        )
        self._start_jobs(jobs)

    def retry_failed_selected(self):
        if self.processing:
            return
        paths = []
        for iid in self.queue_tree.selection():
            meta = self.queue_meta.get(iid, {})
            if meta.get("status") == "실패" and meta.get("folder_path"):
                paths.append(meta["folder_path"])
        paths = sorted(set(paths))
        if not paths:
            self.update_log("큐에서 실패 항목을 선택하세요.", "ERROR")
            return
        p = self._selected_preset()
        selected_offset = self._current_selected_landing_offset()
        jobs = self._build_jobs(paths, p["threshold_cm"], [selected_offset], f"재처리({p['name']})")
        self.update_log(
            f"실패 재처리 시작: {len(paths)}명, 프리셋={p['name']}, offset={normalize_offset_tag(selected_offset)}",
            "INFO",
        )
        self._start_jobs(jobs)

    def _set_processing(self, v):
        self.processing = v
        st = "disabled" if v else "normal"
        self.scan_btn.configure(state=st)
        self.all_btn.configure(state=st)
        self.sel_btn.configure(state=st)
        self.retry_btn.configure(state=st)

    def _insert_queue_row(self, job):
        iid = self.queue_tree.insert(
            "",
            "end",
            values=(job["folder_name"], job["mode"], job["offset_tag"], "대기", ""),
            tags=("wait",),
        )
        self.queue_item_by_job[job["job_id"]] = iid
        self.queue_meta[iid] = {"folder_path": job["folder_path"], "status": "대기"}

    def _update_queue_row(self, job_id, status, msg):
        iid = self.queue_item_by_job.get(job_id)
        if not iid:
            return
        v = list(self.queue_tree.item(iid, "values"))
        v[3] = status
        v[4] = msg
        self.queue_tree.item(iid, values=v)
        tag = "wait"
        if status == "진행중":
            tag = "running"
        elif status == "성공":
            tag = "success"
        elif status == "실패":
            tag = "fail"
        self.queue_tree.item(iid, tags=(tag,))
        self.queue_meta[iid]["status"] = status

    def _start_jobs(self, jobs):
        if not jobs:
            self.update_log("실행할 작업이 없습니다.", "ERROR")
            return
        self._set_processing(True)
        self.progress.configure(maximum=len(jobs), value=0)
        self.progress_text.set(f"진행률: 0/{len(jobs)} (0.0%)")
        self.current_job_text.set("현재 작업: 준비 중")
        self.summary_text.set(f"총 {len(jobs)}개 | 성공 0 | 실패 0")
        for j in jobs:
            self._insert_queue_row(j)
        runtime = {
            "output_dir": self.output_dir.get().strip(),
            "template_path": CONFIG["template_path"],
            "student_info_path": CONFIG["student_info_path"],
            "use_ai_comment": bool(self.ai_enabled.get()),
        }
        t = threading.Thread(target=self._worker_run, args=(jobs, runtime), daemon=True)
        t.start()
        self.root.after(100, self.check_queue)

    def _worker_run(self, jobs, runtime):
        df = load_student_info_df(runtime["student_info_path"])
        excel_mgr = ExcelManager(data_dir="./data")
        orgs = set()
        history_targets = {}
        total = len(jobs)
        ok = 0
        fail = 0
        excel_ok = 0
        history_ok = 0

        for i, job in enumerate(jobs, 1):
            cur = f"{job['folder_name']} ({job['offset_tag']})"
            self.result_queue.put(("progress", i - 1, total, cur))
            self.result_queue.put(("job", job["job_id"], "진행중", f"{i}/{total}"))
            try:
                info = build_student_info(job["folder_path"], df)
                info["landing_offset_frames"] = job["landing_offset"]
                charts_dir = get_output_charts_dir(runtime["output_dir"], job["folder_path"], offset_tag=job["offset_tag"])
                os.makedirs(charts_dir, exist_ok=True)
                result = generate_all_charts(
                    job["folder_path"],
                    charts_dir,
                    info,
                    threshold=job["threshold"],
                    landing_offset_frames=job["landing_offset"],
                )
                if not result:
                    raise RuntimeError("분석 데이터(TRC/MOT) 처리 실패")
                org = get_organization_from_folder(job["folder_path"])
                out_name = generate_ppt_filename(job["folder_path"], job["folder_name"], offset_tag=job["offset_tag"])
                out_dir = os.path.join(runtime["output_dir"], org)
                os.makedirs(out_dir, exist_ok=True)
                out_pptx = os.path.join(out_dir, out_name)
                result_info = dict(result.get("student_info", {}) or {})
                result_info.setdefault("name", info.get("name", job["folder_name"]))
                result_info["affiliation"] = org
                result_info["landing_offset_frames"] = job["landing_offset"]
                if info.get("measurement_date"):
                    result_info["measurement_date"] = info["measurement_date"]
                if info.get("measurement_session"):
                    result_info["measurement_session"] = info["measurement_session"]
                result["student_info"] = result_info
                ppt_generator.generate_ppt(
                    result,
                    out_pptx,
                    runtime["template_path"],
                    charts_dir,
                    use_ai_comment=runtime["use_ai_comment"],
                    append_history=False,
                )
                excel_mgr.append_data(result_info, result.get("variables", {}) or {})
                orgs.add(org)
                excel_ok += 1
                if os.path.exists(out_pptx):
                    history_targets[out_pptx] = (result_info, result.get("variables", {}) or {}, charts_dir)
                ok += 1
                self.result_queue.put(("job", job["job_id"], "성공", "완료"))
                self.result_queue.put(
                    (
                        "log",
                        "SUCCESS",
                        f"{job['folder_name']} 완료 (threshold={job['threshold_cm']:.1f}cm, landing_offset={job['landing_offset']}f, tag={job['offset_tag']})",
                    )
                )
            except Exception as e:
                fail += 1
                err = str(e).strip() or e.__class__.__name__
                self.result_queue.put(("job", job["job_id"], "실패", err))
                self.result_queue.put(("log", "ERROR", f"{job['folder_name']}({job['offset_tag']}) 실패: {err}"))
                self.result_queue.put(("log", "INFO", traceback.format_exc().strip()))
            self.result_queue.put(("progress", i, total, cur))

        for org in sorted(orgs):
            try:
                excel_mgr.sort_excel_data(org)
            except Exception as e:
                self.result_queue.put(("log", "INFO", f"[EXCEL][WARN] {org} 정렬 실패: {e}"))

        if history_targets:
            try:
                from history_postprocessor import append_history_pages

                for ppt_path in sorted(history_targets.keys()):
                    payload, vars_, charts_dir = history_targets[ppt_path]
                    try:
                        append_history_pages(
                            ppt_path,
                            {"student_info": payload, "variables": vars_},
                            charts_dir,
                            options={
                                "history_compare_count": 3,
                                "mini_charts_per_slide": 4,
                                "exclude_same_date_history": True,
                            },
                        )
                        history_ok += 1
                        self.result_queue.put(("log", "INFO", f"[HISTORY] updated: {os.path.basename(ppt_path)}"))
                    except Exception as e:
                        self.result_queue.put(("log", "INFO", f"[HISTORY][WARN] {os.path.basename(ppt_path)} 실패: {e}"))
            except Exception as e:
                self.result_queue.put(("log", "INFO", f"[HISTORY][WARN] 모듈 로드 실패: {e}"))

        self.result_queue.put(("done", {"total": total, "success": ok, "fail": fail, "excel_ok": excel_ok, "history_ok": history_ok}))

    def check_queue(self):
        try:
            while True:
                e = self.result_queue.get_nowait()
                t = e[0]
                if t == "log":
                    _, lv, msg = e
                    self.update_log(msg, lv)
                elif t == "job":
                    _, jid, st, msg = e
                    self._update_queue_row(jid, st, msg)
                elif t == "progress":
                    _, done, total, cur = e
                    pct = (done / total * 100.0) if total else 0.0
                    self.progress.configure(maximum=max(1, total), value=done)
                    self.progress_text.set(f"진행률: {done}/{total} ({pct:.1f}%)")
                    self.current_job_text.set(f"현재 작업: {cur}")
                elif t == "done":
                    _, s = e
                    self._set_processing(False)
                    self.summary_text.set(f"총 {s['total']}개 | 성공 {s['success']} | 실패 {s['fail']}")
                    self.update_log(
                        f"처리 완료: total={s['total']}, success={s['success']}, fail={s['fail']}, excel={s['excel_ok']}, history={s['history_ok']}",
                        "INFO",
                    )
                    return
        except Empty:
            pass
        if self.processing:
            self.root.after(100, self.check_queue)

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    configure_console_utf8()
    app = JumpAnalysisGUI()
    app.run()
