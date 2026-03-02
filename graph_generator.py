# -*- coding: utf-8 -*-
"""
Graph generation module for standing long jump analysis.
"""

import os
import warnings
from functools import lru_cache

import matplotlib.font_manager as fm
import matplotlib.pyplot as plt
import numpy as np

warnings.filterwarnings("ignore")


COLORS = {
    "primary": "#2E86DE",
    "secondary": "#10AC84",
    "accent": "#EE5A6F",
    "warning": "#F79F1F",
    "grid": "#E8E8E8",
    "text": "#2C3E50",
}

PHASE_COLORS = {
    "countermovement": "#4A90E2",
    "propulsion": "#50C878",
    "flight": "#FFD700",
}


@lru_cache(maxsize=1)
def _select_korean_font_name():
    """Detect the best available Korean font once per process."""
    font_candidates = ["Noto Sans KR", "Noto Sans CJK KR", "Malgun Gothic", "Dotum"]
    system_fonts = {f.name for f in fm.fontManager.ttflist}

    for cand in font_candidates:
        if cand in system_fonts:
            return cand
    return "Malgun Gothic"


def setup_korean_font():
    """Configure a Korean-capable font with reasonable defaults."""
    plt.rcParams["font.family"] = _select_korean_font_name()
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["font.weight"] = "bold"
    plt.rcParams["axes.labelweight"] = "bold"
    plt.rcParams["font.size"] = 16
    plt.rcParams["axes.labelsize"] = 18
    plt.rcParams["xtick.labelsize"] = 16
    plt.rcParams["ytick.labelsize"] = 16
    plt.rcParams["legend.fontsize"] = 14


def _save_fig(output_path):
    out_dir = os.path.dirname(output_path)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    plt.tight_layout()
    plt.savefig(output_path, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close()
    return output_path


def _pct_to_idx(pct, n):
    if n <= 0:
        return 0
    idx = int(round(float(pct) / 100.0 * (n - 1)))
    return max(0, min(n - 1, idx))


def add_event_markers(ax, x, data, events_pct, show_takeoff=True, show_landing=True):
    """Add takeoff/landing point markers."""
    n = len(data)
    if n == 0:
        return

    if show_takeoff and "takeoff_pct" in events_pct:
        takeoff_idx = _pct_to_idx(events_pct["takeoff_pct"], n)
        ax.plot(
            x[takeoff_idx],
            data[takeoff_idx],
            "o",
            color="red",
            markersize=8,
            label="\uc774\ub959",
            zorder=10,
        )

    if show_landing and "landing_pct" in events_pct:
        landing_idx = _pct_to_idx(events_pct["landing_pct"], n)
        ax.plot(
            x[landing_idx],
            data[landing_idx],
            "o",
            color="black",
            markersize=8,
            label="\ucc29\uc9c0",
            zorder=10,
        )


def add_phase_shading(ax, events_pct, phase="countermovement"):
    """Add shaded region for a phase."""
    if phase == "countermovement":
        start = events_pct.get("countermovement_start_pct", 0)
        end = events_pct.get("lowest_point_pct", 40)
        ax.axvspan(
            start,
            end,
            alpha=0.15,
            color=PHASE_COLORS["countermovement"],
            label="\ubc18\ub3d9 \uad6c\uac04",
            zorder=0,
        )
    elif phase == "propulsion":
        start = events_pct.get("lowest_point_pct", 40)
        end = events_pct.get("takeoff_pct", 50)
        ax.axvspan(
            start,
            end,
            alpha=0.15,
            color=PHASE_COLORS["propulsion"],
            label="\ucd94\uc9c4 \uad6c\uac04",
            zorder=0,
        )
    elif phase == "flight":
        start = events_pct.get("takeoff_pct", 50)
        end = events_pct.get("landing_pct", 80)
        ax.axvspan(
            start,
            end,
            alpha=0.12,
            color=PHASE_COLORS["flight"],
            label="\ube44\ud589 \uad6c\uac04",
            zorder=0,
        )


def create_com_descent_graph(time_normalized, hip_y_normalized, events_pct, output_path):
    """Create COM descent graph."""
    setup_korean_font()

    fig, ax = plt.subplots(figsize=(10, 6), facecolor="white")
    x = np.linspace(0, 100, len(hip_y_normalized))

    add_phase_shading(ax, events_pct, "countermovement")
    ax.plot(x, hip_y_normalized, linewidth=2.5, color=COLORS["primary"], label="\uce21\uc815\uac12")

    n = len(hip_y_normalized)
    if n > 0:
        cm_start_idx = _pct_to_idx(events_pct.get("countermovement_start_pct", 0), n)
        lowest_idx = _pct_to_idx(events_pct.get("lowest_point_pct", 40), n)
        descent_cm = (hip_y_normalized[cm_start_idx] - hip_y_normalized[lowest_idx]) * 100.0
        ax.plot([], [], " ", label=f"\ud558\uac15\ub7c9: {descent_cm:.1f} cm")

    add_event_markers(ax, x, hip_y_normalized, events_pct)

    ax.set_xlabel("\uc810\ud504 \uc9c4\ud589\ub960(%)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.set_ylabel("COM \ub192\uc774 (m)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.legend(loc="best", framealpha=0.9, fontsize=14)
    ax.grid(True, linestyle="--", alpha=0.3, color=COLORS["grid"])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    return _save_fig(output_path)


def create_com_velocity_graph(time_normalized, velocity_normalized, events_pct, output_path):
    """Create COM descent velocity graph."""
    setup_korean_font()

    fig, ax = plt.subplots(figsize=(10, 6), facecolor="white")
    x = np.linspace(0, 100, len(velocity_normalized))

    add_phase_shading(ax, events_pct, "countermovement")
    ax.plot(x, velocity_normalized, linewidth=2.5, color=COLORS["primary"], label="\uce21\uc815\uac12")
    add_event_markers(ax, x, velocity_normalized, events_pct, show_landing=False)

    n = len(velocity_normalized)
    if n > 0:
        cm_start_idx = _pct_to_idx(events_pct.get("countermovement_start_pct", 0), n)
        lowest_idx = _pct_to_idx(events_pct.get("lowest_point_pct", 40), n)
        if lowest_idx < cm_start_idx:
            cm_start_idx, lowest_idx = lowest_idx, cm_start_idx

        cm_segment = velocity_normalized[cm_start_idx : lowest_idx + 1]
        if len(cm_segment) > 0:
            local_min_rel = int(np.argmin(cm_segment))
            local_min_idx = cm_start_idx + local_min_rel
            local_min_val = float(velocity_normalized[local_min_idx])
            ax.plot(
                x[local_min_idx],
                local_min_val,
                "o",
                color=COLORS["accent"],
                markersize=8,
                zorder=10,
                label=f"\ucd5c\ub300 \ud558\uac15 \uc18d\ub3c4: {abs(local_min_val):.2f} m/s",
            )
            ax.axvline(x=x[local_min_idx], color=COLORS["accent"], linestyle=":", alpha=0.55)

    ax.set_xlabel("\uc810\ud504 \uc9c4\ud589\ub960(%)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.set_ylabel("\uc18d\ub3c4 (m/s)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.legend(loc="upper left", framealpha=0.9, fontsize=14)
    ax.grid(True, linestyle="--", alpha=0.3, color=COLORS["grid"])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    return _save_fig(output_path)


def create_arm_backswing_angle_single(angle_normalized, events_pct, backswing_pct, output_path):
    """Create arm backswing angle graph."""
    setup_korean_font()

    fig, ax = plt.subplots(figsize=(10, 6), facecolor="white")
    x = np.linspace(0, 100, len(angle_normalized))

    add_phase_shading(ax, events_pct, "countermovement")
    ax.plot(x, angle_normalized, linewidth=2.5, color=COLORS["primary"], label="\uce21\uc815\uac12")

    n = len(angle_normalized)
    if n > 0 and not np.all(np.isnan(angle_normalized)):
        cm_start_idx = _pct_to_idx(events_pct.get("countermovement_start_pct", 0), n)
        takeoff_idx = _pct_to_idx(events_pct.get("takeoff_pct", 80), n)
        if takeoff_idx > cm_start_idx:
            range_data = angle_normalized[cm_start_idx : takeoff_idx + 1]
            target_idx = cm_start_idx + int(np.argmin(range_data))
        else:
            target_idx = cm_start_idx

        target_val = float(angle_normalized[target_idx])
        ax.plot(
            x[target_idx],
            target_val,
            "o",
            color="red",
            markersize=8,
            zorder=10,
            label=f"\ucd5c\ub300 \ubc31\uc2a4\uc719 \uac01\ub3c4: {target_val:.1f}\u00b0",
        )
        ax.axvline(x=x[target_idx], color="red", linestyle="--", alpha=0.7)

        takeoff_idx = _pct_to_idx(events_pct.get("takeoff_pct", 100), n)
        takeoff_val = float(angle_normalized[takeoff_idx])
        ax.plot(
            x[takeoff_idx],
            takeoff_val,
            "s",
            color="blue",
            markersize=8,
            zorder=10,
            label="\uc774\ub959",
        )
        ax.axvline(x=events_pct.get("takeoff_pct", 100), color="blue", linestyle=":", alpha=0.7)

    ax.set_xlabel("\uc810\ud504 \uc9c4\ud589\ub960(%)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.set_ylabel("\uad00\uc808 \uac01\ub3c4 (\u00b0)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.legend(loc="best", framealpha=0.9, fontsize=14)
    ax.grid(True, linestyle="--", alpha=0.3, color=COLORS["grid"])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    return _save_fig(output_path)


def create_arm_backswing_vel_single(velocity_normalized, events_pct, backswing_pct, output_path):
    """Create arm backswing velocity graph."""
    setup_korean_font()

    fig, ax = plt.subplots(figsize=(10, 6), facecolor="white")
    x = np.linspace(0, 100, len(velocity_normalized))

    add_phase_shading(ax, events_pct, "countermovement")
    ax.plot(x, velocity_normalized, linewidth=2.5, color=COLORS["primary"], label="\uce21\uc815\uac12")

    n = len(velocity_normalized)
    if n > 0 and not np.all(np.isnan(velocity_normalized)):
        cm_start_idx = _pct_to_idx(events_pct.get("countermovement_start_pct", 0), n)
        lowest_idx = _pct_to_idx(events_pct.get("lowest_point_pct", 40), n)

        if lowest_idx > cm_start_idx:
            range_data = velocity_normalized[cm_start_idx : lowest_idx + 1]
            target_idx = cm_start_idx + int(np.argmin(range_data))
        else:
            target_idx = cm_start_idx

        target_val = float(velocity_normalized[target_idx])
        ax.plot(
            x[target_idx],
            target_val,
            "o",
            color="red",
            markersize=8,
            zorder=10,
            label=f"\ucd5c\ub300 \ubc31\uc2a4\uc719 \uc18d\ub3c4: {abs(target_val):.1f}\u00b0/s",
        )
        ax.axvline(x=x[target_idx], color="red", linestyle="--", alpha=0.7)

        takeoff_idx = _pct_to_idx(events_pct.get("takeoff_pct", 100), n)
        takeoff_val = float(velocity_normalized[takeoff_idx])
        ax.plot(
            x[takeoff_idx],
            takeoff_val,
            "s",
            color="blue",
            markersize=8,
            zorder=10,
            label="\uc774\ub959",
        )
        ax.axvline(x=events_pct.get("takeoff_pct", 100), color="blue", linestyle=":", alpha=0.7)

    ax.set_xlabel("\uc810\ud504 \uc9c4\ud589\ub960(%)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.set_ylabel("\uac01\uc18d\ub3c4 (\u00b0/s)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.legend(loc="best", framealpha=0.9, fontsize=14)
    ax.grid(True, linestyle="--", alpha=0.3, color=COLORS["grid"])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    return _save_fig(output_path)


def create_lower_limb_angvel_graph(time_normalized, hip_angvel, knee_angvel, ankle_angvel, events_pct, output_path):
    """Create lower-limb angular velocity graphs (3 subplots)."""
    setup_korean_font()

    fig, (ax1, ax2, ax3) = plt.subplots(3, 1, figsize=(10, 10), sharex=True)
    x = np.linspace(0, 100, len(hip_angvel))

    start_idx = _pct_to_idx(events_pct.get("lowest_point_pct", 0), len(hip_angvel))
    end_idx = _pct_to_idx(events_pct.get("takeoff_pct", 100), len(hip_angvel))
    if end_idx < start_idx:
        start_idx, end_idx = end_idx, start_idx

    takeoff_pct = events_pct.get("takeoff_pct", 50)
    landing_pct = events_pct.get("landing_pct", 80)

    for ax, data, label, color in [
        (ax1, hip_angvel, "\uc5c9\ub369\uc774", COLORS["primary"]),
        (ax2, knee_angvel, "\ubb34\ub98e", COLORS["secondary"]),
        (ax3, ankle_angvel, "\ubc1c\ubaa9", COLORS["accent"]),
    ]:
        add_phase_shading(ax, events_pct, "propulsion")

        data_inverted = -np.array(data)
        prop_data = data_inverted[start_idx : end_idx + 1]
        if len(prop_data) > 0:
            max_vel = float(np.max(prop_data))
            max_idx_global = start_idx + int(np.argmax(prop_data))
        else:
            max_vel = 0.0
            max_idx_global = start_idx

        ax.plot(x, data_inverted, linewidth=2.5, color=color, label=f"{label} (\ucd5c\uace0: {max_vel:.1f}\u00b0/s)")
        ax.plot(x[max_idx_global], data_inverted[max_idx_global], "o", color=color, markersize=6, zorder=10, label="_nolegend_")

        ax.axvline(takeoff_pct, color="red", linestyle="-", linewidth=2.5, alpha=0.8, label="\uc774\ub959")
        ax.axvline(landing_pct, color="black", linestyle="-", linewidth=2.5, alpha=0.8, label="\ucc29\uc9c0")

        ax.set_ylabel("\ud68c\uc804 \uc18d\ub3c4 (\u00b0/s)", fontsize=12)
        ax.legend(loc="upper left", fontsize=11)
        ax.grid(True, linestyle="--", alpha=0.3, color=COLORS["grid"])
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

    ax3.set_xlabel("\uc810\ud504 \uc9c4\ud589\ub960(%)", fontsize=16, color=COLORS["text"], fontweight="bold")
    return _save_fig(output_path)


def create_max_angles_bar_graph(hip_angles, knee_angles, ankle_angles, events_pct, output_path):
    """Create lower-limb joint angle graphs (3 subplots)."""
    setup_korean_font()

    fig, (ax1, ax2, ax3) = plt.subplots(3, 1, figsize=(10, 10), sharex=True)
    x = np.linspace(0, 100, len(hip_angles))

    takeoff_pct = events_pct.get("takeoff_pct", 50)
    landing_pct = events_pct.get("landing_pct", 80)
    to_idx = _pct_to_idx(takeoff_pct, len(hip_angles))

    joints = [
        (ax1, hip_angles, "\uc5c9\ub369\uc774", COLORS["primary"], "hip"),
        (ax2, knee_angles, "\ubb34\ub98e", COLORS["secondary"], "knee"),
        (ax3, ankle_angles, "\ubc1c\ubaa9", COLORS["accent"], "ankle"),
    ]

    for ax, data, label, color, joint_type in joints:
        add_phase_shading(ax, events_pct, "propulsion")

        if joint_type == "ankle":
            data_internal = np.where(data < 0, 90 + np.abs(data), 90 - data)
        else:
            data_internal = 180 - np.abs(data)

        takeoff_angle = float(data_internal[to_idx])
        ax.plot(x, data_internal, linewidth=2.5, color=color, label=f"{label} (\uc774\ub959: {takeoff_angle:.1f}\u00b0)")

        ax.axvline(takeoff_pct, color="red", linestyle="-", linewidth=2.5, alpha=0.8, label="\uc774\ub959")
        ax.axvline(landing_pct, color="black", linestyle="-", linewidth=2.5, alpha=0.8, label="\ucc29\uc9c0")

        ax.set_ylabel("\uad00\uc808 \uac01\ub3c4 (\u00b0)", fontsize=12)
        ax.legend(loc="upper left", fontsize=11)
        ax.grid(True, linestyle="--", alpha=0.3, color=COLORS["grid"])
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

    ax3.set_xlabel("\uc810\ud504 \uc9c4\ud589\ub960(%)", fontsize=16, color=COLORS["text"], fontweight="bold")
    return _save_fig(output_path)


def create_arm_swing_speed_graph(time_normalized, velocity_normalized, accel_normalized, backswing_pct, forward_max_pct, events_pct, output_path):
    """Create arm swing speed graph."""
    setup_korean_font()

    fig, ax = plt.subplots(figsize=(10, 6), facecolor="white")
    x = np.linspace(0, 100, len(velocity_normalized))

    add_phase_shading(ax, events_pct, "propulsion")

    takeoff_pct = events_pct.get("takeoff_pct", 50)
    landing_pct = events_pct.get("landing_pct", 80)
    ax.axvline(takeoff_pct, color="red", linestyle="-", linewidth=2.5, alpha=0.8, label="\uc774\ub959")
    ax.axvline(landing_pct, color="black", linestyle="-", linewidth=2.5, alpha=0.8, label="\ucc29\uc9c0")

    start_idx = _pct_to_idx(events_pct.get("lowest_point_pct", 0), len(velocity_normalized))
    end_idx = _pct_to_idx(events_pct.get("takeoff_pct", 100), len(velocity_normalized))
    if end_idx < start_idx:
        start_idx, end_idx = end_idx, start_idx
    prop_data = velocity_normalized[start_idx : end_idx + 1]
    if len(prop_data) > 0:
        max_vel = float(np.max(prop_data))
        max_idx_global = start_idx + int(np.argmax(prop_data))
    else:
        max_vel = 0.0
        max_idx_global = start_idx

    ax.plot(x, velocity_normalized, linewidth=3, color=COLORS["primary"], label=f"\uc18d\ub3c4 (\ucd5c\uace0: {max_vel:.1f}\u00b0/s)")
    ax.plot(
        x[max_idx_global],
        velocity_normalized[max_idx_global],
        "o",
        color=COLORS["primary"],
        markersize=12,
        markeredgecolor="white",
        markeredgewidth=2,
        zorder=10,
        label="_nolegend_",
    )

    ax.set_xlabel("\uc810\ud504 \uc9c4\ud589\ub960(%)", fontsize=18, fontweight="bold")
    ax.set_ylabel("\uac01\uc18d\ub3c4 (\u00b0/s)", fontsize=18, fontweight="bold")
    ax.tick_params(axis="both", labelsize=14)
    ax.legend(loc="lower left", fontsize=14, framealpha=0.9)
    ax.grid(True, linestyle="--", alpha=0.3, color=COLORS["grid"])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    return _save_fig(output_path)


def create_amortization_time_graph(time_normalized, hip_y_normalized, events_pct, amortization_time, output_path):
    """Create amortization-time graph."""
    setup_korean_font()

    fig, ax = plt.subplots(figsize=(10, 6), facecolor="white")
    x = np.linspace(0, 100, len(hip_y_normalized))

    lowest_pct = events_pct.get("lowest_point_pct", 40)
    takeoff_pct = events_pct.get("takeoff_pct", 50)

    ax.axvspan(lowest_pct, takeoff_pct, alpha=0.5, color="yellow", label="\ucd94\uc9c4 \uad6c\uac04", zorder=1)
    ax.plot(x, hip_y_normalized, linewidth=2.5, color=COLORS["primary"], label="\ubb34\uac8c\uc911\uc2ec \ub192\uc774", zorder=2)

    ax.axvline(lowest_pct, color="red", linewidth=2, linestyle="--", label="\ucd5c\uc800\uc810", alpha=0.9)
    ax.axvline(takeoff_pct, color="black", linewidth=2, linestyle="--", label="\uc774\ub959", alpha=0.9)

    mid_x = (lowest_pct + takeoff_pct) / 2.0
    mid_y = float(np.mean(hip_y_normalized)) if len(hip_y_normalized) else 0.0
    ax.annotate(
        f"{amortization_time:.2f}\ucd08",
        xy=(mid_x, mid_y),
        fontsize=20,
        fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.5", facecolor="yellow", edgecolor="orange", linewidth=2, alpha=0.8),
        ha="center",
        va="center",
        zorder=3,
    )

    ax.set_xlabel("\uc810\ud504 \uc9c4\ud589\ub960(%)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.set_ylabel("\ubb34\uac8c\uc911\uc2ec \ub192\uc774 (m)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.set_title("\ub3c4\uc57d \uc804\ud658 \uc2dc\uac04 (\ucd5c\uc800\uc810 \u2192 \uc774\ub959)", fontsize=18, fontweight="bold", pad=20)
    ax.legend(loc="best", framealpha=0.9, fontsize=14)
    ax.grid(True, linestyle="--", alpha=0.3, color=COLORS["grid"])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    return _save_fig(output_path)


def create_takeoff_vector_graph(horizontal_vel, vertical_vel, takeoff_angle, output_path):
    """Create takeoff velocity/angle vector graph."""
    setup_korean_font()

    fig, ax = plt.subplots(figsize=(10, 5.4), facecolor="white")

    ax.quiver(
        0,
        0,
        horizontal_vel,
        vertical_vel,
        angles="xy",
        scale_units="xy",
        scale=1,
        color=COLORS["accent"],
        width=0.012,
        headwidth=4,
        headlength=5,
        zorder=5,
    )

    ax.plot([0, horizontal_vel], [vertical_vel, vertical_vel], "k--", linewidth=1, alpha=0.3)
    ax.plot([horizontal_vel, horizontal_vel], [0, vertical_vel], "k--", linewidth=1, alpha=0.3)

    info_text = (
        f"\uc218\uc9c1 \uc18d\ub3c4: {vertical_vel:.2f} m/s\n"
        f"\uc218\ud3c9 \uc18d\ub3c4: {horizontal_vel:.2f} m/s\n"
        f"\uc774\ub959 \uac01\ub3c4: {takeoff_angle:.1f}\u00b0"
    )

    max_val = max(abs(horizontal_vel), abs(vertical_vel)) * 1.2
    if max_val == 0:
        max_val = 1

    ax.set_xlim(0, max_val)
    ax.set_ylim(0, max_val)
    ax.set_aspect("equal")
    ax.text(
        max_val * 0.5,
        max_val * 0.95,
        info_text,
        ha="center",
        va="top",
        fontsize=18,
        fontweight="bold",
        color=COLORS["text"],
        bbox=dict(boxstyle="round,pad=0.7", facecolor="white", edgecolor=COLORS["accent"], linewidth=2, alpha=0.95),
    )

    ax.set_xlabel("\uc218\ud3c9 \uc18d\ub3c4 (m/s)", fontsize=16, fontweight="bold")
    ax.set_ylabel("\uc218\uc9c1 \uc18d\ub3c4 (m/s)", fontsize=16, fontweight="bold")
    ax.grid(True, linestyle="--", alpha=0.3)
    ax.axvline(0, color="black", linewidth=1)
    ax.axhline(0, color="black", linewidth=1)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    return _save_fig(output_path)


def create_hip_angvel_single(hip_angvel, events_pct, output_path):
    """Create hip angular-velocity graph for flight phase."""
    setup_korean_font()

    fig, ax = plt.subplots(figsize=(10, 6), facecolor="white")
    x = np.linspace(0, 100, len(hip_angvel))

    add_phase_shading(ax, events_pct, "flight")
    ax.plot(x, hip_angvel, linewidth=2.5, color=COLORS["primary"], label="\uce21\uc815\uac12")
    add_event_markers(ax, x, hip_angvel, events_pct)

    n = len(hip_angvel)
    if n > 0:
        takeoff_idx = _pct_to_idx(events_pct.get("takeoff_pct", 50), n)
        landing_idx = _pct_to_idx(events_pct.get("landing_pct", 80), n)
        if landing_idx < takeoff_idx:
            takeoff_idx, landing_idx = landing_idx, takeoff_idx

        flight_segment = np.asarray(hip_angvel[takeoff_idx : landing_idx + 1])
        if len(flight_segment) > 0:
            peak_rel = int(np.argmax(np.abs(flight_segment)))
            peak_idx = takeoff_idx + peak_rel
            peak_val_signed = float(hip_angvel[peak_idx])
            peak_val_abs = abs(peak_val_signed)
            ax.plot(
                x[peak_idx],
                peak_val_signed,
                "o",
                color=COLORS["warning"],
                markersize=8,
                zorder=10,
                label=f"\ube44\ud589\uad6c\uac04 \ucd5c\ub300 \uc5c9\ub369\uc774 \uac01\uc18d\ub3c4: {peak_val_abs:.1f}\u00b0/s",
            )
            ax.axvline(x=x[peak_idx], color=COLORS["warning"], linestyle="--", linewidth=2, alpha=0.8)

    ax.set_xlabel("\uc810\ud504 \uc9c4\ud589\ub960(%)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.set_ylabel("\uac01\uc18d\ub3c4 (\u00b0/s)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.legend(loc="upper left", framealpha=0.9, fontsize=14)
    ax.grid(True, linestyle="--", alpha=0.3, color=COLORS["grid"])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    return _save_fig(output_path)


def create_hip_knee_angle_single(hip_angle, knee_angle, events_pct, output_path):
    """Create hip/knee angle graph for flight phase."""
    setup_korean_font()

    fig, ax = plt.subplots(figsize=(10, 6), facecolor="white")
    x = np.linspace(0, 100, len(hip_angle))

    add_phase_shading(ax, events_pct, "flight")
    ax.plot(x, hip_angle, linewidth=2.5, color=COLORS["primary"], label="\uc5c9\ub369\uc774")
    ax.plot(x, knee_angle, linewidth=2.5, color=COLORS["secondary"], label="\ubb34\ub98e")

    n = len(hip_angle)
    if n > 0:
        takeoff_idx = _pct_to_idx(events_pct.get("takeoff_pct", 50), n)
        landing_idx = _pct_to_idx(events_pct.get("landing_pct", 80), n)
        if landing_idx < takeoff_idx:
            takeoff_idx, landing_idx = landing_idx, takeoff_idx

        # Keep takeoff/landing markers on chart but hide them from legend.
        ax.plot(
            x[takeoff_idx],
            hip_angle[takeoff_idx],
            "o",
            color="red",
            markersize=8,
            zorder=10,
            label="_nolegend_",
        )
        ax.plot(
            x[landing_idx],
            hip_angle[landing_idx],
            "o",
            color="black",
            markersize=8,
            zorder=10,
            label="_nolegend_",
        )

        hip_takeoff = float(hip_angle[takeoff_idx])
        flight_hip = np.asarray(hip_angle[takeoff_idx : landing_idx + 1])
        if len(flight_hip) > 0:
            hip_max_rel = int(np.argmax(flight_hip))
            hip_max_idx = takeoff_idx + hip_max_rel
            hip_max_val = float(hip_angle[hip_max_idx])
            hip_min_rel = int(np.argmin(flight_hip))
            hip_min_idx = takeoff_idx + hip_min_rel
            hip_min_val = float(hip_angle[hip_min_idx])
            ax.plot(x[takeoff_idx], hip_takeoff, "s", color="red", markersize=7, zorder=10, label="_nolegend_")
            ax.plot(
                x[hip_max_idx],
                hip_max_val,
                "^",
                color=COLORS["accent"],
                markersize=7,
                zorder=10,
                label=f"비행 Hip 최고각(변환): {hip_max_val:.1f}°",
            )
            ax.plot(
                x[hip_min_idx],
                hip_min_val,
                "o",
                color=COLORS["warning"],
                markersize=7,
                zorder=10,
                label=f"비행 Hip 최저각(변환): {hip_min_val:.1f}°",
            )

    ax.set_xlabel("\uc810\ud504 \uc9c4\ud589\ub960(%)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.set_ylabel("\uac01\ub3c4 (\u00b0)", fontsize=16, color=COLORS["text"], fontweight="bold")
    ax.legend(loc="lower left", framealpha=0.9, fontsize=12)
    ax.grid(True, linestyle="--", alpha=0.3, color=COLORS["grid"])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    return _save_fig(output_path)


def create_landing_offset_bar(ankle_offset_cm, output_path):
    """Create landing offset bar-like visual."""
    setup_korean_font()

    fig, ax = plt.subplots(figsize=(10, 4), facecolor="white")
    max_range = max(50, ankle_offset_cm * 1.2)

    ax.axvline(x=0, color="#2C3E50", linewidth=5, zorder=5)
    ax.text(-2, 1.2, "\ubb34\uac8c\uc911\uc2ec\n(\uc5c9\ub369\uc774)", ha="right", va="bottom", fontsize=16, fontweight="bold", color="#2C3E50")

    ax.arrow(
        0,
        0,
        ankle_offset_cm,
        0,
        width=0.1,
        head_width=0.3,
        head_length=2,
        fc=COLORS["primary"],
        ec=COLORS["primary"],
        length_includes_head=True,
        zorder=4,
    )

    ax.axhline(y=0, color="black", linewidth=1, alpha=0.3, zorder=1)
    ax.text(
        ankle_offset_cm / 2.0,
        -0.5,
        f"{ankle_offset_cm:.1f} cm",
        ha="center",
        va="top",
        fontsize=22,
        fontweight="bold",
        color=COLORS["primary"],
    )

    ax.plot(ankle_offset_cm, 0, "o", color=COLORS["primary"], markersize=15, zorder=6)
    ax.text(ankle_offset_cm, 0.5, "\ubc1c \uc704\uce58", ha="center", va="bottom", fontsize=14, fontweight="bold")

    ax.set_xlim(-15, max_range)
    ax.set_ylim(-1.5, 2.8)
    ax.set_xlabel("\uc55e\uc73c\ub85c \uc774\ub3d9\ud55c \uac70\ub9ac (cm)", fontsize=14, fontweight="bold", labelpad=15)
    ax.set_yticks([])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)

    return _save_fig(output_path)


if __name__ == "__main__":
    print("Graph generation module loaded successfully!")
