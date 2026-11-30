"""
MUM 2026 Student Volunteer Schedule Generator & Excel Workbook Builder.

Generates:
1. data/schedule.json  (lane-level JSON: every Tuesday DC/Workshop room is its own drag target)
2. MUM2026_SV_Schedule.xlsx (one row per task-lane in Schedule tab for Google Sheets sync)

By default generates the empty self-signup board (99 seats = 9 badges x 11 SVs).
Pass --prefill to auto-assign all 99 seats cleanly.
"""

from __future__ import annotations

import argparse
import json
import math
import random
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
BADGES_PER_VOLUNTEER = 9

VOLUNTEERS: List[str] = [
    "Safya Devautour",
    "Shrawanti Anabattula",
    "Qianyan Zhao",
    "Lisa Reichl",
    "Sofia Glorioso",
    "Alice Benedetti",
    "Luca Hilbrich",
    "James Ross",
    "Juan Olaya",
    "Anya Emmons",
]

DEFAULT_NOTES: List[str] = [
    "Session SVs will be handed a device to take pictures of each presentation.",
    "No microphone handing during sessions. All Authors will be put on the front at the end where people will be able to ask questions to all of them.",
    "Quick Response SVs stay on-site and reachable during their shift for backup, wayfinding, or urgent requests.",
]


@dataclass
class Lane:
    id: str
    label: str
    color: str  # reg | room | qr
    req: int
    assigned: List[str] = field(default_factory=list)


@dataclass
class Slot:
    id: str
    date: str
    day_label: str
    start: str
    end: str
    duration: float
    title: str
    room: str
    category: str  # peak | regular | poster_demo | break | lunch | social
    lanes: List[Lane] = field(default_factory=list)
    details: List[Dict[str, str]] = field(default_factory=list)
    notes: str = ""

    @property
    def total_req(self) -> int:
        return sum(ln.req for ln in self.lanes)


def build_slots() -> List[Slot]:
    """Official MUM 2026 Program with individual room dropzones on Tuesday Dec 1."""
    return [
        # Tuesday, Dec 1 — 08:00-09:00 Early Registration + parallel DC/Workshop rooms
        Slot(
            "tue-0", "2026-12-01", "Tue Dec 1", "08:00", "09:00", 1.0,
            "Early Registration", "ARC Foyer", "regular",
            lanes=[Lane("reg", "Registration", "reg", 2)],
        ),
        Slot(
            "tue-1", "2026-12-01", "Tue Dec 1", "09:00", "10:30", 1.5,
            "Doctoral Consortium & Workshops", "ARC 224 · ARC 237A/B/C", "peak",
            lanes=[
                Lane("reg", "Registration", "reg", 2),
                Lane("arc224", "ARC 224 · DC", "room", 1),
                Lane("arc237a", "ARC 237A · Creatures x Cyberspace", "room", 1),
                Lane("arc237b", "ARC 237B · PrEthics 2026", "room", 1),
                Lane("arc237c", "ARC 237C · WMT 2026", "room", 1),
                Lane("qr", "Quick Response", "qr", 1),
            ],
            details=[
                {"track": "Doctoral Consortium", "room": "ARC 224", "title": "Smart Homes and the Social Life of Everyday Domesticity (Konstantina Marra)"},
                {"track": "Workshop", "room": "ARC 237A", "title": "Creatures x Cyberspace"},
                {"track": "Workshop", "room": "ARC 237B", "title": "PrEthics 2026: Privacy and Ethics in Eye Tracking"},
                {"track": "Workshop", "room": "ARC 237C", "title": "WMT 2026: When Materials Think"},
            ],
        ),
        Slot(
            "tue-2", "2026-12-01", "Tue Dec 1", "10:30", "11:00", 0.5,
            "Coffee break", "ARC Foyer", "break",
            lanes=[
                Lane("reg", "Registration", "reg", 1),
                Lane("qr", "Coffee Break Help", "qr", 1),
            ],
        ),
        Slot(
            "tue-3", "2026-12-01", "Tue Dec 1", "11:00", "12:30", 1.5,
            "Doctoral Consortium & Workshops", "ARC 224 · ARC 237A/B/C", "regular",
            lanes=[
                Lane("reg", "Registration", "reg", 1),
                Lane("arc224", "ARC 224 · DC", "room", 1),
                Lane("arc237a", "ARC 237A · Creatures x Cyberspace", "room", 1),
                Lane("arc237b", "ARC 237B · PrEthics 2026", "room", 1),
                Lane("arc237c", "ARC 237C · WMT 2026", "room", 1),
                Lane("qr", "Quick Response", "qr", 1),
            ],
            details=[
                {"track": "Doctoral Consortium", "room": "ARC 224", "title": "Design of VR Symptomatic Support for Anxiety Disorders (Takuto Arizumi)"},
                {"track": "Workshop", "room": "ARC 237A", "title": "Creatures x Cyberspace"},
                {"track": "Workshop", "room": "ARC 237B", "title": "PrEthics 2026: Privacy and Ethics in Eye Tracking"},
                {"track": "Workshop", "room": "ARC 237C", "title": "WMT 2026: When Materials Think"},
            ],
        ),
        Slot("tue-4", "2026-12-01", "Tue Dec 1", "12:30", "14:00", 1.5, "Lunch", "—", "lunch"),
        Slot(
            "tue-5", "2026-12-01", "Tue Dec 1", "14:00", "15:30", 1.5,
            "Doctoral Consortium & Workshops", "ARC 224 · ARC 237A/B/C", "regular",
            lanes=[
                Lane("reg", "Registration", "reg", 1),
                Lane("arc224", "ARC 224 · DC", "room", 1),
                Lane("arc237a", "ARC 237A · Creatures x Cyberspace", "room", 1),
                Lane("arc237b", "ARC 237B · PrEthics 2026", "room", 1),
                Lane("arc237c", "ARC 237C · ADAPT", "room", 1),
                Lane("qr", "Quick Response", "qr", 1),
            ],
            details=[
                {"track": "Doctoral Consortium", "room": "ARC 224", "title": "Designing for Self-Compassion Through Explicit Reflection: Towards a Theory for Personal Informatics (Meagan B. Loerakker)"},
                {"track": "Workshop", "room": "ARC 237A", "title": "Creatures x Cyberspace"},
                {"track": "Workshop", "room": "ARC 237B", "title": "PrEthics 2026: Privacy and Ethics in Eye Tracking"},
                {"track": "Workshop", "room": "ARC 237C", "title": "ADAPT: Adaptive Developer–AI Programming Tools"},
            ],
        ),
        Slot(
            "tue-6", "2026-12-01", "Tue Dec 1", "15:30", "16:00", 0.5,
            "Coffee break", "ARC Foyer", "break",
            lanes=[
                Lane("reg", "Registration", "reg", 1),
                Lane("qr", "Coffee Break Help", "qr", 1),
            ],
        ),
        Slot(
            "tue-7", "2026-12-01", "Tue Dec 1", "16:00", "17:30", 1.5,
            "Workshops", "ARC 237A / 237B / 237C", "regular",
            lanes=[
                Lane("reg", "Registration", "reg", 1),
                Lane("arc237a", "ARC 237A · Creatures x Cyberspace", "room", 1),
                Lane("arc237b", "ARC 237B · PrEthics 2026", "room", 1),
                Lane("arc237c", "ARC 237C · ADAPT", "room", 1),
                Lane("qr", "Quick Response", "qr", 1),
            ],
            details=[
                {"track": "Workshop", "room": "ARC 237A", "title": "Creatures x Cyberspace"},
                {"track": "Workshop", "room": "ARC 237B", "title": "PrEthics 2026: Privacy and Ethics in Eye Tracking"},
                {"track": "Workshop", "room": "ARC 237C", "title": "ADAPT: Adaptive Developer–AI Programming Tools"},
            ],
        ),
        Slot("tue-8", "2026-12-01", "Tue Dec 1", "19:30", "22:30", 3.0, "Welcome reception in Glasgow City Chambers", "Glasgow City Chambers", "social"),

        # Wednesday, Dec 2 (Single combined hall ARC 237ABC)
        Slot(
            "wed-0", "2026-12-02", "Wed Dec 2", "08:00", "09:00", 1.0,
            "Early Registration", "ARC Foyer", "regular",
            lanes=[Lane("reg", "Registration", "reg", 2)],
        ),
        Slot(
            "wed-1", "2026-12-02", "Wed Dec 2", "09:00", "10:30", 1.5,
            "Opening & Keynote 1", "ARC 237ABC", "peak",
            lanes=[
                Lane("reg", "Registration", "reg", 2),
                Lane("room", "Keynote Hall Support", "room", 3),
                Lane("qr", "Quick Response", "qr", 1),
            ],
        ),
        Slot(
            "wed-2", "2026-12-02", "Wed Dec 2", "10:30", "11:00", 0.5,
            "Coffee break", "ARC Foyer", "break",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("qr", "Coffee Break Help", "qr", 1)],
        ),
        Slot(
            "wed-3", "2026-12-02", "Wed Dec 2", "11:00", "12:30", 1.5,
            "Full Paper Session 1: Sports and Gaming", "ARC 237ABC", "regular",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("room", "Session & Photo Support", "room", 2), Lane("qr", "Quick Response", "qr", 1)],
        ),
        Slot("wed-4", "2026-12-02", "Wed Dec 2", "12:30", "14:00", 1.5, "Lunch", "—", "lunch"),
        Slot(
            "wed-5", "2026-12-02", "Wed Dec 2", "14:00", "15:30", 1.5,
            "Full Paper Session 2: Haptics and Multimodal Experiences", "ARC 237ABC", "regular",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("room", "Session & Photo Support", "room", 2), Lane("qr", "Quick Response", "qr", 1)],
        ),
        Slot(
            "wed-6", "2026-12-02", "Wed Dec 2", "15:30", "16:00", 0.5,
            "Coffee break", "ARC Foyer", "break",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("qr", "Coffee Break Help", "qr", 1)],
        ),
        Slot(
            "wed-6b", "2026-12-02", "Wed Dec 2", "15:30", "16:30", 1.0,
            "Mentorship Programme", "ARC 237ABC", "regular",
            lanes=[Lane("mentorship", "Mentorship Support", "room", 1)],
        ),
        Slot(
            "wed-7", "2026-12-02", "Wed Dec 2", "16:00", "18:00", 2.0,
            "Demos / Posters / Short Papers", "ARC 237ABC (Posters) · XR Lab (Demos)", "poster_demo",
            lanes=[
                Lane("reg", "Registration", "reg", 1),
                Lane("poster", "ARC 237ABC · Poster Support", "room", 1),
                Lane("demo", "XR Lab · Demo Support", "room", 1),
                Lane("qr", "Quick Response", "qr", 1),
            ],
        ),

        # Thursday, Dec 3
        Slot(
            "thu-0", "2026-12-03", "Thu Dec 3", "08:00", "09:00", 1.0,
            "Early Registration", "ARC Foyer", "regular",
            lanes=[Lane("reg", "Registration", "reg", 2)],
        ),
        Slot(
            "thu-1", "2026-12-03", "Thu Dec 3", "09:00", "10:30", 1.5,
            "Full Paper Session 3: Voice Interactions and Sound", "ARC 237ABC", "regular",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("room", "Session & Photo Support", "room", 2), Lane("qr", "Quick Response", "qr", 1)],
        ),
        Slot(
            "thu-2", "2026-12-03", "Thu Dec 3", "10:30", "11:00", 0.5,
            "Coffee break", "ARC Foyer", "break",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("qr", "Coffee Break Help", "qr", 1)],
        ),
        Slot(
            "thu-3", "2026-12-03", "Thu Dec 3", "11:00", "12:30", 1.5,
            "Demos / Posters / Short Papers", "ARC 237ABC (Posters) · XR Lab (Demos)", "poster_demo",
            lanes=[
                Lane("reg", "Registration", "reg", 1),
                Lane("poster", "ARC 237ABC · Poster Support", "room", 1),
                Lane("demo", "XR Lab · Demo Support", "room", 1),
                Lane("qr", "Quick Response", "qr", 1),
            ],
        ),
        Slot("thu-4", "2026-12-03", "Thu Dec 3", "12:30", "14:00", 1.5, "Lunch", "—", "lunch"),
        Slot(
            "thu-5", "2026-12-03", "Thu Dec 3", "14:00", "15:30", 1.5,
            "Full Paper Session 4: Emotions, Accessibility & Lived Experiences", "ARC 237ABC", "regular",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("room", "Session & Photo Support", "room", 2), Lane("qr", "Quick Response", "qr", 1)],
        ),
        Slot(
            "thu-6", "2026-12-03", "Thu Dec 3", "15:30", "16:00", 0.5,
            "Coffee break", "ARC Foyer", "break",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("qr", "Coffee Break Help", "qr", 1)],
        ),
        Slot(
            "thu-7", "2026-12-03", "Thu Dec 3", "16:00", "17:30", 1.5,
            "Full Paper Session 5: Mixed Reality Experiences", "ARC 237ABC", "regular",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("room", "Session & Photo Support", "room", 2), Lane("qr", "Quick Response", "qr", 1)],
        ),
        Slot("thu-8", "2026-12-03", "Thu Dec 3", "18:00", "22:30", 4.5, "Evening banquet at Òran Mór", "Òran Mór", "social"),

        # Friday, Dec 4
        Slot(
            "fri-0", "2026-12-04", "Fri Dec 4", "08:00", "09:00", 1.0,
            "Early Registration", "ARC Foyer", "regular",
            lanes=[Lane("reg", "Registration", "reg", 2)],
        ),
        Slot(
            "fri-1", "2026-12-04", "Fri Dec 4", "09:00", "10:30", 1.5,
            "Full Paper Session 6: Human-Centered Privacy and Security", "ARC 237ABC", "regular",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("room", "Session & Photo Support", "room", 2), Lane("qr", "Quick Response", "qr", 1)],
        ),
        Slot(
            "fri-2", "2026-12-04", "Fri Dec 4", "10:30", "11:00", 0.5,
            "Coffee break", "ARC Foyer", "break",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("qr", "Coffee Break Help", "qr", 1)],
        ),
        Slot(
            "fri-3", "2026-12-04", "Fri Dec 4", "11:00", "12:30", 1.5,
            "Full Paper Session 7: Mobile, Wearable and Public Interactions", "ARC 237ABC", "regular",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("room", "Session & Photo Support", "room", 2), Lane("qr", "Quick Response", "qr", 1)],
        ),
        Slot("fri-4", "2026-12-04", "Fri Dec 4", "12:30", "14:00", 1.5, "Lunch", "—", "lunch"),
        Slot(
            "fri-5", "2026-12-04", "Fri Dec 4", "14:00", "15:30", 1.5,
            "Full Paper Session 8: Interacting with AI", "ARC 237ABC", "regular",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("room", "Session & Photo Support", "room", 2), Lane("qr", "Quick Response", "qr", 1)],
        ),
        Slot(
            "fri-6", "2026-12-04", "Fri Dec 4", "15:30", "16:00", 0.5,
            "Coffee break", "ARC Foyer", "break",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("qr", "Coffee Break Help", "qr", 1)],
        ),
        Slot(
            "fri-7", "2026-12-04", "Fri Dec 4", "16:00", "17:30", 1.5,
            "Keynote 2, Closing & Town Hall", "ARC 237ABC", "peak",
            lanes=[Lane("reg", "Registration", "reg", 1), Lane("room", "Keynote & Closing Support", "room", 2), Lane("qr", "Quick Response", "qr", 1)],
        ),
    ]


def solve_schedule(slots: List[Slot], volunteers: List[str], seed: int = 2026) -> List[Slot]:
    """Optional fair-shift prefill solver (equal badge count per volunteer, balanced hours)."""
    rng = random.Random(seed)
    n_v = len(volunteers)
    active_slots = [s for s in slots if s.total_req > 0]
    counts = [0] * n_v
    hours = [0.0] * n_v
    leftover = []

    def to_min(hhmm: str) -> int:
        h, m = hhmm.split(":")
        return int(h) * 60 + int(m)

    def slots_overlap(a: Slot, b: Slot) -> bool:
        if a.date != b.date:
            return False
        if a.id == b.id:
            return True
        return to_min(a.start) < to_min(b.end) and to_min(b.start) < to_min(a.end)

    def slot_names(sl: Slot) -> set[str]:
        return {name for other in active_slots if slots_overlap(sl, other) for lane in other.lanes for name in lane.assigned}

    for s in sorted(active_slots, key=lambda x: (-x.duration, x.date, x.start)):
        in_slot = {volunteers.index(n) for n in slot_names(s)}
        for ln in s.lanes:
            ln.assigned.clear()
            for _ in range(ln.req):
                cands = [v for v in range(n_v) if counts[v] < BADGES_PER_VOLUNTEER and v not in in_slot]
                if not cands:
                    leftover.append((s, ln))
                    continue
                if s.duration >= 1.5:
                    cands.sort(key=lambda v: (hours[v], counts[v], rng.random()))
                else:
                    cands.sort(key=lambda v: (-hours[v], counts[v], rng.random()))
                chosen = cands[0]
                ln.assigned.append(volunteers[chosen])
                in_slot.add(chosen)
                counts[chosen] += 1
                hours[chosen] += s.duration

    for s, ln in leftover:
        need_idx = next((v for v in range(n_v) if counts[v] < BADGES_PER_VOLUNTEER), None)
        if need_idx is None:
            break
        need_name = volunteers[need_idx]
        in_s = slot_names(s)
        repaired = False
        for s2 in sorted(active_slots, key=lambda x: (0 if x.duration == s.duration else 1)):
            if s2.id == s.id or need_name in slot_names(s2):
                continue
            for ln2 in s2.lanes:
                for pos, other in enumerate(ln2.assigned):
                    if other not in in_s:
                        ln2.assigned[pos] = need_name
                        ln.assigned.append(other)
                        counts[need_idx] += 1
                        hours[need_idx] += s2.duration
                        o_idx = volunteers.index(other)
                        hours[o_idx] += s.duration - s2.duration
                        repaired = True
                        break
                if repaired:
                    break
            if repaired:
                break

    return slots


def export_json(slots: List[Slot], volunteers: List[str], out_path: Path) -> None:
    payload = {
        "conference": {
            "name": "MUM 2026",
            "subtitle": "Student Volunteers Schedule",
            "timezone": "Europe/London",
            "badgesPerVolunteer": BADGES_PER_VOLUNTEER,
            "locked": False,
            "dates": ["2026-12-01", "2026-12-02", "2026-12-03", "2026-12-04"],
        },
        "notes": DEFAULT_NOTES,
        "volunteers": [{"name": v, "contact": "", "note": "", "quota": BADGES_PER_VOLUNTEER} for v in volunteers],
        "slots": [
            {
                "id": s.id,
                "date": s.date,
                "dayLabel": s.day_label,
                "start": s.start,
                "end": s.end,
                "duration": s.duration,
                "title": s.title,
                "room": s.room,
                "category": s.category,
                "lanes": [
                    {
                        "id": ln.id,
                        "label": ln.label,
                        "color": ln.color,
                        "req": ln.req,
                        "assigned": ln.assigned,
                    }
                    for ln in s.lanes
                ],
                "details": s.details,
                "notes": s.notes,
            }
            for s in slots
        ],
    }
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")


def export_excel(slots: List[Slot], volunteers: List[str], out_path: Path) -> None:
    """
    Create a Google-Sheets-ready .xlsx workbook.
    Schedule tab has one row per (Slot x Task Lane), so every Tuesday DC/Workshop room
    is clearly labeled and individually assignable in Google Sheets too.
    """
    wb = openpyxl.Workbook()

    navy_fill = PatternFill("solid", fgColor="1E3A5F")
    reg_fill = PatternFill("solid", fgColor="CCFBF1")
    room_fill = PatternFill("solid", fgColor="DBEAFE")
    qr_fill = PatternFill("solid", fgColor="FEF3C7")
    dash_fill = PatternFill("solid", fgColor="F1F5F9")
    disabled_fill = PatternFill("solid", fgColor="E2E8F0")
    red_alert = PatternFill("solid", fgColor="FECACA")

    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    muted_font = Font(name="Calibri", size=10, color="64748B", italic=True)
    red_font = Font(name="Calibri", size=10, bold=True, color="991B1B")

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ---------------- TAB 1: Schedule ----------------
    ws = wb.active
    ws.title = "Schedule"
    ws.views.sheetView[0].showGridLines = True

    headers = [
        "Task_ID", "Slot_ID", "Date", "Day", "Start", "End", "Hours",
        "Program", "Slot_Room", "Category",
        "Lane_ID", "Task_Name", "Color", "Req",
        "SV_1", "SV_2", "SV_3", "SV_4", "SV_5", "SV_6",
        "Assigned_Count", "Details_JSON",
    ]
    ws.append(headers)
    ws.row_dimensions[1].height = 28

    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.fill = navy_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    row_idx = 1
    for s in slots:
        lanes_to_write = s.lanes if s.lanes else [Lane("none", "—", "none", 0)]
        for lane_order, ln in enumerate(lanes_to_write):
            row_idx += 1
            task_id = f"{s.id}__{ln.id}"
            sv_cells = [ln.assigned[i] if i < len(ln.assigned) else "" for i in range(6)]
            details_str = json.dumps(s.details, ensure_ascii=False) if (lane_order == 0 and s.details) else ""

            ws.append([
                task_id, s.id, s.date, s.day_label, s.start, s.end, s.duration,
                s.title, s.room, s.category,
                ln.id, ln.label, ln.color, ln.req,
                *sv_cells,
                f"=COUNTA(O{row_idx}:T{row_idx})",
                details_str,
            ])
            ws.row_dimensions[row_idx].height = 22

            task_bg = dash_fill
            if ln.color == "reg":
                task_bg = reg_fill
            elif ln.color == "room":
                task_bg = room_fill
            elif ln.color == "qr":
                task_bg = qr_fill

            for ci in range(1, len(headers) + 1):
                cell = ws.cell(row=row_idx, column=ci)
                cell.font = bold_font if ci == 12 else body_font
                cell.border = border
                cell.alignment = Alignment(
                    horizontal="left" if ci in (8, 9, 12, 22) else "center",
                    vertical="center",
                )
                if ci in (12, 13):
                    cell.fill = task_bg

            # Shade unused SV cells (O=15 .. T=20)
            for offset in range(6):
                if offset >= ln.req:
                    ws.cell(row=row_idx, column=15 + offset).fill = disabled_fill

    last_sched_row = row_idx
    ws.freeze_panes = "A2"

    # ---------------- TAB 2: Volunteers ----------------
    ws_v = wb.create_sheet("Volunteers")
    v_headers = [
        "Volunteer_Name", "Shifts_Assigned", "Shifts_Quota", "Remaining_Badges",
        "Total_Hours", "Tue_Dec1_Hours", "Wed_Dec2_Hours", "Thu_Dec3_Hours", "Fri_Dec4_Hours",
        "Contact_Optional", "Notes",
    ]
    ws_v.append(v_headers)
    ws_v.row_dimensions[1].height = 26
    for ci in range(1, len(v_headers) + 1):
        c = ws_v.cell(row=1, column=ci)
        c.fill = navy_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    sv_cols = ["O", "P", "Q", "R", "S", "T"]
    for idx, name in enumerate(volunteers, start=2):
        cnt_expr = f"COUNTIF(Schedule!$O$2:$T${last_sched_row},A{idx})"
        all_terms = "+".join(f"(Schedule!${col}$2:${col}${last_sched_row}=A{idx})" for col in sv_cols)
        tot_hrs_expr = f"SUMPRODUCT(({all_terms})*Schedule!$G$2:$G${last_sched_row})"

        def day_expr(day_str: str) -> str:
            return f'=SUMPRODUCT((Schedule!$C$2:$C${last_sched_row}="{day_str}")*({all_terms})*Schedule!$G$2:$G${last_sched_row})'

        ws_v.append([
            name,
            f"={cnt_expr}",
            "=Config!$B$5",
            f"=C{idx}-B{idx}",
            f"={tot_hrs_expr}",
            day_expr("2026-12-01"),
            day_expr("2026-12-02"),
            day_expr("2026-12-03"),
            day_expr("2026-12-04"),
            "",
            "",
        ])
        ws_v.row_dimensions[idx].height = 22
        for ci in range(1, len(v_headers) + 1):
            c = ws_v.cell(row=idx, column=ci)
            c.font = bold_font if ci in (1, 4, 5) else body_font
            c.border = border
            c.alignment = Alignment(horizontal="left" if ci in (1, 10, 11) else "center", vertical="center")
            if ci in (2, 3, 4):
                c.number_format = "0"
            elif ci in range(5, 10):
                c.number_format = "0.0"

    dv = DataValidation(
        type="list",
        formula1=f"=Volunteers!$A$2:$A${len(volunteers)+1}",
        allow_blank=True,
    )
    ws.add_data_validation(dv)
    dv.add(f"O2:T{last_sched_row}")

    # Conditional formatting: highlight if the same person is assigned to the same Slot_ID twice
    dup_formula = (
        f'=AND(O2<>"", SUMPRODUCT((($B$2:$B${last_sched_row}=$B2)*($O$2:$T${last_sched_row}=O2)))>1)'
    )
    ws.conditional_formatting.add(
        f"O2:T{last_sched_row}",
        FormulaRule(formula=[dup_formula], fill=red_alert, font=red_font),
    )

    # ---------------- TAB 3: Config ----------------
    ws_c = wb.create_sheet("Config")
    ws_c.append(["Key", "Value", "Description"])
    for ci in range(1, 4):
        c = ws_c.cell(row=1, column=ci)
        c.fill = navy_fill
        c.font = hdr_font
        c.border = border

    config_rows = [
        ("conference_name", "MUM 2026", "Conference name"),
        ("conference_subtitle", "Student Volunteers Schedule", "Schedule title"),
        ("timezone", "Europe/London", "Conference timezone"),
        ("badges_per_volunteer", BADGES_PER_VOLUNTEER, "Equal badge quota per volunteer (auto-updated by Admin)"),
        ("admin_passcode", "mum2026", "Organizer passcode for Admin edits (Hongxiang & Lucas)"),
        ("schedule_locked", "false", "Lock student drag-and-drop (true / false, toggled from Admin or here)"),
        ("note_1", DEFAULT_NOTES[0], "Operational rule 1"),
        ("note_2", DEFAULT_NOTES[1], "Operational rule 2"),
        ("note_3", DEFAULT_NOTES[2], "Operational rule 3"),
    ]
    for r_idx, row in enumerate(config_rows, start=2):
        ws_c.append(list(row))
        for ci in range(1, 4):
            c = ws_c.cell(row=r_idx, column=ci)
            c.font = muted_font if ci == 3 else body_font
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=True)

    sched_widths = {
        1: 16, 2: 9, 3: 12, 4: 11, 5: 8, 6: 8, 7: 7,
        8: 44, 9: 24, 10: 12, 11: 12, 12: 34, 13: 9, 14: 7,
        15: 20, 16: 20, 17: 20, 18: 20, 19: 20, 20: 20,
        21: 14, 22: 38,
    }
    for col_i, w in sched_widths.items():
        ws.column_dimensions[get_column_letter(col_i)].width = w

    for col_i, w in {1: 24, 2: 14, 3: 13, 4: 16, 5: 12, 6: 14, 7: 14, 8: 14, 9: 14, 10: 22, 11: 24}.items():
        ws_v.column_dimensions[get_column_letter(col_i)].width = w

    for col_i, w in {1: 24, 2: 52, 3: 44}.items():
        ws_c.column_dimensions[get_column_letter(col_i)].width = w

    wb.save(out_path)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--prefill", action="store_true", help="Pre-fill shifts using balanced solver")
    args = parser.parse_args()

    slots = build_slots()
    if args.prefill:
        slots = solve_schedule(slots, VOLUNTEERS, seed=2026)

    export_json(slots, VOLUNTEERS, ROOT / "data" / "schedule.json")
    export_excel(slots, VOLUNTEERS, ROOT / "MUM2026_SV_Schedule.xlsx")

    total_req = sum(s.total_req for s in slots)
    total_hours = sum(s.total_req * s.duration for s in slots)
    print(
        f"Generated {'prefilled' if args.prefill else 'self-signup (empty)'} board: "
        f"{len(slots)} time slots, {total_req} total seats (default {BADGES_PER_VOLUNTEER} badges x {len(VOLUNTEERS)} SVs), "
        f"{total_hours:.1f}h total ({total_hours / len(VOLUNTEERS):.1f}h avg/SV)."
    )


if __name__ == "__main__":
    main()
