Version = "1.2.11 (Build 82)"

import sys
import os
import json
import traceback
import threading
import time
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field, asdict, replace
from typing import List, Dict, Tuple, Optional, Set, Any
from datetime import datetime, timedelta

from PySide6.QtCore import (
    Qt, QAbstractTableModel, QModelIndex, QSize, QRectF, Signal, QObject, QMimeData, QByteArray,
    QThread, QEvent, QTimer, QItemSelectionModel, Slot
)
from PySide6.QtGui import (
    QKeySequence, QAction, QFont, QFontMetricsF, QColor, QPainter, QPen, QStandardItemModel, QStandardItem, QGuiApplication, QCursor, QIcon
)
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QTableView, QWidget, QVBoxLayout, QHBoxLayout, QAbstractItemView, QAbstractItemDelegate,
    QFileDialog, QMessageBox, QDialog, QDialogButtonBox, QLabel, QLineEdit, QSpinBox, QDoubleSpinBox, QComboBox,
    QTimeEdit, QDateEdit, QFormLayout, QCheckBox, QPlainTextEdit, QStatusBar, QMenuBar,
    QSplitter, QStyledItemDelegate, QStyleOptionViewItem, QStyle, QHeaderView, QPushButton, QMenu, QTextEdit, QCompleter,
    QTableWidget, QTableWidgetItem,
    QInputDialog, QListWidget, QListWidgetItem, QProgressBar, QToolBar, QToolButton
)

import re
from functools import lru_cache

# Import der vorhandenen Module (im selben Verzeichnis)
import kolloPlaner as K  # Solver-Logik (mit LOG_CALLBACK & VERBOSE)
import export as EXP     # Export-DOCX
import report as REP     # Statistik-Report

# -------------------------
# Hilfs-Konstanten
# -------------------------
DAYS = ["Mo", "Di", "Mi", "Do", "Fr"]
DAY_INDEX = {d: i for i, d in enumerate(DAYS)}
WEEKS = [1, 2]


PREFERRED_SLOT_WARNING = "Start nicht im 2. Slot"
SUBJECT_QUOTA_WARNING = "Fachkontingent überschritten"
STUDENT_GAP_WARNING = "geringer Schülerabstand"


def has_subject_quota_warning(reasons):
    return any(reason.startswith(SUBJECT_QUOTA_WARNING) for reason in reasons)


def starts_outside_preferred_slot(slot, exam, previous_subject, constraints, daily_counts):
    if slot == 1 or K.subject_core(exam.Fach) == previous_subject:
        return False
    if slot == 0:
        for person in K.exam_staff(exam.Pruefer, exam.Beisitzer):
            limit = constraints.max_per_day_by_teacher.get(person, constraints.default_max_per_day)
            if limit > constraints.default_max_per_day and daily_counts[person] <= limit:
                return False
    return True


def grouping_exam_chunks(exams: List["Exam"], block_size: Optional[int]) -> List[List["Exam"]]:
    """Build the same sorted grouping chunks as kolloPlaner.ColloquiumScheduler."""
    if block_size not in (2, 3, 4, 5):
        return []
    groups: Dict[Tuple[str, str, str], List["Exam"]] = {}
    for exam in exams:
        key = (exam.Thema, exam.Fach, exam.Pruefer)
        groups.setdefault(key, []).append(exam)
    chunks: List[List["Exam"]] = []
    for group in groups.values():
        if len(group) < 2:
            continue
        ordered = sorted(group, key=lambda exam: exam.Schueler)
        for start in range(0, len(ordered), block_size):
            chunk = ordered[start:start + block_size]
            if len(chunk) > 1:
                chunks.append(chunk)
    return chunks

# Farben (inkl. erlaubte Ziele)
COLOR_HARD_FORBIDDEN = QColor(255, 200, 200)  # hellrot
COLOR_SOFT_WARN = QColor(255, 230, 200)       # hellorange
COLOR_ALLOWED = QColor(220, 255, 220)         # hellgrün
COLOR_NORMAL = QColor(255, 255, 255)
COLOR_SOFT_SECOND_SLOT = QColor(255, 255, 200)  # hellgelb für "Start im 2. Slot"
COLOR_HIGHLIGHT_VIOLET = QColor(230, 220, 255)  # temporäre Hervorhebung (hell-violett)
COLOR_FAIR_DISTRIBUTION = QColor(210, 235, 255)  # hellblau für späte Doppelprüfungen (faire Tagesverteilung)

# Zeitkonstanten der Solver (CP und MIP)
MAX_CP_TIME_LIMIT = 500000
MAX_MIP_TIME_LIMIT = 70000

# Betriebssystemabhängige Parameter: Schriftgröße und Prüfungsblockgröße für Blocktexte:
# - macOS: Arial 11
# - Windows: Arial 10
# - Sonst (Linux/unknown): Arial 9 (Fallback)
try:
    import platform
    _sys = (platform.system() or "").lower()
    if "darwin" in _sys or _sys == "mac" or _sys == "macos":
        FONT_DEFAULT = QFont("Arial", 14)
        FONT_BLOCK = QFont("Arial", 11)
        BLOCK_HEIGHT_MAX = 50
        BLOCK_HEIGHT_MIN = 24
        EXTRA_WIDTH_EXAMS_DIALOG = 33
        EXTRA_WIDTH_TEACHERS_DIALOG = 24
    elif "windows" in _sys:
        FONT_DEFAULT = QFont("Arial", 10)
        FONT_BLOCK = QFont("Arial", 9)
        BLOCK_HEIGHT_MAX = 65
        BLOCK_HEIGHT_MIN = 24
        EXTRA_WIDTH_EXAMS_DIALOG = 46
        EXTRA_WIDTH_TEACHERS_DIALOG = 16
    else:
        FONT_DEFAULT = QFont("Arial", 14)
        FONT_BLOCK = QFont("Arial", 9)
        BLOCK_HEIGHT_MAX = 50
        BLOCK_HEIGHT_MIN = 24
        EXTRA_WIDTH_EXAMS_DIALOG = 33
        EXTRA_WIDTH_TEACHERS_DIALOG = 24
except Exception:
    # Fallback, falls platform nicht verfügbar ist o.ä.
    FONT_DEFAULT = QFont("Arial", 10)
    FONT_BLOCK = QFont("Arial", 9)
    BLOCK_HEIGHT_MAX = 50
    BLOCK_HEIGHT_MIN = 24
    EXTRA_WIDTH_EXAMS_DIALOG = 33
    EXTRA_WIDTH_TEACHERS_DIALOG = 24


@lru_cache(maxsize=4)
def _global_student_name_collisions(student_names: Tuple[str, ...]) -> frozenset:
    """Kollisionsmenge analog zu den späteren Exporten, pro Datenstand gecacht."""
    rows = [{"Schueler": name} for name in student_names]
    return frozenset(EXP.collect_global_lastname_collisions(rows))


def _student_name_for_block(full_name: str, available_width: float, base_font: QFont,
                            available_height: float, paint_device,
                            collision_lastnames: Set[str]) -> Tuple[str, QFont]:
    """Behält den vollen Namen möglichst lange und nutzt danach die Export-Kürzung."""
    name = full_name or ""
    base_size = base_font.pointSizeF()
    if base_size <= 0:
        base_size = float(base_font.pointSize() or 9)

    fonts = []
    for reduction in range(3):
        font = QFont(base_font)
        font.setPointSizeF(max(1.0, base_size - reduction))
        fonts.append(font)

    def fits(candidate: str, font: QFont) -> bool:
        metrics = QFontMetricsF(font, paint_device)
        return (
            metrics.horizontalAdvance(candidate) <= available_width
            and metrics.lineSpacing() <= available_height
        )

    for font in fonts:
        if fits(name, font):
            return name, font

    # Gleiche Kurzform wie in den Word-Slotplänen (Nachname, bei Kollision Initiale).
    shortened = EXP.short_student_name(name, collision_lastnames=collision_lastnames)
    min_font = fonts[-1]
    while shortened and not fits(shortened, min_font):
        shorter = EXP._abbreviate_surname_part(shortened)
        if shorter == shortened:
            break
        shortened = shorter

    for font in fonts:
        if fits(shortened, font):
            return shortened, font
    return shortened, min_font


def _wrapped_block_line_height(text: str, font: QFont, width: float, paint_device) -> float:
    metrics = QFontMetricsF(font, paint_device)
    if not text:
        return metrics.lineSpacing()
    bounds = metrics.boundingRect(
        QRectF(0, 0, max(1.0, width), 10000),
        Qt.AlignHCenter | Qt.AlignVCenter | Qt.TextWordWrap,
        text,
    )
    return max(metrics.lineSpacing(), bounds.height())


def _draw_exam_block(painter: QPainter, rect, text: str, collision_lastnames: Set[str]) -> None:
    """Zeichnet drei Informationszeilen getrennt, aber innerhalb derselben Zelle."""
    lines = (text or "").split("\n", 2)
    lines = (lines + [""] * (3 - len(lines)))[:3]
    student, participation, topic = lines
    base_font = FONT_BLOCK
    width = max(1.0, float(rect.width()) - 16.0)
    meta_font = QFont(base_font)
    participation_height = _wrapped_block_line_height(participation, meta_font, width, painter.device())
    topic_height = _wrapped_block_line_height(topic, meta_font, width, painter.device())
    student, student_font = _student_name_for_block(
        student,
        width,
        base_font,
        max(0.0, float(rect.height()) - participation_height - topic_height),
        painter.device(),
        collision_lastnames,
    )

    student_height = QFontMetricsF(student_font, painter.device()).lineSpacing()
    total_height = student_height + participation_height + topic_height

    # Standardabstand bleibt erhalten, sofern er in die feste Zeile passt.
    vertical_padding = 6.0
    if total_height > max(0.0, float(rect.height()) - 2.0 * vertical_padding):
        vertical_padding = 0.0

    inner_height = max(0.0, float(rect.height()) - 2.0 * vertical_padding)
    top = float(rect.top()) + vertical_padding + max(0.0, (inner_height - total_height) / 2.0)
    painter.save()
    painter.setPen(Qt.black)
    painter.setFont(student_font)
    painter.drawText(
        QRectF(rect.left() + 8, top, width, student_height),
        Qt.AlignHCenter | Qt.AlignVCenter | Qt.TextSingleLine,
        student,
    )
    top += student_height
    painter.setFont(meta_font)
    for line, line_height in ((participation, participation_height), (topic, topic_height)):
        painter.drawText(
            QRectF(rect.left() + 8, top, width, line_height),
            Qt.AlignHCenter | Qt.AlignVCenter | Qt.TextWordWrap,
            line,
        )
        top += line_height
    painter.restore()


#Undo/Redo Stacklänge
MAX_UNDO = 10       #maximal 10 Einträge in der Historie

# -------------------------
# Belastungs-Kalkulation
# -------------------------
# Formel:
# Belastung = (KORREKTUR_SCHRIFTLICH_MINUTEN*S
#              + KORREKTUR_SCHRIFTLICH_MINUTEN*FAKTOR_NACHKORREKTUR*S2
#              + KOLLOQUIUM_PRUEFER_ZEIT*K
#              + KOLLOQUIUM_PRUEFER_ZEIT*FAKTOR_BEISITZER*K2
#              - UNTERRICHT_AUFWAND*WS)

# Arbeitsordner
def ensure_work_dir():
    base = os.path.dirname(os.path.abspath(K.__file__))  # neben kolloPlaner.py
    work = os.path.join(base, "Kolloquiumsplan")
    os.makedirs(work, exist_ok=True)
    return work

WORK_DIR = ensure_work_dir()

# -------------------------
# Datenklassen
# -------------------------
@dataclass
class Exam:
    idx: int
    Schueler: str
    Fach: str
    Thema: str
    Pruefer: str
    Beisitzer: str
    NTA: Optional[int] = 0

@dataclass
class TimeSettings:
    n_slots: int = 0
    start_time: str = "12:00"
    slot_len_min: int = 30
    break_len_min: int = 30
    week1_date: Optional[str] = "2026-05-18"  # "YYYY-MM-DD"
    week2_date: Optional[str] = "2026-06-08"
    prep_duration_min: int = 30
    prep_buffer_min: int = 5

@dataclass
class ConstraintsSettings:
    # Harte
    hard_student_one_per_week: bool = False
    hard_grouping_enabled: bool = False
    grouping_block_size: Optional[int] = None
    hard_unavailability: bool = False
    unavailability: Dict[str, List[str]] = field(default_factory=dict)  # "Name: ['Mo1','Di2']"
    hard_min_gap_days_same_student: Optional[int] = None
    hard_no_exam_days_enabled: bool = False
    no_exam_days: List[str] = field(default_factory=list)  # ["Mo1","Di2"]
    hard_max_days_per_teacher_enabled: bool = False
    hard_max_days_per_teacher_K: Optional[int] = None
    max_days_by_teacher: Dict[str, int] = field(default_factory=dict)
    # Soft
    soft_desired_gap_days_same_student: Optional[int] = None
    soft_minimize_rooms_used: bool = False
    subject_quotas: Dict[str, int] = field(default_factory=dict)
    max_per_day_by_teacher: Dict[str, int] = field(default_factory=dict)
    default_max_per_day: int = 4
    soft_prefer_second_slot_start: bool = False
    weight_prefer_second_slot: int = 100  # Multiplikator wird im Solver mit SECOND_SLOT_WEIGHT kombiniert

    # Solver-Limits und verbleibende Gewichte (variabel)
    cp_time_limit_sec: int = 3600
    mip_room_time_limit_sec: int = 480
    SECOND_SLOT_WEIGHT: int = 9000
    DAY_WEIGHT_BALANCE: int = 9000
    # Neues Verhalten: leere Beisitzer wie "" ignorieren
    ignore_empty_beisitzer: bool = True    
    # Faire Tagesverteilung: beide Prfungen eines Schlers liegen spter am Tag
    fair_day_distribution_enabled: bool = False
    fair_day_distribution_slotsum: int = 4  # Schwelle (strict >), Range 4..6 per UI

@dataclass
class AppSettings:
    rooms: List[str] = field(default_factory=lambda: [""])
    prepare_room: str = ""  # zusätzlicher Vorbereitungsraum
    time: TimeSettings = field(default_factory=TimeSettings)
    constraints: ConstraintsSettings = field(default_factory=ConstraintsSettings)
    # Neue, persistente Belastungsparameter (Defaultwerte wie zuvor als Konstanten)
    workload_korrektur_min: int = 80           # KORREKTUR_SCHRIFTLICH_MINUTEN
    workload_faktor_nachkorrektur: float = 0.5 # FAKTOR_NACHKORREKTUR
    workload_kolloq_pruefer_min: int = 90      # KOLLOQUIUM_PRUEFER_ZEIT
    workload_faktor_beisitzer: float = 0.5     # FAKTOR_BEISITZER
    workload_unterricht_aufwand_min: int = 990 # UNTERRICHT_AUFWAND
    students_note_text: str = ""


@dataclass
class ScheduleItem:
    ExamIdx: int
    Schueler: str
    Fach: str
    Thema: str
    Pruefer: str
    Beisitzer: str
    Woche: Optional[int]
    Tag: Optional[str]  # "Mo".."Fr"
    SlotIndex: Optional[int]
    Raum: Optional[str]

@dataclass
class Teacher:
    Lehrkraft: str
    UPZ: str = ""
    WS: str = ""
    S: str = ""
    S2: str = ""
    K: str = ""
    K2: str = ""
    Belastung: str = ""

# -------------------------
# Undo/Redo - Commands (minimal-differentiell)
# -------------------------
class InvalidPlanChange(ValueError):
    """Eine Prüfungszuordnung würde durch die Änderung ungültig."""


def check_rooms_removed(dc: "DataController", rooms_new: List[str]):
    removed = set(dc.settings.rooms or []) - set(rooms_new) - {"", None}
    if any(item.Raum in removed for item in dc.schedule):
        raise InvalidPlanChange("Ein Raum, der entfernt würde, ist noch mit Prüfungen belegt.")


class BaseCommand:
    def apply(self, dc: "DataController"):
        raise NotImplementedError
    def revert(self, dc: "DataController"):
        raise NotImplementedError
    def label(self) -> str:
        return "Änderung"

class ChangeRoomCommand(BaseCommand):
    """
    Undo/Redo-Kommando für eine Raum-Umbenennung:
    - Ersetzt in dc.settings.rooms den alten durch den neuen Namen
    - Aktualisiert alle ScheduleItem.Raum von old_room -> new_room
    """
    def __init__(self, old_room: str, new_room: str):
        self.old_room = old_room
        self.new_room = new_room
    def _apply(self, dc: "DataController", src: str, dst: str):
        # settings.rooms ersetzen
        rooms = list(dc.settings.rooms or [])
        if src not in rooms or dst in rooms or any(it.Raum == dst for it in dc.schedule):
            raise InvalidPlanChange("Die Raumumbenennung kann mit der aktuellen Raumbelegung nicht ausgeführt werden.")
        dc.settings.rooms = [dst if r == src else r for r in rooms]
        # schedule anpassen
        for it in dc.schedule or []:
            if (it.Raum or "").strip() == src:
                it.Raum = dst
        # Konflikte neu bewerten und UI refresh signalisieren
        try:
            dc.evaluate_conflicts()
        except Exception:
            pass
        dc.dataChanged.emit()
        dc.uiRefreshRequested.emit()
        # Dirty-Flag
        dc._dirty = True
    def apply(self, dc: "DataController"):
        self._apply(dc, self.old_room, self.new_room)
    def revert(self, dc: "DataController"):
        self._apply(dc, self.new_room, self.old_room)
    def label(self) -> str:
        return f"Raum umbenannt: {self.old_room} \u2192 {self.new_room}"

class AddRoomCommand(BaseCommand):
    """
    Fuegt einen neuen Raum an gegebener Position in settings.rooms ein.
    Vorbereitungsraum wird nicht beruehrt.
    """
    def __init__(self, room_name: str, insert_pos: int):
        self.room_name = room_name
        self.insert_pos = insert_pos
    def apply(self, dc: "DataController"):
        rooms = list(dc.settings.rooms or [])
        # Schutz: nicht doppelt einfuegen
        if self.room_name not in rooms:
            pos = max(0, min(self.insert_pos, len(rooms)))
            rooms.insert(pos, self.room_name)
            dc.settings.rooms = rooms
            dc.dataChanged.emit()
            dc.uiRefreshRequested.emit()
            dc._dirty = True
    def revert(self, dc: "DataController"):
        rooms = list(dc.settings.rooms or [])
        if self.room_name in rooms:
            rooms.remove(self.room_name)
            check_rooms_removed(dc, rooms)
            dc.settings.rooms = rooms
            dc.dataChanged.emit()
            dc.uiRefreshRequested.emit()
            dc._dirty = True
    def label(self) -> str:
        return f"Raum hinzugefügt: {self.room_name}"

class DeleteRoomCommand(BaseCommand):
    """
    Entfernt einen Raum aus settings.rooms.
    Da on_rightview_header_context_menu bereits sicherstellt, dass keine
    Belegungen mehr existieren, sind keine Schedule-Anpassungen ntig.
    """
    def __init__(self, room_name: str, previous_index: int):
        self.room_name = room_name
        self.previous_index = previous_index
    def apply(self, dc: "DataController"):
        rooms = list(dc.settings.rooms or [])
        if self.room_name in rooms:
            rooms.remove(self.room_name)
            check_rooms_removed(dc, rooms)
            dc.settings.rooms = rooms
            dc.dataChanged.emit()
            dc.uiRefreshRequested.emit()
            dc._dirty = True
    def revert(self, dc: "DataController"):
        rooms = list(dc.settings.rooms or [])
        if self.room_name not in rooms:
            pos = max(0, min(self.previous_index, len(rooms)))
            rooms.insert(pos, self.room_name)
            dc.settings.rooms = rooms
            dc.dataChanged.emit()
            dc.uiRefreshRequested.emit()
            dc._dirty = True
    def label(self) -> str:
        return f"Raum gelöscht: {self.room_name}"

class RoomsListChangeCommand(BaseCommand):
    """
    Ersetzt die komplette Raumliste (ohne Vorbereitungsraum!) als ein Undo-Schritt.
    """
    def __init__(self, before_rooms: List[str], after_rooms: List[str]):
        self.before_rooms = list(before_rooms or [])
        self.after_rooms = list(after_rooms or [])
    def _apply_list(self, dc: "DataController", rooms_new: List[str]):
        check_rooms_removed(dc, rooms_new)
        dc.settings.rooms = list(rooms_new or [])
        try:
            dc.evaluate_conflicts()
        except Exception:
            pass
        dc.dataChanged.emit()
        dc.uiRefreshRequested.emit()
        dc._dirty = True
    def apply(self, dc: "DataController"):
        self._apply_list(dc, self.after_rooms)
    def revert(self, dc: "DataController"):
        self._apply_list(dc, self.before_rooms)
    def label(self) -> str:
        return "Raumliste geändert"

class TimeSettingsChangeCommand(BaseCommand):
    def __init__(self, before: TimeSettings, after: TimeSettings):
        self.before = replace(before)
        self.after = replace(after)

    def _apply_time(self, dc: "DataController", time_settings: TimeSettings):
        if time_settings.n_slots < dc.settings.time.n_slots:
            occupied = sorted({
                f"{it.Tag}{it.Woche}: Slot {it.SlotIndex + 1}, Raum {it.Raum}"
                for it in dc.schedule
                if it.Raum and it.SlotIndex is not None and it.SlotIndex >= time_settings.n_slots
            })
            if occupied:
                raise InvalidPlanChange(
                    "Die folgenden Slots sind noch mit Prüfungen belegt:\n\n"
                    + "\n".join(occupied)
                    + "\n\nBitte verschieben Sie diese Prüfungen oder parken Sie sie, "
                      "bevor Sie die Slotzahl verringern."
                )
        dc.settings.time = replace(time_settings)
        for item in dc.schedule:
            dc.recompute_item_time(item)

    def apply(self, dc: "DataController"):
        self._apply_time(dc, self.after)

    def revert(self, dc: "DataController"):
        self._apply_time(dc, self.before)

    def label(self) -> str:
        return "Zeitstruktur geändert"

class EditTeacherFieldCommand(BaseCommand):
    """
    Undo/Redo fuer TeachersDialog-Aenderungen (WS und S2).
    Identifikation per Lehrkraft-Kuerzel (Teacher.Lehrkraft).
    """
    def __init__(self, teacher_code: str, field_name: str, before_val: Any, after_val: Any):
        self.teacher_code = (teacher_code or "").strip()
        self.field_name = field_name  # "WS" | "S2"
        self.before_val = before_val
        self.after_val = after_val
    def _set_field(self, t: Teacher, val: Any):
        if self.field_name == "WS":
            t.WS = str(val) if val is not None else ""
        elif self.field_name == "S2":
            setattr(t, "S2", str(val) if val is not None else "")
    def _apply_to_dc(self, dc: "DataController", val: Any):
        t = dc.get_teacher_for(self.teacher_code)
        if not t:
            # Fallback: lineare Suche (falls Index noch nicht aufgebaut)
            for tt in getattr(dc, "teachers", []) or []:
                if (tt.Lehrkraft or "").strip() == self.teacher_code:
                    t = tt
                    break
        if t:
            self._set_field(t, val)
            if self.field_name == "WS":
                course_values = dict(dc.course_source.get(self.teacher_code, {}))
                course_values["WS"] = str(val) if val is not None else ""
                course_values.setdefault("S", "")
                course_values.setdefault("K", "")
                dc.course_source[self.teacher_code] = course_values
            # Nachfassen: Belastung neu
            try:
                dc.calculate_belastung()
            except Exception:
                pass
            dc.dataChanged.emit()
            dc._dirty = True
    def apply(self, dc: "DataController"):
        self._apply_to_dc(dc, self.after_val)
    def revert(self, dc: "DataController"):
        self._apply_to_dc(dc, self.before_val)
    def label(self) -> str:
        return f"Lehrkraft {self.teacher_code}: {self.field_name} geändert"

class MoveExamCommand(BaseCommand):
    def __init__(self, exam_idx: int, before: Dict[str, Any], after: Dict[str, Any]):
        self.exam_idx = exam_idx
        self.before = before  # keys: Woche, Tag, SlotIndex, Uhrzeit, Raum
        self.after = after
        
    def _apply_state(self, dc: "DataController", state: Dict[str, Any]):
        dc.check_move_targets({self.exam_idx: state})
        for it in dc.schedule:
            if it.ExamIdx == self.exam_idx:
                it.Woche = state.get("Woche")
                it.Tag = state.get("Tag")
                it.SlotIndex = state.get("SlotIndex")
                it.Raum = state.get("Raum")
                # Uhrzeit nicht blind aus state setzen, sondern konsistent neu berechnen:
                # Nur wenn der Block geplant ist (Woche/Tag/SlotIndex gesetzt) -> Uhrzeit berechnen;
                # Parkplatz -> Uhrzeit None
                dc.recompute_item_time(it)
                break
    def apply(self, dc: "DataController"):
        self._apply_state(dc, self.after)
    def revert(self, dc: "DataController"):
        self._apply_state(dc, self.before)
    def label(self) -> str:
        return "Block verschoben"

class MoveExamsCommand(BaseCommand):
    """Verschiebt mehrere Prüfungen als eine Undo-/Redo-Aktion."""
    def __init__(self, before: Dict[int, Dict[str, Any]], after: Dict[int, Dict[str, Any]]):
        self.before = before
        self.after = after

    def _apply_states(self, dc: "DataController", states: Dict[int, Dict[str, Any]]):
        dc.check_move_targets(states)
        state_by_id = {item.ExamIdx: item for item in dc.schedule}
        for exam_idx, state in states.items():
            item = state_by_id.get(exam_idx)
            if item is None:
                continue
            item.Woche = state["Woche"]
            item.Tag = state["Tag"]
            item.SlotIndex = state["SlotIndex"]
            item.Raum = state["Raum"]
            dc.recompute_item_time(item)
        dc.evaluate_conflicts()
        dc.evaluate_fair_day_distribution()
        dc.dataChanged.emit()

    def apply(self, dc: "DataController"):
        self._apply_states(dc, self.after)

    def revert(self, dc: "DataController"):
        self._apply_states(dc, self.before)

    def label(self) -> str:
        return "Markierter Prüfungsblock verschoben"

class EditExamFieldCommand(BaseCommand):
    def __init__(self, exam_idx: int, field_name: str, before_val: Any, after_val: Any):
        self.exam_idx = exam_idx
        self.field_name = field_name  # "Thema" | "Beisitzer" | "NTA"
        self.before_val = before_val
        self.after_val = after_val
    def _set_exam_field(self, ex: Exam, val: Any):
        if self.field_name == "Thema":
            ex.Thema = val
        elif self.field_name == "Pruefer":
            ex.Pruefer = val
        elif self.field_name == "Beisitzer":
            ex.Beisitzer = val
        elif self.field_name == "NTA":
            try:
                ex.NTA = int(val)
            except Exception:
                ex.NTA = 0
    def _mirror_to_schedule(self, dc: "DataController", val: Any):
        # Nur Textspiegelung für Thema/Beisitzer (NTA wird im Export genutzt, nicht im Schedule-Text)
        if self.field_name in ("Thema", "Beisitzer", "Pruefer"):
            for s in dc.schedule:
                if s.ExamIdx == self.exam_idx:
                    setattr(s, self.field_name, val)
    def apply(self, dc: "DataController"):
        ex = next((e for e in dc.exams if e.idx == self.exam_idx), None)
        if ex:
            self._set_exam_field(ex, self.after_val)
            self._mirror_to_schedule(dc, self.after_val)
    def revert(self, dc: "DataController"):
        ex = next((e for e in dc.exams if e.idx == self.exam_idx), None)
        if ex:
            self._set_exam_field(ex, self.before_val)
            self._mirror_to_schedule(dc, self.before_val)
    def label(self) -> str:
        return f"{self.field_name} geändert"

class EditExamBeisitzerBatchCommand(BaseCommand):
    """Ändert Beisitzer mehrerer Prüfungen als eine Undo-/Redo-Aktion."""
    def __init__(self, before_values: Dict[int, str], after_value: str):
        self.before_values = {int(idx): str(value or "") for idx, value in before_values.items()}
        self.after_values = {idx: str(after_value or "") for idx in self.before_values}

    def _apply_values(self, dc: "DataController", values: Dict[int, str]):
        exam_by_id = {exam.idx: exam for exam in dc.exams}
        for exam_idx, value in values.items():
            exam = exam_by_id.get(exam_idx)
            if exam is not None:
                exam.Beisitzer = value
        for item in dc.schedule or []:
            if item.ExamIdx in values:
                item.Beisitzer = values[item.ExamIdx]
        try:
            dc.evaluate_conflicts()
            dc.evaluate_fair_day_distribution()
            dc.count_beisitzer(emit=False)
            dc.calculate_belastung(emit=False)
        except Exception:
            pass
        dc.dataChanged.emit()
        dc.uiRefreshRequested.emit()
        dc._dirty = True

    def apply(self, dc: "DataController"):
        self._apply_values(dc, self.after_values)

    def revert(self, dc: "DataController"):
        self._apply_values(dc, self.before_values)

    def label(self) -> str:
        return f"Beisitzer für {len(self.before_values)} Prüfungen geändert"

class SearchDialog(QDialog):
    """
    Einfache UND-Suche über fünf Felder (case-insensitive Contains):
    Schüler, Prüfer, Beisitzer, Thema, Fach.
    OK ist nur aktiv, wenn mindestens ein Feld befüllt ist.
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Suchen")
        self.setModal(True)
        layout = QVBoxLayout(self)
        # Eingabefelder
        self.le_schueler = QLineEdit(self); self.le_schueler.setPlaceholderText("Schüler")
        self.le_pruefer = QLineEdit(self); self.le_pruefer.setPlaceholderText("Prüfer")
        self.le_beisitzer = QLineEdit(self); self.le_beisitzer.setPlaceholderText("Beisitzer")
        self.le_thema = QLineEdit(self); self.le_thema.setPlaceholderText("Thema")
        layout.addWidget(QLabel("Mindestens ein Feld ausfüllen (UND-Suche über alle befüllten Felder):"))
        layout.addWidget(self.le_schueler)
        layout.addWidget(self.le_pruefer)
        layout.addWidget(self.le_beisitzer)
        layout.addWidget(self.le_thema)
        # Buttons
        btns = QHBoxLayout()
        self.btn_ok = QPushButton("OK", self); self.btn_ok.setEnabled(False)
        self.btn_cancel = QPushButton("Abbrechen", self)
        btns.addStretch(1); btns.addWidget(self.btn_ok); btns.addWidget(self.btn_cancel)
        layout.addLayout(btns)
        # Logik: OK nur aktiv, wenn mind. eines nicht leer
        for le in (self.le_schueler, self.le_pruefer, self.le_beisitzer, self.le_thema):
            le.textChanged.connect(self._update_ok_enabled)
        self.btn_ok.clicked.connect(self.accept)
        self.btn_cancel.clicked.connect(self.reject)
        self.resize(360, self.sizeHint().height())

    def _update_ok_enabled(self):
        fields = [self.le_schueler.text(), self.le_pruefer.text(), self.le_beisitzer.text(),
                  self.le_thema.text()]
        self.btn_ok.setEnabled(any((s or "").strip() for s in fields))

    def criteria(self):
        # Liefert ein Dict nur mit befüllten, getrimmten, lower()-Felder
        def norm(s): return (s or "").strip()
        crit = {}
        if norm(self.le_schueler.text()): crit["schueler"] = norm(self.le_schueler.text())
        if norm(self.le_pruefer.text()): crit["pruefer"] = norm(self.le_pruefer.text())
        if norm(self.le_beisitzer.text()): crit["beisitzer"] = norm(self.le_beisitzer.text())
        if norm(self.le_thema.text()): crit["thema"] = norm(self.le_thema.text())
        return crit

def exam_matches_criteria_caseins_contains(ex, criteria: dict) -> bool:
    """
    UND-Suche: Alle befüllten Kriterien müssen als Teilstring (case-insensitive) passen.
    Keine Normalisierung, direkte Contains-Suche auf den jeweiligen Strings.
    Keys: schueler, pruefer, beisitzer, thema, fach
    """
    if not criteria:
        return False
    def contains(field_val, needle):
        return needle.lower() in (field_val or "").lower()
    for key, val in criteria.items():
        if key == "schueler" and not contains(ex.Schueler, val): return False
        if key == "pruefer" and not contains(ex.Pruefer, val): return False
        if key == "beisitzer" and not contains((ex.Beisitzer or ""), val): return False
        if key == "thema" and not contains(ex.Thema, val): return False
    return True

# -------------------------
# Daten-Controller
# -------------------------
class DataController(QObject):
    
    dataChanged = Signal()
    logMessage = Signal(str)
    statusMessage = Signal(str)
    actionStateChanged = Signal()  # neu: signalisiert Änderungen am Undo/Redo-Status
    uiRefreshRequested = Signal()  # neu: fordert UI-Refresh (Buttons/Views) an, z. B. nach Parking-Drops

    def __init__(self):
        super().__init__()
        self.exams: List[Exam] = []
        self.settings = AppSettings()
        # Default für neuen planspezifischen Schülerhinweis und Abwärtskompatibilität
        if not hasattr(self.settings, "students_note_text"):
            self.settings.students_note_text = ""
        self.schedule: List[ScheduleItem] = []
        self.solver_feedback: Dict[str, Any] = {}
        self.teachers: List[Teacher] = []
        # Getrennte Quellen erlauben Einzelimporte, ohne Werte anderer CSVs zu verlieren.
        self.teacher_roster_source: Dict[str, str] = {}
        self.course_source: Dict[str, Dict[str, str]] = {}
        # schneller Index nach Kürzel (Lehrkraft) -> Teacher
        self.teacher_by_code: Dict[str, Teacher] = {}
        # Metadaten
        self.school_name: Optional[str] = None
        self.last_open_path: Optional[str] = None
        self.last_csv_dir: Optional[str] = None
        self.error_log: List[str] = []
        # Änderungs-Tracking: wurde seit dem letzten Laden/Speichern etwas geändert?
        self._dirty: bool = False
        # Log-Drosselung (ohne QTimer)
        self._last_log_emit_ts = 0.0
        self._log_lock = threading.Lock()
        # Permanente Konfliktkarte: ExamIdx -> ("hard"|"soft"|None, [messages])
        self.conflict_map: Dict[int, Tuple[Optional[str], List[str]]] = {}
        # Temporre Karte fr faire Tagesverteilung: ExamIdx -> True, wenn Blau-Markierung gelten soll
        self.fair_day_map: Dict[int, bool] = {}
        # Undo/Redo-Stapel (max 10 Schritte)
        self.undo_stack: List[BaseCommand] = []
        self.redo_stack: List[BaseCommand] = []
        self.max_undo: int = MAX_UNDO        
        # Temporärer Highlight-Zustand (nur Anzeige, wird bei Drop zurückgesetzt)
        # highlight_mode in {"pruefer","beisitzer","schueler","fach"} oder None
        self.highlight_mode: Optional[str] = None
        # highlight_value: z. B. "Müller", "Schmidt", "Meier" oder bei "Fach" der extrahierte Buchstabenteil in lower-case
        self.highlight_value: Optional[str] = None

    # Klasse.DataController: Hilfsmethode zum Markieren von Änderungen an Einstellungen
    def mark_dirty_and_emit(self):
        self._dirty = True
        try:
            self.dataChanged.emit()
        except Exception:
            pass
        try:
            self.uiRefreshRequested.emit()
        except Exception:
            pass
 
    def recompute_item_time(self, it: "ScheduleItem"):
        """
        Setzt it.Uhrzeit anhand der aktuellen TimeSettings neu,
        wenn Woche/Tag/SlotIndex gesetzt sind; sonst None.
        """
        try:
            if it is None:
                return
            if it.Woche is None or it.Tag is None or it.SlotIndex is None:
                it.Uhrzeit = None
                return
            t = self.settings.time
            hh, mm = 8, 0
            try:
                hh, mm = [int(x) for x in (t.start_time or "08:00").split(":")]
            except Exception:
                pass
            begin_min = hh * 60 + mm + int(it.SlotIndex) * (int(t.slot_len_min) + int(t.break_len_min))
            it.Uhrzeit = f"{begin_min//60:02d}:{begin_min%60:02d}"
        except Exception:
            # Fallback: nicht crashen, Uhrzeit lieber None lassen
            try:
                it.Uhrzeit = None
            except Exception:
                pass

    def clear_highlight(self):
        self.highlight_mode, self.highlight_value = None, None
    
    def count_beisitzer(self, emit: bool = True):
        """
        Zählt für jede Lehrkraft (identifiziert über Teacher.Lehrkraft) die Anzahl
        der Beisitzertätigkeiten über alle dc.exams und schreibt das Ergebnis
        in das Feld K2 der jeweiligen Teacher-Einträge.
        - Zählbasis: ausschließlich dc.exams (Quelle der Wahrheit)
        - Vergleich: ex.Beisitzer (getrimmt) == Teacher.Lehrkraft (getrimmt)
        - Leere Beisitzer werden ignoriert
        """
        # Map von Code -> Zähler
        counts: Dict[str, int] = {}
        # Vorab alle Codes erfassen (trimmen)
        for t in getattr(self, "teachers", []) or []:
            code = (t.Lehrkraft or "").strip()
            if code:
                counts[code] = 0
        # Zählen über alle Exams
        for ex in self.exams or []:
            be = (ex.Beisitzer or "").strip()
            if be == "":
                continue
            # Nur zählen, wenn Beisitzer exakt einem bekannten Code entspricht
            if be in counts:
                counts[be] += 1
        # In Teacher.K2 zurückschreiben (als String, wie bei K/WS/S)
        for t in getattr(self, "teachers", []) or []:
            code = (t.Lehrkraft or "").strip()
            if code and code in counts:
                # Wenn Zähler > 0, Zahl schreiben, sonst leerer String
                t.K2 = str(counts[code]) if counts[code] > 0 else ""
            else:
                # Kein gültiger Code in counts -> leer lassen
                t.K2 = ""
        if emit:
            self.dataChanged.emit()

    def _calculate_teacher_burdens(self, teachers: List[Teacher], settings: Optional[AppSettings] = None):
        """
        Berechnet Belastungswerte für die übergebene Lehrkräfteliste.
        Interne Konvertierung:
        - WS, S, S2, K, K2 kommen als Strings natürlicher Zahlen -> int-Parsing; leere Strings -> 0.
        UPZ wird nicht mehr verwendet. Negative Ergebnisse sind erlaubt (keine Kappung).
        """
        def to_int_safe(val: Optional[str]) -> int:
            try:
                s = str(val).strip()
                if s == "":
                    return 0
                return int(s)
            except Exception:
                return 0
        settings = self.settings if settings is None else settings
        for t in teachers or []:
            ws_i  = to_int_safe(t.WS)
            s_i   = to_int_safe(t.S)
            s2_i  = to_int_safe(getattr(t, "S2", ""))
            k_i   = to_int_safe(t.K)
            k2_i  = to_int_safe(getattr(t, "K2", ""))
            numerator = (
                settings.workload_korrektur_min * s_i
                + settings.workload_korrektur_min * settings.workload_faktor_nachkorrektur * s2_i
                + settings.workload_kolloq_pruefer_min * k_i
                + settings.workload_kolloq_pruefer_min * settings.workload_faktor_beisitzer * k2_i
                - settings.workload_unterricht_aufwand_min * ws_i
            )
            belastung_val = float(numerator)
            # Als String mit 2 Nachkommastellen speichern
            try:
                t.Belastung = f"{belastung_val:.2f}"
            except Exception:
                t.Belastung = "0.00"

    def calculate_belastung(self, emit: bool = True):
        """Aktualisiert Belastungswerte und benachrichtigt bei Bedarf die Oberfläche."""
        self._calculate_teacher_burdens(getattr(self, "teachers", []) or [])
        if emit:
            self.dataChanged.emit()

    def _teachers_from_import_sources(
        self,
        exams: List[Exam],
        roster: Dict[str, str],
        courses: Dict[str, Dict[str, str]],
        *,
        previous_teachers: Optional[List[Teacher]] = None,
        settings: Optional[AppSettings] = None,
    ) -> List[Teacher]:
        """Baut den verbundenen Lehrkräftebestand samt prüfungsbezogenen Werten auf."""
        previous_teachers = self.teachers if previous_teachers is None else previous_teachers
        previous = {
            (t.Lehrkraft or "").strip(): t
            for t in previous_teachers
            if (t.Lehrkraft or "").strip()
        }
        exam_codes = {
            code
            for exam in exams or []
            for code in ((exam.Pruefer or "").strip(), (exam.Beisitzer or "").strip())
            if code
        }
        codes = set(roster) | set(courses) | exam_codes
        assessor_counts: Dict[str, int] = {code: 0 for code in codes}
        for exam in exams or []:
            code = (exam.Beisitzer or "").strip()
            if code in assessor_counts:
                assessor_counts[code] += 1

        teachers: List[Teacher] = []
        for code in sorted(codes):
            old = previous.get(code)
            course_values = courses.get(code, {})
            k2_count = assessor_counts.get(code, 0)
            teachers.append(Teacher(
                Lehrkraft=code,
                UPZ=roster.get(code, ""),
                WS=course_values.get("WS", ""),
                S=course_values.get("S", ""),
                S2=str(getattr(old, "S2", "") or ""),
                K=course_values.get("K", ""),
                K2=str(k2_count) if k2_count else "",
                Belastung="",
            ))
        self._calculate_teacher_burdens(teachers, settings)
        return teachers

    def commit_import(
        self,
        *,
        exams: Optional[List[Exam]] = None,
        teacher_roster: Optional[Dict[str, str]] = None,
        courses: Optional[Dict[str, Dict[str, str]]] = None,
        school_name: Optional[str] = None,
        replace_school_name: bool = False,
    ):
        """Übernimmt einen vollständig vorbereiteten Import in einem UI-Schritt."""
        next_exams = list(self.exams if exams is None else exams)
        next_roster = dict(self.teacher_roster_source if teacher_roster is None else teacher_roster)
        next_courses = {
            code: dict(values)
            for code, values in (self.course_source if courses is None else courses).items()
        }
        next_teachers = self._teachers_from_import_sources(next_exams, next_roster, next_courses)

        # Erst nach erfolgreicher Vorbereitung den zusammenhängenden Stand übernehmen.
        self.exams = next_exams
        self.teacher_roster_source = next_roster
        self.course_source = next_courses
        self.teachers = next_teachers
        if replace_school_name:
            self.school_name = (school_name or "").strip() or None
        self.schedule = []
        self.conflict_map.clear()
        self.fair_day_map.clear()
        self.clear_highlight()
        self._rebuild_teacher_index()
        self._dirty = True
        self.clear_history()
        self.dataChanged.emit()
        self.uiRefreshRequested.emit()

    def stale_teacher_constraint_codes(self) -> Set[str]:
        """Liefert gespeicherte Lehrkraftkürzel-Constraints ohne aktuelle Referenz."""
        active_codes = set(self.teacher_by_code)
        constraints = self.settings.constraints
        unavailable = set((constraints.unavailability or {}).keys())
        daily_limits = set(constraints.max_per_day_by_teacher)
        day_limits = set(constraints.max_days_by_teacher)
        return (unavailable | daily_limits | day_limits) - active_codes

    def _rebuild_teacher_index(self):
        """
        Baut den Kürzel-Index aus self.teachers neu auf.
        Annahme: Lehrkraft-Feld enthält eindeutiges 2-Zeichen-Kürzel.
        """
        self.teacher_by_code = {}
        for t in self.teachers or []:
            code = (t.Lehrkraft or "").strip()
            if code:
                self.teacher_by_code[code] = t

    def get_teacher_for(self, name_or_code: Optional[str]) -> Optional["Teacher"]:
        """
        Liefert den Teacher-Datensatz, wenn der angegebene String exakt
        einem Lehrkräfte-Kürzel entspricht. Sonst None.
        """
        if not name_or_code:
            return None
        key = name_or_code.strip()
        return self.teacher_by_code.get(key)

    def log(self, msg: str):
        """
        Thread-sicheres, leichtes Throttling für Log-Meldungen.
        - Signals (logMessage) sind thread-safe (queued).
        - Vermeidet QTimer.singleShot aus Nicht-GUI-Threads.
        """
        import time
        line = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}"
        now = time.time()
        with self._log_lock:
            if (now - self._last_log_emit_ts) >= 0.000000001:
                try:
                    self.logMessage.emit(line)
                except Exception:
                    try:
                        print(line)
                    except Exception:
                        pass
                self._last_log_emit_ts = now
            else:
                pass

    def status(self, msg: str):
        self.statusMessage.emit(msg)

    # -------------------------
    # Undo/Redo API
    # -------------------------
    def check_move_targets(self, states: Dict[int, Dict[str, Any]]):
        if not states.keys() <= {item.ExamIdx for item in self.schedule}:
            raise InvalidPlanChange("Eine betroffene Prüfung fehlt im aktuellen Plan.")
        occupied = {
            (item.Woche, item.Tag, item.SlotIndex, item.Raum)
            for item in self.schedule if item.ExamIdx not in states and item.Raum
        }
        for state in states.values():
            room = state.get("Raum")
            week, day, slot = (state.get(key) for key in ("Woche", "Tag", "SlotIndex"))
            if not room and (week, day, slot) == (None, None, None):
                continue  # Parkplatz
            if (not room or room not in self.settings.rooms or week not in WEEKS or day not in DAYS
                    or not isinstance(slot, int) or not 0 <= slot < self.settings.time.n_slots):
                raise InvalidPlanChange("Ein Zielraum oder Zielslot existiert im aktuellen Plan nicht.")
            target = (week, day, slot, room)
            if target in occupied:
                raise InvalidPlanChange("Ein Zielslot ist im Zielraum bereits belegt.")
            occupied.add(target)

    def clear_history(self):
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.actionStateChanged.emit()

    def push_command(self, cmd: BaseCommand):
        # Neue Aktion pushen, Redo leeren
        self.redo_stack.clear()
        # Kappe bei max_undo
        if len(self.undo_stack) >= self.max_undo:
            self.undo_stack.pop(0)
        self.undo_stack.append(cmd)
        self.actionStateChanged.emit()  # UI kann Undo/Redo-Actions aktualisieren
        # jede Benutzeraktion über Undo/Redo-Commands markiert den Plan als geändert
        self._dirty = True
    actionStateChanged = Signal()  # neu: signalisiert Änderungen am Undo/Redo-Status


    def can_undo(self) -> bool:
        return len(self.undo_stack) > 0

    def can_redo(self) -> bool:
        return len(self.redo_stack) > 0

    def undo(self) -> Optional[str]:
        if not self.undo_stack:
            return None
        cmd = self.undo_stack[-1]
        cmd.revert(self)
        self.undo_stack.pop()
        self.redo_stack.append(cmd)
        self.actionStateChanged.emit()  # neu
        return f"Rückgängig: {cmd.label()}"

    def redo(self) -> Optional[str]:
        if not self.redo_stack:
            return None
        cmd = self.redo_stack[-1]
        cmd.apply(self)
        self.redo_stack.pop()
        self.undo_stack.append(cmd)
        self.actionStateChanged.emit()  # neu
        return f"Wiederholen: {cmd.label()}"

    # CSV Import
    def import_csv(self, path: str, confirm_plan_reset: Any = None) -> bool:
        try:
            exams = K.read_exams_from_csv(path)
            if not exams:
                raise ValueError("Die CSV enthält keine importierbaren Prüfungen.")
            prepared_exams = [Exam(
                idx=e.idx, Schueler=e.schueler, Fach=e.fach,
                Thema=e.thema, Pruefer=e.pruefer, Beisitzer=e.beisitzer
            ) for e in exams]
            if self.schedule and (confirm_plan_reset is None or not confirm_plan_reset()):
                return False
            self.commit_import(exams=prepared_exams)
            self.status(f"{len(self.exams)} Prüfungen importiert")
            return True
        except Exception as e:
            self.report_error("CSV-Import fehlgeschlagen", e)
            return False

    # Speichern / Öffnen (.kolloPlan)
    def to_dict(self) -> Dict[str, Any]:
        exams_list = [asdict(x) for x in self.exams]
        settings_obj = asdict(self.settings)
        sched_list = [asdict(x) for x in self.schedule]
        # "Uhrzeit" existiert im ScheduleItem nicht mehr – falls Altobjekte asdict enthalten, defensiv entfernen
        for r in sched_list:
            if "Uhrzeit" in r:
                r.pop("Uhrzeit", None)
        teachers_list = [asdict(t) for t in self.teachers]
        return {
            "version": 1,
            "exams": exams_list,
            "settings": settings_obj,
            "schedule": sched_list,
            "teachers": teachers_list,
            "teacher_roster_source": dict(self.teacher_roster_source),
            "course_source": {
                code: dict(values) for code, values in self.course_source.items()
            },
            "school_name": self.school_name or "",
        }

    def from_dict(self, obj: Dict[str, Any]):
        # Robust gegen alte Pläne ohne NTA
        exams = [Exam(**x) for x in obj.get("exams", [])]
        s = obj.get("settings", {})
        t = s.get("time", {})
        c = dict(s.get("constraints", {}) or {})
        # Alte Pläne enthalten noch Strafwerte für Ziele, die nicht mehr Teil
        # des Solver-Modells sind. Beim Laden werden diese Felder verworfen.
        for obsolete_weight in (
            "MIP_ROOM_GAP_WEIGHT", "GAP_WEIGHT_INNER",
            "GAP_WEIGHT_OUTER", "SPAN_WEIGHT",
        ):
            c.pop(obsolete_weight, None)
        # Alte Ausnahmelisten übernehmen ihren gemeinsamen Grenzwert pro Kürzel.
        old_day_codes = c.pop("teachers_allow_more_days", None) or []
        old_day_limit = c.pop("hard_max_days_per_teacher_exception_K", None)
        if old_day_limit is None:
            old_day_limit = c.get("hard_max_days_per_teacher_K")
        if old_day_limit is not None:
            c.setdefault("max_days_by_teacher", {code: old_day_limit for code in old_day_codes})
        old_daily_codes = c.pop("teachers_allow_5_per_day", None) or []
        old_daily_limit = c.pop("exception_max_per_day", 5)
        c.setdefault("max_per_day_by_teacher", {code: old_daily_limit for code in old_daily_codes})
        # prepare_room robust: ggf. leerer Default
        prepare_room_val = s.get("prepare_room", "")
        try:
            ts = TimeSettings(**t)
        except Exception:
            ts = TimeSettings()
        try:
            cs = ConstraintsSettings(**c)
        except Exception:
            cs = ConstraintsSettings()
        settings = AppSettings(
            rooms=s.get("rooms", [""]),
            prepare_room=prepare_room_val,
            time=ts,
            constraints=cs,
            workload_korrektur_min=s.get("workload_korrektur_min", 80),
            workload_faktor_nachkorrektur=s.get("workload_faktor_nachkorrektur", 0.5),
            workload_kolloq_pruefer_min=s.get("workload_kolloq_pruefer_min", 90),
            workload_faktor_beisitzer=s.get("workload_faktor_beisitzer", 0.5),
            workload_unterricht_aufwand_min=s.get("workload_unterricht_aufwand_min", 990),
            students_note_text=s.get("students_note_text", ""),
        )
        
        # Minimaler Fix: neu eingeführtes Feld sicher aus den Settings übernehmen
        try:
            settings_src = obj.get("settings", {}) or {}
            val = settings_src.get("students_note_text", None)
            if val is None:
                # optionaler Fallback für sehr alte Dateien (falls es je top-level war)
                val = obj.get("students_note_text", None)
            if val is not None:
                settings.students_note_text = val or ""
        except Exception:
            pass
        

        # "Uhrzeit" beim Laden ignorieren (Zeiten werden live aus SlotIndex bestimmt)
        sched_in = obj.get("schedule", [])
        cleaned_sched = []
        for x in sched_in:
            if isinstance(x, dict) and "Uhrzeit" in x:
                x = dict(x)  # kopieren, um Original nicht zu verändern
                x.pop("Uhrzeit", None)
            cleaned_sched.append(ScheduleItem(**x))
        # Teachers (optional in älteren Dateien)
        teachers = []
        for x in obj.get("teachers", []):
            try:
                # Abwärtkompatibel: fehlende S2/K2 auf "" setzen
                teachers.append(Teacher(**x))
            except Exception:
                # robust gegen Altformat
                lf = x.get("Lehrkraft", "") if isinstance(x, dict) else ""
                upz = x.get("UPZ", "") if isinstance(x, dict) else ""
                ws = x.get("WS", "") if isinstance(x, dict) else ""
                s1 = x.get("S", "") if isinstance(x, dict) else ""
                s2 = x.get("S2", "") if isinstance(x, dict) else ""
                k1 = x.get("K", "") if isinstance(x, dict) else ""
                k2 = x.get("K2", "") if isinstance(x, dict) else ""
                bel = x.get("Belastung", "") if isinstance(x, dict) else ""
                teachers.append(Teacher(
                    Lehrkraft=lf,
                    UPZ=upz,
                    WS=ws,
                    S=s1,
                    S2=s2,
                    K=k1,
                    K2=k2,
                    Belastung=bel
                ))
        # Quelleinträge ergänzen ältere Pläne abwärtskompatibel aus dem bestehenden Lehrkräftemodell.
        if "teacher_roster_source" in obj:
            teacher_roster = {
                str(code).strip(): str(upz or "").strip()
                for code, upz in (obj.get("teacher_roster_source") or {}).items()
                if str(code).strip()
            }
        else:
            teacher_roster = {
                str(teacher.Lehrkraft or "").strip(): str(teacher.UPZ or "").strip()
                for teacher in teachers
                if str(teacher.Lehrkraft or "").strip()
                and str(teacher.UPZ or "").strip()
            }
        if "course_source" in obj:
            courses = {}
            for code, values in (obj.get("course_source") or {}).items():
                key = str(code).strip()
                if key:
                    values = values or {}
                    courses[key] = {
                        field_name: str(values.get(field_name, "") or "").strip()
                        for field_name in ("WS", "S", "K")
                    }
        else:
            courses = {
                str(teacher.Lehrkraft or "").strip(): {
                    "WS": str(teacher.WS or ""), "S": str(teacher.S or ""), "K": str(teacher.K or "")
                }
                for teacher in teachers
                if str(teacher.Lehrkraft or "").strip()
                and any(str(getattr(teacher, name, "") or "").strip() for name in ("WS", "S", "K"))
            }

        # Erst den vollständigen Plan vorbereiten, dann Daten und Historie ersetzen.
        teachers = self._teachers_from_import_sources(
            exams, teacher_roster, courses, previous_teachers=teachers, settings=settings
        )
        self.exams = exams
        self.settings = settings
        self.schedule = cleaned_sched
        self.teachers = teachers
        self.teacher_roster_source = teacher_roster
        self.course_source = courses
        self._rebuild_teacher_index()

        # Schule (optional in älteren Dateien)
        self.school_name = obj.get("school_name") or None
        self.clear_history()
        self.dataChanged.emit()

    def save_file(self, path: str):
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.to_dict(), f, ensure_ascii=False, indent=2)
        self.status(f"Gespeichert: {os.path.basename(path)}")
        self.last_open_path = path
        self._dirty = False

    def open_file(self, path: str):
        with open(path, "r", encoding="utf-8") as f:
            obj = json.load(f)
        self.from_dict(obj)
        self.status(f"Geöffnet: {os.path.basename(path)}")
        self.last_open_path = path
        self._dirty = False
        #Nach dem Öffnen werden Konflikte evaluiert und markiert
        self.evaluate_conflicts()
        self.dataChanged.emit()

    # Export/Report API
    def build_slot_times(self) -> Dict[str, List[str]]:
        slot_times = {}
        t = self.settings.time
        try:
            hh, mm = [int(x) for x in t.start_time.strip().split(":")]
        except Exception:
            hh, mm = 8, 0
        base_min = hh * 60 + mm
        for w in WEEKS:
            for d_idx, tag in enumerate(DAYS):
                labels = []
                for s in range(t.n_slots):
                    begin_min = base_min + s * (t.slot_len_min + t.break_len_min)
                    end_min = begin_min + t.slot_len_min
                    begin_str = f"{begin_min // 60:02d}:{begin_min % 60:02d}"
                    end_str = f"{end_min // 60:02d}:{end_min % 60:02d}"
                    labels.append(f"{begin_str} - {end_str}")
                slot_times[f"{w}-{tag}"] = labels
        return slot_times

    def schedule_as_plan_list(self) -> List[Dict[str, Any]]:
        plan = []
        # Uhrzeit wird dynamisch aus SlotIndex + aktuellen TimeSettings berechnet
        slot_times = self.build_slot_times()
        for s in self.schedule:
            # Standard: keine Uhrzeit, falls unvollständig
            uhr = None
            try:
                if s.Woche is not None and s.Tag is not None and s.SlotIndex is not None:
                    key = f"{int(s.Woche)}-{str(s.Tag)}"
                    times = slot_times.get(key, [])
                    if 0 <= int(s.SlotIndex) < len(times):
                        # Liefert "HH:MM - HH:MM"
                        uhr = times[int(s.SlotIndex)]
            except Exception:
                uhr = None
            plan.append({
                "ID": s.ExamIdx,
                "Schueler": s.Schueler,
                "Fach": s.Fach,
                "Thema": s.Thema,
                "Pruefer": s.Pruefer,
                "Beisitzer": s.Beisitzer,
                "Woche": s.Woche,
                "Tag": s.Tag,
                "Uhrzeit": uhr,
                "Raum": s.Raum,
            })
        return plan

    def export_docx(self, out_docx: str):
        # Nur vollständig geplante Einträge exportieren (kein Parkplatz/keine Nones)
        all_rows = self.schedule_as_plan_list()
        plan_rows = [
            r for r in all_rows
            if r.get("Woche") is not None and r.get("Tag") is not None and r.get("Uhrzeit") is not None and (r.get("Raum") or "") != ""
        ]
        exam_map = {e.idx: e for e in self.exams}
        grouped: Dict[Tuple[int, str], List[Dict[str, Any]]] = {}
        for r in plan_rows:
            w = r.get("Woche")
            t = r.get("Tag")
            if w is None or t is None:
                continue
            # NTA aus Exam holen (robust default 0)
            nta = 0
            try:
                ex = exam_map.get(r.get("ID"))
                if ex and getattr(ex, "NTA", None) is not None:
                    nta = int(ex.NTA)
            except Exception:
                nta = 0
            grouped.setdefault((int(w), str(t)), []).append({
                "ID": r.get("ID"), "Schueler": r.get("Schueler"), "Fach": r.get("Fach"),
                "Thema": r.get("Thema"), "Pruefer": r.get("Pruefer"), "Beisitzer": r.get("Beisitzer"),
                "Woche": r.get("Woche"), "Tag": r.get("Tag"), "Uhrzeit": r.get("Uhrzeit"),
                "Raum": r.get("Raum"), "SlotIndex": None, "NTA": nta
            })
        slot_times = self.build_slot_times()
        # Zeit-Infos für Datum pro Tag übergeben
        t = self.settings.time
        time_info = {
            "n_slots": t.n_slots,
            "start_time": t.start_time,
            "slot_len_min": t.slot_len_min,
            "prep_duration_min": t.prep_duration_min,
            "prep_buffer_min": t.prep_buffer_min,
            "break_len_min": t.break_len_min,
            "week1_date": t.week1_date,
            "week2_date": t.week2_date,
            "school_name": self.school_name or "",
            "prepare_room": self.settings.prepare_room or "",
            "rooms": list(self.settings.rooms or []),
        }
        EXP.build_document(grouped, slot_times, out_docx, time_info=time_info)
        self.status(f"Export erstellt: {os.path.basename(out_docx)}")

    def export_docx_students(self, out_docx: str, students_note_text: str = ""):
        all_rows = self.schedule_as_plan_list()
        plan_rows = [
            r for r in all_rows
            if r.get("Woche") is not None and r.get("Tag") is not None and r.get("Uhrzeit") is not None and (r.get("Raum") or "") != ""
        ]
        exam_map = {e.idx: e for e in self.exams}
        grouped = {}
        for r in plan_rows:
            w = r.get("Woche")
            t = r.get("Tag")
            if w is None or t is None:
                continue
            nta = 0
            try:
                ex = exam_map.get(r.get("ID"))
                if ex and getattr(ex, "NTA", None) is not None:
                    nta = int(ex.NTA)
            except Exception:
                nta = 0
            grouped.setdefault((int(w), str(t)), []).append({**r, "NTA": nta})
        slot_times = self.build_slot_times()
        t = self.settings.time
        time_info = {
            "slot_len_min": t.slot_len_min,
            "prep_duration_min": t.prep_duration_min,
            "prep_buffer_min": t.prep_buffer_min,
            "week1_date": t.week1_date,
            "week2_date": t.week2_date,
            "prepare_room": self.settings.prepare_room or "",
            "rooms": list(self.settings.rooms or []),
        }
        EXP.build_document_students(grouped, slot_times, out_docx, time_info=time_info, students_note_text=students_note_text)
        self.status(f"Export erstellt: {os.path.basename(out_docx)}")

    def export_docx_cleaning(self, out_docx: str):
        all_rows = self.schedule_as_plan_list()
        plan_rows = [
            r for r in all_rows
            if r.get("Woche") is not None and r.get("Tag") is not None and r.get("Uhrzeit") is not None and (r.get("Raum") or "") != ""
        ]
        exam_map = {e.idx: e for e in self.exams}
        grouped = {}
        for r in plan_rows:
            w = r.get("Woche")
            t = r.get("Tag")
            if w is None or t is None:
                continue
            nta = 0
            try:
                ex = exam_map.get(r.get("ID"))
                if ex and getattr(ex, "NTA", None) is not None:
                    nta = int(ex.NTA)
            except Exception:
                nta = 0
            grouped.setdefault((int(w), str(t)), []).append({**r, "NTA": nta})
        slot_times = self.build_slot_times()
        t = self.settings.time
        time_info = {
            "slot_len_min": t.slot_len_min,
            "prep_duration_min": t.prep_duration_min,
            "prep_buffer_min": t.prep_buffer_min,
            "week1_date": t.week1_date,
            "week2_date": t.week2_date,
            "prepare_room": self.settings.prepare_room or "",
            "rooms": list(self.settings.rooms or []),
        }
        EXP.build_document_cleaning(grouped, slot_times, out_docx, time_info=time_info)
        self.status(f"Export erstellt: {os.path.basename(out_docx)}")

    def export_xlsx(self, out_xlsx: str):
        # Nur vollständig geplante Einträge exportieren (kein Parkplatz/keine Nones)
        all_rows = self.schedule_as_plan_list()
        plan_rows = [
            r for r in all_rows
            if r.get("Woche") is not None and r.get("Tag") is not None and r.get("Uhrzeit") is not None and (r.get("Raum") or "") != ""
        ]
        # NTA beilegen aus Exams
        exam_map = {e.idx: e for e in self.exams}
        grouped: Dict[Tuple[int, str], List[Dict[str, Any]]] = {}
        for r in plan_rows:
            w = int(r.get("Woche")); t = str(r.get("Tag"))
            ex = exam_map.get(r.get("ID"))
            nta = 0
            try:
                if ex and getattr(ex, "NTA", None) is not None:
                    nta = int(ex.NTA)
            except Exception:
                nta = 0
            grouped.setdefault((w, t), []).append({
                **r,
                "NTA": nta,
            })
        slot_times = self.build_slot_times()
        t = self.settings.time
        time_info = {
            "slot_len_min": t.slot_len_min,
            "prep_duration_min": t.prep_duration_min,
            "prep_buffer_min": t.prep_buffer_min,
            "week1_date": t.week1_date,
            "week2_date": t.week2_date,
            "prepare_room": self.settings.prepare_room or "",
        }
 
        # Spaltenauswahl-Dialog vor dem Speichern anzeigen
        class ColumnSelectionDialog(QDialog):
            def __init__(self, parent=None):
                super().__init__(parent)
                self.setWindowTitle("Spaltenauswahl")
                lay = QVBoxLayout(self)
                lay.addWidget(QLabel("Bitte wählen Sie die zu exportierenden Spalten:"))
                self._checks = []
                labels = ["ID", "Schüler", "Kurs", "Thema", "Prüfer", "Beisitzer", "Tag", "Vorbereitung", "Prüfung", "Absperrung"]
                for txt in labels:
                    cb = QCheckBox(txt, self)
                    cb.setChecked(True)
                    lay.addWidget(cb)
                    self._checks.append(cb)
                btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel, self)
                btns.accepted.connect(self.accept)
                btns.rejected.connect(self.reject)
                lay.addWidget(btns)

            def options(self):
                return {cb.text(): cb.isChecked() for cb in self._checks}

        try:
            from PySide6.QtWidgets import QWidget
            parent = self if isinstance(self, QWidget) else None
        except Exception:
            parent = None
        dlg = ColumnSelectionDialog(parent)
        if dlg.exec() != QDialog.Accepted:
            return
        opts = dlg.options()

        # Optionen in time_info mitgeben, ohne die Signatur von build_xlsx zu ändern
        time_info = dict(time_info or {})
        time_info["options"] = opts

        EXP.build_xlsx(grouped, slot_times, out_xlsx, time_info=time_info)
        self.status(f"Excel-Export erstellt: {os.path.basename(out_xlsx)}")
 
    def report_docx(self, out_docx: str, title: str = "Kolloquiumsplan – Statistik"):
        # Nur vollständig geplante Einträge in die Statistik geben
        all_rows = self.schedule_as_plan_list()
        plan_rows = [
            r for r in all_rows
            if r.get("Woche") is not None and r.get("Tag") is not None and r.get("Uhrzeit") is not None and (r.get("Raum") or "") != ""
        ]
        # Lehrkraftdaten müssen vorhanden sein
        if not getattr(self, "teachers", None):
            self.status("Lehrkraftdaten fehlen: Bitte Lehrkräfte importieren/setzen, bevor der Report erstellt wird.")
            return
        # Mapping Person (Kürzel) -> Werte für S, S2, K, K2, Belastung
        teachers_map = {}
        try:
            for t in (self.teachers or []):
                code = (t.Lehrkraft or "").strip()
                if code == "":
                    continue
                teachers_map[code] = {
                    "S": (t.S or "").strip(),
                    "S2": (getattr(t, "S2", "") or "").strip(),
                    "K": (t.K or "").strip(),
                    "K2": (getattr(t, "K2", "") or "").strip(),
                    "Belastung": (t.Belastung or "").strip(),
                }
        except Exception:
            teachers_map = {}

        stats = REP.build_statistics(plan_rows, teachers_map=teachers_map)
        doc = REP.build_doc(stats, title)
        doc.save(out_docx)
        self.status(f"Report erstellt: {os.path.basename(out_docx)}")

    def solver_inputs(self, c: ConstraintsSettings):
        """Erstellt eine Momentaufnahme für Zuteilung oder Analyse."""
        k_exams: List[K.Exam] = []
        for x in self.exams:
            k_exams.append(K.Exam(
                idx=x.idx, schueler=x.Schueler, fach=x.Fach,
                thema=x.Thema, pruefer=x.Pruefer, beisitzer=x.Beisitzer
            ))

        rooms = list(self.settings.rooms or [""])
        t = self.settings.time
        slots_per_day = {(w, d): t.n_slots for w in WEEKS for d in range(5)}
        timing_per_day = {(w, d): (t.start_time, t.slot_len_min, t.break_len_min) for w in WEEKS for d in range(5)}
        params = K.ScheduleParams(rooms=rooms, slots_per_day=slots_per_day, timing_per_day=timing_per_day)

        una = {}
        for name, tokens in (c.unavailability or {}).items():
            una[name] = {K.parse_day_token(token) for token in tokens}
        no_exam_days = {K.parse_day_token(token) for token in c.no_exam_days or []}

        cfg = K.ConstraintsConfig(
            hard_student_one_per_week=c.hard_student_one_per_week,
            hard_grouping_enabled=c.hard_grouping_enabled,
            grouping_block_size=c.grouping_block_size,
            hard_unavailability=c.hard_unavailability,
            hard_min_gap_days_same_student=c.hard_min_gap_days_same_student,
            hard_no_exam_days_enabled=c.hard_no_exam_days_enabled,
            hard_max_days_per_teacher_enabled=c.hard_max_days_per_teacher_enabled,
            hard_max_days_per_teacher_K=c.hard_max_days_per_teacher_K,
            max_days_by_teacher=c.max_days_by_teacher.copy(),
            soft_desired_gap_days_same_student=c.soft_desired_gap_days_same_student,
            soft_minimize_rooms_used=c.soft_minimize_rooms_used,
            subject_quotas=c.subject_quotas.copy(),
            max_per_day_by_teacher=c.max_per_day_by_teacher.copy(),
            default_max_per_day=c.default_max_per_day,
            soft_prefer_second_slot_start=c.soft_prefer_second_slot_start,
            weight_prefer_second_slot=c.weight_prefer_second_slot * c.SECOND_SLOT_WEIGHT,
            ignore_empty_beisitzer=bool(getattr(c, "ignore_empty_beisitzer", True)),
        )

        return k_exams, params, cfg, una, no_exam_days

    # Solver – Hintergrundlauf (threaded)
    def run_solver_background(self):
        self.solver_feedback = {}
        c = self.settings.constraints
        inputs = self.solver_inputs(c)
        self._apply_solver_weights(c)

        old_verbose = getattr(K, "VERBOSE", True)
        old_cb = getattr(K, "LOG_CALLBACK", None)
        K.VERBOSE = True
        K.LOG_CALLBACK = self.log
        try:
            scheduler = K.ColloquiumScheduler(*inputs)
            scheduler.log_detailed_feedback = False
            scheduler.report_start_wishes = False
            bridge.preparing.emit(1)
            scheduler.add_basic_constraints()
            bridge.preparing.emit(2)
            scheduler.add_hard_constraints()
            bridge.preparing.emit(4)
            scheduler.add_soft_constraints()
            limit = int(c.cp_time_limit_sec)
            preview = RoomPreviewDispatcher(scheduler)
            bridge.search_started.emit(time.monotonic(), limit)
            try:
                solver, status = scheduler.solve(time_limit_sec=limit, on_solution=preview.on_solution)
            finally:
                preview.shutdown(wait=False)
            schedule_rows = []
            if status in K.SOLUTION_STATUSES:
                schedule_rows = preview.extract_final_plan(solver)
            self.solver_feedback = scheduler.feedback
        finally:
            K.LOG_CALLBACK = old_cb
            K.VERBOSE = old_verbose

        return schedule_rows, status

    def _apply_solver_weights(self, c: ConstraintsSettings):
        try:
            K.MIP_ROOM_SOLVER_LIMIT = float(max(1, int(c.mip_room_time_limit_sec)))
        except Exception:
            pass
        try:
            K.SECOND_SLOT_WEIGHT = int(c.SECOND_SLOT_WEIGHT)
            K.DAY_WEIGHT_BALANCE = int(c.DAY_WEIGHT_BALANCE)
        except Exception:
            pass

    def report_error(self, title: str, e: Exception):
        msg = f"{title}: {e}\n{traceback.format_exc()}"
        self.error_log.append(msg)
        self.log(msg)

    # -------------------------
    # Konfliktbewertung global (permanent)
    # -------------------------
    def evaluate_conflicts(self):
        """
        Berechnet für alle geplanten ScheduleItems (mit Woche/Tag/Slot und Raum != "")
        harte und weiche Konflikte gemäß aktivierter Constraints.
        Parkplatz-Items (Raum == "" oder ohne Woche/Tag/Slot) werden ignoriert.
        Ergebnis in self.conflict_map.
        """
        cmap: Dict[int, Tuple[Optional[str], List[str]]] = {}
        # Index auf schnelle Suche
        exam_by_idx: Dict[int, Exam] = {e.idx: e for e in self.exams}
        # Nur geplante Items berücksichtigen
        planned = [it for it in self.schedule if (it.Raum is not None and it.Raum != "" and it.Woche is not None and it.Tag is not None and it.SlotIndex is not None)]
        c = self.settings.constraints
        # Hilfsstrukturen
        # Map (w,d,s) -> Liste ExamIdx im Slot (über Räume hinweg, zur Ressourcenkollision)
        slot_map: Dict[Tuple[int,int,int], List[int]] = {}
        subject_by_cell = {}
        quota_groups = defaultdict(list)
        for it in planned:
            w = int(it.Woche); d = DAY_INDEX.get(it.Tag, None); s = int(it.SlotIndex)
            if d is None:
                continue
            slot_map.setdefault((w,d,s), []).append(it.ExamIdx)
            exam = exam_by_idx.get(it.ExamIdx)
            if exam is not None:
                subject = K.subject_core(exam.Fach)
                subject_by_cell[w, d, s, it.Raum] = subject
                if subject in c.subject_quotas:
                    quota_groups[w, d, s, subject].append(it.ExamIdx)

        ignore_empty_beis = bool(getattr(c, "ignore_empty_beisitzer", True))

        # Funktion zum Markieren
        def mark(idx: int, level: str, msg: str):
            cur = cmap.get(idx, (None, []))
            cur_level, msgs = cur
            # Priorität: hard > soft > None
            if cur_level is None or (cur_level == "soft" and level == "hard"):
                cur_level = level
            msgs = msgs + [msg]
            cmap[idx] = (cur_level, msgs)

        quota_counts = {key: len(ids) for key, ids in quota_groups.items()}
        for key in K.subject_quota_overages(quota_counts, c.subject_quotas):
            subject = key[-1]
            capacity = c.subject_quotas[subject] // 2
            for idx in quota_groups[key]:
                mark(idx, "soft", f"{SUBJECT_QUOTA_WARNING} ({subject}: {quota_counts[key]} statt höchstens {capacity})")

        subjects_by_room = defaultdict(set)
        rooms_by_person = defaultdict(set)
        for it in planned:
            ex = exam_by_idx.get(it.ExamIdx)
            if ex:
                subjects_by_room[it.Woche, it.Tag, it.Raum].add(K.subject_core(ex.Fach))
                for person in K.exam_staff(ex.Pruefer, ex.Beisitzer):
                    rooms_by_person[it.Woche, it.Tag, person].add(it.Raum)

        days_by_person = defaultdict(set)
        daily_counts = defaultdict(lambda: defaultdict(int))
        for it in planned:
            w = int(it.Woche); d = DAY_INDEX.get(it.Tag, None)
            if d is None:
                continue
            ex = exam_by_idx.get(it.ExamIdx)
            if not ex:
                continue
            for person in K.exam_staff(ex.Pruefer, ex.Beisitzer):
                days_by_person[person].add((w, d))
                daily_counts[w, d][person] += 1

        # Harter Check: max Tage pro Person (rollenübergreifend)
        if c.hard_max_days_per_teacher_enabled and c.hard_max_days_per_teacher_K is not None:
            K_days = int(c.hard_max_days_per_teacher_K)
            for person, day_set in days_by_person.items():
                person_K = c.max_days_by_teacher.get(person, K_days)
                if len(day_set) > person_K:
                    # Markiere alle Items an Tagen, die zur Überschreitung beitragen
                    for it in planned:
                        ex = exam_by_idx.get(it.ExamIdx)
                        if not ex:
                            continue
                        if person in K.exam_staff(ex.Pruefer, ex.Beisitzer):
                            mark(it.ExamIdx, "hard", f"Max Tage pro Person überschritten (K={person_K})")

        # Prüfen pro geplantes Item (weitere Regeln)
        for it in planned:
            ex = exam_by_idx.get(it.ExamIdx)
            if not ex:
                continue
            w = int(it.Woche); d = DAY_INDEX.get(it.Tag, None); s = int(it.SlotIndex)
            if d is None:
                continue
                
            # Harte Regeln
            if len(subjects_by_room[it.Woche, it.Tag, it.Raum]) > 1:
                mark(it.ExamIdx, "hard", "Mehrere Fachkerne im selben Raum am selben Tag")
            for person in sorted(K.exam_staff(ex.Pruefer, ex.Beisitzer)):
                if len(rooms_by_person[it.Woche, it.Tag, person]) > 1:
                    mark(it.ExamIdx, "hard", f"Raumwechsel am selben Tag ({person})")

            # 1) No-Exam-Days
            if c.hard_no_exam_days_enabled:
                tok = f"{DAYS[d]}{w}"
                if tok in (c.no_exam_days or []):
                    mark(it.ExamIdx, "hard", f"Tag gesperrt ({tok})")

            # 2) Unavailability
            if c.hard_unavailability:
                una = c.unavailability or {}
                tok = f"{DAYS[d]}{w}"
                if ex.Pruefer in una and tok in una.get(ex.Pruefer, []):
                    mark(it.ExamIdx, "hard", f"Prüfer abwesend ({tok})")
                be = ex.Beisitzer or ""
                if be and be in una and tok in una.get(be, []):
                    mark(it.ExamIdx, "hard", f"Beisitzer abwesend ({tok})")

            # 3) Ressourcenkollisionen im selben Slot
            peers = [pid for pid in slot_map.get((w,d,s), []) if pid != it.ExamIdx]
            for pid in peers:
                other = exam_by_idx.get(pid)
                if not other:
                    continue
                if other.Schueler == ex.Schueler:
                    mark(it.ExamIdx, "hard", "Schülerkonflikt im gleichen Slot")
                if other.Pruefer == ex.Pruefer:
                    mark(it.ExamIdx, "hard", "Prüferkonflikt im gleichen Slot")
                # Beisitzer-Kollision; leere ggf. ignorieren
                ex_b = ex.Beisitzer or ""
                ot_b = other.Beisitzer or ""
                if not ignore_empty_beis or (ex_b != "" and ot_b != ""):
                    if ex_b == ot_b:
                        mark(it.ExamIdx, "hard", "Beisitzerkonflikt im gleichen Slot")
                # Rollenübergreifend
                if not ignore_empty_beis:
                    if other.Pruefer == ex_b or ot_b == ex.Pruefer:
                        mark(it.ExamIdx, "hard", "Rollenübergreifender Konflikt im gleichen Slot")
                else:
                    if (ex_b != "" and other.Pruefer == ex_b) or (ot_b != "" and ot_b == ex.Pruefer):
                        mark(it.ExamIdx, "hard", "Rollenübergreifender Konflikt im gleichen Slot")

            # 4) Tagesgrenze pro Lehrkraft (rollenübergreifende Warnung)
            for person in sorted(K.exam_staff(ex.Pruefer, ex.Beisitzer)):
                limit = c.max_per_day_by_teacher.get(person, c.default_max_per_day)
                if daily_counts[w, d][person] > limit:
                    mark(it.ExamIdx, "soft", f"{person}: maximale Prüfungen pro Tag überschritten (>{limit})")

            # 5) Pro Schüler/Woche genau 1
            if c.hard_student_one_per_week:
                same_week = 0
                for jt in planned:
                    if jt.ExamIdx == it.ExamIdx:
                        continue
                    o = exam_by_idx.get(jt.ExamIdx)
                    if o and o.Schueler == ex.Schueler and jt.Woche == w:
                        same_week += 1
                if same_week >= 1:
                    mark(it.ExamIdx, "hard", f"Schüler bereits eine Prüfung in Woche {w}")

            # 6) Mindestabstand gleiche/r Schüler/in (hart)
            if c.hard_min_gap_days_same_student is not None:
                req = int(c.hard_min_gap_days_same_student)
                # 7 Tage pro Woche (inkl. Wochenende), exklusive Zählweise wie im CP-Snippet
                ord_it = (w - 1) * 7 + d
                for jt in planned:
                    if jt.ExamIdx == it.ExamIdx:
                        continue
                    o = exam_by_idx.get(jt.ExamIdx)
                    if (
                        o
                        and o.Schueler == ex.Schueler
                        and jt.Woche is not None
                        and jt.Tag is not None
                    ):
                        od = (int(jt.Woche) - 1) * 7 + DAY_INDEX.get(jt.Tag, 0)
                        # Konsistent zu: abs(d1 - d2) >= req
                        if abs(ord_it - od) < req:
                            mark(it.ExamIdx, "hard", "Mindestabstand Schüler verletzt")
                            break

            # Weiche Regeln
            # 1) Start im 2. Slot (weich)
            if c.soft_prefer_second_slot_start and starts_outside_preferred_slot(
                s, ex, subject_by_cell.get((w, d, s - 1, it.Raum)), c, daily_counts[w, d]
            ):
                mark(it.ExamIdx, "soft", PREFERRED_SLOT_WARNING)

            # 2) gewünschter Abstand gleiche/r Schüler/in (weich)
            if c.soft_desired_gap_days_same_student is not None:
                desired = int(c.soft_desired_gap_days_same_student)
                # 7 Tage pro Woche (inkl. Wochenende), exklusive Zählweise
                ord_it = (w - 1) * 7 + d
                for jt in planned:
                    if jt.ExamIdx == it.ExamIdx:
                        continue
                    o = exam_by_idx.get(jt.ExamIdx)
                    if (
                        o
                        and o.Schueler == ex.Schueler
                        and jt.Woche is not None
                        and jt.Tag is not None
                    ):
                        od = (int(jt.Woche) - 1) * 7 + DAY_INDEX.get(jt.Tag, 0)
                        if abs(ord_it - od) < desired:
                            mark(it.ExamIdx, "soft", STUDENT_GAP_WARNING)
                            break

        self.conflict_map = cmap
        # kein automatisches dataChanged hier; der Aufrufer triggert Refresh

        # --- Harte Prüfung der Kopplungsblöcke ---
        # Entspricht der Solver-Reihenfolge: nach Schüler sortieren, dann anhand
        # der eingestellten Blockgröße in unabhängig zu planende Teilblöcke teilen.
        c = self.settings.constraints
        if getattr(c, "hard_grouping_enabled", False):
            planned_by_id = {
                it.ExamIdx: it for it in self.schedule
                if it.Raum not in (None, "") and it.Woche is not None
                and it.Tag is not None and it.SlotIndex is not None
            }

            def mark_group_chunk(items: List[ScheduleItem], message: str) -> None:
                for item in items:
                    current_level, messages = cmap.get(item.ExamIdx, (None, []))
                    if current_level is None or current_level == "soft":
                        current_level = "hard"
                    cmap[item.ExamIdx] = (current_level, messages + [message])

            for exam_chunk in grouping_exam_chunks(self.exams, c.grouping_block_size):
                # Teilweise geparkte oder unvollständige Blöcke werden hier nicht
                # bewertet; die Live-Prüfung betrachtet wie bisher nur geplante Items.
                items = [planned_by_id.get(exam.idx) for exam in exam_chunk]
                if any(item is None for item in items):
                    continue
                chunk_items = [item for item in items if item is not None]
                day_pairs = {(int(item.Woche), str(item.Tag)) for item in chunk_items}
                if len(day_pairs) != 1:
                    mark_group_chunk(chunk_items, "Kopplungsblock verletzt (Gruppierung)")
                    continue

                rooms = {str(item.Raum) for item in chunk_items}
                slots = sorted(int(item.SlotIndex) for item in chunk_items)
                if (
                    len(rooms) != 1
                    or len(set(slots)) != len(chunk_items)
                    or any(slots[i] + 1 != slots[i + 1] for i in range(len(slots) - 1))
                ):
                    mark_group_chunk(
                        chunk_items,
                        "Kopplungsblock verletzt (nicht konsekutive Slots im selben Raum)",
                    )

    def evaluate_fair_day_distribution(self):
        """
        Ermittelt fr alle geplanten Prfungen (mit Raum != "" und validem SlotIndex),
        ob fr deren Schler beide Prfungen spte Slots ergeben, sodass die Summe der
        beiden Slotindizes strikt grer ist als der per Constraint gesetzte Schwellenwert.
        Ergebnis in self.fair_day_map (ExamIdx -> True). Parkplatzprfungen werden ignoriert.
        Falls Feature deaktiviert: Karte geleert.
        """
        try:
            c = self.settings.constraints
            if not getattr(c, "fair_day_distribution_enabled", False):
                self.fair_day_map = {}
                return
            threshold = int(getattr(c, "fair_day_distribution_slotsum", 4))
        except Exception:
            self.fair_day_map = {}
            return

        # Nur voll geplante Items (kein Parkplatz)
        planned = [
            it for it in (self.schedule or [])
            if (it.Raum or "") != "" and it.Woche is not None and it.Tag is not None and it.SlotIndex is not None
        ]
        # Schueler -> Liste[(ExamIdx, SlotIndex)]
        by_student: Dict[str, List[Tuple[int, int]]] = {}
        for it in planned:
            try:
                by_student.setdefault(it.Schueler or "", []).append((int(it.ExamIdx), int(it.SlotIndex)))
            except Exception:
                continue
        mark: Dict[int, bool] = {}
        for sch, lst in by_student.items():
            if len(lst) != 2:
                continue  # Anforderungen: genau zwei Prfungen
            try:
                ssum = lst[0][1] + lst[1][1]
            except Exception:
                continue
            if ssum > threshold:  # strikt grer
                for ex_idx, _s in lst:
                    mark[ex_idx] = True
        self.fair_day_map = mark

# -------------------------
# Tabelle/Modelle für Hauptansicht
# -------------------------
def compute_day_dates(ts: TimeSettings) -> Dict[Tuple[int, int], str]:
    res = {}
    fmt = "%Y-%m-%d"
    for w in WEEKS:
        base = ts.week1_date if w == 1 else ts.week2_date
        if base:
            try:
                dt = datetime.strptime(base, fmt)
            except Exception:
                dt = None
        else:
            dt = None
        for d in range(5):
            label = DAYS[d]
            if dt:
                day_dt = dt + timedelta(days=d)
                label = f"{DAYS[d]}. {day_dt.strftime('%d.%m.%y')}"
            res[(w, d)] = label
    return res

class LeftModel(QAbstractTableModel):
    def __init__(self, dc: DataController):
        super().__init__()
        self.dc = dc
        self.day_dates = compute_day_dates(self.dc.settings.time)
        self.dc.dataChanged.connect(self._recalc)
        self._recalc()

    def _recalc(self):
        self.beginResetModel()
        self.day_dates = compute_day_dates(self.dc.settings.time)
        t = self.dc.settings.time
        self.rows = []
        for w in WEEKS:
            for d in range(5):
                for s in range(t.n_slots):
                    self.rows.append((w, d, s))
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return len(self.rows)

    def columnCount(self, parent=QModelIndex()):
        return 2

    def headerData(self, section, orientation, role):
        if role == Qt.DisplayRole and orientation == Qt.Horizontal:
            return ["Tag", "Zeit"][section]
        return None

    def data(self, index, role):
        if not index.isValid():
            return None
        w, d, s = self.rows[index.row()]
        t = self.dc.settings.time

        if role == Qt.DisplayRole:
            if index.column() == 0:
                if s == 0:
                    return self.day_dates.get((w, d), DAYS[d])
                return ""
            if index.column() == 1:
                try:
                    hh, mm = [int(x) for x in t.start_time.split(":")]
                except Exception:
                    hh, mm = 8, 0
                begin_min = hh*60 + mm + s*(t.slot_len_min + t.break_len_min)
                return f"{begin_min//60:02d}:{begin_min%60:02d}"
        return None

class RightModel(QAbstractTableModel):
    dropped = Signal(int, int, int, str)  # (row, col, exam_idx, reason)
    current_drag_exam_idx: Optional[int] = None  # für Hover-Färbung
    PARKING_ROOM_NAME = "Kein Raum zugewiesen"
    # Subindex der im Parkplatz angeklickten Kachel fr den aktuellen Drag
    current_drag_from_subindex: Optional[int] = None
    current_drag_block: Optional[Dict[str, Any]] = None


    def __init__(self, dc: DataController):
        super().__init__()
        self.dc = dc
        self.dc.dataChanged.connect(self._recalc)
        self._recalc()

    def _recalc(self):
        self.beginResetModel()
        self.student_name_collisions = _global_student_name_collisions(
            tuple((exam.Schueler or "").strip() for exam in self.dc.exams)
        )
        t = self.dc.settings.time
        self.rows = []
        for w in WEEKS:
            for d in range(5):
                for s in range(t.n_slots):
                    self.rows.append((w, d, s))
        
        # Basis-Räume aus Settings
        self.rooms = list(self.dc.settings.rooms or [""])

        # cell_map: fr echte Rume 1:1 Belegung        
        self.cell_map: Dict[Tuple[int,int,int,str], Any] = {}
        for w, d, s in self.rows:
            for r in self.rooms:
                self.cell_map[(w,d,s,r)] = None
        
        for it in self.dc.schedule:
            if it.Woche is None or it.Tag is None or it.SlotIndex is None:
                continue
            w = int(it.Woche); d = DAY_INDEX.get(str(it.Tag), None); s = int(it.SlotIndex)
            if d is None:
                continue
            room = it.Raum if (it.Raum is not None and it.Raum != "") else ""
            if room == "":
                # Im separaten Parkplatz-View dargestellt; hier nicht anzeigen
                continue
            key = (w, d, s, room)
            if key in self.cell_map:
                self.cell_map[key] = it.ExamIdx
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return len(self.rows)

    def columnCount(self, parent=QModelIndex()):
        return max(1, len(self.rooms))

    def headerData(self, section, orientation, role):
        if role == Qt.DisplayRole and orientation == Qt.Horizontal:
            return self.rooms[section] if 0 <= section < len(self.rooms) else ""
        return None

    def flags(self, index: QModelIndex):
        if not index.isValid():
            return Qt.NoItemFlags
        fl = Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsDropEnabled
        w, d, s = self.rows[index.row()]
        room = self.rooms[index.column()]
        val = self.cell_map.get((w, d, s, room))
        # Drag erlaubt, wenn in echtem Raum belegt
        if val is not None:
            fl |= Qt.ItemIsDragEnabled
        return fl

    def mimeTypes(self):
        return ["application/x-kollo-exam"]

    def mimeData(self, indexes):
        md = QMimeData()
        selected = []
        for idx in indexes:
            if idx.isValid() and 0 <= idx.row() < len(self.rows) and 0 <= idx.column() < len(self.rooms):
                w, d, s = self.rows[idx.row()]
                room = self.rooms[idx.column()]
                exam_idx = self.cell_map.get((w, d, s, room))
                if exam_idx is not None:
                    selected.append({"ExamIdx": exam_idx, "from": (w, d, s, room)})
        if selected:
            anchor = next((item for item in selected if item["ExamIdx"] == RightModel.current_drag_exam_idx), selected[0])
            payload = {"ExamIdx": anchor["ExamIdx"], "from": anchor["from"], "block": selected}
            md.setData("application/x-kollo-exam", QByteArray(json.dumps(payload).encode("utf-8")))
            RightModel.current_drag_exam_idx = anchor["ExamIdx"]
            RightModel.current_drag_block = payload
        return md

    def supportedDropActions(self):
        return Qt.MoveAction

    def canDropMimeData(self, data, action, row, col, parent):
        return data.hasFormat("application/x-kollo-exam")

    def dropMimeData(self, data, action, row, col, parent):
        if not data.hasFormat("application/x-kollo-exam"):
            return False
        try:
            payload = json.loads(bytes(data.data("application/x-kollo-exam")).decode("utf-8"))
            ex_idx = payload["ExamIdx"]
            block = payload.get("block") or [{"ExamIdx": ex_idx, "from": payload.get("from")}]

            # Fallback: wenn row/col -1 sind, parent benutzen
            if row < 0 or col < 0:
                if parent and parent.isValid():
                    row = parent.row()
                    col = parent.column()
                else:
                    return False

            # Schutz: Indexgrenzen
            if not (0 <= row < len(self.rows)) or not (0 <= col < len(self.rooms)):
                return False

            to_w, to_d, to_s = self.rows[row]
            to_room = self.rooms[col]

            if payload.get("from") == ["PARKING"] and not payload.get("block"):
                block_ids = [ex_idx]
                is_block_move = False
                destinations = [(ex_idx, to_s)]
            else:
                # Nur ein markierter, zusammenhängender Block desselben Raum-Tages darf gemeinsam wandern.
                starts = [entry for entry in block if isinstance(entry.get("from"), (list, tuple)) and len(entry["from"]) == 4]
                if len(starts) != len(block) or not starts:
                    return False
                source_week, source_day, source_room = starts[0]["from"][0], starts[0]["from"][1], starts[0]["from"][3]
                if any(entry["from"][0] != source_week or entry["from"][1] != source_day or entry["from"][3] != source_room for entry in starts):
                    self.dropped.emit(row, col, ex_idx, "Markierte Prüfungen müssen aus demselben Raum-Tagesblock stammen")
                    return False
                block_ids = [entry["ExamIdx"] for entry in starts]
                is_block_move = len(block_ids) > 1
                if ex_idx not in block_ids:
                    return False
                source_slots = [int(entry["from"][2]) for entry in starts]
                if is_block_move and (len(set(source_slots)) != len(source_slots) or sorted(source_slots) != list(range(min(source_slots), max(source_slots) + 1))):
                    self.dropped.emit(row, col, ex_idx, "Markierte Prüfungen müssen zusammenhängend sein")
                    return False
                if is_block_move and (to_w, to_d) != (source_week, source_day):
                    self.dropped.emit(row, col, ex_idx, "Verschieben ist nur innerhalb derselben Woche und desselben Tages möglich")
                    return False
                anchor_slot = int(next(entry["from"][2] for entry in starts if entry["ExamIdx"] == ex_idx))
                slot_delta = int(to_s) - anchor_slot
                destinations = [
                    (entry["ExamIdx"], int(entry["from"][2]) + slot_delta if is_block_move else int(to_s))
                    for entry in starts
                ]
            if any(slot < 0 or slot >= self.dc.settings.time.n_slots for _, slot in destinations):
                return False
            for moving_id, target_slot in destinations:
                occupied = self.cell_map.get((to_w, to_d, target_slot, to_room))
                if occupied is not None and occupied not in block_ids:
                    self.dropped.emit(row, col, ex_idx, "Nicht möglich: Ziel-Slot ist bereits belegt")
                    return False

            # Bestehende Regeln färben Ziele live; beim Drop blockiert ausschließlich Raumbelegung.
            ok, hard_reason, soft_reasons = self._check_move(
                ex_idx, to_w, to_d, to_s, to_room, ignore_exam_ids=set(block_ids), destinations=destinations
            )

            before_states = {}
            after_states = {}
            did = False
            for it in self.dc.schedule:
                if it.ExamIdx in block_ids:
                    before_states[it.ExamIdx] = {"Woche": it.Woche, "Tag": it.Tag, "SlotIndex": it.SlotIndex, "Raum": it.Raum}
                    target_slot = next(slot for moving_id, slot in destinations if moving_id == it.ExamIdx)
                    it.Woche, it.Tag, it.SlotIndex, it.Raum = to_w, DAYS[to_d], target_slot, to_room
                    self.dc.recompute_item_time(it)
                    after_states[it.ExamIdx] = {"Woche": it.Woche, "Tag": it.Tag, "SlotIndex": it.SlotIndex, "Raum": it.Raum}
                    did = True

            self._recalc()
            self.layoutChanged.emit()
            # Nach Setzen: globale Konflikte berechnen und Views aktualisieren
            self.dc.evaluate_conflicts()
            # Faire Tagesverteilung neu bewerten
            try:
                self.dc.evaluate_fair_day_distribution()
            except Exception:
                pass
            self.dc.dataChanged.emit()

            # Undo/Redo: Move als Command erfassen (auch wenn Herkunft PARKING war)
            try:
                # Helper: Zustand eines Items im aktuellen Plan
                if before_states != after_states:
                    self.dc.push_command(MoveExamsCommand(before_states, after_states))
            except Exception:
                pass

            if did:
                # Statusmeldung auf Basis der Prüfergebnisse
                if not is_block_move:
                    state = self.dc.conflict_map.get(ex_idx)
                    rule_messages = list(dict.fromkeys(state[1])) if state else []
                    if rule_messages:
                        self.dropped.emit(row, col, ex_idx, "Plaziert (Hinweis: " + "; ".join(rule_messages) + ")")
                    else:
                        self.dropped.emit(row, col, ex_idx, "Plaziert")
                elif soft_reasons:
                    self.dropped.emit(row, col, ex_idx, "Plaziert (Hinweis: " + "; ".join(soft_reasons) + ")")
                else:
                    self.dropped.emit(row, col, ex_idx, "Plaziert")
                return True
            else:
                self.dropped.emit(row, col, ex_idx, "Keine Änderung vorgenommen")
                return False
        except Exception as e:
            self.dropped.emit(row if row >= 0 else 0, col if col >= 0 else 0, -1, f"Fehler beim Verschieben: {e}")
            return False
        finally:
            RightModel.current_drag_exam_idx = None
            RightModel.current_drag_from_subindex = None
            RightModel.current_drag_block = None

    def data(self, index, role):
        if not index.isValid():
            return None
        w, d, s = self.rows[index.row()]
        room = self.rooms[index.column()]
        cell = self.cell_map.get((w, d, s, room))

        if role == Qt.BackgroundRole:
            # Permanente Konfliktfrbung: falls Item geplant ist
            if room is not None and room != "" and cell is not None:
                # Temporre violette Hervorhebung hat Vorrang vor Konflikt-/Hoverfarben
                if self._is_highlighted(cell):
                    return COLOR_HIGHLIGHT_VIOLET
                state = self.dc.conflict_map.get(cell)
                if state:
                    level, msgs = state
                    if level == "hard":
                        return COLOR_HARD_FORBIDDEN
                    if level == "soft":
                        # Sonderfall: Start-im-2.-Slot als hellgelb hervorheben
                        if PREFERRED_SLOT_WARNING in msgs and not has_subject_quota_warning(msgs):
                            return COLOR_SOFT_SECOND_SLOT
                    return COLOR_SOFT_WARN
                # Keine Konfliktfarbe aktiv: ggf. faire Tagesverteilung einfärben
                try:
                    if getattr(self.dc, "fair_day_map", None) and self.dc.fair_day_map.get(cell, False):
                        return COLOR_FAIR_DISTRIBUTION
                except Exception:
                    pass

            drag_idx = RightModel.current_drag_exam_idx
            if drag_idx is not None:
                # Temporäre violette Hervorhebung hat Vorrang (auch im Hover)
                if cell is not None and self._is_highlighted(cell):
                    return COLOR_HIGHLIGHT_VIOLET

                drag_block = RightModel.current_drag_block or {}
                origin = drag_block.get("from")
                if origin and len(drag_block.get("block", [])) > 1 and (w, d) != (origin[0], origin[1]):
                    return COLOR_HARD_FORBIDDEN
                destinations = None
                if origin and len(drag_block.get("block", [])) > 1:
                    delta = s - int(origin[2])
                    destinations = [(entry["ExamIdx"], int(entry["from"][2]) + delta)
                                    for entry in drag_block["block"]]
                    ids = {exam_id for exam_id, _ in destinations}
                    for _, target_slot in destinations:
                        if target_slot < 0 or target_slot >= self.dc.settings.time.n_slots:
                            return COLOR_HARD_FORBIDDEN
                        occupied = self.cell_map.get((w, d, target_slot, room))
                        if occupied is not None and occupied not in ids:
                            return COLOR_HARD_FORBIDDEN
                ok, hard_reason, soft_reasons = self._check_move(
                    drag_idx, w, d, s, room,
                    ignore_exam_ids={entry["ExamIdx"] for entry in drag_block.get("block", [])},
                    destinations=destinations,
                )
                if not ok and hard_reason:
                    return COLOR_HARD_FORBIDDEN
                elif soft_reasons:
                    # Hover-Farbgebung: gelb bei Start-im-2.-Slot, sonst orange
                    if PREFERRED_SLOT_WARNING in soft_reasons and not has_subject_quota_warning(soft_reasons):
                        return COLOR_SOFT_SECOND_SLOT
                    return COLOR_SOFT_WARN
                else:
                  return COLOR_ALLOWED
            return COLOR_NORMAL

        if role == Qt.DisplayRole:
            ex_idx = cell
            if ex_idx is None:
                return ""
            ex = self._exam_by_idx(ex_idx)
            if not ex:
                return ""
            line1 = ex.Schueler or ""
            line2 = f"{ex.Pruefer or ''} | {ex.Beisitzer or ''}"
            line3 = ex.Thema or ""
            return f"{line1}\n{line2}\n{line3}"
                        
        if role == Qt.FontRole:
            return FONT_BLOCK

        return None

    def _is_highlighted(self, exam_idx: int) -> bool:
        #Prüft, ob der gegebene Exam-Block gem aktuellem Highlight-Modus gehighlighted werden soll.
        mode = getattr(self.dc, "highlight_mode", None)
        value = getattr(self.dc, "highlight_value", None)
        if not mode or value is None:
            return False
        ex = self._exam_by_idx(exam_idx)
        if not ex:
            return False
        if mode == "pruefer":
            return (ex.Pruefer or "") == value
        if mode == "beisitzer":
            return (ex.Beisitzer or "") == value
        if mode == "schueler":
            return (ex.Schueler or "") == value
        if mode == "fach":
            # extrahiere Buchstabenteil des Fachs und vergleiche lower-case
            # Annahme: Format Zahl+Buchstaben+Zahl, z. B. "3geo2"
            f = (ex.Fach or "")
            m = re.match(r"^\d*([A-Za-z]+)\d*$", f)
            core = m.group(1).lower() if m else re.sub(r"\d+", "", f).lower()
            return core == value
        if mode == "search":
            # UND-Suche über mehrere Felder (case-insensitive Contains, keine Normalisierung beim Fach)
            try:
                return exam_matches_criteria_caseins_contains(ex, value if isinstance(value, dict) else {})
            except Exception:
                return False
        return False

    def _exam_by_idx(self, idx: int) -> Optional[Exam]:
        for ex in self.dc.exams:
            if ex.idx == idx:
                return ex
        return None

    def _check_move(self, exam_idx: int, to_w: int, to_d: int, to_s: int, to_room: str,
                    ignore_exam_ids: Optional[Set[int]] = None,
                    destinations: Optional[List[Tuple[int, int]]] = None) -> Tuple[bool, Optional[str], List[str]]:
        ex = self._exam_by_idx(exam_idx)
        if ex is None:
            return False, "Unbekannte Prüfung", []
        c = self.dc.settings.constraints
        ignore_empty_beisitzer = bool(getattr(c, "ignore_empty_beisitzer", True))


        # Ziel-Slot bereits belegt? (einzige Drop-Blockade)
        if self.cell_map.get((to_w, to_d, to_s, to_room)) is not None:
            occupied_idx = self.cell_map.get((to_w, to_d, to_s, to_room))
            if occupied_idx != exam_idx and occupied_idx not in (ignore_exam_ids or set()):
                return False, "Ziel-Slot ist bereits belegt", []

        # No Exam Days (hart)
        if c.hard_no_exam_days_enabled:
            tok = f"{DAYS[to_d]}{to_w}"
            if tok in (c.no_exam_days or []):
                return False, f"Tag {tok} ist gesperrt", []

        # Unavailability (hart): Prüfer/Beisitzer
        if c.hard_unavailability:
            una = c.unavailability or {}
            if ex.Pruefer in una and f"{DAYS[to_d]}{to_w}" in una[ex.Pruefer]:
                return False, f"Prüfer abwesend ({DAYS[to_d]}{to_w})", []
            if ex.Beisitzer in una and f"{DAYS[to_d]}{to_w}" in una.get(ex.Beisitzer, []):
                return False, f"Beisitzer abwesend ({DAYS[to_d]}{to_w})", []

        # Ressourcen-Konflikte (hart)
        for it in self.dc.schedule:
            if it.Woche == to_w and it.Tag == DAYS[to_d] and it.SlotIndex == to_s and it.ExamIdx != exam_idx and it.ExamIdx not in (ignore_exam_ids or set()):
                other = self._exam_by_idx(it.ExamIdx)
                if other:
                    if other.Schueler == ex.Schueler:
                        return False, "Schülerkonflikt im gleichen Slot", []
                    if other.Pruefer == ex.Pruefer:
                        return False, "Prüferkonflikt im gleichen Slot", []
                    # Beisitzer-Konflikte: leere Beisitzer optional ignorieren
                    ex_b = ex.Beisitzer if ex.Beisitzer is not None else ""
                    ot_b = other.Beisitzer if other.Beisitzer is not None else ""
                    if not ignore_empty_beisitzer or (ex_b != "" and ot_b != ""):
                        if ot_b == ex_b:
                            return False, "Beisitzerkonflikt im gleichen Slot", []
                    # Rollenübergreifend: nur nicht-leere Beisitzer vergleichen, falls Flag aktiv
                    if not ignore_empty_beisitzer:
                        if other.Pruefer == ex_b or ot_b == ex.Pruefer:
                            return False, "Rollenbergreifender Konflikt im gleichen Slot", []
                    else:
                        if (ex_b != "" and other.Pruefer == ex_b) or (ot_b != "" and ot_b == ex.Pruefer):
                            return False, "Rollenbergreifender Konflikt im gleichen Slot", []

        # Pro Schüler/Woche genau 1 (hart), falls aktiviert
        if c.hard_student_one_per_week:
            same_week_count = 0
            for it in self.dc.schedule:
                if it.ExamIdx == exam_idx:
                    continue
                other = self._exam_by_idx(it.ExamIdx)
                if other and other.Schueler == ex.Schueler and it.Woche is not None:
                    if int(it.Woche) == int(to_w):
                        same_week_count += 1
            if same_week_count >= 1:
                return False, f"Schüler hat bereits eine Prüfung in Woche {to_w}", []

        # Mindestabstand gleiche/r Schüler/in (hart)
        if c.hard_min_gap_days_same_student is not None:
            req = int(c.hard_min_gap_days_same_student)
            # 7 Tage pro Woche (inkl. Wochenende), exklusive Zählweise wie im CP-Snippet:
            # Abstand = Anzahl Kalendertage zwischen den Prüfungstagen
            ord_to = (to_w - 1) * 7 + to_d
            for it in self.dc.schedule:
                if it.ExamIdx == exam_idx:
                    continue
                other = self._exam_by_idx(it.ExamIdx)
                if (
                    other
                    and other.Schueler == ex.Schueler
                    and it.Woche is not None
                    and it.Tag is not None
                ):
                    od = (int(it.Woche) - 1) * 7 + DAY_INDEX.get(it.Tag, 0)
                    # Konsistent zu: abs(d1 - d2) >= a
                    if abs(ord_to - od) < req:
                        return False, "Mindestabstand Schüler verletzt", []

        # Kopplungsprüfung mit denselben sortierten Teilblöcken wie im Solver.
        if getattr(c, "hard_grouping_enabled", False) and to_room:
            target_chunk = next(
                (chunk for chunk in grouping_exam_chunks(self.dc.exams, c.grouping_block_size)
                 if any(member.idx == exam_idx for member in chunk)),
                [],
            )
            if len(target_chunk) > 1:
                chunk_ids = {member.idx for member in target_chunk}
                chunk_positions = [(int(to_w), DAYS[to_d], int(to_s), str(to_room))]
                for item in self.dc.schedule:
                    if (
                        item.ExamIdx in chunk_ids
                        and item.ExamIdx != exam_idx
                        and item.Raum not in (None, "")
                        and item.Woche is not None
                        and item.Tag is not None
                        and item.SlotIndex is not None
                    ):
                        chunk_positions.append((
                            int(item.Woche), str(item.Tag), int(item.SlotIndex), str(item.Raum)
                        ))

                if len(chunk_positions) > 1:
                    day_pairs = {(week, day) for week, day, _, _ in chunk_positions}
                    rooms = {room for _, _, _, room in chunk_positions}
                    slots = sorted(slot for _, _, slot, _ in chunk_positions)
                    if len(day_pairs) > 1 or len(rooms) != 1:
                        return False, "Kopplungsblock verletzt (Gruppierung)", []
                    if (
                        len(set(slots)) != len(chunk_positions)
                        or any(slots[i] + 1 != slots[i + 1] for i in range(len(slots) - 1))
                    ):
                        return False, "Kopplungsblock verletzt (Gruppierung)", []

        # Zähle die Einsätze am Ziel und die Prüfungstage nach dem Verschieben.
        placements = destinations or [(exam_idx, to_s)]
        moved_ids = {moving_id for moving_id, _ in placements}
        target_day = (to_w, DAYS[to_d])
        daily_counts = defaultdict(int)
        quota_counts = defaultdict(int)
        for moving_id, slot in placements:
            moving_exam = self._exam_by_idx(moving_id)
            if moving_exam is not None:
                for person in K.exam_staff(moving_exam.Pruefer, moving_exam.Beisitzer):
                    daily_counts[person] += 1
                if c.subject_quotas:
                    subject = K.subject_core(moving_exam.Fach)
                    if subject in c.subject_quotas:
                        quota_counts[to_w, to_d, slot, subject] += 1
        days_by_person = {person: {target_day} for person in daily_counts}
        check_day_limit = c.hard_max_days_per_teacher_enabled and c.hard_max_days_per_teacher_K is not None
        for it in self.dc.schedule:
            if it.ExamIdx in moved_ids or not it.Raum or it.Woche is None or it.Tag not in DAYS or it.SlotIndex is None:
                continue
            day = (int(it.Woche), it.Tag)
            if day != target_day and not check_day_limit:
                continue
            other = self._exam_by_idx(it.ExamIdx)
            if other is None:
                continue
            if quota_counts and day == target_day:
                key = (to_w, to_d, int(it.SlotIndex), K.subject_core(other.Fach))
                if key in quota_counts:
                    quota_counts[key] += 1
            for person in K.exam_staff(other.Pruefer, other.Beisitzer).intersection(days_by_person):
                days_by_person[person].add(day)
                if day == target_day:
                    daily_counts[person] += 1

        soft = [
            f"{SUBJECT_QUOTA_WARNING} ({subject}, Slot {slot + 1})"
            for _, _, slot, subject in sorted(K.subject_quota_overages(quota_counts, c.subject_quotas))
        ]
        for person in sorted(daily_counts):
            if check_day_limit:
                limit = c.max_days_by_teacher.get(person, c.hard_max_days_per_teacher_K)
                if len(days_by_person[person]) > limit:
                    return False, f"{person}: maximale Zahl an Prüfungstagen überschritten (>{limit})", []
            limit = c.max_per_day_by_teacher.get(person, c.default_max_per_day)
            if daily_counts[person] > limit:
                soft.append(f"{person}: maximale Prüfungen pro Tag überschritten (>{limit})")
        
        # Start im 2. Slot (weich)
        if c.soft_prefer_second_slot_start:
            moved_exams = {}
            for moving_id, slot in placements:
                moving_exam = self._exam_by_idx(moving_id)
                if moving_exam is not None:
                    moved_exams[slot] = moving_exam

            for slot, moving_exam in moved_exams.items():
                previous_exam = moved_exams.get(slot - 1)
                if previous_exam is None:
                    previous_id = self.cell_map.get((to_w, to_d, slot - 1, to_room))
                    if previous_id is not None and previous_id not in moved_ids:
                        previous_exam = self._exam_by_idx(previous_id)
                previous_subject = K.subject_core(previous_exam.Fach) if previous_exam is not None else None
                if starts_outside_preferred_slot(slot, moving_exam, previous_subject, c, daily_counts):
                    soft.append(PREFERRED_SLOT_WARNING)
                    break

        # gewünschter Abstand gleiche/r Schüler/in (weich)
        if c.soft_desired_gap_days_same_student is not None:
            desired = int(c.soft_desired_gap_days_same_student)
            # 7 Tage pro Woche (inkl. Wochenende), exklusive Zählweise
            ord_to = (to_w - 1) * 7 + to_d
            for it in self.dc.schedule:
                if it.ExamIdx == exam_idx:
                    continue
                other = self._exam_by_idx(it.ExamIdx)
                if other and other.Schueler == ex.Schueler and it.Woche is not None and it.Tag is not None:
                    od = (int(it.Woche) - 1) * 7 + DAY_INDEX.get(it.Tag, 0)
                    if abs(ord_to - od) < desired:
                        soft.append("geringer Schülerabstand")
                        break

        return True, None, soft

# -------------------------
# Delegates
# -------------------------
class LeftDelegate(QStyledItemDelegate):
    def __init__(self, dc: DataController, parent=None):
        super().__init__(parent)
        self.dc = dc
        self.font = FONT_DEFAULT

    def paint(self, painter: QPainter, option: QStyleOptionViewItem, index: QModelIndex):
        painter.save()
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        opt.font = self.font
        painter.fillRect(opt.rect, QColor(250, 250, 250) if index.column() == 0 else QColor(255, 255, 255))
        painter.setFont(self.font)
        painter.setPen(Qt.black)
        text = index.data(Qt.DisplayRole) or ""
        painter.drawText(opt.rect.adjusted(6, 0, -6, 0), Qt.AlignVCenter | (Qt.AlignHCenter if index.column() == 0 else Qt.AlignLeft), text)
        model: LeftModel = index.model()
        if model and hasattr(model, "rows") and 0 <= index.row() < len(model.rows):
            w, d, s = model.rows[index.row()]
            if s == self.dc.settings.time.n_slots - 1:
                y = opt.rect.bottom()
                painter.setPen(QColor(0, 0, 0))
                painter.drawLine(opt.rect.left(), y, opt.rect.right(), y)
        painter.restore()

class RightDelegate(QStyledItemDelegate):
    def __init__(self, dc: DataController, parent=None):
        super().__init__(parent)
        self.dc = dc
        self.font = FONT_BLOCK

    def paint(self, painter: QPainter, option: QStyleOptionViewItem, index: QModelIndex):
        painter.save()
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        model: RightModel = index.model()
        drag_block = RightModel.current_drag_block or {}
        dragged_ids = {entry.get("ExamIdx") for entry in drag_block.get("block", [])}
        cell_exam_idx = None
        if hasattr(model, "rows") and hasattr(model, "rooms") and index.isValid():
            w, d, s = model.rows[index.row()]
            room = model.rooms[index.column()]
            cell_exam_idx = model.cell_map.get((w, d, s, room))
        if cell_exam_idx in dragged_ids:
            # Der aktuell gegriffene Slot bleibt klar sichtbar; die übrigen
            # markierten Prüfungen treten während des Ziehens zurück.
            opacity = 1.0 if cell_exam_idx == RightModel.current_drag_exam_idx else 0.10
            painter.setOpacity(opacity)
        bg = index.data(Qt.BackgroundRole)
        if isinstance(bg, QColor):
            painter.fillRect(opt.rect, bg)
            if bg == COLOR_ALLOWED:
                pen = painter.pen()
                pen.setColor(QColor(80, 160, 80))
                pen.setWidth(2)
                painter.setPen(pen)
                painter.drawRect(opt.rect.adjusted(1, 1, -1, -1))
        else:
            painter.fillRect(opt.rect, COLOR_NORMAL)

        painter.setOpacity(1.0)
        painter.setFont(self.font)
        painter.setPen(Qt.black)
        if not hasattr(model, "rows") or not hasattr(model, "rooms") or not index.isValid():
            painter.restore()
            return
        w, d, s = model.rows[index.row()]
        room = model.rooms[index.column()]

        # Raum-Zellen zeichnen; der Schülername bleibt Teil derselben Zelle.
        _draw_exam_block(
            painter,
            opt.rect,
            index.data(Qt.DisplayRole) or "",
            getattr(model, "student_name_collisions", frozenset()),
        )

        # Abschlusslinie nach letztem Slot eines Tages
        try:
            if s == self.dc.settings.time.n_slots - 1:
                y = opt.rect.bottom()
                pen = painter.pen()
                pen.setColor(QColor(0, 0, 0))
                pen.setWidth(1)
                painter.setPen(pen)
                painter.drawLine(opt.rect.left(), y, opt.rect.right(), y)
        except Exception:
            pass

        # Der Delegate zeichnet den Zellinhalt selbst und übermalt damit den
        # standardmäßigen Qt-Auswahlhintergrund. Auswahl deshalb sichtbar umranden.
        if opt.state & QStyle.State_Selected:
            pen = painter.pen()
            pen.setColor(QColor(0, 105, 210))
            pen.setWidth(3)
            painter.setPen(pen)
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(opt.rect.adjusted(2, 2, -2, -2))
        painter.restore()

#-------------------------
# Parkplatz-Model und -Delegate (eigene View)
# -------------------------
class ParkingModel(QAbstractTableModel):
    """
    Globale, durchgängige Parkplatz-Ansicht:
    - 1 Spalte, beliebig viele Zeilen
    - Zeigt alle ScheduleItems mit Raum == "" (leer) als Kacheln
    - Drag erlaubt (herausziehen), Drop erlaubt (zurück parken), aber kein Re-Sortieren erzwungen
    - Drop in Parkplatz: keine Prüfungen (immer okay)
    """
    dropped = Signal(str)  # status message

    COLS = 1

    def __init__(self, dc: DataController):
        super().__init__()
        self.dc = dc
        self.dc.dataChanged.connect(self._recalc)
        self.items: List[int] = []  # Liste ExamIdx im Parkplatz
        self._recalc()

    def _recalc(self):
        self.beginResetModel()
        self.student_name_collisions = _global_student_name_collisions(
            tuple((exam.Schueler or "").strip() for exam in self.dc.exams)
        )
        self.items = [it.ExamIdx for it in self.dc.schedule if (it.Raum is None or it.Raum == "")]
        # Anzahl Zeilen: deckt alle Items ab
        self._rows = (len(self.items) + self.COLS - 1) // self.COLS if self.items else 0
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return self._rows

    def columnCount(self, parent=QModelIndex()):
        return self.COLS

    def headerData(self, section, orientation, role):
        if role == Qt.DisplayRole and orientation == Qt.Horizontal:
            return "Ablage"
        return None

    def index_to_item(self, row: int, col: int) -> Optional[int]:
        idx = row * self.COLS + col
        if 0 <= idx < len(self.items):
            return self.items[idx]
        return None

    def flags(self, index: QModelIndex):
        fl = Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsDropEnabled
        ex_idx = self.index_to_item(index.row(), index.column())
        if ex_idx is not None:
            fl |= Qt.ItemIsDragEnabled
        return fl

    def mimeTypes(self):
        return ["application/x-kollo-exam"]

    def mimeData(self, indexes):
        md = QMimeData()
        # Eine Kachel ziehen
        for idx in indexes:
            if not idx.isValid():
                continue
            ex_idx = self.index_to_item(idx.row(), idx.column())
            if ex_idx is None:
                continue
            # Herkunft "PARKING" kennzeichnen
            payload = {"ExamIdx": ex_idx, "from": ("PARKING",)}
            md.setData("application/x-kollo-exam", QByteArray(json.dumps(payload).encode("utf-8")))
            RightModel.current_drag_exam_idx = ex_idx
            break
        return md

    def supportedDropActions(self):
        return Qt.MoveAction

    def canDropMimeData(self, data, action, row, col, parent):
        return data.hasFormat("application/x-kollo-exam")

    def dropMimeData(self, data, action, row, col, parent):
        if not data.hasFormat("application/x-kollo-exam"):
            return False
        try:
            payload = json.loads(bytes(data.data("application/x-kollo-exam")).decode("utf-8"))
            ex_idx = payload.get("ExamIdx")
            if ex_idx is None:
                return False
            # Drop in Parkplatz ist immer erlaubt. Wir setzen Raum = "".
            did = False
            # Undo: BEFORE-State aus aktuellem Plan ermitteln
            def find_item_state(dc: DataController, exam_idx: int) -> Dict[str, Any]:
                for it in dc.schedule:
                    if it.ExamIdx == exam_idx:
                        return {
                            "Woche": it.Woche, "Tag": it.Tag, "SlotIndex": it.SlotIndex,
                            "Uhrzeit": getattr(it, "Uhrzeit", None), "Raum": it.Raum
                        }
                return {"Woche": None, "Tag": None, "SlotIndex": None, "Uhrzeit": None, "Raum": ""}
            before_state = find_item_state(self.dc, ex_idx)
            
            for it in self.dc.schedule:
                if it.ExamIdx == ex_idx:
                    # Punkt 3: Im Parkplatz darf kein Slot/Tag/Woche/Uhrzeit belegt bleiben
                    it.Raum = ""
                    it.Woche = None
                    it.Tag = None
                    it.SlotIndex = None
                    # Uhrzeit konsistent auf None setzen
                    self.dc.recompute_item_time(it)  # setzt auf None bei fehlenden Indizes
                    did = True
                    break
            if did:
                # AFTER-State: Parkplatz-Zustand
                after_state = {"Woche": None, "Tag": None, "SlotIndex": None, "Uhrzeit": None, "Raum": ""}
                # Zuerst globale Konflikte neu bewerten, dann Modelle/View aktualisieren
                self.dc.evaluate_conflicts()
                try:
                    self.dc.evaluate_fair_day_distribution()
                except Exception:
                    pass
                self._recalc()
                self.layoutChanged.emit()
                self.dc.dataChanged.emit()
                # Undo/Redo: MoveCommand pushen
                try:
                    if before_state != after_state:
                        self.dc.push_command(MoveExamCommand(ex_idx, before_state, after_state))
                    self.dc.uiRefreshRequested.emit()  # neu: UI soll Actions/Views sofort aktualisieren
                except Exception:
                    pass
                self.dropped.emit("In Parkplatz verschoben")
                return True
            return False
        except Exception as e:
            self.dropped.emit(f"Fehler beim Parken: {e}")
            return False
        finally:
            RightModel.current_drag_exam_idx = None

    def data(self, index, role):
        if not index.isValid():
            return None
        ex_idx = self.index_to_item(index.row(), index.column())
        if ex_idx is None:
            return None
            
        if role == Qt.BackgroundRole:
            # Temporäre violette Hervorhebung hat Vorrang
            if self._is_highlighted(ex_idx):
                return COLOR_HIGHLIGHT_VIOLET
            return COLOR_NORMAL
            
        if role == Qt.DisplayRole:
            ex = None
            for e in self.dc.exams:
                if e.idx == ex_idx:
                    ex = e
                    break
            if not ex:
                return ""
            line1 = ex.Schueler or ""
            line2 = f"{ex.Pruefer or ''} | {ex.Beisitzer or ''}"
            line3 = ex.Thema or ""
            return f"{line1}\n{line2}\n{line3}"
        if role == Qt.FontRole:
            return FONT_BLOCK
        return None

    def _is_highlighted(self, exam_idx: int) -> bool:
        mode = getattr(self.dc, "highlight_mode", None)
        value = getattr(self.dc, "highlight_value", None)
        if not mode or value is None:
            return False
        # Exam-Daten ermitteln
        ex = next((e for e in self.dc.exams if e.idx == exam_idx), None)
        if not ex:
            return False
        if mode == "pruefer":
            return (ex.Pruefer or "") == value
        if mode == "beisitzer":
            return (ex.Beisitzer or "") == value
        if mode == "schueler":
            return (ex.Schueler or "") == value
        if mode == "fach":
            f = (ex.Fach or "")
            m = re.match(r"^\d*([A-Za-z]+)\d*$", f)
            core = m.group(1).lower() if m else re.sub(r"\d+", "", f).lower()
            return core == value
        return False
        
class ParkingDelegate(QStyledItemDelegate):
    def __init__(self, dc: DataController, parent=None):
        super().__init__(parent)
        self.dc = dc
        self.font = FONT_BLOCK

    def paint(self, painter: QPainter, option: QStyleOptionViewItem, index: QModelIndex):
        painter.save()
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        # Hintergrund aus Model übernehmen (inkl. Highlight-Farbe)
        bg = index.data(Qt.BackgroundRole)
        if isinstance(bg, QColor):
            painter.fillRect(opt.rect, bg)
            # Optionaler grüner Rahmen wie im RightDelegate bei "erlaubt"
            if bg == COLOR_ALLOWED:
                pen = painter.pen()
                pen.setColor(QColor(80, 160, 80))
                pen.setWidth(2)
                painter.setPen(pen)
                painter.drawRect(opt.rect.adjusted(1, 1, -1, -1))
        else:
            painter.fillRect(opt.rect, COLOR_NORMAL)

        # Kachelrahmen
        pen = painter.pen()
        pen.setColor(QColor(120, 120, 120))
        pen.setWidth(1)
        painter.setPen(pen)
        painter.drawRect(opt.rect.adjusted(1, 1, -1, -1))

        # Text: nur der Schülername wird bei Platzbedarf angepasst.
        _draw_exam_block(
            painter,
            opt.rect,
            index.data(Qt.DisplayRole) or "",
            getattr(index.model(), "student_name_collisions", frozenset()),
        )

        # Keine Tagesabschlusslinie im Parkplatz
        painter.restore()

    def sizeHint(self, option: QStyleOptionViewItem, index: QModelIndex):
        # gleiche Höhe wie in der rechten Tabelle, damit 3 Zeilen sauber passen
        return QSize(option.rect.width(), BLOCK_HEIGHT_MAX)
            
# -------------------------
# Solver-Worker für Thread
# -------------------------
class SolverWorker(QObject):
    finished = Signal(object, object)  # (schedule_rows, status)
    error = Signal(str)

    def __init__(self, dc: DataController):
        super().__init__()
        self.dc = dc

    def run(self):
        try:
            schedule_rows, status = self.dc.run_solver_background()
            self.finished.emit(schedule_rows, status)
        except Exception as e:
            self.error.emit(f"{e}\n{traceback.format_exc()}")


class AnalysisWorker(QObject):
    progress = Signal(int, str)
    finished = Signal(object)

    def __init__(self, inputs):
        super().__init__()
        self.inputs = inputs

    @Slot()
    def run(self):
        try:
            report = K.analyze_feasibility(*self.inputs, progress=self.progress.emit)
        except Exception as error:
            report = {"summary": "Die Analyse wurde durch einen Fehler beendet.",
                      "findings": [str(error) or type(error).__name__]}
        self.finished.emit(report)


class AnalysisDialog(QDialog):
    def __init__(self, parent, inputs):
        super().__init__(parent)
        self.setWindowTitle("Machbarkeitsanalyse")
        self.resize(540, 340)
        layout = QVBoxLayout(self)
        self.phase = QLabel("0 % · Analyse wird gestartet", self)
        self.phase.setWordWrap(True)
        self.phase.setTextFormat(Qt.PlainText)
        layout.addWidget(self.phase)
        self.progress = QProgressBar(self)
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setTextVisible(False)
        layout.addWidget(self.progress)
        self.details = QPlainTextEdit(self)
        self.details.setReadOnly(True)
        layout.addWidget(self.details)
        self.buttons = QDialogButtonBox(QDialogButtonBox.Close, self)
        self.buttons.setEnabled(False)
        self.buttons.rejected.connect(self.reject)
        layout.addWidget(self.buttons)

        self.thread = QThread(self)
        self.worker = AnalysisWorker(inputs)
        self.worker.moveToThread(self.thread)
        self.thread.started.connect(self.worker.run)
        self.worker.progress.connect(self._progress_changed)
        self.worker.finished.connect(self._show_result)
        self.worker.finished.connect(self.thread.quit)
        self.thread.finished.connect(self.worker.deleteLater)
        self.thread.finished.connect(self._enable_close)
        self.thread.start()

    @Slot(int, str)
    def _progress_changed(self, percent, phase):
        self.progress.setValue(percent)
        self.phase.setText(f"{percent} % · {phase}")

    @Slot(object)
    def _show_result(self, report):
        self.progress.setValue(100)
        self.progress.setTextVisible(True)
        self.phase.setText(report["summary"])
        sections = []
        for key, title in (("findings", "Engpässe und Hinweise"), ("suggestions", "Vorschläge")):
            if report.get(key):
                sections.append(title + "\n" + "\n".join(f"• {line}" for line in report[key]))
        self.details.setPlainText("\n\n".join(sections))
        self.details.setVisible(bool(sections))
        if not sections:
            self.resize(self.width(), self.sizeHint().height())

    @Slot()
    def _enable_close(self):
        self.buttons.setEnabled(True)

    def reject(self):
        if not self.thread.isRunning():
            super().reject()


class ExportPlanOptionsDialog(QDialog):
        def __init__(self, parent=None, settings=None):
            super().__init__(parent)
            self.setWindowTitle("Export-Optionen")
            lay = QVBoxLayout(self)
            self.cb_teacher = QCheckBox("Plan für Lehrer", self)
            self.cb_teacher.setChecked(True)
            self.cb_students = QCheckBox("Plan für Schüler", self)
            self.cb_cleaning = QCheckBox("Plan für Reinigungspersonal", self)
            lay.addWidget(self.cb_teacher)
            lay.addWidget(self.cb_students)
            self.edit_students_note = QLineEdit(self)
            self.edit_students_note.setPlaceholderText("Text unter der Tagestabelle (ersetzt 'Vorbereitungsraum: <Raum>')")
            # Vorbelegen aus den planspezifischen Settings (falls vorhanden)
            try:
                if settings is not None and getattr(settings, "students_note_text", None):
                    self.edit_students_note.setText(settings.students_note_text or "")
            except Exception:
                pass
            lay.addWidget(self.edit_students_note)
            lay.addWidget(self.cb_cleaning)
            btn_box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel, self)
            btn_box.accepted.connect(self.accept)
            btn_box.rejected.connect(self.reject)
            lay.addWidget(btn_box)

        def teacherChecked(self) -> bool:
            return self.cb_teacher.isChecked()

        def studentsChecked(self) -> bool:
            return self.cb_students.isChecked()

        def cleaningChecked(self) -> bool:
            return self.cb_cleaning.isChecked()

        def studentsNoteText(self) -> str:
            return (self.edit_students_note.text() or "").strip()

# -------------------------
# Hauptfenster
# -------------------------
class DragTableView(QTableView):
    """Beendet die Livevorschau auch dann, wenn Qt keinen Drop ans Modell weitergibt."""

    def startDrag(self, supportedActions):
        try:
            super().startDrag(supportedActions)
        finally:
            RightModel.current_drag_exam_idx = None
            RightModel.current_drag_from_subindex = None
            RightModel.current_drag_block = None
            self.model().dc.uiRefreshRequested.emit()


class RightTableView(DragTableView):
    """Keep range selections intact and record the cell used to drag the block."""
    def startDrag(self, supportedActions):
        current = self.currentIndex()
        if current.isValid() and not self.selectionModel().isSelected(current):
            self.selectionModel().setCurrentIndex(
                current, QItemSelectionModel.ClearAndSelect
            )
        if current.isValid() and isinstance(self.model(), RightModel):
            week, day, slot = self.model().rows[current.row()]
            room = self.model().rooms[current.column()]
            RightModel.current_drag_exam_idx = self.model().cell_map.get((week, day, slot, room))
        super().startDrag(supportedActions)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("KoPlaS - Kolloquium-Planungs-System")
        self.resize(QGuiApplication.primaryScreen().availableGeometry().size())
        self.showMaximized()

        self.dc = DataController()
        self._solver_pending = False
        self.dc.logMessage.connect(self.on_log)
        self.dc.statusMessage.connect(self.on_status)

        # Neu: Undo/Redo-Action-State und UI-Refresh zentral aktualisieren
        self.dc.actionStateChanged.connect(self._update_undo_redo_actions)
        self.dc.uiRefreshRequested.connect(self._update_undo_redo_actions)
        # auf einen UI-Refresh nach Parking-Drops zusätzlich mit sanftem Refresh reagieren
        self.dc.uiRefreshRequested.connect(lambda: (self.rightView.viewport().update(), self.parkingView.viewport().update()))
        # Live-Update der Lehrkräftebelastung im geöffneten Dialog nach Settings-Änderung
        self.dc.dataChanged.connect(self._maybe_refresh_teachers_dialog)

        # Menü/Status
        self._build_menu()
        sb = QStatusBar()
        self.setStatusBar(sb)
        self.status_label = QLabel("Bereit")
        # Linkes Status-Label als normales Widget, damit showMessage weiterhin sichtbar bleibt
        self.statusBar().addWidget(self.status_label)
        # Optional: kleinere Mindestbreite fr das linke Label
        self.status_label.setMinimumWidth(120)
        # Rechter Bereich: Zuerst Zählungs-Label, dann Dateiname (beide rechtsbndig)
        self.count_label = QLabel("")
        self.count_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.statusBar().addPermanentWidget(self.count_label)
        self.file_label = QLabel("")
        self.file_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.statusBar().addPermanentWidget(self.file_label)
        
        # Initial: Undo/Redo-Actions dem aktuellen Stack-Zustand anpassen
        # (falls bereits Kommandos geladen wurden)
        self._update_undo_redo_actions()
        
        # Initial: Dateiname-Label entsprechend dem aktuellen Zustand
        self._update_file_label()
        # Initial: Zählung setzen
        self._update_day_counts_label()
        
        # Optional: Placebo-Startmeldung
        #self.statusBar().showMessage("Bereit", 2000)
        
        # Hauptbereich
        central = QWidget()
        lay = QHBoxLayout(central)
        splitter = QSplitter(Qt.Horizontal)
        self.splitter = splitter

        self.leftView = QTableView()
        # Linke Tabelle: Zeilenhöhe fix wie rechts (z. B. 45 px)
        lvh = self.leftView.verticalHeader()
        lvh.setVisible(False)
        lvh.setDefaultSectionSize(BLOCK_HEIGHT_MAX)
        lvh.setMinimumSectionSize(BLOCK_HEIGHT_MIN)
        self.leftView.setModel(LeftModel(self.dc))
        self.leftView.setItemDelegate(LeftDelegate(self.dc, self.leftView))
        self.leftView.verticalHeader().setVisible(False)
        self.leftView.horizontalHeader().setStretchLastSection(True)
        self.leftView.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.leftView.setEditTriggers(QTableView.NoEditTriggers)
        self.leftView.setSelectionMode(QTableView.NoSelection)
        self.leftView.setFixedWidth(260)
        self.leftView.setFont(FONT_DEFAULT)

        self.rightView = RightTableView()
        rm = RightModel(self.dc)
        self.rightView.setModel(rm)
        self.rightView.setItemDelegate(RightDelegate(self.dc, self.rightView))
        
        hh = self.rightView.horizontalHeader()
        # Wichtig: Fixed, damit setColumnWidth greift
        hh.setSectionResizeMode(QHeaderView.Fixed)
        # Horizontales Scrollen ermglichen (fr Parkplatz mit >3 Kacheln)
        self.rightView.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.rightView.setHorizontalScrollMode(QTableView.ScrollPerPixel)
        # Header-Kontextmenü aktivieren
        try:
            hh = self.rightView.horizontalHeader()
            hh.setContextMenuPolicy(Qt.CustomContextMenu)
            hh.customContextMenuRequested.connect(self.on_rightview_header_context_menu)
        except Exception:
            pass

        # Jetzt Spaltenbreite setzen (z. B. halb so breit wie vorher)
        for i in range(max(1, len(rm.rooms))):
            # normale Rume: 150px, Parkplatz breiter fr 3 parallele Kacheln
            room_name = rm.rooms[i]
            if room_name == RightModel.PARKING_ROOM_NAME:
                self.rightView.setColumnWidth(i, 520)  # ca. 3 Kacheln + Abstnde
            else:
                self.rightView.setColumnWidth(i, 150)

        vh = self.rightView.verticalHeader()
        vh.setVisible(False)  # kann bleiben
        # setDefaultSectionSize greift sicher – wähle eine feste Pixelhöhe
        vh.setDefaultSectionSize(BLOCK_HEIGHT_MAX)  # Beispielwert ~ 3 Textzeilen; passe bei Bedarf an (z. B. 84 oder 96)
        vh.setMinimumSectionSize(BLOCK_HEIGHT_MIN)  # sinnvolle Untergrenze

        self.rightView.verticalHeader().setVisible(False)
        # DnD Einstellungen
        self.rightView.setSelectionBehavior(QTableView.SelectItems)
        self.rightView.setSelectionMode(QTableView.ExtendedSelection)
        self.rightView.setDragDropMode(QTableView.DragDrop)
        self.rightView.setDragEnabled(True)
        self.rightView.setAcceptDrops(True)
        self.rightView.setDropIndicatorShown(True)
        self.rightView.setDefaultDropAction(Qt.MoveAction)
        self.rightView.setFont(FONT_DEFAULT)
        self.rightView.horizontalHeader().setSectionResizeMode(QHeaderView.Fixed)
        # Kontextmenü: Rechtsklick am Mauszeiger
        self.rightView.setContextMenuPolicy(Qt.CustomContextMenu)
        self.rightView.customContextMenuRequested.connect(self.on_rightview_context_menu)


        # Synchrones vertikales Scrollen
        self.leftView.verticalScrollBar().valueChanged.connect(self.rightView.verticalScrollBar().setValue)
        self.rightView.verticalScrollBar().valueChanged.connect(self.leftView.verticalScrollBar().setValue)

        # Neue Parkplatz-View rechts vom Plan
        self.parkingView = DragTableView()
        self.parkingModel = ParkingModel(self.dc)
        self.parkingView.setModel(self.parkingModel)
        self.parkingView.setItemDelegate(ParkingDelegate(self.dc, self.parkingView))
        # Fixe Breite VOR dem Hinzufügen zum Splitter setzen
        self.parkingView.setFixedWidth(160)
        self.parkingView.setSelectionBehavior(QTableView.SelectItems)
        self.parkingView.setSelectionMode(QTableView.SingleSelection)
        self.parkingView.setDragEnabled(True)
        self.parkingView.setAcceptDrops(True)
        self.parkingView.setDropIndicatorShown(True)
        self.parkingView.setDefaultDropAction(Qt.MoveAction)
        self.parkingView.verticalHeader().setVisible(False)
        # gleiche Zeilenhöhe wie der Plan, damit 3 Zeilen lesbar sind
        self.parkingView.verticalHeader().setDefaultSectionSize(BLOCK_HEIGHT_MAX)
        self.parkingView.verticalHeader().setMinimumSectionSize(BLOCK_HEIGHT_MIN)
        
        self.parkingView.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.parkingView.setFont(FONT_DEFAULT)
        self.parkingView.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        # Kontextmen fr Parkplatz
        self.parkingView.setContextMenuPolicy(Qt.CustomContextMenu)
        self.parkingView.customContextMenuRequested.connect(self.on_parking_context_menu)

        # Einspaltig: eine Spalte breit genug für Blocktext
        for i in range(1):
            self.parkingView.setColumnWidth(i, 160)
        # Fixe Breite für die gesamte Parkplatz-View (nicht veränderbar)
        self.parkingView.setFixedWidth(160)
        # Optional: horizontales Scrollen deaktivieren (eine Spalte, feste Breite)
        self.parkingView.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        # Optional: vertikales Scrollen nur bei Bedarf
        self.parkingView.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        
        splitter.addWidget(self.leftView)
        splitter.addWidget(self.rightView)
        self.workloadView = QTableView()
        self.workloadModel = QStandardItemModel(0, 2, self)
        self.workloadModel.setHorizontalHeaderLabels(["Lehrkraft", "Belastung"])
        # Gleiche Sortierrolle, aber Kürzel als Text und Belastung als Zahl.
        self.workloadModel.setSortRole(Qt.UserRole)
        self.workloadView.setModel(self.workloadModel)
        self.workloadView.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.workloadView.verticalHeader().setVisible(False)
        self.workloadView.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.workloadView.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.workloadView.setSortingEnabled(True)
        self.workloadView.sortByColumn(0, Qt.AscendingOrder)
        self.workloadView.horizontalHeader().sectionResized.connect(
            lambda *_: QTimer.singleShot(0, self._fit_workload_header))
        self.workloadView.horizontalHeader().sortIndicatorChanged.connect(
            lambda *_: QTimer.singleShot(0, self._fit_workload_header))
        QTimer.singleShot(0, self._fit_workload_header)
        self.sidebar = QSplitter(Qt.Vertical)
        self.sidebar.setFixedWidth(160)
        self.sidebar.addWidget(self.parkingView)
        self.sidebar.addWidget(self.workloadView)
        self.sidebar.setStretchFactor(0, 3)
        self.sidebar.setStretchFactor(1, 2)
        self.sidebar.setSizes([600, 400])
        self._refresh_workload_table()
        splitter.addWidget(self.sidebar)
        # Splitter-Stretch: linke und mittlere Ansicht dehnbar, Parkplatz fest
        splitter.setStretchFactor(0, 0)  # left fixed width (von setFixedWidth auf leftView nicht gesetzt, aber meist klein)
        splitter.setStretchFactor(1, 1)  # right (Plan) dehnbar
        splitter.setStretchFactor(2, 0)  # parkingView nicht dehnbar
        lay.addWidget(splitter)
        self.setCentralWidget(central)

        # Nach Aufbau: Layout erzwingen und Splitter-Geometrie setzen,
        # damit rechts keine grauen Flächen verbleiben
        self._init_splitter_sizes()

        # Signale
        rm.dropped.connect(self.on_drop_result)
        # Optional: Parkplatz-Meldungen nicht in die Statusleiste, um Drop-Meldungen nicht zu verdrängen
        # self.parkingModel.dropped.connect(lambda msg: self.statusBar().showMessage(msg, 3000))
        self.parkingModel.dropped.connect(lambda msg: None)
        self.dc.dataChanged.connect(self.refresh_views)
        # Nach jeder Datenänderung Zählung aktualisieren
        self.dc.dataChanged.connect(self._update_day_counts_label)

        # Log-Fenster
        self.logWin = LiveLogWindow(self, self.dc)

        # Drag-Hover-Repaint drosseln (~30 FPS)
        self.rightView.viewport().setAttribute(Qt.WA_Hover, True)
        self._repaint_scheduled = False
        self.rightView.viewport().installEventFilter(self)
        self.examsDialog: Optional[ExamsDialog] = None

    def _fit_workload_header(self):
        """Beide Überschriften mit derselben passenden Schriftgröße anzeigen."""
        header = self.workloadView.horizontalHeader()
        style = header.style()
        padding = 2 * style.pixelMetric(style.PixelMetric.PM_HeaderMargin)
        arrow = style.pixelMetric(style.PixelMetric.PM_HeaderMarkSize)
        titles = ("Lehrkraft", "Belastung")
        font = QFont(header.font())
        while any(QFontMetricsF(font).horizontalAdvance(title)
                  > max(1, header.sectionSize(column) - padding - arrow - 4)
                  for column, title in enumerate(titles)):
            if font.pointSizeF() > 1:
                font.setPointSizeF(max(1, font.pointSizeF() - 0.5))
            elif font.pixelSize() > 1:
                font.setPixelSize(font.pixelSize() - 1)
            else:
                break
        for column in range(len(titles)):
            if self.workloadModel.headerData(column, Qt.Horizontal, Qt.FontRole) != font:
                self.workloadModel.setHeaderData(column, Qt.Horizontal, font, Qt.FontRole)

    def _refresh_workload_table(self):
        """Alle Lehrkräfte anzeigen; bestehende Sortierung und Belastungsfarben erhalten."""
        self.workloadView.setSortingEnabled(False)
        self.workloadModel.setRowCount(0)
        for teacher in self.dc.teachers:
            name = QStandardItem(teacher.Lehrkraft or "")
            name.setData(teacher.Lehrkraft or "", Qt.UserRole)
            burden = QStandardItem(teacher.Belastung or "")
            try:
                value = float((teacher.Belastung or "0").replace(",", "."))
            except ValueError:
                value = 0.0
            burden.setData(value, Qt.UserRole)
            burden.setTextAlignment(Qt.AlignCenter)
            if value > 0:
                burden.setBackground(QColor(255, 200, 200))
            elif value < 0:
                burden.setBackground(QColor(220, 255, 220))
            name.setEditable(False)
            burden.setEditable(False)
            self.workloadModel.appendRow([name, burden])
        self.workloadView.setSortingEnabled(True)

    def _init_splitter_sizes(self):
        """
        Setzt initiale Splittergrößen so, dass die Seitenleiste exakt 160 px erhält
        und kein grauer Bereich entsteht. Danach ein force-Layout.
        """
        try:
            # Aktuelle Gesamtbreite des Splitters
            total_w = self.splitter.width() if self.splitter.width() > 0 else self.width()
            # Breite links (fix: 260), rechts (Plan) = Rest - 160
            left_w = 260
            park_w = 160
            plan_w = max(200, total_w - left_w - park_w)  # mindestens 200 px
            self.splitter.setSizes([left_w, plan_w, park_w])
            # Layout aktualisieren
            self.splitter.updateGeometry()
            self.splitter.repaint()
        except Exception:
            pass

    def eventFilter(self, obj, event):
        if obj is self.rightView.viewport():
            if event.type() in (QEvent.MouseMove, QEvent.HoverMove, QEvent.DragMove):
                if not self._repaint_scheduled:
                    self._repaint_scheduled = True
                    def do_update():
                        self._repaint_scheduled = False
                        self.rightView.viewport().update()
                    QTimer.singleShot(33, do_update)  # ~30fps
        return super().eventFilter(obj, event)

    def _build_menu(self):
        menubar = self.menuBar() or QMenuBar(self)
        self.setMenuBar(menubar)

        file_menu = menubar.addMenu("Datei")
        act_open = QAction("Öffnen", self); act_open.triggered.connect(self.on_open)
        act_open.setShortcut(QKeySequence.StandardKey.Open)  # Ctrl+O
        # Klassisches Speichern: Ctrl+S -> direkt in last_open_path (falls vorhanden), sonst Save As
        act_save = QAction("Speichern", self); act_save.triggered.connect(self.on_save)
        act_save.setShortcut(QKeySequence.StandardKey.Save)  # Ctrl+S
        # Neu: "Speichern unter..."
        act_save_as = QAction("Speichern unter...", self); act_save_as.triggered.connect(self.on_save_as)
        # Ctrl+Shift+S als verbreiteter Shortcut fr "Speichern unter"
        act_save_as.setShortcut(QKeySequence("Ctrl+Shift+S"))
        file_menu.addActions([act_open, act_save, act_save_as])
        # Untermenü Export
        export_menu = file_menu.addMenu("Export")
        act_export_plan = QAction("Plan", self); act_export_plan.triggered.connect(self.on_export_plan)
        act_export_stats = QAction("Statistik", self); act_export_stats.triggered.connect(self.on_export_stats)
        act_export_table = QAction("Tabelle", self); act_export_table.triggered.connect(self.on_export_table)
        export_menu.addAction(act_export_plan)
        export_menu.addAction(act_export_stats)
        export_menu.addAction(act_export_table)
        act_quit = QAction("Beenden", self); act_quit.triggered.connect(self.close)
        file_menu.addAction(act_quit)

        # Bearbeiten-Menü: Undo/Redo
        edit_menu = menubar.addMenu("Bearbeiten")
        self.act_undo = QAction("Rückgängig", self)
        self.act_redo = QAction("Wiederholen", self)
        self.act_undo.setShortcut(QKeySequence.StandardKey.Undo)   # Ctrl+Z
        self.act_redo.setShortcut(QKeySequence.StandardKey.Redo)   # Ctrl+Y
        self.act_undo.triggered.connect(self.on_undo)
        self.act_redo.triggered.connect(self.on_redo)
        edit_menu.addAction(self.act_undo)
        edit_menu.addAction(self.act_redo)
        
        # Suchen
        self.act_search = QAction("Suchen", self)
        self.act_search.setShortcut(QKeySequence.StandardKey.Find)  # Ctrl+F / Cmd+F
        self.act_search.triggered.connect(self.on_search)
        edit_menu.addSeparator()
        edit_menu.addAction(self.act_search)
        
        self._update_undo_redo_actions()

        settings_menu = menubar.addMenu("Einstellungen")
        import_menu = settings_menu.addMenu("Datenimport")
        act_import_exams = QAction("Prüfungen importieren", self); act_import_exams.triggered.connect(self.on_import)
        act_courses_import = QAction("Oberstufenkurse importieren", self); act_courses_import.triggered.connect(self.on_courses_import)
        act_teachers_import = QAction("Lehrkräfte importieren", self); act_teachers_import.triggered.connect(self.on_teachers_import)
        import_menu.addActions([act_import_exams, act_courses_import, act_teachers_import])

        act_assign_committees = QAction("Ausschüsse besetzen", self); act_assign_committees.triggered.connect(self.on_committees)
        settings_menu.addAction(act_assign_committees)

        teachers_menu = settings_menu.addMenu("Lehrkräfte")
        act_teachers_load = QAction("Lehrkräftebelastung", self); act_teachers_load.triggered.connect(self.on_teachers)
        act_workload_params = QAction("Belastungsparameter", self); act_workload_params.triggered.connect(self.on_workload_params)
        teachers_menu.addActions([act_teachers_load, act_workload_params])

        # übrige Einstellungen
        act_rooms = QAction("Räume", self); act_rooms.triggered.connect(self.on_rooms)
        act_time = QAction("Zeit", self); act_time.triggered.connect(self.on_time)
        act_constraints = QAction("Bedingungen", self); act_constraints.triggered.connect(self.on_constraints)
        settings_menu.addActions([act_rooms, act_time, act_constraints])
        
        assign_menu = menubar.addMenu("Zuteilung")
        act_assign = QAction("Zuteilung starten", self); act_assign.triggered.connect(self.on_assign)
        act_errors = QAction("Logbuch", self); act_errors.triggered.connect(self.on_errors)
        assign_menu.addAction(act_assign)
        assign_menu.addAction(act_errors)

        help_menu = menubar.addMenu("Hilfe")
        act_info = QAction("Info", self); act_info.triggered.connect(self.menu_info)
        act_feedback = QAction("Feedback senden", self); act_feedback.triggered.connect(self.menu_send_feedback)
        help_menu.addAction(act_info)
        help_menu.addAction(act_feedback)

        self._build_toolbar((
            ((act_open, "document-open", QStyle.SP_DialogOpenButton),
             (act_save, "document-save", QStyle.SP_DialogSaveButton)),
            ((import_menu, "document-import", QStyle.SP_ArrowDown),
             (act_assign_committees, "system-users", QStyle.SP_FileDialogListView)),
            ((self.act_undo, "edit-undo", QStyle.SP_ArrowBack),
             (self.act_redo, "edit-redo", QStyle.SP_ArrowForward),
             (self.act_search, "edit-find", QStyle.SP_FileDialogContentsView)),
            ((act_rooms, "folder", QStyle.SP_DirIcon),
             (act_time, "appointment-new", QStyle.SP_BrowserReload),
             (act_constraints, "preferences-system", QStyle.SP_FileDialogDetailedView)),
            ((act_assign, "media-playback-start", QStyle.SP_MediaPlay),
             (act_errors, "text-x-generic", QStyle.SP_FileIcon)),
            ((export_menu, "document-export", QStyle.SP_ArrowUp),),
        ))

    def _build_toolbar(self, groups):
        toolbar = QToolBar("Schnellzugriff", self)
        toolbar.setObjectName("quickAccessToolbar")
        toolbar.setMovable(False)
        toolbar.setFloatable(False)
        toolbar.setIconSize(QSize(22, 22))
        toolbar.setToolButtonStyle(Qt.ToolButtonIconOnly)
        toolbar.setStyleSheet(
            "QToolBar#quickAccessToolbar::separator { width: 1px; margin: 5px 6px; background: palette(mid); }"
        )
        self.addToolBar(Qt.TopToolBarArea, toolbar)

        for index, group in enumerate(groups):
            if index:
                toolbar.addSeparator()
            for item, icon_name, fallback in group:
                icon = QIcon.fromTheme(icon_name, self.style().standardIcon(fallback))
                if isinstance(item, QMenu):
                    button = QToolButton(toolbar)
                    button.setAutoRaise(True)
                    button.setIconSize(toolbar.iconSize())
                    button.setIcon(icon)
                    button.setText(item.title())
                    button.setToolTip(item.title())
                    button.setMenu(item)
                    button.setPopupMode(QToolButton.InstantPopup)
                    toolbar.addWidget(button)
                else:
                    item.setIcon(icon)
                    toolbar.addAction(item)

    # Menü-Handler
    def _solver_is_running(self) -> bool:
        if getattr(self, "_solver_pending", False):
            return True
        try:
            return bool(self.thread and self.thread.isRunning())
        except (AttributeError, RuntimeError):
            return False

    def _allow_data_replacement_while_solver_idle(self) -> bool:
        if not self._solver_is_running():
            return True
        QMessageBox.information(
            self,
            "Solver läuft",
            "Bitte warten Sie auf den Abschluss des Solverlaufs, bevor Sie einen Plan öffnen oder CSV-Daten importieren.",
        )
        return False

    def _confirm_import_plan_reset(self, import_name: str) -> bool:
        if not self.dc.schedule:
            return True
        return QMessageBox.question(
            self,
            "Bestehende Planung löschen?",
            f"Für den Import {import_name} liegt bereits eine Planung mit {len(self.dc.schedule)} Einträgen vor.\n\n"
            "Wenn Sie fortfahren, wird diese Planung einschließlich geparkter Prüfungen gelöscht. "
            "Die Planungs- und Solver-Einstellungen bleiben erhalten. Möchten Sie fortfahren?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        ) == QMessageBox.Yes

    def _status_with_stale_teacher_constraints(self, message: str):
        stale = sorted(self.dc.stale_teacher_constraint_codes())
        if stale:
            message += " | Nicht aktuell verwendete Lehrkraftkürzel in Bedingungen bleiben gespeichert: " + ", ".join(stale)
        self.dc.status(message)

    def on_open(self):
        if not self._allow_data_replacement_while_solver_idle():
            return
        # Qt-eigenen (nicht-nativen) Dialog erzwingen, damit Qt-Übersetzungen greifen
        dlg = QFileDialog(self, "Öffnen", WORK_DIR)
        dlg.setAcceptMode(QFileDialog.AcceptOpen)
        dlg.setFileMode(QFileDialog.ExistingFile)
        dlg.setNameFilters(["KolloPlan (*.kolloPlan)", "Alle Dateien (*)"])
        dlg.setOption(QFileDialog.DontUseNativeDialog, True)  # WICHTIG: Qt-Dialog statt macOS-Dialog
    
        if not dlg.exec():
            return
    
        fn = dlg.selectedFiles()[0]
    
        # Warnen bei ungespeicherten Änderungen vor dem Laden einer neuen Datei
        if getattr(self.dc, "_dirty", False):
            ans = QMessageBox.question(
                self,
                "Ungespeicherte Änderungen",
                "Es liegen ungespeicherte Änderungen vor. Möchten Sie vor dem Öffnen speichern?",
                QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel,
                QMessageBox.Yes
            )
            if ans == QMessageBox.Cancel:
                return
            if ans == QMessageBox.Yes:
                self.on_save()
        try:
            self.dc.open_file(fn)
            self.refresh_views()
            # Dateiname nach erfolgreichem Laden aktualisieren
            self._update_file_label()
        except Exception as e:
            self.dc.report_error("Öffnen fehlgeschlagen", e)
            QMessageBox.critical(self, "Fehler", str(e))
            
    def on_save(self):
        #Klassisches Speichern:
        #- Wenn ein Pfad vorhanden ist (self.dc.last_open_path), ohne Dialog dorthin speichern.
        #- Andernfalls Save-As-Dialog anzeigen.
        #Nach erfolgreichem Speichern wird der Dateiname rechts in der Statusleiste aktualisiert.
        target_path = getattr(self.dc, "last_open_path", None)
        if target_path and str(target_path).strip() != "":
            try:
                self.dc.save_file(target_path)
                self._update_file_label()
            except Exception as e:
                self.dc.report_error("Speichern fehlgeschlagen", e)
                QMessageBox.critical(self, "Fehler", str(e))
            return

        # Save As
        # vorhandener Pfad/Dateiname, falls bereits geffnet, sonst WORK_DIR/plan.kolloPlan
        suggested = getattr(self.dc, "last_open_path", None)
        start_path = suggested if (suggested and str(suggested).strip() != "") else os.path.join(WORK_DIR, "plan.kolloPlan")
        dlg = QFileDialog(self, "Speichern", start_path)
        dlg.setAcceptMode(QFileDialog.AcceptSave)
        dlg.setFileMode(QFileDialog.AnyFile)
        dlg.setNameFilters(["KolloPlan (*.kolloPlan)"])
        dlg.setDefaultSuffix("kolloPlan")
        dlg.setOption(QFileDialog.DontUseNativeDialog, True)
        dlg.setOption(QFileDialog.DontConfirmOverwrite, False)

        if not dlg.exec():
            return

        fn = dlg.selectedFiles()[0]

        try:
            self.dc.save_file(fn)
            self._update_file_label()
        except Exception as e:
            self.dc.report_error("Speichern fehlgeschlagen", e)
            QMessageBox.critical(self, "Fehler", str(e))

    def on_save_as(self):
        """
        Speichern unter:
        - Öffnet immer einen Dateidialog mit dem aktuell geffneten Pfad/Dateinamen als Vorschlag (falls vorhanden),
          sonst WORK_DIR/plan.kolloPlan.
        - Nach erfolgreichem Speichern wird last_open_path auf den neuen Pfad gesetzt,
          das Statusleisten-Label aktualisiert und zukünftiges 'Speichern' schreibt ohne Dialog in diese Datei.
        - Ungespeicherte Änderungen werden direkt in die neue Datei geschrieben; die alte Datei bleibt unverändert.
        """
        # Vorschlag: vorhandener Pfad/Dateiname (falls vorhanden), sonst WORK_DIR/plan.kolloPlan
        suggested = getattr(self.dc, "last_open_path", None)
        start_path = suggested if (suggested and str(suggested).strip() != "") else os.path.join(WORK_DIR, "plan.kolloPlan")
        dlg = QFileDialog(self, "Speichern unter", start_path)
        dlg.setAcceptMode(QFileDialog.AcceptSave)
        dlg.setFileMode(QFileDialog.AnyFile)
        dlg.setNameFilters(["KolloPlan (*.kolloPlan)"])
        dlg.setDefaultSuffix("kolloPlan")
        dlg.setOption(QFileDialog.DontUseNativeDialog, True)
        dlg.setOption(QFileDialog.DontConfirmOverwrite, False)

        if not dlg.exec():
            return

        fn = dlg.selectedFiles()[0]
        try:
            # Speichern in die neue Datei (setzt in save_file bereits last_open_path und _dirty = False)
            self.dc.save_file(fn)
            # Datei-Pfad-Anzeige aktualisieren
            self._update_file_label()
        except Exception as e:
            self.dc.report_error("Speichern unter fehlgeschlagen", e)
            QMessageBox.critical(self, "Fehler", str(e))
      
    def on_import(self):
        if not self._allow_data_replacement_while_solver_idle():
            return
        # Qt-eigenen (nicht-nativen) Dialog erzwingen
        start_dir = self.dc.last_csv_dir or ""
        dlg = QFileDialog(self, "Prüfungen-CSV wählen", start_dir)
        dlg.setAcceptMode(QFileDialog.AcceptOpen)
        dlg.setFileMode(QFileDialog.ExistingFile)
        dlg.setNameFilters(["CSV (*.csv)", "Alle Dateien (*)"])
        dlg.setOption(QFileDialog.DontUseNativeDialog, True)  # Qt-Dialog statt nativer macOS-Dialog
    
        if not dlg.exec():
            return
    
        fn = dlg.selectedFiles()[0]
    
        try:
            imported = self.dc.import_csv(
                fn,
                confirm_plan_reset=lambda: self._confirm_import_plan_reset("der Prüfungsdaten"),
            )
            if not imported:
                return
            self.dc.last_csv_dir = os.path.dirname(fn)
            if self.dc.stale_teacher_constraint_codes():
                self._status_with_stale_teacher_constraints(f"{len(self.dc.exams)} Prüfungen importiert")
            self.refresh_views()
            # Nach Import automatisch den Exams-Dialog zur Prüfung/Weiterbearbeitung öffnen
            self.on_committees()
        except Exception as e:
            self.dc.report_error("CSV-Import fehlgeschlagen", e)
            QMessageBox.critical(self, "Fehler", str(e))
        
    def on_export_plan(self):
        if not self.dc.schedule:
            QMessageBox.information(self, "Hinweis", "Kein Plan vorhanden. Bitte lösen oder laden.")
            return
        dlg_opts = ExportPlanOptionsDialog(self, settings=self.dc.settings)
        if dlg_opts.exec() != QDialog.Accepted:
            return
        sel_teacher = dlg_opts.teacherChecked()
        sel_students = dlg_opts.studentsChecked()
        sel_cleaning = dlg_opts.cleaningChecked()
        students_note_text = dlg_opts.studentsNoteText()
        # Planspezifisch und persistent im Settings-Objekt ablegen
        try:
            # defensiv: Attribut bei älteren Dateien ggf. noch nicht vorhanden
            if not hasattr(self.dc.settings, "students_note_text"):
                setattr(self.dc.settings, "students_note_text", "")
            self.dc.settings.students_note_text = students_note_text
            # Änderung sicher als „dirty“ markieren und Views/Signals aktualisieren
            self.dc.mark_dirty_and_emit()
            # optional: Statusmeldung, kein erzwungenes Autosave
            self.status("Hinweistext für Schüler im Plan gespeichert.")
        except Exception:
            pass

        if not (sel_teacher or sel_students or sel_cleaning):
            return

        from datetime import datetime
        year = datetime.now().year

        # Option 1: Lehrer
        if sel_teacher:
            start_path = os.path.join(WORK_DIR, f"Kolloquiumsplan_{year}_LK.docx")
            dlg = QFileDialog(self, "Export Plan (Lehrer) DOCX", start_path)
            dlg.setAcceptMode(QFileDialog.AcceptSave)
            dlg.setFileMode(QFileDialog.AnyFile)
            dlg.setNameFilters(["Word (*.docx)"])
            dlg.setDefaultSuffix("docx")
            dlg.setOption(QFileDialog.DontUseNativeDialog, True)
            dlg.setOption(QFileDialog.DontConfirmOverwrite, False)

            if dlg.exec():
                fn = dlg.selectedFiles()[0]
                try:
                    self.dc.export_docx(fn)
                except Exception as e:
                    self.dc.report_error("Export Plan (Lehrer) fehlgeschlagen", e)
                    QMessageBox.critical(self, "Fehler", str(e))

        # Option 2: Schüler
        if sel_students:
            start_path = os.path.join(WORK_DIR, f"Kolloquiumsplan_{year}_SuS.docx")
            dlg = QFileDialog(self, "Export Plan (Schüler) DOCX", start_path)
            dlg.setAcceptMode(QFileDialog.AcceptSave)
            dlg.setFileMode(QFileDialog.AnyFile)
            dlg.setNameFilters(["Word (*.docx)"])
            dlg.setDefaultSuffix("docx")
            dlg.setOption(QFileDialog.DontUseNativeDialog, True)
            dlg.setOption(QFileDialog.DontConfirmOverwrite, False)

            if dlg.exec():
                fn = dlg.selectedFiles()[0]
                try:
                    self.dc.export_docx_students(fn, students_note_text=students_note_text)
                except Exception as e:
                    self.dc.report_error("Export Plan (Schüler) fehlgeschlagen", e)
                    QMessageBox.critical(self, "Fehler", str(e))

        # Option 3: Reinigung
        if sel_cleaning:
            start_path = os.path.join(WORK_DIR, f"Kolloquiumsplan_{year}_Reinigung.docx")
            dlg = QFileDialog(self, "Export Plan (Reinigungspersonal) DOCX", start_path)
            dlg.setAcceptMode(QFileDialog.AcceptSave)
            dlg.setFileMode(QFileDialog.AnyFile)
            dlg.setNameFilters(["Word (*.docx)"])
            dlg.setDefaultSuffix("docx")
            dlg.setOption(QFileDialog.DontUseNativeDialog, True)
            dlg.setOption(QFileDialog.DontConfirmOverwrite, False)

            if dlg.exec():
                fn = dlg.selectedFiles()[0]
                try:
                    self.dc.export_docx_cleaning(fn)
                except Exception as e:
                    self.dc.report_error("Export Plan (Reinigungspersonal) fehlgeschlagen", e)
                    QMessageBox.critical(self, "Fehler", str(e))
   
    def on_export_stats(self):
        if not self.dc.schedule:
            QMessageBox.information(self, "Hinweis", "Kein Plan vorhanden. Bitte lösen oder laden.")
            return
    
        start_path = os.path.join(WORK_DIR, "kolloquiumsplan_report.docx")
        dlg = QFileDialog(self, "Export Statistik (DOCX)", start_path)
        dlg.setAcceptMode(QFileDialog.AcceptSave)
        dlg.setFileMode(QFileDialog.AnyFile)
        dlg.setNameFilters(["Word (*.docx)"])
        dlg.setDefaultSuffix("docx")
        dlg.setOption(QFileDialog.DontUseNativeDialog, True)
        dlg.setOption(QFileDialog.DontConfirmOverwrite, False)
    
        if not dlg.exec():
            return
    
        fn = dlg.selectedFiles()[0]
        try:
            self.dc.report_docx(fn, "Kolloquiumsplan  Statistik")
        except Exception as e:
            self.dc.report_error("Export Statistik fehlgeschlagen", e)
            QMessageBox.critical(self, "Fehler", str(e))
    
    def on_export_table(self):
        if not self.dc.schedule:
            QMessageBox.information(self, "Hinweis", "Kein Plan vorhanden. Bitte lösen oder laden.")
            return
    
        start_path = os.path.join(WORK_DIR, "kolloquiumsplan.xlsx")
        dlg = QFileDialog(self, "Export Tabelle (XLSX)", start_path)
        dlg.setAcceptMode(QFileDialog.AcceptSave)
        dlg.setFileMode(QFileDialog.AnyFile)
        dlg.setNameFilters(["Excel (*.xlsx)"])
        dlg.setDefaultSuffix("xlsx")
        dlg.setOption(QFileDialog.DontUseNativeDialog, True)
        dlg.setOption(QFileDialog.DontConfirmOverwrite, False)
    
        if not dlg.exec():
            return
    
        fn = dlg.selectedFiles()[0]
        try:
            self.dc.export_xlsx(fn)
        except Exception as e:
            self.dc.report_error("Export Tabelle fehlgeschlagen", e)
            QMessageBox.critical(self, "Fehler", str(e))
            
    def on_teachers(self):
        if not self.dc.teachers:
            QMessageBox.information(self, "Hinweis", "Bitte zuerst Lehrkräfte oder Oberstufenkurse importieren oder die korrekte Importdatei wählen.")
            return
        dlg = TeachersDialog(self, self.dc)
        dlg.exec()

    def on_teachers_import(self):
        if not self._allow_data_replacement_while_solver_idle():
            return
        # Qt-eigenen (nicht-nativen) Dialog erzwingen
        start_dir = self.dc.last_csv_dir or ""
        dlg = QFileDialog(self, "Lehrkräfte-CSV wählen", start_dir)
        dlg.setAcceptMode(QFileDialog.AcceptOpen)
        dlg.setFileMode(QFileDialog.ExistingFile)
        dlg.setNameFilters(["CSV (*.csv)", "Alle Dateien (*)"])
        dlg.setOption(QFileDialog.DontUseNativeDialog, True)
    
        if not dlg.exec():
            return
    
        fn = dlg.selectedFiles()[0]
    
        try:
            from import_asv import read_teachers_asv
            rows = read_teachers_asv(fn)
            if not rows:
                raise ValueError("Die CSV enthält keine importierbaren Lehrkräftedaten.")
            new_roster: Dict[str, str] = {}
            for r in rows or []:
                code = (r.get("Lehrkraft") or "").strip()
                if not code:
                    continue
                # UPZ bleibt im gespeicherten Altformat lesbar, ist für neue
                # Importe und die Belastungsberechnung jedoch ohne Bedeutung.
                new_roster[code] = ""
            if not new_roster:
                raise ValueError("Die CSV enthält keine gültigen Lehrkraftkürzel.")
            if not self._confirm_import_plan_reset("der Lehrkräftedaten"):
                return

            self.dc.commit_import(teacher_roster=new_roster)
            self.dc.last_csv_dir = os.path.dirname(fn)
            self._status_with_stale_teacher_constraints(f"{len(new_roster)} Lehrkräfte importiert")
            self.on_teachers()
        except Exception as e:
            self.dc.report_error("Lehrkräfte-Import fehlgeschlagen", e)
            QMessageBox.critical(self, "Fehler", str(e))

    def on_courses_import(self):
        if not self._allow_data_replacement_while_solver_idle():
            return
        # Qt-eigenen (nicht-nativen) Dialog erzwingen
        start_dir = self.dc.last_csv_dir or ""
        dlg = QFileDialog(self, "Oberstufenkurse-CSV wählen", start_dir)
        dlg.setAcceptMode(QFileDialog.AcceptOpen)
        dlg.setFileMode(QFileDialog.ExistingFile)
        dlg.setNameFilters(["CSV (*.csv)", "Alle Dateien (*)"])
        dlg.setOption(QFileDialog.DontUseNativeDialog, True)
    
        if not dlg.exec():
            return
    
        fn = dlg.selectedFiles()[0]
    
        try:
            from import_asv import read_courses
            course_rows = read_courses(fn)  # Keys: Lehrkraft, WS, S, K, school_name

            if not course_rows:
                raise ValueError("Die CSV enthält keine importierbaren Kursdaten.")

            # Bei L-Sportkursen zählen S/K nur für die vom Nutzer ausgewählten FTU-Kurse.
            l_sport_courses = [
                row for row in course_rows
                if "sport" in (row.get("Fach") or "").casefold()
                and row.get("Kennzeichen") == "L"
            ]
            selected_source_rows = set()
            if l_sport_courses:
                dialog = QDialog(self)
                dialog.setWindowTitle("FTU-Sportkurse auswählen")
                dialog_layout = QVBoxLayout(dialog)
                dialog_layout.addWidget(QLabel(
                    "Wählen Sie die Sportkurse aus, die den Theorieunterricht (FTU) enthalten. "
                    "Nur deren S-/K-Werte werden berücksichtigt."
                ))

                lists_layout = QHBoxLayout()
                left_layout = QVBoxLayout()
                left_layout.addWidget(QLabel("Gefundene Sportkurse (L)"))
                left_list = QListWidget(dialog)
                left_list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
                left_layout.addWidget(left_list)
                lists_layout.addLayout(left_layout)

                arrows_layout = QVBoxLayout()
                arrows_layout.addStretch(1)
                move_right = QPushButton(">", dialog)
                move_left = QPushButton("<", dialog)
                arrows_layout.addWidget(move_right)
                arrows_layout.addWidget(move_left)
                arrows_layout.addStretch(1)
                lists_layout.addLayout(arrows_layout)

                right_layout = QVBoxLayout()
                right_layout.addWidget(QLabel("FTU-Kurse"))
                right_list = QListWidget(dialog)
                right_list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
                right_layout.addWidget(right_list)
                lists_layout.addLayout(right_layout)
                dialog_layout.addLayout(lists_layout)

                for row in l_sport_courses:
                    item_text = (
                        f"{row.get('Kurs', '')} — LK {row.get('Lehrkraft', '')} — "
                        f"{row.get('WS', 0)} Std."
                    )
                    item = QListWidgetItem(item_text)
                    item.setData(Qt.ItemDataRole.UserRole, row.get("source_row"))
                    left_list.addItem(item)

                buttons = QDialogButtonBox(
                    QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
                    parent=dialog,
                )
                ok_button = buttons.button(QDialogButtonBox.StandardButton.Ok)
                ok_button.setEnabled(False)
                dialog_layout.addWidget(buttons)

                def move_selected(source: QListWidget, destination: QListWidget) -> None:
                    for item in source.selectedItems():
                        moved = QListWidgetItem(item.text())
                        moved.setData(Qt.ItemDataRole.UserRole, item.data(Qt.ItemDataRole.UserRole))
                        destination.addItem(moved)
                        source.takeItem(source.row(item))
                    ok_button.setEnabled(right_list.count() > 0)

                move_right.clicked.connect(lambda: move_selected(left_list, right_list))
                move_left.clicked.connect(lambda: move_selected(right_list, left_list))
                buttons.accepted.connect(dialog.accept)
                buttons.rejected.connect(dialog.reject)

                if dialog.exec() != QDialog.DialogCode.Accepted:
                    return

                selected_source_rows = {
                    right_list.item(i).data(Qt.ItemDataRole.UserRole)
                    for i in range(right_list.count())
                }
                for row in l_sport_courses:
                    if row.get("source_row") not in selected_source_rows:
                        row["S"] = 0
                        row["K"] = 0

            current: Dict[str, Dict[str, int]] = {}
            for r in course_rows or []:
                code = (r.get("Lehrkraft") or "").strip()
                if not code:
                    continue
                def to_int_safe(v) -> int:
                    try:
                        s = str(v).strip()
                        return int(s) if s != "" else 0
                    except Exception:
                        return 0
                ws_val = to_int_safe(r.get("WS", 0))
                s_val  = to_int_safe(r.get("S", 0))
                k_val  = to_int_safe(r.get("K", 0))
                prev = current.get(code, {"WS": 0, "S": 0, "K": 0})
                prev["WS"] += ws_val
                prev["S"]  += s_val
                prev["K"]  += k_val
                current[code] = prev

            if not current:
                raise ValueError("Die CSV enthält keine gültigen Lehrkraftkürzel für Kurse.")
            if not self._confirm_import_plan_reset("der Oberstufenkurse"):
                return

            new_course_source = {
                code: {key: str(value) for key, value in sums.items()}
                for code, sums in current.items()
            }
            school_name = next(
                (r.get("school_name") for r in course_rows if (r.get("school_name") or "").strip()),
                "",
            )
            self.dc.commit_import(
                courses=new_course_source,
                school_name=school_name,
                replace_school_name=True,
            )
            self.dc.last_csv_dir = os.path.dirname(fn)
            self._status_with_stale_teacher_constraints(f"{len(course_rows)} Kurse importiert")
            self.on_teachers()
        except Exception as e:
            self.dc.report_error("Kurs-Import fehlgeschlagen", e)
            QMessageBox.critical(self, "Fehler", str(e))

    def on_committees(self):
        if not self.dc.exams:
            QMessageBox.information(self, "Hinweis", "Bitte zuerst Prüfungen importieren oder die korrekte Importdatei wählen.")
            return
        dlg = ExamsDialog(self, self.dc)
        dlg.exec()
        # Nach Rückkehr aus dem Dialog Konflikte neu bewerten und Views refreshen
        self.dc.evaluate_conflicts()
        self.refresh_views()

    def on_rooms(self):
        dlg = RoomsDialog(self, self.dc.settings.rooms)
        # bestehenden Vorbereitungsraum in Dialog übernehmen
        try:
            dlg.set_prepare_room(getattr(self.dc.settings, "prepare_room", "") or "")
        except Exception:
            pass
        if dlg.exec() == QDialog.Accepted:
            old_rooms = list(self.dc.settings.rooms or [])
            new_rooms = dlg.get_rooms() or [""]
            prepare_room_new = dlg.get_prepare_room() or ""
            prepare_room_old = getattr(self.dc.settings, "prepare_room", "") or ""

            # Räume, die entfernt würden (ausgenommen leerer Platzhalter)
            removed = [r for r in old_rooms if r and r not in new_rooms]

            # Prüfen, ob entfernte Räume in der aktuellen Planung belegt sind
            conflicts = []
            if removed:
                for it in self.dc.schedule or []:
                    room = it.Raum or ""
                    if room in removed:
                        conflicts.append(room)
                # eindeutige Konflikträume
                conflicts = sorted(set(conflicts))

            if conflicts:
                # Warnung und Änderung NICHT übernehmen
                QMessageBox.warning(
                    self,
                    "Räume können nicht gelöscht werden",
                    "Die folgenden Räume sind aktuell in der Planung belegt und können nicht gelöscht werden:\n\n"
                    + "\n".join(conflicts)
                    + "\n\nBitte verschieben Sie die betroffenen Prüfungen oder parken Sie sie, bevor Sie die Räume entfernen."
                )
                return

            # Wenn keine Konflikte: Änderungen bernehmen
            # Vorbereitungsraum NICHT undo-fähig -> direkt setzen
            self.dc.settings.prepare_room = prepare_room_new
            # Raumliste als ein Undo-Schritt setzen
            if new_rooms != old_rooms:
                cmd = RoomsListChangeCommand(old_rooms, new_rooms)
                cmd.apply(self.dc)
                self.dc.push_command(cmd)
            else:
                # dennoch View refreshen, falls nur prepare_room geändert wurde
                self.dc.dataChanged.emit()
            self.refresh_views()
            # Dirty-Flag setzen, falls sich prepare_room tatsächlich geändert hat
            if (prepare_room_new or "") != (prepare_room_old or ""):
                self.dc.mark_dirty_and_emit()
            
    def on_time(self):
        if self._solver_is_running():
            QMessageBox.information(self, "Solver läuft",
                                    "Bitte warten Sie auf den Abschluss des Solverlaufs, bevor Sie die Zeitstruktur ändern.")
            return
        dlg = TimeDialog(self, self.dc.settings.time)
        if dlg.exec() == QDialog.Accepted:
            if self._solver_is_running():
                QMessageBox.information(self, "Solver läuft",
                                        "Die Zeitstruktur kann während eines Solverlaufs nicht übernommen werden.")
                return
            old_time = self.dc.settings.time
            new_time = dlg.apply()
            try:
                week1 = datetime.strptime(new_time.week1_date or "", "%Y-%m-%d").date()
                week2 = datetime.strptime(new_time.week2_date or "", "%Y-%m-%d").date()
                if week1.weekday() != 0 or week2.weekday() != 0:
                    raise ValueError("Bitte wählen Sie für beide Prüfungswochen einen Montag als Startdatum.")
                if week2 <= week1:
                    raise ValueError("Das Startdatum der zweiten Prüfungswoche muss nach dem der ersten liegen.")
                start = datetime.strptime(new_time.start_time, "%H:%M")
                if new_time.n_slots > 0:
                    last_end = (start.hour * 60 + start.minute
                                + (new_time.n_slots - 1) * (new_time.slot_len_min + new_time.break_len_min)
                                + new_time.slot_len_min)
                    if last_end >= 24 * 60:
                        raise ValueError("Der letzte Slot muss vor Mitternacht enden. "
                                         "Bitte prüfen Sie Startzeit, Slotzahl, Slotlänge und Pause.")
            except ValueError as error:
                QMessageBox.warning(self, "Ungültige Zeitstruktur", str(error)
                                    + "\n\nDie bisherigen Einstellungen bleiben erhalten.")
                return
            if new_time == old_time:
                return
            cmd = TimeSettingsChangeCommand(old_time, new_time)
            try:
                cmd.apply(self.dc)
            except InvalidPlanChange as error:
                QMessageBox.warning(self, "Slotzahl kann nicht verringert werden", str(error))
                return
            self.dc.push_command(cmd)
            self._apply_after_undo_redo(cmd.label())

    def on_constraints(self):
        dlg = ConstraintsDialog(self, self.dc.settings.constraints, self.dc.settings.time.n_slots,
                                on_analyze=self._run_analysis)
        if dlg.exec() == QDialog.Accepted:
            old_c = self.dc.settings.constraints
            new_c = dlg.settings
            self.dc.settings.constraints = new_c
            # Nach dem Übernehmen der Constraints: Konflikte neu bewerten und Anzeige aktualisieren
            self.dc.evaluate_conflicts()
            # Faire Tagesverteilung neu bewerten
            try:
                self.dc.evaluate_fair_day_distribution()
            except Exception:
                pass
            self.dc.dataChanged.emit()
            self.refresh_views()
            # Dirty-Flag nur setzen, wenn sich etwas geändert hat
            try:
                changed = False
                if getattr(old_c, "__dict__", None) is not None and getattr(new_c, "__dict__", None) is not None:
                    changed = old_c.__dict__ != new_c.__dict__
                else:
                    changed = repr(old_c) != repr(new_c)
                if changed:
                    self.dc.mark_dirty_and_emit()
            except Exception:
                self.dc.mark_dirty_and_emit()

    def _run_analysis(self, parent, constraints):
        if self._solver_is_running():
            QMessageBox.information(parent, "Solver läuft",
                                    "Die Analyse ist nach Abschluss der laufenden Zuteilung verfügbar.")
            return
        try:
            inputs = self.dc.solver_inputs(constraints)
        except ValueError as error:
            QMessageBox.warning(parent, "Ungültige Bedingungen", str(error))
            return
        dialog = AnalysisDialog(parent, inputs)
        dialog.exec()
        dialog.deleteLater()

    def on_assign(self):
        if not self.dc.exams:
            QMessageBox.information(self, "Hinweis", "Bitte zuerst Prüfungen importieren.")
            return
        if self._solver_is_running():
            QMessageBox.information(self, "Solver läuft", "Ein Planungsdurchlauf ist bereits aktiv. Bitte warten Sie auf dessen Abschluss.")
            return

        rooms = [
            str(room or "").strip()
            for room in (getattr(self.dc.settings, "rooms", None) or [])
            if str(room or "").strip()
        ]
        if not rooms:
            QMessageBox.information(
                self,
                "Hinweis",
                "Bitte legen Sie unter Einstellungen > Räume mindestens einen Prüfungsraum an.",
            )
            return

        try:
            n_slots = int(getattr(self.dc.settings.time, "n_slots", 0) or 0)
        except (AttributeError, TypeError, ValueError):
            n_slots = 0
        if n_slots < 1:
            QMessageBox.information(
                self,
                "Hinweis",
                "Bitte legen Sie unter Einstellungen > Zeit mindestens einen Slot pro Tag fest.",
            )
            return

        constraints = self.dc.settings.constraints
        blocked_days = {
            str(token or "").strip()
            for token in (getattr(constraints, "no_exam_days", None) or [])
            if str(token or "").strip()
        }
        available_days = [
            f"{day}{week}"
            for week in K.WEEKS
            for day in K.DAYS
            if f"{day}{week}" not in blocked_days
        ]
        if not available_days:
            QMessageBox.information(
                self,
                "Hinweis",
                "Alle Tage der Planungswochen sind gesperrt. Bitte geben Sie unter Einstellungen > Bedingungen mindestens einen Prüfungstag frei.",
            )
            return

        self.logWin.prepare_for_solver(clear_previous_log=True)
        self.logWin.show()
        self.dc.status("Solver gestartet...")

        # Thread + Worker starten
        self._solver_pending = True
        self.thread = QThread(self)
        self.worker = SolverWorker(self.dc)
        self.worker.moveToThread(self.thread)

        self.thread.started.connect(self.worker.run)
        self.worker.finished.connect(self._on_solver_finished)
        self.worker.error.connect(self._on_solver_error)
        # Thread beenden/aufräumen
        self.worker.finished.connect(self.thread.quit)
        self.worker.finished.connect(self.worker.deleteLater)
        self.worker.error.connect(self.thread.quit)
        self.worker.error.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)

        self.thread.start()

    def _on_solver_finished(self, schedule_rows, status):
        self._solver_pending = False
        report = getattr(self.dc, "solver_feedback", {})
        if status not in (K.cp_model.OPTIMAL, K.cp_model.FEASIBLE):
            self.logWin.progress.finish(status)
            self.dc.status(report.get("summary", f"Solver beendet: {K.status_to_str(status)}"))
            self._show_solver_feedback(report, status)
            return
        # Plan in GUI bernehmen
        # Wichtig: Items ohne zugewiesenen Raum (leer/None) sind "geparkt" und
        # erhalten Woche/Tag/SlotIndex/Uhrzeit = None sowie Raum = "".
        schedule = []
        for r in schedule_rows:
            raum_in = r.get("Raum")
            is_parking = (raum_in is None) or (str(raum_in).strip() == "")
            if is_parking:
                woche = None
                tag = None
                slot = None
                raum_out = ""
            else:
                woche = r.get("Woche")
                tag = r.get("Tag")
                slot = r.get("SlotIndex")
                raum_out = raum_in
            schedule.append(ScheduleItem(
                ExamIdx=r.get("ExamIdx"),
                Schueler=r.get("Schueler"),
                Fach=r.get("Fach"),
                Thema=r.get("Thema"),
                Pruefer=r.get("Pruefer"),
                Beisitzer=r.get("Beisitzer"),
                Woche=woche,
                Tag=tag,
                SlotIndex=slot,
                Raum=raum_out
            ))
        self.dc.schedule = schedule
        self.dc.clear_history()
        # Nach Solverlauf Konflikte berechnen
        self.dc.evaluate_conflicts()
        # Faire Tagesverteilung neu bewerten
        self.dc.evaluate_fair_day_distribution()
        self.dc.dataChanged.emit()
        parked_count = sum(not item.Raum for item in self.dc.schedule)
        self.dc.status(f"Zuteilung abgeschlossen: {len(self.dc.schedule) - parked_count} Prüfungen mit Raum, "
                       f"{parked_count} im Parkplatz. Ergebnisbericht beachten.")
        self.refresh_views()
        # Nach Solverlauf gilt der neue Plan als geändert
        self.dc._dirty = True
        # Zählung nach Solverlauf aktualisieren
        self._update_day_counts_label()
        # Schülerabstände stehen bereits im Zeitmodellbericht, Fachkontingente
        # in der Auswertung des übernommenen Plans.
        live_issues = []
        for item in self.dc.schedule:
            level, reasons = self.dc.conflict_map.get(item.ExamIdx, (None, []))
            if level == "soft" and PREFERRED_SLOT_WARNING in reasons and not has_subject_quota_warning(reasons):
                report.setdefault("wishes", []).append(
                    f"Startwunsch für {item.Schueler} ({item.Fach}) am {item.Tag}{item.Woche} "
                    f"in Raum {item.Raum}. Beginn in Slot {item.SlotIndex + 1} statt Slot 2."
                )
            other_reasons = [reason for reason in reasons
                             if reason not in (PREFERRED_SLOT_WARNING, STUDENT_GAP_WARNING)
                             and not reason.startswith(SUBJECT_QUOTA_WARNING)]
            if level in ("hard", "soft") and other_reasons:
                live_issues.append(f"Prüfung #{item.ExamIdx}: {'harte Regel' if level == 'hard' else 'Wunsch'}: "
                                   + "; ".join(other_reasons))
        if live_issues:
            report.setdefault("room_notes", []).extend(live_issues)
        late_students = {}
        for item in self.dc.schedule:
            if self.dc.fair_day_map.get(item.ExamIdx):
                late_students.setdefault(item.Schueler, []).append(item.SlotIndex)
        for student, slots in late_students.items():
            report.setdefault("wishes", []).append(
                f"Späte Prüfungslagen {student}: Slotindexsumme {sum(slots)} "
                f"statt höchstens {self.dc.settings.constraints.fair_day_distribution_slotsum} "
                "(GUI-Bewertung, kein Solverziel).")
        self.logWin.progress.finish(status)
        self._show_solver_feedback(report, status)

    def _show_solver_feedback(self, report, status):
        """Kompakter Abschluss mit vollständigen, kopierbaren Diagnosedetails."""
        box = QMessageBox(self)
        box.setWindowTitle("Solver – Ergebnis und Hinweise")
        box.setTextFormat(Qt.PlainText)
        box.setIcon(QMessageBox.Information if status in (K.cp_model.OPTIMAL, K.cp_model.FEASIBLE)
                    else QMessageBox.Warning)
        box.setText(report.get("summary", f"Solverstatus: {K.status_to_str(status)}"))
        if status in (K.cp_model.OPTIMAL, K.cp_model.FEASIBLE):
            hints = report.get("findings", []) + report.get("room_notes", [])
            wishes = report.get("wishes", [])
            quota_excess = report.get("subject_quota_excess", 0)
            quota_notice = f"Fachkontingent: {quota_excess} Prüfungen über der Parallelitätsgrenze.\n" if quota_excess else ""
            box.setInformativeText(f"{len(wishes)} Hinweise zu Wünschen; "
                                   f"{len(hints)} Hinweise zu Modellgrenzen/Raumplan.\n"
                                   f"{quota_notice}"
                                   "Die Meldungen finden Sie unter Details.")
        else:
            findings = report.get("findings", [])
            box.setInformativeText(f"{len(findings)} Hinweise zu Engstellen; "
                                   f"{len(report.get('suggestions', []))} Hinweise zu nächsten Schritten.\n"
                                   "Der bisherige Plan bleibt erhalten. Die Meldungen finden Sie unter Details.")
        box.setDetailedText(K.format_feedback(report))
        def enlarge_feedback():
            # Erst nach der initialen Qt-Layoutberechnung skalieren. Eine
            # unsichtbare Breitenvorgabe bleibt auch beim Auf-/Zuklappen erhalten.
            grid = box.layout()
            margins = grid.contentsMargins()
            target_width = round(box.width() * 1.5)
            width = target_width - margins.left() - margins.right()
            width_guard = QWidget(box)
            width_guard.setMinimumWidth(width)
            width_guard.setFixedHeight(0)
            grid.addWidget(width_guard, grid.rowCount(), 0, 1, grid.columnCount())
            details = box.findChild(QTextEdit)
            if details is not None:
                details.setFixedHeight(round(details.height() * 1.5))
            box.adjustSize()
            def correct_width():
                # QMessageBox ergänzt Abstände beim nächsten Layoutdurchlauf.
                width_guard.setMinimumWidth(max(0, width - (box.width() - target_width)))
                box.adjustSize()
            QTimer.singleShot(0, correct_width)
        QTimer.singleShot(0, enlarge_feedback)
        box.exec()

    def _apply_after_undo_redo(self, msg: Optional[str]):
        if msg is None:
            return
        # Nach Undo/Redo: Konflikte neu, Views aktualisieren, Status zeigen
        self.dc.clear_highlight()
        self.dc.evaluate_conflicts()
        self.dc.evaluate_fair_day_distribution()
        # Sicherstellen, dass alle geplanten Items eine konsistente Uhrzeit haben
        try:
            for it in getattr(self.dc, "schedule", []) or []:
                self.dc.recompute_item_time(it)
        except Exception:
            pass
        self.dc.dataChanged.emit()
        self.refresh_views()
        if self.examsDialog is not None:
            try:
                self.examsDialog.sync_beisitzer_from_dc()
            except Exception:
                pass
        self.statusBar().showMessage(msg, 4000)
        self._update_undo_redo_actions()
        # Undo/Redo bedeutet geänderte Daten (bis zum nächsten Speichern)
        self.dc._dirty = True
        # Zählung aktualisieren
        self._update_day_counts_label()

    def _run_history_action(self, action):
        if self._solver_is_running():
            QMessageBox.information(self, "Solver läuft", "Bitte warten Sie auf den Abschluss des Solverlaufs.")
            return
        try:
            msg = action()
        except InvalidPlanChange as error:
            QMessageBox.warning(self, "Änderung nicht möglich", str(error))
            return
        self._apply_after_undo_redo(msg)

    def on_undo(self):
        self._run_history_action(self.dc.undo)

    def on_redo(self):
        self._run_history_action(self.dc.redo)

    def on_search(self):
        dlg = SearchDialog(self)
        if dlg.exec() == QDialog.Accepted:
            crit = dlg.criteria()
            if not crit:
                return
            # Highlight-Modus "search" aktivieren, Wert ist das Kriterien-Dict
            self.dc.highlight_mode = "search"
            self.dc.highlight_value = crit
            # Views aktualisieren
            self.refresh_views()
            self.statusBar().showMessage("Suchhervorhebung aktiv", 6000)

    def _update_undo_redo_actions(self):
        can_u = self.dc.can_undo()
        can_r = self.dc.can_redo()
        if hasattr(self, "act_undo"):
            self.act_undo.setEnabled(can_u)
        if hasattr(self, "act_redo"):
            self.act_redo.setEnabled(can_r)

    def _on_solver_error(self, msg: str):
        self._solver_pending = False
        self.logWin.progress.finish(None)
        self.dc.report_error("Solver-Fehler", Exception(msg))
        QMessageBox.critical(self, "Fehler", msg)

    def on_errors(self):
        self.logWin.show()

    def menu_send_feedback(self):
        try:
            from PySide6.QtGui import QDesktopServices
            from PySide6.QtCore import QUrl
            QDesktopServices.openUrl(QUrl("mailto:guenther.klauser@chgts.de"))
        except Exception:
            QMessageBox.critical(self, "Fehler", "Konnte das E-Mail-Programm nicht öffnen.")

    # Menü-Handler – Einstellungen -> Lehrkräfte -> Belastungsparameter
    def on_workload_params(self):
        try:
            dlg = WorkloadDialog(self, self.dc)
        except Exception as e:
            QMessageBox.critical(self, "Fehler", f"Dialog konnte nicht erstellt werden:\n{e}")
            return
        if dlg.exec():
            # Werte wurden bereits im Dialog in dc.settings geschrieben.
            # Belastung neu berechnen und UI aktualisieren
            try:
                self.dc.calculate_belastung()
            except Exception:
                pass
            # Falls TeachersDialog offen ist: soft refresh
            self._maybe_refresh_teachers_dialog()
            # Dirty-Flag setzen analog anderer Settings-Dialoge
            self.dc._dirty = True

    # Hilfsfunktion – falls TeachersDialog offen, neu laden/auffrischen
    def _maybe_refresh_teachers_dialog(self):
        try:
            # Durch Kinder gehen und TeachersDialog finden
            for w in self.findChildren(QWidget):
                if isinstance(w, TeachersDialog):
                    # einfache Aktualisierung: dc.calculate_belastung schon erfolgt,
                    # wir stoßen ein Daten-Refresh im Dialog an
                    if hasattr(w, "_load_teachers"):
                        w._load_teachers()
                    break
        except Exception:
            pass
     
    def menu_info(self):
        try:
            dlg = QDialog(self)
            dlg.setWindowTitle("Info")
            dlg.resize(370, 360)
            layout = QVBoxLayout(dlg)

            title = QLabel("KoPlaS – Kolloquium-Planungs-System")
            title.setWordWrap(True)
            title.setStyleSheet("font-weight: bold; font-size: 14px;")
            layout.addWidget(title)

            txt = QTextEdit()
            txt.setReadOnly(True)
            txt.setPlainText(
                "KoPlaS\n\n"
                "Version: " + Version + "\n"
                "Software zur Planung der Kolloquiumsprüfungen in der PuLSt des bayerischen Gymnasiums.\n"
                "Funktionen: Datenimport aus ASV, Solver-basierte Zeitzuteilung mit Raumoptimierung (CP-SAT und MIP Solver - verwendetes Paktet: ortools), manuelle Anpassungen mit Livevorschau und Prüfen der Rahmenbedingungen, Export als Wordplan, Statistik und Belastungsanalyse.\n\n"
                 "Python-Quellcode ist beim Verfasser erhältlich.\n\n"
                "Entwickelt für schulische Einsatzszenarien. Lizensiert unter CC BY-NC 3.0 DE\n\n"
                "Kontakt/Feedback: guenther.klauser@chgts.de\n"
            )
            layout.addWidget(txt)

            btn = QPushButton("Schließen")
            btn.clicked.connect(dlg.accept)
            layout.addWidget(btn)

            dlg.exec()
        except Exception:
            QMessageBox.critical(self, "Fehler", "Info-Fenster konnte nicht geöffnet werden.")

    def on_drop_result(self, row: int, col: int, exam_idx: int, msg: str):
        self.statusBar().showMessage(msg, 5000)
        # Nach einem erfolgreichen Move: temporre Hervorhebung deaktivieren
        self.dc.clear_highlight()
        self.dc.evaluate_conflicts()
        self.dc.evaluate_fair_day_distribution()
        self.dc.dataChanged.emit()
        self._update_undo_redo_actions()
        # Zählung aktualisieren
        self._update_day_counts_label()

    # Dateiname wird hier bewusst nicht aktualisiert (kein Dateiwechsel/-speichern)
    # -------------------------
    # Helfer: Dateiname in Statusleiste aktualisieren
    # -------------------------
    def _update_file_label(self):
        #Setzt das rechte, permanente Status-Label auf den Basename der aktuell geffneten Datei.
        #Wenn kein Pfad vorhanden ist, bleibt das Label leer.
        try:
            path = getattr(self.dc, "last_open_path", None)
            if path and str(path).strip() != "":
                name = os.path.basename(str(path))
                self.file_label.setText(name)
            else:
                self.file_label.setText("")
        except Exception:
            try:
                self.file_label.setText("")
            except Exception:
                pass

    def _update_day_counts_label(self):
        """
        Baut den Text 'Woche 1: a|b|c|d|e - Woche 2: f|g|h|i|j' anhand der
        vollständig geplanten Prüfungen (Woche, Tag, SlotIndex, Uhrzeit gesetzt und Raum != "").
        Zeigt den Text links vom Dateinamen, getrennt durch ' | ' (vom Dateinamen).
        """
        try:
            # Zähler initialisieren
            w1 = [0, 0, 0, 0, 0]  # Mo..Fr
            w2 = [0, 0, 0, 0, 0]
            for it in getattr(self.dc, "schedule", []) or []:
                if (
                    it.Woche is not None and
                    it.Tag is not None and
                    it.SlotIndex is not None and
                    (it.Raum or "") != ""
                ):
                    try:
                        d_idx = DAY_INDEX.get(str(it.Tag), None)
                        if d_idx is None:
                            continue
                        if int(it.Woche) == 1:
                            w1[d_idx] += 1
                        elif int(it.Woche) == 2:
                            w2[d_idx] += 1
                    except Exception:
                        continue
            txt = f"Woche 1: {w1[0]}|{w1[1]}|{w1[2]}|{w1[3]}|{w1[4]} - Woche 2: {w2[0]}|{w2[1]}|{w2[2]}|{w2[3]}|{w2[4]}"
            # Der Trenner zum Dateinamen wird im Layout durch die Reihenfolge der Permanent-Widgets erreicht.
            # Hier nur den Zähltext selbst setzen.
            self.count_label.setText(txt)
        except Exception:
            # Fallback: leeren Text setzen
            try:
                self.count_label.setText("")
            except Exception:
                pass

    def on_log(self, msg: str):
        # Optional: Log nicht in die Statusleiste schreiben, um User-Feedback (Drop) nicht zu überdecken
        # self.statusBar().showMessage(msg, 1500)
        # Oder: nur im LogWindow anzeigen (bereits der Fall), hier nichts tun:
        pass

    def on_status(self, msg: str):
        self.status_label.setText(msg)

    def refresh_views(self):
        self.leftView.setModel(LeftModel(self.dc))
        rm = RightModel(self.dc)
        rm.dropped.connect(self.on_drop_result)
        self.rightView.setModel(rm)
        self.rightView.setItemDelegate(RightDelegate(self.dc, self.rightView))
        self.rightView.verticalHeader().setVisible(False)
        self.rightView.verticalHeader().setDefaultSectionSize(BLOCK_HEIGHT_MAX)
        self.rightView.verticalHeader().setMinimumSectionSize(BLOCK_HEIGHT_MIN)
        self.rightView.horizontalHeader().setSectionResizeMode(QHeaderView.Fixed)
        self.rightView.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.rightView.setHorizontalScrollMode(QTableView.ScrollPerPixel)
        
        hh = self.rightView.horizontalHeader()
        hh.setSectionResizeMode(QHeaderView.Fixed)
        for i in range(max(1, len(rm.rooms))):
            room_name = rm.rooms[i]
            self.rightView.setColumnWidth(i, 150)
        # Header-Kontextmenü auch nach Model-Wechsel erneut sicherstellen
        try:
            hh.setContextMenuPolicy(Qt.CustomContextMenu)
            hh.customContextMenuRequested.connect(self.on_rightview_header_context_menu)
        except Exception:
            pass

        # Parkplatz-View aktualisieren
        self.parkingModel = ParkingModel(self.dc)
        self.parkingModel.dropped.connect(lambda msg: self.statusBar().showMessage(msg, 3000))
        self.parkingView.setModel(self.parkingModel)
        self.parkingView.setItemDelegate(ParkingDelegate(self.dc, self.parkingView))
        self.parkingView.verticalHeader().setVisible(False)
        self.parkingView.verticalHeader().setDefaultSectionSize(BLOCK_HEIGHT_MAX)
        self.parkingView.verticalHeader().setMinimumSectionSize(BLOCK_HEIGHT_MIN)
        self.parkingView.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        for i in range(1):
            self.parkingView.setColumnWidth(i, 160)
        self._refresh_workload_table()
        self._update_undo_redo_actions()
        # Nach Refresh auch faire Tagesverteilung neu bewerten (falls UI-nderungen vorher)
        try:
            self.dc.evaluate_fair_day_distribution()
        except Exception:
            pass
        # Nach Refresh sicherstellen, dass das Dateiname-Label dem aktuellen Pfad entspricht
        self._update_file_label()
        # Zählung aktualisieren
        self._update_day_counts_label()

    def _selected_room_day_exam_ids(self, clicked_index, rm: RightModel):
        """Return selected exams and whether the selection is one room/day block."""
        selection = self.rightView.selectionModel()
        selected_indexes = list(selection.selectedIndexes())
        clicked_is_selected = any(
            idx.row() == clicked_index.row() and idx.column() == clicked_index.column()
            for idx in selected_indexes
        )
        if not clicked_is_selected:
            selection.setCurrentIndex(clicked_index, QItemSelectionModel.ClearAndSelect)
            selected_indexes = [clicked_index]

        coordinates = set()
        exam_ids = set()
        for idx in selected_indexes:
            if idx.row() < 0 or idx.row() >= len(rm.rows) or idx.column() < 0 or idx.column() >= len(rm.rooms):
                return [], False
            week, day, slot = rm.rows[idx.row()]
            room = str(rm.rooms[idx.column()])
            coordinates.add((int(week), int(day), room))
            exam_idx = rm.cell_map.get((week, day, slot, room))
            if exam_idx is not None:
                exam_ids.add(int(exam_idx))

        ordered_ids = sorted(exam_ids)
        one_room_day = len(coordinates) == 1
        if len(ordered_ids) > 1 and one_room_day:
            week, day, room = next(iter(coordinates))
            scheduled = {item.ExamIdx: item for item in self.dc.schedule or []}
            one_room_day = (
                room != RightModel.PARKING_ROOM_NAME
                and all(
                    (item := scheduled.get(exam_idx)) is not None
                    and item.Woche == week
                    and item.Tag == DAYS[day]
                    and str(item.Raum or "") == room
                    for exam_idx in ordered_ids
                )
            )
        return ordered_ids, one_room_day

    def change_beisitzer_for_exams(self, exam_ids: List[int]):
        exams_by_id = {exam.idx: exam for exam in self.dc.exams}
        before_values = {
            exam_idx: str(exams_by_id[exam_idx].Beisitzer or "")
            for exam_idx in exam_ids
            if exam_idx in exams_by_id
        }
        if not before_values:
            return
        teacher_codes = sorted({
            str(teacher.Lehrkraft or "").strip()
            for teacher in self.dc.teachers or []
            if str(teacher.Lehrkraft or "").strip()
        })
        dialog = BeisitzerSelectionDialog(self, teacher_codes, len(before_values))
        if dialog.exec() != QDialog.Accepted:
            return
        after_value = dialog.selected_beisitzer
        if after_value is None or all(value == after_value for value in before_values.values()):
            return

        command = EditExamBeisitzerBatchCommand(before_values, after_value)
        command.apply(self.dc)
        self.dc.push_command(command)
        if self.examsDialog is not None:
            self.examsDialog.sync_beisitzer_from_dc()
        self._update_undo_redo_actions()

    def on_rightview_context_menu(self, pos):
        index = self.rightView.indexAt(pos)
        if not index.isValid():
            return
        rm: RightModel = self.rightView.model()
        if not hasattr(rm, "rows") or not hasattr(rm, "rooms"):
            return
        selected_exam_ids, valid_room_day_group = self._selected_room_day_exam_ids(index, rm)
        multiple_exams_selected = len(selected_exam_ids) > 1
        w, d, s = rm.rows[index.row()]
        room = rm.rooms[index.column()]
        cell = rm.cell_map.get((w, d, s, room))
        if cell is None:
            return
        ex = None
        for e in self.dc.exams:
            if e.idx == cell:
                ex = e
                break
        if not ex:
            return
        menu = QMenu(self)
        act_pruefer = QAction("Gleicher Prüfer", self)
        act_pruefer_as_beis = QAction("Gleicher Prüfer als Beisitzer", self)
        act_beis = QAction("Gleicher Beisitzer", self)
        act_beis_as_pruefer = QAction("Gleicher Beisitzer als Prüfer", self)
        act_schueler = QAction("Gleicher Schüler", self)
        act_fach = QAction("Gleiches Fach", self)
        act_edit_beis = QAction("Beisitzer ändern", self)

        # Reihenfolge: Prüfer, Prüfer als Beisitzer, Beisitzer, Beisitzer als Prüfer, Schler, Fach
        menu.addAction(act_pruefer)
        menu.addAction(act_pruefer_as_beis)
        menu.addAction(act_beis)
        menu.addAction(act_beis_as_pruefer)
        menu.addAction(act_schueler)
        menu.addAction(act_fach)
        menu.addSeparator(); menu.addAction(act_edit_beis)

        if multiple_exams_selected:
            for action in (act_pruefer, act_pruefer_as_beis, act_beis, act_beis_as_pruefer, act_schueler, act_fach):
                action.setEnabled(False)
            act_edit_beis.setEnabled(valid_room_day_group)

        chosen = menu.exec(self.rightView.viewport().mapToGlobal(pos))
        if not chosen:
            return
        if chosen == act_pruefer and ex.Pruefer:
            self.dc.highlight_mode = "pruefer"
            self.dc.highlight_value = ex.Pruefer
        elif chosen == act_pruefer_as_beis and ex.Pruefer:
            # Alle Blöcke highlighten, wo Beisitzer == aktueller Prüfer
            self.dc.highlight_mode = "beisitzer"
            self.dc.highlight_value = ex.Pruefer
        elif chosen == act_beis and (ex.Beisitzer or "").strip() != "":
            self.dc.highlight_mode = "beisitzer"
            self.dc.highlight_value = (ex.Beisitzer or "").strip()
        elif chosen == act_beis_as_pruefer and (ex.Beisitzer or "").strip() != "":
            # Alle Blöcke highlighten, wo Prüfer == aktueller Beisitzer
            self.dc.highlight_mode = "pruefer"
            self.dc.highlight_value = (ex.Beisitzer or "").strip()
        elif chosen == act_schueler and ex.Schueler:
            self.dc.highlight_mode = "schueler"
            self.dc.highlight_value = ex.Schueler
        elif chosen == act_fach and ex.Fach:
            m = re.match(r"^\d*([A-Za-z]+)\d*$", ex.Fach)
            core = m.group(1).lower() if m else re.sub(r"\d+", "", ex.Fach).lower()
            if core:
                self.dc.highlight_mode = "fach"
                self.dc.highlight_value = core
            else:
                return
        elif chosen == act_edit_beis:
            self.change_beisitzer_for_exams(selected_exam_ids)
            return
        else:
            return
        # Refresh beider Views
        self.dc.dataChanged.emit()
        self.rightView.viewport().update()
        self.parkingView.viewport().update()

    def on_rightview_header_context_menu(self, pos):
        """
        Kontextmenü auf dem Spaltenkopf der rechten Tabelle (Räume).
        Erlaubt: Raum umbenennen (nur in neuen, nicht existierenden Namen),
        nicht identisch mit prepare_room.
        """
        try:
            # Reentrancy-/Mehrfach-Open-Schutz
            if getattr(self, "_header_menu_open", False):
                return
                
            header = self.rightView.horizontalHeader()
            
            # Sicherstellen, dass nur Custom-ContextMenu genutzt wird
            try:
                if header.contextMenuPolicy() != Qt.CustomContextMenu:
                    header.setContextMenuPolicy(Qt.CustomContextMenu)
            except Exception:
                pass

            logical = header.logicalIndexAt(pos)
            rm: RightModel = self.rightView.model()
            if not hasattr(rm, "rooms") or logical < 0 or logical >= len(rm.rooms):
                return
            old_room = (rm.rooms[logical] or "").strip()
            if old_room == "":
                # leere Platzhalterspalte nicht umbenennen
                return
            menu = QMenu(self)
            act_change = QAction("Raum \u00e4ndern", self)
            act_delete = QAction("Raum l\u00f6schen", self)
            act_add = QAction("Raum hinzuf\u00fcgen", self)
            menu.addAction(act_change)
            menu.addAction(act_delete)
            menu.addAction(act_add)
            # Globalposition zuverlässig vom Header-Viewport ableiten:
            hv = header.viewport() if hasattr(header, "viewport") else header
            # Falls pos nicht vom Header stammt (abhängig vom Signal), vorsichtig mappen:
            if hv is not None and hv.rect().contains(pos):
                global_pos = hv.mapToGlobal(pos)
            else:
                # Fallback: aktuelle Cursorposition verwenden
                global_pos = QCursor.pos()

            # Hilfsfunktionen für Aktionen (synchron nach exec aufrufen)
            def do_room_input():
                new_room, ok = QInputDialog.getText(self, "Raum\u00e4nderung", "Neuer Raumname:", QLineEdit.Normal, old_room)
                if not ok:
                    return
                new_room = (new_room or "").strip()
                if new_room == "" or new_room == old_room:
                    return
                # Geltungsprüfungen:
                # 1) Neuer Raum darf nicht bereits in settings.rooms existieren
                if any((r or "").strip() == new_room for r in (self.dc.settings.rooms or [])):
                    QMessageBox.warning(self, "Ung\u00fcltiger Raum", "Der angegebene Raum existiert bereits in der Raumliste.")
                    return
                # 2) Neuer Raum darf nicht dem Vorbereitungsraum entsprechen
                if (self.dc.settings.prepare_room or "").strip() == new_room:
                    QMessageBox.warning(self, "Ung\u00fcltiger Raum", "Der angegebene Raum stimmt mit dem Vorbereitungsraum \u00fcberein.")
                    return
                # Undo/Redo: als ein Schritt erfassen
                cmd = ChangeRoomCommand(old_room, new_room)
                try:
                    cmd.apply(self.dc)
                except InvalidPlanChange as error:
                    QMessageBox.warning(self, "Änderung nicht möglich", str(error))
                    return
                self.dc.push_command(cmd)
                # UI aktualisieren (Modell neu aufbauen, Spaltenbreiten setzen)
                self.refresh_views()
                self.statusBar().showMessage(f"Raum '{old_room}' umbenannt in '{new_room}'.", 4000)
                        
            def do_room_delete():
                # Schutz: Vorbereitungsraum darf nicht gel\u00f6scht werden
                if (self.dc.settings.prepare_room or "").strip() == old_room:
                    QMessageBox.warning(self, "R\u00e4ume", "Der Vorbereitungsraum kann nicht gel\u00f6scht werden.")
                    return
                # Pr\u00fcfen, ob der Raum belegt ist (analog zu on_rooms)
                conflicts = []
                for it in (self.dc.schedule or []):
                    room = (it.Raum or "").strip()
                    if room == old_room:
                        conflicts.append(room)
                if conflicts:
                    QMessageBox.warning(
                        self,
                        "R\u00e4ume k\u00f6nnen nicht gel\u00f6scht werden",
                        "Der ausgew\u00e4hlte Raum ist aktuell in der Planung belegt und kann nicht gel\u00f6scht werden.\n\n"
                        "Bitte verschieben Sie die betroffenen Pr\u00fcfungen oder parken Sie sie, bevor Sie den Raum entfernen."
                    )
                    return
                # Undo/Redo: DeleteRoomCommand mit Merken der alten Position
                rooms = list(self.dc.settings.rooms or [])
                try:
                    prev_idx = next(i for i, r in enumerate(rooms) if (r or "").strip() == old_room)
                except StopIteration:
                    prev_idx = -1
                if prev_idx < 0:
                    return
                cmd = DeleteRoomCommand(old_room, prev_idx)
                cmd.apply(self.dc)
                self.dc.push_command(cmd)
                self.refresh_views()
                self.statusBar().showMessage(f"Raum '{old_room}' gel\u00f6scht.", 4000)

            def do_room_add():
                # Neuen Raum erfragen
                new_room, ok = QInputDialog.getText(self, "Raum hinzuf\u00fcgen", "Neuer Raumname:", QLineEdit.Normal, "")
                if not ok:
                    return
                new_room = (new_room or "").strip()
                if new_room == "":
                    return
                # Validierung: nicht identisch mit vorhandenem Raum oder Vorbereitungsraum
                if any((r or "").strip() == new_room for r in (self.dc.settings.rooms or [])):
                    QMessageBox.warning(self, "Ung\u00fcltiger Raum", "Der angegebene Raum existiert bereits in der Raumliste.")
                    return
                if (self.dc.settings.prepare_room or "").strip() == new_room:
                    QMessageBox.warning(self, "Ung\u00fcltiger Raum", "Der angegebene Raum stimmt mit dem Vorbereitungsraum \u00fcberein.")
                    return
                # Einfügen direkt rechts neben dem angeklickten Raum
                rooms = list(self.dc.settings.rooms or [])
                try:
                    base_idx = next(i for i, r in enumerate(rooms) if (r or "").strip() == old_room)
                except StopIteration:
                    base_idx = len(rooms) - 1
                insert_pos = max(0, base_idx + 1)
                # Undo/Redo: AddRoomCommand
                cmd = AddRoomCommand(new_room, insert_pos)
                cmd.apply(self.dc)
                self.dc.push_command(cmd)
                self.refresh_views()
                self.statusBar().showMessage(f"Raum '{new_room}' hinzugef\u00fcgt.", 4000)
            
            # Modal/synchron wie im anderen Kontextmenü
            self._header_menu_open = True
            chosen = menu.exec(global_pos)
            if not chosen:
                return
            if chosen == act_change:
                do_room_input()
            elif chosen == act_delete:
                do_room_delete()
            elif chosen == act_add:
                do_room_add()
            # Nach Abarbeitung kurze Pufferzeit, um Release-/weitere Context-Events zu „schlucken“
            QTimer.singleShot(0, lambda: setattr(self, "_header_menu_open", False))
        except Exception as e:
            try:
                QMessageBox.critical(self, "Fehler", f"Raum\u00e4nderung fehlgeschlagen:\n{e}")
            except Exception:
                pass
        finally:
            # Fallback, falls oben vorzeitig returned wurde
            if getattr(self, "_header_menu_open", False):
                QTimer.singleShot(0, lambda: setattr(self, "_header_menu_open", False))

    # Klasse: MainWindow, Methode: on_parking_context_menu
    def on_parking_context_menu(self, pos):
        index = self.parkingView.indexAt(pos)
        if not index.isValid():
            return
        pm: ParkingModel = self.parkingView.model()
        ex_idx = pm.index_to_item(index.row(), index.column())
        if ex_idx is None:
            return
        ex = None
        for e in self.dc.exams:
            if e.idx == ex_idx:
                ex = e
                break
        if not ex:
            return
        menu = QMenu(self)
        act_pruefer = QAction("Gleicher Prüfer", self)
        act_pruefer_as_beis = QAction("Gleicher Prüfer als Beisitzer", self)
        act_beis = QAction("Gleicher Beisitzer", self)
        act_beis_as_pruefer = QAction("Gleicher Beisitzer als Prüfer", self)
        act_schueler = QAction("Gleicher Schüler", self)
        act_fach = QAction("Gleiches Fach", self)
        act_edit_beis = QAction("Beisitzer ändern", self)

        # Reihenfolge: Prüfer, Prüfer als Beisitzer, Beisitzer, Beisitzer als Prüfer, Schler, Fach
        menu.addAction(act_pruefer)
        menu.addAction(act_pruefer_as_beis)
        menu.addAction(act_beis)
        menu.addAction(act_beis_as_pruefer)
        menu.addAction(act_schueler)
        menu.addAction(act_fach)
        menu.addSeparator(); menu.addAction(act_edit_beis)


        chosen = menu.exec(self.parkingView.viewport().mapToGlobal(pos))
        if not chosen:
            return
        if chosen == act_pruefer and ex.Pruefer:
            self.dc.highlight_mode = "pruefer"
            self.dc.highlight_value = ex.Pruefer
        elif chosen == act_pruefer_as_beis and ex.Pruefer:
            # Alle Blöcke highlighten, wo Beisitzer == aktueller Prüfer
            self.dc.highlight_mode = "beisitzer"
            self.dc.highlight_value = ex.Pruefer
        elif chosen == act_beis and (ex.Beisitzer or "").strip() != "":
            self.dc.highlight_mode = "beisitzer"
            self.dc.highlight_value = (ex.Beisitzer or "").strip()
        elif chosen == act_beis_as_pruefer and (ex.Beisitzer or "").strip() != "":
            # Alle Blöcke highlighten, wo Prüfer == aktueller Beisitzer
            self.dc.highlight_mode = "pruefer"
            self.dc.highlight_value = (ex.Beisitzer or "").strip()
        elif chosen == act_schueler and ex.Schueler:
            self.dc.highlight_mode = "schueler"
            self.dc.highlight_value = ex.Schueler
        elif chosen == act_fach and ex.Fach:
            m = re.match(r"^\d*([A-Za-z]+)\d*$", ex.Fach)
            core = m.group(1).lower() if m else re.sub(r"\d+", "", ex.Fach).lower()
            if core:
                self.dc.highlight_mode = "fach"
                self.dc.highlight_value = core
            else:
                return
        elif chosen == act_edit_beis:
            self.change_beisitzer_for_exams([ex.idx])
            return
        else:
            return
        # Refresh beider Views
        self.dc.dataChanged.emit()

    def closeEvent(self, event):
        """
        Beim Beenden prüfen, ob ungespeicherte Änderungen vorliegen.
        Zeige ggf. Speichern-Dialog an. Schließe NUR, wenn
        - keine Änderungen vorliegen, oder
        - der Nutzer Nein gewählt hat, oder
        - das Speichern erfolgreich war.
        """
        # Standard: nicht schließen, bis Logik entscheidet
        event.ignore()
        try:
            # Wenn nichts geändert: direkt schließen
            if not getattr(self.dc, "_dirty", False):
                event.accept()
                return

            ans = QMessageBox.question(
                self,
                "Ungespeicherte Änderungen",
                "Es liegen ungespeicherte Änderungen vor. Möchten Sie vor dem Beenden speichern?",
                QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel,
                QMessageBox.Yes
            )
            if ans == QMessageBox.Cancel:
                # Schließen abbrechen
                return
            if ans == QMessageBox.No:
                # Ohne Speichern schließen
                event.accept()
                return

            # ans == QMessageBox.Yes: Speichern
            target_path = getattr(self.dc, "last_open_path", None)
            if not target_path or str(target_path).strip() == "":
                # Save-As Dialog (Qt-eigen, nicht-nativ, damit deutsch übersetzt)
                start_path = os.path.join(WORK_DIR, "plan.kolloPlan")
                dlg = QFileDialog(self, "Speichern", start_path)
                dlg.setAcceptMode(QFileDialog.AcceptSave)
                dlg.setFileMode(QFileDialog.AnyFile)
                dlg.setNameFilters(["KolloPlan (*.kolloPlan)"])
                dlg.setDefaultSuffix("kolloPlan")
                dlg.setOption(QFileDialog.DontUseNativeDialog, True)
                dlg.setOption(QFileDialog.DontConfirmOverwrite, False)
            
                if not dlg.exec():
                    # Nutzer hat abgebrochen -> Schließen abbrechen
                    return
            
                target_path = dlg.selectedFiles()[0]
            
            try:
                self.dc.save_file(target_path)
                # Nach erfolgreichem Speichern beim Beenden Dateiname-Label aktualisieren
                self._update_file_label()
            except Exception as e:
                QMessageBox.critical(self, "Fehler", f"Speichern fehlgeschlagen:\n{e}")
                # Schließen abbrechen
                return
            
            # Erfolgreich gespeichert -> schließen
            event.accept()
        except Exception:
            # Fallback: bei unerwarteten Fehlern lieber schließen
            event.accept()

# -------------------------
# Dialoge
# -------------------------

#Aktuell ist ImportCSVDialog() ungenutzt, stammt noch aus der Terminalversion mit CLI-Aufruf. Eventuell für Vorschau und Separatoränderungen in Zukunft nutzbar

class ImportCSVDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Import Prüfungen (CSV)")
        layout = QVBoxLayout(self)
        self.pathEdit = QLineEdit(self)
        btn_browse = QPushButton("Datei auswählen...")
        btn_browse.clicked.connect(self.browse)
        top = QHBoxLayout()
        top.addWidget(self.pathEdit)
        top.addWidget(btn_browse)
        layout.addLayout(top)
        box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        layout.addWidget(box)

    def browse(self):
        fn, _ = QFileDialog.getOpenFileName(self, "CSV wählen", "", "CSV (*.csv);;Alle Dateien (*)")
        if fn:
            self.pathEdit.setText(fn)

    def path(self) -> str:
        return self.pathEdit.text().strip()

class RoomsDialog(QDialog):
    def __init__(self, parent, rooms: List[str]):
        super().__init__(parent)
        self.setWindowTitle("Räume")
        self.edit = QLineEdit(", ".join(rooms))
        # Neue Eingabe für Vorbereitungsraum
        self.edit_prepare = QLineEdit()
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Räume (durch Komma getrennt)"))
        layout.addWidget(self.edit)
        layout.addWidget(QLabel("Vorbereitungsraum"))
        layout.addWidget(self.edit_prepare)
        box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        layout.addWidget(box)

    def set_prepare_room(self, prepare_room: str):
        try:
            self.edit_prepare.setText(prepare_room or "")
        except Exception:
            self.edit_prepare.setText("")

    def get_rooms(self) -> List[str]:
        txt = self.edit.text().strip()
        if not txt:
            return []
        return [t.strip() for t in txt.split(",") if t.strip()]

    def get_prepare_room(self) -> str:
        return self.edit_prepare.text().strip()

class TimeDialog(QDialog):
    def __init__(self, parent, t: TimeSettings):
        super().__init__(parent)
        self.setWindowTitle("Zeitstruktur")
        self.t = t
        form = QFormLayout()
        self.spin_slots = QSpinBox()
        self.spin_slots.setRange(0, K.MAX_SLOTS_PER_DAY)
        self.spin_slots.setValue(t.n_slots)

        self.time_start = QTimeEdit()
        hh, mm = 8, 0
        try:
            hh, mm = [int(x) for x in t.start_time.split(":")]
        except Exception:
            pass
        self.time_start.setDisplayFormat("HH:mm")
        self.time_start.setTime(self.time_start.time().fromString(f"{hh:02d}:{mm:02d}", "HH:mm"))

        self.spin_slotlen = QSpinBox(); self.spin_slotlen.setRange(1, 600); self.spin_slotlen.setValue(t.slot_len_min)
        self.spin_break = QSpinBox(); self.spin_break.setRange(0, 600); self.spin_break.setValue(t.break_len_min)
        self.spin_prep_duration = QSpinBox()
        self.spin_prep_duration.setRange(1, 600)
        self.spin_prep_duration.setValue(t.prep_duration_min)
        self.spin_prep_buffer = QSpinBox()
        self.spin_prep_buffer.setRange(0, 600)
        self.spin_prep_buffer.setValue(t.prep_buffer_min)

        self.date_w1 = QDateEdit(); self.date_w1.setCalendarPopup(True)
        self.date_w2 = QDateEdit(); self.date_w2.setCalendarPopup(True)
        if t.week1_date:
            y, m, d = [int(x) for x in t.week1_date.split("-")]
            self.date_w1.setDate(self.date_w1.date().fromString(f"{y:04d}-{m:02d}-{d:02d}", "yyyy-MM-dd"))
        if t.week2_date:
            y, m, d = [int(x) for x in t.week2_date.split("-")]
            self.date_w2.setDate(self.date_w2.date().fromString(f"{y:04d}-{m:02d}-{d:02d}", "yyyy-MM-dd"))

        form.addRow("Anzahl Slots/Tag", self.spin_slots)
        form.addRow("Startzeit", self.time_start)
        form.addRow("Slotlänge (Min)", self.spin_slotlen)
        form.addRow("Pause zwischen Prüfungen (Min)", self.spin_break)
        form.addRow("Vorbereitungsdauer (Min)", self.spin_prep_duration)
        form.addRow("Puffer Vorbereitung → Prüfung (Min)", self.spin_prep_buffer)
        form.addRow("Startdatum Woche 1 (Mo)", self.date_w1)
        form.addRow("Startdatum Woche 2 (Mo)", self.date_w2)

        layout = QVBoxLayout(self)
        layout.addLayout(form)
        box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        layout.addWidget(box)

    def apply(self) -> TimeSettings:
        t = TimeSettings()
        t.n_slots = int(self.spin_slots.value())
        t.start_time = self.time_start.time().toString("HH:mm")
        t.slot_len_min = int(self.spin_slotlen.value())
        t.break_len_min = int(self.spin_break.value())
        t.prep_duration_min = int(self.spin_prep_duration.value())
        t.prep_buffer_min = int(self.spin_prep_buffer.value())
        if self.date_w1.date().isValid():
            t.week1_date = self.date_w1.date().toString("yyyy-MM-dd")
        if self.date_w2.date().isValid():
            t.week2_date = self.date_w2.date().toString("yyyy-MM-dd")
        return t

class ConstraintsDialog(QDialog):
    def __init__(self, parent, c: ConstraintsSettings, n_slots: int, *, on_analyze=None):
        super().__init__(parent)
        self.setWindowTitle("Bedingungen")
        self.c = c
        self.settings = c
        self._on_analyze = on_analyze
        layout = QVBoxLayout(self)
        form = QFormLayout()

        # Harte
        self.cb_s1w = QCheckBox(); self.cb_s1w.setChecked(c.hard_student_one_per_week)
        self.cb_group = QCheckBox(); self.cb_group.setChecked(c.hard_grouping_enabled)
        self.spin_group = QSpinBox(); self.spin_group.setRange(2, 5); self.spin_group.setValue(c.grouping_block_size or 2); self.spin_group.setEnabled(self.cb_group.isChecked())
        self.cb_unav = QCheckBox(); self.cb_unav.setChecked(c.hard_unavailability)
        self.edit_unav = QPlainTextEdit(); self.edit_unav.setPlaceholderText("Format:\nName: Mo1, Di2\nName2: Mi1\n..."); self.edit_unav.setEnabled(self.cb_unav.isChecked())
        if c.unavailability:
            txt = []
            for k, lst in c.unavailability.items():
                txt.append(f"{k}: {', '.join(lst)}")
            self.edit_unav.setPlainText("\n".join(txt))
        self.cb_min_gap = QCheckBox(); self.cb_min_gap.setChecked(c.hard_min_gap_days_same_student is not None)
        self.spin_min_gap = QSpinBox(); self.spin_min_gap.setRange(0, 10); self.spin_min_gap.setEnabled(self.cb_min_gap.isChecked())
        if c.hard_min_gap_days_same_student is not None:
            self.spin_min_gap.setValue(c.hard_min_gap_days_same_student)
        self.cb_no_exam = QCheckBox(); self.cb_no_exam.setChecked(c.hard_no_exam_days_enabled)
        self.edit_no_exam = QLineEdit(", ".join(c.no_exam_days or [])); self.edit_no_exam.setEnabled(self.cb_no_exam.isChecked())
        self.cb_max_days = QCheckBox(); self.cb_max_days.setChecked(c.hard_max_days_per_teacher_enabled)
        self.spin_max_days = QSpinBox(); self.spin_max_days.setRange(1, 10); self.spin_max_days.setEnabled(self.cb_max_days.isChecked())
        if c.hard_max_days_per_teacher_K is not None:
            self.spin_max_days.setValue(c.hard_max_days_per_teacher_K)
        self.spin_max_days.setRange(0, self._available_exam_days())
        self.edit_max_days = self._limit_editor(c.max_days_by_teacher)
        self.edit_max_per_day = self._limit_editor(c.max_per_day_by_teacher)
        self.max_slots = max(0, int(n_slots or 0))
        self.spin_max_per_day = QSpinBox()
        self.spin_max_per_day.setRange(0, self.max_slots)
        self.spin_max_per_day.setValue(c.default_max_per_day)

        # Weiche Regeln
        self.cb_soft_gap = QCheckBox(); self.cb_soft_gap.setChecked(c.soft_desired_gap_days_same_student is not None)
        self.spin_soft_gap = QSpinBox(); self.spin_soft_gap.setRange(0, 10); self.spin_soft_gap.setEnabled(self.cb_soft_gap.isChecked())
        if c.soft_desired_gap_days_same_student is not None:
            self.spin_soft_gap.setValue(c.soft_desired_gap_days_same_student)
        self.cb_min_rooms = QCheckBox(); self.cb_min_rooms.setChecked(c.soft_minimize_rooms_used)
        self.cb_pref_second = QCheckBox(); self.cb_pref_second.setChecked(c.soft_prefer_second_slot_start)
        self.spin_pref_weight = QSpinBox(); self.spin_pref_weight.setRange(1, 100); self.spin_pref_weight.setValue(c.weight_prefer_second_slot); self.spin_pref_weight.setEnabled(self.cb_pref_second.isChecked())
        self.cb_ignore_empty_beisitzer = QCheckBox(); self.cb_ignore_empty_beisitzer.setChecked(getattr(c, "ignore_empty_beisitzer", True))
        # Neue Option: faire Tagesverteilung
        self.cb_fair = QCheckBox(); self.cb_fair.setChecked(getattr(c, "fair_day_distribution_enabled", False))
        self.spin_fair = QSpinBox(); self.spin_fair.setRange(4, 6); self.spin_fair.setValue(getattr(c, "fair_day_distribution_slotsum", 4)); self.spin_fair.setEnabled(self.cb_fair.isChecked())

        # Limits/Gewichte
        self.spin_cp_time = QSpinBox(); self.spin_cp_time.setRange(1, MAX_CP_TIME_LIMIT); self.spin_cp_time.setValue(c.cp_time_limit_sec)
        self.spin_mip_time = QSpinBox(); self.spin_mip_time.setRange(1, MAX_MIP_TIME_LIMIT); self.spin_mip_time.setValue(c.mip_room_time_limit_sec)
        self.spin_second = QSpinBox(); self.spin_second.setRange(0, 100000); self.spin_second.setValue(c.SECOND_SLOT_WEIGHT)
        self.spin_balance = QSpinBox(); self.spin_balance.setRange(0, 100000); self.spin_balance.setValue(c.DAY_WEIGHT_BALANCE)

        self.cb_group.toggled.connect(self.spin_group.setEnabled)
        self.cb_unav.toggled.connect(self.edit_unav.setEnabled)
        self.cb_min_gap.toggled.connect(self.spin_min_gap.setEnabled)
        self.cb_no_exam.toggled.connect(lambda on: self.edit_no_exam.setEnabled(on))
        self.cb_max_days.toggled.connect(self.spin_max_days.setEnabled)
        self.cb_max_days.toggled.connect(self.edit_max_days.setEnabled)
        self.edit_no_exam.textChanged.connect(self._update_teacher_day_ranges)
        self.cb_no_exam.toggled.connect(self._update_teacher_day_ranges)
        self.spin_max_days.setEnabled(self.cb_max_days.isChecked())
        self.edit_max_days.setEnabled(self.cb_max_days.isChecked())
        self.cb_pref_second.toggled.connect(self.spin_pref_weight.setEnabled)
        self.cb_soft_gap.toggled.connect(self.spin_soft_gap.setEnabled)
        self.cb_fair.toggled.connect(self.spin_fair.setEnabled)

        form.addRow(QLabel("<b>Harte Regeln</b>"))
        form.addRow("Genau eine Prüfung pro Woche (hart)", self.cb_s1w)
        hl = QHBoxLayout(); hl.addWidget(self.cb_group); hl.addWidget(QLabel("Blockgröße:")); hl.addWidget(self.spin_group)
        form.addRow("Kopplungen (hart)", hl)
        form.addRow("Abwesenheiten beachten (hart)", self.cb_unav)
        form.addRow("Abwesenheiten (Name: Mo1, Di2 ...)", self.edit_unav)
        hl2 = QHBoxLayout(); hl2.addWidget(self.cb_min_gap); hl2.addWidget(QLabel("Abstand (Tage):")); hl2.addWidget(self.spin_min_gap)
        form.addRow("Min. Abstand gleicher Schüler (hart)", hl2)
        form.addRow("Tage ohne Prüfungen (hart)", self.cb_no_exam)
        form.addRow("Liste Tage (z.B. Mo1, Di2)", self.edit_no_exam)
        hl3 = QHBoxLayout(); hl3.addWidget(self.cb_max_days); hl3.addWidget(QLabel("Max. Prüfungstage/Person:")); hl3.addWidget(self.spin_max_days)
        form.addRow("Max. Tage pro Lehrkraft (hart)", hl3)
        form.addRow("Individuelle Prüfungstage (Kürzel: Zahl)", self.edit_max_days)
        form.addRow("Max. Prüfungen/Tag pro Lehrkraft", self.spin_max_per_day)
        form.addRow("Individuelle Prüfungen/Tag (Kürzel: Zahl)", self.edit_max_per_day)

        form.addRow(QLabel("<br><b>Weiche Regeln</b>"))
        hl4 = QHBoxLayout(); hl4.addWidget(self.cb_soft_gap); hl4.addWidget(QLabel("gewünschter Abstand in Tagen:")); hl4.addWidget(self.spin_soft_gap)
        form.addRow("Abstand gleicher Schüler (weich)", hl4)
        form.addRow("Min. Räume (weich)", self.cb_min_rooms)
        self.edit_subject_quotas = self._limit_editor(c.subject_quotas, "Ein Fachkern pro Zeile, z. B.\npug: 4")
        form.addRow("Fachkontingente (Fachkern: Zahl)", self.edit_subject_quotas)
        hl5 = QHBoxLayout(); hl5.addWidget(self.cb_pref_second); hl5.addWidget(QLabel("Gewicht:")); hl5.addWidget(self.spin_pref_weight)
        form.addRow("Start im 2. Slot (weich)", hl5)
        form.addRow("Strafe 2. Slot", self.spin_second)
        form.addRow("Strafe gleichmäßige Tagesverteilung", self.spin_balance)

        form.addRow(QLabel("<br><b>Weitere Einstellungen</b>"))
        form.addRow("Leere Beisitzer ignorieren", self.cb_ignore_empty_beisitzer)
        hl_fair = QHBoxLayout(); hl_fair.addWidget(self.cb_fair); hl_fair.addWidget(QLabel("Slotsumme:")); hl_fair.addWidget(self.spin_fair)
        form.addRow("faire Tagesverteilung", hl_fair)
        form.addRow("Zeitlimit Zuteilung (s)", self.spin_cp_time)
        form.addRow("Zeitlimit Raumoptimierung (s)", self.spin_mip_time)

        layout.addLayout(form)
        box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        if on_analyze is not None:
            analysis = box.addButton("Analyse", QDialogButtonBox.ActionRole)
            analysis.setAutoDefault(False)
            analysis.clicked.connect(self._analyze)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        layout.addWidget(box)
        # Nach dem Schließen dieses Dialogs könnte der Splitter neu layouten
        # -> initiale Größen erneut setzen, um graue Bereiche zu vermeiden
        QTimer.singleShot(0, getattr(self.parent(), "_init_splitter_sizes", lambda: None))

    @staticmethod
    def _limit_editor(limits: Dict[str, int], placeholder="Ein Kürzel pro Zeile, z. B.\nAB: 3\nCD: 5") -> QPlainTextEdit:
        editor = QPlainTextEdit()
        editor.setPlaceholderText(placeholder)
        editor.setPlainText("\n".join(f"{code}: {value}" for code, value in limits.items()))
        editor.setFixedHeight(editor.fontMetrics().lineSpacing() * 4 + 12)
        return editor

    @staticmethod
    def _parse_limits(editor: QPlainTextEdit, label: str, maximum: Optional[int] = None, *,
                      subject_keys: bool = False) -> Dict[str, int]:
        limits = {}
        key_label = "Fachkern" if subject_keys else "Kürzel"
        for line_number, line in enumerate(editor.toPlainText().splitlines(), 1):
            if not line.strip():
                continue
            match = re.fullmatch(r"\s*([^:\s,]+)\s*:\s*([0-9]+)\s*", line)
            if match is None:
                raise ValueError(f"{label}, Zeile {line_number}: Erwartet wird „{key_label}: Zahl“.")
            code, number = match.groups()
            if subject_keys:
                if not code.isalpha():
                    raise ValueError(f"{label}, Zeile {line_number}: Der Fachkern darf nur Buchstaben enthalten.")
                code = K.subject_core(code)
            if code in limits:
                raise ValueError(f"{label}, Zeile {line_number}: {key_label} {code} ist doppelt eingetragen.")
            value = int(number)
            if maximum is not None and value > maximum:
                raise ValueError(f"{label}, Zeile {line_number}: Erlaubt sind Werte von 0 bis {maximum}.")
            limits[code] = value
        return limits

    def accept(self):
        try:
            self.settings = self.apply()
        except ValueError as exc:
            QMessageBox.warning(self, "Ungültige Bedingungen", str(exc))
            return
        super().accept()

    def _analyze(self):
        try:
            constraints = self.apply()
        except ValueError as error:
            QMessageBox.warning(self, "Ungültige Bedingungen", str(error))
            return
        self._on_analyze(self, constraints)

    def apply(self) -> ConstraintsSettings:
        c = ConstraintsSettings()
        c.hard_student_one_per_week = self.cb_s1w.isChecked()
        c.hard_grouping_enabled = self.cb_group.isChecked()
        c.grouping_block_size = int(self.spin_group.value()) if c.hard_grouping_enabled else None
        c.hard_unavailability = self.cb_unav.isChecked()
        if c.hard_unavailability:
            unav = {}
            for number, line in enumerate(self.edit_unav.toPlainText().splitlines(), 1):
                line = line.strip()
                if not line:
                    continue
                name, separator, tokens = line.partition(":")
                if not separator or not name.strip():
                    raise ValueError(f"Abwesenheiten, Zeile {number}: Erwartet wird „Kürzel: Mo1, Di2“.")
                tok_list = [t.strip() for t in tokens.split(",") if t.strip()]
                unav[name.strip()] = tok_list
            c.unavailability = unav
        c.hard_min_gap_days_same_student = int(self.spin_min_gap.value()) if self.cb_min_gap.isChecked() else None
        c.hard_no_exam_days_enabled = self.cb_no_exam.isChecked()
        c.no_exam_days = [t.strip() for t in self.edit_no_exam.text().split(",") if t.strip()] if c.hard_no_exam_days_enabled else []
        c.hard_max_days_per_teacher_enabled = self.cb_max_days.isChecked()
        c.hard_max_days_per_teacher_K = int(self.spin_max_days.value()) if c.hard_max_days_per_teacher_enabled else None
        c.max_days_by_teacher = self.c.max_days_by_teacher.copy()
        if c.hard_max_days_per_teacher_enabled:
            c.max_days_by_teacher = self._parse_limits(
                self.edit_max_days, "Individuelle Prüfungstage", self._available_exam_days()
            )

        c.soft_desired_gap_days_same_student = int(self.spin_soft_gap.value()) if self.cb_soft_gap.isChecked() else None
        c.soft_minimize_rooms_used = self.cb_min_rooms.isChecked()
        c.subject_quotas = self._parse_limits(self.edit_subject_quotas, "Fachkontingente", subject_keys=True)
        c.max_per_day_by_teacher = self._parse_limits(
            self.edit_max_per_day, "Individuelle Prüfungen/Tag", self.max_slots
        )
        c.default_max_per_day = int(self.spin_max_per_day.value())
        c.soft_prefer_second_slot_start = self.cb_pref_second.isChecked()
        c.weight_prefer_second_slot = int(self.spin_pref_weight.value())

        c.cp_time_limit_sec = int(self.spin_cp_time.value())
        c.mip_room_time_limit_sec = int(self.spin_mip_time.value())
        c.SECOND_SLOT_WEIGHT = int(self.spin_second.value())
        c.DAY_WEIGHT_BALANCE = int(self.spin_balance.value())
        c.ignore_empty_beisitzer = bool(self.cb_ignore_empty_beisitzer.isChecked())
        c.fair_day_distribution_enabled = bool(self.cb_fair.isChecked())
        c.fair_day_distribution_slotsum = int(self.spin_fair.value())

        return c

    def _available_exam_days(self) -> int:
        excluded = set()
        if self.cb_no_exam.isChecked():
            for token in self.edit_no_exam.text().split(","):
                token = token.strip()
                if len(token) < 3 or token[:2] not in DAYS or token[2:] not in ("1", "2"):
                    continue
                excluded.add((int(token[2:]), token[:2]))
        return max(0, len(WEEKS) * len(DAYS) - len(excluded))

    def _update_teacher_day_ranges(self, *_):
        self.spin_max_days.setRange(0, self._available_exam_days())

class BeisitzerSelectionDialog(QDialog):
    """Dialog zur Auswahl eines Beisitzers für eine oder mehrere Prüfungen."""
    def __init__(self, parent, teacher_codes: List[str], exam_count: int):
        super().__init__(parent)
        self.setWindowTitle("Beisitzer ändern")
        self.setModal(True)
        self.selected_beisitzer = None

        layout = QVBoxLayout(self)
        count_label = "1 Prüfung" if exam_count == 1 else f"{exam_count} Prüfungen"
        layout.addWidget(QLabel(f"Beisitzer für {count_label} auswählen:"))
        self.combo = QComboBox(self)
        self.combo.addItem("Bitte auswählen …", None)
        self.combo.addItem("Kein Beisitzer", "")
        for code in teacher_codes:
            self.combo.addItem(code, code)
        self.combo.setEditable(True)
        self.combo.setInsertPolicy(QComboBox.NoInsert)
        self.combo.setCurrentIndex(-1)
        self.combo.lineEdit().setPlaceholderText("Bitte auswählen …")
        completer = QCompleter(self.combo.model(), self.combo)
        completer.setCaseSensitivity(Qt.CaseInsensitive)
        completer.setFilterMode(Qt.MatchContains)
        completer.setCompletionMode(QCompleter.PopupCompletion)
        self.combo.setCompleter(completer)
        layout.addWidget(self.combo)

        buttons = QHBoxLayout()
        buttons.addStretch(1)
        self.apply_button = QPushButton("Übernehmen", self)
        self.cancel_button = QPushButton("Abbrechen", self)
        self.apply_button.setEnabled(False)
        buttons.addWidget(self.apply_button)
        buttons.addWidget(self.cancel_button)
        layout.addLayout(buttons)

        self.combo.currentIndexChanged.connect(self._update_apply_enabled)
        self.combo.editTextChanged.connect(self._update_apply_enabled)
        self.combo.activated.connect(self._update_apply_enabled)
        self.apply_button.clicked.connect(self._accept_selection)
        self.cancel_button.clicked.connect(self.reject)

    def showEvent(self, event):
        super().showEvent(event)
        # Popup- und Trefferliste auf maximal die dreifache Dialoghöhe begrenzen;
        # zusätzlich innerhalb der verfügbaren Bildschirmhöhe halten.
        max_height = max(1, self.height() * 3)
        screen = self.screen()
        if screen is not None:
            max_height = min(max_height, screen.availableGeometry().height())
        row_height = max(1, self.combo.fontMetrics().height() + 8)
        visible_rows = max(1, max_height // row_height)
        self.combo.setMaxVisibleItems(visible_rows)
        self.combo.view().setMaximumHeight(max_height)
        self.combo.completer().popup().setMaximumHeight(max_height)

    def _update_apply_enabled(self, *_):
        index = self.combo.currentIndex()
        valid_selection = (
            index > 0
            and self.combo.currentText() == self.combo.itemText(index)
            and self.combo.itemData(index) is not None
        )
        self.apply_button.setEnabled(valid_selection)

    def _accept_selection(self):
        self._update_apply_enabled()
        if not self.apply_button.isEnabled():
            return
        self.selected_beisitzer = self.combo.currentData()
        self.accept()


class ExamsDialog(QDialog):
    """
    Ausschüsse – editierbar: Thema (Spalte 3), Beisitzer (Spalte 5)
    Versteckte ID-Spalte (Spalte 0) für stabile Synchronisation unabhängig von Sortierung.
    """
    def __init__(self, parent, dc: DataController):
        super().__init__(parent)
        self.setWindowTitle("Ausschüsse – Prüfungen")
        self.dc = dc
        layout = QVBoxLayout(self)
        self.table = QTableView()
        self.model = QStandardItemModel(0, 7)
        self.model.setHorizontalHeaderLabels(["ID", "Schüler", "NTA (%)", "Fach", "Thema", "Prüfer", "Beisitzer"])
        self.table.setModel(self.model)
        # Tab übernimmt den Editorinhalt und setzt die Bearbeitung in derselben
        # Spalte eine Zeile tiefer fort (statt horizontal zur nächsten Zelle).
        self.table.setItemDelegate(_ExamsTabDelegate(self.table, self))
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeToContents)
        self.table.setSortingEnabled(True)
        # ID-Spalte verstecken
        self.table.setColumnHidden(0, True)
        self.load()
        self._in_programmatic_change = False
        # Puffer für "vorher"-Werte (row, col) -> str/int für Undo
        self._edit_before_cache: Dict[Tuple[int, int], Any] = {}
        # Vor der Änderung alten Wert puffern (Start der User-Interaktion)
        self.table.pressed.connect(self._capture_before_value)
        self.table.clicked.connect(self._capture_before_value)
        # Live-Validierung bei Änderungen (nur Spalten 5 Beisitzer)
        self.model.itemChanged.connect(self.on_item_changed)

        layout.addWidget(self.table)
        # Dynamische Anfangsgroesse nur beim Öffnen: Breite aus Spaltenbreiten ableiten,
        # gedeckelt auf 90% der Bildschirmbreite; keine Live-Nachführung.
        self.table.resizeColumnsToContents()
        self.table.resizeRowsToContents()
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        
        def _computed_table_width(tv: QTableView) -> int:
            hh = tv.horizontalHeader()
            vh = tv.verticalHeader()
            total = 0
            # Summe sichtbarer Spaltenbreiten
            if tv.model() is not None:
                for c in range(tv.model().columnCount()):
                    if not tv.isColumnHidden(c):
                        total += tv.columnWidth(c)
                # WICHTIG: Versteckte ID-Spalte (Index 0) explizit mit einrechnen,
                # da columnWidth(0) bei versteckter Spalte nicht zählt.
                if tv.isColumnHidden(0):
                    total += hh.sectionSize(0)
            # vertikaler Header, Rahmen, evtl. Scrollbar und kleines Polster
            if vh.isVisible():
                total += vh.width()
            total += tv.frameWidth() * 2
            if tv.verticalScrollBar().isVisible():
                total += tv.verticalScrollBar().width()
            total += EXTRA_WIDTH_EXAMS_DIALOG
            return total
        screen = QGuiApplication.primaryScreen()
        screen_w = screen.availableGeometry().width() if screen else 1280
        screen_h = screen.availableGeometry().height() if screen else 800
        table_w = _computed_table_width(self.table)
        # Layout-Margins (links/rechts) des Dialog-Layouts addieren
        try:
            lm = layout.contentsMargins()
            layout_lr = lm.left() + lm.right()
        except Exception:
            layout_lr = 0
        # Mindestbreite am Inhalt inkl. Layout-Margins orientieren, aber auf 90% der Bildschirmbreite deckeln
        min_w = min(max(480, table_w + layout_lr), int(screen_w * 0.9))
        self.setMinimumWidth(min_w)
        # Höhe: sinnvolle Mindesthöhe beibehalten, Zielhöhe deckeln
        self.setMinimumHeight(450)
        target_h = min(770, int(screen_h * 0.9))
        self.resize(self.minimumWidth(), target_h)

        box = QDialogButtonBox(QDialogButtonBox.Close)
        layout.addWidget(box)
        box.rejected.connect(self.reject); box.accepted.connect(self.accept)

        #box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        #box.accepted.connect(self.on_ok)
        #box.rejected.connect(self.reject)
        #layout.addWidget(box)

    def _continue_exam_edit(self, editor):
        """Tab-Navigation aus dem Delegate: Wert sichern, dann gleiche Spalte nächste Zeile."""
        current = self.table.currentIndex()
        next_row = current.row() + 1
        if next_row >= self.model.rowCount():
            return
        target = self.model.index(next_row, current.column())
        if not (self.model.flags(target) & Qt.ItemIsEditable):
            return
        self._capture_before_value(target)
        self.table.setCurrentIndex(target)
        self.table.edit(target)


    def focus_exam_row(self, exam_idx: int):
        """
        Fokussiert (scrollt zu) die Zeile mit der gegebenen Exam-ID und selektiert sie.
        Funktioniert unabhängig von aktueller Sortierung, da ID in Spalte 0 steht.
        """
        try:
            # Durchsuche alle Zeilen nach passender ID (Spalte 0 ist versteckt, aber vorhanden)
            match_row = -1
            for r in range(self.model.rowCount()):
                item_id = self.model.item(r, 0)
                if not item_id:
                    continue
                try:
                    if int(item_id.text()) == int(exam_idx):
                        match_row = r
                        break
                except Exception:
                    continue
            if match_row >= 0:
                # Selektiere eine sichtbare Spalte (z. B. Thema, Spalte 4)
                idx = self.model.index(match_row, 4)
                self.table.scrollTo(idx)
                self.table.setCurrentIndex(idx)
                self.table.selectRow(match_row)
        except Exception:
            pass

    def sync_beisitzer_from_dc(self):
        """Spiegelt externe Gruppenänderungen ohne neue Einzel-Undo-Schritte."""
        exam_by_id = {exam.idx: exam for exam in self.dc.exams}
        previous_blocked = self.model.blockSignals(True)
        self._in_programmatic_change = True
        try:
            for row in range(self.model.rowCount()):
                try:
                    exam_idx = int(self.model.item(row, 0).text())
                except Exception:
                    continue
                exam = exam_by_id.get(exam_idx)
                item = self.model.item(row, 6)
                if exam is not None and item is not None:
                    item.setText(str(exam.Beisitzer or ""))
            self.apply_row_colors()
        finally:
            self._in_programmatic_change = False
            self.model.blockSignals(previous_blocked)

    def load(self):
        self.model.setRowCount(0)
        for ex in self.dc.exams:
            nta_val = 0 if getattr(ex, "NTA", None) is None else int(ex.NTA)
            row = [
                QStandardItem(str(ex.idx)),           # 0 ID (hidden)
                QStandardItem(ex.Schueler),           # 1 Schueler
                QStandardItem(str(nta_val)),          # 2 NTA (%)
                QStandardItem(ex.Fach),               # 3 Fach
                QStandardItem(ex.Thema),              # 4 Thema (editierbar)
                QStandardItem(ex.Pruefer),            # 5 Pruefer (editierbar)
                QStandardItem(ex.Beisitzer),          # 6 Beisitzer (editierbar)
            ]
            # Editierbarkeit
            row[2].setEditable(True)   # NTA
            row[4].setEditable(True)   # Thema
            row[5].setEditable(True)   # Prfer
            row[6].setEditable(True)   # Beisitzer
            # andere: fix
            row[1].setEditable(False); row[3].setEditable(False)
            self.model.appendRow(row)
        # Nach dem Laden initiale Konfliktfarben anwenden
        self.apply_row_colors()

    def _capture_before_value(self, index: QModelIndex):
        try:
            if not index.isValid():
                return
            r, c = index.row(), index.column()
            # Nur editierbare Spalten:
            if c not in (2, 4, 5, 6):
                return
            it = self.model.item(r, c)
            val = it.text() if it else ""
            # Für NTA als int vormerken
            if c == 2:
                try:
                    val = int(val) if str(val).strip() != "" else 0
                except Exception:
                    val = 0
            self._edit_before_cache[(r, c)] = val
        except Exception:
            pass

    def on_ok(self):
        # Änderungen anhand ID zurückschreiben
        updates = {}
        for r in range(self.model.rowCount()):
            try:
                exam_idx = int(self.model.item(r, 0).text())
            except Exception:
                continue
            # Neue Spaltenindizes: 2=NTA, 4=Thema, 6=Beisitzer 5=Pruefer
            tema_item = self.model.item(r, 4)
            pruef_item = self.model.item(r, 5)
            beis_item = self.model.item(r, 6)
            nta_item = self.model.item(r, 2)
            thema = tema_item.text() if tema_item else ""
            pruefer = pruef_item.text() if pruef_item else ""
            beisitzer = beis_item.text() if beis_item else ""
            try:
                nta = int(nta_item.text()) if nta_item and nta_item.text().strip() != "" else 0
            except Exception:
                nta = 0
            nta = max(0, min(200, nta))
            updates[exam_idx] = (thema, pruefer, beisitzer, nta)

        exam_by_id = {ex.idx: ex for ex in self.dc.exams}
        for eid, (thema, pruefer, beisitzer, nta) in updates.items():
            if eid in exam_by_id:
                exam_by_id[eid].Thema = thema
                exam_by_id[eid].Pruefer = pruefer
                exam_by_id[eid].Beisitzer = beisitzer
                exam_by_id[eid].NTA = nta

        # bestehende schedule spiegeln (Text-Anpassungen, nicht NTA)
        for s in self.dc.schedule:
            if s.ExamIdx in exam_by_id:
                s.Thema = exam_by_id[s.ExamIdx].Thema
                s.Pruefer = exam_by_id[s.ExamIdx].Pruefer
                s.Beisitzer = exam_by_id[s.ExamIdx].Beisitzer

        # Nach Speicherung globale Konfliktbewertung und Refresh
        self.dc.evaluate_conflicts()
        self.dc.dataChanged.emit()
        # Daten sind geändert
        self.dc._dirty = True
        self.accept()

    def on_item_changed(self, item: QStandardItem):
        # Nur Beisitzer-Spalte (5) und Thema (3) relevant; Beisitzer löst Validierung aus
        col = item.column()
        row = item.row()
        if col not in (2, 4, 5, 6):
            return
        # ID holen
        try:
            exam_idx = int(self.model.item(row, 0).text())
        except Exception:
            return
        # Änderungen in dc.exams spiegeln (live)
        if getattr(self, "_in_programmatic_change", False):
            return        
        for ex in self.dc.exams:
            if ex.idx == exam_idx:
                if col == 4:
                    ex.Thema = item.text()
                elif col == 5:
                    ex.Pruefer = item.text()
                elif col == 6:
                    ex.Beisitzer = item.text()
                elif col == 2:
                    try:
                        val = int(item.text()) if item.text().strip() != "" else 0
                    except Exception:
                        val = 0
                    val = max(0, min(200, val))
                    ex.NTA = val
                    if item.text() != str(val):
                        item.setText(str(val))
                break
        
        # Undo/Redo: Edit als Command erfassen (mit vor-Änderungswert aus Cache)
        try:
            field = None
            if col == 4:
                field = "Thema"
                after_val = item.text()
            elif col == 5:
                field = "Pruefer"
                after_val = item.text()
            elif col == 6:
                field = "Beisitzer"
                after_val = item.text()
            elif col == 2:
                field = "NTA"
                try:
                    after_val = int(item.text()) if item.text().strip() != "" else 0
                except Exception:
                    after_val = 0
            if field is not None:
                before_val = self._edit_before_cache.get((row, col), "" if field != "NTA" else 0)
                # Command pushen
                self.dc.push_command(EditExamFieldCommand(exam_idx, field, before_val, after_val))
                # Nach Push: lokalen Cache fr diese Zelle lschen (optional)
                self._edit_before_cache.pop((row, col), None)
        except Exception:
            pass

        # schedule-Spiegel (Text) aktualisieren
        for s in self.dc.schedule:
            if s.ExamIdx == exam_idx:
                if col == 4:
                    s.Thema = item.text()
                elif col == 5:
                    s.Pruefer = item.text()
                elif col == 6:
                    s.Beisitzer = item.text()
        # Live-Konfliktbewertung (Beisitzer leer -> keine Prüfung/keine Färbung extra)
        self.dc.evaluate_conflicts()
        # Faire Tagesverteilung neu bewerten
        try:
            self.dc.evaluate_fair_day_distribution()
        except Exception:
            pass
        # K2 (Beisitzer-Zählung) aktualisieren, wenn der Beisitzer geändert wurde
        try:
            if col == 6:
                self.dc.count_beisitzer()
                # Nach K2-Update auch Belastung neu berechnen
                self.dc.calculate_belastung()
        except Exception:
            pass
        # Tabellenfärbung im Dialog und im Plan aktualisieren
        self.apply_row_colors()
        self.dc.dataChanged.emit()
        # Daten sind geändert
        self.dc._dirty = True
        # Undo/Redo Buttons-Status aktualisieren
        wnd = self.parent() if isinstance(self.parent(), QMainWindow) else None
        try:
            # Finde MainWindow, um Aktionen zu aktualisieren
            mw = self.parent()
            while mw and not isinstance(mw, QMainWindow):
                mw = mw.parent()
            if mw and hasattr(mw, "_update_undo_redo_actions"):
                mw._update_undo_redo_actions()
        except Exception:
            pass

    def apply_row_colors(self):
        """
        Färbt Beisitzer-Felder (Spalte 5) je nach Konfliktstatus:
        - leer: Standard
        - hard: rot, soft: orange, sonst hellgrün
        """
        for r in range(self.model.rowCount()):
            try:
                exam_idx = int(self.model.item(r, 0).text())
            except Exception:
                continue
            be_item = self.model.item(r, 6)
            if not be_item:
                continue
            be_txt = be_item.text().strip() if be_item.text() else ""
            if be_txt == "":
                # leere Beisitzer ignorieren
                be_item.setBackground(QColor(255, 255, 255))
                continue
            state = self.dc.conflict_map.get(exam_idx)
            if not state or state[0] is None:
                be_item.setBackground(COLOR_ALLOWED)  # konfliktfrei -> grün
            else:
                level, _msgs = state
                if level == "hard":
                    be_item.setBackground(COLOR_HARD_FORBIDDEN)
                elif level == "soft":
                    be_item.setBackground(COLOR_SOFT_WARN)
                else:
                    be_item.setBackground(QColor(255, 255, 255))

class _ExamsTabDelegate(QStyledItemDelegate):
    """Bearbeitet Tab für die Ausschusstabelle.

    Tab bestätigt zuerst den Inhalt des aktiven Editors über den normalen
    Delegate-Pfad. Anschließend wird die Bearbeitung in derselben Spalte der
    nächsten Tabellenzeile fortgesetzt. Am Tabellenende bleibt die Navigation
    stehen; Zeilen werden nicht zyklisch durchlaufen.
    """
    def __init__(self, view, dialog):
        super().__init__(view)
        self._dialog = dialog

    def eventFilter(self, editor, event):
        if (event.type() == QEvent.KeyPress and event.key() == Qt.Key_Tab
                and not (event.modifiers() & (Qt.ControlModifier | Qt.AltModifier))):
            # Qt committed das Model und löst damit itemChanged, Validierung
            # und Undo wie bei einem regulären Ende der Bearbeitung aus.
            self.commitData.emit(editor)
            self.closeEditor.emit(editor, QAbstractItemDelegate.NoHint)
            QTimer.singleShot(0, lambda: self._dialog._continue_exam_edit(editor))
            return True
        return super().eventFilter(editor, event)


class TeachersDialog(QDialog):
    def __init__(self, parent, dc: DataController):
        super().__init__(parent)
        self.setWindowTitle("Lehrkräfte")
        layout = QVBoxLayout(self)
        self.table = QTableView()
        self.dc = dc
        self.model = QStandardItemModel(0, 7)
        self.model.setHorizontalHeaderLabels(["Lehrkraft", "WS", "S", "S2", "K", "K2", "Belastung"])
        self.table.setModel(self.model)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeToContents)
        self.table.setSortingEnabled(True)

        # Bei Settings-Änderungen (inkl. Workload) Tabelle aktualisieren
        try:
            self.dc.dataChanged.connect(lambda: self._load_teachers())
        except Exception:
            pass

        # Vor dem Laden K2 anhand der aktuellen Exams zählen/aktualisieren
        try:
            self.dc.count_beisitzer(emit=False)
        except Exception:
            pass

        # Danach Belastung berechnen (nutzt u. a. K2)
        try:
            self.dc.calculate_belastung(emit=False)
        except Exception:
            pass
        self._load_teachers()

        # Nur S2 und WS editierbar -> Item-Changed-Handler
        self.model.itemChanged.connect(self._on_item_changed)
        # Wir erstellen eine kleine, einzeilige Nicht-Editable QTableView, die nur die Summen anzeigt.
        self.summary_view = QTableView()
        self.summary_model = QStandardItemModel(1, 7)
        # Dieselben Header-Labels verwenden (Header verstecken später)
        self.summary_model.setHorizontalHeaderLabels(["Lehrkraft", "WS", "S", "S2", "K", "K2", "Belastung"])
        self.summary_view.setModel(self.summary_model)
        # Darstellung: keine Kopfzeile zeigen, keine Auswahl
        self.summary_view.horizontalHeader().setVisible(False)
        self.summary_view.verticalHeader().setVisible(False)
        self.summary_view.setFixedHeight( self.table.verticalHeader().defaultSectionSize() + 6 )  # etwas Padding
        self.summary_view.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.summary_view.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.summary_view.setSelectionMode(QTableView.NoSelection)
        self.summary_view.setEditTriggers(QTableView.NoEditTriggers)
        # Visuelle Formatierung: fette Schrift, leichter Hintergrund
        self._apply_summary_style()
        
        # Layout: Tabelle oben, Summenzeile darunter
        layout.addWidget(self.table)
        layout.addWidget(self.summary_view)
        box = QDialogButtonBox(QDialogButtonBox.Close)
        layout.addWidget(box)
        box.rejected.connect(self.reject); box.accepted.connect(self.accept)
        # Dynamische Anfangsgroesse nur beim Öffnen: Breite aus Spaltenbreiten ermitteln
        # (Tabelle und Summenzeile), gedeckelt auf 90% der Bildschirmbreite.
        self.table.resizeColumnsToContents()
        self.table.resizeRowsToContents()
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        
        def _computed_table_width(tv: QTableView) -> int:
            vh = tv.verticalHeader()
            total = 0
            if tv.model() is not None:
                for c in range(tv.model().columnCount()):
                    if not tv.isColumnHidden(c):
                        total += tv.columnWidth(c)
            if vh.isVisible():
                total += vh.width()
            total += tv.frameWidth() * 2
            if tv.verticalScrollBar().isVisible():
                total += tv.verticalScrollBar().width()
            total += EXTRA_WIDTH_TEACHERS_DIALOG
            return total
        screen = QGuiApplication.primaryScreen()
        screen_w = screen.availableGeometry().width() if screen else 1280
        screen_h = screen.availableGeometry().height() if screen else 800
        table_w = _computed_table_width(self.table)
        summary_w = _computed_table_width(self.summary_view)
        # Layout-Margins (links/rechts) des Dialog-Layouts addieren
        try:
            lm = layout.contentsMargins()
            layout_lr = lm.left() + lm.right()
        except Exception:
            layout_lr = 0
        # Breite der ButtonBox mit einrechnen (kann breiter als die Tabellen sein)
        try:
            buttons_w = box.sizeHint().width()
        except Exception:
            buttons_w = 0
        needed_w = max(table_w, summary_w, buttons_w)
        # Mindestbreite inkl. Layout-Margins berechnen und auf 90% der Bildschirmbreite deckeln
        min_w = min(max(405, needed_w + layout_lr), int(screen_w * 0.9))
        self.setMinimumWidth(min_w)
        self.setMinimumHeight(420)
        target_h = min(620, int(screen_h * 0.9))
        self.resize(self.minimumWidth(), target_h)
        
        # Initiale Summenberechnung und Anbindung an DataController-Änderungen
        self._update_summaries()
        self.dc.dataChanged.connect(self._update_summaries)

    def _load_teachers(self):
        self.model.setRowCount(0)
        for t in getattr(self.dc, "teachers", []):
            # Sichtbare Spalten: Lehrkraft, WS, S, S2, K, K2, Belastung.
            it_lehr = QStandardItem(t.Lehrkraft or ""); it_lehr.setEditable(False)
            it_ws   = QStandardItem(t.WS or ""); it_ws.setEditable(True)
            it_s    = QStandardItem(t.S or ""); it_s.setEditable(False)
            it_s2   = QStandardItem(getattr(t, "S2", "") or ""); it_s2.setEditable(True)
            it_k    = QStandardItem(t.K or ""); it_k.setEditable(False)
            it_k2   = QStandardItem(getattr(t, "K2", "") or ""); it_k2.setEditable(False)
            it_bel  = QStandardItem(t.Belastung or ""); it_bel.setEditable(False)
            # Alignment setzen: Mitte horizontal, zentriert vertikal
            center = Qt.AlignCenter
            for it in (it_ws, it_s, it_s2, it_k, it_k2, it_bel):
                it.setTextAlignment(center)
            # Optional: Lehrkraft links lassen (Standard) oder ebenfalls zentrieren
            #it_lehr.setTextAlignment(center)
            
            # Belastung farblich hervorheben:
            # - rot bei positiv (> 0)
            # - grün bei negativ (< 0)
            # - keine Färbung bei exakt 0 oder nicht parsebarem Wert
            try:
                bel_val = float((t.Belastung or "0").replace(",", "."))
                if bel_val > 0:
                    it_bel.setBackground(QColor(255, 200, 200))  # hellrot
                elif bel_val < 0:
                    it_bel.setBackground(QColor(220, 255, 220))  # hellgrün
                else:
                    # genau 0 -> Standardhintergrund (keine Färbung)
                    pass
            except Exception:
                # nicht parsebar -> keine Färbung
                pass
            self.model.appendRow([it_lehr, it_ws, it_s, it_s2, it_k, it_k2, it_bel])
        # Nach dem (Neu-)Laden ebenfalls die Summenzeile aktualisieren
        self._update_summaries()

    def _on_item_changed(self, item: QStandardItem):
        # Nur S2 und WS sind editierbar/persistiert
        col = item.column()
        if col not in (1, 3):
            return
        try:
            row = item.row()
            # Lehrkraft als Schlüssel in Spalte 0
            key_item = self.model.item(row, 0)
            code = (key_item.text() if key_item else "").strip()
            if not code:
                return
            # Spaltenbehandlung
            if col == 3:
                # neuen S2-Wert (frei, als String)
                before_val = None
                # Vorher-Wert aus dc holen
                try:
                    t_now = next((tt for tt in getattr(self.dc, "teachers", []) if (tt.Lehrkraft or "").strip() == code), None)
                    before_val = getattr(t_now, "S2", "") if t_now else ""
                except Exception:
                    before_val = ""
                new_s2 = item.text()
                # In dc.teachers schreiben
                for t in getattr(self.dc, "teachers", []):
                    if (t.Lehrkraft or "").strip() == code:
                        t.S2 = new_s2
                        break
                # Undo/Redo-Command pushen
                try:
                    cmd = EditTeacherFieldCommand(code, "S2", before_val, new_s2)
                    self.dc.push_command(cmd)
                except Exception:
                    pass
            elif col == 1:
                # WS numerisch validieren: leer -> "", sonst nichtnegativer Integer
                txt = item.text().strip() if item.text() is not None else ""
                if txt == "":
                    new_ws = ""
                else:
                    try:
                        v = int(txt)
                        if v < 0:
                            v = 0
                        new_ws = str(v)
                    except Exception:
                        # Ungültige Eingabe zurück auf vorherigen validen Zustand: ""
                        new_ws = ""
                # Falls Anzeige korrigiert werden muss, direkt im Item setzen
                if item.text() != new_ws:
                    item.setText(new_ws)
                # Persistenz in dc.teachers
                before_val = None
                try:
                    t_now = next((tt for tt in getattr(self.dc, "teachers", []) if (tt.Lehrkraft or "").strip() == code), None)
                    before_val = (t_now.WS if t_now and t_now.WS is not None else "")
                except Exception:
                    before_val = ""
                for t in getattr(self.dc, "teachers", []):
                    if (t.Lehrkraft or "").strip() == code:
                        t.WS = new_ws  # als String speichern (Belastung parst später Integer)
                        break
                course_values = dict(self.dc.course_source.get(code, {}))
                course_values["WS"] = new_ws
                course_values.setdefault("S", "")
                course_values.setdefault("K", "")
                self.dc.course_source[code] = course_values
                # Undo/Redo-Command pushen
                try:
                    cmd = EditTeacherFieldCommand(code, "WS", before_val, new_ws)
                    self.dc.push_command(cmd)
                except Exception:
                    pass
            # Nach Änderung von S2 oder WS: Belastung neu berechnen
            try:
                self.dc.calculate_belastung()
            except Exception:
                pass
            # Änderung signalisieren und Zeile im Dialog aktualisieren (Belastungswert + Farbe)
            self.dc.dataChanged.emit()
            try:
                # Aktualisierte Teacher-Daten holen
                t_now = next((tt for tt in getattr(self.dc, "teachers", []) if (tt.Lehrkraft or "").strip() == code), None)
                if t_now:
                    # Spalte 6 = Belastung im Dialogmodell
                    bel_item = self.model.item(row, 6)
                    if bel_item:
                        bel_item.setText(t_now.Belastung or "")
                        # Farbe entsprechend dem neuen Wert setzen
                        try:
                            bel_val = float((t_now.Belastung or "0").replace(",", "."))
                            # Reset zunächst
                            bel_item.setBackground(QColor(255, 255, 255))
                            if bel_val > 0:
                                bel_item.setBackground(QColor(255, 200, 200))  # hellrot
                            elif bel_val < 0:
                                bel_item.setBackground(QColor(220, 255, 220))  # hellgrün
                        except Exception:
                            # bei Parsefehler keine Färbung
                            bel_item.setBackground(QColor(255, 255, 255))
            except Exception:
                pass
            # Optional: ganze Zeile neu zeichnen
            try:
                self.table.viewport().update()
            except Exception:
                pass
            # Markiere Daten als geändert
            self.dc._dirty = True
        except Exception:
            pass
        finally:
            # Nach jeder Item-Änderung S, S2, K, K2 Summen aktualisieren
            try:
                self._update_summaries()
            except Exception:
                pass

    def _apply_summary_style(self):
        #Formatierung der Summenzeile: fette Schrift, leichter Hintergrund.
        try:
            # Leeren Zeilenkopf anzeigen und dessen Breite an die Haupttabelle angleichen.
            # So beginnen die Summenspalten an derselben horizontalen Position.
            main_v_header = self.table.verticalHeader()
            summary_v_header = self.summary_view.verticalHeader()
            self.summary_model.setVerticalHeaderLabels([""])
            summary_v_header.setVisible(not main_v_header.isHidden())
            summary_v_header.setFixedWidth(main_v_header.width())
            main_v_header.geometriesChanged.connect(
                lambda: summary_v_header.setFixedWidth(main_v_header.width())
            )

            # Schrift wie Standard, aber fett
            bold_font = QFont(self.table.font())
            bold_font.setBold(True)
            for c in range(self.summary_model.columnCount()):
                it = self.summary_model.item(0, c)
                if it is None:
                    it = QStandardItem("")
                    self.summary_model.setItem(0, c, it)
                it.setEditable(False)
                it.setFont(bold_font)
                it.setTextAlignment(Qt.AlignCenter)
                # Leichter grauer Hintergrund, nur dezent
                it.setBackground(QColor(255, 255, 255))
            self.summary_model.item(0, 0).setText("Summe")
            # Spaltenbreiten synchronisieren mit der Haupttabelle
            try:
                for c in range(self.model.columnCount()):
                    w = self.table.columnWidth(c) if c < self.table.model().columnCount() else 80
                    self.summary_view.setColumnWidth(c, w)
            except Exception:
                pass
            # Entferne Rahmen und Setze Fixed Height
            self.summary_view.setFrameStyle(1)
            self.summary_view.setShowGrid(False)
            self._apply_summary_verification()
        except Exception:
            pass

    def _compute_sums(self):
        # Berechnet Summen von WS, S, S2, K und K2 über self.dc.teachers.
        #Liefert Dictionary mit ints oder 0.
        sums = {"WS": 0, "S": 0, "S2": 0, "K": 0, "K2": 0}
        try:
            for t in getattr(self.dc, "teachers", []) or []:
                def to_int_safe(v):
                    try:
                        s = str(v).strip()
                        return int(s) if s != "" else 0
                    except Exception:
                        return 0
                sums["WS"] += to_int_safe(t.WS)
                sums["S"]  += to_int_safe(t.S)
                sums["S2"] += to_int_safe(getattr(t, "S2", ""))
                sums["K"] += to_int_safe(t.K)
                sums["K2"] += to_int_safe(getattr(t, "K2", ""))
        except Exception:
            pass
        return sums

    def _apply_summary_verification(self):
        """Markiert Kurs-Summen grün, wenn sie zur eindeutigen Schülerzahl passen."""
        students = set()
        for exam in self.dc.exams or []:
            student = (exam.Schueler or "").strip()
            if student:
                students.add(student)

        sums = self._compute_sums()
        checks = ((2, "S", 3), (3, "S2", 3), (4, "K", 2), (5, "K2", 2))
        for column, key, divisor in checks:
            total = sums[key]
            matches = total % divisor == 0 and total // divisor == len(students)
            item = self.summary_model.item(0, column)
            if item is not None:
                item.setBackground(
                    QColor(220, 255, 220) if matches else QColor(255, 200, 200)
                )

    def _update_summaries(self):
        #Aktualisiert die Summenzeile (S, S2, K, K2). Wird bei dc.dataChanged und nach Item-Änderungen aufgerufen.
        try:
            sums = self._compute_sums()
            # Flle die Summary-Modellelemente:
            # Wir zeigen in den relevanten Spalten die Summen; andere Spalten leer oder passend beschriftet
            labels = ["Summe", str(sums.get("WS", 0)), str(sums.get("S", 0)), str(sums.get("S2", 0)), str(sums.get("K", 0)), str(sums.get("K2", 0)), ""]
            for c, txt in enumerate(labels):
                it = self.summary_model.item(0, c)
                if it is None:
                    it = QStandardItem(txt)
                    self.summary_model.setItem(0, c, it)
                else:
                    it.setText(txt)
                # Setze Font/Bg erneut (falls Model neu erstellt wurde)
                f = it.font() or QFont(self.table.font())
                f.setBold(True)
                it.setFont(f)
                it.setBackground(QColor(255, 255, 255))
            # Synchronisiere Spaltenbreiten
            try:
                for c in range(min(self.model.columnCount(), self.summary_model.columnCount())):
                    w = self.table.columnWidth(c)
                    self.summary_view.setColumnWidth(c, w)
            except Exception:
                pass
            # _update_summaries setzt Zellhintergründe zurück; Verifikation danach erneut anwenden.
            self._apply_summary_verification()
            # Force repaint
            self.summary_view.viewport().update()
        except Exception:
            pass

# Dialog zur Eingabe der Belastungsparameter
class WorkloadDialog(QDialog):
    def __init__(self, parent, dc: DataController):
        super().__init__(parent)
        self.dc = dc
        self.setWindowTitle("Belastungsparameter")

        layout = QVBoxLayout(self)
        form = QFormLayout()

        # Eingabeelemente gemäß Spezifikation
        # Schriftliche Korrektur (Minuten): 0–600
        self.spin_korr = QSpinBox()
        self.spin_korr.setRange(0, 600)
        self.spin_korr.setValue(int(getattr(self.dc.settings, "workload_korrektur_min", 80)))

        # Faktor Zweitkorrektur: 0.0–1.0 in 0.1
        self.dspin_nach = QDoubleSpinBox()
        self.dspin_nach.setRange(0.0, 1.0)
        self.dspin_nach.setSingleStep(0.1)
        self.dspin_nach.setDecimals(1)
        self.dspin_nach.setValue(float(getattr(self.dc.settings, "workload_faktor_nachkorrektur", 0.5)))

        # Kolloquium Prüfer (Minuten): 0–600
        self.spin_koll = QSpinBox()
        self.spin_koll.setRange(0, 600)
        self.spin_koll.setValue(int(getattr(self.dc.settings, "workload_kolloq_pruefer_min", 90)))

        # Faktor Beisitzer: 0.0–1.0 in 0.1
        self.dspin_beis = QDoubleSpinBox()
        self.dspin_beis.setRange(0.0, 1.0)
        self.dspin_beis.setSingleStep(0.1)
        self.dspin_beis.setDecimals(1)
        self.dspin_beis.setValue(float(getattr(self.dc.settings, "workload_faktor_beisitzer", 0.5)))

        # Unterrichtsaufwand (Minuten): 0–600 (gem. Spezifikation)
        self.spin_unter = QSpinBox()
        self.spin_unter.setRange(0, 600)
        self.spin_unter.setValue(int(getattr(self.dc.settings, "workload_unterricht_aufwand_min", 990)))

        # Beschriftungen exakt wie vorgegeben
        form.addRow("Schriftliche Korrektur (Minuten):", self.spin_korr)
        form.addRow("Faktor Zweitkorrektur:", self.dspin_nach)
        form.addRow("Kolloquium Prüfer (Minuten):", self.spin_koll)
        form.addRow("Faktor Beisitzer:", self.dspin_beis)
        form.addRow("Unterrichsaufwand (Minuten):", self.spin_unter)

        layout.addLayout(form)

        # Buttons analog TimeDialog
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        layout.addWidget(btns)
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)

    def accept(self):
        try:
            s = self.dc.settings
            s.workload_korrektur_min = int(self.spin_korr.value())
            s.workload_faktor_nachkorrektur = float(self.dspin_nach.value())
            s.workload_kolloq_pruefer_min = int(self.spin_koll.value())
            s.workload_faktor_beisitzer = float(self.dspin_beis.value())
            s.workload_unterricht_aufwand_min = int(self.spin_unter.value())
            # Änderungen markieren, Persistenz greift über bestehende Save/Load-Logik
            self.dc._dirty = True
        except Exception:
            pass
        super().accept()

# -------------------------
# Integrierte Live-Vorschau
# -------------------------
class PreviewBridge(QObject):
    """Queued signals safely move preview updates from solver thread to GUI."""

    snapshot_ready = Signal(object)  # complete MIP plan rows, including rooms
    preparing = Signal(int)
    search_started = Signal(float, float)
    progress_ready = Signal(float)  # Anteil der erreichten Verbesserung im Zeitmodell
    room_progress = Signal(int, int)
    refinement_started = Signal(float, float)
    plan_ready = Signal()
    callback_log = Signal(str)


bridge = PreviewBridge()
OCCUPIED_COLOR = QColor("#79cf8a")
RELEASED_COLOR = QColor("#ef8585")
REPLACED_COLOR = QColor("#f4ae55")
EMPTY_COLOR = QColor("white")
LOG_WIDTH_REFERENCE = (
    "[17:39:37] Laufzeit 3s | 46 Lösungen | Abstand: 3 Schüler betroffen | Schülerslotsumme: Ø 4,2 | "
    "Start Slot 3: 77 abweichend | Einsatztage: Ø 2,8 | Tagesabweichung: 12 | Fachpersonal: 2 Engpasstage | Fachanschlüsse: 12"
)


class SlotBoundaryDelegate(QStyledItemDelegate):
    """Draw a stronger separator after the last slot of each day."""

    def paint(self, painter, option, index):
        super().paint(painter, option, index)
        next_row = index.row() + 1
        if next_row < index.model().rowCount() and index.data(Qt.UserRole) != index.model().index(next_row, index.column()).data(Qt.UserRole):
            painter.save()
            painter.setPen(QPen(QColor("#666666"), 2))
            painter.drawLine(option.rect.bottomLeft(), option.rect.bottomRight())
            painter.restore()


def _log_mip_status(message: str) -> None:
    bridge.callback_log.emit(f"[{time.strftime('%H:%M:%S')}] {message}")


class SolverProgress(QWidget):
    """Geschätzter Fortschritt eines Solverlaufs bis zur Übernahme des Plans."""

    def __init__(self, parent):
        super().__init__(parent)
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        self.bar = QProgressBar(self)
        self.bar.setRange(0, 100)
        self.bar.setValue(0)
        self.bar.setTextVisible(False)
        row.addWidget(self.bar, 1)
        # Ein separates Label zeigt den Text auch beim nativen macOS-Stil.
        self.label = QLabel("0 % · Bereit", self)
        self.label.setMinimumWidth(self.label.fontMetrics().horizontalAdvance("100 % · Zeitplanoptimierung"))
        row.addWidget(self.label)
        self.timer = QTimer(self)
        self.timer.setInterval(1000)
        self.timer.timeout.connect(self._tick)
        self._active = False
        bridge.preparing.connect(self.prepare)
        bridge.search_started.connect(self.start_search)
        bridge.progress_ready.connect(self.update_quality)
        bridge.room_progress.connect(self.update_rooms)
        bridge.refinement_started.connect(self.start_refinement)
        bridge.plan_ready.connect(self.plan_ready)

    def _display(self, percent, phase):
        value = max(self.bar.value(), round(percent))
        self.bar.setValue(value)
        self.label.setText(f"{value} % · {phase}")

    def start(self):
        self.timer.stop()
        self._active = True
        self.bar.setValue(0)
        self.prepare(0)

    @Slot(int)
    def prepare(self, percent):
        if self._active:
            self._display(percent, "Vorbereitung")

    @Slot(float, float)
    def start_search(self, started, limit):
        if not self._active:
            return
        self._started, self._limit = started, limit
        self._quality = 0.0
        self._tick()
        self.timer.start()

    @Slot(float)
    def update_quality(self, quality):
        if self.timer.isActive() and self._quality is not None:
            self._quality = max(self._quality, quality)
            self._tick()

    @Slot(int, int)
    def update_rooms(self, completed, total):
        if not self._active:
            return
        self.timer.stop()
        self._display(85 + 10 * completed / max(1, total), "Raumvergabe")

    @Slot(float, float)
    def start_refinement(self, started, limit):
        if not self._active:
            return
        self._started, self._limit = started, limit
        self._quality = None
        self._tick()
        self.timer.start()

    def _tick(self):
        elapsed = max(0.0, time.monotonic() - self._started)
        fraction = min(1.0, elapsed / self._limit) if self._limit > 0 else 0.0
        if self._quality is None:
            self._display(95 + 4 * fraction, "Nachoptimierung")
        else:
            # Der Qualitätsbonus sinkt mit dem verbleibenden Zeitbudget auf null.
            progress = fraction + 0.3 * (1 - fraction) * self._quality
            self._display(5 + 80 * progress, "Zeitplanoptimierung")

    @Slot()
    def plan_ready(self):
        if self._active:
            self.timer.stop()
            self._display(99, "Planübernahme")

    def finish(self, status):
        # Bei kurzen Zeitlimits kann der Lauf bereits vor dem ersten Timer-Tick enden.
        if self.timer.isActive():
            self._tick()
        self.timer.stop()
        self._active = False
        if status in K.SOLUTION_STATUSES:
            self._display(100, "Abgeschlossen")
        else:
            phase = {
                K.cp_model.INFEASIBLE: "Kein zulässiger Plan",
                K.cp_model.UNKNOWN: "Kein Plan im Zeitlimit",
                K.cp_model.MODEL_INVALID: "Ungültiges Modell",
            }.get(status, "Solverfehler")
            self._display(self.bar.value(), phase)


class LiveLogWindow(QDialog):
    """Existing log window extended with a read-only live plan above the log."""

    def __init__(self, parent, dc: DataController):
        super().__init__(parent)
        self.setWindowTitle("Solver-Liveansicht und Logbuch")
        if parent is not None:
            self.setGeometry(parent.frameGeometry())
        else:
            screen = QApplication.primaryScreen()
            if screen is not None:
                self.setGeometry(screen.availableGeometry())
            else:
                self.resize(1200, 850)
        center = self.geometry().center()
        initial_height = max(1, self.height() // 2)
        self.resize(max(1, self.width() // 2), round(initial_height * 1.5))
        self.move(center.x() - self.width() // 2, center.y() - self.height() // 2)
        self.dc = dc
        layout = QVBoxLayout(self)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(4)

        splitter = QSplitter(Qt.Vertical, self)
        plan_panel = QWidget(self)
        plan_layout = QVBoxLayout(plan_panel)
        plan_layout.setContentsMargins(0, 0, 0, 0)
        self.plan_view = QTableWidget(self)
        self.plan_view.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.plan_view.setSelectionMode(QAbstractItemView.NoSelection)
        self.plan_view.verticalHeader().setVisible(False)
        self.plan_view.horizontalHeader().setVisible(True)
        self.plan_view.horizontalHeader().setDefaultAlignment(Qt.AlignCenter)
        self.plan_view.setWordWrap(True)
        self.plan_view.setShowGrid(True)
        self.plan_view.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.plan_view.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.plan_view.horizontalHeader().setSectionResizeMode(QHeaderView.Fixed)
        self.plan_view.verticalHeader().setMinimumSectionSize(1)
        self.plan_view.horizontalHeader().setMinimumSectionSize(1)
        self.plan_view.setItemDelegate(SlotBoundaryDelegate(self))
        self._occupied_cells = set()
        self._released_cells = {}
        self._cell_exam_ids = {}
        self._replaced_cells = {}
        self._release_timer = QTimer(self)
        self._release_timer.setSingleShot(True)
        self._release_timer.timeout.connect(self._clear_released_slots)
        self.plan_view.setFont(QFont(self.plan_view.font().family(), 7))
        header_font = QFont(self.plan_view.font().family(), 14)
        header_font.setBold(True)
        self.plan_view.horizontalHeader().setFont(header_font)
        self._rebuild_plan_grid(list(dc.settings.rooms or []))
        plan_layout.addWidget(self.plan_view, 1)
        splitter.addWidget(plan_panel)

        status_panel = QWidget(self)
        status_layout = QVBoxLayout(status_panel)
        status_layout.setContentsMargins(0, 0, 0, 0)
        status_layout.setSpacing(2)
        status_layout.addWidget(QLabel("Solverprotokoll"))
        self.text = QPlainTextEdit(status_panel)
        self.text.setReadOnly(True)
        self._has_solver_output = False
        status_layout.addWidget(self.text, 1)
        self.progress = SolverProgress(status_panel)
        status_layout.addWidget(self.progress)
        splitter.addWidget(status_panel)
        splitter.setStretchFactor(0, 4)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([max(1, int(self.height() * 0.78)), max(1, int(self.height() * 0.22))])
        layout.addWidget(splitter, 1)
        self.splitter = splitter
        self.resize(self._initial_log_width(), self.height())
        self.move(center.x() - self.width() // 2, center.y() - self.height() // 2)
        self._final_preview_received = False
        self._last_preview_number = -1
        dc.logMessage.connect(self.append)
        bridge.callback_log.connect(self._append_solver)
        bridge.snapshot_ready.connect(self._render_complete_plan)
        QTimer.singleShot(0, self._fit_table_to_view)

    def _initial_log_width(self) -> int:
        """Allow the reference line plus margins and a visible scrollbar."""
        metrics = QFontMetricsF(self.text.font(), self.text)
        text_width = metrics.horizontalAdvance(LOG_WIDTH_REFERENCE)
        margins = self.layout().contentsMargins()
        overhead = (
            margins.left() + margins.right()
            + 2 * self.text.frameWidth()
            + 2 * self.text.document().documentMargin()
            + self.text.verticalScrollBar().sizeHint().width()
            + 16
        )
        return int(text_width + overhead) + 1

    def _grid_settings(self):
        return (tuple(str(room) for room in self.dc.settings.rooms or []),
                max(0, int(self.dc.settings.time.n_slots or 0)),
                tuple(sorted(self.dc.settings.constraints.no_exam_days or [])))

    def prepare_for_solver(self, clear_previous_log: bool = False) -> None:
        if clear_previous_log:
            self.progress.start()
            if self._has_solver_output:
                self.text.clear()
                self._has_solver_output = False
        self._final_preview_received = False
        self._last_preview_number = -1
        self._rebuild_plan_grid(list(self.dc.settings.rooms or []))

    def showEvent(self, event) -> None:
        # The log window is constructed before imports and settings are edited.
        if self._grid_settings() != self._grid_signature:
            self.prepare_for_solver()
        super().showEvent(event)
        QTimer.singleShot(0, self._fit_table_to_view)

    def _rebuild_plan_grid(self, rooms: List[str]) -> None:
        """Show every planning day; blocked days stay white and cannot be filled."""
        self.rooms = [str(room) for room in rooms]
        self._grid_signature = self._grid_settings()
        slots_per_day = self._grid_signature[1]
        blocked_days = set(self._grid_signature[2])
        rows = [
            (week, day, slot)
            for week in WEEKS
            for day in range(5)
            for slot in range(slots_per_day)
        ]
        self.plan_view.clear()
        self._release_timer.stop()
        self._occupied_cells.clear()
        self._released_cells.clear()
        self._cell_exam_ids.clear()
        self._replaced_cells.clear()
        self.plan_view.setRowCount(len(rows))
        self.room_column_offset = 0
        self.plan_view.setColumnCount(self.room_column_offset + len(self.rooms))
        self.plan_view.setHorizontalHeaderLabels(self.rooms)
        self._row_by_slot = {}
        for row_index, (week, day, slot) in enumerate(rows):
            if f"{DAYS[day]}{week}" not in blocked_days:
                self._row_by_slot[(week, day, slot)] = row_index
            values = [""] * len(self.rooms)
            for col, value in enumerate(values):
                item = QTableWidgetItem(value)
                item.setTextAlignment(Qt.AlignCenter)
                item.setBackground(EMPTY_COLOR)
                item.setData(Qt.UserRole, (week, day))
                self.plan_view.setItem(row_index, col, item)
            self.plan_view.setRowHeight(row_index, 18)
        self.visible_blocks = 0
        self._fit_table_to_view()

    def _fit_table_to_view(self) -> None:
        """Fit every day/slot row and room column into the available window."""
        if not hasattr(self, "plan_view") or self.plan_view.width() <= 0:
            return
        header = self.plan_view.horizontalHeader().height()
        available_height = max(1, self.plan_view.height() - header - 2)
        row_count = max(1, self.plan_view.rowCount())
        row_height = max(1, available_height // row_count)
        for row in range(row_count):
            self.plan_view.setRowHeight(row, row_height)

        available_width = max(1, self.plan_view.viewport().width())
        room_count = max(1, len(self.rooms))
        room_width = max(1, (available_width - 4) // room_count)
        for col in range(self.room_column_offset, self.plan_view.columnCount()):
            self.plan_view.setColumnWidth(col, room_width)

        # Keep the slot grid compact; room headers have their own larger font.
        font_size = max(4, min(8, row_height // 3))
        self.plan_view.setFont(QFont(self.plan_view.font().family(), font_size))
        self.plan_view.setWordWrap(True)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        QTimer.singleShot(0, self._fit_table_to_view)

    def _render_complete_plan(self, update: Any) -> None:
        if not isinstance(update, dict) or not update.get("rooms_ready"):
            return
        if self._final_preview_received and not update.get("is_final"):
            return
        try:
            number = int(update.get("solution_number", -1))
        except (TypeError, ValueError):
            return
        if number < self._last_preview_number:
            return
        self._last_preview_number = number
        if update.get("is_final"):
            self._final_preview_received = True
        rooms = [str(room) for room in update.get("rooms", self.rooms)]
        if rooms != self.rooms:
            self._rebuild_plan_grid(rooms)
        columns = {room: i for i, room in enumerate(self.rooms)}
        occupied = set()
        exam_ids = defaultdict(set)
        for exam in update.get("rows", []):
            try:
                cell = (self._row_by_slot[(int(exam["Woche"]), DAYS.index(exam["Tag"]), int(exam["SlotIndex"]))], columns[str(exam["Raum"])])
            except (KeyError, ValueError, TypeError):
                continue
            occupied.add(cell)
            exam_id = exam.get("ExamIdx")
            identity = (("idx", str(exam_id)) if exam_id is not None else
                        tuple(str(exam.get(field) or "") for field in
                              ("Schueler", "Fach", "Thema", "Pruefer", "Beisitzer")))
            exam_ids[cell].add(identity)
        now = time.monotonic()
        for cell in self._occupied_cells - occupied:
            self._replaced_cells.pop(cell, None)
            self._released_cells[cell] = now + 0.3
            self.plan_view.item(*cell).setBackground(RELEASED_COLOR)
        for cell in occupied:
            self._released_cells.pop(cell, None)
            if cell in self._occupied_cells and self._cell_exam_ids.get(cell) != exam_ids[cell]:
                self._replaced_cells[cell] = now + 0.3
            color = REPLACED_COLOR if cell in self._replaced_cells else OCCUPIED_COLOR
            self.plan_view.item(*cell).setBackground(color)
        self._occupied_cells = occupied
        self._cell_exam_ids = dict(exam_ids)
        self.visible_blocks = len(occupied)
        self._clear_released_slots()

    def _clear_released_slots(self) -> None:
        now = time.monotonic()
        for cell, deadline in list(self._released_cells.items()):
            if deadline <= now:
                if cell not in self._occupied_cells:
                    self.plan_view.item(*cell).setBackground(EMPTY_COLOR)
                del self._released_cells[cell]
        for cell, deadline in list(self._replaced_cells.items()):
            if deadline <= now:
                if cell in self._occupied_cells:
                    self.plan_view.item(*cell).setBackground(OCCUPIED_COLOR)
                del self._replaced_cells[cell]
        deadlines = [*self._released_cells.values(), *self._replaced_cells.values()]
        if deadlines:
            remaining = min(deadlines) - now
            self._release_timer.start(max(1, int(remaining * 1000) + 1))
        else:
            self._release_timer.stop()

    def append(self, message: str) -> None:
        parent = self.parent()
        if parent is not None and getattr(parent, "_solver_pending", False):
            self._has_solver_output = True
        self.text.appendPlainText(message)

    def _append_solver(self, message: str) -> None:
        self._has_solver_output = True
        self.append(message)


def _snapshot_from_callback(callback: Any, scheduler: Any) -> List[Dict[str, Any]]:
    """Copy the complete feasible incumbent from CP-SAT; no room MIP is run."""
    result = []
    for exam in scheduler.exams:
        selected = next(
            (gslot for gslot in range(len(scheduler.all_slots))
             if callback.BooleanValue(scheduler.x[(exam.idx, gslot)])),
            None,
        )
        if selected is None:
            continue
        week, day, slot = scheduler.all_slots[selected]
        result.append({
            "ExamIdx": exam.idx,
            "Schueler": exam.schueler,
            "Fach": exam.fach,
            "Thema": exam.thema,
            "Pruefer": exam.pruefer,
            "Beisitzer": exam.beisitzer,
            "Woche": week,
            "Tag": DAYS[day],
            "SlotIndex": slot,
        })
    return result


def _assign_rooms_for_snapshot(scheduler: Any, rows: List[Dict[str, Any]], solution_number: int) -> Dict[str, Any]:
    """Run the same per-day MIP room assignment used by final extraction."""
    _log_mip_status(f"Start Raumvergabe für Lösung #{solution_number}")
    by_day: Dict[Tuple[int, int], List[Tuple[Any, int]]] = defaultdict(list)
    exams_by_idx = {exam.idx: exam for exam in scheduler.exams}
    for row in rows:
        day_idx = DAYS.index(row["Tag"])
        by_day[(int(row["Woche"]), day_idx)].append(
            (exams_by_idx[row["ExamIdx"]], int(row["SlotIndex"]))
        )
    room_by_exam: Dict[int, Any] = {}
    for (week, day), day_exams in sorted(by_day.items()):
        room_by_exam.update(scheduler.assign_rooms_for_day_mip(day_exams, week, day))
    with_rooms = [dict(row, Raum=room_by_exam.get(row["ExamIdx"])) for row in rows]
    return {
        "rows": with_rooms,
        "rooms": list(scheduler.params.rooms),
        "solution_number": solution_number,
        "rooms_ready": True,
    }


class RoomPreviewDispatcher:
    """One background MIP at a time; newer pending snapshots replace stale ones."""

    def __init__(self, scheduler: Any):
        self.scheduler = scheduler
        self.solution_number = 0
        self.quality = 0.0
        self.last_emitted_solution = 0
        self.executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="KoPlaS-preview-MIP")
        # Bei bereits fertigen Futures läuft add_done_callback synchron im
        # aufrufenden Thread und betritt die Sperre erneut.
        self.lock = threading.RLock()
        self.busy = False
        self.pending = None
        self.accepting_updates = True

    def on_solution(self, callback, solution_number: int) -> None:
        self.solution_number = solution_number
        objective = callback.ObjectiveValue()
        bound = callback.BestObjectiveBound()
        if solution_number == 1:
            # Beide Werte in derselben Skalierung einschließlich der Fachkontingente.
            self.initial_objective = objective
            self.initial_gap = objective - bound
        if self.initial_gap <= 0 or objective <= bound:
            quality = 1.0
        else:
            improvement = (self.initial_objective - objective) / self.initial_gap
            quality = 0.2 + 0.8 * min(1.0, max(0.0, improvement))
        # Kleine Verbesserungen sammeln, ohne die GUI mit Signalen zu überlasten.
        if quality > self.quality and (quality - self.quality >= 0.001 or quality == 1.0):
            self.quality = quality
            bridge.progress_ready.emit(quality)
        if solution_number == 1 or solution_number % 5 == 0:
            self.submit(_snapshot_from_callback(callback, self.scheduler), solution_number)

    def submit(self, rows: List[Dict[str, Any]], solution_number: int) -> None:
        with self.lock:
            if not self.accepting_updates:
                return
            self.pending = (rows, solution_number)
            if not self.busy:
                self._start_pending_locked()

    def _start_pending_locked(self) -> None:
        job = self.pending
        self.pending = None
        if job is None:
            self.busy = False
            return
        rows, solution_number = job
        self.busy = True
        future = self.executor.submit(_assign_rooms_for_snapshot, self.scheduler, rows, solution_number)
        future.add_done_callback(lambda result, number=solution_number: self._completed(result, number))

    def _completed(self, future, solution_number: int) -> None:
        try:
            update = future.result()
            _log_mip_status(f"Ende Raumvergabe für Lösung #{solution_number}")
            # Auch den ersten fertigen Raumplan zeigen, wenn CP-SAT bereits
            # weiter ist. Nur Rückschritte gegenüber Raumplänen verhindern.
            if self.accepting_updates and solution_number > self.last_emitted_solution:
                self.last_emitted_solution = solution_number
                assigned = sum(bool(row.get("Raum")) for row in update["rows"])
                _log_mip_status(f"Raumvorschau #{solution_number}: "
                                f"{assigned}/{len(update['rows'])} Prüfungen mit Raum")
                bridge.snapshot_ready.emit(update)
        except Exception as exc:
            _log_mip_status(f"Raumvergabe für Lösung #{solution_number} fehlgeschlagen: {exc}")
        with self.lock:
            self._start_pending_locked()

    def shutdown(self, wait: bool = True) -> None:
        with self.lock:
            self.accepting_updates = False
            self.pending = None
        self.executor.shutdown(wait=wait)

    def extract_final_plan(self, solver):
        # Nur die endgültige Raumvergabe meldet Tage, keine parallele Vorschau.
        def room_progress(completed, total):
            bridge.room_progress.emit(completed, total)
            if completed == total:
                bridge.refinement_started.emit(time.monotonic(), self.scheduler._refinement_time_budget)

        number = self.solution_number
        bridge.room_progress.emit(0, 0)
        _log_mip_status(f"Start Raumvergabe und Nachoptimierung für finale Lösung #{number}")
        try:
            rows = self.scheduler.extract_schedule(solver, room_progress=room_progress)
        except Exception as exc:
            _log_mip_status(f"Raumvergabe für finale Lösung #{number} fehlgeschlagen: {exc}")
            raise
        bridge.plan_ready.emit()
        _log_mip_status(f"Ende Raumvergabe und Nachoptimierung für finale Lösung #{number}")
        if rows and all(row.get("Raum") for row in rows):
            bridge.snapshot_ready.emit({
                "rows": rows,
                "rooms": list(self.scheduler.params.rooms),
                "solution_number": number,
                "rooms_ready": True,
                "is_final": True,
            })
            bridge.callback_log.emit(f"finaler Plan: Lösung #{number} übernommen.")
        return rows


def install_live_preview() -> None:
    """Keep the per-day room solver details out of the GUI log."""
    original_assign_rooms = K.ColloquiumScheduler.assign_rooms_for_day_mip
    original_vprint = K.vprint
    mip_log_context = threading.local()

    def compact_vprint(*args, **kwargs):
        if not getattr(mip_log_context, "active", False):
            original_vprint(*args, **kwargs)

    def assign_rooms_without_details(scheduler, *args, **kwargs):
        previous = getattr(mip_log_context, "active", False)
        mip_log_context.active = True
        try:
            return original_assign_rooms(scheduler, *args, **kwargs)
        finally:
            mip_log_context.active = previous

    K.vprint = compact_vprint
    K.ColloquiumScheduler.assign_rooms_for_day_mip = assign_rooms_without_details


# -------------------------
# main
# -------------------------
def main():
    install_live_preview()
    app = QApplication(sys.argv)
    
    #Übersetzungen installieren (vor dem Erzeugen von Widgets!)
    from PySide6.QtCore import QTranslator, QLibraryInfo
    import os, glob

    translations_path = QLibraryInfo.path(QLibraryInfo.LibraryPath.TranslationsPath)
    #print("Qt TranslationsPath:", translations_path)

    tr_qt = QTranslator()
    ok_qt = tr_qt.load("qt_de", translations_path)
    if ok_qt:
        app.installTranslator(tr_qt)

    tr_base = QTranslator()
    ok_base = tr_base.load("qtbase_de", translations_path)
    if ok_base:
        app.installTranslator(tr_base)
    
    app.setFont(FONT_DEFAULT)
    w = MainWindow()
    w.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
