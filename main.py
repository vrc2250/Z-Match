"""
Z-Match
---------------------------------
Matches recorder metadata (CSV) with transmitter audio files (CSV)
using timecode + userbits, then renames/copies files and generates a PDF report.
"""

import datetime
import io
import os
import re
import shutil
import sys
import traceback
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Optional

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


# ---------------------------------------------------------------------------
# CheckboxTreeview — Treeview with a togglable checkbox column
# ---------------------------------------------------------------------------

class CheckboxTreeview(ttk.Treeview):
    """
    A ttk.Treeview subclass that draws a ☐/☑ checkbox as the first visible
    column.  Check-state is stored per *leaf* iid in self._checked.

    Supports two layouts:
        - Flat (default): every row is a leaf with its own checkbox.
        - Grouped: parent rows (e.g. roll folders, inserted via insert_group)
          hold leaf children. A parent shows a tri-state box derived from its
          children (☑ all / ◪ some / ☐ none); clicking it toggles them all.

    Check-state always lives on leaves, so checked_items() and set_all()
    operate on leaves regardless of layout.

    Public API:
        check(iid) / uncheck(iid) / is_checked(iid) -> bool
        checked_items() -> list[str]   # checked leaf iids, in tree order
        set_all(state: bool)           # check or uncheck every leaf
        insert_group(text, iid)        # add a collapsible parent row
        set_tree_mode(enabled: bool)   # show/hide the #0 tree (grouping) column
    """

    BOX_CHECKED   = "☑"
    BOX_UNCHECKED = "☐"
    BOX_PARTIAL   = "◪"
    CB_COL        = "__cb__"

    def __init__(self, parent, columns, **kw):
        all_cols = (self.CB_COL, *columns)
        super().__init__(parent, columns=all_cols, **kw)

        self._checked: set[str] = set()

        # Larger font for the checkbox symbols
        style = ttk.Style()
        style.configure("Checkbox.Treeview", font=("Arial", 14), rowheight=26)
        self.configure(style="Checkbox.Treeview")

        self.heading(self.CB_COL, text=self.BOX_UNCHECKED, command=self._toggle_all)
        self.column(self.CB_COL, width=40, minwidth=40, stretch=False, anchor="center")

        self.bind("<ButtonRelease-1>", self._on_click)

    # ------------------------------------------------------------------
    # Leaf/parent helpers
    # ------------------------------------------------------------------

    def _is_parent(self, iid: str) -> bool:
        return bool(self.get_children(iid))

    def _all_leaves(self) -> list[str]:
        """Every leaf iid in tree order (recursing into groups)."""
        leaves: list[str] = []

        def walk(parent: str) -> None:
            for iid in self.get_children(parent):
                if self.get_children(iid):
                    walk(iid)
                else:
                    leaves.append(iid)

        walk("")
        return leaves

    # ------------------------------------------------------------------
    # Public helpers
    # ------------------------------------------------------------------

    def check(self, iid: str) -> None:
        self._checked.add(iid)
        self._redraw(iid)
        self._redraw_parent(iid)

    def uncheck(self, iid: str) -> None:
        self._checked.discard(iid)
        self._redraw(iid)
        self._redraw_parent(iid)

    def is_checked(self, iid: str) -> bool:
        return iid in self._checked

    def checked_items(self) -> list[str]:
        """Return checked *leaf* iids (in tree order)."""
        return [iid for iid in self._all_leaves() if iid in self._checked]

    def set_all(self, state: bool) -> None:
        """Check or uncheck every leaf, then refresh groups + header."""
        for iid in self._all_leaves():
            if state:
                self._checked.add(iid)
            else:
                self._checked.discard(iid)
            self._redraw(iid)
        self.refresh_all_parents()
        self._sync_header()

    def set_tree_mode(self, enabled: bool) -> None:
        """Show (grouped) or hide (flat) the #0 tree column with expand arrows."""
        if enabled:
            self.configure(show="tree headings")
            self.heading("#0", text="Roll / File")
            self.column("#0", width=220, minwidth=140, stretch=False)
        else:
            self.configure(show="headings")

    def refresh_all_parents(self) -> None:
        """Recompute every group row's tri-state box from its children."""
        for iid in self.get_children(""):
            if self.get_children(iid):
                self._redraw(iid)

    # ------------------------------------------------------------------
    # Overrides / inserts
    # ------------------------------------------------------------------

    def insert(self, parent, index, iid=None, **kw):
        """Insert a leaf row defaulting to checked, then sync header."""
        values = list(kw.pop("values", ()))
        kw["values"] = [self.BOX_CHECKED, *values]
        result = super().insert(parent, index, iid=iid, **kw)
        actual_iid = result if result else iid
        self._checked.add(actual_iid)
        self._sync_header()
        return result

    def insert_group(self, text: str, iid: str, open_: bool = False) -> str:
        """Insert a collapsible parent row (e.g. a roll folder).

        The group is NOT added to _checked — its box is derived from children.
        """
        n_cols = len(self["columns"])
        super().insert(
            "", "end", iid=iid, text=text, open=open_,
            values=[self.BOX_CHECKED, *([""] * (n_cols - 1))],
        )
        return iid

    def delete(self, *items) -> None:
        targets = items if items else self.get_children()
        for iid in targets:
            self._checked.discard(iid)
        super().delete(*targets)
        self._sync_header()

    # ------------------------------------------------------------------
    # Internal
    # ------------------------------------------------------------------

    def reset(self) -> None:
        """Nuke all rows and internal state, leaving a clean empty tree."""
        self._checked.clear()
        for iid in self.get_children():
            super().delete(iid)
        self.heading(self.CB_COL, text=self.BOX_UNCHECKED)

    def _redraw(self, iid: str) -> None:
        """Update one row's checkbox symbol (tri-state for group rows)."""
        children = self.get_children(iid)
        if children:
            on = sum(1 for c in children if c in self._checked)
            if on == 0:
                symbol = self.BOX_UNCHECKED
            elif on == len(children):
                symbol = self.BOX_CHECKED
            else:
                symbol = self.BOX_PARTIAL
        else:
            symbol = self.BOX_CHECKED if iid in self._checked else self.BOX_UNCHECKED
        row_vals = list(self.item(iid, "values"))
        if row_vals:
            row_vals[0] = symbol
            self.item(iid, values=row_vals)

    def _redraw_parent(self, iid: str) -> None:
        parent = self.parent(iid)
        if parent:
            self._redraw(parent)

    def _set_group(self, group_iid: str, state: bool) -> None:
        """Check/uncheck every child of a group row."""
        for child in self.get_children(group_iid):
            if state:
                self._checked.add(child)
            else:
                self._checked.discard(child)
            self._redraw(child)
        self._redraw(group_iid)

    def _sync_header(self) -> None:
        """Header symbol reflects whether every leaf is checked."""
        leaves = self._all_leaves()
        all_on = bool(leaves) and all(iid in self._checked for iid in leaves)
        self.heading(self.CB_COL, text=self.BOX_CHECKED if all_on else self.BOX_UNCHECKED)

    def _toggle_all(self) -> None:
        """Header clicked: if every leaf is checked → uncheck all, else check all."""
        leaves = self._all_leaves()
        all_on = bool(leaves) and all(iid in self._checked for iid in leaves)
        self.set_all(not all_on)

    def _on_click(self, event: tk.Event) -> None:
        """Row clicked: toggle its checkbox. Group rows toggle all their files.

        Clicks on the #0 tree column / expand arrow report region 'tree', so
        they fall through to ttk's native expand/collapse and never toggle.
        """
        region = self.identify_region(event.x, event.y)
        if region != "cell":
            return  # heading + expand-arrow clicks handled elsewhere
        iid = self.identify_row(event.y)
        if not iid:
            return
        if self.get_children(iid):  # group row → toggle all children
            children = self.get_children(iid)
            all_on = all(c in self._checked for c in children)
            self._set_group(iid, not all_on)
        elif iid in self._checked:
            self.uncheck(iid)
        else:
            self.check(iid)
        self._sync_header()

try:
    from fpdf import FPDF
    FPDF_AVAILABLE = True
except ImportError:
    FPDF_AVAILABLE = False


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

APP_TITLE = "Z-Match"
APP_GEOMETRY = "1250x850"
DEFAULT_FPS = 23.98
DEFAULT_OFFSET_SECONDS = 3.0

MATCH_COLORS: list[dict] = [
    {"bg": "#c8e6c9", "fg": "black"},
    {"bg": "#bbdefb", "fg": "black"},
    {"bg": "#fff9c4", "fg": "black"},
    {"bg": "#f8bbd0", "fg": "black"},
    {"bg": "#e1bee7", "fg": "black"},
    {"bg": "#ffccbc", "fg": "black"},
]


# ---------------------------------------------------------------------------
# Data layer
# ---------------------------------------------------------------------------

@dataclass
class MatchResult:
    """Represents a single matched recorder/transmitter pair."""
    recorder_idx: int
    transmitter_idx: int
    new_filename: str
    original_filename: str
    offset_seconds: float
    fps_mismatch: bool = False          # True when recorder/transmitter FPS differ
    fps_recorder: float = DEFAULT_FPS
    fps_transmitter: float = DEFAULT_FPS


def timecode_to_seconds(tc: str, fps: float = DEFAULT_FPS) -> float:
    """Convert a timecode string (HH:MM:SS:FF) to total seconds."""
    try:
        h, m, s, f = map(float, re.split(r'[:;.]', str(tc)))
        return h * 3600 + m * 60 + s + f / fps
    except Exception:
        return 0.0


def parse_csv(path: str, list_num: int) -> tuple[pd.DataFrame, str]:
    """
    Read and normalise a recorder or transmitter CSV file.

    Returns:
        (DataFrame, sound_roll_string)  — sound_roll is empty for transmitter files.
    """
    with open(path, "r", encoding="latin1") as fh:
        content = fh.read()

    lines = content.splitlines()
    sound_roll = "---"

    if list_num == 1:
        for line in lines:
            if "FolderName" in line:
                value = line.split("FolderName", 1)[1]
                value = value.replace("=", "").replace(":", "").strip()
                sound_roll = value.split(",")[0].strip()
                break

    header_idx = next(i for i, line in enumerate(lines) if "FileID" in line)
    df = pd.read_csv(
        io.StringIO("\n".join(lines[header_idx:])),
        skipinitialspace=True,
        dtype=str,
    )
    df.columns = [str(c).replace('"', "").strip() for c in df.columns]
    df = df.map(
        lambda x: str(x).replace('"', "").strip()
        if isinstance(x, str) and str(x).lower() != "nan"
        else ""
    )
    return df, sound_roll


# Column names used to tag aggregated recorder rows with their origin roll.
# Double-underscored to avoid clashing with any real recorder CSV column.
SOUND_ROLL_COL = "__SoundRoll__"
ROLL_FOLDER_COL = "__RollFolder__"


def _find_recorder_csv(folder: str) -> Optional[str]:
    """Return the first CSV under *folder* that looks like a recorder export.

    A recorder CSV is identified by a 'FileID' header somewhere in the file
    (the same marker parse_csv uses). Searches the folder recursively so the
    CSV can sit at the roll's top level or in a subfolder.
    """
    for root, _dirs, files in os.walk(folder):
        for name in sorted(files):
            if not name.lower().endswith(".csv"):
                continue
            path = os.path.join(root, name)
            try:
                with open(path, "r", encoding="latin1") as fh:
                    head = fh.read(16384)
            except OSError:
                continue
            if "FileID" in head:
                return path
    return None


def scan_recorder_folder(
    top_dir: str,
) -> tuple[Optional[pd.DataFrame], list[str], list[str]]:
    """Aggregate every roll subfolder's recorder CSV into one DataFrame.

    Walks the immediate subfolders of *top_dir* (each a Master Recorder roll),
    parses the recorder CSV found in each, tags its rows with the roll's
    sound-roll value and origin folder, and concatenates them.

    Returns:
        (combined_df or None, roll_names, warnings)
        - combined_df has a fresh 0..N index so tree iids / recorder_idx stay
          unique across rolls; None if no recorder CSV was found anywhere.
        - roll_names: sound-roll string per contributing folder, in scan order.
        - warnings: human-readable notes about skipped/failed folders.
    """
    frames: list[pd.DataFrame] = []
    rolls: list[str] = []
    warnings: list[str] = []

    for entry in sorted(os.listdir(top_dir)):
        sub = os.path.join(top_dir, entry)
        if not os.path.isdir(sub):
            continue
        csv_path = _find_recorder_csv(sub)
        if not csv_path:
            warnings.append(f"No recorder CSV found in: {entry}")
            continue
        try:
            df, sound_roll = parse_csv(csv_path, 1)
        except Exception as exc:
            warnings.append(f"Failed to parse {entry}: {exc}")
            continue
        df[SOUND_ROLL_COL] = sound_roll
        df[ROLL_FOLDER_COL] = sub
        frames.append(df)
        rolls.append(sound_roll)

    if not frames:
        return None, [], warnings

    # Rolls can have different track-column sets (e.g. Track1-2 vs Track1-8),
    # so concat fills the gaps with NaN. parse_csv already blanked NaN per file;
    # re-blank here so downstream string joins never hit a float NaN.
    combined = pd.concat(frames, ignore_index=True).fillna("")
    return combined, rolls, warnings


def find_matches(
    recorder_df: pd.DataFrame,
    transmitter_df: pd.DataFrame,
    recorder_indices: list[int],
    track_col: str,
    offset_limit: float,
) -> list[MatchResult]:
    """Return all recorder/transmitter pairs that agree on userbits and timecode."""
    results: list[MatchResult] = []

    for rec_idx in recorder_indices:
        rec_row = recorder_df.loc[rec_idx]
        fps_rec = float(rec_row.get("FrameRate", DEFAULT_FPS))
        tc_rec = timecode_to_seconds(rec_row.get("TimeCode"), fps_rec)
        ub_rec = str(rec_row.get("UserBits"))
        char = rec_row.get(track_col, "")

        for trans_idx, trans_row in transmitter_df.iterrows():
            fps_trans = float(trans_row.get("FrameRate", DEFAULT_FPS) or DEFAULT_FPS)
            tc_trans = timecode_to_seconds(trans_row.get("TimeCode"), fps_trans)
            ub_match = ub_rec == str(trans_row.get("UserBits"))
            tc_match = abs(tc_rec - tc_trans) <= offset_limit

            if ub_match and tc_match:
                orig = str(trans_row.get("FileName", "")).strip()
                ext = os.path.splitext(orig)[1]
                new_name = (
                    f"{rec_row.get('Scene')}-T{rec_row.get('Take')}-{char}{ext}"
                )
                results.append(
                    MatchResult(
                        recorder_idx=rec_idx,
                        transmitter_idx=trans_idx,
                        new_filename=new_name,
                        original_filename=orig,
                        offset_seconds=abs(tc_rec - tc_trans),
                        fps_mismatch=(fps_rec != fps_trans),
                        fps_recorder=fps_rec,
                        fps_transmitter=fps_trans,
                    )
                )
    return results


def copy_and_rename_files(
    matches: list[MatchResult],
    source_dir: str,
    dest_dir: str,
    actual_files_map: Optional[dict[str, str]] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> tuple[list[MatchResult], list[str]]:
    """
    Copy matched files to dest_dir with their new names.

    Args:
        actual_files_map: Optional dict of {lowercase_name: actual_name} for
                          case-insensitive lookup. Built from os.listdir if not provided.
        progress_callback: Optional callable invoked as (done, total, filename)
                           after each file is processed, for UI progress reporting.

    Returns:
        (successful_matches, error_messages)
    """
    os.makedirs(dest_dir, exist_ok=True)
    successful: list[MatchResult] = []
    errors: list[str] = []

    # Build case-insensitive map if not supplied
    if actual_files_map is None:
        actual_files_map = {f.lower(): f for f in os.listdir(source_dir)}

    total = len(matches)
    for done, match in enumerate(matches, start=1):
        # Resolve the real filename on disk (handles .WAV vs .wav etc.)
        actual_name = actual_files_map.get(match.original_filename.lower())
        if not actual_name:
            errors.append(f"NOT FOUND on disk: {match.original_filename}")
            if progress_callback:
                progress_callback(done, total, match.original_filename)
            continue

        src = os.path.join(source_dir, actual_name)
        dst = os.path.join(dest_dir, match.new_filename)

        try:
            shutil.copy2(src, dst)
            successful.append(match)
        except OSError as exc:
            errors.append(f"COPY FAILED: {actual_name}\n  → {exc}")

        if progress_callback:
            progress_callback(done, total, match.new_filename)

    return successful, errors


def generate_pdf_report(
    dest_dir: str,
    folder_name: str,
    matches: list[MatchResult],
    recorder_df: pd.DataFrame,
    transmitter_df: pd.DataFrame,
) -> None:
    """Write a landscape A4 PDF sound report to dest_dir."""
    if not FPDF_AVAILABLE:
        return

    try:
        pdf = FPDF(orientation="L", unit="mm", format="A4")
        pdf.add_page()

        # Title
        pdf.set_font("helvetica", "B", 16)
        pdf.cell(0, 10, f"Sound Report for '{folder_name}'", ln=True, align="C")
        pdf.ln(5)

        # Header row
        pdf.set_font("helvetica", "B", 10)
        pdf.set_fill_color(220, 220, 220)
        headers = [
            ("New Filename", 75),
            ("Old Filename", 75),
            ("Transmitter TC", 40),
            ("Userbits", 40),
            ("Offset", 30),
        ]
        for label, width in headers:
            pdf.cell(width, 8, label, border=1, align="C", fill=True)
        pdf.ln()

        # Data rows
        pdf.set_font("helvetica", "", 9)
        for match in matches:
            trans_row = transmitter_df.loc[match.transmitter_idx]
            pdf.cell(75, 7, match.new_filename, border=1)
            pdf.cell(75, 7, match.original_filename, border=1)
            pdf.cell(40, 7, str(trans_row.get("TimeCode", "")), border=1, align="C")
            pdf.cell(40, 7, str(trans_row.get("UserBits", "")), border=1, align="C")
            pdf.cell(30, 7, f"{match.offset_seconds:.2f}s", border=1, align="C")
            pdf.ln()

        report_path = os.path.join(dest_dir, f"{folder_name}.pdf")
        pdf.output(report_path)

    except Exception as exc:
        print(f"PDF generation error: {exc}")


def identify_active_tracks(df: pd.DataFrame) -> tuple[list[str], dict[str, str]]:
    """
    Scan recorder DataFrame for populated track/name columns.
    Handles both modern format (Track1, Track2...) and
    older Zaxcom Maxx/Nomad format (Name1, Name2...).

    Returns:
        (active_cols, display_name -> column_name mapping)
    """
    track_cols = [
        c for c in df.columns
        if (c.startswith("Name") or c.startswith("Track")) and c != "Tracks"
    ]
    active_cols: list[str] = []
    mapping: dict[str, str] = {}

    for col in track_cols:
        populated = [n for n in df[col].unique() if n != ""]
        if not populated:
            continue
        active_cols.append(col)

        # Build a human-readable display name:
        # - Single unique value → use that value (e.g. "MIX", "Boom")
        # - Multiple values → use the most common non-empty value + col name
        #   so the user knows which track slot it is
        if len(populated) == 1:
            display = populated[0]
        else:
            most_common = max(populated, key=lambda n: list(df[col]).count(n))
            display = f"{most_common} ({col})"

        # Avoid duplicate display names
        if display in mapping:
            display = f"{display} ({col})"
        mapping[display] = col

    return active_cols, mapping


# ---------------------------------------------------------------------------
# UI helpers
# ---------------------------------------------------------------------------

def build_treeview(
    parent: tk.Widget,
    columns: tuple[str, ...],
    use_checkboxes: bool = False,
) -> ttk.Treeview:
    """
    Create a scrollable Treeview and configure match-colour tags.

    Args:
        use_checkboxes: If True, returns a CheckboxTreeview with a leading
                        ☐/☑ column.  The header acts as Select All toggle.
    """
    if use_checkboxes:
        tree: ttk.Treeview = CheckboxTreeview(parent, columns=columns, show="headings")
    else:
        tree = ttk.Treeview(parent, columns=columns, show="headings")

    for col in columns:
        tree.heading(col, text=col)
        tree.column(col, width=200 if "Names" in col else 110)

    scrollbar = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scrollbar.set)
    tree.pack(side="left", expand=True, fill="both")
    scrollbar.pack(side="right", fill="y")

    for i, color in enumerate(MATCH_COLORS):
        tree.tag_configure(f"match_{i}", background=color["bg"], foreground=color["fg"])

    return tree


def scroll_tree_to_item(tree: ttk.Treeview, item_index: int) -> None:
    """Scroll a Treeview so that item_index is near the top."""
    total = len(tree.get_children())
    if total > 0:
        tree.yview_moveto(item_index / total)


def _natural_key(value: str) -> list:
    """Split a string into text/number chunks for human-friendly sorting,
    so "Scene 2" sorts before "Scene 10" and "12A" sorts near "12B"."""
    return [int(t) if t.isdigit() else t.lower()
            for t in re.split(r"(\d+)", str(value))]


def _scene_root(scene: str) -> str:
    """Return the root scene number, e.g. '12' from '12A' or '12B-pickup'.

    Groups all lettered versions of a scene together. Falls back to the whole
    value when it has no leading digits (e.g. 'PU12'), or '—' when empty.
    """
    m = re.match(r"\s*(\d+)", str(scene))
    return m.group(1) if m else (str(scene).strip() or "—")


def build_output_folder_name(rolls: list[str], names: list[str],
                             max_len: int = 120) -> str:
    """Compose the destination folder name 'SR<rolls>_<characters>'.

    Lists every roll when that fits, but a transmitter can match takes across
    many rolls — joining 25+ roll names overflows the filesystem's 255-byte
    name limit. So when the full name is too long, the roll list collapses to
    a sorted first-to-last range + count, and the character list is trimmed as
    a last resort, keeping the result safely under *max_len*.
    """
    def clean(s: str) -> str:
        return re.sub(r"[^\w\-]", "-", s)

    char_seg = clean("-".join(dict.fromkeys(n for n in names if n)) or "Unknown")
    uniq_rolls = list(dict.fromkeys(r for r in rolls if r))
    roll_seg = clean("-".join(uniq_rolls) or "Unknown")

    name = f"SR{roll_seg}_{char_seg}"
    if len(name) <= max_len:
        return name

    # Too long: summarise the rolls as a natural-sorted range + count.
    if len(uniq_rolls) > 1:
        ordered = sorted(uniq_rolls, key=_natural_key)
        roll_seg = clean(f"{ordered[0]}-to-{ordered[-1]}_{len(uniq_rolls)}rolls")
    name = f"SR{roll_seg}_{char_seg}"
    if len(name) <= max_len:
        return name

    # Still long: trim the character segment.
    prefix = f"SR{roll_seg}_"
    keep = max(1, max_len - len(prefix) - 4)
    return f"{prefix}{char_seg[:keep].rstrip('-')}-etc"


def enable_column_sort(tree: ttk.Treeview, columns: tuple[str, ...]) -> None:
    """Let the given data columns be sorted by clicking their header.

    Each click toggles ascending/descending. Only top-level rows are
    reordered; each row keeps its values and (for a CheckboxTreeview) its
    check state, since tree.move() preserves the item by iid.
    """
    def sort_by(col: str, descending: bool) -> None:
        items = [(tree.set(iid, col), iid) for iid in tree.get_children("")]
        items.sort(key=lambda t: _natural_key(t[0]), reverse=descending)
        for pos, (_val, iid) in enumerate(items):
            tree.move(iid, "", pos)
        tree.heading(col, command=lambda c=col: sort_by(c, not descending))

    for col in columns:
        tree.heading(col, command=lambda c=col: sort_by(c, False))


def disable_column_sort(tree: ttk.Treeview, columns: tuple[str, ...]) -> None:
    """Remove header click-sort commands (used in the grouped-by-roll view)."""
    for col in columns:
        tree.heading(col, command="")


# ---------------------------------------------------------------------------
# Crash handling — log + surface errors instead of the window vanishing
# ---------------------------------------------------------------------------

CRASH_LOG = Path.home() / "Z-Match-crash.log"


def _write_crash(exc_type, exc_value, exc_tb) -> str:
    """Append a timestamped traceback to CRASH_LOG; return the formatted text."""
    text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
    try:
        with open(CRASH_LOG, "a", encoding="utf-8") as fh:
            fh.write(f"\n{'=' * 70}\n"
                     f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n{text}")
    except OSError:
        pass
    return text


def install_crash_handler(root: tk.Tk) -> None:
    """Route unexpected errors to a dialog + log instead of a silent exit.

    PyInstaller --windowed builds have no console, so an uncaught exception
    just makes the window disappear. This captures both Tk callback exceptions
    (buttons, bindings — the usual GUI case) and anything uncaught via
    sys.excepthook, writes the traceback to CRASH_LOG, and shows the user a
    dialog pointing at it. Callback errors are non-fatal, so the app keeps
    running where it previously would have vanished.
    """
    def report(exc_type, exc_value, exc_tb):
        _write_crash(exc_type, exc_value, exc_tb)
        try:
            messagebox.showerror(
                "Z-Match — Unexpected Error",
                f"Something went wrong:\n\n{exc_type.__name__}: {exc_value}\n\n"
                f"A full report was saved to:\n{CRASH_LOG}\n\n"
                f"The app will try to keep running — restart it if it misbehaves.",
            )
        except Exception:
            pass  # never let the error handler itself crash

    root.report_callback_exception = report
    sys.excepthook = report


# ---------------------------------------------------------------------------
# Application
# ---------------------------------------------------------------------------

class AudioRenamerApp:
    """Main application window for Z-Match."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry(APP_GEOMETRY)

        # Log + surface errors instead of the window silently disappearing
        install_crash_handler(self.root)

        # State
        self.recorder_df: Optional[pd.DataFrame] = None
        self.transmitter_df: Optional[pd.DataFrame] = None
        self.matches: list[MatchResult] = []
        self.filtered_recorder_indices: list[int] = []
        self.track_mapping: dict[str, str] = {}
        self.active_track_cols: list[str] = []
        self.transmitter_source_dir: Optional[str] = None

        # Recorder list layout: "flat" (all files, sortable) or "roll" (grouped)
        self.recorder_view = "flat"

        # Paths
        self.home_dir = str(Path.home())
        self.downloads_dir = str(Path.home() / "Downloads")

        # Tk variables
        self.sound_roll_var = tk.StringVar(value="---")
        self.time_offset_var = tk.DoubleVar(value=DEFAULT_OFFSET_SECONDS)

        self._build_ui()

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        self._build_top_bar()
        self._build_main_pane()

    def _build_top_bar(self) -> None:
        """Configuration bar at the top of the window."""
        bar = tk.LabelFrame(self.root, text="Configuration & Recorder Metadata Version 1.0")
        bar.pack(pady=10, fill="x", padx=10)

        # File loaders — two recorder modes stacked in column 0
        tk.Button(bar, text="Load Recorder CSV", command=lambda: self._load_file(1), width=18).grid(
            row=0, column=0, padx=2, pady=(10, 1)
        )
        tk.Button(bar, text="Load Recorder Folder", command=self._load_recorder_folder, width=18).grid(
            row=1, column=0, padx=2, pady=(1, 10)
        )
        tk.Button(bar, text="Load Transmitter CSV", command=lambda: self._load_file(2), width=18).grid(
            row=0, column=1, padx=2, pady=(10, 1)
        )
        self.change_view_btn = tk.Button(
            bar, text="Change View", command=self._change_recorder_view,
            width=18, state="disabled",
        )
        self.change_view_btn.grid(row=1, column=1, padx=2, pady=(1, 10))

        # Offset spinner
        tk.Label(bar, text="Offset(s):").grid(row=0, column=2, rowspan=2, padx=2)
        tk.Spinbox(bar, from_=0, to=15, increment=1.0, textvariable=self.time_offset_var, width=4).grid(
            row=0, column=3, rowspan=2
        )

        # Sound roll display
        tk.Label(bar, text="Sound Roll:").grid(row=0, column=4, sticky="e", padx=5)
        tk.Label(bar, textvariable=self.sound_roll_var, font=("Arial", 11, "bold"), fg="#D32F2F").grid(
            row=0, column=5, sticky="w"
        )

        # Track selector
        tk.Label(bar, text="Track:").grid(row=1, column=4, sticky="e", padx=5)
        self.track_combo = ttk.Combobox(bar, width=25, state="readonly")
        self.track_combo.grid(row=1, column=5, sticky="w")
        self.track_combo.bind("<<ComboboxSelected>>", self._on_track_selected)

        # Action buttons
        self.match_btn = tk.Button(
            bar, text="Match & Preview", command=self._compare_and_preview,
            bg="#2196F3", fg="white", width=14, state="disabled",
        )
        self.match_btn.grid(row=0, column=6, rowspan=2, padx=10)

        self.rename_btn = tk.Button(
            bar, text="COMMIT & SAVE RENAMED", command=self._execute_rename,
            bg="#4CAF50", fg="white", width=22, state="disabled",
        )
        self.rename_btn.grid(row=0, column=7, rowspan=2, padx=5)

    def _build_main_pane(self) -> None:
        """Vertically split pane: two source lists on top, preview below."""
        paned = tk.PanedWindow(self.root, orient=tk.VERTICAL)
        paned.pack(expand=True, fill="both", padx=10)

        # --- Source lists ---
        list_frame = tk.Frame(paned)

        self.recorder_frame = tk.LabelFrame(list_frame, text="Recorder Metadata")
        self.recorder_frame.pack(side="left", expand=True, fill="both", padx=2)
        self.recorder_columns = ("TimeCode", "UserBits", "Scene", "Take", "All Tracks / Names")
        self.recorder_tree = build_treeview(
            self.recorder_frame,
            self.recorder_columns,
            use_checkboxes=True,
        )

        self.transmitter_frame = tk.LabelFrame(list_frame, text="Transmitter Files")
        self.transmitter_frame.pack(side="left", expand=True, fill="both", padx=2)
        self.transmitter_tree = build_treeview(
            self.transmitter_frame, ("TimeCode", "UserBits", "FileName")
        )

        paned.add(list_frame)

        # --- Preview pane ---
        preview_frame = tk.LabelFrame(paned, text="Proposed Filename Changes")
        self.preview_frame_ref = preview_frame

        self.preview_tree = ttk.Treeview(
            preview_frame,
            columns=("Old", "New", "Status", "Offset", "FPS", "Warning"),
            show="headings",
        )
        for col, label, width, anchor, stretch in [
            ("Old",     "Original Filename", 300, "w",      True),
            ("New",     "New Filename",      300, "w",      True),
            ("Status",  "ID",                 50, "center", False),
            ("Offset",  "Offset",             70, "center", False),
            ("FPS",     "FPS (R / T)",        90, "center", False),
            ("Warning", "⚠ FPS",              60, "center", False),
        ]:
            self.preview_tree.heading(col, text=label)
            self.preview_tree.column(col, width=width, anchor=anchor, stretch=stretch)

        # Tag for FPS mismatch rows in the preview
        self.preview_tree.tag_configure(
            "fps_warn", background="#FFF3CD", foreground="#7B4F00"
        )

        self.preview_tree.pack(expand=True, fill="both")
        paned.add(preview_frame)

    # ------------------------------------------------------------------
    # File loading
    # ------------------------------------------------------------------

    def _load_file(self, list_num: int) -> None:
        label = "Recorder" if list_num == 1 else "Transmitter"
        path = filedialog.askopenfilename(
            initialdir=self.home_dir,
            title=f"Select {label} CSV File",
            filetypes=[("CSV files", "*.csv")],
        )
        if not path:
            return

        try:
            df, sound_roll = parse_csv(path, list_num)
        except Exception as exc:
            messagebox.showerror("Error", f"Could not parse file:\n{exc}")
            return

        if list_num == 1:
            self.recorder_df = df
            self.sound_roll_var.set(sound_roll)
            # A single CSV is one roll — the flat sortable view is the only one
            # that makes sense, so skip the view picker.
            self.recorder_view = "flat"
            self._setup_track_selector(df)
        else:
            self.transmitter_df = df
            self.transmitter_source_dir = os.path.dirname(path)
            self._populate_tree(
                self.transmitter_tree, df, ["TimeCode", "UserBits", "FileName"]
            )
            self.transmitter_frame.config(text=f"Transmitter Files (Count: {len(df)})")

        self._update_match_button_state()

    def _choose_recorder_view(self) -> str:
        """Modal popup to pick how the aggregated recorder list is displayed.

        Returns "roll" (grouped, collapsible per roll) or "flat" (all files,
        sortable columns). Defaults to "flat" if the window is closed.
        """
        dlg = tk.Toplevel(self.root)
        dlg.withdraw()
        dlg.title("Choose Recorder View")
        dlg.resizable(False, False)
        choice = {"view": "flat"}

        tk.Label(dlg, text="How should the recorder list be shown?",
                 font=("Arial", 13, "bold")).pack(padx=24, pady=(18, 12))

        def pick(view: str) -> None:
            choice["view"] = view
            dlg.destroy()

        btns = tk.Frame(dlg)
        btns.pack(padx=24, pady=(0, 18))
        tk.Button(
            btns, text="Group by Roll\n(roll folders expand to files)",
            command=lambda: pick("roll"), width=26, height=3,
            bg="#2196F3", fg="white", font=("Arial", 10),
        ).pack(side="left", padx=6)
        tk.Button(
            btns, text="Group by Scene\n(scene number expands to takes)",
            command=lambda: pick("scene"), width=26, height=3,
            bg="#7E57C2", fg="white", font=("Arial", 10),
        ).pack(side="left", padx=6)
        tk.Button(
            btns, text="All Files\n(flat, click headers to sort)",
            command=lambda: pick("flat"), width=26, height=3,
            bg="#4CAF50", fg="white", font=("Arial", 10),
        ).pack(side="left", padx=6)

        # Centre over the main window before showing (avoids corner flash)
        self.root.update_idletasks()
        dlg.update_idletasks()
        root_x, root_y = self.root.winfo_rootx(), self.root.winfo_rooty()
        root_w, root_h = self.root.winfo_width(), self.root.winfo_height()
        dlg_w, dlg_h = dlg.winfo_reqwidth(), dlg.winfo_reqheight()
        mx = root_x + (root_w - dlg_w) // 2
        my = root_y + (root_h - dlg_h) // 2
        dlg.geometry(f"{dlg_w}x{dlg_h}+{mx}+{my}")
        dlg.deiconify()
        dlg.grab_set()
        self.root.wait_window(dlg)
        return choice["view"]

    def _change_recorder_view(self) -> None:
        """Re-open the view picker on demand and re-render the recorder list.

        Current check selections are preserved (they live on leaf iids, which
        are stable across layouts), so switching views never loses work.
        """
        if self.recorder_df is None:
            messagebox.showinfo(
                "No Recorder Data",
                "Load a recorder CSV or folder first, then you can change the view.",
            )
            return
        new_view = self._choose_recorder_view()
        if new_view == self.recorder_view:
            return
        self.recorder_view = new_view
        self._refresh_recorder_list()

    def _load_recorder_folder(self) -> None:
        """Scan a top-level folder of recorder roll subfolders into one catalog.

        Each immediate subfolder is treated as a Master Recorder roll; its
        recorder CSV is parsed and all rows are aggregated into one combined
        recorder_df. The transmitter side is unaffected — you still load and
        run each transmitter folder individually against this catalog.
        """
        top = filedialog.askdirectory(
            initialdir=self.home_dir,
            title="Select TOP folder containing Recorder roll subfolders",
        )
        if not top:
            return

        try:
            df, rolls, warnings = scan_recorder_folder(top)
        except Exception as exc:
            messagebox.showerror("Error", f"Could not scan folder:\n{exc}")
            return

        if df is None:
            detail = "\n".join(warnings[:15]) if warnings else ""
            messagebox.showerror(
                "No Recorder CSVs Found",
                f"No recorder CSV (containing a 'FileID' header) was found in any "
                f"subfolder of:\n{top}\n\n{detail}",
            )
            return

        self.recorder_df = df

        # Sound-roll display: one roll shows its value, several show a count
        unique_rolls = list(dict.fromkeys(r for r in rolls if r))
        self.sound_roll_var.set(
            unique_rolls[0] if len(unique_rolls) == 1 else f"{len(unique_rolls)} rolls"
        )

        # Let the user pick how the recorder list is laid out for this project
        self.recorder_view = self._choose_recorder_view()
        self._setup_track_selector(df)
        self._update_match_button_state()

        summary = (
            f"Loaded {len(df)} take(s) from {len(rolls)} recorder roll(s):\n"
            f"{', '.join(unique_rolls)}"
        )
        if warnings:
            summary += "\n\nSkipped:\n" + "\n".join(warnings[:15])
            if len(warnings) > 15:
                summary += f"\n...and {len(warnings) - 15} more."
            messagebox.showwarning("Recorder Folders Scanned", summary)
        else:
            messagebox.showinfo("Recorder Folders Scanned", summary)

    # ------------------------------------------------------------------
    # Track selector
    # ------------------------------------------------------------------

    def _setup_track_selector(self, df: pd.DataFrame) -> None:
        self.active_track_cols, self.track_mapping = identify_active_tracks(df)
        display_options = ["Select Track"] + list(self.track_mapping.keys())
        self.track_combo["values"] = display_options
        self.track_combo.current(0)
        # Fresh load: wipe any carried-over check state so every file starts
        # selected. (Track-filter changes keep state via _refresh_recorder_list.)
        self.recorder_tree.reset()
        self._refresh_recorder_list()
        self.change_view_btn.config(state="normal")

    def _on_track_selected(self, _event=None) -> None:
        self._refresh_recorder_list()
        self._update_match_button_state()

    def _refresh_recorder_list(self) -> None:
        if self.recorder_df is None:
            return

        # Preserve existing check state (per leaf iid) before clearing the tree.
        # Rows not yet seen default to checked when first inserted.
        saved_checks: dict[str, bool] = {
            iid: self.recorder_tree.is_checked(iid)
            for iid in self.recorder_tree._all_leaves()
        }

        selection = self.track_combo.get()
        self.recorder_tree.reset()
        self.filtered_recorder_indices = []

        # Gather the (idx, row, names) tuples to display, honouring the track
        # filter.  In "Select Track" mode the names cell lists every active
        # track; otherwise it shows just the selected character.
        display_rows: list[tuple[int, pd.Series, str]] = []
        for idx, row in self.recorder_df.iterrows():
            if selection == "Select Track":
                names = ", ".join(
                    row.get(c, "") for c in self.active_track_cols if row.get(c, "")
                )
                display_rows.append((idx, row, names))
            else:
                col = self.track_mapping.get(selection, "")
                char = row.get(col, "")
                if char:
                    display_rows.append((idx, row, char))

        def row_values(row: pd.Series, names: str) -> list:
            return [row.get("TimeCode"), row.get("UserBits"),
                    row.get("Scene"), row.get("Take"), names]

        if self.recorder_view in ("roll", "scene"):
            # Grouped: a collapsible parent per roll folder or scene number,
            # with files nested underneath and a tri-state group checkbox.
            self.recorder_tree.set_tree_mode(True)
            disable_column_sort(self.recorder_tree, self.recorder_columns)

            if self.recorder_view == "roll":
                self.recorder_tree.heading("#0", text="Roll / File")
                # Group by folder (unique), label by sound roll; keep scan order.
                def group_key(row):
                    return str(row.get(ROLL_FOLDER_COL, "")) or "—"
                def group_label(key, row):
                    return f"Roll {str(row.get(SOUND_ROLL_COL, '')) or '—'}"
                prefix, unit, sort_groups = "__roll__", "roll(s)", False
            else:  # scene
                self.recorder_tree.heading("#0", text="Scene / File")
                # Group by root scene number so 12A/12B/12C share one node.
                def group_key(row):
                    return _scene_root(row.get("Scene", ""))
                def group_label(key, row):
                    return f"Scene {key}"
                prefix, unit, sort_groups = "__scene__", "scene(s)", True

            groups: dict[str, list[tuple[int, pd.Series, str]]] = {}
            labels: dict[str, str] = {}
            order: list[str] = []
            for idx, row, names in display_rows:
                key = group_key(row)
                if key not in groups:
                    groups[key] = []
                    labels[key] = group_label(key, row)
                    order.append(key)
                groups[key].append((idx, row, names))

            if sort_groups:
                order.sort(key=_natural_key)
                # Within each scene, order by scene version then take.
                for key in groups:
                    groups[key].sort(key=lambda t: (
                        _natural_key(str(t[1].get("Scene", ""))),
                        _natural_key(str(t[1].get("Take", ""))),
                    ))

            for key in order:
                items = groups[key]
                group_iid = f"{prefix}{key}"
                self.recorder_tree.insert_group(
                    f"{labels[key]}  ({len(items)})", group_iid
                )
                for idx, row, names in items:
                    self.recorder_tree.insert(
                        group_iid, "end", values=row_values(row, names), iid=str(idx)
                    )
                    self.filtered_recorder_indices.append(idx)
            frame_label = (
                f"Recorder Metadata — {len(groups)} {unit}, "
                f"{len(display_rows)} take(s)"
            )
        else:
            # Flat: every take as its own sortable row.
            self.recorder_tree.set_tree_mode(False)
            enable_column_sort(self.recorder_tree, self.recorder_columns)
            for idx, row, names in display_rows:
                self.recorder_tree.insert(
                    "", "end", values=row_values(row, names), iid=str(idx)
                )
                self.filtered_recorder_indices.append(idx)
            if selection == "Select Track":
                frame_label = f"Recorder Metadata (Total Takes: {len(display_rows)})"
            else:
                frame_label = f"Recorder Metadata ({selection} Count: {len(display_rows)})"

        self.recorder_frame.config(text=frame_label)

        # Restore saved check states; brand-new rows stay checked (insert default).
        for iid in self.recorder_tree._all_leaves():
            if iid in saved_checks and not saved_checks[iid]:
                self.recorder_tree.uncheck(iid)
        self.recorder_tree.refresh_all_parents()
        self.recorder_tree._sync_header()

    # ------------------------------------------------------------------
    # Matching
    # ------------------------------------------------------------------

    def _compare_and_preview(self) -> None:
        if self.recorder_df is None or self.transmitter_df is None:
            return

        track_display = self.track_combo.get()
        track_col = self.track_mapping.get(track_display, "")

        # Clear previous results. Recorder rows may be nested under roll groups
        # in View 1, so clear tags on leaves (files), not just top-level rows.
        self.matches = []
        self.preview_tree.delete(*self.preview_tree.get_children())
        for item in self.recorder_tree._all_leaves():
            self.recorder_tree.item(item, tags=())
        for item in self.transmitter_tree.get_children():
            self.transmitter_tree.item(item, tags=())

        # Only match against rows the user has checked (iids are pandas df indices)
        checked_iids = (
            self.recorder_tree.checked_items()
            if isinstance(self.recorder_tree, CheckboxTreeview)
            else [str(i) for i in self.filtered_recorder_indices]
        )
        # All visible rows are valid candidates — no secondary filter needed
        checked_indices = [int(iid) for iid in checked_iids]

        if not checked_indices:
            messagebox.showwarning("No Rows Selected",
                                   "Please check at least one row in the Recorder list.")
            return

        self.matches = find_matches(
            recorder_df=self.recorder_df,
            transmitter_df=self.transmitter_df,
            recorder_indices=checked_indices,
            track_col=track_col,
            offset_limit=self.time_offset_var.get(),
        )

        first_rec_iid = first_trans_idx = None
        mismatch_count = 0

        # Tag for orange highlight on transmitter tree
        self.transmitter_tree.tag_configure(
            "fps_mismatch", background="#FF8F00", foreground="white"
        )

        for match_num, match in enumerate(self.matches):
            tag = f"match_{match_num % len(MATCH_COLORS)}"
            rec_iid = str(match.recorder_idx)
            trans_iid = str(match.transmitter_idx)

            if self.recorder_tree.exists(rec_iid):
                self.recorder_tree.item(rec_iid, tags=(tag,))

            if self.transmitter_tree.exists(trans_iid):
                # If FPS mismatch, override the colour tag with the warning one
                if match.fps_mismatch:
                    self.transmitter_tree.item(trans_iid, tags=("fps_mismatch",))
                else:
                    self.transmitter_tree.item(trans_iid, tags=(tag,))

            if first_rec_iid is None and self.recorder_tree.exists(rec_iid):
                first_rec_iid = rec_iid
                first_trans_idx = self.transmitter_tree.index(trans_iid)

            fps_label = f"{match.fps_recorder:.2f} / {match.fps_transmitter:.2f}"
            warning_label = "⚠ MISMATCH" if match.fps_mismatch else "✓ OK"
            preview_tag = "fps_warn" if match.fps_mismatch else ""

            self.preview_tree.insert(
                "", "end",
                values=(
                    match.original_filename,
                    match.new_filename,
                    str(match_num + 1),
                    f"{match.offset_seconds:.2f}s",
                    fps_label,
                    warning_label,
                ),
                tags=(preview_tag,) if preview_tag else (),
            )

            if match.fps_mismatch:
                mismatch_count += 1

        # Scroll to first match. see() also expands the roll group in View 1.
        if first_rec_iid is not None:
            self.recorder_tree.see(first_rec_iid)
        if first_trans_idx is not None:
            scroll_tree_to_item(self.transmitter_tree, first_trans_idx)

        count = len(self.matches)
        self.preview_frame_ref.config(text=f"Proposed Filename Changes (Matches Found: {count})")
        self.rename_btn.config(state="normal" if self.matches else "disabled")

        # Build summary message
        summary = f"Found {count} match(es) for: {track_display}"
        if mismatch_count:
            summary += (
                f"\n\n⚠  {mismatch_count} match(es) have a FRAME RATE MISMATCH "
                f"between Recorder and Transmitter.\n\n"
                f"Timecodes were still compared after converting both to seconds, "
                f"but the match may be unreliable. Review highlighted rows (orange in "
                f"Transmitter list, yellow in Preview) before committing the rename."
            )
            messagebox.showwarning("Match Complete — FPS Warning", summary)
        else:
            messagebox.showinfo("Done", summary)

    # ------------------------------------------------------------------
    # Rename / copy
    # ------------------------------------------------------------------

    def _execute_rename(self) -> None:
        if not self.transmitter_source_dir or not os.path.exists(self.transmitter_source_dir):
            messagebox.showerror("Error", "Source folder not found. Please reload Transmitter CSV.")
            return

        track_col = self.track_mapping.get(self.track_combo.get(), "")
        names_seen: list[str] = []
        for match in self.matches:
            name = str(self.recorder_df.loc[match.recorder_idx].get(track_col, "")).strip()
            if name and name not in names_seen:
                names_seen.append(name)

        # Rolls the matched takes came from. Folder-scan mode tags each recorder
        # row with its roll; single-CSV mode has no such column, so fall back to
        # the displayed sound roll.
        fallback_roll = self.sound_roll_var.get()
        rolls_seen: list[str] = []
        for match in self.matches:
            roll = str(
                self.recorder_df.loc[match.recorder_idx].get(SOUND_ROLL_COL, fallback_roll)
            ).strip()
            if roll and roll not in rolls_seen:
                rolls_seen.append(roll)
        if not rolls_seen and fallback_roll:
            rolls_seen = [fallback_roll]

        # Lists all rolls when short enough; compacts to a range + count when a
        # transmitter spans many rolls (otherwise the name overflows the 255-char
        # filesystem limit and os.makedirs fails).
        folder_name = build_output_folder_name(rolls_seen, names_seen)

        dest_parent = filedialog.askdirectory(
            title=f"DESTINATION: Create Folder [{folder_name}] In:",
            initialdir=self.downloads_dir,
        )
        if not dest_parent:
            return

        target_dir = os.path.join(dest_parent, folder_name)

        # --- Diagnostic: check for filename mismatches before copying ---
        actual_files = {f.lower(): f for f in os.listdir(self.transmitter_source_dir)}
        looking_for = [m.original_filename for m in self.matches]
        not_on_disk = [fn for fn in looking_for if fn.lower() not in actual_files]

        if not_on_disk:
            sample = "\n".join(not_on_disk[:10])
            disk_sample = "\n".join(list(actual_files.values())[:10])
            messagebox.showwarning(
                "Filename Mismatch Detected",
                f"{len(not_on_disk)} of {len(looking_for)} expected file(s) were NOT found on disk.\n\n"
                f"CSV expects:\n{sample}\n\n"
                f"Files actually on disk (first 10):\n{disk_sample}\n\n"
                f"Check for extension differences (e.g. .WAV vs .wav) or "
                f"extra characters in the FileName column of the Transmitter CSV."
            )

        # --- Progress dialog shown while files are copied ---
        progress = self._build_progress_dialog(len(self.matches))

        def on_progress(done: int, total: int, filename: str) -> None:
            progress["bar"]["value"] = done
            progress["count_var"].set(f"Copying {done} of {total}…")
            progress["file_var"].set(filename)
            progress["win"].update_idletasks()
            progress["win"].update()

        # Case-insensitive copy — match disk filename regardless of case
        try:
            copied, errors = copy_and_rename_files(
                self.matches, self.transmitter_source_dir, target_dir,
                actual_files_map=actual_files,
                progress_callback=on_progress,
            )
        finally:
            progress["win"].destroy()

        # Surface any copy errors immediately so the user knows what failed
        if errors:
            error_summary = "\n".join(errors[:20])  # cap at 20 lines
            if len(errors) > 20:
                error_summary += f"\n...and {len(errors) - 20} more."
            messagebox.showerror(
                "Copy Errors",
                f"{len(errors)} file(s) could not be copied:\n\n{error_summary}\n\n"
                f"Tip: Make sure the audio files are in the same folder as the Transmitter CSV:\n"
                f"{self.transmitter_source_dir}"
            )

        if copied and FPDF_AVAILABLE:
            generate_pdf_report(target_dir, folder_name, copied, self.recorder_df, self.transmitter_df)
        elif not FPDF_AVAILABLE:
            messagebox.showwarning("Missing Library", "fpdf2 not installed — PDF report skipped.")

        if copied:
            # --- Larger completion dialog ---
            dlg = tk.Toplevel(self.root)
            dlg.withdraw()  # hide until positioned to prevent flash in corner
            dlg.title("Commit Complete")
            dlg.resizable(False, False)
            pad = dict(padx=20, pady=10)
            tk.Label(dlg, text="✅  Files Saved Successfully",
                     font=("Arial", 14, "bold"), fg="#2E7D32").pack(**pad)
            tk.Label(dlg, text=f"{len(copied)} of {len(self.matches)} file(s) copied and renamed.",
                     font=("Arial", 11)).pack(padx=20)
            tk.Label(dlg, text="Destination folder:", font=("Arial", 10, "bold")).pack(padx=20, pady=(12,0))
            path_var = tk.StringVar(value=target_dir)
            path_entry = tk.Entry(dlg, textvariable=path_var, font=("Arial", 10),
                                  state="readonly", width=70, relief="sunken")
            path_entry.pack(padx=20, pady=(2,10))
            tk.Button(dlg, text="OK", command=dlg.destroy,
                      bg="#4CAF50", fg="white", font=("Arial", 11), width=12).pack(pady=(0,16))
            # Calculate true size while hidden using reqwidth/reqheight
            # (winfo_width returns 1 for withdrawn windows even after update_idletasks)
            self.root.update_idletasks()
            dlg.update_idletasks()
            root_x = self.root.winfo_rootx()
            root_y = self.root.winfo_rooty()
            root_w = self.root.winfo_width()
            root_h = self.root.winfo_height()
            dlg_w  = dlg.winfo_reqwidth()
            dlg_h  = dlg.winfo_reqheight()
            mx = root_x + (root_w - dlg_w) // 2
            my = root_y + (root_h - dlg_h) // 2
            dlg.geometry(f"{dlg_w}x{dlg_h}+{mx}+{my}")
            dlg.deiconify()  # reveal already-positioned window
            dlg.grab_set()   # grab after deiconify so it's visible when modal
            self.root.wait_window(dlg)
        else:
            messagebox.showerror("Nothing Copied",
                f"No files were copied. The audio files need to be in the same folder as the Transmitter CSV:\n\n"
                f"{self.transmitter_source_dir}\n\n"
                f"If your audio files are elsewhere, reload the Transmitter CSV from that folder.")

        if copied:
            self.rename_btn.config(state="disabled")

            # Reset transmitter tree — clear all match highlights and tags
            for iid in self.transmitter_tree.get_children():
                self.transmitter_tree.item(iid, tags=())

            # Reset preview pane
            self.preview_tree.delete(*self.preview_tree.get_children())
            self.preview_frame_ref.config(text="Proposed Filename Changes")

            # Hard reset recorder checkboxes — wipe state then repopulate all checked
            self.recorder_tree.reset()
            self._refresh_recorder_list()
            self.recorder_tree.set_all(True)

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    def _build_progress_dialog(self, total: int) -> dict:
        """Create a modal progress window centred on the main window.

        Returns a dict with the window plus the widgets/vars the copy
        callback updates: {"win", "bar", "count_var", "file_var"}.
        """
        win = tk.Toplevel(self.root)
        win.withdraw()  # hide until positioned to prevent flash in corner
        win.title("Copying Files")
        win.resizable(False, False)

        tk.Label(win, text="Copying matched files…",
                 font=("Arial", 13, "bold")).pack(padx=30, pady=(16, 8))

        count_var = tk.StringVar(value=f"Copying 0 of {total}…")
        tk.Label(win, textvariable=count_var, font=("Arial", 10)).pack(padx=30)

        bar = ttk.Progressbar(win, orient="horizontal", length=420,
                              mode="determinate", maximum=max(total, 1))
        bar.pack(padx=30, pady=(8, 6))

        file_var = tk.StringVar(value="")
        tk.Label(win, textvariable=file_var, font=("Arial", 9), fg="#555555",
                 width=58, anchor="center").pack(padx=30, pady=(0, 16))

        # Centre over the main window
        self.root.update_idletasks()
        win.update_idletasks()
        root_x, root_y = self.root.winfo_rootx(), self.root.winfo_rooty()
        root_w, root_h = self.root.winfo_width(), self.root.winfo_height()
        win_w, win_h = win.winfo_reqwidth(), win.winfo_reqheight()
        mx = root_x + (root_w - win_w) // 2
        my = root_y + (root_h - win_h) // 2
        win.geometry(f"{win_w}x{win_h}+{mx}+{my}")

        win.deiconify()
        win.grab_set()  # modal — block interaction with main window during copy
        win.update_idletasks()

        return {"win": win, "bar": bar, "count_var": count_var, "file_var": file_var}

    def _update_match_button_state(self) -> None:
        ready = (
            self.recorder_df is not None
            and self.transmitter_df is not None
            and self.track_combo.get() not in ("", "Select Track")
        )
        self.match_btn.config(state="normal" if ready else "disabled")

    @staticmethod
    def _populate_tree(tree: ttk.Treeview, df: pd.DataFrame, cols: list[str]) -> None:
        tree.delete(*tree.get_children())
        for idx, row in df.iterrows():
            tree.insert("", "end", values=[row.get(c, "") for c in cols], iid=str(idx))


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    root = tk.Tk()
    AudioRenamerApp(root)
    root.mainloop()
