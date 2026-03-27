"""
Agenda Timer (Browser-Based) — Flask + HTML/JS

What this does
- Runs a local web app (browser-based) to track an agenda from a spreadsheet (CSV/XLSX).
- Shows:
  1) A "current agenda item" banner
  2) A visual progression bar (overall event progress)
  3) A moving horizontal time scale (timeline) with a live "now" marker
  4) A per-item countdown timer + elapsed timer
- You can:
  - Upload a spreadsheet
  - Start now
  - Pause/Resume
  - Jump to any agenda item
  - Scrub the timeline to jump around (testing)

Spreadsheet expectations (any ONE of these patterns works)
A) Start time + duration:
   - Columns like: Start, Duration, Title (recommended)
   - Start supports "12:05" or "12:05 PM" (local time)
   - Duration supports minutes as number (e.g., 40) or "40" or "00:40:00"

B) Start time + end time:
   - Columns like: Start, End, Title

C) Duration only (no start times):
   - Columns like: Duration, Title
   - App will schedule items back-to-back from the chosen event start

Column name matching is case-insensitive and flexible:
- Title can be: title, agenda, item, segment, session
- Start can be: start, start_time, begin
- End can be: end, end_time, finish
- Duration can be: duration, minutes, mins, length

Install + run
1) pip install flask python-dateutil openpyxl
2) python main.py
3) Open http://127.0.0.1:5000

Notes
- This is designed to be a solid baseline you can extend once you provide the spreadsheet.
- If your sheet has different column names, it will likely still auto-detect.
"""

from __future__ import annotations

import io
import json
import math
import os
import copy
import re
import signal
import subprocess
import time
import threading
import webbrowser
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Optional, List, Dict, Tuple

try:
  import pandas as pd  # type: ignore
except Exception:  # pragma: no cover
  pd = None  # type: ignore

try:
  from openpyxl import load_workbook  # type: ignore
except Exception:  # pragma: no cover
  load_workbook = None  # type: ignore

from dateutil import parser as date_parser
from flask import Flask, request, jsonify, render_template_string, send_from_directory


app = Flask(__name__)


def _run_self_tests() -> dict:
  """Run a quick, side-effect-free sanity test suite.

  - Validates agenda parsing from the bundled sample_agenda.csv (if present)
  - Validates core API flows using Flask's test client
  - Restores STATE afterwards to avoid disrupting a live session
  """

  snapshot = copy.deepcopy(STATE)
  checks: list[dict] = []

  def add_check(name: str, ok: bool, detail: str = "") -> None:
    checks.append({"name": name, "ok": bool(ok), "detail": detail})

  try:
    # Dependency sanity
    try:
      import flask as _flask  # noqa: F401
      from dateutil import parser as _dp  # noqa: F401
      add_check("deps", True, "flask + python-dateutil import ok")
    except Exception as e:
      add_check("deps", False, f"dependency import failed: {e}")

    # File parse sanity (optional)
    agenda_path = os.path.join(os.path.dirname(__file__), "sample_agenda.csv")
    if os.path.exists(agenda_path):
      try:
        columns, rows = _read_csv_bytes(open(agenda_path, "rb").read())
        items = _load_agenda_from_rows(columns, rows)
        add_check("parse_sample_agenda.csv", len(items) > 0, f"items={len(items)}")
      except Exception as e:
        add_check("parse_sample_agenda.csv", False, f"parse failed: {e}")
    else:
      add_check("parse_sample_agenda.csv", True, "skipped (file not present)")

    # API flow sanity
    try:
      with app.test_client() as c:
        r = c.get("/api/state")
        add_check("api_state", r.status_code == 200, f"status={r.status_code}")

        r = c.post("/api/reset")
        add_check("api_reset", r.status_code == 200, f"status={r.status_code}")

        r = c.post("/api/load_sample")
        ok = (r.status_code == 200) and (r.get_json(silent=True) or {}).get("items")
        add_check("api_load_sample", bool(ok), f"status={r.status_code} body={r.get_json(silent=True)}")

        r = c.post("/api/start_now")
        add_check("api_start_now", r.status_code == 200, f"status={r.status_code}")

        r = c.post("/api/toggle_pause")
        add_check("api_pause", r.status_code == 200 and (r.get_json(silent=True) or {}).get("paused") is True, f"body={r.get_json(silent=True)}")

        r = c.post("/api/toggle_pause")
        add_check("api_resume", r.status_code == 200 and (r.get_json(silent=True) or {}).get("paused") is False, f"body={r.get_json(silent=True)}")

        r = c.post("/api/jump_to_time", json={"offset_sec": 60})
        add_check("api_jump_to_time", r.status_code == 200, f"status={r.status_code}")

    except Exception as e:
      add_check("api_flow", False, f"test client failed: {e}")

  finally:
    # Restore state to avoid altering current run.
    STATE.clear()
    STATE.update(snapshot)

  ok_all = all(c["ok"] for c in checks)
  return {"ok": ok_all, "checks": checks}

# -----------------------------
# Data model
# -----------------------------
@dataclass
class AgendaItem:
  idx: int
  title: str
  start_offset_sec: int  # offset from event start
  duration_sec: int
  color: Optional[str] = None
  link: Optional[str] = None

  @property
  def end_offset_sec(self) -> int:
    return self.start_offset_sec + self.duration_sec


# In-memory "session" state (single-user local tool)
STATE: Dict[str, object] = {
    "agenda": [],                 # List[AgendaItem] serialized to dict
    "event_start_epoch_ms": None, # int
    "paused": False,
    "pause_epoch_ms": None,       # int
    "paused_accum_ms": 0,         # int
    "filename": None,
  "agenda_clock_base_sec": None, # int seconds since midnight (if Start column used)
}


_PERSIST_PATH = os.path.join(os.path.dirname(__file__), ".last_agenda.json")


def _persist_set_last_loaded(agenda: List[dict], filename: Optional[str]) -> None:
  """Persist the last loaded agenda+filename to disk (best-effort)."""
  try:
    base_sec = STATE.get("agenda_clock_base_sec")
    if not isinstance(base_sec, int):
      base_sec = None
    payload = {
      "version": 1,
      "saved_at_epoch_ms": _now_epoch_ms(),
      "filename": filename,
      "agenda": agenda,
      "agenda_clock_base_sec": base_sec,
    }
    with open(_PERSIST_PATH, "w", encoding="utf-8") as f:
      json.dump(payload, f)
  except Exception:
    # Best-effort only; persistence failure should never break the app.
    return


def _persist_clear_last_loaded() -> None:
  try:
    if os.path.exists(_PERSIST_PATH):
      os.remove(_PERSIST_PATH)
  except Exception:
    return


def _persist_restore_last_loaded() -> None:
  """Restore last loaded agenda+filename from disk (best-effort)."""
  try:
    if not os.path.exists(_PERSIST_PATH):
      return
    with open(_PERSIST_PATH, "r", encoding="utf-8") as f:
      payload = json.load(f)
    agenda = payload.get("agenda")
    filename = payload.get("filename")
    base_sec = payload.get("agenda_clock_base_sec")
    if isinstance(agenda, list) and agenda:
      STATE["agenda"] = agenda
      STATE["filename"] = filename
      STATE["agenda_clock_base_sec"] = base_sec if isinstance(base_sec, int) else None
      # Don't restore a running clock; just restore what's loaded.
      STATE["event_start_epoch_ms"] = None
      STATE["paused"] = False
      STATE["pause_epoch_ms"] = None
      STATE["paused_accum_ms"] = 0
  except Exception:
    return


# Restore persisted last-loaded agenda (if any)
_persist_restore_last_loaded()


# -----------------------------
# Helpers
# -----------------------------
def _now_epoch_ms() -> int:
    return int(datetime.now().timestamp() * 1000)


def _safe_str(x) -> str:
    if x is None:
        return ""
    if isinstance(x, float) and math.isnan(x):
        return ""
    if pd is not None:
        try:
            if pd.isna(x):
                return ""
        except Exception:
            pass
    return str(x).strip()


def _normalize_colname(s: str) -> str:
    return "".join(ch.lower() for ch in s if ch.isalnum() or ch in ("_",))


def _find_column(columns: List[str], candidates: List[str]) -> Optional[str]:
    cols_map = {_normalize_colname(c): c for c in columns}
    for cand in candidates:
        key = _normalize_colname(cand)
        if key in cols_map:
            return cols_map[key]
    # fuzzy contains
    for norm, original in cols_map.items():
        for cand in candidates:
            if _normalize_colname(cand) in norm:
                return original
    return None


def _drop_fully_empty_rows(rows: List[Dict[str, object]], columns: List[str]) -> List[Dict[str, object]]:
    cleaned: List[Dict[str, object]] = []
    for row in rows:
        if any(_safe_str(row.get(c)) for c in columns):
            cleaned.append(row)
    return cleaned


def _read_csv_bytes(raw: bytes) -> Tuple[List[str], List[Dict[str, object]]]:
    import csv

    text = raw.decode("utf-8-sig", errors="replace")
    reader = csv.DictReader(io.StringIO(text))
    columns = [c for c in (reader.fieldnames or []) if c is not None]
    rows: List[Dict[str, object]] = []
    for r in reader:
        # DictReader returns OrderedDict[str, str|None]
        rows.append({k: v for k, v in r.items()})
    return columns, rows


def _read_xlsx_bytes(raw: bytes) -> Tuple[List[str], List[Dict[str, object]]]:
    if load_workbook is None:
        raise RuntimeError("openpyxl is required to read XLSX files. Install openpyxl or upload a CSV.")

    wb = load_workbook(filename=io.BytesIO(raw), read_only=True, data_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)
    header = next(rows_iter, None)
    if not header:
        return [], []

    columns: List[str] = []
    for i, cell in enumerate(header, start=1):
        name = _safe_str(cell)
        columns.append(name or f"Column{i}")

    rows: List[Dict[str, object]] = []
    for values in rows_iter:
        row = {columns[i]: values[i] if i < len(values) else None for i in range(len(columns))}
        rows.append(row)

    return columns, rows


def _parse_time_of_day(value: str) -> Optional[datetime]:
    """
    Parse a time-of-day (like '12:05' or '12:05 PM') into a datetime (today).
    Returns None if parsing fails.
    """
    value = value.strip()
    if not value:
        return None
    try:
        dt = date_parser.parse(value, fuzzy=True, default=datetime.now().replace(hour=0, minute=0, second=0, microsecond=0))
        return dt
    except Exception:
        return None


def _compute_agenda_clock_base_sec(columns: List[str], rows: List[Dict[str, object]]) -> Optional[int]:
    """If the table includes a populated Start column, return the baseline clock time (seconds since midnight)."""
    start_col = _find_column(columns, ["start", "start_time", "begin", "time"])
    if not start_col:
        return None

    starts: List[datetime] = []
    for row in rows:
        st = _parse_time_of_day(_safe_str(row.get(start_col)))
        if st is not None:
            starts.append(st)

    if not starts:
        return None

    baseline = min(starts)
    return int(baseline.hour * 3600 + baseline.minute * 60 + baseline.second)


def _parse_duration_to_seconds(value) -> Optional[int]:
    """
    Accepts:
    - numeric minutes (40, 5)
    - strings like '40', '40 min'
    - HH:MM or HH:MM:SS
    """
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None

    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # assume minutes
        minutes = float(value)
        return max(0, int(round(minutes * 60)))

    s = str(value).strip()
    if not s:
        return None

    # Try HH:MM(:SS)
    if ":" in s:
        parts = s.split(":")
        try:
            parts = [int(p) for p in parts]
            if len(parts) == 2:
                hh, mm = parts
                return hh * 3600 + mm * 60
            if len(parts) == 3:
                hh, mm, ss = parts
                return hh * 3600 + mm * 60 + ss
        except Exception:
            pass

    # Extract first number as minutes
    try:
        num = float("".join(ch for ch in s if (ch.isdigit() or ch == ".")))
        return max(0, int(round(num * 60)))
    except Exception:
        return None


def _load_agenda_from_rows(columns: List[str], rows: List[Dict[str, object]]) -> List[AgendaItem]:
    """Builds an agenda from tabular data using one of: Start+Duration, Start+End, or Duration-only."""

    title_col = _find_column(columns, ["title", "agenda", "item", "segment", "session", "name", "topic"])
    start_col = _find_column(columns, ["start", "start_time", "begin", "time"])
    end_col = _find_column(columns, ["end", "end_time", "finish"])
    dur_col = _find_column(columns, ["duration", "minutes", "mins", "length"])
    color_col = _find_column(columns, ["color", "colors", "colour", "colours", "bg", "background"])
    link_col = _find_column(columns, ["link", "links", "url", "href"])

    if title_col is None:
        title_col = columns[0] if columns else "Title"

    items: List[AgendaItem] = []

    start_times: List[Optional[datetime]] = []
    for row in rows:
        st = _parse_time_of_day(_safe_str(row.get(start_col))) if start_col else None
        start_times.append(st)

    any_start = any(st is not None for st in start_times)

    if any_start:
        baseline = min(st for st in start_times if st is not None)
        for i, row_dict in enumerate(rows, start=0):
            title = _safe_str(row_dict.get(title_col)) or f"Item {i+1}"
            color = _safe_str(row_dict.get(color_col)) if color_col else ""
            color = color or None
            link = _safe_str(row_dict.get(link_col)) if link_col else ""
            link = link or None

            st = _parse_time_of_day(_safe_str(row_dict.get(start_col))) if start_col else None
            if st is None:
                start_offset = items[-1].end_offset_sec if items else 0
            else:
                start_offset = max(0, int((st - baseline).total_seconds()))

            duration_sec: Optional[int] = None
            if dur_col:
                duration_sec = _parse_duration_to_seconds(row_dict.get(dur_col))

            if duration_sec is None and end_col:
                et = _parse_time_of_day(_safe_str(row_dict.get(end_col)))
                if et and st:
                    duration_sec = max(0, int((et - st).total_seconds()))

            if duration_sec is None:
                duration_sec = 5 * 60

            items.append(AgendaItem(idx=i, title=title, start_offset_sec=start_offset, duration_sec=duration_sec, color=color, link=link))

        items.sort(key=lambda x: (x.start_offset_sec, x.idx))
        for new_i, it in enumerate(items):
            it.idx = new_i

    else:
        cursor = 0
        for i, row_dict in enumerate(rows, start=0):
            title = _safe_str(row_dict.get(title_col)) or f"Item {i+1}"
            color = _safe_str(row_dict.get(color_col)) if color_col else ""
            color = color or None
            link = _safe_str(row_dict.get(link_col)) if link_col else ""
            link = link or None
            duration_sec = _parse_duration_to_seconds(row_dict.get(dur_col)) if dur_col else None
            if duration_sec is None:
                duration_sec = 5 * 60
            items.append(AgendaItem(idx=i, title=title, start_offset_sec=cursor, duration_sec=duration_sec, color=color, link=link))
            cursor += duration_sec

    items.sort(key=lambda x: x.start_offset_sec)
    last_end = 0
    for it in items:
        if it.start_offset_sec < last_end:
            it.start_offset_sec = last_end
        last_end = max(last_end, it.end_offset_sec)

    return items


def _load_agenda_from_dataframe(df) -> List[AgendaItem]:
    """Compatibility wrapper when pandas is available."""
    if pd is None:
        raise RuntimeError("pandas is not installed; use _load_agenda_from_rows instead")
    columns = [str(c) for c in list(df.columns)]
    rows = df.to_dict(orient="records")
    return _load_agenda_from_rows(columns, rows)


def _serialize_agenda(items: List[AgendaItem]) -> List[dict]:
    return [
        {
            "idx": it.idx,
            "title": it.title,
            "start_offset_sec": it.start_offset_sec,
            "duration_sec": it.duration_sec,
            "end_offset_sec": it.end_offset_sec,
            "color": it.color,
      "link": it.link,
        }
        for it in items
    ]


def _anonymize_webinar_names(items: List[AgendaItem]) -> List[AgendaItem]:
    """Best-effort anonymization for the bundled webinar sample agenda.

    Keeps timings/durations/colors identical, but replaces specific person names
    in titles with neutral placeholders like "Speaker 1".
    """

    # Matches: "Speaker 1: Matt Tolbert — Talk"
    speaker_talk_re = re.compile(r"^Speaker\s*(\d+)\s*:\s*(.+?)\s*[–—-]\s*Talk\s*$", re.IGNORECASE)
    # Matches: "Host Introduces Matt Tolbert"
    host_intro_re = re.compile(r"^Host\s+Introduces\s+(.+?)\s*$", re.IGNORECASE)

    name_to_speaker: Dict[str, str] = {}
    used_nums: set[int] = set()

    # First pass: learn the mapping from explicit speaker lines.
    for it in items:
        m = speaker_talk_re.match(it.title.strip())
        if not m:
            continue
        num = int(m.group(1))
        name = m.group(2).strip()
        if name:
            name_to_speaker[name] = f"Speaker {num}"
            used_nums.add(num)

    def next_free_num(start: int = 1) -> int:
        n = start
        while n in used_nums:
            n += 1
        used_nums.add(n)
        return n

    # Second pass: rewrite titles.
    out: List[AgendaItem] = []
    for it in items:
        title = it.title

        m = speaker_talk_re.match(title.strip())
        if m:
            num = int(m.group(1))
            # Normalize: "Speaker N — Talk" (no name)
            title = f"Speaker {num} — Talk"
        else:
            m2 = host_intro_re.match(title.strip())
            if m2:
                name = m2.group(1).strip()
                if name:
                    speaker = name_to_speaker.get(name)
                    if speaker is None:
                        speaker = f"Speaker {next_free_num()}"
                        name_to_speaker[name] = speaker
                    title = f"Host Introduces {speaker}"
            else:
                # Replace any remaining occurrences of known names.
                for name, speaker in name_to_speaker.items():
                    if name and name in title:
                        title = title.replace(name, speaker)

        out.append(
            AgendaItem(
                idx=it.idx,
                title=title,
                start_offset_sec=it.start_offset_sec,
                duration_sec=it.duration_sec,
                color=it.color,
            )
        )

    return out


def _compute_effective_elapsed_ms() -> Optional[int]:
    """
    Returns elapsed milliseconds since event start, excluding paused time.
    """
    start = STATE.get("event_start_epoch_ms")
    if start is None:
        return None

    paused = bool(STATE.get("paused"))
    paused_accum = int(STATE.get("paused_accum_ms") or 0)

    if paused:
        pause_epoch = STATE.get("pause_epoch_ms")
        if pause_epoch is None:
            pause_epoch = _now_epoch_ms()
        return int(pause_epoch) - int(start) - paused_accum

    return _now_epoch_ms() - int(start) - paused_accum


def _port_is_in_use(port: int) -> bool:
    import socket

    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.2)
        return s.connect_ex(("127.0.0.1", int(port))) == 0


def _try_free_local_port(port: int) -> bool:
    """Best-effort: free a local dev port by terminating likely prior instances of this app.

    Safety constraints:
    - Only targets processes owned by the current user (via `lsof`).
    - Only kills processes whose command line looks like a Python/Werkzeug server for this file.
    - If something else is using the port, we do NOT kill it.
    """
    if not _port_is_in_use(port):
        return True

    # `lsof` is available on macOS; use it to find listening PIDs.
    try:
        res = subprocess.run(
            ["lsof", "-nP", f"-iTCP:{int(port)}", "-sTCP:LISTEN", "-t"],
            capture_output=True,
            text=True,
            check=False,
        )
    except Exception:
        return False

    pids: list[int] = []
    for line in (res.stdout or "").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            pids.append(int(line))
        except Exception:
            continue

    if not pids:
        return False

    this_file = os.path.abspath(__file__)
    kill_candidates: list[int] = []
    for pid in pids:
        try:
            cmd = subprocess.check_output(["ps", "-p", str(pid), "-o", "command="], text=True).strip()
        except Exception:
            continue

        cmd_l = cmd.lower()
        is_pythonish = ("python" in cmd_l) or ("werkzeug" in cmd_l)
        mentions_this = (this_file in cmd) or (os.path.basename(this_file) in cmd)
        if is_pythonish and mentions_this:
            kill_candidates.append(pid)

    if not kill_candidates:
        return False

    # Try graceful shutdown first.
    for pid in kill_candidates:
        try:
            os.kill(pid, signal.SIGTERM)
        except Exception:
            pass

    deadline = time.time() + 1.5
    while time.time() < deadline:
        if not _port_is_in_use(port):
            return True
        time.sleep(0.1)

    # Escalate.
    for pid in kill_candidates:
        try:
            os.kill(pid, signal.SIGKILL)
        except Exception:
            pass

    deadline = time.time() + 1.5
    while time.time() < deadline:
        if not _port_is_in_use(port):
            return True
        time.sleep(0.1)

    return not _port_is_in_use(port)


# -----------------------------
# Routes
# -----------------------------
INDEX_HTML = r"""
<!doctype html>
<html>
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width, initial-scale=1"/>
  <title>Agenda Timer</title>
  <style>
    :root {
      --bg: #0b0f14;
      --panel: #121826;
      --text: #e8eef7;
      --muted: #9db0c8;
      --accent: #4aa3ff;
      --good: #48d597;
      --warn: #ffcc66;
      --bad: #ff5c5c;
      --stroke: rgba(255,255,255,0.10);
    }
    body { margin: 0; font-family: system-ui, -apple-system, Segoe UI, Roboto, Arial; background: var(--bg); color: var(--text); }
    .wrap { max-width: 1200px; margin: 0 auto; padding: 18px; }
    .row { display: flex; gap: 14px; flex-wrap: wrap; }
    .card { background: var(--panel); border: 1px solid var(--stroke); border-radius: 14px; padding: 14px; box-shadow: 0 10px 24px rgba(0,0,0,0.35); }
    .card h2, .card h3 { margin: 0 0 8px 0; font-weight: 650; letter-spacing: 0.2px; }
    .muted { color: var(--muted); font-size: 13px; line-height: 1.3; }
    .btn { background: rgba(74,163,255,0.14); border: 1px solid rgba(74,163,255,0.35); color: var(--text); padding: 10px 12px; border-radius: 12px; cursor: pointer; font-weight: 600; }
    .btn:hover { border-color: rgba(74,163,255,0.65); }
    .btn.secondary { background: rgba(255,255,255,0.06); border-color: rgba(255,255,255,0.14); }
    .btn.danger { background: rgba(255,92,92,0.14); border-color: rgba(255,92,92,0.35); }
    input[type="time"], input[type="text"] { background: rgba(255,255,255,0.06); border: 1px solid var(--stroke); color: var(--text); padding: 9px 10px; border-radius: 12px; }
    input[type="file"] { color: var(--muted); }
    .pill { display: inline-flex; align-items: center; gap: 8px; padding: 8px 10px; border-radius: 999px; border: 1px solid var(--stroke); background: rgba(255,255,255,0.04); }
    .grid2 { display: grid; grid-template-columns: 1.2fr 0.8fr; gap: 14px; width: 100%; }
    @media (max-width: 980px) { .grid2 { grid-template-columns: 1fr; } }
    .gridTimelines { display: grid; grid-template-columns: 3fr 2fr; gap: 14px; width: 100%; }
    .gridTimelines > div { min-width: 0; }
    @media (max-width: 980px) { .gridTimelines { grid-template-columns: 1fr; } }
    .progressOuter { width: 100%; height: 14px; background: rgba(255,255,255,0.06); border: 1px solid var(--stroke); border-radius: 999px; overflow: hidden; }
    .progressInner { height: 100%; width: 0%; background: linear-gradient(90deg, rgba(74,163,255,0.95), rgba(72,213,151,0.95)); }
    .big { font-size: 28px; font-weight: 750; letter-spacing: 0.3px; }
    .mono { font-variant-numeric: tabular-nums; font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace; }
    .agendaList { max-height: min(560px, 62vh); overflow: auto; border-radius: 12px; border: 1px solid var(--stroke); }
    .agendaHeader, .agendaRow { display: grid; grid-template-columns: 92px 90px 1fr 90px 140px 120px; gap: 10px; padding: 10px 12px; border-bottom: 1px solid rgba(255,255,255,0.06); align-items: center; }
    .agendaHeader { padding-top: 11px; padding-bottom: 9px; }
    .agendaHeader .h { color: var(--muted); font-size: 12px; font-weight: 700; letter-spacing: 0.2px; }
    .agendaCellEllip { white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .agendaTitleRow { display: grid; grid-template-columns: 1fr auto 1fr; align-items: center; gap: 10px; }
    .agendaTitleRow h3 { margin: 0; justify-self: start; }
    .agendaTitleExtra { justify-self: center; font-weight: 650; letter-spacing: 0.2px; font-size: calc(1em + 2px); }
    .agendaRow:last-child { border-bottom: none; }
    .agendaRow.active { box-shadow: inset 0 0 0 2px rgba(74,163,255,0.55); }
    .agendaRow.agendaPulse { animation: agendaPulseWarm 2.85s ease-in-out 5; }
    @keyframes agendaPulseWarm {
      0%, 100% {
        box-shadow: inset 0 0 0 rgba(0,0,0,0);
        filter: brightness(1.0);
      }
      50% {
        box-shadow:
          inset 0 0 0 2px rgba(255,204,102,0.95),
          0 0 18px rgba(255,204,102,0.55),
          0 0 40px rgba(255,204,102,0.20);
        filter: brightness(1.22);
      }
    }
    .agendaRow .title { font-weight: 650; }
    .agendaRow button { justify-self: end; }
    .timeline { position: relative; height: 77px; border-radius: 14px; border: 1px solid var(--stroke); background: rgba(255,255,255,0.04); overflow: hidden; }
    .timeline.master { height: 77px; }
    .timeline.detail { height: 77px; }
    .timelineInner { position: absolute; inset: 0; }
    .segment { position: absolute; top: 28px; height: 22px; border-radius: 10px; border: 1px solid rgba(255,255,255,0.10); background: rgba(74,163,255,0.18); overflow: hidden; }
    .segment.active { background: rgba(72,213,151,0.22); border-color: rgba(72,213,151,0.35); }
    .segmentLabel { position: absolute; top: 6px; font-size: 11px; color: var(--muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .nowLine { position: absolute; top: 0; bottom: 0; width: 2px; background: rgba(255,255,255,0.72); }
    .nowTag { position: absolute; top: 50%; transform: translate(-50%, -50%); background: rgba(255,255,255,0.10); border: 1px solid rgba(255,255,255,0.18); padding: 4px 8px; border-radius: 999px; font-size: 12px; color: var(--text); }
    .detailNowTag { top: 50%; transform: translate(-50%, -50%); }
    .scrubLine { position: absolute; top: 0; bottom: 0; width: 2px; background: rgba(255,255,255,0.38); }
    .scrubTag { position: absolute; top: 42px; transform: translateX(-50%); background: rgba(255,255,255,0.08); border: 1px solid rgba(255,255,255,0.14); padding: 3px 7px; border-radius: 999px; font-size: 12px; color: var(--text); }
    .topbar { display: grid; grid-template-columns: 1fr auto 1fr; align-items:center; gap: 12px; }
    @media (max-width: 980px) { .topbar { grid-template-columns: 1fr; } }
    .topLeft { justify-self: start; }
    .topCenter { justify-self: center; text-align: center; display: none; }
    .topRight { justify-self: end; }
    @media (max-width: 980px) { .topLeft, .topCenter, .topRight { justify-self: stretch; } .topRight { justify-self: start; } }
    .currentTitle { font-size: 18px; font-weight: 750; letter-spacing: 0.2px; }
    .topPills { justify-content: center; }
    @media (max-width: 980px) { .topPills { justify-content: flex-start; } }
    .masterSel { position: absolute; top: 0; bottom: 0; background: rgba(74,163,255,0.10); border: 1px solid rgba(74,163,255,0.25); border-radius: 10px; }
    .masterSel { cursor: grab; }
    .masterSel:active { cursor: grabbing; }
    .masterSelLabel { position: absolute; left: 50%; bottom: 6px; transform: translateX(-50%); font-size: 11px; color: var(--muted); white-space: nowrap; pointer-events: none; }
    .masterHandle { position: absolute; top: 8px; bottom: 8px; width: 10px; border-radius: 10px; background: rgba(255,255,255,0.16); border: 1px solid rgba(255,255,255,0.22); }
    .masterHandle.start { left: -5px; cursor: ew-resize; }
    .masterHandle.end { right: -5px; cursor: ew-resize; }
    .tickLine { position: absolute; top: 10px; bottom: 10px; width: 1px; background: rgba(255,255,255,0.14); }
    .tickLabel { position: absolute; top: 8px; transform: translateX(-50%); font-size: 11px; color: var(--muted); white-space: nowrap; }
    .detailFill { position: absolute; top: 34px; height: 28px; border-radius: 12px; background: rgba(72,213,151,0.16); border: 1px solid rgba(72,213,151,0.28); }
    .detailWarnings { display: flex; gap: 8px; justify-content: flex-end; min-height: 34px; }
    .warnIcon { display: inline-flex; align-items: center; justify-content: center; padding: 8px 10px; border-radius: 999px; border: 1px solid var(--stroke); background: rgba(255,255,255,0.04); color: var(--text); font-size: 13px; font-weight: 750; min-width: 44px; user-select: none; }
    .warnIcon.idle { border-color: rgba(74,163,255,0.55); background: rgba(74,163,255,0.14); color: var(--accent); }
    .warnIcon.good { border-color: var(--good); color: var(--text); }
    .warnIcon.warn5 { border-color: var(--warn); color: var(--warn); animation: warnPulseWarm 2.8s ease-in-out infinite; }
    .warnIcon.warn1 { border-color: var(--bad); color: var(--bad); animation: warnPulseRed 0.65s ease-in-out infinite; }

    @keyframes warnPulseWarm {
      0%, 100% {
        transform: scale(1.0);
        box-shadow: 0 0 0 rgba(0,0,0,0);
        filter: brightness(1.0);
      }
      50% {
        transform: scale(1.02);
        box-shadow: 0 0 16px var(--warn);
        filter: brightness(1.15);
      }
    }
    @keyframes warnPulseRed {
      0%, 100% { transform: scale(1.0); box-shadow: 0 0 0 rgba(0,0,0,0); }
      50% { transform: scale(1.07); box-shadow: 0 0 20px var(--bad); }
    }
    .spacer { height: 10px; }

    .modalOverlay { position: fixed; inset: 0; background: rgba(0,0,0,0.55); display: none; align-items: center; justify-content: center; z-index: 9999; padding: 18px; }
    .modalCard { width: min(640px, 94vw); background: var(--panel); border: 1px solid var(--stroke); border-radius: 14px; padding: 14px; box-shadow: 0 10px 24px rgba(0,0,0,0.45); }
    .modalTitle { font-weight: 750; letter-spacing: 0.2px; margin-bottom: 8px; }

    .chkRow { display: flex; align-items: center; gap: 10px; }
    .chkRow input[type="checkbox"] { width: 16px; height: 16px; }
    .chkLabel { color: var(--muted); font-size: 13px; user-select: none; cursor: pointer; }

    .focusGrow { display: none; }
    @media (min-width: 981px) {
      .focusedCol { display: flex; flex-direction: column; height: 100%; }
      .focusGrow { display: block; flex: 1; }
    }


    .hoverTip { position: fixed; display: none; z-index: 10000; pointer-events: none; background: var(--panel); border: 1px solid var(--stroke); border-radius: 12px; padding: 8px 10px; font-size: 12px; line-height: 1.25; color: var(--text); box-shadow: 0 10px 24px rgba(0,0,0,0.45); max-width: min(640px, 78vw); white-space: normal; }
  </style>
</head>
<body>
  <div id="masterHoverTip" class="hoverTip"></div>
  <div id="focusedHoverTip" class="hoverTip"></div>
  <div id="detailHoverTip" class="hoverTip"></div>
  <div class="wrap">
    <div class="topbar">
      <div class="topLeft">
      </div>

      <div class="topCenter">
        <div class="muted" id="currentTitleMuted"></div>
        <div class="currentTitle mono" id="currentTitle"></div>
      </div>
    </div>

    <div class="spacer"></div>

    <div class="row">
      <div class="card" style="flex:1; min-width: 320px;">
        <div style="display:flex; align-items:flex-start; gap:12px; justify-content:space-between; flex-wrap:wrap;">
          <div>
            <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap; justify-content:flex-start;">
              <input id="fileInput" type="file" accept=".csv,.xlsx,.xls" style="display:none" />
              <button type="button" class="btn secondary" onclick="document.getElementById('fileInput').click()">Upload CSV or XLSX</button>
              <button class="btn secondary" onclick="loadSample()">Load Sample Agenda</button>
              <button class="btn secondary" onclick="createTemplateCsv()">Create Template CSV File</button>
            </div>
          </div>

          <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap; justify-content:flex-end; margin-left:auto;">
            <button id="startBtn" class="btn" onclick="startNow()">Start Now</button>
            <button id="pauseBtn" class="btn secondary" onclick="togglePause()">Pause</button>
            <button class="btn danger" onclick="resetAll()">Reset</button>
          </div>
        </div>

        <div id="uploadMsg" class="muted" style="margin-top:10px;"></div>
      </div>
    </div>

    <div class="spacer"></div>

    <div class="card">
      <div style="height:12px"></div>

      <div class="gridTimelines">
        <div class="focusedCol">
          <h3>Focused Timeline Window</h3>
          <div style="height:10px"></div>
          <div class="focusGrow"></div>
          <div id="focusedTimeline" class="timeline">
            <div id="focusedTimelineInner" class="timelineInner"></div>
          </div>
        </div>

        <div>
          <div style="height:10px"></div>
          <div class="row" style="align-items:center; gap:8px; flex-wrap:nowrap;">
            <div id="detailWarnings" class="detailWarnings"></div>
            <div style="flex:1;"></div>
            <div class="pill"><span class="muted">Elapsed:</span> <span id="detailItemElapsed" class="mono">--:--:--</span></div>
            <div class="pill"><span class="muted">Remaining:</span> <span id="detailItemRemaining" class="mono">--:--:--</span></div>
          </div>
          <div style="height:6px"></div>
          <div id="detailTimeline" class="timeline detail">
            <div id="detailTimelineInner" class="timelineInner"></div>
          </div>
        </div>
      </div>

      <div style="height:14px"></div>
      <h3>Timeline Overview and Navigation</h3>
      <div style="height:10px"></div>
      <div id="masterTimeline" class="timeline master">
        <div id="masterTimelineInner" class="timelineInner"></div>
      </div>

      <div style="height:10px"></div>
      <div class="row" style="align-items:center; gap:10px;">
        <div style="display:flex; align-items:center; gap:10px; width:100%; flex-wrap:wrap;">
          <div class="chkRow" style="justify-content:flex-start; white-space:nowrap;">
            <input id="followNowChk" type="checkbox" />
            <label for="followNowChk" class="chkLabel">Window Follows Now</label>
          </div>
          <div style="flex:1; display:flex; gap:10px; justify-content:center; flex-wrap:wrap;">
            <button class="btn secondary" onclick="presetMasterWindow(5)">5 min</button>
            <button class="btn secondary" onclick="presetMasterWindow(15)">15 min</button>
            <button class="btn secondary" onclick="presetMasterWindow(30)">30 min</button>
            <button class="btn secondary" onclick="presetMasterWindow(60)">1 hr</button>
            <button class="btn secondary" onclick="presetMasterWindow(120)">2 hr</button>
            <button class="btn secondary" onclick="presetMasterWindow(180)">3 hr</button>
          </div>
          <div style="display:flex; gap:10px; margin-left:auto; justify-content:flex-end; flex-wrap:wrap; white-space:nowrap;">
            <div class="pill"><span class="muted">Elapsed:</span> <span id="elapsed" class="mono">--:--:--</span></div>
            <div class="pill"><span class="muted">Remaining:</span> <span id="remaining" class="mono">--:--:--</span></div>
          </div>
        </div>
      </div>
    </div>

    <div class="spacer"></div>

    <div class="card">
      <div class="agendaTitleRow">
        <h3>Agenda</h3>
        <div id="agendaTitleExtra" class="agendaTitleExtra"></div>
        <div></div>
      </div>
      <div style="height:12px"></div>
      <div id="agendaList" class="agendaList"></div>
    </div>


  </div>

  <div id="jumpPrompt" class="modalOverlay">
    <div class="modalCard">
      <div class="modalTitle">Jump timeline</div>
      <div id="jumpPromptBody" class="muted"></div>
      <div style="height:12px"></div>
      <div class="row" style="justify-content:flex-end; gap:10px; flex-wrap:wrap;">
        <button id="jumpPromptBegin" class="btn secondary">Jump to Beginning</button>
        <button id="jumpPromptExact" class="btn">Move to --:--:--</button>
        <button id="jumpPromptCancel" class="btn secondary">Cancel</button>
      </div>
    </div>
  </div>

<script>
let agenda = [];
let state = null;
let scrub = { active: false, offsetSec: 0, startX: 0, startY: 0, moved: false };
let focus = { startSec: null, endSec: null };
let masterBrush = { active: false, pointerId: null, mode: null, startStartSec: 0, startEndSec: 0, grabOffsetSec: 0 };
let lastAgendaKey = null;
let agendaListBuiltKey = null;
let followNow = true;

let lastAutoAgendaIdx = null;
let lastPulseAgendaIdx = null;
let agendaPulseIdx = null;        // string
let agendaPulseUntilMs = 0;        // number epoch ms

// Must stay in sync with the quick preset buttons shown under the master timeline.
const MASTER_PRESET_MINS = [1, 5, 10, 30, 60, 120, 180];
let lastConnErrorAt = 0;
let lastConnErrorMsg = "";
let refreshInFlight = false;
let refreshQueued = false;

// Warning chimes (best-effort; requires a user gesture in most browsers)
let audioCtx = null;
let chimePlayed = {}; // key -> true, key format: `${itemIdx}:5m` or `${itemIdx}:1m`

function ensureAudioContext() {
  try {
    if (!audioCtx) {
      const Ctx = window.AudioContext || window.webkitAudioContext;
      if (!Ctx) return null;
      audioCtx = new Ctx();
    }
    if (audioCtx && audioCtx.state === "suspended") {
      // resume() can fail if not initiated by a gesture; that's ok.
      audioCtx.resume().catch(() => {});
    }
    return audioCtx;
  } catch (e) {
    return null;
  }
}

function playBeep(atSec, freqHz, durationSec, gain) {
  const ctx = ensureAudioContext();
  if (!ctx) return;
  const osc = ctx.createOscillator();
  const g = ctx.createGain();
  osc.type = "sine";
  osc.frequency.value = freqHz;
  g.gain.value = gain;
  osc.connect(g);
  g.connect(ctx.destination);
  const t0 = ctx.currentTime + Math.max(0, atSec);
  osc.start(t0);
  osc.stop(t0 + Math.max(0.02, durationSec));
}

function playChime(kind) {
  // Keep it subtle; different patterns for 5m vs 1m.
  const ctx = ensureAudioContext();
  if (!ctx) return;
  if (kind === "1m") {
    playBeep(0.00, 880, 0.09, 0.04);
    playBeep(0.14, 880, 0.09, 0.04);
  } else {
    playBeep(0.00, 660, 0.11, 0.04);
  }
}

function maybeChime(itemIdx, kind) {
  const key = `${itemIdx}:${kind}`;
  if (chimePlayed[key]) return;
  chimePlayed[key] = true;
  playChime(kind);
}

// Try to prime audio context after the first user gesture.
window.addEventListener("pointerdown", () => { ensureAudioContext(); }, { once: true });

function fmtHMS(totalSec) {
  totalSec = Math.max(0, Math.floor(totalSec));
  const h = Math.floor(totalSec / 3600);
  const m = Math.floor((totalSec % 3600) / 60);
  const s = totalSec % 60;
  const pad = (x) => String(x).padStart(2,'0');
  return `${pad(h)}:${pad(m)}:${pad(s)}`;
}

function fmtMS(totalSec) {
  totalSec = Math.max(0, Math.floor(totalSec));
  const m = Math.floor(totalSec / 60);
  const s = totalSec % 60;
  const pad = (x) => String(x).padStart(2,'0');
  return `${pad(m)}:${pad(s)}`;
}

function fmtDuration(totalSec) {
  totalSec = Math.max(0, Math.floor(totalSec));
  if (totalSec >= 3600) return fmtHMS(totalSec);
  return fmtMS(totalSec);
}

function fmtClockFromBase(baseClockSec, offsetSec) {
  const base = Number(baseClockSec);
  const off = Number(offsetSec || 0);
  if (!Number.isFinite(base) || !Number.isFinite(off)) return "";
  let total = Math.floor(base + off);
  total = ((total % 86400) + 86400) % 86400;
  const h24 = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const ampm = (h24 >= 12) ? "PM" : "AM";
  const h12 = ((h24 + 11) % 12) + 1;
  return `${h12}:${String(m).padStart(2,'0')} ${ampm}`;
}

const _agendaRowBgCache = {}; // color string -> [r,g,b]
function agendaRowBgFromColor(colorStr) {
  const raw = (colorStr === null || colorStr === undefined) ? "" : String(colorStr).trim();
  if (!raw) return null;

  const key = raw.toLowerCase();
  if (!_agendaRowBgCache[key]) {
    try {
      const tmp = document.createElement("span");
      tmp.style.color = raw;
      tmp.style.display = "none";
      document.body.appendChild(tmp);
      const css = getComputedStyle(tmp).color || "";
      document.body.removeChild(tmp);
      const m = css.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
      if (m) {
        _agendaRowBgCache[key] = [Number(m[1]), Number(m[2]), Number(m[3])];
      } else {
        _agendaRowBgCache[key] = null;
      }
    } catch (_) {
      _agendaRowBgCache[key] = null;
    }
  }

  const rgb = _agendaRowBgCache[key];
  if (!rgb) return null;
  const [r,g,b] = rgb;
  return `rgba(${r}, ${g}, ${b}, 0.14)`;
}

function clamp(x, a, b) {
  return Math.min(b, Math.max(a, x));
}

function agendaTotalSec() {
  if (!agenda.length) return null;
  return agenda[agenda.length - 1].end_offset_sec;
}

function computeAgendaKey(items, filename, baseClockSec) {
  if (!items || !items.length) return "none";
  const last = items[items.length - 1];
  const end = (last && Number.isFinite(Number(last.end_offset_sec))) ? Number(last.end_offset_sec) : 0;
  const basePart = (baseClockSec !== null && baseClockSec !== undefined) ? String(baseClockSec) : "";
  return `${filename || ""}:${items.length}:${end}:${basePart}`;
}

function agendaTitleFromFilename(filename) {
  if (!filename) return "";
  const name = String(filename);
  if (name.toLowerCase() === "sample_agenda.csv") return "Load Sample Agenda";
  const noExt = name.replace(/\.[^/.]+$/, "");
  return noExt.replace(/_/g, " ").trim();
}

function pickClosestPresetToTwentyPercent(totalSec) {
  const targetSec = Math.max(0, Number(totalSec || 0)) * 0.20;
  let bestMins = MASTER_PRESET_MINS[0];
  let bestDiff = Math.abs(bestMins * 60 - targetSec);
  for (const mins of MASTER_PRESET_MINS) {
    const diff = Math.abs(mins * 60 - targetSec);
    if (diff < bestDiff) {
      bestDiff = diff;
      bestMins = mins;
    }
  }
  return bestMins;
}

function ensureFocusWindow() {
  const totalSec = agendaTotalSec();
  if (totalSec === null) {
    focus.startSec = null;
    focus.endSec = null;
    return;
  }
  if (focus.startSec === null || focus.endSec === null) {
    focus.startSec = 0;
    const presetMins = pickClosestPresetToTwentyPercent(totalSec);
    const windowSec = Math.max(5, Math.round(presetMins * 60));
    focus.endSec = Math.min(totalSec, windowSec);
    return;
  }
  const s = clamp(focus.startSec, 0, totalSec);
  const e = clamp(focus.endSec, 0, totalSec);
  focus.startSec = Math.min(s, e);
  focus.endSec = Math.max(s, e);
  if (focus.endSec - focus.startSec < 1) {
    focus.endSec = Math.min(totalSec, focus.startSec + 1);
  }
}

function setFocusWindow(startSec, endSec) {
  const totalSec = agendaTotalSec();
  if (totalSec === null) return;
  focus.startSec = clamp(Math.min(startSec, endSec), 0, totalSec);
  focus.endSec = clamp(Math.max(startSec, endSec), 0, totalSec);
  if (focus.endSec - focus.startSec < 5) {
    focus.endSec = Math.min(totalSec, focus.startSec + 5);
  }
}

function setFollowNowEnabled(enabled) {
  followNow = !!enabled;
  const chk = document.getElementById("followNowChk");
  if (chk) chk.checked = followNow;
}

function followNowMaybeAdjust(nowSec) {
  if (!followNow) return;
  if (!agenda.length) return;
  const totalSec = agendaTotalSec();
  if (totalSec === null) return;

  ensureFocusWindow();
  if (focus.startSec === null || focus.endSec === null) return;

  const windowSec = Math.max(5, focus.endSec - focus.startSec);
  const t = clamp(Number(nowSec || 0), 0, totalSec);
  const newStart = clamp(t - (windowSec / 2.0), 0, Math.max(0, totalSec - windowSec));
  setFocusWindow(newStart, newStart + windowSec);
}

function presetMasterWindow(preset) {
  if (!agenda.length) return;
  const totalSec = agendaTotalSec();
  if (totalSec === null) return;
  ensureFocusWindow();
  if (focus.startSec === null || focus.endSec === null) return;

  const currentWindowSec = Math.max(5, focus.endSec - focus.startSec);
  let windowSec = currentWindowSec;
  let startSec = focus.startSec;

  if (preset === 'start') {
    startSec = 0;
  } else if (preset === 'end') {
    startSec = Math.max(0, totalSec - windowSec);
  } else {
    const mins = Number(preset);
    if (!Number.isFinite(mins) || mins <= 0) return;
    windowSec = Math.max(5, Math.min(totalSec, Math.round(mins * 60)));
  }

  startSec = clamp(startSec, 0, Math.max(0, totalSec - windowSec));
  setFocusWindow(startSec, startSec + windowSec);

  const elapsedSec = (state && state.elapsed_ms != null) ? (state.elapsed_ms / 1000.0) : null;
  renderMasterTimeline(elapsedSec);
  renderFocusedTimeline(elapsedSec);
}


async function apiGet(path) {
  const res = await fetch(path);
  if (!res.ok) throw new Error(await res.text());
  return await res.json();
}

async function apiPost(path, body) {
  const res = await fetch(path, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body || {})
  });
  if (!res.ok) throw new Error(await res.text());
  return await res.json();
}

async function uploadFile() {
  const input = document.getElementById("fileInput");
  const msg = document.getElementById("uploadMsg");
  if (msg) msg.textContent = "";
  if (!input.files || !input.files[0]) {
    if (msg) msg.textContent = "Choose a file first.";
    return;
  }
  if (msg) msg.textContent = "Uploading…";
  const pickedFile = input.files[0];
  // Allow selecting the same file again to trigger an upload.
  try { input.value = ""; } catch (_) {}
  const fd = new FormData();
  fd.append("file", pickedFile);

  try {
    const res = await fetch("/api/upload", { method: "POST", body: fd });
    if (!res.ok) {
      if (msg) msg.textContent = "Upload failed: " + (await res.text());
      return;
    }
    const data = await res.json();
    if (msg) msg.textContent = "";
    await refreshAll();
  } catch (e) {
    if (msg) msg.textContent = "Upload failed: cannot reach the server. Is `main.py` running?";
    noteConnError(e);
  }
}

function showClientError(prefix, err) {
  const msg = document.getElementById("uploadMsg");
  const details = (err && (err.stack || err.message)) ? String(err.stack || err.message) : String(err || "");
  const text = `${prefix}: ${details}`;
  if (msg) msg.textContent = text;
  const status = document.getElementById("status");
  if (status) status.textContent = "Client error";
}

window.addEventListener("error", (e) => {
  try {
    showClientError("JS error", e.error || e.message);
  } catch (_) {}
});

window.addEventListener("unhandledrejection", (e) => {
  try {
    showClientError("Promise rejected", e.reason);
  } catch (_) {}
});

async function loadSample() {
  if (!confirm("Load the sample agenda? This will replace the currently loaded agenda.")) return;
  await apiPost("/api/load_sample", {});
  await refreshAll();
}

async function createTemplateCsv() {
  if (!confirm("Create/overwrite template_agenda.csv in this folder?")) return;
  const msg = document.getElementById("uploadMsg");
  if (msg) msg.textContent = "Creating template_agenda.csv…";
  try {
    const data = await apiPost("/api/create_template_csv", {});
    if (msg) msg.textContent = data && data.ok ? "Created template_agenda.csv." : "Failed to create template_agenda.csv.";
  } catch (e) {
    if (msg) msg.textContent = "Failed to create template_agenda.csv. Is the server running?";
    noteConnError(e);
  }
}

async function startNow() {
  if (!confirm("Start now? This sets the event start time to the current time.")) return;
  await apiPost("/api/start_now", {});
  await refreshAll();
}

async function togglePause() {
  const label = (state && state.paused) ? "Resume" : "Pause";
  if (!confirm(`${label} the timer?`)) return;
  await apiPost("/api/toggle_pause", {});
  await refreshAll();
}

async function resetAll() {
  if (!confirm("Reset everything? This clears the loaded agenda and stops the timer.")) return;
  await apiPost("/api/reset", {});
  await refreshAll();
}

async function jumpTo(idx) {
  await apiPost("/api/jump_to", { idx: idx });
  // Always pulse on explicit user jumps, even if it stays within the same item.
  maybeSetAgendaPulse(idx, true);
  await refreshAll();
}

function moveWindowToAgendaIdx(idx) {
  if (!agenda.length) return;
  const totalSec = agendaTotalSec();
  if (totalSec === null) return;

  ensureFocusWindow();
  if (focus.startSec === null || focus.endSec === null) return;

  const it = agenda.find((x) => String(x.idx) === String(idx));
  if (!it) return;

  // Any direct master-window interaction disables follow-now mode.
  if (followNow) setFollowNowEnabled(false);

  const windowSec = Math.max(5, focus.endSec - focus.startSec);
  const centerSec = (Number(it.start_offset_sec) + Number(it.end_offset_sec)) / 2.0;
  const newStart = clamp(centerSec - (windowSec / 2.0), 0, Math.max(0, totalSec - windowSec));
  setFocusWindow(newStart, newStart + windowSec);

  const elapsedSec = (state && state.elapsed_ms != null) ? (state.elapsed_ms / 1000.0) : null;
  renderMasterTimeline(elapsedSec);
  renderFocusedTimeline(elapsedSec);
}

function maybeSetAgendaPulse(activeIdx, force) {
  if (activeIdx === null || activeIdx === undefined) return;
  const pulseKey = String(activeIdx);
  if (force || pulseKey !== String(lastPulseAgendaIdx)) {
    lastPulseAgendaIdx = pulseKey;
    agendaPulseIdx = pulseKey;
    agendaPulseUntilMs = Date.now() + 15000;
  }
}

function renderSegmentsInWindow(holder, containerEl, windowStartSec, windowEndSec, elapsedSec, showScrub) {
  holder.innerHTML = "";
  if (!agenda.length) return;

  const W = containerEl.clientWidth;
  const windowSec = Math.max(1e-6, windowEndSec - windowStartSec);

  // segments
  agenda.forEach(it => {
    const a = Math.max(windowStartSec, it.start_offset_sec);
    const b = Math.min(windowEndSec, it.end_offset_sec);
    if (b <= a) return;

    const left = ((a - windowStartSec) / windowSec) * W;
    const width = Math.max(2, ((b - a) / windowSec) * W);

    const seg = document.createElement("div");
    seg.className = "segment";
    seg.style.left = left + "px";
    seg.style.width = width + "px";
    const isActive = (elapsedSec !== null && elapsedSec >= it.start_offset_sec && elapsedSec < it.end_offset_sec);
    if (isActive) seg.classList.add("active");

    // Optional per-item color (CSS named colors like 'red' or hex like '#ff0000')
    if (it.color) {
      seg.style.backgroundColor = String(it.color);
      seg.style.borderColor = String(it.color);
      seg.style.opacity = isActive ? "0.34" : "0.22";
    }
    holder.appendChild(seg);

    const label = document.createElement("div");
    label.className = "segmentLabel";
    label.style.left = left + "px";
    label.style.width = width + "px";
    label.textContent = it.title;
    holder.appendChild(label);
  });

  // now marker
  if (elapsedSec !== null) {
    const x = clamp(((elapsedSec - windowStartSec) / windowSec) * W, 0, W);
    const line = document.createElement("div");
    line.className = "nowLine";
    line.style.left = x + "px";
    holder.appendChild(line);

    const tag = document.createElement("div");
    tag.className = "nowTag mono";
    tag.style.left = x + "px";
    tag.textContent = "NOW";
    holder.appendChild(tag);
  }

  // scrub marker (drag-to-jump)
  if (showScrub && scrub.active) {
    const x = clamp(((scrub.offsetSec - windowStartSec) / windowSec) * W, 0, W);
    const line = document.createElement("div");
    line.className = "scrubLine";
    line.style.left = x + "px";
    holder.appendChild(line);

    const tag = document.createElement("div");
    tag.className = "scrubTag mono";
    tag.style.left = x + "px";
    tag.textContent = fmtHMS(scrub.offsetSec);
    holder.appendChild(tag);
  }
}

function renderFocusedTimeline(elapsedSec) {
  const tl = document.getElementById("focusedTimeline");
  const holder = document.getElementById("focusedTimelineInner");
  if (!tl || !holder) return;
  ensureFocusWindow();
  if (!agenda.length || focus.startSec === null || focus.endSec === null) {
    holder.innerHTML = "";
    return;
  }
  renderSegmentsInWindow(holder, tl, focus.startSec, focus.endSec, elapsedSec, true);
}

function renderMasterTimeline(elapsedSec) {
  const tl = document.getElementById("masterTimeline");
  const holder = document.getElementById("masterTimelineInner");
  if (!tl || !holder) return;
  const totalSec = agendaTotalSec();
  if (!agenda.length || totalSec === null) {
    holder.innerHTML = "";
    return;
  }
  ensureFocusWindow();
  renderSegmentsInWindow(holder, tl, 0, totalSec, elapsedSec, false);

  if (focus.startSec !== null && focus.endSec !== null) {
    const W = tl.clientWidth;
    const left = (focus.startSec / Math.max(1, totalSec)) * W;
    const width = Math.max(2, ((focus.endSec - focus.startSec) / Math.max(1, totalSec)) * W);
    const sel = document.createElement("div");
    sel.className = "masterSel";
    sel.style.left = left + "px";
    sel.style.width = width + "px";

     const dur = Math.max(0, focus.endSec - focus.startSec);
     const lbl = document.createElement("div");
     lbl.className = "masterSelLabel mono";
    lbl.textContent = `${fmtDuration(dur)}`;
     sel.appendChild(lbl);

     const hStart = document.createElement("div");
     hStart.className = "masterHandle start";
     hStart.dataset.role = "start";
     sel.appendChild(hStart);

     const hEnd = document.createElement("div");
     hEnd.className = "masterHandle end";
     hEnd.dataset.role = "end";
     sel.appendChild(hEnd);

    holder.appendChild(sel);
  }
}

function chooseTickStepSec(durationSec) {
  if (durationSec <= 5 * 60) return 10;
  if (durationSec <= 15 * 60) return 30;
  if (durationSec <= 60 * 60) return 60;
  return 5 * 60;
}

function renderDetailTimeline(elapsedSec) {
  const tl = document.getElementById("detailTimeline");
  const holder = document.getElementById("detailTimelineInner");
  const warns = document.getElementById("detailWarnings");
  if (!tl || !holder) return;
  holder.innerHTML = "";
  if (!agenda.length) {
    if (warns) warns.innerHTML = "";
    return;
  }

  // Keep a stable badge node so animations and layout don't reset.
  let badge = warns ? document.getElementById("detailWarnBadge") : null;
  if (warns && !badge) {
    warns.innerHTML = "";
    badge = document.createElement("div");
    badge.id = "detailWarnBadge";
    warns.appendChild(badge);
  }

  const isRunning = !!(state && !state.paused);

  // If the event hasn't been started yet, keep the detail timeline empty.
  if (elapsedSec === null || elapsedSec === undefined) {
    if (badge && badge.dataset.mode !== "idle") {
      badge.dataset.mode = "idle";
      badge.className = "warnIcon idle";
      badge.textContent = "⏳";
    }
    return;
  }

  // The detail timeline is a dedicated per-item timer:
  // - content is locked to the *current* agenda item
  // - time moves left->right within that item
  // - when the item ends, computeCurrentItem() automatically returns the next item
  const cur = computeCurrentItem(elapsedSec);
  if (!cur) return;

  const W = tl.clientWidth;
  const effectiveElapsedSec = Math.max(0, Number(elapsedSec));
  const inItemSec = clamp(effectiveElapsedSec - cur.start_offset_sec, 0, cur.duration_sec);
  const dur = Math.max(1, cur.duration_sec);
  const leftSec = Math.max(0, dur - inItemSec);

  // 5-minute + 1-minute warnings (only when actually running)
  // Always show an indicator while running:
  // - 👍 (green) when > 5m left
  // - 5m (yellow/orange pulse) when <= 5m and > 1m
  // - 1m (fast red pulse) when <= 1m
  if (badge && isRunning) {
    const mode = (leftSec <= 60) ? "1m" : (leftSec <= 300) ? "5m" : "ok";
    if (badge.dataset.mode !== mode) {
      badge.dataset.mode = mode;
      if (mode === "1m") {
        badge.className = "warnIcon warn1";
        badge.textContent = "1m";
        maybeChime(cur.idx, "1m");
      } else if (mode === "5m") {
        badge.className = "warnIcon warn5";
        badge.textContent = "5m";
        maybeChime(cur.idx, "5m");
      } else {
        badge.className = "warnIcon good";
        badge.textContent = "👍";
      }
    }
  } else if (badge) {
    if (badge.dataset.mode !== "idle") {
      badge.dataset.mode = "idle";
      badge.className = "warnIcon idle";
      badge.textContent = "⏳";
    }
  }

  // tint bar (0–100%) using the current item's color
  const fill = document.createElement("div");
  fill.className = "detailFill";
  fill.style.left = "0px";
  fill.style.width = W + "px";
  if (cur.color) {
    fill.style.backgroundColor = String(cur.color);
    fill.style.borderColor = String(cur.color);
    fill.style.opacity = "0.20";
  }
  holder.appendChild(fill);

  // dividers: include start/end plus quarter marks
  const marks = [0.0, 0.25, 0.5, 0.75, 1.0];
  for (const p of marks) {
    const x = p * W;
    const tick = document.createElement("div");
    tick.className = "tickLine";
    tick.style.left = x + "px";
    holder.appendChild(tick);

    const label = document.createElement("div");
    label.className = "tickLabel mono";
    // Add a small left/right padding so 0%/100% aren't clipped.
    if (p === 0.0) {
      label.style.left = (0.01 * W) + "px";
      label.style.transform = "translateX(0%)";
    } else if (p === 1.0) {
      label.style.left = (0.99 * W) + "px";
      label.style.transform = "translateX(-100%)";
    } else {
      label.style.left = x + "px";
    }
    label.textContent = `${Math.round(p * 100)}%`;
    holder.appendChild(label);
  }

  // now marker
  const xNow = clamp((inItemSec / dur) * W, 0, W);
  const line = document.createElement("div");
  line.className = "nowLine";
  line.style.left = xNow + "px";
  holder.appendChild(line);
}

function setFocusedScrubFromClientX(clientX) {
  const tl = document.getElementById("focusedTimeline");
  ensureFocusWindow();
  if (!tl || focus.startSec === null || focus.endSec === null) return;
  const rect = tl.getBoundingClientRect();
  const x = clamp(clientX - rect.left, 0, rect.width);
  const windowSec = Math.max(1e-6, focus.endSec - focus.startSec);
  scrub.offsetSec = focus.startSec + (x / Math.max(1, rect.width)) * windowSec;
}

async function jumpToTime(offsetSec) {
  await apiPost("/api/jump_to_time", { offset_sec: offsetSec });
  await refreshAll();
}

function initTimelineScrub() {
  const tl = document.getElementById("focusedTimeline");
  if (!tl) return;

  const CLICK_MOVE_PX = 6;

  tl.addEventListener("pointerdown", (e) => {
    if (!agenda.length) return;
    scrub.active = true;
    scrub.startX = e.clientX;
    scrub.startY = e.clientY;
    scrub.moved = false;
    setFocusedScrubFromClientX(e.clientX);
    tl.setPointerCapture(e.pointerId);
    e.preventDefault();
    // render immediately for responsiveness
    const elapsedSec = (state && state.elapsed_ms != null) ? (state.elapsed_ms / 1000.0) : null;
    renderFocusedTimeline(elapsedSec);
  });

  tl.addEventListener("pointermove", (e) => {
    if (!scrub.active) return;
    if (!scrub.moved) {
      const dx = e.clientX - scrub.startX;
      const dy = e.clientY - scrub.startY;
      if (Math.hypot(dx, dy) >= CLICK_MOVE_PX) scrub.moved = true;
    }
    setFocusedScrubFromClientX(e.clientX);
    e.preventDefault();
    const elapsedSec = (state && state.elapsed_ms != null) ? (state.elapsed_ms / 1000.0) : null;
    renderFocusedTimeline(elapsedSec);
  });

  tl.addEventListener("pointerup", async (e) => {
    if (!scrub.active) return;
    scrub.active = false;
    e.preventDefault();
    try {
      // If this was a simple click (no real drag), ask before jumping.
      if (!scrub.moved) {
        const clickSec = Math.round(scrub.offsetSec);
        const it = itemAtOffsetSec(clickSec);
        const eventStartSec = it ? Math.round(it.start_offset_sec) : 0;
        const choice = await showJumpPrompt(it ? it.title : "", eventStartSec, clickSec);
        if (choice === "begin") {
          await jumpToTime(eventStartSec);
          return;
        }
        if (choice === "exact") {
          await jumpToTime(clickSec);
          return;
        }
        await refreshAll();
        return;
      }
      await jumpToTime(scrub.offsetSec);
    } catch (_) {
      await refreshAll();
    }
  });

  tl.addEventListener("pointercancel", async () => {
    if (!scrub.active) return;
    scrub.active = false;
    await refreshAll();
  });
}

function masterSecFromClientX(clientX) {
  const tl = document.getElementById("masterTimeline");
  const totalSec = agendaTotalSec();
  if (!tl || totalSec === null) return null;
  const rect = tl.getBoundingClientRect();
  const x = clamp(clientX - rect.left, 0, rect.width);
  return (x / Math.max(1, rect.width)) * totalSec;
}

function initMasterBrush() {
  const tl = document.getElementById("masterTimeline");
  if (!tl) return;

  tl.addEventListener("pointerdown", (e) => {
    if (!agenda.length) return;
    // Any direct master-window interaction disables follow-now mode.
    if (followNow) setFollowNowEnabled(false);
    const totalSec = agendaTotalSec();
    if (totalSec === null) return;
    ensureFocusWindow();
    if (focus.startSec === null || focus.endSec === null) return;

    const sec = masterSecFromClientX(e.clientX);
    if (sec === null) return;

    const target = e.target;
    const role = (target && target.dataset) ? target.dataset.role : null;

    masterBrush.active = true;
    masterBrush.pointerId = e.pointerId;
    masterBrush.startStartSec = focus.startSec;
    masterBrush.startEndSec = focus.endSec;
    masterBrush.grabOffsetSec = 0;
    masterBrush.mode = null;

    if (role === "start") {
      masterBrush.mode = "resize-start";
    } else if (role === "end") {
      masterBrush.mode = "resize-end";
    } else {
      // Determine whether the click was inside the current window.
      const inWindow = (sec >= focus.startSec && sec <= focus.endSec);
      if (inWindow) {
        masterBrush.mode = "move";
        masterBrush.grabOffsetSec = sec - focus.startSec;
      } else {
        // Click outside: reposition the window keeping its width.
        const windowSec = Math.max(1, focus.endSec - focus.startSec);
        const newStart = clamp(sec - (windowSec / 2.0), 0, Math.max(0, totalSec - windowSec));
        setFocusWindow(newStart, newStart + windowSec);
        const elapsedSec = (state && state.elapsed_ms != null) ? (state.elapsed_ms / 1000.0) : null;
        renderMasterTimeline(elapsedSec);
        renderFocusedTimeline(elapsedSec);
        // Continue into move mode (so drag works immediately)
        masterBrush.mode = "move";
        masterBrush.startStartSec = focus.startSec;
        masterBrush.startEndSec = focus.endSec;
        masterBrush.grabOffsetSec = sec - focus.startSec;
      }
    }

    tl.setPointerCapture(e.pointerId);
    e.preventDefault();
  });

  tl.addEventListener("pointermove", (e) => {
    if (!masterBrush.active || masterBrush.pointerId !== e.pointerId) return;
    const totalSec = agendaTotalSec();
    if (totalSec === null) return;
    const sec = masterSecFromClientX(e.clientX);
    if (sec === null) return;

    const minWindow = 5;

    if (masterBrush.mode === "resize-start") {
      const end = masterBrush.startEndSec;
      const start = clamp(sec, 0, Math.max(0, end - minWindow));
      setFocusWindow(start, end);
    } else if (masterBrush.mode === "resize-end") {
      const start = masterBrush.startStartSec;
      const end = clamp(sec, Math.min(totalSec, start + minWindow), totalSec);
      setFocusWindow(start, end);
    } else if (masterBrush.mode === "move") {
      const windowSec = Math.max(minWindow, masterBrush.startEndSec - masterBrush.startStartSec);
      const newStart = clamp(sec - masterBrush.grabOffsetSec, 0, Math.max(0, totalSec - windowSec));
      setFocusWindow(newStart, newStart + windowSec);
    }

    e.preventDefault();
    const elapsedSec = (state && state.elapsed_ms != null) ? (state.elapsed_ms / 1000.0) : null;
    renderMasterTimeline(elapsedSec);
    renderFocusedTimeline(elapsedSec);
  });

  tl.addEventListener("pointerup", (e) => {
    if (!masterBrush.active || masterBrush.pointerId !== e.pointerId) return;
    masterBrush.active = false;
    masterBrush.pointerId = null;
    masterBrush.mode = null;
    e.preventDefault();
    updateUIFromState();
  });

  tl.addEventListener("pointercancel", async () => {
    if (!masterBrush.active) return;
    masterBrush.active = false;
    await refreshAll();
  });
}

function initMasterHoverTooltip() {
  const tl = document.getElementById("masterTimeline");
  const tip = document.getElementById("masterHoverTip");
  if (!tl || !tip) return;

  function hideTip() {
    tip.style.display = "none";
    tip.textContent = "";
  }

  tl.addEventListener("mousemove", (e) => {
    if (!agenda.length) return hideTip();
    if (masterBrush && masterBrush.active) return hideTip();
    const totalSec = agendaTotalSec();
    if (totalSec === null) return hideTip();

    const rect = tl.getBoundingClientRect();
    const x = clamp(e.clientX - rect.left, 0, rect.width);
    const sec = (x / Math.max(1, rect.width)) * totalSec;
    const it = itemAtOffsetSec(sec);
    if (!it || !it.title) return hideTip();

    tip.textContent = it.title;
    tip.style.display = "block";

    const pad = 10;
    let left = e.clientX + 12;
    let top = e.clientY + 12;
    tip.style.left = left + "px";
    tip.style.top = top + "px";

    const tr = tip.getBoundingClientRect();
    if (tr.right > (window.innerWidth - pad)) left = Math.max(pad, window.innerWidth - pad - tr.width);
    if (tr.bottom > (window.innerHeight - pad)) top = Math.max(pad, window.innerHeight - pad - tr.height);
    tip.style.left = left + "px";
    tip.style.top = top + "px";
  });

  tl.addEventListener("mouseleave", hideTip);
  tl.addEventListener("pointerdown", hideTip);
}

function initFocusedHoverTooltip() {
  const tl = document.getElementById("focusedTimeline");
  const tip = document.getElementById("focusedHoverTip");
  if (!tl || !tip) return;

  function hideTip() {
    tip.style.display = "none";
    tip.textContent = "";
  }

  tl.addEventListener("mousemove", (e) => {
    if (!agenda.length) return hideTip();
    if (scrub && scrub.active) return hideTip();
    ensureFocusWindow();
    if (focus.startSec === null || focus.endSec === null) return hideTip();

    const rect = tl.getBoundingClientRect();
    const x = clamp(e.clientX - rect.left, 0, rect.width);
    const windowSec = Math.max(1e-6, focus.endSec - focus.startSec);
    const sec = focus.startSec + (x / Math.max(1, rect.width)) * windowSec;
    const it = itemAtOffsetSec(sec);
    if (!it || !it.title) return hideTip();

    tip.textContent = it.title;
    tip.style.display = "block";

    const pad = 10;
    let left = e.clientX + 12;
    let top = e.clientY + 12;
    tip.style.left = left + "px";
    tip.style.top = top + "px";

    const tr = tip.getBoundingClientRect();
    if (tr.right > (window.innerWidth - pad)) left = Math.max(pad, window.innerWidth - pad - tr.width);
    if (tr.bottom > (window.innerHeight - pad)) top = Math.max(pad, window.innerHeight - pad - tr.height);
    tip.style.left = left + "px";
    tip.style.top = top + "px";
  });

  tl.addEventListener("mouseleave", hideTip);
  tl.addEventListener("pointerdown", hideTip);
}

function initDetailHoverTooltip() {
  const tl = document.getElementById("detailTimeline");
  const tip = document.getElementById("detailHoverTip");
  if (!tl || !tip) return;

  function hideTip() {
    tip.style.display = "none";
    tip.textContent = "";
  }

  tl.addEventListener("mousemove", (e) => {
    if (!agenda.length) return hideTip();
    const elapsedSec = (state && state.elapsed_ms != null) ? (state.elapsed_ms / 1000.0) : null;
    if (elapsedSec === null || elapsedSec === undefined) return hideTip();
    const cur = computeCurrentItem(elapsedSec);
    if (!cur || !cur.title) return hideTip();

    tip.textContent = cur.title;
    tip.style.display = "block";

    const pad = 10;
    let left = e.clientX + 12;
    let top = e.clientY + 12;
    tip.style.left = left + "px";
    tip.style.top = top + "px";

    const tr = tip.getBoundingClientRect();
    if (tr.right > (window.innerWidth - pad)) left = Math.max(pad, window.innerWidth - pad - tr.width);
    if (tr.bottom > (window.innerHeight - pad)) top = Math.max(pad, window.innerHeight - pad - tr.height);
    tip.style.left = left + "px";
    tip.style.top = top + "px";
  });

  tl.addEventListener("mouseleave", hideTip);
  tl.addEventListener("pointerdown", hideTip);
}

function computeCurrentItem(elapsedSec) {
  if (!agenda.length || elapsedSec === null) return null;
  for (const it of agenda) {
    if (elapsedSec >= it.start_offset_sec && elapsedSec < it.end_offset_sec) return it;
  }
  if (elapsedSec < 0) return agenda[0];
  return agenda[agenda.length - 1];
}

function itemAtOffsetSec(offsetSec) {
  if (!agenda.length || offsetSec === null || offsetSec === undefined) return null;
  const t = Number(offsetSec);
  if (!Number.isFinite(t)) return null;
  for (const it of agenda) {
    if (t >= it.start_offset_sec && t < it.end_offset_sec) return it;
  }
  if (t < 0) return agenda[0];
  return agenda[agenda.length - 1];
}

let jumpPromptResolve = null;

function initJumpPrompt() {
  const overlay = document.getElementById("jumpPrompt");
  const btnBegin = document.getElementById("jumpPromptBegin");
  const btnExact = document.getElementById("jumpPromptExact");
  const btnCancel = document.getElementById("jumpPromptCancel");
  if (!overlay || !btnBegin || !btnExact || !btnCancel) return;

  const close = (choice) => {
    overlay.style.display = "none";
    const r = jumpPromptResolve;
    jumpPromptResolve = null;
    if (r) r(choice);
  };

  btnBegin.addEventListener("click", () => close("begin"));
  btnExact.addEventListener("click", () => close("exact"));
  btnCancel.addEventListener("click", () => close("cancel"));
}

function showJumpPrompt(itemTitle, beginSec, exactSec) {
  const overlay = document.getElementById("jumpPrompt");
  const body = document.getElementById("jumpPromptBody");
  const btnExact = document.getElementById("jumpPromptExact");
  if (!overlay || !body || !btnExact) return Promise.resolve("cancel");

  const title = itemTitle ? String(itemTitle) : "";
  const beginLabel = fmtHMS(Math.round(beginSec || 0));
  const exactLabel = fmtHMS(Math.round(exactSec || 0));

  body.textContent = title
    ? `Choose where to jump within '${title}'.`
    : "Choose where to jump.";

  btnExact.textContent = `Move to ${exactLabel}`;

  overlay.style.display = "flex";
  return new Promise((resolve) => {
    jumpPromptResolve = resolve;
  });
}

function renderAgendaList(elapsedSec) {
  const holder = document.getElementById("agendaList");
  if (!holder) return;

  if (!agenda.length) {
    agendaListBuiltKey = null;
    holder.innerHTML = "";
    const empty = document.createElement("div");
    empty.className = "muted";
    empty.style.padding = "12px";
    empty.textContent = "";
    holder.appendChild(empty);
    return;
  }

  const key = computeAgendaKey(
    agenda,
    (state && state.filename) ? state.filename : "",
    (state && state.agenda_clock_base_sec != null) ? state.agenda_clock_base_sec : null,
  );
  if (key !== agendaListBuiltKey) {
    holder.innerHTML = "";

    // Header row
    const hdr = document.createElement("div");
    hdr.className = "agendaHeader";
    const hStart = document.createElement("div");
    hStart.className = "h";
    hStart.textContent = "Start";
    const hDur = document.createElement("div");
    hDur.className = "h";
    hDur.textContent = "Duration";
    const hTitle = document.createElement("div");
    hTitle.className = "h";
    hTitle.textContent = "Title";
    const hLink = document.createElement("div");
    hLink.className = "h";
    hLink.textContent = "Link";
    // Keep alignment for the two action columns.
    const hMove = document.createElement("div");
    hMove.className = "h";
    hMove.textContent = "";
    const hJump = document.createElement("div");
    hJump.className = "h";
    hJump.textContent = "";
    hdr.appendChild(hStart);
    hdr.appendChild(hDur);
    hdr.appendChild(hTitle);
    hdr.appendChild(hLink);
    hdr.appendChild(hMove);
    hdr.appendChild(hJump);
    holder.appendChild(hdr);

    const effectiveElapsedBuild = (elapsedSec === null || elapsedSec === undefined) ? null : Number(elapsedSec);
    const nowMsBuild = Date.now();

    const rows = [];
    agenda.forEach((it) => {
      const row = document.createElement("div");
      row.className = "agendaRow";
      row.id = `agendaRow-${it.idx}`;
      row.dataset.idx = String(it.idx);

      const bg = agendaRowBgFromColor(it.color);
      if (bg) row.style.background = bg;

      const isActive = (effectiveElapsedBuild !== null && effectiveElapsedBuild >= it.start_offset_sec && effectiveElapsedBuild < it.end_offset_sec);
      if (isActive) row.classList.add("active");

      const isPulsing = (agendaPulseIdx !== null && String(it.idx) === String(agendaPulseIdx) && nowMsBuild < agendaPulseUntilMs);
      if (isPulsing) row.classList.add("agendaPulse");

      const baseSec = (state && state.agenda_clock_base_sec != null) ? Number(state.agenda_clock_base_sec) : null;

      const startCell = document.createElement("div");
      startCell.className = "mono agendaCellEllip";
      startCell.textContent = (baseSec !== null)
        ? fmtClockFromBase(baseSec, it.start_offset_sec)
        : fmtHMS(it.start_offset_sec);

      const durCell = document.createElement("div");
      durCell.className = "mono agendaCellEllip";
      durCell.textContent = fmtDuration(it.duration_sec);

      const titleCell = document.createElement("div");
      titleCell.className = "title";
      if (it.link) {
        const link = document.createElement("a");
        link.href = String(it.link);
        link.target = "_blank";
        link.rel = "noopener noreferrer";
        link.textContent = it.title;
        link.style.color = "inherit";
        link.style.textDecoration = "underline";
        titleCell.appendChild(link);
      } else {
        titleCell.textContent = it.title;
      }

      const linkCell = document.createElement("div");
      linkCell.className = "agendaCellEllip";
      if (it.link) {
        const link = document.createElement("a");
        link.href = String(it.link);
        link.target = "_blank";
        link.rel = "noopener noreferrer";
        link.textContent = "View Profile";
        link.style.color = "inherit";
        link.style.textDecoration = "underline";
        linkCell.appendChild(link);
      } else {
        linkCell.textContent = "";
      }

      const btn = document.createElement("button");
      btn.className = "btn secondary";
      btn.textContent = "Jump Now";
      btn.addEventListener("click", async () => {
        try {
          const label = (it && it.title) ? `Jump now to '${it.title}'?` : "Jump now?";
          if (!confirm(label)) return;
          await jumpTo(it.idx);
        } catch (e) {
          showClientError("Jump failed", e);
        }
      });

      const moveBtn = document.createElement("button");
      moveBtn.className = "btn secondary";
      moveBtn.textContent = "Move Window";
      moveBtn.addEventListener("click", () => {
        try {
          moveWindowToAgendaIdx(it.idx);
        } catch (e) {
          showClientError("Move window failed", e);
        }
      });

      row.appendChild(startCell);
      row.appendChild(durCell);
      row.appendChild(titleCell);
      row.appendChild(linkCell);
      row.appendChild(moveBtn);
      row.appendChild(btn);
      holder.appendChild(row);
      rows.push(row);
    });

    // Add bottom spacer so even the last item can scroll to the top.
    const spacer = document.createElement("div");
    spacer.id = "agendaBottomSpacer";
    spacer.setAttribute("aria-hidden", "true");
    holder.appendChild(spacer);

    agendaListBuiltKey = key;
  }

  const effectiveElapsed = (elapsedSec === null || elapsedSec === undefined) ? null : Number(elapsedSec);
  const nowMs = Date.now();

  // Update active + pulse classes without rebuilding DOM so animations can run.
  for (const it of agenda) {
    const row = document.getElementById(`agendaRow-${it.idx}`);
    if (!row) {
      // DOM got out of sync somehow; force a rebuild next tick.
      agendaListBuiltKey = null;
      return;
    }
    const isActive = (effectiveElapsed !== null && effectiveElapsed >= it.start_offset_sec && effectiveElapsed < it.end_offset_sec);
    row.classList.toggle("active", isActive);

    const isPulsing = (agendaPulseIdx !== null && String(it.idx) === String(agendaPulseIdx) && nowMs < agendaPulseUntilMs);
    row.classList.toggle("agendaPulse", isPulsing);
  }

  // Keep bottom spacer height in sync with container size.
  const spacer = document.getElementById("agendaBottomSpacer");
  const firstRow = agenda.length ? document.getElementById(`agendaRow-${agenda[0].idx}`) : null;
  if (spacer && firstRow) {
    spacer.style.height = Math.max(0, holder.clientHeight - firstRow.offsetHeight - 6) + "px";
  }
}

function maybeAutoScrollAgendaList(activeIdx) {
  const holder = document.getElementById("agendaList");
  if (!holder) return;
  if (activeIdx === null || activeIdx === undefined) return;

  // Don't fight the user if they're hovering the list.
  try {
    if (holder.matches(":hover")) return;
  } catch (_) {}

  const row = document.getElementById(`agendaRow-${activeIdx}`);
  if (!row) return;

  // Scroll so the active row lands at the top of the visible list.
  const holderRect = holder.getBoundingClientRect();
  const rowRect = row.getBoundingClientRect();
  const delta = (rowRect.top - holderRect.top);
  const targetTop = Math.max(0, holder.scrollTop + delta - 6);

  // If it's the same item as last time, only scroll when it's not already near the top.
  const sameIdx = (String(activeIdx) === String(lastAutoAgendaIdx));
  if (!sameIdx || Math.abs(delta) > 6) {
    holder.scrollTop = targetTop;
  }
  lastAutoAgendaIdx = String(activeIdx);
}

function updateUIFromState() {
  const loadedFile = document.getElementById("loadedFile");
  if (loadedFile) loadedFile.textContent = (state && state.filename) ? state.filename : "none";
  const agendaTitleExtra = document.getElementById("agendaTitleExtra");
  if (agendaTitleExtra) agendaTitleExtra.textContent = agendaTitleFromFilename(state && state.filename);
  document.getElementById("pauseBtn").textContent = (state && state.paused) ? "Resume" : "Pause";

  const elapsedSec = (state && state.elapsed_ms != null) ? (state.elapsed_ms / 1000.0) : null;
  const isScheduled = (elapsedSec !== null && elapsedSec < 0);
  const effectiveElapsedSec = (elapsedSec === null) ? null : Math.max(0, elapsedSec);

  // If enabled, keep the master/focused window centered on now.
  followNowMaybeAdjust(effectiveElapsedSec === null ? 0 : effectiveElapsedSec);

  // Start button label reflects state
  const startBtn = document.getElementById("startBtn");
  if (startBtn) {
    if (elapsedSec === null) {
      startBtn.textContent = "Start now";
      startBtn.disabled = false;
    } else if (isScheduled) {
      startBtn.textContent = "Scheduled";
      startBtn.disabled = true;
    } else {
      startBtn.textContent = (state && state.paused) ? "Paused" : "Running";
      startBtn.disabled = true;
    }
  }

  // overall progress (optional UI)
  const progressEl = document.getElementById("overallProgress");
  if (progressEl) {
    if (!agenda.length) {
      progressEl.style.width = "0%";
    } else if (elapsedSec === null) {
      progressEl.style.width = "0%";
    } else if (isScheduled) {
      progressEl.style.width = "0%";
    } else {
      const totalSec = agenda[agenda.length - 1].end_offset_sec;
      const denom = Math.max(1, Number(totalSec || 0));
      const pct = Math.min(100, Math.max(0, (Number(effectiveElapsedSec || 0) / denom) * 100));
      progressEl.style.width = pct.toFixed(2) + "%";
    }
  }

  // elapsed / remaining
  const elapsedEl = document.getElementById("elapsed");
  const remainingEl = document.getElementById("remaining");
  if (elapsedSec === null) {
    elapsedEl.textContent = "--:--:--";
  } else {
    elapsedEl.textContent = fmtHMS(Number(effectiveElapsedSec || 0));
  }
  if (!agenda.length || elapsedSec === null) {
    remainingEl.textContent = "--:--:--";
  } else {
    const totalSec = agenda[agenda.length - 1].end_offset_sec;
    remainingEl.textContent = fmtHMS(Math.max(0, Number(totalSec || 0) - Number(effectiveElapsedSec || 0)));
  }

  // current item
  const cur = computeCurrentItem(elapsedSec);
  const currentTitleMuted = document.getElementById("currentTitleMuted");
  const currentTitle = document.getElementById("currentTitle");
  const detailItemElapsed = document.getElementById("detailItemElapsed");
  const detailItemRemaining = document.getElementById("detailItemRemaining");

  if (!cur || elapsedSec === null) {
    currentTitleMuted.textContent = "";
    currentTitle.textContent = "";
    if (detailItemElapsed) detailItemElapsed.textContent = "--:--:--";
    if (detailItemRemaining) detailItemRemaining.textContent = "--:--:--";
  } else if (isScheduled) {
    currentTitleMuted.textContent = `Scheduled. Starts in ${fmtHMS(-elapsedSec)}. Next:`;
    currentTitle.textContent = cur.title;
    if (detailItemElapsed) detailItemElapsed.textContent = fmtHMS(0);
    if (detailItemRemaining) detailItemRemaining.textContent = fmtHMS(cur.duration_sec);
  } else {
    currentTitleMuted.textContent = "Currently in:";
    currentTitle.textContent = cur.title;

    const inItemSec = Math.max(0, Number(effectiveElapsedSec || 0) - cur.start_offset_sec);
    const leftSec = Math.max(0, cur.duration_sec - inItemSec);
    if (detailItemElapsed) detailItemElapsed.textContent = fmtHMS(inItemSec);
    if (detailItemRemaining) detailItemRemaining.textContent = fmtHMS(leftSec);
  }

  // agenda list + timeline
  if (!isScheduled && elapsedSec !== null && cur) maybeSetAgendaPulse(cur.idx, false);
  renderAgendaList(effectiveElapsedSec);
  if (!isScheduled && elapsedSec !== null && cur) maybeAutoScrollAgendaList(cur.idx);
  renderFocusedTimeline(effectiveElapsedSec);
  renderMasterTimeline(effectiveElapsedSec);
  // Detail timeline wants raw elapsed so it can stay empty until started.
  renderDetailTimeline(elapsedSec);
}

async function refreshAll() {
  if (refreshInFlight) {
    refreshQueued = true;
    return;
  }
  refreshInFlight = true;
  try {
    const data = await apiGet("/api/state");
    agenda = data.agenda || [];
    state = data;

    // If a new agenda was loaded (upload/sample/restore), reset the focus window
    // so the default can be re-computed from the new agenda length.
    const key = computeAgendaKey(agenda, data.filename, data.agenda_clock_base_sec);
    if (key !== lastAgendaKey) {
      lastAgendaKey = key;
      focus.startSec = null;
      focus.endSec = null;
      agendaListBuiltKey = null;
    }
    clearConnError();
    try {
      updateUIFromState();
    } catch (uiErr) {
      // Don't mislabel rendering bugs as a server disconnect.
      showClientError("UI render error", uiErr);
    }
  } catch (e) {
    noteConnError(e);
    // Keep last-known UI, but make the disconnect obvious
    const loaded = document.getElementById("loadedFile");
    if (loaded) loaded.textContent = "disconnected";
    const msg = document.getElementById("uploadMsg");
    if (msg && lastConnErrorMsg) msg.textContent = lastConnErrorMsg;
  } finally {
    refreshInFlight = false;
    if (refreshQueued) {
      refreshQueued = false;
      // coalesce multiple queued refreshes into one
      refreshAll();
    }
  }
}

function noteConnError(err) {
  const now = Date.now();
  if (now - lastConnErrorAt < 1500) return; // throttle
  lastConnErrorAt = now;
  const s = (err && err.message) ? String(err.message) : String(err || "");
  lastConnErrorMsg = "Server not reachable. Start it with `./.venv/bin/python main.py` (or set PORT)." + (s ? (" (" + s + ")") : "");
  const status = document.getElementById("status");
  if (status) status.textContent = "Disconnected";
}

function clearConnError() {
  lastConnErrorMsg = "";
}

// timeline scrub (drag to jump)
initJumpPrompt();
const followNowChk = document.getElementById("followNowChk");
if (followNowChk) {
  followNowChk.checked = true;
  followNowChk.addEventListener("change", () => {
    setFollowNowEnabled(!!followNowChk.checked);
    // On enable, immediately center on now.
    const elapsedSec = (state && state.elapsed_ms != null) ? (state.elapsed_ms / 1000.0) : null;
    const effective = (elapsedSec === null) ? 0 : Math.max(0, elapsedSec);
    followNowMaybeAdjust(effective);
    updateUIFromState();
  });
}

const fileInput = document.getElementById("fileInput");
if (fileInput) {
  fileInput.addEventListener("change", async () => {
    try {
      if (fileInput.files && fileInput.files[0]) {
        await uploadFile();
      }
    } catch (e) {
      showClientError("Upload failed", e);
    }
  });
}
initTimelineScrub();
// master timeline range selection (drag to focus) + click-to-jump
initMasterBrush();
initMasterHoverTooltip();
initFocusedHoverTooltip();
initDetailHoverTooltip();
// master range selection with handles

// poll state every 250ms for smooth timeline movement
setInterval(() => {
  refreshAll();
}, 250);

// refresh on resize so the timeline re-measures widths
window.addEventListener("resize", () => updateUIFromState());
</script>
</body>
</html>
"""


@app.get("/")
def index():
    return render_template_string(INDEX_HTML)


@app.get("/api/state")
def api_state():
    agenda = STATE.get("agenda") or []
    elapsed_ms = _compute_effective_elapsed_ms()
    base_sec = STATE.get("agenda_clock_base_sec")
    if not isinstance(base_sec, int):
        base_sec = None

    return jsonify({
        "agenda": agenda,
        "elapsed_ms": elapsed_ms,
        "paused": bool(STATE.get("paused")),
        "event_start_epoch_ms": STATE.get("event_start_epoch_ms"),
        "paused_accum_ms": int(STATE.get("paused_accum_ms") or 0),
        "filename": STATE.get("filename"),
        "agenda_clock_base_sec": base_sec,
    })


@app.get("/api/self_test")
def api_self_test():
    return jsonify(_run_self_tests())


@app.post("/api/reset")
def api_reset():
    STATE["agenda"] = []
    STATE["event_start_epoch_ms"] = None
    STATE["paused"] = False
    STATE["pause_epoch_ms"] = None
    STATE["paused_accum_ms"] = 0
    STATE["filename"] = None
    STATE["agenda_clock_base_sec"] = None
    _persist_clear_last_loaded()
    return jsonify({"ok": True})


@app.post("/api/load_sample")
def api_load_sample():
    agenda_path = os.path.join(os.path.dirname(__file__), "sample_agenda.csv")
    if not os.path.exists(agenda_path):
        return "Sample file sample_agenda.csv not found.", 404

    raw = open(agenda_path, "rb").read()
    columns, rows = _read_csv_bytes(raw)
    if not columns:
        return "Sample file is empty.", 400
    rows = _drop_fully_empty_rows(rows, columns)
    if not rows:
        return "Sample file is empty.", 400

    STATE["agenda_clock_base_sec"] = _compute_agenda_clock_base_sec(columns, rows)

    items = _load_agenda_from_rows(columns, rows)
    items = _anonymize_webinar_names(items)

    STATE["agenda"] = _serialize_agenda(items)
    STATE["filename"] = "sample_agenda.csv"
    _persist_set_last_loaded(STATE["agenda"], STATE["filename"])  # type: ignore[arg-type]
    return jsonify({"ok": True, "items": len(items)})


@app.post("/api/create_template_csv")
def api_create_template_csv():
    """Create (or overwrite) a simple CSV template in the app directory."""
    import csv

    path = os.path.join(os.path.dirname(__file__), "template_agenda.csv")
    rows = [
        {"Title": "Opening", "Duration": "5"},
        {"Title": "Introductions", "Duration": "10"},
        {"Title": "Main Topic", "Duration": "30"},
        {"Title": "Q&A", "Duration": "15"},
        {"Title": "Wrap-up", "Duration": "5"},
    ]

    try:
        with open(path, "w", encoding="utf-8", newline="") as f:
            w = csv.DictWriter(f, fieldnames=["Title", "Duration"])
            w.writeheader()
            for r in rows:
                w.writerow(r)
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

    return jsonify({"ok": True, "filename": "template_agenda.csv"})


@app.post("/api/upload")
def api_upload():
    if "file" not in request.files:
        return "No file provided", 400

    f = request.files["file"]
    if not f.filename:
        return "Empty filename", 400

    name = f.filename
    ext = os.path.splitext(name)[1].lower()

    raw = f.read()
    if not raw:
        return "Empty file", 400

    try:
        if ext == ".csv":
            columns, rows = _read_csv_bytes(raw)
        elif ext in (".xlsx", ".xls"):
            columns, rows = _read_xlsx_bytes(raw)
        else:
            return "Unsupported file type. Use CSV or XLSX.", 400
    except Exception as e:
        return f"Failed to read file: {e}", 400

    if not columns:
        return "Spreadsheet is empty.", 400

    rows = _drop_fully_empty_rows(rows, columns)
    if not rows:
        return "Spreadsheet is empty.", 400

    try:
      STATE["agenda_clock_base_sec"] = _compute_agenda_clock_base_sec(columns, rows)
      items = _load_agenda_from_rows(columns, rows)
    except Exception as e:
        return f"Failed to parse agenda: {e}", 400

    STATE["agenda"] = _serialize_agenda(items)
    STATE["filename"] = name
    _persist_set_last_loaded(STATE["agenda"], STATE["filename"])  # type: ignore[arg-type]
    # Keep clock state unchanged; user can reset if desired
    return jsonify({"ok": True, "items": len(items)})


@app.post("/api/start_now")
def api_start_now():
    STATE["event_start_epoch_ms"] = _now_epoch_ms()
    STATE["paused"] = False
    STATE["pause_epoch_ms"] = None
    STATE["paused_accum_ms"] = 0
    return jsonify({"ok": True})


@app.post("/api/toggle_pause")
def api_toggle_pause():
    if STATE.get("event_start_epoch_ms") is None:
        return jsonify({"ok": True, "paused": False, "note": "Not started yet."})

    if not STATE.get("paused"):
        # pause
        STATE["paused"] = True
        STATE["pause_epoch_ms"] = _now_epoch_ms()
        return jsonify({"ok": True, "paused": True})
    else:
        # resume
        pause_epoch = int(STATE.get("pause_epoch_ms") or _now_epoch_ms())
        STATE["paused"] = False
        STATE["pause_epoch_ms"] = None
        # accumulate paused duration
        delta = _now_epoch_ms() - pause_epoch
        STATE["paused_accum_ms"] = int(STATE.get("paused_accum_ms") or 0) + max(0, delta)
        return jsonify({"ok": True, "paused": False})


@app.post("/api/jump_to")
def api_jump_to():
    data = request.get_json(force=True, silent=True) or {}
    idx = data.get("idx")
    if idx is None:
        return "Missing idx", 400

    agenda = STATE.get("agenda") or []
    if not agenda:
        return "No agenda loaded", 400

    try:
        idx = int(idx)
    except Exception:
        return "idx must be int", 400

    if idx < 0 or idx >= len(agenda):
        return "idx out of range", 400

    # Jump by setting event_start such that elapsed = item.start_offset
    item = agenda[idx]
    target_elapsed_ms = int(item["start_offset_sec"] * 1000)

    # If not started, start now then shift back
    now_ms = _now_epoch_ms()
    STATE["event_start_epoch_ms"] = now_ms - target_elapsed_ms
    STATE["paused"] = False
    STATE["pause_epoch_ms"] = None
    STATE["paused_accum_ms"] = 0
    return jsonify({"ok": True})


@app.post("/api/jump_to_time")
def api_jump_to_time():
    data = request.get_json(force=True, silent=True) or {}
    offset_sec = data.get("offset_sec")
    if offset_sec is None:
        return "Missing offset_sec", 400

    agenda = STATE.get("agenda") or []
    if not agenda:
        return "No agenda loaded", 400

    try:
        offset_sec = float(offset_sec)
    except Exception:
        return "offset_sec must be a number", 400

    total_sec = float(agenda[-1]["end_offset_sec"])
    offset_sec = max(0.0, min(total_sec, offset_sec))

    now_ms = _now_epoch_ms()
    STATE["event_start_epoch_ms"] = now_ms - int(offset_sec * 1000)
    STATE["paused"] = False
    STATE["pause_epoch_ms"] = None
    STATE["paused_accum_ms"] = 0
    return jsonify({"ok": True})


if __name__ == "__main__":
    # Local dev
    host = "127.0.0.1"
    port = int(os.environ.get("PORT", "5000"))
    debug = True

    # Self-test mode (runs checks and exits)
    self_test = os.environ.get("SELF_TEST", "0").strip() in {"1", "true", "True", "yes", "Yes"}
    if self_test:
        report = _run_self_tests()
        print(json.dumps(report, indent=2))
        raise SystemExit(0 if report.get("ok") else 2)

    # Try to free the port (dev QoL) so you don't have to hunt old servers.
    # Only runs in the reloader parent (debug mode runs twice).
    auto_free_port = os.environ.get("AUTO_FREE_PORT", "1").strip() not in {"0", "false", "False", "no", "No"}
    is_reloader_child = os.environ.get("WERKZEUG_RUN_MAIN") == "true"
    if auto_free_port and (not debug or not is_reloader_child) and port == 5000:
        if _port_is_in_use(port):
            ok = _try_free_local_port(port)
            if not ok and _port_is_in_use(port):
                print(f"Port {port} is already in use. Set a different port: PORT=5001 ./.venv/bin/python main.py")
                raise SystemExit(1)

    # Auto-open browser on launch (disable by setting AUTO_OPEN=0)
    auto_open = os.environ.get("AUTO_OPEN", "1").strip() not in {"0", "false", "False", "no", "No"}
    if auto_open:
        # In debug mode, Flask's reloader runs twice; only open in the reloader child.
        should_open = (not debug) or (os.environ.get("WERKZEUG_RUN_MAIN") == "true")
        if should_open:
            url = f"http://{host}:{port}"
            threading.Timer(0.8, lambda: webbrowser.open(url, new=2)).start()

    app.run(host=host, port=port, debug=debug)