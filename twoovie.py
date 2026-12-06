#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
twoovie - a foobar2000-style instant file search tool.

Target platform : Windows 7 SP1 + Python 3.8.x (also runs on Linux/macOS).
Dependencies    : NONE beyond the Python standard library (Tkinter is
                  bundled with the official python.org Windows installer --
                  make sure "tcl/tk and IDLE" was ticked during install).

How it works
------------
* "Folders" menu: add a folder or drive (subfolders included, recursive)
  and give it a display name. Every indexed folder shows up in the menu
  with its current file count. Scans are manual and run in a background
  thread (non-blocking, progress in the status bar, Stop available).
* The index is cached to disk next to the program, so the next start is
  instant. Rescan by hand whenever a folder changed (roughly once a week).
* Each search tab has ONE filter line directly above the results list
  (with a [+] button on its right that opens another tab). Results update
  while you type and match against file name AND full path, so "blob"
  finds C:\\blobfolder\\somefile.bla. A finished scan does NOT refresh
  existing results until you change the tab's search input.
* Tabs work like browser tabs: title derived from the search text, an [x]
  close button inside the tab, Ctrl+T opens a new one, Ctrl+Tab /
  Ctrl+Shift+Tab cycle forward/backward. Tabs are saved across sessions.
* Double-click a row -> open the file with its associated program.
* Double-click the Path column -> open Explorer with the file selected.
* Right-click: copy file names / names with paths, Windows Properties
  dialog, reveal in Explorer, delete to Recycle Bin.
* Click a column header to sort: ascending -> descending -> neutral
  (three-state). The active header shows an up/down arrow. Size sorts
  numerically ("1 GB" > "9 MB"), never alphanumerically.

Run it with:   python twoovie.py
"""

import calendar
import os
import queue
import re
import subprocess
import sys
import threading
import time
import tkinter as tk

from bisect import bisect_left
from datetime import datetime, timedelta
from tkinter import filedialog, messagebox, simpledialog, ttk
from tkinter import font as tkfont

APP_TITLE = "twoovie"
APP_VERSION = "1.0"
SELECT_CONFIRM = 20000   # ask before loading more rows than this at once
CHUNK = 2000             # rows appended per lazy-load step (no hard cap)
OPEN_CONFIRM = 20        # ask before opening more files than this

IS_WIN = (sys.platform == "win32")


def _writable_dir():
    """Directory for the settings/index files: next to the program if that
    is writable (e.g. the EXE's folder), otherwise the user's home."""
    if getattr(sys, "frozen", False):
        base = os.path.dirname(os.path.abspath(sys.executable))
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    if os.access(base, os.W_OK):
        return base
    return os.path.expanduser("~")


_BASE_DIR = _writable_dir()
SETTINGS_FILE = os.path.join(_BASE_DIR, "twoovie_settings.json")
DEFAULT_CACHE = os.path.join(_BASE_DIR, "twoovie_index.json")

if IS_WIN:
    import ctypes
    from ctypes import wintypes

    # Private DLL handles, so the argtypes below affect nobody else.
    _shell32 = ctypes.WinDLL("shell32")
    _ole32 = ctypes.WinDLL("ole32")
    _user32 = ctypes.WinDLL("user32")

    _ole32.CoInitializeEx.argtypes = [ctypes.c_void_p, wintypes.DWORD]

    _shell32.SHParseDisplayName.restype = ctypes.c_long
    _shell32.SHParseDisplayName.argtypes = [
        ctypes.c_wchar_p, ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p),
        wintypes.ULONG, ctypes.POINTER(wintypes.ULONG)]
    _shell32.ILFree.restype = None
    _shell32.ILFree.argtypes = [ctypes.c_void_p]
    _shell32.SHOpenFolderAndSelectItems.restype = ctypes.c_long
    _shell32.SHOpenFolderAndSelectItems.argtypes = [
        ctypes.c_void_p, wintypes.UINT, ctypes.c_void_p, wintypes.DWORD]
    _shell32.SHFileOperationW.argtypes = [ctypes.c_void_p]
    _shell32.SHObjectProperties.restype = wintypes.BOOL
    _shell32.SHObjectProperties.argtypes = [
        wintypes.HWND, wintypes.DWORD, ctypes.c_wchar_p, ctypes.c_wchar_p]

    def _com_init():
        """Shell calls need COM on the thread that makes them."""
        _ole32.CoInitializeEx(None, 0x2 | 0x4)   # STA, no OLE1 DDE
else:
    def _com_init():
        pass


# ---------------------------------------------------------------------------
# Sorting / formatting helpers
# ---------------------------------------------------------------------------

_NUM_RE = re.compile(r"(\d+)")


def natural_key(s):
    """Sort key giving natural order: 'file2' before 'file10'."""
    parts = _NUM_RE.split(str(s))
    out = []
    for p in parts:
        if not p:
            continue
        if p.isdigit():
            out.append((1, int(p), ""))
        else:
            out.append((0, 0, p.lower()))
    return out


def fmt_size(n):
    """Human-readable B/KB/MB/GB/TB, switching at 1024. One decimal place
    below 10 (e.g. '9.4 MB'), but a trailing '.0' is left out ('12 MB')."""
    step = float(n)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        # 1023.5 would be shown as "1024": use the next unit instead
        if step < (1024.0 if unit == "B" else 1023.5) or unit == "TB":
            if unit == "B":
                return "%d B" % int(step)
            if step >= 10:
                return "%d %s" % (round(step), unit)
            s = "%.1f %s" % (step, unit)
            return s.replace(".0 ", " ", 1)
        step /= 1024.0
    return "%d B" % n


def fmt_date(ts):
    try:
        return datetime.fromtimestamp(ts).strftime("%Y-%m-%d")
    except (OSError, OverflowError, ValueError):
        return "?"


def fmt_count(n):
    return "{:,}".format(n)


def fmt_age(ts):
    """Short time since `ts`: '3d ago', else hours, else minutes."""
    if not ts:
        return "never"
    s = max(0, time.time() - ts)
    for unit, secs in (("d", 86400), ("h", 3600), ("m", 60)):
        if s >= secs:
            return "%d%s ago" % (s // secs, unit)
    return "just now"


def pad_columns(rows, measure, gap=24, right=()):
    """Join the cells of each row into one string, padded with spaces so the
    columns line up in a proportional font (Tk menus have no tab stops).
    `measure(text)` returns pixels; columns listed in `right` are
    right-aligned. Accurate to about half a space width."""
    if not rows:
        return []
    space = float(max(1, measure(" ")))
    out = [""] * len(rows)
    start = 0                                  # pixel position of column
    for col in range(len(rows[0])):
        widths = [measure(r[col]) for r in rows]
        wmax = max(widths)
        for i, r in enumerate(rows):
            x = start + (wmax - widths[i] if col in right else 0)
            n = int(round((x - measure(out[i])) / space))
            out[i] += " " * max(0, n) + r[col]
        start += wmax + gap
    return out


# ---------------------------------------------------------------------------
# Tiny JSON persistence (settings + optional index cache).
# JSON avoids any dependency on sqlite3 being compiled into old Python builds.
# ---------------------------------------------------------------------------

def load_json(path):
    try:
        import json
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def save_json(path, obj):
    try:
        import json
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(obj, f, separators=(",", ":"))
        os.replace(tmp, path)
        return True
    except Exception:
        return False


# ---------------------------------------------------------------------------
# The file index (built by a background scan thread)
# ---------------------------------------------------------------------------

def under_any_root(dirpath_norm, roots_norm):
    """True if dirpath_norm equals one of roots_norm or lies below it."""
    for r in roots_norm:
        if dirpath_norm == r:
            return True
        prefix = r if r.endswith(os.sep) else r + os.sep
        if dirpath_norm.startswith(prefix):
            return True
    return False


def check_entry(e):
    """Index entry from the cache file; raises if it is damaged."""
    name_l, dirpath, ext, mtime, size, name = e
    if not (isinstance(name_l, str) and isinstance(dirpath, str)
            and isinstance(ext, str) and isinstance(name, str)
            and isinstance(mtime, (int, float))
            and isinstance(size, (int, float))):
        raise ValueError("damaged index entry")
    return tuple(e)


def outermost(roots):
    """The roots without those lying inside another one (or repeated)."""
    norm = [os.path.normcase(r) for r in roots]
    return [r for i, r in enumerate(roots)
            if norm[i] not in norm[:i]
            and not under_any_root(norm[i], [n for n in norm if n != norm[i]])]


JUNCTION_TAG = 0xA0000003          # IO_REPARSE_TAG_MOUNT_POINT


def is_junction(entry):
    """Windows junction? Python 3.8 reports these as ordinary folders."""
    st = entry.stat(follow_symlinks=False)      # free on Windows
    return getattr(st, "st_reparse_tag", 0) == JUNCTION_TAG


def reachable(root):
    """Can this folder be listed right now (drive / share connected)?"""
    try:
        with os.scandir(root) as it:
            next(it, None)
        return True
    except OSError:
        return False


class FileIndex(object):
    """In-memory sequence of tuples:
        (name_lower, dirpath, ext_lower, mtime, size, name_display)
    Tuples keep memory low even for millions of files.
    """

    def __init__(self):
        self._lock = threading.Lock()
        self._entries = []
        self._scanning = False
        self._save_lock = threading.Lock()   # one cache write at a time
        self.stopped = False       # the last scan was stopped by the user
        self.completed = []        # roots the last scan finished
        self.unreachable = []      # roots it could not read (entries kept)
        self._removals = []        # removals made while a scan is running
        self.ignored = frozenset() # normcase paths the scan never enters
        self.progress = {"current": "", "count": 0, "done": True}
        self.last_roots = []
        self.last_scan_time = None
        self.last_error = None
        self.cache_path = DEFAULT_CACHE
        self.cache_enabled = True

    # -- accessors ------------------------------------------------------

    @property
    def count(self):
        with self._lock:
            return len(self._entries)

    def is_scanning(self):
        return self._scanning

    def snapshot(self):
        """The live list, not a copy. Safe to iterate only because writers
        REPLACE self._entries and never change it in place."""
        with self._lock:
            return self._entries

    def remove_under(self, roots):
        """Drop every entry inside the given roots (folder removal)."""
        roots_norm = [os.path.normcase(r) for r in roots]
        self._remove(lambda entries: [
            e for e in entries
            if not under_any_root(os.path.normcase(e[1]), roots_norm)])

    def remove_files(self, paths):
        """Drop single files from the index."""
        gone = set(os.path.normcase(p) for p in paths)
        self._remove(lambda entries: [
            e for e in entries
            if os.path.normcase(full_path(e)) not in gone])

    def clear(self):
        self._remove(lambda entries: [])
        self.last_scan_time = None

    def _remove(self, removal):
        """Apply `removal(entries) -> entries` now, and again to the result
        of a running scan, which started from the list before it."""
        with self._lock:
            self._entries = removal(self._entries)
            if self._scanning:
                self._removals.append(removal)

    def stats_for_roots(self, roots):
        """(number of indexed files, total bytes) under each root."""
        roots_norm = [os.path.normcase(r) for r in roots]
        counts = dict.fromkeys(roots, 0)
        sizes = dict.fromkeys(roots, 0)
        folders = {}                       # dirpath -> [files, bytes]
        for e in self.snapshot():
            f = folders.get(e[1])
            if f is None:
                f = folders[e[1]] = [0, 0]
            f[0] += 1
            f[1] += e[4]
        for dirpath, (n, size) in folders.items():
            nd = os.path.normcase(dirpath)
            for r, rn in zip(roots, roots_norm):
                if under_any_root(nd, (rn,)):
                    counts[r] += n
                    sizes[r] += size
        return dict((r, (counts[r], sizes[r])) for r in roots)

    # -- scanning -------------------------------------------------------

    def start_scan(self, roots, recursive=True, follow_links=False,
                   excludes=(), stop_flag=None, on_done=None):
        if self._scanning or not roots:
            return False
        with self._lock:
            self._scanning = True
            self._removals = []
        self.last_roots = list(roots)
        self.last_error = None
        self.progress = {"current": "starting...", "count": 0, "done": False}

        def _wrapped(count, err):
            # Auto-save the index cache once the scan finished (worker
            # thread -- file IO here is safe, GUI updates are in on_done).
            try:
                if err is None and self.cache_path and self.cache_enabled:
                    self.save_cache(self.cache_path)
            except Exception:
                pass
            if on_done:
                on_done(count, err)

        th = threading.Thread(
            target=self._scan_worker,
            args=(list(roots), recursive, follow_links,
                  tuple(e.lower() for e in excludes), stop_flag, _wrapped),
            daemon=True)
        th.start()
        return True

    def _scan_worker(self, roots, recursive, follow_links, excludes,
                     stop_flag, on_done):
        # Merge into the existing index so folders scanned at different
        # times are all kept; a re-scan of a folder replaces that folder's
        # entries INCLUDING everything in its subfolders. Old entries are
        # only given up for a folder that was actually scanned: not if it
        # is unreachable (unplugged drive, offline share) or the scan was
        # stopped before finishing it.
        completed, unreachable = [], []
        shown = 0
        t_update = time.time()

        def stopped():
            return bool(stop_flag and stop_flag.value)

        try:
            roots = outermost(roots)
            with self._lock:
                old = self._entries
            roots_norm = [os.path.normcase(r) for r in roots]
            entries, previous = [], [[] for _ in roots]
            for e in old:
                nd = os.path.normcase(e[1])
                for i, rn in enumerate(roots_norm):
                    if under_any_root(nd, (rn,)):
                        previous[i].append(e)
                        break
                else:
                    entries.append(e)
            del old
            for root, before in zip(roots, previous):
                if stopped():
                    entries.extend(before)
                    continue
                if not reachable(root):
                    unreachable.append(root)
                    entries.extend(before)
                    continue
                walker = (self._walk(root, follow_links, excludes, stop_flag,
                                     self.ignored)
                          if recursive else self._walk_flat(root))
                found = []
                for dirpath, filename, size, mtime in walker:
                    dot = filename.rfind(".")
                    ext = filename[dot + 1:].lower() if dot > 0 else ""
                    found.append((filename.lower(), dirpath, ext, mtime, size,
                                  filename))
                    shown += 1
                    now = time.time()
                    if now - t_update >= 0.5:
                        t_update = now
                        self.progress = {"current": dirpath, "count": shown,
                                         "done": False}
                        if stopped():
                            break
                if not reachable(root):          # lost during the scan
                    unreachable.append(root)
                    entries.extend(before)
                elif stopped():
                    # keep the old list; a first scan keeps what it found
                    entries.extend(before or found)
                else:
                    completed.append(root)
                    entries.extend(found)
            with self._lock:
                for removal in self._removals:
                    entries = removal(entries)
                self._entries = entries
                self.stopped = stopped()
                self.completed, self.unreachable = completed, unreachable
                self._scanning = False
            if completed and entries:
                self.last_scan_time = time.time()
            self.progress = {"current": "", "count": len(entries),
                             "done": True}
        except Exception as exc:                     # safety net
            self.last_error = str(exc)
            self.progress = {"current": "ERROR: %s" % exc, "count": shown,
                             "done": True}
        finally:
            self._scanning = False
            if on_done:
                try:
                    on_done(len(self._entries), self.last_error)
                except Exception:
                    pass

    @staticmethod
    def _walk(root, follow_links, excludes, stop_flag=None, ignored=()):
        """Iterative os.scandir walk (fast, no recursion limit).

        Symlinked files are never indexed. Symlinked folders and
        junctions are never descended into unless
        `follow_links` is on; even then, a realpath set guards against
        loops (e.g. C:\\Music\\shortcut -> C:\\Music), which matters on
        Windows where junctions are common.
        """
        stack = [root]
        pop, append = stack.pop, stack.append
        join = os.path.join
        scandir = os.scandir
        excl = set(excludes)
        visited = set()
        try:
            visited.add(os.path.realpath(root))
        except OSError:
            pass
        while stack:
            if stop_flag and stop_flag.value:
                return
            d = pop()
            if ignored and os.path.normcase(d) in ignored:
                continue
            try:
                it = scandir(d)
            except OSError:
                continue
            dirs, files = [], []
            try:
                with it:
                    for de in it:
                        try:
                            if de.is_dir(follow_symlinks=False):
                                link = IS_WIN and is_junction(de)
                                if (de.name.lower() not in excl
                                        and (follow_links or not link)):
                                    dirs.append((join(d, de.name), link))
                            elif de.is_dir(follow_symlinks=True):
                                # a symlink or junction pointing at a dir
                                if follow_links and de.name.lower() not in excl:
                                    dirs.append((join(d, de.name), True))
                            elif de.is_file(follow_symlinks=False):
                                files.append(de)
                        except OSError:
                            continue
            except OSError:     # folder vanished / network hiccup
                pass
            for de in files:
                try:
                    st = de.stat(follow_symlinks=False)
                    yield d, de.name, st.st_size, st.st_mtime
                except OSError:
                    continue
            for path, is_link in dirs:
                if is_link:
                    try:
                        rp = os.path.realpath(path)
                    except OSError:
                        continue
                    if rp in visited:
                        continue
                    visited.add(rp)
                append(path)

    @staticmethod
    def _walk_flat(root):
        try:
            it = os.scandir(root)
        except OSError:
            return
        with it:
            for de in it:
                try:
                    if de.is_file(follow_symlinks=False):
                        st = de.stat(follow_symlinks=False)
                        yield root, de.name, st.st_size, st.st_mtime
                except OSError:
                    continue

    # -- persistence ----------------------------------------------------

    def save_cache(self, path):
        data = {"version": 2,
                "roots": self.last_roots,
                "saved": datetime.now().isoformat(timespec="seconds"),
                "scanned": self.last_scan_time,
                "entries": self.snapshot()}
        with self._save_lock:
            return save_json(path, data)

    def load_cache(self, path):
        data = load_json(path)
        if not data or "entries" not in data:
            return 0
        try:
            good = []
            for e in data["entries"]:
                try:
                    good.append(check_entry(e))
                except (ValueError, TypeError):
                    pass                       # skip only the damaged one
            with self._lock:
                self._entries = good
            self.last_roots = data.get("roots", [])
            scanned = data.get("scanned")
            if isinstance(scanned, (int, float)):
                self.last_scan_time = scanned
            return len(self._entries)
        except Exception:
            return 0


# ---------------------------------------------------------------------------
# Query parsing (foobar2000-like quick search syntax)
# ---------------------------------------------------------------------------

SIZE_UNITS = {"b": 1, "kb": 1024, "mb": 1024 ** 2, "gb": 1024 ** 3,
              "tb": 1024 ** 4}

_OP = r"(>=|<=|=>|=<|>|<|=)"
_SIZE_RE = re.compile(r"^%s\s*(\d+(?:[.,]\d+)?)\s*"
                      r"(b|kb|mb|gb|tb)\s*$" % _OP, re.I)
_DATE_RE = re.compile(r"^%s\s*(\d{4})"
                      r"(?:-(\d{1,2})(?:-(\d{1,2}))?)?"
                      r"(?:[ T](\d{1,2}):(\d{2}))?$" % _OP)
_EXT_RE = re.compile(r"^ext[:=](.+)$", re.I)


def parse_token(tok):
    """Classify one token -> (kind, value).

    kinds: 'word' substring | 'glob' wildcard | 'size' (op,bytes)
           'date' (op,ts)   | 'ext' set-of-extensions
    """
    m = _EXT_RE.match(tok)
    if m:
        exts = {e.lstrip(".").lower()
                for e in re.split(r"[,\s]+", m.group(1).strip()) if e}
        return ("ext", exts)

    # Date first: a bare number without a size unit (">2020") means a date.
    m = _DATE_RE.match(tok)
    if m:
        op = m.group(1).replace("=>", ">=").replace("=<", "<=")
        return ("date", (op,) + date_period(*m.groups()[1:]))

    m = _SIZE_RE.match(tok)
    if m:
        op = m.group(1).replace("=>", ">=").replace("=<", "<=")
        num = float(m.group(2).replace(",", "."))
        unit = m.group(3).lower()
        return ("size", (op, int(num * SIZE_UNITS.get(unit, 1))))

    if "*" in tok or "?" in tok:
        return ("glob", tok.lower())

    return ("word", tok.lower())


def date_period(y, mo, d, hh, mm):
    """(start, end) timestamps of the year, month, day or minute written;
    end is exclusive. Out-of-range parts are clamped (04-31 -> 04-30)."""
    y = max(1, min(int(y), 9998))
    month = max(1, min(int(mo or 1), 12))
    day = max(1, min(int(d or 1), calendar.monthrange(y, month)[1]))
    start = datetime(y, month, day, min(int(hh or 0), 23),
                     min(int(mm or 0), 59))
    if hh is not None:
        end = start + timedelta(minutes=1)
    elif d:
        end = start + timedelta(days=1)
    elif mo:
        end = start + timedelta(days=calendar.monthrange(y, month)[1])
    else:
        end = datetime(y + 1, 1, 1)
    return _timestamp(start), _timestamp(end)


def _timestamp(dt):
    try:
        return dt.timestamp()
    except (OSError, OverflowError, ValueError):   # Windows: before 1970
        return 0 if dt.year < 1970 else float("inf")


def compile_glob(pattern):
    """Turn a wildcard token into a match function.

    A token starting or ending with '*' is anchored to the whole string
    ('*.mp3' = ends with .mp3). Wildcards only INSIDE the token ('t*st')
    match anywhere, like a plain word, but never across a folder separator.
    """
    anchored = pattern.startswith("*") or pattern.endswith("*")
    any_char = "." if anchored else r"[^\\/]"
    body = "".join(any_char + "*" if c == "*" else
                   any_char if c == "?" else re.escape(c)
                   for c in pattern)
    if anchored:
        return re.compile(r"(?s)(?:%s)\Z" % body).match
    return re.compile(body).search


class Query(object):
    """Parsed query; empty query matches everything."""

    __slots__ = ("raw", "words", "globs", "sizes", "dates", "exts", "nots",
                 "empty")

    def __init__(self, text):
        self.raw = text
        self.words, self.globs = [], []
        self.sizes, self.dates = [], []
        self.exts = set()
        self.nots = []             # queries from '/term': must NOT match
        # Split on whitespace, honouring "double quoted" phrases only.
        # Apostrophes and # are ordinary characters (the old app broke on
        # them); a stray quote is ignored.
        for tok in re.findall(r'/?"[^"]*"|\S+', text):
            if tok.startswith("/"):
                excluded = Query(tok[1:])
                if not excluded.empty:
                    self.nots.append(excluded)
                continue
            tok = tok.strip('"')
            if not tok:
                continue
            kind, val = parse_token(tok)
            if kind == "word":
                self.words.append(val)
            elif kind == "glob":
                self.globs.append(compile_glob(val))
            elif kind == "size":
                self.sizes.append(val)
            elif kind == "date":
                self.dates.append(val)
            else:
                self.exts |= val
        self.empty = not (self.words or self.globs or self.sizes
                          or self.dates or self.exts or self.nots)

    def matches(self, name_l, path_l, ext, size, mtime):
        for q in self.nots:
            if q.matches(name_l, path_l, ext, size, mtime):
                return False
        for w in self.words:
            if w not in name_l and w not in path_l:
                return False
        for g in self.globs:
            if not (g(name_l) or g(path_l)):
                return False
        if self.exts and ext not in self.exts:
            return False
        for op, lim in self.sizes:
            if op == ">" and not size > lim:
                return False
            if op == ">=" and not size >= lim:
                return False
            if op == "<" and not size < lim:
                return False
            if op == "<=" and not size <= lim:
                return False
            if op == "=" and size != lim:
                return False
        for op, start, end in self.dates:
            if op == ">" and not mtime >= end:
                return False
            if op == ">=" and not mtime >= start:
                return False
            if op == "<" and not mtime < start:
                return False
            if op == "<=" and not mtime < end:
                return False
            if op == "=" and not start <= mtime < end:
                return False
        return True


# ---------------------------------------------------------------------------
# Shell actions (open file / reveal in Explorer)
# ---------------------------------------------------------------------------

def full_path(entry):
    """entry = (name_l, dirpath, ext, mtime, size, name)"""
    d = entry[1]
    if d.endswith(("\\", "/")):
        return d + entry[5]
    return d + os.sep + entry[5]


def _missing(path):
    if os.path.exists(path):
        return None
    return "File not found (moved, deleted or drive not available):\n%s" % path


def open_file(path):
    """May block (sleeping disk): call it from a worker thread."""
    try:
        err = _missing(path)
        if err:
            return err
        if IS_WIN:
            _com_init()
            os.startfile(path)          # noqa: Windows only
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path], stdout=subprocess.DEVNULL,
                             stderr=subprocess.DEVNULL)
        return None
    except Exception as exc:
        return str(exc)


def reveal_in_explorer(path):
    """Open an Explorer window with the file selected (Windows).
    May block: call it from a worker thread."""
    try:
        err = _missing(path)
        if err:
            return err
        if IS_WIN:
            path = os.path.normpath(path)
            _com_init()
            pidl = ctypes.c_void_p()
            if _shell32.SHParseDisplayName(path, None, ctypes.byref(pidl),
                                           0, None) == 0:
                hr = _shell32.SHOpenFolderAndSelectItems(pidl, 0, None, 0)
                _shell32.ILFree(pidl)
                if hr == 0:
                    return None
            # Fallback. One command string: a list would escape the quotes.
            subprocess.Popen('explorer /select,"%s"' % path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", "-R", path])
        else:
            subprocess.Popen(["xdg-open", os.path.dirname(path) or "."])
        return None
    except Exception as exc:
        return str(exc)


def show_properties(path, report):
    """Open the standard Windows file properties dialog.

    It runs on its own thread, which keeps pumping window messages so the
    dialog stays alive and the main window never waits for the disk.
    `report(message)` is called (from that thread) on failure.
    """
    if not IS_WIN:
        report("The Properties dialog is only available on Windows.")
        return

    def run():
        try:
            err = _missing(path)
            if err:
                report(err)
                return
            _com_init()
            # 2 = SHOP_FILEPATH
            if not _shell32.SHObjectProperties(None, 2,
                                               os.path.normpath(path), None):
                report("Could not open the properties of:\n%s" % path)
                return
            msg = wintypes.MSG()
            while _user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
                _user32.TranslateMessage(ctypes.byref(msg))
                _user32.DispatchMessageW(ctypes.byref(msg))
        except Exception as exc:
            report(str(exc))

    threading.Thread(target=run, daemon=True).start()


def _recycle_bin_refusal(path):
    """Why Windows would NOT keep this file in the Recycle Bin (it would
    delete it for good instead), or None if the bin will take it."""
    import winreg
    if len(path) >= 260:
        return "path is too long for the Recycle Bin"
    drive = os.path.splitdrive(path)[0] + "\\"
    kernel32 = ctypes.WinDLL("kernel32")
    if kernel32.GetDriveTypeW(drive) != 3:          # 3 = local fixed disk
        return "network or removable drive, no Recycle Bin"

    explorer = r"Software\Microsoft\Windows\CurrentVersion"

    def reg(root, key, value):
        try:
            with winreg.OpenKey(root, explorer + key) as k:
                return winreg.QueryValueEx(k, value)[0]
        except FileNotFoundError:
            return None

    for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        if reg(root, r"\Policies\Explorer", "NoRecycleFiles"):
            return "the Recycle Bin is disabled by a system policy"
    buf = ctypes.create_unicode_buffer(64)
    if not kernel32.GetVolumeNameForVolumeMountPointW(drive, buf, len(buf)):
        return "cannot check the Recycle Bin of this drive"
    guid = buf.value[buf.value.index("{"):].rstrip("\\")
    key = r"\Explorer\BitBucket\Volume" + "\\" + guid
    if reg(winreg.HKEY_CURRENT_USER, key, "NukeOnDelete"):
        return "the Recycle Bin is switched off for this drive"
    max_mb = reg(winreg.HKEY_CURRENT_USER, key, "MaxCapacity")
    if max_mb is not None and os.path.getsize(path) > max_mb * 1024 * 1024:
        return "file is larger than the Recycle Bin of this drive"
    return None


def delete_to_trash(path):
    """Move one file to the Recycle Bin. NEVER deletes permanently: if the
    bin can't take the file, it stays where it is.
    Returns None on success, else the reason. Call from a worker thread."""
    try:
        err = _missing(path)
        if err:
            return "file not found"
        if not IS_WIN:
            if subprocess.call(["gio", "trash", "--", path]) != 0:
                return "could not move it to the trash"
            return None

        path = os.path.abspath(path)
        why = _recycle_bin_refusal(path)
        if why:
            return why

        class SHFILEOPSTRUCTW(ctypes.Structure):
            if ctypes.sizeof(ctypes.c_void_p) == 4:
                _pack_ = 1                       # as in shellapi.h
            _fields_ = [("hwnd", wintypes.HWND),
                        ("wFunc", wintypes.UINT),
                        ("pFrom", ctypes.c_void_p),
                        ("pTo", ctypes.c_void_p),
                        ("fFlags", wintypes.WORD),
                        ("fAnyOperationsAborted", wintypes.BOOL),
                        ("hNameMappings", ctypes.c_void_p),
                        ("lpszProgressTitle", ctypes.c_wchar_p)]

        names = ctypes.create_unicode_buffer(path + "\0")  # double NUL
        op = SHFILEOPSTRUCTW()
        op.wFunc = 3                                       # FO_DELETE
        op.pFrom = ctypes.addressof(names)
        # ALLOWUNDO (= Recycle Bin) | NOCONFIRMATION (we already asked)
        # | NOERRORUI | WANTNUKEWARNING (last safety net: Windows asks
        # before it would ever delete permanently)
        op.fFlags = 0x0040 | 0x0010 | 0x0400 | 0x4000
        _com_init()
        rc = _shell32.SHFileOperationW(ctypes.byref(op))
        if rc or op.fAnyOperationsAborted or os.path.exists(path):
            return "Windows could not move it to the Recycle Bin"
        return None
    except Exception as exc:
        return str(exc)


def copy_to_clipboard(widget, text):
    try:
        widget.clipboard_clear()
        widget.clipboard_append(text)
    except Exception:
        pass


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------

COLUMNS = ("name", "path", "type", "size", "date")
HEADERS = {"name": "Name", "path": "Path", "type": "Type",
           "size": "Size", "date": "Date"}
SORT_KEYS = {
    "name": lambda e: natural_key(e[5]),
    "path": lambda e: natural_key(e[1].lower()),
    "type": lambda e: (e[2], natural_key(e[5])),
    "size": lambda e: e[4],                     # raw bytes: numeric sort
    "date": lambda e: e[3],
}
COL_VALUE = {
    "name": lambda e: e[5],
    "path": lambda e: e[1],
    "type": lambda e: e[2] or "(none)",
    "size": lambda e: fmt_size(e[4]),
    "date": lambda e: fmt_date(e[3]),
}


# Type filter buttons: (key, button symbol, extensions). BMP symbols only:
# the Tk shipped with Python 3.8 cannot display emojis reliably.
TYPE_FILTERS = (
    ("image", "\u2b1a",
     "jpg jpeg png gif bmp webp avif tiff tif"),
    ("video", "\u25b6",
     "mp4 mkv avi ogm wmv mpeg mpg mov vob webm rm part"),
    ("audio", "\u266a",
     "mp3 flac wav aac m4a m4b ogg wma ac3 aiff"),
    ("document", "B",
     "docx doc pdf txt odt rtf azw3 mobi cbz cbr djvu epub"),
    ("archive", "\u25a4",
     "zip rar 7z tar gz"),
)


def type_extensions(keys):
    """All extensions of the given TYPE_FILTERS keys (empty = no filter)."""
    return set(ext for key, _sym, exts in TYPE_FILTERS if key in keys
               for ext in exts.split())


SUBTITLE_EXTS = frozenset("srt vtt ass ssa sub".split())
SUBS_KEY, SUBS_SYMBOL = "subs", "\u241a"


def with_subtitles(entries):
    """The video files that have a subtitle file in the same folder named
    'name.srt' or 'name.<anything>.srt' (likewise .vtt .ass .ssa .sub)."""
    subs = {}                              # folder -> subtitle names, sorted
    for e in entries:
        if e[2] in SUBTITLE_EXTS:
            subs.setdefault(e[1], []).append(e[0])
    for names in subs.values():
        names.sort()
    videos = type_extensions(("video",))
    out = []
    for e in entries:
        if e[2] not in videos or e[1] not in subs:
            continue
        prefix = e[0][:-len(e[2])]          # file name including the period
        names = subs[e[1]]
        i = bisect_left(names, prefix)
        if i < len(names) and names[i].startswith(prefix):
            out.append(e)
    return out


def mpcpl_text(selected, index_entries):
    """MPC-HC playlist of the selected entries, in their order. Subtitle
    files found in the index next to an entry named 'name.mp4' ('name.srt',
    'name.<x>.srt') are listed with videos; selected subtitle files do not
    become playlist items themselves."""
    videos = type_extensions(("video",))
    folders = set(e[1] for e in selected if e[2] in videos)
    subs = {}
    for e in index_entries:
        if e[2] in SUBTITLE_EXTS and e[1] in folders:
            subs.setdefault(e[1], []).append(e)
    lines = ["MPCPLAYLIST"]
    n = 0
    for e in selected:
        if e[2] in SUBTITLE_EXTS:
            continue
        n += 1
        lines.append("%d,type,0" % n)
        lines.append("%d,filename,%s" % (n, full_path(e)))
        if e[2] in videos:
            prefix = e[0][:-len(e[2])]       # name including the period
            for sub_entry in sorted(subs.get(e[1], ()),
                                    key=lambda x: natural_key(x[0])):
                if sub_entry[0].startswith(prefix):
                    lines.append("%d,subtitle,%s"
                                 % (n, full_path(sub_entry)))
    return "\n".join(lines) + "\n"


DUP_NAME_MIN = 20 * 1024           # same size + name: larger than this
DUP_EXT_MIN = 16 * 1024 * 1024     # same size + extension: larger than this


def potential_duplicates(entries):
    """Files sharing size AND name (over 20 KB), or size AND extension
    (over 16 MB), with another file. .vob, .js, *-fanart.jpg and *-poster.jpg are
    left out entirely. Largest first, so candidates are next to each other."""
    wanted = [e for e in entries
              if e[4] > DUP_NAME_MIN and e[2] not in ("vob", "js")
              and not e[0].endswith(("-fanart.jpg", "-poster.jpg"))]
    names, exts = {}, {}
    for e in wanted:
        key = (e[4], e[0])
        names[key] = names.get(key, 0) + 1
        if e[4] > DUP_EXT_MIN and e[2]:
            key = (e[4], e[2])
            exts[key] = exts.get(key, 0) + 1
    found = [e for e in wanted
             if names[(e[4], e[0])] > 1 or exts.get((e[4], e[2]), 0) > 1]
    found.sort(key=lambda e: (-e[4], e[2], e[0], e[1]))
    return found


def name_width(room, name_need, path_need):
    """Automatic width of the Name column; Path gets `room` minus this.
    Name gets 60%, adjusted to the contents but never below half."""
    w = int(room * 0.6)
    if name_need < w and path_need > room - w:      # Path can use the spare
        w = max(name_need, room - path_need)
    elif name_need > w and path_need < room - w:    # Name can use the spare
        w = min(name_need, room - path_need)
    return max(room // 2, min(w, room * 3 // 4))


def derive_title(text):
    """Visible tab title derived from the search input (the filter text
    itself is never truncated)."""
    t = " ".join(text.split())
    if not t:
        return ""
    return (t[:25] + "\u2026") if len(t) > 25 else t


BLANK_TITLE = " " * 10          # keeps an untitled tab wide enough to click


class TabBar(tk.Frame):
    """Browser-like tab strip: clickable title + [x] inside each tab.
    When the tabs don't fit, two arrow buttons on the right scroll them."""

    BG = "#c4c4c4"
    BG_SEL = "#f6f6f6"

    def __init__(self, master, app):
        tk.Frame.__init__(self, master, bg=self.BG)
        self.app = app
        self.buttons = {}          # tab -> (frame, label, close)
        self.selected = None
        self.offset = 0            # pixels scrolled to the left
        self._pending = None
        self._reveal = False

        self.arrows = tk.Frame(self, bg=self.BG)
        self.btn_left = tk.Button(self.arrows, text="\u25c0", takefocus=0,
                                  padx=2, pady=0,
                                  command=lambda: self.scroll(-1))
        self.btn_right = tk.Button(self.arrows, text="\u25b6", takefocus=0,
                                   padx=2, pady=0,
                                   command=lambda: self.scroll(1))
        self.btn_left.pack(side="left", fill="y")
        self.btn_right.pack(side="left", fill="y")

        self.view = tk.Canvas(self, bg=self.BG, height=24, width=1,
                              highlightthickness=0, borderwidth=0)
        self.view.pack(side="left", fill="x", expand=True)
        self.strip = tk.Frame(self.view, bg=self.BG)
        self.win = self.view.create_window(0, 0, window=self.strip,
                                           anchor="nw")
        self.view.bind("<Configure>", lambda e: self._schedule(True))
        self.strip.bind("<Configure>", lambda e: self._schedule(False))

    def add(self, tab):
        f = tk.Frame(self.strip, bg=self.BG)
        lbl = tk.Label(f, text=BLANK_TITLE, bg=self.BG, fg="#111",
                       padx=6, pady=2)
        x = tk.Label(f, text="\u2715", bg=self.BG, fg="#555",
                     padx=4, pady=2)
        lbl.pack(side="left")
        x.pack(side="left")
        f.pack(side="left", padx=(3, 0), pady=(3, 0))
        lbl.bind("<Button-1>", lambda e: self.app.select_tab(tab))
        x.bind("<Button-1>", lambda e: self.app.close_tab(tab))
        x.bind("<Enter>", lambda e: x.config(fg="#000"))
        x.bind("<Leave>", lambda e: x.config(fg="#555"))
        self.app.guard_clicks(lbl)
        self.app.guard_clicks(x)
        self.buttons[tab] = (f, lbl, x)
        self._schedule(False)

    def move_before(self, tab, other):
        self.buttons[tab][0].pack_configure(before=self.buttons[other][0])
        self._schedule(True)

    # -- scrolling ---------------------------------------------------------

    def _schedule(self, reveal):
        """Re-layout once Tk is idle; `reveal` = bring selection into view."""
        self._reveal = self._reveal or reveal
        if self._pending is None:
            self._pending = self.after_idle(self._layout)

    def _spans(self):
        """(left, right) pixel positions of the tabs, left to right."""
        return sorted((f.winfo_x(), f.winfo_x() + f.winfo_width())
                      for f, _l, _x in self.buttons.values())

    def _layout(self):
        self.update_idletasks()
        self._pending = None
        reveal, self._reveal = self._reveal, False
        total = self.strip.winfo_reqwidth()
        self.view.config(height=self.strip.winfo_reqheight())
        overflow = total > self.winfo_width() > 1
        if overflow and not self.arrows.winfo_manager():
            self.arrows.pack(side="right", fill="y", before=self.view)
            self.update_idletasks()
        elif not overflow and self.arrows.winfo_manager():
            self.arrows.pack_forget()
            self.update_idletasks()
        width = self.view.winfo_width()
        if reveal and self.selected in self.buttons:
            f = self.buttons[self.selected][0]
            left, right = f.winfo_x(), f.winfo_x() + f.winfo_width()
            if right - self.offset > width:
                self.offset = right - width
            if left < self.offset:
                self.offset = left
        self._move(self.offset)

    def _move(self, offset):
        limit = max(0, self.strip.winfo_reqwidth() - self.view.winfo_width())
        self.offset = max(0, min(offset, limit))
        self.view.coords(self.win, -self.offset, 0)
        self.btn_left.config(state="normal" if self.offset > 0
                             else "disabled")
        self.btn_right.config(state="normal" if self.offset < limit
                              else "disabled")

    def scroll(self, step):
        """Reveal the next hidden tab on the left (-1) or right (+1)."""
        width = self.view.winfo_width()
        if step < 0:
            hidden = [l for l, r in self._spans() if l < self.offset]
            if hidden:
                self._move(hidden[-1])
        else:
            hidden = [r for l, r in self._spans() if r > self.offset + width]
            if hidden:
                self._move(hidden[0] - width)

    def set_title(self, tab, title):
        btns = self.buttons.get(tab)
        if btns and getattr(btns[1], "title", None) != title:
            btns[1].title = title
            btns[1].config(text=" %s " % title if title
                           else BLANK_TITLE)
            self._schedule(tab is self.selected)

    def mark(self, tab):
        self.selected = tab
        self._schedule(True)
        for t, (f, lbl, x) in self.buttons.items():
            bg = self.BG_SEL if t is tab else self.BG
            f.config(bg=bg)
            lbl.config(bg=bg)
            x.config(bg=bg)

    def remove(self, tab):
        btns = self.buttons.pop(tab, None)
        if btns:
            btns[0].destroy()
            self._schedule(False)


class SearchTab(ttk.Frame):
    """One tab = filter entry (+ [+] button) + results treeview."""

    def __init__(self, master, app):
        ttk.Frame.__init__(self, master)
        self.app = app
        self.matches = []          # query-order matches
        self.view = []             # display order (after sorting)
        self.match_count = 0
        self.sort_col = None       # three-state sort: None = neutral
        self.sort_desc = False
        self._after_filter = None
        self._applied_text = ""    # search text the list currently shows
        self._content_need = None  # cached (name, path, type) text widths
        self._after_fit = None
        self._last_fit_text = None
        self.manual_cols = False   # user dragged a column separator
        self.name_ratio = 0.6      # Name's share of Name+Path once manual
        self._dragged = None       # column whose separator is being dragged
        self._shown = 0            # rows currently inserted (lazy loading)
        self._populating = False
        self.selected_count = 0
        self.selected_size = 0
        self.duplicates = False    # tab lists potential duplicates only
        self._dup_cache = (None, None)   # (index list, its duplicates)
        self._menu = None          # last right-click menu
        self._anchor = None        # start row of a Shift+key selection
        self.kind_vars = {}        # type filter key -> BooleanVar
        self._bold_ok = False
        self._build()

    def _build(self):
        # -- filter row (directly above the list, foobar2000 style) ------
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=4, pady=(4, 2))
        ttk.Label(bar, text="Filter:").pack(side="left")
        self.ent = ttk.Entry(bar)
        self.ent.pack(side="left", fill="x", expand=True, padx=(4, 4))
        self.ent.bind("<KeyRelease>", self._on_key)
        self.ent.bind("<Escape>", lambda e: (self.ent.delete(0, "end"),
                                             self.apply_filter()))
        self.ent.bind("<Return>", lambda e: self.apply_filter(force=True))
        plus = ttk.Button(bar, text="+", width=3,
                          command=self.app.new_tab)
        plus.pack(side="right")
        # packed right-to-left, so iterate in reverse
        buttons = [(key, symbol) for key, symbol, _exts in TYPE_FILTERS]
        buttons.insert(2, (SUBS_KEY, SUBS_SYMBOL))
        for key, symbol in reversed(buttons):
            var = self.kind_vars[key] = tk.BooleanVar(self, False)
            btn = ttk.Checkbutton(bar, text=symbol, width=3, variable=var,
                                  style="Toolbutton", takefocus=False,
                                  command=self._on_kind)
            btn.pack(side="right", padx=(0, 2))
            self.app.guard_clicks(btn)
        self.ent.bind("<Down>", self._enter_list)

        # -- results tree -------------------------------------------------
        wrap = ttk.Frame(self)
        wrap.pack(fill="both", expand=True, padx=4, pady=(0, 4))
        self.tree = ttk.Treeview(wrap, columns=COLUMNS, show="headings",
                                 selectmode="extended")
        anchors = {"name": "w", "path": "w", "type": "w", "size": "e",
                   "date": "w"}
        f = tkfont.nametofont("TkDefaultFont")
        hfont = tkfont.nametofont("TkDefaultFont")
        try:
            hfont = tkfont.nametofont("TkHeadingFont").copy()
            hfont.config(weight="bold")
        except tk.TclError:
            pass
        # Widest of the cell text and the (bold, sorted) header, plus padding.
        self._date_w = max(f.measure("2026-08-25"),
                           hfont.measure("Date \u25bc")) + 12
        self._type_head_w = hfont.measure("Type \u25bc") + 8
        try:
            self.tree.heading("name", style="Bold.Treeview.Heading")
            self._bold_ok = True
            self.tree.heading("name", style="Treeview.Heading")
        except tk.TclError:
            self._bold_ok = False
        for c in COLUMNS:
            self.tree.heading(c, command=lambda cc=c: self.on_header(cc))
            self._set_header(c)
            if c == "date":
                # fixed minimum size to show YYYY-MM-DD
                self.tree.column(c, width=self._date_w, minwidth=self._date_w,
                                 anchor=anchors[c], stretch=False)
            else:
                self.tree.column(c, width=120, anchor=anchors[c],
                                 stretch=False)
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self._vsb = vsb
        self.tree.configure(yscrollcommand=self._on_scroll)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)

        self.tree.tag_configure("oddrow", background="#f4f4f4")
        self.tree.tag_configure("evenrow", background="#ffffff")

        self.tree.bind("<Double-1>", self.on_double_click)
        self.tree.bind("<ButtonPress-1>", self.on_press)
        self.tree.bind("<Shift-ButtonPress-1>", self.on_shift_press)
        self.tree.bind("<Shift-Double-Button-1>", self.on_shift_press)
        self.tree.bind("<ButtonRelease-1>", self.on_release)
        self.tree.bind("<Return>", self.on_open)
        self.tree.bind("<Alt-Return>", self.on_reveal)
        self.tree.bind("<Control-c>", self.on_copy_paths)
        self.tree.bind("<Shift-Delete>", self._delete)
        self.tree.bind("<Control-a>", self.select_all)
        self.tree.bind("<Control-A>", self.select_all)
        for key in ("Up", "Down", "Prior", "Next", "Home", "End"):
            self.tree.bind("<%s>" % key, self._on_cursor)
            self.tree.bind("<Shift-%s>" % key, self._on_cursor)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<Button-3>", self.on_right_click)
        self.tree.bind("<Configure>", self._on_configure)
        self.app.guard_clicks(self.tree)
        self.app.guard_clicks(plus)

    def destroy(self):
        for timer in (self._after_filter, self._after_fit):
            if timer:
                self.after_cancel(timer)
        self._after_filter = self._after_fit = None
        ttk.Frame.destroy(self)

    # -- filtering ---------------------------------------------------------

    def _on_key(self, event):
        if event.keysym in ("Up", "Down", "Left", "Right", "Tab", "Home",
                            "End", "Shift_L", "Shift_R", "Control_L",
                            "Control_R", "Alt_L", "Alt_R", "Return",
                            "Escape", "Prior", "Next"):
            return
        self.app.set_tab_title(self, self.tabbar_title())
        if self._after_filter:
            self.after_cancel(self._after_filter)
            self._after_filter = None
        # e.g. the release of the W in Ctrl+W arrives in the tab that has
        # just been activated: refilling would drop its selection
        if self.ent.get().strip() == self._applied_text:
            return
        self._after_filter = self.after(150, self.apply_filter)

    def _on_kind(self):
        self.apply_filter(force=True)
        self.focus_filter()

    def kinds(self):
        return [k for k, v in self.kind_vars.items() if v.get()]

    def set_kinds(self, keys):
        for key, var in self.kind_vars.items():
            var.set(key in keys)

    def focus_filter(self):
        self.ent.focus_set()
        self.ent.icursor("end")

    def apply_filter(self, force=False):
        """Re-scan the index against the current query and refill the list."""
        self._after_filter = None
        if force:
            self._last_fit_text = None       # a refresh refits the columns
        text = self.ent.get().strip()
        self._applied_text = text
        self.app.set_tab_title(self, self.tabbar_title())
        q = Query(text)
        src = self.app.index.snapshot()
        if self.duplicates:
            if self._dup_cache[0] is not src:      # not on every keystroke
                self._dup_cache = (src, potential_duplicates(src))
            found = self._dup_cache[1]
            if SUBS_KEY in self.kinds():   # subtitles are looked up in all
                keep = set(map(id, with_subtitles(src)))
                found = [e for e in found if id(e) in keep]
            src = found
        elif SUBS_KEY in self.kinds():
            src = with_subtitles(src)
        exts = type_extensions(self.kinds())
        if exts:
            src = [e for e in src if e[2] in exts]
        if q.empty:
            matches = list(src)
        else:
            matches = [e for e in src
                       if q.matches(e[0], e[1].lower(), e[2], e[4], e[3])]
        self.matches = matches
        self.match_count = len(matches)
        self._apply_sort()
        self._populate()
        self.app.update_status()

    def _apply_sort(self):
        if self.sort_col is None:
            self.view = list(self.matches)     # neutral: index order
        else:
            self.view = sorted(
                self.matches, key=SORT_KEYS[self.sort_col],
                reverse=self.sort_desc)

    def _populate(self):
        tree = self.tree
        self._populating = True    # no lazy loading while rows are replaced
        tree.delete(*tree.get_children())
        self._shown = 0
        self._content_need = None
        self._anchor = None
        self.selected_count = 0
        self._insert_more()
        self._populating = False
        # Smart auto-resize: refit columns when the query changed.
        text = self.ent.get()
        if text != self._last_fit_text or self.manual_cols:
            self._last_fit_text = text
            self.fit_columns()

    def _insert_more(self):
        """Append the next chunk of rows. There is no display cap; loading
        in chunks keeps typing instant even with hundreds of thousands of
        matches, and scrolling near the bottom loads more automatically."""
        was_populating, self._populating = self._populating, True
        end = min(len(self.view), self._shown + CHUNK)
        insert = self.tree.insert
        for i in range(self._shown, end):
            e = self.view[i]
            insert("", "end", iid=str(i),
                   tags=("oddrow" if i % 2 else "evenrow",),
                   values=(e[5], e[1], e[2] or "(none)", fmt_size(e[4]),
                           fmt_date(e[3])))
        self._shown = end
        self._populating = was_populating

    def _on_scroll(self, first, last):
        self._vsb.set(first, last)
        if not self._populating and float(last) >= 0.999 and self._shown < len(self.view):
            self._insert_more()

    def _on_configure(self, _event=None):
        if self._after_fit:
            self.after_cancel(self._after_fit)
        self._after_fit = self.after(30, self.fit_columns)

    def _set_header(self, col):
        """Header text for `col`; the sorted column is marked bold where
        this Tk supports per-heading styles, otherwise with brackets."""
        txt = HEADERS[col]
        active = (col == self.sort_col)
        if active:
            txt += " \u25b2" if not self.sort_desc else " \u25bc"
        if self._bold_ok:
            try:
                self.tree.heading(
                    col, text=txt,
                    style="Bold.Treeview.Heading" if active
                    else "Treeview.Heading")
                return
            except tk.TclError:
                self._bold_ok = False
        if active:
            txt = "[%s]" % txt
        self.tree.heading(col, text=txt)

    def fit_columns(self):
        """Fit all columns into the window width so no horizontal scrollbar
        appears. Type/size/date get tight fixed maximums ("1009 MB" is the
        widest size string); the rest goes to name and path, with the file
        name prioritized. Once the user resized columns by hand, their
        proportions are kept and still stretched to the window width."""
        if self.manual_cols:
            self.fill_width()
            return
        total = self.tree.winfo_width()
        if total <= 60:
            return
        f = tkfont.nametofont("TkDefaultFont")
        rows = self.view[:400]

        def content_w(col, cap):
            val = COL_VALUE[col]
            w = f.measure(HEADERS[col]) + 34
            for text in set(val(e) for e in rows):
                w = max(w, f.measure(text) + 24)
            return min(w, cap)

        # Measuring hundreds of strings is slow: only after the list changed,
        # window resizes reuse the numbers.
        if self._content_need is None:
            w_type = self._type_head_w
            for text in set(COL_VALUE["type"](e) for e in rows):
                w_type = max(w_type, f.measure(text) + 12)
            self._content_need = (
                content_w("name", 100000), content_w("path", 100000),
                min(w_type, f.measure("(none)") + 12),
                content_w("size", f.measure("1009 MB") + 30))
        name_need, path_need, w_type, w_size = self._content_need
        w_date = self._date_w
        remaining = total - w_type - w_size - w_date - 2
        if remaining < 160:
            half = max(60, remaining // 2)
            self.tree.column("name", width=half, stretch=False)
            self.tree.column("path", width=half, stretch=False)
            return
        w_name = name_width(remaining, min(name_need, remaining),
                            min(path_need, remaining))
        w_path = remaining - w_name
        for col, w in (("name", w_name), ("path", w_path),
                       ("type", w_type), ("size", w_size)):
            self.tree.column(col, width=w, stretch=False)

    def fill_width(self, keep=None):
        """Make hand-sized columns use exactly the window width. `keep` is
        the column the user just sized: Path absorbs the difference when
        that was Name, otherwise Name does. Without it (window resize,
        refresh) Name and Path keep their proportions."""
        total = self.tree.winfo_width()
        if total <= 60:
            return
        width = dict((c, self.tree.column(c, "width")) for c in COLUMNS)
        room = max(120, total - width["type"] - width["size"]
                   - width["date"] - 2)
        if keep is None:
            name = int(room * self.name_ratio)
        elif keep == "name":
            name = width["name"]
        else:
            name = room - width["path"]
        name = max(60, min(name, room - 60))
        if keep is not None:
            self.name_ratio = name / float(room)
        self.tree.column("name", width=name, stretch=False)
        self.tree.column("path", width=room - name, stretch=False)

    def autosize_columns(self, only=None):
        """Fit one column to its content (double-click on a separator);
        treated as a manual resize (stops auto-fitting for this tab)."""
        f = tkfont.nametofont("TkDefaultFont")
        caps = {"name": 420, "path": 800, "type": 70, "size": 90}
        if only == "date":
            self.tree.column("date", width=self._date_w)
            if self.manual_cols:
                self.fill_width("date")
            return
        cols = (only,) if only else ("name", "path", "type", "size")
        rows = self.view[:400]
        for col in cols:
            val = COL_VALUE[col]
            w = f.measure(HEADERS[col]) + 26
            for e in rows:
                lw = f.measure(val(e)) + 24
                if lw > w:
                    w = lw
            w = min(w, caps[col])
            self.tree.column(col, width=max(w, 40), stretch=False)
        self.manual_cols = True
        self.fill_width(only or "name")

    def on_press(self, event):
        self._dragged = None
        row = self.tree.identify_row(event.y)
        if row:
            self._anchor = int(row)    # a later Shift selects from here
            self.tree.focus(row)       # keyboard continues from the click
        if self.tree.identify("region", event.x, event.y) == "separator":
            ci = int(self.tree.identify_column(event.x)[1:]) - 1
            if 0 <= ci < len(COLUMNS):
                self._dragged = (COLUMNS[ci], self._widths())

    def on_shift_press(self, event):
        """Select everything from the anchor to the clicked row (added to
        the selection when Ctrl is held too)."""
        row = self.tree.identify_row(event.y)
        if not row:
            return self.on_press(event)
        if self._anchor is None:
            self._anchor = int(self.tree.focus() or row)
        lo, hi = sorted((self._anchor, int(row)))
        rows = [str(i) for i in range(lo, hi + 1)]
        if event.state & 0x0004:                              # Ctrl
            self.tree.selection_add(rows)
        else:
            self.tree.selection_set(rows)
        self.tree.focus(row)
        self.tree.focus_set()
        return "break"

    def on_release(self, _event):
        if self._dragged:
            col, before = self._dragged
            self._dragged = None
            if self._widths() != before:
                self.manual_cols = True
                self.fill_width(col)

    def _widths(self):
        return [self.tree.column(c, "width") for c in COLUMNS]

    # -- selection ---------------------------------------------------------

    def _on_select(self, _event=None):
        sel = self.tree.selection()
        self.selected_count = len(sel)
        self.selected_size = sum(self.view[int(i)][4] for i in sel)
        self.app.update_index_label()

    def _load_up_to(self, index):
        while self._shown <= index and self._shown < len(self.view):
            self._insert_more()

    def _may_load_all(self):
        rest = len(self.view) - self._shown
        return rest <= SELECT_CONFIRM or messagebox.askyesno(
            APP_TITLE, "This loads %s more rows and may take a long time. "
            "Continue?" % fmt_count(rest), default="no")

    def select_all(self, _event=None):
        if not self._may_load_all():
            return "break"
        self._load_up_to(len(self.view) - 1)     # including unloaded rows
        self.tree.selection_set(self.tree.get_children())
        return "break"

    def _enter_list(self, _event=None):
        """Down arrow in the filter box: continue in the results list."""
        if self.view:
            row = self.tree.focus() or "0"
            self.tree.focus_set()
            self.tree.focus(row)
            self.tree.selection_set(row)
            self._anchor = int(row)
            self.tree.see(row)
        return "break"

    def _on_cursor(self, event):
        """Cursor keys; with Shift they select a range from the anchor."""
        if not self.view:
            return "break"
        current = self.tree.focus()
        page = max(1, self.tree.winfo_height() // 20 - 2)
        if current:
            target = int(current) + {"Up": -1, "Down": 1, "Prior": -page,
                                     "Next": page}.get(event.keysym, 0)
        else:
            current, target = "0", 0
        if event.keysym == "Home":
            target = 0
        elif event.keysym == "End":
            if not self._may_load_all():
                return "break"
            target = len(self.view) - 1
        target = max(0, min(target, len(self.view) - 1))
        self._load_up_to(target)
        if event.state & 0x0001:                              # Shift
            if self._anchor is None:
                self._anchor = int(current)
            lo, hi = sorted((self._anchor, target))
            self.tree.selection_set([str(i) for i in range(lo, hi + 1)])
        else:
            self._anchor = target
            self.tree.selection_set(str(target))
        self.tree.focus(str(target))
        self.tree.see(str(target))
        return "break"

    # -- sorting -----------------------------------------------------------

    def on_header(self, col):
        # Three-state cycle: ascending -> descending -> neutral.
        if col != self.sort_col:
            self.sort_col, self.sort_desc = col, False
        elif not self.sort_desc:
            self.sort_desc = True
        else:
            self.sort_col, self.sort_desc = None, False
        for c in COLUMNS:
            self._set_header(c)
        self._apply_sort()
        self._populate()

    # -- actions -----------------------------------------------------------

    def selected_entries(self):
        out = []
        for i in self.tree.selection():
            try:
                out.append(self.view[int(i)])
            except (ValueError, IndexError):
                pass
        return out

    def on_double_click(self, event):
        if self.tree.identify("region", event.x, event.y) == "separator":
            col = self.tree.identify_column(event.x)
            ci = int(col[1:]) - 1
            if 0 <= ci < len(COLUMNS):
                self.autosize_columns(COLUMNS[ci])
            return
        row = self.tree.identify_row(event.y)
        if not row:
            return
        try:
            entry = self.view[int(row)]
        except (ValueError, IndexError):
            return
        path = full_path(entry)
        col = self.tree.identify_column(event.x)
        if col == "#2":                       # Path column -> reveal
            self.app.run_shell(reveal_in_explorer, path)
        else:
            self.app.run_shell(open_file, path)

    def on_open(self, _event=None):
        sel = self.selected_entries()
        if len(sel) > OPEN_CONFIRM and not messagebox.askyesno(
                APP_TITLE,
                "Are you sure you want to open %s files?" % fmt_count(len(sel)),
                icon="warning", default="no"):
            return "break"
        for e in sel:
            self.app.run_shell(open_file, full_path(e))
        return "break"

    def on_reveal(self, _event=None):
        sel = self.selected_entries()
        if sel:
            self.app.run_shell(reveal_in_explorer, full_path(sel[0]))

    def on_copy_paths(self, _event=None):
        sel = self.selected_entries()
        if sel:
            copy_to_clipboard(self, "\n".join(full_path(e) for e in sel))
            self.app.set_status_temp("Copied %d path(s) to clipboard"
                                     % len(sel))
        return "break"

    def on_right_click(self, event):
        if self.tree.identify("region", event.x, event.y) != "cell":
            return
        row = self.tree.identify_row(event.y)
        if not row:
            return
        if row not in self.tree.selection():
            self.tree.selection_set(row)
            self.tree.focus(row)
            self._anchor = int(row)
        multi = len(self.tree.selection()) > 1
        if self._menu:
            self._menu.destroy()
        menu = self._menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Open", command=self.on_open)
        menu.add_command(label="Open in Explorer (select file)",
                         command=self.on_reveal)
        menu.add_separator()
        menu.add_command(label="Copy file name%s" % ("s" if multi else ""),
                         command=self.on_copy_names)
        menu.add_command(label="Copy file names with paths"
                         if multi else "Copy file name with path",
                         command=self.on_copy_paths)
        menu.add_command(label="Copy folder path", command=self._copy_folder)
        if multi:
            menu.add_command(label="Create playlist...",
                             command=self.on_playlist)
        else:
            menu.add_command(label="Properties", command=self.on_properties)
        menu.add_separator()
        menu.add_command(label="Delete%s (to Recycle Bin)"
                         % (" selected" if multi else ""),
                         accelerator="Shift+Del",
                         command=self._delete)
        menu.add_command(label="Refresh this view",
                         command=lambda: self.apply_filter(force=True))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def on_playlist(self):
        selected = self.selected_entries()
        if not selected:
            return
        target = filedialog.asksaveasfilename(
            parent=self, title="Save playlist", defaultextension=".mpcpl",
            initialfile="playlist.mpcpl",
            filetypes=[("MPC-HC playlist", "*.mpcpl")])
        if not target:
            return
        text = mpcpl_text(selected, self.app.index.snapshot())
        try:
            # UTF-8 with BOM and CRLF line ends
            with open(target, "w", encoding="utf-8-sig",
                      newline="\r\n") as f:
                f.write(text)
        except OSError as exc:
            messagebox.showerror(APP_TITLE,
                                 "Could not save the playlist:\n%s" % exc)
            return
        self.app.set_status_temp("Playlist saved: %s" % target)

    def on_copy_names(self, _event=None):
        sel = self.selected_entries()
        if sel:
            copy_to_clipboard(self, "\n".join(e[5] for e in sel))
            self.app.set_status_temp("Copied %d file name(s) to clipboard"
                                     % len(sel))
        return "break"

    def tabbar_title(self):
        title = derive_title(self.ent.get())
        if self.duplicates:
            return "Duplicates: " + title if title else "Duplicates"
        return title

    def on_properties(self, _event=None):
        sel = self.selected_entries()
        if not sel:
            return
        show_properties(full_path(sel[0]), self.app.report_error)

    def _copy_folder(self):
        sel = self.selected_entries()
        if sel:
            copy_to_clipboard(self, sel[0][1])
            self.app.set_status_temp("Copied folder path to clipboard")

    def _delete(self, _event=None):
        paths = [full_path(e) for e in self.selected_entries()]
        if not paths:
            return "break"
        what = ("'%s'" % os.path.basename(paths[0]) if len(paths) == 1
                else "%d files" % len(paths))
        listing = "\n".join(paths[:10])
        if len(paths) > 10:
            listing += "\n... (%d total)" % len(paths)
        if not messagebox.askyesno(
                APP_TITLE,
                "Are you sure about deleting %s?\n\n%s\n\n"
                "(Moves to the Recycle Bin.)" % (what, listing),
                icon="warning", default="no"):
            return "break"
        self.app.delete_files(paths)
        return "break"


class TwoovieApp(tk.Tk):

    def __init__(self):
        tk.Tk.__init__(self)
        self.title("%s %s" % (APP_TITLE, APP_VERSION))
        self.settings = load_json(SETTINGS_FILE) or {}
        self.index = FileIndex()
        self.stop_flag = _Flag()
        self.folders = []          # [{"path": str, "name": str}, ...]
        self.folder_stats = {}     # path -> (file count, total bytes)
        self._ui_queue = queue.Queue()   # calls from worker threads
        self._expected = 0         # file count the running scan should reach
        self.search_tabs = []
        self.current = None
        self.closed_tabs = []      # (position, search text, type buttons)
        self._menu_paths = {}      # Folders menu index -> folder path
        self._status_timer = None
        self._hover_path = None
        self.last_scan_roots = []

        WinState(self, (980, 640))
        self._init_click_guard()
        self._init_styles()
        self._build_menu()
        self._build_ui()
        self._restore_session()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.bind_all("<Control-t>", lambda e: self.new_tab())
        self.bind_all("<Control-w>", lambda e: self.close_tab())
        for seq in ("<Control-Shift-T>", "<Control-Shift-t>"):
            self.bind_all(seq, lambda e: self.reopen_tab())
        for seq in ("<F3>", "<Control-l>", "<Control-L>"):
            self.bind_all(seq, lambda e: self.current.focus_filter())
        self.bind_all("<Control-Tab>", lambda e: self.cycle_tab(1))
        self.bind_all("<Control-Shift-Tab>", lambda e: self.cycle_tab(-1))
        try:
            self.bind_all("<Control-ISO_Left_Tab>", lambda e: self.cycle_tab(-1))
        except tk.TclError:
            pass
        self.bind_all("<F5>", lambda e: self.rescan_all())
        self._poll_id = self.after(400, self._poll_progress)
        self._drain_ui_queue()

    # -- UI skeleton ----------------------------------------------------

    def _init_styles(self):
        """Only once: every style change makes Tk redo ALL themed widgets."""
        style = ttk.Style(self)
        try:
            style.configure("Treeview", rowheight=20)
            self._heading_font = tkfont.nametofont("TkHeadingFont").copy()
            self._heading_font.config(weight="bold")
            style.configure("Bold.Treeview.Heading", font=self._heading_font)
        except tk.TclError:
            pass

    def _build_menu(self):
        menubar = tk.Menu(self)
        m_file = tk.Menu(menubar, tearoff=0)
        m_file.add_command(label="New tab", accelerator="Ctrl+T",
                           command=self.new_tab)
        m_file.add_command(label="Close tab", accelerator="Ctrl+W",
                           command=self.close_tab)
        m_file.add_command(label="Reopen closed tab",
                           accelerator="Ctrl+Shift+T", command=self.reopen_tab)
        m_file.add_command(label="Potential duplicates",
                           command=self.show_duplicates)
        m_file.add_separator()
        m_file.add_command(label="Quit", command=self.on_close)
        menubar.add_cascade(label="File", menu=m_file)

        self.bind_class("Menu", "<<MenuSelect>>", self._on_menu_select,
                        add="+")
        self.m_folders = tk.Menu(menubar, name="foldersmenu", tearoff=0,
                                 postcommand=self._rebuild_folders_menu)
        menubar.add_cascade(label="Folders", menu=self.m_folders)

        m_help = tk.Menu(menubar, tearoff=0)
        m_help.add_command(label="Help / filter syntax",
                           command=lambda: show_help(self))
        m_help.add_command(
            label="About",
            command=lambda: messagebox.showinfo(
                APP_TITLE, "%s v%s\nInstant file search, foobar2000-style.\n"
                "Python %s" % (APP_TITLE, APP_VERSION,
                               sys.version.split()[0])))
        menubar.add_cascade(label="Help", menu=m_help)
        self.config(menu=menubar)

    def _rebuild_folders_menu(self):
        m = self.m_folders
        m.delete(0, "end")
        self._menu_paths = {}
        for old in m.winfo_children():         # last time's submenus
            old.destroy()
        if self.index.is_scanning():
            m.add_command(label="Stop scan", command=self.stop_scan)
            m.add_separator()
        if not self.folders:
            m.add_command(label="(no folders indexed yet)",
                          state="disabled")
        rows = []
        for fo in self.folders:
            stats = self.folder_stats.get(fo["path"])
            rows.append((
                fo["name"],
                fmt_count(stats[0]) if stats else "?",
                fmt_size(stats[1]) if stats else "?",
                "scanned %s" % fmt_age(fo.get("last_scan"))
                if fo.get("last_scan") else "never scanned"))
        labels = pad_columns(rows, tkfont.nametofont("TkMenuFont").measure,
                             right=(1, 2))
        for fo, label in zip(self.folders, labels):
            sub = tk.Menu(m, tearoff=0)
            sub.add_command(label="Rescan",
                            command=lambda p=fo["path"]: self.scan([p]))
            sub.add_command(label="Rename...",
                            command=lambda f=fo: self.rename_folder(f))
            sub.add_command(label="Remove",
                            command=lambda f=fo: self.remove_folder(f))
            m.add_cascade(label=label, menu=sub)
            self._menu_paths[m.index("end")] = fo["path"]
        m.add_separator()
        m.add_command(label="Add folder to index...", command=self.add_folder)
        m.add_command(label="Ignore folder...", command=self.ignore_folder)
        if self.ignored_folders():
            ign = tk.Menu(m, tearoff=0)
            for p in self.ignored_folders():
                ign.add_command(label="Stop ignoring  %s" % p,
                                command=lambda p=p: self.unignore_folder(p))
            m.add_cascade(label="Ignored folders", menu=ign)
        m.add_command(label="Rescan all", accelerator="F5",
                      command=self.rescan_all)
        m.add_command(label="Clear index", command=self.clear_index)

    def _on_menu_select(self, event):
        # On Windows the visible menu is Tk's clone of ours, and arrives as
        # a plain path name such as '.#menu.#menu#foldersmenu'.
        menu = str(event.widget)
        if not menu.split(".")[-1].endswith("foldersmenu"):
            return
        try:
            index = self.tk.getint(self.tk.call(menu, "index", "active"))
        except (tk.TclError, ValueError):
            index = None                      # nothing highlighted
        path = self._menu_paths.get(index)
        if path:
            self._hover_path = path
            self.status.config(text=path)
        elif self._hover_path:
            self._hover_path = None
            self.update_status()
        self.update_idletasks()

    def _build_ui(self):
        self.tabbar = TabBar(self, self)
        self.tabbar.pack(fill="x")

        self.container = tk.Frame(self)
        self.container.pack(fill="both", expand=True)
        self.container.rowconfigure(0, weight=1)
        self.container.columnconfigure(0, weight=1)

        bottom = ttk.Frame(self)
        bottom.pack(fill="x")
        self.status = ttk.Label(bottom, text="Ready.", anchor="w")
        self.status.pack(side="left", fill="x", expand=True, padx=6, pady=2)
        self.idx_lbl = ttk.Label(bottom, text="", anchor="e")
        self.idx_lbl.pack(side="right", padx=6)
        self.pb = ttk.Progressbar(bottom, mode="indeterminate", length=120)
        # Shown instead of pb once a scan finds more files than last time
        # (the native Windows progress bar cannot be recoloured).
        self.pb_over = tk.Frame(bottom, bg="#e8a000", width=120, height=15)

        self.new_tab()

    # -- stray clicks after maximizing --------------------------------------

    # Double-clicking the title bar maximizes while the button is still
    # down; the window then lies under the pointer and Tk reports that as
    # a click inside the app. Such clicks are swallowed.

    def _init_click_guard(self):
        self._win_state = self.state()
        self._ignore_until = 0.0
        for event in ("<ButtonPress-1>", "<Double-Button-1>",
                      "<Triple-Button-1>", "<B1-Motion>",
                      "<ButtonRelease-1>"):
            self.bind_class("ClickGuard", event, self._guard_click)
        self.bind("<Configure>", self._watch_state, add="+")

    def guard_clicks(self, widget):
        widget.bindtags(("ClickGuard",) + widget.bindtags())

    def _guard_click(self, _event):
        if time.time() < self._ignore_until:
            return "break"

    def _watch_state(self, event):
        if event.widget is not self:
            return
        state = self.state()
        if state != self._win_state:
            self._win_state = state
            self._ignore_until = time.time() + 0.3
            self._extend_guard()

    def _extend_guard(self):
        """Keep ignoring for as long as the left button is still held."""
        if not IS_WIN:
            return
        button = 2 if _user32.GetSystemMetrics(23) else 1    # swapped mouse
        if _user32.GetAsyncKeyState(button) & 0x8000:
            self._ignore_until = time.time() + 0.3
            self.after(50, self._extend_guard)

    # -- folders ----------------------------------------------------------

    def add_folder(self):
        if self.index.is_scanning():
            messagebox.showinfo(APP_TITLE, "A scan is already running.")
            return
        d = filedialog.askdirectory(title="Choose a folder to index")
        if not d:
            return
        d = os.path.normpath(d)
        if any(os.path.normcase(fo["path"]) == os.path.normcase(d)
               for fo in self.folders):
            messagebox.showinfo(APP_TITLE, "That folder is already indexed.")
            return
        if under_any_root(os.path.normcase(d),
                          [os.path.normcase(p)
                           for p in self.ignored_folders()]):
            messagebox.showinfo(APP_TITLE, "That folder is ignored. Remove it "
                                "from \"Ignored folders\" first.")
            return
        name = simpledialog.askstring(
            APP_TITLE, "Display name for this folder in the Folders menu:",
            initialvalue=os.path.basename(d) or d, parent=self)
        if not name:
            name = os.path.basename(d) or d
        self.folders.append({"path": d, "name": name, "last_scan": None})
        self.save_settings()
        self.scan([d])

    def remove_folder(self, fo):
        if not messagebox.askyesno(
                APP_TITLE,
                "Remove '%s' from the index?\n\n(%s)\n\n"
                "The files themselves are not touched."
                % (fo["name"], fo["path"]), default="no"):
            return
        self.folders.remove(fo)
        self.index.remove_under([fo["path"]])
        self._save_index()
        self.recalc_folder_stats()
        self.save_settings()
        self.update_index_label()
        for tab in self.search_tabs:
            tab.apply_filter(force=True)

    def _save_index(self):
        """Persist removals (a running scan saves when it finishes)."""
        if not self.index.is_scanning():
            self.index.save_cache(self.index.cache_path)

    def ignored_folders(self):
        paths = self.settings.get("ignored_folders", [])
        if not isinstance(paths, list):
            return []
        return [p for p in paths if isinstance(p, str)]

    def ignore_folder(self):
        d = filedialog.askdirectory(title="Choose a folder to ignore")
        if not d:
            return
        d = os.path.normpath(d)
        norm = os.path.normcase(d)
        if any(under_any_root(os.path.normcase(fo["path"]), (norm,))
               for fo in self.folders):
            messagebox.showinfo(
                APP_TITLE, "That is, or contains, an indexed folder. Use "
                "\"Remove\" on that folder instead.")
            return
        if not messagebox.askyesno(
                APP_TITLE, "Ignore this folder and its subfolders?\n\n%s\n\n"
                "Its files are removed from the index and skipped by future "
                "scans. The files themselves are not touched." % d,
                default="no"):
            return
        paths = self.ignored_folders()
        if norm not in [os.path.normcase(p) for p in paths]:
            self.settings["ignored_folders"] = paths + [d]
        self.index.remove_under([d])
        self._save_index()
        self.recalc_folder_stats()
        for fo in self.folders:       # expected size of the next scan
            if under_any_root(norm, (os.path.normcase(fo["path"]),)):
                fo["last_count"] = self.folder_stats[fo["path"]][0]
        self.save_settings()
        self.refresh_all_tabs()

    def unignore_folder(self, path):
        self.settings["ignored_folders"] = [p for p in self.ignored_folders()
                                            if p != path]
        self.save_settings()
        messagebox.showinfo(APP_TITLE, "No longer ignored. Rescan to get its "
                            "files back:\n\n%s" % path)

    def rename_folder(self, fo):
        name = simpledialog.askstring(APP_TITLE, "New display name:",
                                      initialvalue=fo["name"], parent=self)
        if name:
            fo["name"] = name
            self.save_settings()

    def rescan_all(self):
        paths = [fo["path"] for fo in self.folders]
        if paths:
            if self.index.is_scanning() or messagebox.askyesno(
                    APP_TITLE, "Rescan all %d folder(s)?" % len(paths)):
                self.scan(paths)       # reports a scan already running
        else:
            messagebox.showinfo(APP_TITLE,
                                "Add a folder to index first "
                                "(Folders menu).")

    def scan(self, roots):
        if self.index.is_scanning():
            messagebox.showinfo(APP_TITLE, "A scan is already running.")
            return
        roots = [os.path.normpath(r) for r in roots]
        self.save_settings()
        self.stop_flag.clear()
        self._hover_path = None
        self.index.cache_enabled = True
        self.index.cache_path = DEFAULT_CACHE
        self.index.ignored = frozenset(os.path.normcase(p)
                                       for p in self.ignored_folders())
        self.last_scan_roots = list(roots)
        if self.index.start_scan(roots, recursive=True,
                                 follow_links=False,
                                 excludes=self.settings.get("excludes", []),
                                 stop_flag=self.stop_flag,
                                 on_done=lambda count, err:
                                 self._scan_done(count, err, roots)):
            self._expected = self._expected_files(roots)
            self.pb.pack(side="right", padx=(0, 6), pady=2,
                         before=self.idx_lbl)
            if self._expected:
                self.pb.config(mode="determinate", maximum=self._expected,
                               value=0)
            else:
                self.pb.config(mode="indeterminate", maximum=100, value=0)
                self.pb.start(60)
            self.status.config(text="Scanning...")

    def _expected_files(self, roots):
        """File count of these folders at their last scan, or 0 if it is
        unknown for any of them."""
        total = 0
        for r in outermost(roots):
            n = 0
            for fo in self.folders:
                if os.path.normcase(fo["path"]) == os.path.normcase(r):
                    stats = self.folder_stats.get(fo["path"])
                    n = fo.get("last_count") or (stats[0] if stats else 0)
            if not n:
                return 0
            total += n
        return total

    def _show_progress(self, count):
        if not self._expected:
            return
        if count <= self._expected:
            self.pb.config(value=count)
        elif self.pb.winfo_manager():
            self.pb.pack_forget()
            self.pb_over.pack(side="right", padx=(0, 6), pady=2,
                              before=self.idx_lbl)

    def stop_scan(self):
        self.stop_flag.set()
        self.status.config(text="Stopping after current folder...")

    def _scan_done(self, count, err, roots):
        # called from worker thread -> marshal to UI thread
        done = list(self.index.completed)
        lost = list(self.index.unreachable)
        self.ui_threadsafe(
            lambda: self._scan_done_ui(count, err, roots, done, lost))

    def _scan_done_ui(self, count, err, roots, done, lost):
        self.pb.stop()
        self.pb.pack_forget()
        self.pb_over.pack_forget()
        self.recalc_folder_stats()
        if not err:
            now = time.time()
            done_norm = [os.path.normcase(r) for r in done]
            for fo in self.folders:           # includes nested folders
                path = os.path.normcase(os.path.normpath(fo["path"]))
                if under_any_root(path, done_norm):
                    fo["last_scan"] = now
                    fo["last_count"] = self.folder_stats[fo["path"]][0]
            self.save_settings()
        self.update_index_label()
        if err:
            self.status.config(text="Scan error: %s (%s files indexed)"
                               % (err, fmt_count(count)))
        else:
            self.status.config(
                text="Indexed %s files from %d folder(s). "
                     "(Results refresh when you change the search input.)"
                % (fmt_count(self.index.count), len(done)))
        if lost and not err:
            messagebox.showwarning(
                APP_TITLE, "Not reachable, so the previously indexed files "
                "were kept:\n\n%s" % "\n".join(lost))

    # -- tabs ---------------------------------------------------------------

    def new_tab(self):
        tab = SearchTab(self.container, self)
        tab.grid(row=0, column=0, sticky="nsew")
        self.search_tabs.append(tab)
        self.tabbar.add(tab)
        self.select_tab(tab)
        return tab

    def select_tab(self, tab):
        previous = self.current
        self.current = tab
        tab.grid()
        tab.lift()
        # Hidden tabs are removed from the layout, otherwise each of them is
        # resized and redrawn along with the visible one.
        if previous is not tab and previous in self.search_tabs:
            previous.grid_remove()
        self.tabbar.mark(tab)
        tab.focus_filter()
        tab.after_idle(tab.fit_columns)
        self.update_status()
        self.update_index_label()

    def cycle_tab(self, step):
        if not self.search_tabs:
            return
        i = self.search_tabs.index(self.current)
        self.select_tab(self.search_tabs[(i + step) % len(self.search_tabs)])

    def close_tab(self, tab=None):
        if tab is None:
            tab = self.current
        if tab not in self.search_tabs:
            return
        text, kinds = tab.ent.get(), tab.kinds()
        # blank tabs aren't worth reopening
        if text.strip() or kinds or tab.duplicates:
            self.closed_tabs.append((self.search_tabs.index(tab), text,
                                     kinds, tab.duplicates))
            del self.closed_tabs[:-20]
        if len(self.search_tabs) == 1:
            tab.ent.delete(0, "end")
            tab.set_kinds(())
            tab.duplicates = False
            self.set_tab_title(tab, "")
            tab.apply_filter()
            self.save_settings()
            return
        i = self.search_tabs.index(tab)
        self.search_tabs.remove(tab)
        self.tabbar.remove(tab)
        tab.destroy()
        if tab is self.current:
            # the tab that was to the right, else the new last one
            self.select_tab(self.search_tabs[min(i, len(self.search_tabs) - 1)])
        else:
            self.update_status()
        self.save_settings()

    def show_duplicates(self):
        tab = self.new_tab()
        tab.duplicates = True
        tab.apply_filter(force=True)
        self.save_settings()

    def reopen_tab(self):
        if not self.closed_tabs:
            return
        position, text, kinds, duplicates = self.closed_tabs.pop()
        tab = self.new_tab()
        tab.duplicates = duplicates
        self.search_tabs.remove(tab)
        position = min(position, len(self.search_tabs))
        self.search_tabs.insert(position, tab)
        if position + 1 < len(self.search_tabs):
            self.tabbar.move_before(tab, self.search_tabs[position + 1])
        tab.ent.insert(0, text)
        tab.set_kinds(kinds)
        tab.apply_filter(force=True)
        tab.focus_filter()
        self.save_settings()

    def set_tab_title(self, tab, title):
        self.tabbar.set_title(tab, title)

    # -- status -------------------------------------------------------------

    def update_status(self):
        parts = []
        for t in self.search_tabs:
            part = "%s (%s)" % (t.tabbar_title(), fmt_count(t.match_count))
            parts.append(part.strip())
        self.status.config(text="  |  ".join(parts))

    def set_status_temp(self, text, ms=2500):
        self.status.config(text=text)
        if self._status_timer:
            self.after_cancel(self._status_timer)
        self._status_timer = self.after(ms, self.update_status)

    def update_index_label(self):
        n = self.index.count
        t = self.index.last_scan_time
        txt = "Index: %s files" % fmt_count(n)
        if t:
            txt += "  (scanned %s)" % datetime.fromtimestamp(
                t).strftime("%Y-%m-%d %H:%M")
        if self.current and self.current.selected_count > 1:
            txt = "%s files selected (%s)  |  %s" % (
                fmt_count(self.current.selected_count),
                fmt_size(self.current.selected_size), txt)
        self.idx_lbl.config(text=txt)

    def recalc_folder_stats(self):
        self.folder_stats = self.index.stats_for_roots(
            [fo["path"] for fo in self.folders])

    def refresh_all_tabs(self):
        for tab in self.search_tabs:
            tab.apply_filter(force=True)
        self.update_index_label()

    def clear_index(self):
        if messagebox.askyesno(APP_TITLE, "Clear the whole index?",
                               default="no"):
            if self.index.is_scanning():
                self.stop_scan()
            self.index.clear()
            self._save_index()
            self.recalc_folder_stats()
            self.refresh_all_tabs()

    # -- progress polling -------------------------------------------------

    def _poll_progress(self):
        try:
            prog = self.index.progress
            if not prog["done"]:
                self._show_progress(prog["count"])
            if not prog["done"] and not self._hover_path:
                self.status.config(
                    text="Scanning... %s files  %s"
                    % (fmt_count(prog["count"]), prog["current"][:70]))
            self.update_index_label()
        finally:                 # keep polling whatever happens
            self._poll_id = self.after(500, self._poll_progress)

    # -- session ----------------------------------------------------------

    def _restore_session(self):
        folders = self.settings.get("folders", [])
        if isinstance(folders, list):
            for fo in folders:
                if isinstance(fo, dict) and fo.get("path"):
                    self.folders.append({"path": fo["path"],
                                         "name": fo.get("name")
                                         or os.path.basename(fo["path"]),
                                         "last_scan": fo.get("last_scan"),
                                         "last_count": fo.get("last_count")})
        n = 0
        if self.settings.get("load_cache_on_start", True):
            if os.path.exists(DEFAULT_CACHE):
                n = self.index.load_cache(DEFAULT_CACHE)
        if n:
            self.recalc_folder_stats()
        queries = self.settings.get("tab_queries", [])
        if isinstance(queries, dict):
            queries = list(queries.values())
        if not isinstance(queries, list):
            queries = []
        queries = [q if isinstance(q, str) else "" for q in queries]
        queries = queries or [""]      # the first tab must be filled too
        for q in queries[1:]:
            self.new_tab()
        kinds = self.settings.get("tab_kinds", [])
        if not isinstance(kinds, list):
            kinds = []
        dups = self.settings.get("tab_duplicates", [])
        if not isinstance(dups, list):
            dups = []
        for i, (tab, q) in enumerate(zip(self.search_tabs, queries)):
            tab.duplicates = i < len(dups) and dups[i] is True
            if i < len(kinds) and isinstance(kinds[i], list):
                tab.set_kinds(kinds[i])
            if q:
                tab.ent.insert(0, q)
            self.set_tab_title(tab, tab.tabbar_title())
            tab.apply_filter()
        active = self.settings.get("active_tab", 0)
        if isinstance(active, int) and 0 <= active < len(self.search_tabs):
            self.select_tab(self.search_tabs[active])
        self.update_index_label()
        if n:
            self.set_status_temp(
                "Loaded cached index: %s files." % fmt_count(n), 6000)

    def save_settings(self):
        s = dict(self.settings)
        s["folders"] = self.folders
        s["load_cache_on_start"] = True
        try:
            s["active_tab"] = self.search_tabs.index(self.current)
        except ValueError:
            s["active_tab"] = 0
        s["tab_queries"] = [t.ent.get() for t in self.search_tabs]
        s["tab_kinds"] = [t.kinds() for t in self.search_tabs]
        s["tab_duplicates"] = [t.duplicates for t in self.search_tabs]
        s["geom"] = self.geometry()
        self.settings = s
        save_json(SETTINGS_FILE, s)

    def on_close(self):
        if self.index.is_scanning():
            if not messagebox.askyesno(APP_TITLE,
                                       "A scan is still running. "
                                       "Quit anyway?"):
                return
        self.save_settings()
        self.destroy()

    # -- thread-safe UI calls ---------------------------------------------

    def ui_threadsafe(self, fn):
        # Worker threads must not touch Tk at all, not even after().
        self._ui_queue.put(fn)

    def _drain_ui_queue(self):
        self.after(100, self._drain_ui_queue)
        while True:
            try:
                fn = self._ui_queue.get_nowait()
            except queue.Empty:
                return
            fn()

    def report_error(self, message):
        """Show an error box; safe to call from any thread."""
        self.ui_threadsafe(
            lambda: messagebox.showerror(APP_TITLE, message))

    def delete_files(self, paths):
        """Recycle already-confirmed files on a worker thread."""
        def work():
            results = [(p, delete_to_trash(p)) for p in paths]
            self.ui_threadsafe(lambda: self._delete_done(results))
        self.set_status_temp("Moving to the Recycle Bin ...")
        threading.Thread(target=work, daemon=True).start()

    def _delete_done(self, results):
        removed = [p for p, why in results if not why]
        failed = ["%s\n    (%s)" % (p, why) for p, why in results if why]
        if removed:
            self.index.remove_files(removed)
            self._save_index()
            self.recalc_folder_stats()
            self.update_index_label()
            names = set(os.path.basename(p) for p in removed)
            gone = set(removed)
            for tab in self.search_tabs:
                if any(e[5] in names and full_path(e) in gone
                       for e in tab.matches):
                    tab.apply_filter(force=True)
            self.update_status()
        if failed:
            more = "\n... (%d total)" % len(failed) if len(failed) > 10 else ""
            messagebox.showwarning(
                APP_TITLE, "Not deleted:\n\n%s%s"
                % ("\n".join(failed[:10]), more))

    def run_shell(self, action, path):
        """Run open/reveal off the UI thread. A sleeping disk can block the
        Windows shell for seconds, and doing that on the UI thread crashed
        the app when it was clicked in the meantime."""
        def work():
            err = action(path)
            if err:
                self.report_error(err)
        self.set_status_temp("Opening %s ..." % path)
        threading.Thread(target=work, daemon=True).start()


class WinState(object):
    """Remember window geometry across runs."""

    def __init__(self, win, default_size):
        geom = win.settings.get("geom")
        if geom:
            try:
                win.geometry(geom)
                return
            except tk.TclError:
                pass
        w, h = default_size
        try:
            sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
            w, h = min(w, sw - 40), min(h, sh - 80)
            win.geometry("%dx%d+80+60" % (w, h))
        except Exception:
            win.geometry("%dx%d" % default_size)


class _Flag(object):
    """Cooperative stop flag for the scanner."""

    def __init__(self):
        self._set = False

    def set(self):
        self._set = True

    def clear(self):
        self._set = False

    @property
    def value(self):
        return self._set


HELP_TEXT = """\
twoovie - quick reference

INDEXING (Folders menu)
  "Add folder to index..." picks a folder or drive, asks for a display
  name and scans it right away (subfolders included). The Folders menu
  lists every folder with file count, size and scan age; each has
  Rescan / Rename / Remove. Scans run in the background (progress in
  the status bar, "Stop scan" in the menu). Rescan by hand whenever a
  folder changed -- roughly once a week is plenty.

  "Ignore folder..." removes a subfolder from the index and skips it in
  future scans; undo under "Ignored folders", then rescan.

SEARCH TABS
  Ctrl+T new tab, Ctrl+W close tab, Ctrl+Tab / Ctrl+Shift+Tab cycle
  forward/backward. Each tab has a close [x] and a title taken from
  its search text; the [+] button right of the filter line also opens
  a tab. Arrow buttons appear when the tabs don't fit.
  Type in the filter box -- results update instantly, and the
  status line shows how many files each tab found.

FILTER SYNTAX (space-separated tokens, all must match; name AND path)
  foo bar        name or path contains 'foo' AND 'bar'
  *.mp3          ends with .mp3 (* at either end matches the whole string)
  t*st           wildcard inside a word: matches anywhere
  >3mb  <100kb   file size filters (b kb mb gb tb)
  >2024-05-01    modified after that day (also: <2020 = before 2020,
                 >= and <= include the date, =2024-05 = during May)
  ext:pdf        only PDF files (comma-separate for more: ext:pdf,doc)
  "two words"    quotes keep a phrase with spaces together
  /live          exclude: leave out matches (also /"two words", /*.srt,
                 /ext:jpg)

TYPE BUTTONS (left of [+])
  Show only images, video, audio, documents or archives. Several can be
  on at once; they combine with the filter text. The button right of
  the video button shows only videos with subtitles in the same folder.

POTENTIAL DUPLICATES (File menu)
  Opens a tab with files that share size and name (over 20 KB) or size and
  extension (over 16 MB) with another file; not .vob, .js,
  *-fanart.jpg or *-poster.jpg. Nothing is compared byte by byte: check before deleting.

SORTING
  Click a column header: ascending -> descending -> neutral. The active
  header is marked bold (or with brackets on older Tk) plus an arrow.
  Size always sorts by true file size ("1 GB" > "9 MB").

COLUMNS
  Columns always fit the window width (no horizontal scrollbar) and
  refit when the window is resized; the file name is prioritized over
  the path. Exception: once you drag a column separator yourself, that
  tab keeps your proportions, still filling the width. Double-click a separator to fit one
  column to its contents. Dates are YYYY-MM-DD (last change), sizes
  B/KB/MB/GB at 1024 steps. There is no result cap: matches load in
  chunks and more appear as you scroll.

ACTIONS
  Shift+Del ................... delete selected (to Recycle Bin, asks)
  Ctrl+Shift+T ................ reopen closed tab
  F3 / Ctrl+L ................. jump to the filter box
  F5 .......................... rescan all folders (asks first)
  Double-click row ............ open the file
  Double-click Path column .... open Explorer with file selected
  Enter ....................... open selected (asks above 20 files)
  Down (in filter box) ........ move into the results list
  Shift+cursor keys ........... select several files
  Ctrl+A (in the list) ........ select all files
  Alt+Enter / right-click ..... reveal, copy names/paths, Properties,
                                delete to Recycle Bin
  Right-click several files ... "Create playlist..." (MPC-HC .mpcpl)
  Deleting always asks first and is never permanent: files the Recycle
  Bin can't take (e.g. network drives) are left alone.
"""


def show_help(parent):
    top = tk.Toplevel(parent)
    top.title("Help - " + APP_TITLE)
    txt = tk.Text(top, wrap="word", width=78, height=28,
                  font=("Consolas", 10))
    ttk.Button(top, text="Close", command=top.destroy).pack(side="bottom",
                                                            pady=(0, 6))
    bar = ttk.Scrollbar(top, orient="vertical", command=txt.yview)
    bar.pack(side="right", fill="y", padx=(0, 6), pady=6)
    txt.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)
    txt.config(yscrollcommand=bar.set)
    txt.insert("1.0", HELP_TEXT)
    txt.config(state="disabled")
    top.transient(parent)
    # centred over the main window, a little below its top edge
    top.update_idletasks()
    x = parent.winfo_rootx() + (parent.winfo_width()
                                - top.winfo_reqwidth()) // 2
    y = parent.winfo_rooty() + 60
    x = max(0, min(x, top.winfo_screenwidth() - top.winfo_reqwidth()))
    y = max(0, min(y, top.winfo_screenheight() - top.winfo_reqheight() - 60))
    top.geometry("+%d+%d" % (x, y))


def main():
    app = TwoovieApp()
    app.mainloop()


if __name__ == "__main__":
    main()
