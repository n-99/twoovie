# twoovie

A foobar2000-style **instant file search** tool for Windows 7 (Python 3.8),
written with the standard library only — no third-party packages needed.

Scan your folders once, then just open a tab and start typing: matching
files appear instantly with their path, type, size and date. Search runs
entirely from RAM; no background indexing, no waiting.

## Features

| Feature | How |
|---|---|
| Instant search while you type | type in the **Filter** box of any tab; matches against **file name AND full path** (`blob` finds `C:\blobfolder\somefile.bla`) |
| Index folders or whole drives | **Folders** menu → *Add folder to index...* → pick a display name → it scans right away (subfolders included) |
| Folder overview | the **Folders** menu lists every indexed folder with its display name, **file count**, **size** and **scan age** (`3d`, `5h`, `24m`); each folder has *Rescan / Rename / Remove* |
| Non-blocking scans | scanning runs in a background thread with a progress bar in the status bar (percentage based on the last scan's file count, orange once there are more files); **Stop scan** stays available; the UI stays usable |
| Scan results stay put | a finished scan does **not** refresh existing results — they update when you change the tab's search input |
| Browser-style tabs | title derived from the search text, **[x]** close button inside each tab, **Ctrl+T** new tab, **[+]** button right of the filter line, **Ctrl+Tab** / **Ctrl+Shift+Tab** cycle forward/backward; arrow buttons scroll the tabs when they don't fit; closing the active tab moves to the one on its right |
| Session restore | tabs, their search texts, folders and window size are saved across runs |
| Type buttons | left of **[+]**: only images, video, audio, documents or archives; several can be combined |
| Subtitled videos | **␚** button: only videos with a .srt/.vtt/.ass/.ssa/.sub file of the same name (plus optional suffix) in the same folder |
| Multi-select | Shift+click or Shift+cursor keys; **Ctrl+A** selects all; **Down** moves from the filter box into the list; the status bar shows how many are selected |
| Sorting | click a header: **ascending → descending → neutral** (three-state); the active header is **bold** (brackets on older Tk) with a ▲/▼ arrow; **size sorts numerically** (`1 GB` > `9 MB`) |
| Smart columns | always fit the window width (no horizontal scrollbar; window resizes refit the active tab; file name prioritized over path; type/size/date have tight fixed maximums). Exception: once you drag a separator yourself, the tab keeps your proportions, still filling the width. Date is fixed-width `YYYY-MM-DD` (file's last change); sizes in B/KB/MB/GB at 1024 steps (`9.4 MB`, `12 MB`) |
| No result cap | every match is reachable — results render in chunks and more rows appear as you scroll, so typing stays instant even with 100,000+ matches |
| Status line | shows how many files **each tab** found, plus the total index size |
| Right-click menu | *Copy file names*, *Copy file names with paths*, *Properties* (Windows dialog), open (asks above 20 files), reveal in Explorer, delete to Recycle Bin (asks first; never deletes permanently, so files on drives without a Recycle Bin are left alone) |
| Playlists | select several files, right-click → *Create playlist...* saves an MPC-HC `.mpcpl`; videos get their indexed subtitles |
| Potential duplicates | **File** menu: files sharing size and name (>20 KB) or size and extension (>16 MB); contents are not compared |
| Ignore folders | **Folders** menu → *Ignore folder...* removes it from the index and skips it in future scans |
| Shortcuts | **Shift+Del** delete (to Recycle Bin, asks first), **Ctrl+Shift+T** reopen closed tab, **F3** / **Ctrl+L** jump to filter box |
| Open actions | double-click a row opens the file; double-click the **Path** column opens Explorer with the file selected |

## Filter syntax (foobar2000 quick-search style)

Tokens are separated by spaces and **all must match**. Apostrophes and
`#` are ordinary characters (a search for `don't` just works, and files
whose names contain `#` open fine — both were broken in the old app).
Paths always use standard Windows backslashes.

```
report 2024            name or path contains "report" AND "2024"
*.flac                 ends with .flac (* at either end matches the whole string)
t*st                   wildcard inside a word: matches anywhere in name or path
>3mb  <100kb           size filters (b kb mb gb tb)
>2024-05-01  <2020     modified after that day / before 2020 (ISO dates)
>=2024  <=2024-05      the same, including the year / month named
=2024-05               modified during May 2024
ext:mp3,flac           only these extensions
"two words"            quotes keep a phrase together
/live                  exclude matches (also /"two words", /*.srt, /ext:jpg)
```

Examples:

* `live ext:mp3 >5mb` — MP3s with "live" in the name, bigger than 5 MB
* `>2024-01-01 <=10mb` — recently changed small files

## Requirements

* **Windows 7 SP1** (also runs on Linux/macOS)
* **Python 3.8.x** from python.org — during installation make sure the
  optional component **"tcl/tk and IDLE"** is checked (that's Tkinter).
* Nothing else. No pip installs required.

## Running

```bat
python twoovie.py
```

Double-clicking `twoovie.py` in Explorer also works if `.py` files are
associated with Python. To start it without a console window, rename a copy
to `twoovie.pyw`, or create a shortcut with target:

```
pythonw.exe C:\path\to\twoovie.py
```

## Files created

Settings and the index cache are stored **next to the program itself**
(if that folder is writable), with no leading dot:

* `twoovie_settings.json` — settings (folders, tabs, window size)
* `twoovie_index.json` — cached index (delete to force a fresh scan)

## Notes & tips

* Scans are meant to be **manual and rare** — index a folder once, rescan
  (per folder via its *Rescan* entry, or everything with **F5**, which asks first) whenever
  its contents changed; once a week is plenty for most folders.
* Folders that can't be reached (unplugged drive, offline share) keep their
  previously indexed files, and you get a warning.
* A re-scan of a folder replaces exactly that folder's entries, including
  everything in its subfolders; no duplicates.
* Very old network shares can be slow to walk; use **Stop scan** to keep
  whatever was indexed so far.
* Very large result sets are rendered in chunks (no hard cap); the
  status line always shows the true match count.
* To make a standalone `.exe` for machines without Python, use
  [PyInstaller](https://www.pyinstaller.org/) (last version supporting
  Windows 7 / Python 3.8): `pyinstaller --onefile --windowed twoovie.py`
