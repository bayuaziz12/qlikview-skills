# QlikView skill for Claude Code

A [Claude Code](https://claude.com/claude-code) skill that creates and inspects QlikView (`.qvw`)
documents by automating QlikView Desktop over COM with Python and pywin32.

It can build sheets, listboxes, multiboxes, text/KPI objects, bar/line/pie/combo/gauge charts,
straight and pivot tables, table boxes, current selections, buttons and variables, and it can
read an existing document's sheets, objects, fields and load script.

## Requirements

- Windows
- QlikView Desktop (tested with 12.40 x64 Personal Edition)
- Python 3 with `pywin32` (`pip install pywin32`)

## Install

Copy this folder to your Claude Code skills directory:

```powershell
git clone https://github.com/bayuaziz12/qlikview-skills.git "$env:USERPROFILE\.claude\skills\qlikview"
```

Then ask Claude something like "buat dashboard qlikview dari file sales.csv".

## Files

| File | What it is |
|---|---|
| `SKILL.md` | Instructions Claude follows: workflow, API, known pitfalls |
| `scripts/qvbuild.py` | Helper library (`QvSession`, `create_qvw`, `batch_reload`, object builders) |
| `scripts/example_build.py` | End-to-end example and smoke test: `python scripts/example_build.py out.qvw` |

## Using the library directly

```python
import os, sys
sys.path.insert(0, os.path.expanduser(r"~\.claude\skills\qlikview\scripts"))
from qvbuild import QvSession, create_qvw

path = create_qvw(r"C:\temp\demo.qvw", "T: LOAD * INLINE [A, B\n x, 1\n y, 2];")
with QvSession() as s:
    doc = s.open_doc(path)
    sh = s.sheet(doc, 0, name="Dashboard")
    s.bar_chart(sh, ["A"], ["Sum(B)"], title="B by A", rect=(10, 10, 400, 250))
    s.save(doc, path); s.close(doc)
```

See `SKILL.md` for the full list of builders and the pitfalls (for example: reload with
`Qv.exe /r`, not through COM).
