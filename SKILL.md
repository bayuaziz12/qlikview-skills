---
name: qlikview
description: Create QlikView (.qvw) documents and build dashboard objects (sheets, listbox, multibox, text/KPI, bar/line/pie/combo/gauge charts, straight/pivot tables, table box, current selections, buttons, variables) or inspect an existing .qvw (sheets, objects, fields, load script) by automating QlikView Desktop over COM with Python/pywin32. Use when the user asks to make, edit, generate, inspect or automate a QlikView file or dashboard ("buat file qlikview", "bikin dashboard qlikview", "tambah chart di qvw", "baca script qvw").
---

# QlikView automation (COM + pywin32)

Requirements: Windows, QlikView Desktop (tested with **12.40 x64 Personal Edition**,
default install path `C:\Program Files\QlikView\Qv.exe`; change `QV_EXE` in `qvbuild.py`
if yours differs), COM ProgID `QlikTech.QlikView`, Python with pywin32. Personal Edition can
only open documents created by the same user, so .qvw files made elsewhere (e.g. a server)
will not open.

Helper library: `scripts/qvbuild.py` (in this skill folder). Working reference:
`scripts/example_build.py <out.qvw>`, which builds a 2-sheet dashboard with every object type and
exits non-zero if any object fails. Run it first if something seems broken.

## Workflow

1. **Write the load script** (QlikView script: `LOAD ... FROM [file] (...)`, `LOAD * INLINE [...]`,
   `SQL SELECT ...`). Use absolute paths to data files, or paths relative to the .qvw.
2. **Create + load data** with `create_qvw(path, script)`. It creates the doc via COM, saves it,
   closes it, then runs `Qv.exe /r <path>` (batch reload + save) and waits.
3. **Build objects**: `with QvSession() as s: doc = s.open_doc(path)`, then add sheets and objects,
   then `s.save(doc, path)` and `s.close(doc)`.
4. **Verify** with `s.describe(doc)` (sheets → object ids/types, fields, variables) and report
   what was created. Fields must exist (data loaded) before listbox/multibox/table/table box
   are added, or those calls raise `com_error ... -2147467259`.

```python
import os, sys; sys.path.insert(0, os.path.expanduser(r"~\.claude\skills\qlikview\scripts"))
from qvbuild import QvSession, create_qvw, batch_reload

path = create_qvw(r"C:\...\Usage.qvw", SCRIPT)
with QvSession() as s:
    doc = s.open_doc(path)
    sh = s.sheet(doc, 0, name="Dashboard")             # creates sheets as needed, renames
    s.text(sh, "Usage Dashboard", rect=(10,5,400,35), font_size=16, bold=True)
    s.text(sh, "='Total: ' & Num(Sum(GB),'#,##0')", rect=(420,5,200,35))   # '=' => expression
    s.listbox(sh, "Region", rect=(10,50,150,150))
    s.multibox(sh, ["Month","Product"], title="Filter", rect=(10,210,150,80))
    s.current_selections(sh, rect=(10,300,150,120))
    s.bar_chart(sh, ["Region"], [("Sum(GB)","GB")], title="GB by Region", rect=(170,50,350,240))
    s.line_chart(sh, ["Month"], ["Sum(GB)"], title="Trend", rect=(530,50,350,240))
    s.straight_table(sh, ["Region","Product"], [("Sum(GB)","GB"),("Count(MSISDN)","Subs")],
                     title="Detail", rect=(480,300,400,220))
    s.set_variable(doc, "vTarget", 500)
    s.save(doc, path); s.close(doc)
```

Available builders: `text, listbox, multibox, table_box, current_selections, button,
bar_chart, line_chart, pie_chart, combo_chart, straight_table, pivot_table, gauge`,
plus `sheet, place(obj, (left, top, width, height)), set_variable, get_script, describe`.
Expressions are `"Sum(X)"` or `("Sum(X)", "Label")`. `rect` is in pixels.

To change the script of an existing doc: open → `s.set_script(doc, new)` → save → close →
`batch_reload(path)`.

## Gotchas (learned the hard way)

- **Do not reload through COM** (`doc.Reload()` / `reload_com`). On this machine it crashes
  Qv.exe ("The remote procedure call failed" / "RPC server is unavailable", Application Error
  1000 in the event log). Always use `batch_reload` / `Qv.exe /r` on a saved, closed file.
- Use **early binding** (`gencache.EnsureDispatch`, which QvSession does). With late binding,
  `ActiveDocument` and other members break.
- Script is read/written via `doc.GetProperties().Script`. There is no usable `GetScript`.
- Sheet name is a plain string (`p.Name = "x"`). Object captions are `p.Layout.Frame.Name.v`.
- Correct method names: `CreateCurrentSelectionBox` (not ...Selections...), `CreateGaugeChart`.
  Font bold is `Font.Bold = True` (there is no Weight). Size is `PointSize1000`.
- **Counting a key field shared by two tables** (e.g. `Count(DISTINCT MSISDN)` when MSISDN links
  fact and dimension) also counts dimension rows with no facts. Add a fact-only copy of the
  key in the fact table (`Text(msisdn) AS MSISDN_U`) and count that instead.
- **Verify numbers** against the source (e.g. DuckDB) with `doc.Evaluate("Sum(X)")`, including
  set analysis like `Sum({<Field={'A'}>} X)`, before reporting the dashboard as done.
- QlikView 12.40 cannot read parquet. Export to CSV first (DuckDB `COPY ... TO 'x.csv' (HEADER)`).
- Batch reload is slow (tens of seconds to minutes). Run long builds with a generous timeout.
  No dialog appears when it works.
- `QvSession` quits QlikView only if it started it. Use `QvSession(attach=True)` to work in
  the user's already-open QlikView, and never quit that instance.
- For any other property, explore it live: `[a for a in dir(obj.GetProperties()) if not a.startswith('_')]`.
  The generated typelib (path from `gencache.GetModuleForProgID(PROGID).__file__`) lists every
  method. Add a builder to qvbuild.py and a step to example_build.py when you add a new
  object type, then rerun the example.

## Object type codes (from `GetObjectType()`)

Verified: 1 listbox, 2 multibox, 4 table box, 5 button, 6 text, 7 current selections,
10 pivot table, 11 straight table, 12 bar, 13 pie, 15 line chart, 22 gauge.
Other codes seen in example docs but not yet identified: 9, 16, 31, 36, 37.
`combo_chart` exists in qvbuild.py but has not been tested yet.
