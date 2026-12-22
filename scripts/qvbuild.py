"""qvbuild - helper to create QlikView (.qvw) documents and dashboard objects via COM.

Requires: Windows, QlikView Desktop installed (COM ProgID QlikTech.QlikView), pywin32.

Usage (as a library):
    import os, sys; sys.path.insert(0, os.path.expanduser(r"~\\.claude\\skills\\qlikview\\scripts"))
    from qvbuild import QvSession, create_qvw
    path = create_qvw(r"C:\\path\\out.qvw", script_text)   # doc + script + batch reload
    with QvSession() as s:
        doc = s.open_doc(path)
        sh = s.sheet(doc, 0, name="Dashboard")
        s.listbox(sh, "Region", rect=(10, 10, 150, 200))
        s.bar_chart(sh, ["Region"], ["Sum(Sales)"], title="Sales by Region", rect=(170, 10, 400, 250))
        s.save(doc, path); s.close(doc)
"""
import os
from win32com.client import gencache
import win32com.client

PROGID = "QlikTech.QlikView"
QV_EXE = r"C:\Program Files\QlikView\Qv.exe"


def batch_reload(path, timeout=3600):
    """Reload a saved .qvw with 'Qv.exe /r' (reload + save + exit) and wait for it.
    The file must NOT be open in a COM session at the same time. Returns True if the
    file was rewritten."""
    import subprocess
    path = os.path.abspath(path)
    before = os.path.getmtime(path)
    subprocess.run([QV_EXE, "/r", path], timeout=timeout, check=False)
    return os.path.getmtime(path) > before


def create_qvw(path, script):
    """Create a new .qvw holding `script`, then batch-reload it so the data is loaded.
    Returns the absolute path. Build sheets/objects afterwards with QvSession.open_doc."""
    path = os.path.abspath(path)
    with QvSession() as s:
        doc = s.new_doc(path)
        s.set_script(doc, script)
        s.save(doc, path)
        s.close(doc)
    if not batch_reload(path):
        raise RuntimeError("batch reload did not rewrite " + path + " - check the script / log")
    return path


class QvSession:
    """Starts (or attaches to) QlikView. Quits on exit only if this session started it."""

    def __init__(self, attach=False):
        self.attach = attach
        self.qv = None
        self.started = False

    def __enter__(self):
        if self.attach:
            try:
                self.qv = win32com.client.GetActiveObject(PROGID)
            except Exception:
                self.qv = None
        if self.qv is None:
            self.qv = gencache.EnsureDispatch(PROGID)  # early binding: needed for full API
            self.started = True
        else:
            self.qv = gencache.EnsureDispatch(self.qv)
        return self

    def __exit__(self, *exc):
        if self.started and self.qv is not None:
            try:
                self.qv.Quit()
            except Exception:
                pass

    # ---------- documents ----------
    def idle(self):
        try:
            self.qv.WaitForIdle()
        except Exception:
            pass

    def new_doc(self, path=None):
        """Create a new document. Pass path to save it immediately (recommended:
        reloading a never-saved document is unstable)."""
        doc = self.qv.CreateDoc()
        self.idle()
        if path:
            self.save(doc, path)
        return doc

    def open_doc(self, path, user="", password=""):
        return self.qv.OpenDoc(os.path.abspath(path), user, password)

    def save(self, doc, path):
        path = os.path.abspath(path)
        doc.SaveAs(path)
        self.idle()
        return path

    def close(self, doc):
        doc.CloseDoc()

    # ---------- script ----------
    def get_script(self, doc):
        return doc.GetProperties().Script

    def set_script(self, doc, script):
        p = doc.GetProperties()
        p.Script = script
        doc.SetProperties(p)
        self.idle()

    def reload_com(self, doc):
        """In-process reload via COM. UNSTABLE on QlikView 12.40 here (Qv.exe crashes,
        'RPC server unavailable'). Prefer batch_reload() on a saved, closed file."""
        doc.Reload()
        self.idle()

    # ---------- variables ----------
    def set_variable(self, doc, name, value):
        v = doc.GetVariable(name)
        if v is None:
            doc.CreateVariable(name)
            v = doc.GetVariable(name)
        v.SetContent(str(value), True)
        return v

    # ---------- sheets ----------
    def sheet(self, doc, index=0, name=None):
        """Return sheet by index (creating sheets as needed) and optionally rename it."""
        while doc.NoOfSheets() <= index:
            doc.CreateSheet()
        sh = doc.GetSheet(index)
        if name is not None:
            p = sh.GetProperties()
            p.Name = name  # sheet name is a plain string (may be an '=expression')
            sh.SetProperties(p)
        return sh

    # ---------- layout ----------
    @staticmethod
    def place(obj, rect):
        """rect = (left, top, width, height) in pixels."""
        if rect is None:
            return
        r = obj.GetRect()
        r.Left, r.Top, r.Width, r.Height = rect
        obj.SetRect(r)

    @staticmethod
    def _set_caption(obj, title):
        if title is None:
            return
        p = obj.GetProperties()
        p.Layout.Frame.ShowCaption = True
        p.Layout.Frame.Name.v = title
        obj.SetProperties(p)

    # ---------- objects ----------
    def listbox(self, sheet, field, title=None, rect=None):
        lb = sheet.CreateListBox()
        p = lb.GetProperties()
        p.Def.Name = field
        lb.SetProperties(p)
        self._set_caption(lb, title or field)
        self.place(lb, rect)
        return lb

    def multibox(self, sheet, fields, title=None, rect=None):
        mb = sheet.CreateMultiBox()
        for f in fields:
            mb.AddField(f)
        self._set_caption(mb, title)
        self.place(mb, rect)
        return mb

    def table_box(self, sheet, fields, title=None, rect=None):
        tb = sheet.CreateTableBox()
        for f in fields:
            tb.AddField(f)
        self._set_caption(tb, title)
        self.place(tb, rect)
        return tb

    def text(self, sheet, text, rect=None, font_size=None, bold=False):
        """text may be a literal or a QlikView expression starting with '='."""
        tx = sheet.CreateTextObject()
        p = tx.GetProperties()
        p.Layout.Text.v = text
        if font_size:
            p.Layout.Frame.Font.PointSize1000 = int(font_size * 1000)
        if bold:
            p.Layout.Frame.Font.Bold = True
        tx.SetProperties(p)
        self.place(tx, rect)
        return tx

    def current_selections(self, sheet, rect=None):
        cs = sheet.CreateCurrentSelectionBox()
        self.place(cs, rect)
        return cs

    def button(self, sheet, label, rect=None):
        bu = sheet.CreateButton()
        p = bu.GetProperties()
        p.Text.v = label
        bu.SetProperties(p)
        self.place(bu, rect)
        return bu

    def _chart(self, create, dims, exprs, title, rect):
        ch = create()
        for d in dims:
            ch.AddDimension(d)
        for e in exprs:
            if isinstance(e, (tuple, list)):
                expr, label = e
            else:
                expr, label = e, None
            ch.AddExpression(expr)
            if label:
                p = ch.GetProperties()
                p.Expressions.Item(p.Expressions.Count - 1).Item(0).Data.ExpressionVisual.Label.v = label
                ch.SetProperties(p)
        if title is not None:
            p = ch.GetProperties()
            p.ChartProperties.Title.Title.v = title
            p.GraphLayout.WindowTitle.v = title
            ch.SetProperties(p)
        self.place(ch, rect)
        return ch

    # exprs: list of "Sum(X)" or ("Sum(X)", "Label")
    def bar_chart(self, sheet, dims, exprs, title=None, rect=None):
        return self._chart(sheet.CreateBarChart, dims, exprs, title, rect)

    def line_chart(self, sheet, dims, exprs, title=None, rect=None):
        return self._chart(sheet.CreateLineChart, dims, exprs, title, rect)

    def pie_chart(self, sheet, dims, exprs, title=None, rect=None):
        return self._chart(sheet.CreatePieChart, dims, exprs, title, rect)

    def combo_chart(self, sheet, dims, exprs, title=None, rect=None):
        return self._chart(sheet.CreateComboChart, dims, exprs, title, rect)

    def straight_table(self, sheet, dims, exprs, title=None, rect=None):
        return self._chart(sheet.CreateStraightTable, dims, exprs, title, rect)

    def pivot_table(self, sheet, dims, exprs, title=None, rect=None):
        return self._chart(sheet.CreatePivotTable, dims, exprs, title, rect)

    def gauge(self, sheet, expr, title=None, rect=None):
        return self._chart(sheet.CreateGaugeChart, [], [expr], title, rect)

    # ---------- inspection ----------
    def describe(self, doc):
        out = {"sheets": [], "fields": [], "variables": []}
        for i in range(doc.NoOfSheets()):
            sh = doc.GetSheet(i)
            objs = []
            for o in sh.GetSheetObjects() or []:
                objs.append((o.GetObjectId(), o.GetObjectType()))
            out["sheets"].append({"index": i, "name": sh.GetProperties().Name, "objects": objs})
        fd = doc.GetFieldDescriptions()
        out["fields"] = [fd.Item(i).Name for i in range(fd.Count) if not fd.Item(i).Name.startswith("$")]
        vd = doc.GetVariableDescriptions()
        out["variables"] = [vd.Item(i).Name for i in range(vd.Count)]
        return out
