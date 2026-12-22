"""End-to-end example: build a QlikView dashboard from scratch.

    python example_build.py <output.qvw>

Exits non-zero if any object fails, so it doubles as a smoke test.
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from qvbuild import QvSession, create_qvw

SCRIPT = """Sales:
LOAD * INLINE [
Region, Month, Product, Sales, Qty
Jawa, 2026-01, Router, 120, 10
Jawa, 2026-02, Router, 150, 12
Sumatra, 2026-01, Router, 80, 7
Sumatra, 2026-02, Modem, 95, 9
Kalimantan, 2026-01, Modem, 60, 5
Kalimantan, 2026-02, Router, 70, 6
];
"""


def main(out):
    create_qvw(out, SCRIPT)  # 1) doc + script + batch reload (data loaded)
    failures = []
    with QvSession() as s:   # 2) open and add sheets/objects
        doc = s.open_doc(out)
        dash = s.sheet(doc, 0, name="Dashboard")
        detail = s.sheet(doc, 1, name="Detail")
        steps = [
            ("title", lambda: s.text(dash, "Sales Dashboard", rect=(10, 5, 400, 35), font_size=16, bold=True)),
            ("kpi", lambda: s.text(dash, "='Total: ' & Num(Sum(Sales),'#,##0')", rect=(420, 5, 200, 35), font_size=12)),
            ("listbox", lambda: s.listbox(dash, "Region", rect=(10, 50, 150, 150))),
            ("multibox", lambda: s.multibox(dash, ["Month", "Product"], title="Filter", rect=(10, 210, 150, 80))),
            ("cursel", lambda: s.current_selections(dash, rect=(10, 300, 150, 120))),
            ("bar", lambda: s.bar_chart(dash, ["Region"], [("Sum(Sales)", "Sales")], title="Sales by Region", rect=(170, 50, 350, 240))),
            ("line", lambda: s.line_chart(dash, ["Month"], ["Sum(Sales)"], title="Trend", rect=(530, 50, 350, 240))),
            ("pie", lambda: s.pie_chart(dash, ["Product"], ["Sum(Qty)"], title="Qty by Product", rect=(170, 300, 300, 220))),
            ("table", lambda: s.straight_table(dash, ["Region", "Product"], [("Sum(Sales)", "Sales"), ("Sum(Qty)", "Qty")], title="Detail", rect=(480, 300, 400, 220))),
            ("pivot", lambda: s.pivot_table(detail, ["Region", "Month"], ["Sum(Sales)"], title="Pivot", rect=(10, 10, 400, 250))),
            ("tablebox", lambda: s.table_box(detail, ["Region", "Month", "Sales"], title="Raw", rect=(420, 10, 300, 250))),
            ("gauge", lambda: s.gauge(detail, "Sum(Sales)/1000", title="Gauge", rect=(10, 270, 250, 180))),
            ("button", lambda: s.button(detail, "Clear", rect=(270, 270, 100, 30))),
            ("variable", lambda: s.set_variable(doc, "vTarget", 500)),
        ]
        for name, fn in steps:
            try:
                fn()
                print("OK  ", name)
            except Exception as e:
                failures.append(name)
                print("FAIL", name, repr(e))
        s.save(doc, out)
        import pprint
        pprint.pprint(s.describe(doc))
        s.close(doc)
    print("saved:", os.path.abspath(out))
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else "qv_example.qvw"))
