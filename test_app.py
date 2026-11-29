"""Run: python test_app.py"""
import tempfile
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook

import app as A


def test_compute_by_hand():
    cfg = dict(A.DEFAULTS)
    s = {"sr": 1, "name": "X", "end": 20, "marks": {co: [5, 10, 15, 0, 0, 30] for co in A.COS}}
    s["marks"]["CO1"] = [3, 0, 6, 0, 0, 12]
    res = A.compute(cfg, [s])
    st = res["students"][0]
    # CO1 internal = 3*17.14/5 + 6*40/15 + 12*42.86/30 = 10.28 + 16 + 17.14
    assert st["internal"]["CO1"] == 43.42, st
    # total = round(43.42*0.6) + round(50*0.4) = 26.05 + 20
    assert st["total"]["CO1"] == 46.05, st
    assert st["total"]["CO3"] == 80.0  # full marks: 100*0.6 + 50*0.4
    co1 = res["cos"][0]
    assert co1["total"] == A.r2(0.8 * 46.05 + 0.2 * 80) == 52.84
    assert co1["level"] == 2 and co1["status"] == "Not attained"  # target 60
    assert co1["final"] == 2.2  # 0.8*2 + 0.2*3
    po6 = res["pos"][5]
    assert po6["target"] == 0 and po6["actual"] == 0  # unmapped PO
    assert res["pos"][3]["target"] == 0 and res["pos"][3]["actual"] == 0  # PO4 unmapped: Table F = form mapping
    assert A.r2(2.675) == 2.68 and A.r2(0.125) == 0.13  # half-up like Excel


def test_web_end_to_end():
    with tempfile.TemporaryDirectory() as d:
        A.DB_PATH = Path(d) / "t.db"
        c = A.app.test_client()
        assert c.get("/").status_code == 200

        form = {k: str(v) for k, v in A.form_values().items()}
        r = c.post("/run", data=form)  # no upload -> repo input sheet
        assert r.status_code == 302, r.data[:2000]
        page = c.get(r.headers["Location"])
        assert page.status_code == 200 and b"Prajwal Gadkar" in page.data and b"Table F" in page.data

        x = c.get(r.headers["Location"] + "/excel")
        wb = load_workbook(BytesIO(x.data))
        source = load_workbook(A.DEFAULT_STUDENTS)
        assert wb.sheetnames == source.sheetnames
        tab3 = wb.worksheets[2]
        assert tab3["C350"].value.startswith("=IF(") and tab3["P1000"].value.startswith("=ROUND(")
        assert tab3["C14"].fill.fgColor.rgb == source.worksheets[2]["C14"].fill.fgColor.rgb == "FFE5B8B7"
        assert len(wb.worksheets[0]._images) == 3
        saved = load_workbook(BytesIO(x.data), data_only=True)
        for ws, formulas in zip(saved.worksheets, wb.worksheets):  # no empty tables
            assert all(ws[c.coordinate].value is not None for r in formulas.iter_rows() for c in r if c.data_type == "f")
        assert abs(saved.worksheets[2]["P1000"].value - 3) < 1e-9
        again, errors = A.parse_students(x.data, A.DEFAULTS)  # a download can be uploaded again
        assert not errors and len(again) == 291, errors[:3]

        con = A.sqlite3.connect(A.DB_PATH)
        assert con.execute("SELECT COUNT(*) FROM student_scores").fetchone()[0] == 291
        assert con.execute("SELECT COUNT(*) FROM co_attainment").fetchone()[0] == 5

        # bad input is rejected with a message, nothing saved
        bad = dict(form, w_CO1_LCA="10")
        r = c.post("/run", data=bad)
        assert r.status_code == 400 and b"must be 100" in r.data
        assert con.execute("SELECT COUNT(*) FROM runs").fetchone()[0] == 1

        # template upload path
        wb = Workbook()
        wb.active.append(A.template_header())
        wb.active.append([1, "Test Student"] + [1] * 30 + [40])
        buf = BytesIO()
        wb.save(buf)
        r = c.post("/run", data=dict(form, students=(BytesIO(buf.getvalue()), "m.xlsx")),
                   content_type="multipart/form-data")
        assert r.status_code == 302, r.data[:2000]

        # one student: blocks shrink and formulas follow
        tab3 = load_workbook(BytesIO(c.get(r.headers["Location"] + "/excel").data)).worksheets[2]
        assert tab3["B14"].value == "Test Student" and tab3["P130"].value == "=ROUND(AVERAGE(P125:P129),2)"

        # Step-1 marks sheet (no End Term column): end term matched from the course workbook
        wb = Workbook()
        wb.active.append(["", ""] + [x for co in A.COS for x in [co] + [""] * 5])
        wb.active.append(["Sr.No", "Name of the student"] + A.TOOLS * 5)
        wb.active.append(["1", "Prajwal Gadkar"] + ["1"] * 30)
        buf = BytesIO()
        wb.save(buf)
        students, errors = A.parse_students(buf.getvalue(), A.DEFAULTS)
        assert not errors and students[0]["end"] == 22, errors
        wb.active.append([999, "Unknown Person"] + [1] * 30)
        buf = BytesIO()
        wb.save(buf)
        assert "End Term" in A.parse_students(buf.getvalue(), A.DEFAULTS)[1][0]

        # delete cascades
        c.post("/run/1/delete")
        assert con.execute("SELECT COUNT(*) FROM student_scores WHERE run_id = 1").fetchone()[0] == 0
        con.close()


if __name__ == "__main__":
    test_compute_by_hand()
    test_web_end_to_end()
    print("all tests passed")
