import datetime as dt
import io
import os
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))
import om_updater as O  # noqa: E402


def test_agent_from_filename():
    assert O.agent_from_filename("KC.xlsx") == "Kaycelyn Ruidera"
    assert O.agent_from_filename("(KC) Order Maintenance EOD 12-5.xlsx") == "Kaycelyn Ruidera"
    assert O.agent_from_filename("Ponvignesh_EOD.xlsx") == "Ponvignesh"
    assert O.agent_from_filename("EOD_final.xlsx") is None


def test_week_month_filename():
    assert O.week_label(dt.date(2026, 12, 4)) == "Week 1"
    assert O.find_month_sheet(["Dec'26", "Oct'2025 ", "Data"], dt.date(2025, 10, 6)) == "Oct'2025 "
    assert O.find_month_sheet(["Dec'26"], dt.date(2027, 1, 4)) is None
    assert O.output_filename("TEquipment_-OS-_Order_Maintenance_4-Dec-2026.xlsx", dt.date(2026, 12, 7)) == \
        "TEquipment_-OS-_Order_Maintenance_7-Dec-2026.xlsx"


def _eod(rows, header=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(header or ["Date", "TEQ PO#", "TE SO#", "STATUS (Ordered/Picked/Shipped/Invoiced/Paid)", "Comment"])
    for r in rows:
        ws.append(r)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def test_parse_kc_style_eod():
    d = dt.datetime(2026, 12, 4)
    data = _eod([[d, "P775740", "4241448-00", "Ordered", dt.datetime(2027, 1, 18)],
                 [d, "P775738", "4241389-00", "Picked", None],
                 [d, None, None, None, None]])
    r = O.parse_eod(data, "KC.xlsx")
    assert not r.errors and r.agent == "Kaycelyn Ruidera" and len(r.rows) == 2
    assert r.rows[0]["Task"] == "TEQ Past Due" and r.rows[0]["Agent"] == "Kaycelyn Ruidera"
    cells = O.build_cells(r.rows[0], "Dec'26", dt.date(2026, 12, 4))
    assert cells[1] == ("s", "Dec'26") and cells[3] == ("s", "Week 1") and cells[10][0] == "d"
    # a person can be chosen explicitly
    assert O.parse_eod(data, "whatever.xlsx", "Ponvignesh").rows[0]["Agent"] == "Ponvignesh"
    assert O.parse_eod(data, "whatever.xlsx").warnings  # unknown person -> asks for a choice


CANON = ["Picked", "Invoiced", "Ordered", "Skipped - CSD", "Paid", "Shipped", "Cancelled - Order Portal",
         "Buyer Replies", "DNR - Do Not Reorder", "Return Merchandise"]


def test_status_wording_is_matched_to_dashboard():
    rows = [{"STATUS": s} for s in ["ordered", "Skipped", "Shiped", "Buyer reply", "Cancelled", "Mystery"]]
    out, changes, unknown = O.normalize_statuses(rows, CANON)
    assert [r["STATUS"] for r in out] == ["Ordered", "Skipped - CSD", "Shipped", "Buyer Replies",
                                          "Cancelled - Order Portal", "Mystery"]
    assert unknown == [("Mystery", 1)]
    assert all(a.lower() != "ordered" for a, *_ in changes)   # case-only fixes are silent
