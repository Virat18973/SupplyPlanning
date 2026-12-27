"""Run with: pytest"""
import io
from datetime import date, datetime

import pandas as pd
import pytest

import engine as en
import make_dummy

MON = date(2026, 12, 28)


@pytest.fixture
def data(tmp_path):
    p = tmp_path / "k.xlsx"
    make_dummy.make(str(p), MON)
    return p.read_bytes()


def lots(*rows):
    return pd.DataFrame(rows, columns=["Quantity", "Arrival Date", "Status"])


CFG = {"Working days per month": 25, "GRN days": 1, "Days to project": 10}
RATE = pd.Series({date(2026, 12, 1): 100.0, date(2027, 1, 1): 200.0})


def closing(p, d):
    return p.set_index("Date").at[d, "Closing stock"]


def test_numbers_dates_codes():
    assert en.num("16,70,26,313.96") == 167026313.96
    assert en.num("100-") == -100
    assert en.day("16-12-2026") == date(2026, 12, 16)
    assert en.day("05-04-2026") == date(2026, 4, 5)
    assert en.code(3001000361.0) == "3001000361"


def test_projection_by_hand():
    # Mon 28 to Thu 31 use 100 a day, Fri 1 Jan on use 200, Sunday 3 Jan uses none
    p, late = en.project(1000, RATE, lots((500, date(2026, 12, 29), "Planned")), MON, CFG)
    assert closing(p, date(2026, 12, 28)) == 900
    assert closing(p, date(2026, 12, 29)) == 800          # arrived, GRN not done
    assert closing(p, date(2026, 12, 30)) == 1200         # usable a day later
    assert closing(p, date(2026, 12, 31)) == 1100
    assert closing(p, date(2027, 1, 1)) == 900
    assert closing(p, date(2027, 1, 2)) == 700
    assert closing(p, date(2027, 1, 3)) == 700
    assert late == 0


def test_received_and_late_lots_not_counted():
    p, late = en.project(1000, RATE, lots((500, date(2026, 12, 29), "Received"),
                                          (500, date(2026, 12, 20), "In transit")), MON, CFG)
    assert closing(p, date(2026, 12, 30)) == 700
    assert late == 1


def test_first_load_from_kanban(data):
    s = en.load_planner(data)
    assert len(s["lots"]) == 2
    t = en.plan(s, MON).set_index("Material")
    # 8000 chairs / 25 = 320 a day; pace is lower, so projection wins. 5 castors each.
    assert t.at["3900000001", "Use per day"] == pytest.approx(320)
    assert t.at["3900000002", "Use per day"] == pytest.approx(1600)
    assert t.at["3900000001", "Open PO"] == 3000          # deleted PO ignored
    assert t.at["3900000001", "Minimum"] == pytest.approx(6 * 320)  # 'new' minimum, not 'old'
    # 900 stock: 580 Mon, 260 Tue, short on Wed
    assert t.at["3900000001", "Runs out"] == date(2026, 12, 30)
    assert t.at["3900000008", "Action"] == "Add lead time and minimum days"
    text = " ".join(m for _, m, _ in en.checks(s, MON))
    assert "1 SKUs in the forecast have no BOM" in text
    assert "1 materials have no lead time" in text
    assert "1 lots are past" in text


def test_save_and_reopen_gives_same_plan(data):
    s = en.load_planner(data)
    new = en.clean_lots(pd.concat([s["lots"], pd.DataFrame([{
        "Material": "3900000006", "Quantity": 4000, "Arrival Date": date(2027, 1, 2), "PO Number": "8800000005"}])]))
    assert en.log_lot_changes(s, s["lots"], new, datetime(2026, 12, 28, 18)) == 1
    s["lots"], s["settings"]["GRN days"] = new, 2
    out, no = en.save_planner(s, datetime(2026, 12, 28, 18))
    s2 = en.load_planner(out)
    assert no == s2["save_no"] == 1
    assert s2["settings"]["GRN days"] == 2 and len(s2["log"]) == 1
    pd.testing.assert_frame_equal(s2["lots"], s["lots"], check_dtype=False)
    pd.testing.assert_frame_equal(en.plan(s2, MON), en.plan(s, MON), check_dtype=False)


def xl(df, sheet="Sheet1"):
    b = io.BytesIO()
    df.to_excel(b, index=False, sheet_name=sheet)
    return b.getvalue()


def test_bad_dump_leaves_old_data(data):
    s = en.load_planner(data)
    before = s["raw"]["Inventory Dump"].copy()
    with pytest.raises(en.PlannerError):
        en.add_dump(s, "Inventory Dump", xl(pd.DataFrame({"Material": [1], "Qty": [2]})))
    with pytest.raises(en.PlannerError, match="no RM01"):
        en.add_dump(s, "Inventory Dump", xl(s["raw"]["SF01 Inventory"].rename(columns={"Storage Location": "Storage location"})))
    pd.testing.assert_frame_equal(before, s["raw"]["Inventory Dump"])


def test_history_merges_by_date(data):
    s = en.load_planner(data)
    old = s["raw"]["GRN-101"]
    d = max(old["Posting Date"])
    same_day = old[old["Posting Date"] == d]
    fresh = pd.concat([same_day, same_day])  # two identical receipts are both real
    en.add_dump(s, "GRN-101", xl(fresh))
    new = s["raw"]["GRN-101"]
    assert (new["Posting Date"] == d).sum() == 2 * len(same_day)
    assert (new["Posting Date"] != d).sum() == (old["Posting Date"] != d).sum()


def test_missing_tab_is_named():
    with pytest.raises(en.PlannerError, match="Open PO"):
        en.load_planner(xl(pd.DataFrame({"a": [1]})))
