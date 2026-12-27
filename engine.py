"""Planning calculations and Excel reading/writing. No Streamlit code in here."""
import io
import math
import re
from datetime import date, datetime, timedelta

import pandas as pd

# tab name -> columns that must be present. Names match the Kanban workbook.
RAW_TABS = {
    "Inventory Dump": ["Material", "Storage location", "Unrestricted", "Quality Inspection"],
    "SF01 Inventory": ["Material", "Unrestricted"],
    "Open PO": ["Material", "Purchasing Document", "Still to be delivered (qty)",
                "Deletion indicator", "Item Category", "Supplier/Supplying Plant"],
    "RM to SF-311": ["Posting Date", "Material", "Storage Location", "Movement Type", "Quantity"],
    "GRN-101": ["Posting Date", "Material", "Storage Location", "Movement Type", "Quantity"],
    "Forecast": ["item_sku", "Material Code", "Current DRR"],
    "Box<>Comp": ["Material", "Component", "Object description",
                  "Base Unit of Measure", "Comp. Qty (BUn)"],
    "VendorMaster1": ["Item Code", "Vendor Code", "Vendor", "Total Lead time", "MOQ",
                      "Min Inventory new"],
}
DAILY = ["Inventory Dump", "SF01 Inventory", "Open PO", "RM to SF-311", "GRN-101"]
HISTORY = ["RM to SF-311", "GRN-101"]  # merged by date; the others are replaced

LOT_COLS = ["Lot ID", "Material", "Vendor", "PO Number", "Quantity", "Arrival Date",
            "Status", "Remarks"]
STATUSES = ["Planned", "In transit", "Arrived, GRN pending", "Received", "Cancelled"]
OPEN_STATUSES = STATUSES[:3]
LOG_COLS = ["Time", "What", "Item", "Field", "Old", "New"]
SETTINGS = {"Working days per month": 25, "GRN days": 1, "Days to project": 60}


class PlannerError(Exception):
    """A problem the user can fix. The message is shown as written."""


# ---------- cleaning ----------
def norm(x):
    return re.sub(r"[^a-z0-9]", "", str(x).lower())


def blank(x):
    return x is None or (isinstance(x, float) and math.isnan(x)) or x is pd.NaT or str(x).strip() == ""


def code(x):
    """Material codes and PO numbers as plain text: 3001000361.0 -> 3001000361"""
    if blank(x):
        return ""
    if isinstance(x, (int, float)):
        return str(int(x)) if float(x).is_integer() else str(x)
    s = str(x).strip()
    return s[:-2] if re.fullmatch(r"\d+\.0", s) else s


def num(x):
    """Numbers as SAP and Sheets write them: 1,828 / 16,70,26,313.96 / 100-"""
    if blank(x):
        return 0.0
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).replace(",", "").strip()
    if s.endswith("-"):
        s = "-" + s[:-1]
    try:
        return float(s)
    except ValueError:
        return 0.0


def day(x):
    """Dates as Excel dates or day-first text. Returns a date or None."""
    if blank(x):
        return None
    if isinstance(x, datetime):
        return x.date()
    if isinstance(x, date):
        return x
    if isinstance(x, (int, float)):
        return date(1899, 12, 30) + timedelta(days=int(x)) if 30000 < x < 80000 else None
    s = str(x).strip()
    if re.match(r"\d{4}-\d", s):
        d = pd.to_datetime(s, errors="coerce")
    else:
        d = pd.to_datetime(s, errors="coerce", dayfirst=True)
    return None if pd.isna(d) else d.date()


# ---------- reading ----------
def pick_table(raw, needed, tab):
    """Find the header row and keep the unbroken block of columns it starts.

    Kanban tabs have title rows on top and pivots to the right; both are ignored.
    """
    want = [norm(c) for c in needed]
    best_missing = needed
    for r in range(min(10, len(raw))):
        heads = [norm(v) if not blank(v) else "" for v in raw.iloc[r]]
        missing = [c for c, w in zip(needed, want) if w not in heads]
        if len(missing) < len(best_missing):
            best_missing = missing
        if missing:
            continue
        first = heads.index(want[0])
        lo = hi = first
        while lo > 0 and heads[lo - 1]:
            lo -= 1
        while hi + 1 < len(heads) and heads[hi + 1]:
            hi += 1
        if any(w not in heads[lo:hi + 1] for w in want):
            continue
        names, seen = [], {}
        official = dict(zip(want, needed))
        for c in range(lo, hi + 1):
            v = raw.iat[r, c]
            d = day(v) if not isinstance(v, (int, float)) and re.search(r"\d", str(v)) else None
            name = official.get(heads[c]) or (d.isoformat() if d else str(v).strip())
            seen[name] = seen.get(name, 0) + 1
            names.append(name if seen[name] == 1 else f"{name} ({seen[name]})")
        df = raw.iloc[r + 1:, lo:hi + 1].copy()
        df.columns = names
        key = needed[0] if needed[0] != "Posting Date" else "Material"
        if tab == "Forecast":
            key = "Material Code"
        keep = [not blank(v) and norm(v) != norm(key) for v in df[key]]
        return df[keep].reset_index(drop=True)
    raise PlannerError(f"'{tab}' is missing these columns: {', '.join(best_missing)}")


def tidy(df, tab):
    for c in ("Material", "Component", "Item Code", "Material Code", "Purchasing Document",
              "Purchase order", "Vendor Code"):
        if c in df:
            df[c] = df[c].map(code)
    for c in ("Unrestricted", "Quality Inspection", "Still to be delivered (qty)", "Quantity",
              "Comp. Qty (BUn)", "Total Lead time", "MOQ", "Min Inventory new"):
        if c in df:
            df[c] = df[c].map(num)
    if "Movement Type" in df:
        df["Movement Type"] = df["Movement Type"].map(code)
    if "Posting Date" in df:
        df["Posting Date"] = df["Posting Date"].map(day)
    return df


def read_raw(data, sheet):
    return pd.read_excel(io.BytesIO(data), sheet_name=sheet, header=None, engine="calamine")


def sheet_names(data):
    try:
        return pd.ExcelFile(io.BytesIO(data), engine="calamine").sheet_names
    except Exception:
        raise PlannerError("This file could not be opened. Upload an Excel file (.xlsx).")


def empty_state():
    return {"raw": {}, "lots": pd.DataFrame(columns=LOT_COLS),
            "log": pd.DataFrame(columns=LOG_COLS), "settings": dict(SETTINGS),
            "save_no": 0, "saved_at": "", "notes": []}


def load_planner(data):
    """Read a Planner file, or the Kanban workbook the first time."""
    sheets = {norm(s): s for s in sheet_names(data)}
    st = empty_state()
    problems = []
    for tab, needed in RAW_TABS.items():
        s = sheets.get(norm(tab))
        if s is None:
            problems.append(f"Tab '{tab}' is not in the file.")
            continue
        try:
            st["raw"][tab] = tidy(pick_table(read_raw(data, s), needed, tab), tab)
        except PlannerError as e:
            problems.append(str(e))
    if problems:
        raise PlannerError("\n\n".join(problems))
    if "applots" in sheets:
        lots = pd.read_excel(io.BytesIO(data), sheet_name=sheets["applots"], engine="calamine")
        st["lots"] = clean_lots(lots)
        if "applog" in sheets:
            log = pd.read_excel(io.BytesIO(data), sheet_name=sheets["applog"], engine="calamine")
            st["log"] = log.reindex(columns=LOG_COLS)
        if "appsettings" in sheets:
            s = pd.read_excel(io.BytesIO(data), sheet_name=sheets["appsettings"], engine="calamine")
            for k, v in zip(s["Setting"], s["Value"]):
                if k in SETTINGS:
                    st["settings"][k] = int(num(v))
        if "appinfo" in sheets:
            i = pd.read_excel(io.BytesIO(data), sheet_name=sheets["appinfo"], engine="calamine")
            info = dict(zip(i["Item"], i["Value"]))
            st["save_no"] = int(num(info.get("Save number")))
            st["saved_at"] = str(info.get("Saved at", ""))
    elif "deliveryraw" in sheets:
        st["lots"] = lots_from_delivery_raw(read_raw(data, sheets["deliveryraw"]))
        st["notes"].append(f"First use: {len(st['lots'])} lots were copied from Delivery_Raw. "
                           "Remove any that already have a GRN, or they count twice.")
    return st


def clean_lots(df):
    df = df.reindex(columns=LOT_COLS).copy()
    df["Material"] = df["Material"].map(code)
    df["PO Number"] = df["PO Number"].map(code)
    df["Quantity"] = df["Quantity"].map(num)
    df["Arrival Date"] = df["Arrival Date"].map(day)
    for c in ("Lot ID", "Vendor", "Remarks"):
        df[c] = df[c].map(lambda v: "" if blank(v) else str(v))
    df["Status"] = [s if s in STATUSES else "Planned" for s in df["Status"]]
    df = df[df["Material"] != ""].reset_index(drop=True)
    used = [int(m.group(1)) for m in (re.fullmatch(r"L(\d+)", x) for x in df["Lot ID"]) if m]
    n, seen = max(used, default=0), set()
    for i in df.index:
        lot = df.at[i, "Lot ID"]
        if not lot or lot in seen:
            n += 1
            df.at[i, "Lot ID"] = f"L{n:05d}"
        seen.add(df.at[i, "Lot ID"])
    return df


def lots_from_delivery_raw(raw):
    cols = ["Component", "Dispatching Vendor", "From PO", "Remarks", "Qunatity", "Coming On"]
    # 'Coming On' and 'Coming on' both exist; pick_table keeps the first, which is the typed one
    d = pick_table(raw, cols, "Delivery_Raw")
    out = pd.DataFrame({"Lot ID": "", "Material": d["Component"], "Vendor": d["Dispatching Vendor"],
                        "PO Number": d["From PO"], "Quantity": d["Qunatity"].map(num),
                        "Arrival Date": d["Coming On"], "Status": "Planned",
                        "Remarks": d["Remarks"]})
    return clean_lots(out[out["Quantity"] > 0])


def add_dump(state, tab, data):
    """Put a fresh SAP export in its tab. Returns a sentence saying what happened."""
    last = None
    for s in sheet_names(data):
        try:
            new = tidy(pick_table(read_raw(data, s), RAW_TABS[tab], tab), tab)
            break
        except PlannerError as e:
            last = e
    else:
        raise last or PlannerError(f"No data found for '{tab}'.")
    if new.empty:
        raise PlannerError(f"The file for '{tab}' has headers but no rows. Nothing was changed.")
    if tab == "RM to SF-311" and "311" not in set(new["Movement Type"]):
        raise PlannerError("This file has no 311 movements, so it was not used for 'RM to SF-311'.")
    if tab == "GRN-101" and "101" not in set(new["Movement Type"]):
        raise PlannerError("This file has no 101 movements, so it was not used for 'GRN-101'.")
    if tab in ("Inventory Dump", "SF01 Inventory"):
        want = "RM01" if tab == "Inventory Dump" else "SF01"
        loc = next((c for c in new if norm(c) == "storagelocation"), None)
        if loc is not None and want not in set(new[loc].astype(str)):
            raise PlannerError(f"This file has no {want} stock, so it was not used for '{tab}'.")
    old = state["raw"].get(tab)
    if tab in HISTORY and old is not None and len(old):
        dates = [d for d in new["Posting Date"] if d]
        if not dates:
            raise PlannerError(f"No posting dates could be read in the file for '{tab}'.")
        lo, hi = min(dates), max(dates)
        kept = old[[d is not None and not (lo <= d <= hi) for d in old["Posting Date"]]]
        new = pd.concat([kept, new], ignore_index=True)
        msg = f"{tab}: replaced {lo:%d %b} to {hi:%d %b}, kept {len(kept):,} rows from other dates."
    else:
        msg = f"{tab}: replaced with {len(new):,} rows."
    state["raw"][tab] = new
    return msg


# ---------- saving ----------
def save_planner(state, now):
    """Build the Planner file as bytes. Values only, no formulas."""
    buf = io.BytesIO()
    save_no = state["save_no"] + 1
    with pd.ExcelWriter(buf, engine="xlsxwriter", date_format="dd-mm-yyyy",
                        datetime_format="dd-mm-yyyy",
                        engine_kwargs={"options": {"strings_to_formulas": False,
                                                   "strings_to_urls": False}}) as w:
        for tab in RAW_TABS:
            state["raw"][tab].to_excel(w, sheet_name=tab, index=False)
        state["lots"].to_excel(w, sheet_name="App_Lots", index=False)
        state["log"].to_excel(w, sheet_name="App_Log", index=False)
        pd.DataFrame({"Setting": list(state["settings"]),
                      "Value": list(state["settings"].values())}
                     ).to_excel(w, sheet_name="App_Settings", index=False)
        pd.DataFrame({"Item": ["Save number", "Saved at"],
                      "Value": [save_no, now.strftime("%d %b %Y, %H:%M")]}
                     ).to_excel(w, sheet_name="App_Info", index=False)
    return buf.getvalue(), save_no


# ---------- calculations ----------
def month_columns(fc):
    """Monthly projections are the date columns to the left of 'Material Code'."""
    cols = []
    for c in list(fc.columns)[:list(fc.columns).index("Material Code")]:
        d = day(c) if re.match(r"\d{4}-\d\d-\d\d", str(c)) else None
        if d:
            cols.append((date(d.year, d.month, 1), c))
    return sorted(cols)


def run_rates(raw, settings):
    """Use per working day, one row per material and one column per month."""
    fc, bom = raw["Forecast"], raw["Box<>Comp"]
    months = month_columns(fc)
    if not months:
        raise PlannerError("No monthly projection dates were found in 'Forecast'.")
    after = list(fc.columns)[list(fc.columns).index("Current DRR") + 1:]
    days = [c for c in after if re.match(r"\d{4}-\d\d-\d\d", str(c))]
    sku = pd.DataFrame({"SKU": fc["Material Code"]})
    for i, (m, c) in enumerate(months):
        rate = fc[c].map(num) / settings["Working days per month"]
        if i == 0 and days:  # this month: whichever is higher, plan or recent pace
            pace = fc[days].map(num)
            pace = pace.where(pace > 0).mean(axis=1).fillna(0)  # days with no plan are skipped
            rate = pd.concat([rate, pace], axis=1).max(axis=1)
        sku[m] = rate
    sku = sku.groupby("SKU", as_index=False).sum()
    j = bom[["Material", "Component", "Comp. Qty (BUn)"]].merge(
        sku, left_on="Material", right_on="SKU", how="inner")
    for m, _ in months:
        j[m] = j[m] * j["Comp. Qty (BUn)"]
    return j.groupby("Component")[[m for m, _ in months]].sum()


def rate_on(rates_row, d):
    if d.weekday() == 6:  # Sunday
        return 0.0
    months = [m for m in rates_row.index if m <= d]
    return float(rates_row[months[-1]] if months else rates_row.iloc[0])


def next_working(d, n):
    while n > 0:
        d += timedelta(days=1)
        if d.weekday() != 6:
            n -= 1
    return d


def project(stock, rates_row, lots, plan_date, settings):
    """Closing stock for each day. Material counts from the day its GRN is expected."""
    arrivals, late = {}, 0
    for q, d, s in zip(lots["Quantity"], lots["Arrival Date"], lots["Status"]):
        if s not in OPEN_STATUSES:
            continue
        if s == "Arrived, GRN pending":
            usable = next_working(plan_date, settings["GRN days"])
        elif d is None or d < plan_date:
            late += 1
            continue
        else:
            usable = next_working(d, settings["GRN days"])
        arrivals[usable] = arrivals.get(usable, 0) + q
    rows, s = [], stock
    for i in range(settings["Days to project"]):
        d = plan_date + timedelta(days=i)
        use = rate_on(rates_row, d)
        s += arrivals.get(d, 0) - use
        rows.append((d, arrivals.get(d, 0), use, s))
    return pd.DataFrame(rows, columns=["Date", "Usable arrivals", "Use", "Closing stock"]), late


def plan(state, plan_date):
    """One row per material, sorted by the day it runs out."""
    raw, cfg = state["raw"], state["settings"]
    rates = run_rates(raw, cfg)
    inv = raw["Inventory Dump"]
    inv = inv[inv["Storage location"].astype(str) == "RM01"]
    stock = inv.groupby("Material")["Unrestricted"].sum()
    qc = inv.groupby("Material")["Quality Inspection"].sum()
    line = raw["SF01 Inventory"].groupby("Material")["Unrestricted"].sum()
    po = raw["Open PO"]
    po = po[po["Deletion indicator"].map(blank) & po["Item Category"].map(blank)]
    open_po = po.groupby("Material")["Still to be delivered (qty)"].sum()
    vm = raw["VendorMaster1"].groupby("Item Code")[["Total Lead time", "Min Inventory new"]].max()
    bom = raw["Box<>Comp"].drop_duplicates("Component").set_index("Component")
    by_mat = dict(tuple(state["lots"].groupby("Material"))) if len(state["lots"]) else {}
    none = state["lots"].iloc[:0]
    out = []
    for m, r in rates.iterrows():
        if r.max() <= 0:
            continue
        today_rate = rate_on(r, plan_date if plan_date.weekday() != 6 else plan_date + timedelta(1))
        lead = float(vm["Total Lead time"].get(m, 0))
        min_days = float(vm["Min Inventory new"].get(m, 0))
        p, late = project(float(stock.get(m, 0)), r, by_mat.get(m, none), plan_date, cfg)
        # minimum follows the run rate of each month
        minimum = [min_days * rate_on(r, d if d.weekday() != 6 else d + timedelta(1)) for d in p["Date"]]
        below = p[p["Closing stock"] < minimum]
        short = p[p["Closing stock"] < -1e-6]
        need = below["Date"].iloc[0] if len(below) else None
        out_day = short["Date"].iloc[0] if len(short) else None
        order_by = need - timedelta(days=int(math.ceil(lead)) + cfg["GRN days"]) if need else None
        earliest = plan_date + timedelta(days=int(math.ceil(lead)) + cfg["GRN days"])
        if m not in vm.index:
            action = "Add lead time and minimum days"
        elif out_day and out_day <= earliest:
            action = "Urgent: runs out before a normal order can arrive"
        elif order_by and order_by <= plan_date:
            action = "Plan a lot today"
        elif order_by and order_by <= plan_date + timedelta(days=7):
            action = f"Plan a lot by {order_by:%d %b}"
        else:
            action = "OK for now"
        out.append({"Material": m, "Description": bom["Object description"].get(m, ""),
                    "Unit": bom["Base Unit of Measure"].get(m, ""),
                    "RM01 stock": float(stock.get(m, 0)), "QC hold": float(qc.get(m, 0)),
                    "Line stock": float(line.get(m, 0)), "Use per day": today_rate,
                    "Minimum": min_days * today_rate, "Lead time": lead,
                    "Open PO": float(open_po.get(m, 0)), "Goes below minimum": need,
                    "Runs out": out_day, "Late lots": late, "Action": action})
    df = pd.DataFrame(out)
    if df.empty:
        raise PlannerError("No material has any use. Check that 'Forecast' material codes "
                           "match the ones in 'Box<>Comp'.")
    far = date(9999, 1, 1)
    df["_a"] = [d or far for d in df["Runs out"]]
    df["_b"] = [d or far for d in df["Goes below minimum"]]
    return df.sort_values(["_a", "_b", "Material"]).drop(columns=["_a", "_b"]).reset_index(drop=True)


def checks(state, plan_date):
    """List of (level, message, table or None)."""
    raw, out = state["raw"], []
    fc, bom, vm, inv = raw["Forecast"], raw["Box<>Comp"], raw["VendorMaster1"], raw["Inventory Dump"]
    months = [c for _, c in month_columns(fc)]
    used = fc[fc[months].map(num).sum(axis=1) > 0]
    miss = used[~used["Material Code"].isin(bom["Material"])]
    if len(miss):
        out.append(("Fix", f"{len(miss)} SKUs in the forecast have no BOM. Their materials are not in the plan.",
                    miss[["item_sku", "Material Code"]]))
    comps = set(bom.loc[bom["Material"].isin(used["Material Code"]), "Component"])
    nov = bom[bom["Component"].isin(comps - set(vm["Item Code"]))].drop_duplicates("Component")
    if len(nov):
        out.append(("Fix", f"{len(nov)} materials have no lead time or minimum days in VendorMaster1.",
                    nov[["Component", "Object description"]]))
    dup = bom[bom.duplicated(["Material", "Component"], keep=False)]
    if len(dup):
        out.append(("Check", f"{len(dup)} BOM rows repeat the same SKU and material. Their quantities are added.",
                    dup[["Material", "Component", "Comp. Qty (BUn)"]]))
    unit = next((c for c in inv if norm(c) == "baseunitofmeasure"), None)
    if unit:
        u = inv.drop_duplicates("Material").set_index("Material")[unit]
        b = bom.drop_duplicates("Component")[["Component", "Object description", "Base Unit of Measure"]].copy()
        b["Stock unit"] = b["Component"].map(u)
        bad = b[b["Stock unit"].notna() & (b["Stock unit"].astype(str) != b["Base Unit of Measure"].astype(str))]
        if len(bad):
            out.append(("Fix", f"{len(bad)} materials use one unit in stock and another in the BOM.", bad))
    neg = inv[inv["Unrestricted"] < 0]
    if len(neg):
        out.append(("Check", f"{len(neg)} stock rows are negative.", neg[["Material", "Unrestricted"]]))
    for tab in HISTORY:
        ds = [d for d in raw[tab]["Posting Date"] if d]
        if not ds or max(ds) < plan_date - timedelta(days=2):
            when = f"{max(ds):%d %b}" if ds else "unknown"
            out.append(("Fix", f"'{tab}' looks old. Its latest posting date is {when}.", None))
    if "102" not in set(raw["GRN-101"]["Movement Type"]):
        out.append(("Check", "The GRN dump has no 102 movements. If you export only 101, cancelled GRNs still look received.", None))
    lots = state["lots"]
    live = lots[lots["Status"].isin(OPEN_STATUSES[:2])]
    late = live[[d is None or d < plan_date for d in live["Arrival Date"]]]
    if len(late):
        out.append(("Fix", f"{len(late)} lots are past their arrival date or have none. The plan ignores them until you update them.",
                    late[["Lot ID", "Material", "Vendor", "Quantity", "Arrival Date"]]))
    odd = lots[lots["Status"].isin(OPEN_STATUSES) & ~lots["Material"].isin(bom["Component"])]
    if len(odd):
        out.append(("Check", f"{len(odd)} lots are for materials that are not in the BOM.",
                    odd[["Lot ID", "Material", "Quantity"]]))
    return out


def log_lot_changes(state, old, new, now):
    a, b = old.set_index("Lot ID"), new.set_index("Lot ID")
    stamp, rows = now.strftime("%d-%m-%Y %H:%M"), []
    for i in b.index.difference(a.index):
        rows.append((stamp, "Lot added", i, "", "", f"{b.at[i, 'Material']} x {b.at[i, 'Quantity']:g}"))
    for i in a.index.difference(b.index):
        rows.append((stamp, "Lot deleted", i, "", f"{a.at[i, 'Material']} x {a.at[i, 'Quantity']:g}", ""))
    for i in b.index.intersection(a.index):
        for c in b.columns:
            if a.at[i, c] != b.at[i, c]:
                rows.append((stamp, "Lot changed", i, c, str(a.at[i, c]), str(b.at[i, c])))
    if rows:
        add = pd.DataFrame(rows, columns=LOG_COLS)
        state["log"] = add if state["log"].empty else pd.concat([state["log"], add], ignore_index=True)
    return len(rows)
