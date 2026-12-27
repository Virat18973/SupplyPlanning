from datetime import datetime
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st

import engine as en

st.set_page_config(page_title="Supply planner", layout="wide")
IST = ZoneInfo("Asia/Kolkata")
S = st.session_state


def now():
    return datetime.now(IST).replace(tzinfo=None)


def changed(n=1):
    S.unsaved = S.get("unsaved", 0) + n
    S.pop("ready", None)


def downloaded():
    S.state["save_no"] = S.ready["no"]
    S.state["saved_at"] = S.ready["at"]
    S.unsaved = 0
    S.pop("ready", None)


# ---------- sidebar ----------
with st.sidebar:
    st.title("Supply planner")
    up = st.file_uploader("Planner file", type=["xlsx"], key="planner",
                          help="Yesterday's Planner file. The first time, use the Kanban workbook downloaded as Excel.")
    if up is not None and S.get("file_id") != up.file_id:
        if S.get("unsaved"):
            st.warning(f"You have {S.unsaved} unsaved changes. Opening this file drops them.")
        if not S.get("unsaved") or st.button("Open it anyway"):
            try:
                with st.spinner("Reading the file"):
                    loaded = en.load_planner(up.getvalue())
                S.state, S.file_id = loaded, up.file_id
                S.unsaved = 1 if loaded["notes"] else 0  # lots copied from Kanban need saving
                S.pop("ready", None)
                S.lot_version = S.get("lot_version", 0) + 1
            except en.PlannerError as e:
                st.error(str(e))
                if "state" in S:
                    st.info("Your current plan is unchanged.")

    if "state" in S:
        s = S.state
        if s["save_no"]:
            st.caption(f"Save no. {s['save_no']}, {s['saved_at']}. Check this is your latest file.")
        plan_date = st.date_input("Plan from", value=now().date(), format="DD/MM/YYYY")
        st.divider()
        if S.get("unsaved"):
            st.warning(f"Changes not saved: {S.unsaved}")
        else:
            st.success("Nothing to save")
        if st.button("Prepare file to save", width="stretch"):
            with st.spinner("Writing the Excel file"):
                t = now()
                data, no = en.save_planner(s, t)
                S.ready = {"data": data, "no": no, "at": t.strftime("%d %b %Y, %H:%M"),
                           "name": f"Planner_{t:%Y-%m-%d_%H%M}.xlsx"}
        if "ready" in S:
            st.download_button("Download " + S.ready["name"], S.ready["data"], S.ready["name"],
                               on_click=downloaded, type="primary", width="stretch")

if "state" not in S:
    st.header("Upload your Planner file to start")
    st.write("Use yesterday's Planner file, or the Kanban workbook downloaded as Excel if this is the first time. "
             "Download the file again before you close this page. Refreshing the page clears everything that is not saved.")
    st.stop()

s = S.state
for n in s["notes"]:
    st.info(n)

try:
    table = en.plan(s, plan_date)
    problems = en.checks(s, plan_date)
except en.PlannerError as e:
    table, problems = None, []
    st.error(str(e))

fix = sum(p[0] == "Fix" for p in problems)
today, material, lots_tab, data_tab = st.tabs(
    ["Today", "Material", "Lots", f"Data ({fix} to fix)" if fix else "Data"])

DATE = st.column_config.DateColumn(format="DD MMM")
NUM = st.column_config.NumberColumn(format="localized")
COLS = {"Goes below minimum": DATE, "Runs out": DATE, "Lead time": st.column_config.NumberColumn(format="%d days"),
        **{c: NUM for c in ("RM01 stock", "QC hold", "Line stock", "Use per day", "Minimum", "Open PO")}}

# ---------- today ----------
with today:
    if table is not None:
        urgent = table["Action"].str.startswith("Urgent").sum()
        due = (table["Action"] == "Plan a lot today").sum()
        a, b, c = st.columns(3)
        a.metric("Run out before an order can arrive", int(urgent))
        b.metric("Need a lot planned today", int(due))
        c.metric("Late lots", int(table["Late lots"].sum()))
        only = st.toggle("Show only materials that need action", value=True)
        find = st.text_input("Find a material", placeholder="Code or description")
        view = table
        if only:
            view = view[view["Action"] != "OK for now"]
        if find:
            hit = view["Material"].str.contains(find, case=False, regex=False) | \
                  view["Description"].astype(str).str.contains(find, case=False, regex=False)
            view = view[hit]
        first = ["Material", "Description", "Action", "Runs out", "Goes below minimum"]
        view = view[first + [c for c in view if c not in first]]
        st.dataframe(view.round(1), hide_index=True, width="stretch", column_config=COLS)
        st.caption("Sorted by the day stock runs out. Stock is RM01 unrestricted only. QC hold is not counted.")

# ---------- material ----------
with material:
    if table is not None:
        names = dict(zip(table["Material"], table["Description"].astype(str)))
        m = st.selectbox("Material", list(names), format_func=lambda x: f"{x}  {names[x]}")
        row = table[table["Material"] == m].iloc[0]
        st.subheader(row["Action"])
        k = st.columns(4)
        k[0].metric("RM01 stock", f"{row['RM01 stock']:,.0f}")
        k[1].metric("Use per working day", f"{row['Use per day']:,.1f}")
        k[2].metric("Minimum stock", f"{row['Minimum']:,.0f}")
        k[3].metric("Runs out", f"{row['Runs out']:%d %b}" if row["Runs out"] else
                    f"After {s['settings']['Days to project']} days")
        mine = s["lots"][s["lots"]["Material"] == m]
        rates = en.run_rates(s["raw"], s["settings"]).loc[m]
        p, _ = en.project(row["RM01 stock"], rates, mine, plan_date, s["settings"])
        chart = p[["Date", "Closing stock"]].assign(**{"Minimum stock": row["Minimum"]})
        st.line_chart(chart, x="Date", y=["Closing stock", "Minimum stock"], color=["#1B48B8", "#D9580F"])
        with st.expander("Day-by-day numbers"):
            st.dataframe(p.round(1), hide_index=True, width="stretch", column_config={"Date": DATE})
        left, right = st.columns(2)
        left.write("**Lots for this material**")
        left.dataframe(mine.drop(columns="Material"), hide_index=True, column_config={"Arrival Date": DATE})
        po = s["raw"]["Open PO"]
        po = po[(po["Material"] == m) & (po["Still to be delivered (qty)"] > 0)
                & po["Deletion indicator"].map(en.blank) & po["Item Category"].map(en.blank)]
        right.write("**Open POs**")
        right.dataframe(po[["Purchasing Document", "Supplier/Supplying Plant", "Still to be delivered (qty)"]],
                        hide_index=True)

# ---------- lots ----------
with lots_tab:
    st.write("Add, change or delete lots here, then press **Apply changes**. "
             "When a GRN is done, set the lot to **Received** so it is not counted twice.")
    edited = st.data_editor(
        s["lots"], num_rows="dynamic", hide_index=True, width="stretch",
        key=f"lots_{S.get('lot_version', 0)}",
        column_config={
            "Lot ID": st.column_config.TextColumn(disabled=True, help="Filled in by the app"),
            "Material": st.column_config.TextColumn(required=True),
            "Quantity": st.column_config.NumberColumn(min_value=0),
            "Arrival Date": st.column_config.DateColumn(format="DD/MM/YYYY"),
            "Status": st.column_config.SelectboxColumn(options=en.STATUSES, default="Planned")})
    if st.button("Apply changes", type="primary"):
        new = en.clean_lots(edited)
        known = set(s["raw"]["Box<>Comp"]["Component"])
        live = new["Status"].isin(en.OPEN_STATUSES)
        bad = new[live & ((new["Quantity"] <= 0) | new["Arrival Date"].isna() | ~new["Material"].isin(known))]
        fresh = bad[~bad["Lot ID"].isin(s["lots"]["Lot ID"])]
        if len(fresh):
            st.error("Not applied. Each new lot needs a material code from the BOM, a quantity and an arrival date. "
                     "Check: " + ", ".join(fresh["Material"]))
        else:
            n = en.log_lot_changes(s, s["lots"], new, now())
            if n:
                s["lots"] = new
                S.lot_version = S.get("lot_version", 0) + 1
                changed(n)
                st.rerun()
            st.info("No changes to apply.")

# ---------- data ----------
with data_tab:
    st.subheader("Checks")
    if table is not None and not problems:
        st.success("No problems found.")
    for level, msg, tbl in problems:
        (st.error if level == "Fix" else st.warning)(msg)
        if tbl is not None:
            with st.expander(f"Show {len(tbl)} rows"):
                st.dataframe(tbl, hide_index=True, width="stretch")

    st.subheader("Add today's SAP dumps")
    st.write("Upload the exports as SAP gives them. A file with a problem is not used, and the old data stays.")
    with st.form("dumps", clear_on_submit=True):
        cols = st.columns(len(en.DAILY))
        files = {t: c.file_uploader(t, type=["xlsx"], key="up_" + t) for t, c in zip(en.DAILY, cols)}
        go = st.form_submit_button("Update data", type="primary")
    if go:
        S.messages = []
        for t, f in files.items():
            if f is None:
                continue
            try:
                S.messages.append((True, en.add_dump(s, t, f.getvalue())))
                changed()
            except en.PlannerError as e:
                S.messages.append((False, str(e)))
        st.rerun()
    for ok, msg in S.get("messages", []):
        (st.success if ok else st.error)(msg)

    st.subheader("Settings")
    with st.form("settings"):
        c = st.columns(3)
        wd = c[0].number_input("Working days per month", 1, 31, s["settings"]["Working days per month"],
                               help="Monthly projection is divided by this. Kanban uses 25.")
        grn = c[1].number_input("GRN days", 0, 10, s["settings"]["GRN days"],
                                help="Working days from arrival until the material can be used.")
        horizon = c[2].number_input("Days to project", 30, 180, s["settings"]["Days to project"])
        if st.form_submit_button("Save settings"):
            new = {"Working days per month": int(wd), "GRN days": int(grn), "Days to project": int(horizon)}
            n = sum(new[k] != s["settings"][k] for k in new)
            if n:
                s["settings"] = new
                changed(n)
                st.rerun()

    st.subheader("Change log")
    st.dataframe(s["log"].iloc[::-1].astype(str), hide_index=True, width="stretch")
