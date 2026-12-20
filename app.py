"""
Primavera P6 Project Progress Dashboard
=======================================
Run:   streamlit run p6_dashboard.py
Needs: pip install streamlit pandas numpy plotly openpyxl

Input  : (a) P6 spreadsheet export (.xlsx / .csv)  -> columns are auto-mapped, you can override in the sidebar
         (b) native P6 .xer file                    -> parsed directly (WBS, Activity Codes, Resources, Float)
         Optional: a second sheet / file with resource assignments (one row per activity-resource pair).

Rules followed
  * Source data is never modified; every calculation lives in new columns.
  * Overall / group progress is WEIGHTED (sum(weight*progress)/sum(weight)), never a simple average.
  * Missing information is reported in the Data Validation tab, never invented.
"""
import html
import io
import os
import re
from datetime import datetime
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import plotly.io as pio
import streamlit as st

# ----------------------------------------------------------------------------------------------
# 1. FIELD MAPPING
# ----------------------------------------------------------------------------------------------
def norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


ALIASES = {
    "id": ["activityid", "taskid", "taskcode", "id"],
    "name": ["activityname", "taskname", "name", "description"],
    "wbs": ["wbs", "wbscode", "wbspath", "wbsname"],
    "sub_wbs": ["subwbs", "wbslevel2"],
    "status": ["activitystatus", "status", "statuscode"],
    "bl_start": ["baselinestart", "blstart", "bl1start", "baselinestartdate", "blprojectstart"],
    "bl_finish": ["baselinefinish", "blfinish", "bl1finish", "baselinefinishdate", "blprojectfinish"],
    "act_start": ["actualstart", "actstart"],
    "act_finish": ["actualfinish", "actfinish"],
    "start": ["start", "earlystart", "currentstart", "remainingearlystart"],
    "finish": ["finish", "earlyfinish", "currentfinish", "remainingearlyfinish"],
    "orig_dur": ["originalduration", "plannedduration", "budgeteddurations"],
    "rem_dur": ["remainingduration"],
    "pct": ["complete", "percentcomplete", "pctcomplete", "actualprogress", "actualcomplete"],
    "phys_pct": ["physicalcomplete", "physicalpercentcomplete", "physicalpctcomplete"],
    "planned_pct": ["plannedprogress", "plannedpercentcomplete", "plannedcomplete", "plannedpct"],
    "budget_units": ["budgetedunits", "budgetedlaborunits", "budgetedtotalunits", "plannedunits"],
    "actual_units": ["actualunits", "actuallaborunits", "actualtotalunits"],
    "remain_units": ["remainingunits", "remaininglaborunits"],
    "float": ["totalfloat", "float"],
    "resource": ["resource", "resourceid", "resourcename", "primaryresource"],
}
LABELS = {
    "id": "Activity ID", "name": "Activity Name", "wbs": "WBS", "sub_wbs": "Sub-WBS (optional)",
    "status": "Activity Status", "bl_start": "Baseline Start", "bl_finish": "Baseline Finish",
    "act_start": "Actual Start", "act_finish": "Actual Finish", "start": "Current Start (forecast)",
    "finish": "Current Finish (forecast)", "orig_dur": "Original Duration", "rem_dur": "Remaining Duration",
    "pct": "% Complete (reported)", "phys_pct": "Physical % Complete", "planned_pct": "Planned % (if available)",
    "budget_units": "Budgeted Units", "actual_units": "Actual Units", "remain_units": "Remaining Units",
    "float": "Total Float", "resource": "Resource (if one per activity)",
}
DATE_FIELDS = ["bl_start", "bl_finish", "act_start", "act_finish", "start", "finish"]
NUM_FIELDS = ["orig_dur", "rem_dur", "pct", "phys_pct", "planned_pct", "budget_units",
              "actual_units", "remain_units", "float"]
RES_ALIASES = {
    "id": ["activityid", "taskid", "taskcode"],
    "resource": ["resourceid", "resourcename", "resource", "rsrcname"],
    "budget_units": ["budgetedunits", "budgetedquantity", "plannedunits", "targetqty"],
    "actual_units": ["actualunits", "actualquantity", "actualqty"],
}
STATUSES = ["Completed", "In Progress", "Not Started"]
STATUS_COLORS = {"Completed": "#2a9d8f", "In Progress": "#e9a23b", "Not Started": "#b8c2d1"}
PLAN_C, ACT_C = "#1b365d", "#2a9d8f"


def auto_map(cols, aliases):
    n = {norm(c): c for c in cols}
    out = {}
    for field, al in aliases.items():
        out[field] = next((n[a] for a in al if a in n), None)
    return out


# ----------------------------------------------------------------------------------------------
# 2. LOADERS
# ----------------------------------------------------------------------------------------------
def parse_xer(raw: bytes):
    """Parse an .xer file into {table_name: DataFrame}."""
    tabs, cur = {}, None
    for line in raw.decode("cp1252", errors="replace").splitlines():
        if line.startswith("%T"):
            cur = line.split("\t")[1].strip()
            tabs[cur] = {"cols": [], "rows": []}
        elif line.startswith("%F") and cur:
            tabs[cur]["cols"] = line.split("\t")[1:]
        elif line.startswith("%R") and cur:
            tabs[cur]["rows"].append(line.split("\t")[1:])
    out = {}
    for k, v in tabs.items():
        n = len(v["cols"])
        rows = [(r + [""] * n)[:n] for r in v["rows"]]
        out[k] = pd.DataFrame(rows, columns=v["cols"]).replace("", np.nan)
    return out


def build_from_xer(tabs, hours_per_day=8.0, proj_id=None):
    t = tabs["TASK"].copy()
    if proj_id is not None and "proj_id" in t:
        t = t[t["proj_id"].astype(str) == str(proj_id)].copy()
    notes = []
    # WBS hierarchy: one column per level ("WBS L1", "WBS L2", ...) labelled "code – name"; project root skipped
    if "PROJWBS" in tabs:
        w = tabs["PROJWBS"].drop_duplicates("wbs_id").set_index("wbs_id")

        def plist(i):
            parts, seen = [], set()
            while i in w.index and i not in seen:
                seen.add(i)
                if w.at[i, "proj_node_flag"] != "Y":
                    sn = str(w.at[i, "wbs_short_name"])
                    nm = w.at[i, "wbs_name"] if "wbs_name" in w.columns else np.nan
                    parts.append(f"{sn} – {nm}" if pd.notna(nm) and str(nm) != sn else sn)
                i = w.at[i, "parent_wbs_id"]
            return parts[::-1]

        pl = t["wbs_id"].map(plist)
        t["wbs"] = pl.map(lambda p: ".".join(x.split(" – ")[0] for x in p))
        t["_wbs_leaf"] = pl.map(lambda p: p[-1] if p else np.nan)
        for k in range(min(int(pl.map(len).max()) if len(pl) else 0, 8)):
            t[f"WBS L{k + 1}"] = pl.map(lambda p, k=k: p[k] if len(p) > k else np.nan)
    g = lambda c: t[c] if c in t else pd.Series(np.nan, index=t.index)
    cols = {
        "id": g("task_code"), "name": g("task_name"), "wbs": t.get("wbs", np.nan),
        "status": g("status_code").map({"TK_NotStart": "Not Started", "TK_Active": "In Progress",
                                        "TK_Complete": "Completed"}),
        "bl_start": g("target_start_date"), "bl_finish": g("target_end_date"),
        "act_start": g("act_start_date"), "act_finish": g("act_end_date"),
        "start": g("early_start_date"), "finish": g("early_end_date"),
        "orig_dur": pd.to_numeric(g("target_drtn_hr_cnt"), errors="coerce") / hours_per_day,
        "rem_dur": pd.to_numeric(g("remain_drtn_hr_cnt"), errors="coerce") / hours_per_day,
        "phys_pct": g("phys_complete_pct"),
        "budget_units": g("target_work_qty"), "actual_units": g("act_work_qty"),
        "remain_units": g("remain_work_qty"),
        "float": pd.to_numeric(g("total_float_hr_cnt"), errors="coerce") / hours_per_day,
        "_task_id": g("task_id"),
    }
    for c in t.columns:
        if c.startswith("WBS L") or c == "_wbs_leaf":
            cols[c] = t[c]
    df = pd.DataFrame(cols)
    notes.append(f"XER: durations and float converted from hours using {hours_per_day:g} h/day.")
    # Activity codes -> one column per code type, values labelled "code – description"
    code_cols = []
    if all(k in tabs for k in ("TASKACTV", "ACTVCODE", "ACTVTYPE")):
        ac = tabs["ACTVCODE"].copy()
        nm = ac["actv_code_name"] if "actv_code_name" in ac else pd.Series(np.nan, index=ac.index)
        ac["label"] = np.where(nm.notna() & (nm != ac["short_name"]), ac["short_name"] + " – " + nm.astype(str),
                               ac["short_name"])
        m = (tabs["TASKACTV"][["task_id", "actv_code_type_id", "actv_code_id"]]
             .merge(ac[["actv_code_id", "label"]], on="actv_code_id")
             .merge(tabs["ACTVTYPE"][["actv_code_type_id", "actv_code_type"]], on="actv_code_type_id"))
        piv = m.pivot_table(index="task_id", columns="actv_code_type", values="label", aggfunc="first")
        code_cols = list(piv.columns)
        df = df.merge(piv, left_on="_task_id", right_index=True, how="left")
    # Resource assignments
    res = None
    if "TASKRSRC" in tabs and "RSRC" in tabs:
        r = tabs["TASKRSRC"].merge(tabs["RSRC"][["rsrc_id", "rsrc_name"]], on="rsrc_id", how="left")
        num = lambda c: pd.to_numeric(r[c], errors="coerce").fillna(0) if c in r else 0
        r["actual_units"] = num("act_reg_qty") + num("act_ot_qty")
        r["budget_units"] = num("target_qty")
        r = r.merge(df[["_task_id", "id"]], left_on="task_id", right_on="_task_id", how="left").dropna(subset=["id"])
        res = r[["id", "rsrc_name", "budget_units", "actual_units"]].rename(columns={"rsrc_name": "resource"})
    dd = None
    if "PROJECT" in tabs and "last_recalc_date" in tabs["PROJECT"]:
        pj = tabs["PROJECT"]
        if proj_id is not None and "proj_id" in pj:
            pj = pj[pj["proj_id"].astype(str) == str(proj_id)]
        dd = pd.to_datetime(pj["last_recalc_date"], errors="coerce").max()
    return df.drop(columns=["_task_id"]), res, code_cols, dd, notes


# ----------------------------------------------------------------------------------------------
# 3. CALCULATION ENGINE
# ----------------------------------------------------------------------------------------------
def to_frac(s):
    s = pd.to_numeric(s, errors="coerce")
    return s / 100.0 if s.max() > 1.5 else s  # values > 1.5 are assumed to be percentages


def derive_status(d):
    if d["status"].notna().any():
        s = d["status"].astype(str).str.lower()
        out = np.where(s.str.contains("complet"), "Completed",
                       np.where(s.str.contains("progress|active"), "In Progress",
                                np.where(s.str.contains("not"), "Not Started", None)))
        out = pd.Series(out, index=d.index)
        fill = derive_from_dates(d)
        return out.fillna(fill)
    return derive_from_dates(d)


def derive_from_dates(d):
    return pd.Series(np.where(d["act_finish"].notna(), "Completed",
                              np.where(d["act_start"].notna(), "In Progress", "Not Started")), index=d.index)


def actual_fraction(d, basis):
    if basis == "Physical % Complete":
        f = to_frac(d["phys_pct"])
    elif basis == "Units % Complete":
        act = pd.to_numeric(d["actual_units"], errors="coerce")
        if d["remain_units"].notna().any():
            tot = act + pd.to_numeric(d["remain_units"], errors="coerce")
        else:
            tot = pd.to_numeric(d["budget_units"], errors="coerce")
        f = act / tot.replace(0, np.nan)
    elif basis == "Duration % Complete":
        od, rd = pd.to_numeric(d["orig_dur"], errors="coerce"), pd.to_numeric(d["rem_dur"], errors="coerce")
        f = 1 - rd / od.replace(0, np.nan)
    else:
        f = to_frac(d["pct"])
    f = f.clip(0, 1)
    f = f.where(d["_status"] != "Completed", 1.0).where(d["_status"] != "Not Started", 0.0)
    return f.fillna(0.0)


def planned_fraction(d, dd):
    if d["planned_pct"].notna().any():
        return to_frac(d["planned_pct"]).clip(0, 1).fillna(0.0)
    s, f = d["bl_start"], d["bl_finish"]
    dur = (f - s).dt.total_seconds()
    el = (dd - s).dt.total_seconds()
    frac = np.where(dur > 0, np.clip(el / dur.replace(0, np.nan), 0, 1), np.where(dd >= f, 1.0, 0.0))
    frac = pd.Series(frac, index=d.index)
    return frac.where(s.notna() & f.notna(), 0.0).fillna(0.0)


def compute(df, dd, basis, weight_basis, tol_pct, near_crit_days):
    d = df.copy()
    d["_status"] = derive_status(d)
    if weight_basis == "Budgeted Units" and pd.to_numeric(d["budget_units"], errors="coerce").sum() > 0:
        w = pd.to_numeric(d["budget_units"], errors="coerce")
    elif weight_basis == "Original Duration" and pd.to_numeric(d["orig_dur"], errors="coerce").sum() > 0:
        w = pd.to_numeric(d["orig_dur"], errors="coerce")
    else:
        w = pd.Series(1.0, index=d.index)
    d["w"] = w.fillna(0.0)
    d["actual_frac"] = actual_fraction(d, basis)
    d["planned_frac"] = planned_fraction(d, dd)
    d["earned"] = d["w"] * d["actual_frac"]
    d["plan_w"] = d["w"] * d["planned_frac"]
    d["sv_pct"] = (d["actual_frac"] - d["planned_frac"]) * 100
    fc_finish = d["act_finish"].fillna(d["finish"])
    d["finish_delay_d"] = (fc_finish - d["bl_finish"]).dt.days
    d["start_delay_d"] = (d["act_start"].fillna(d["start"]) - d["bl_start"]).dt.days
    not_done = d["_status"] != "Completed"
    d["behind"] = not_done & ((d["planned_frac"] - d["actual_frac"]) * 100 > tol_pct)
    d["late_start"] = ((d["act_start"] - d["bl_start"]).dt.days > 0) | \
                      ((d["_status"] == "Not Started") & (d["bl_start"] < dd))
    d["late_finish"] = d["finish_delay_d"] > 0
    d["delayed"] = d["behind"] | d["late_start"] | d["late_finish"]
    fl = pd.to_numeric(d["float"], errors="coerce")
    d["critical"] = not_done & (fl <= 0)
    d["near_critical"] = not_done & (fl > 0) & (fl <= near_crit_days)
    return d


def group_progress(d, col):
    g = d.groupby(col, dropna=False).agg(
        Activities=("id", "count"), Completed=("_status", lambda s: (s == "Completed").sum()),
        In_Progress=("_status", lambda s: (s == "In Progress").sum()),
        Not_Started=("_status", lambda s: (s == "Not Started").sum()),
        Delayed=("delayed", "sum"), Weight=("w", "sum"), Earned=("earned", "sum"), PlanW=("plan_w", "sum"))
    wt = g["Weight"].replace(0, np.nan)
    g["Planned %"] = (g["PlanW"] / wt * 100).fillna(0).round(2)
    g["Actual %"] = (g["Earned"] / wt * 100).fillna(0).round(2)
    g["Variance %"] = (g["Actual %"] - g["Planned %"]).round(2)
    g["Status"] = np.where(g["Variance %"] < -5, "Behind", np.where(g["Variance %"] < 0, "Slightly Behind", "On/Ahead"))
    g = g.drop(columns=["Earned", "PlanW"]).rename(columns={"In_Progress": "In Progress", "Not_Started": "Not Started"})
    g.index = g.index.fillna("(blank)")
    return g.reset_index().rename(columns={g.index.name or "index": col})


def overall(d):
    W = d["w"].sum()
    if W == 0:
        return 0.0, 0.0
    return d["plan_w"].sum() / W * 100, d["earned"].sum() / W * 100


def scurve(d, dd, freq="M"):
    """Cumulative weighted planned (baseline, linear spread) and actual (linear from actual start) curves."""
    x = d.dropna(subset=["bl_start", "bl_finish"])
    W = d["w"].sum()
    if x.empty or W == 0:
        return None
    lo = min(x["bl_start"].min(), d["act_start"].min()) if d["act_start"].notna().any() else x["bl_start"].min()
    hi = max(x["bl_finish"].max(), dd)
    ends = pd.period_range(lo, hi, freq=freq).end_time.normalize()
    pts = pd.DatetimeIndex(sorted(set(ends) | {dd.normalize()}))
    t = (pts - lo).total_seconds().values / 86400.0

    def spread(s, f, tt):
        s = (s - lo).dt.total_seconds().values / 86400.0
        f = (f - lo).dt.total_seconds().values / 86400.0
        dur = (f - s)[:, None]
        with np.errstate(divide="ignore", invalid="ignore"):
            m = np.where(dur > 0, np.clip((tt[None, :] - s[:, None]) / dur, 0, 1),
                         (tt[None, :] >= f[:, None]).astype(float))
        return m

    plan = (x["w"].values[:, None] * spread(x["bl_start"], x["bl_finish"], t)).sum(0) / W * 100
    a = d.dropna(subset=["act_start"])
    t_act = np.minimum(t, (dd - lo).total_seconds() / 86400.0)
    end = a["act_finish"].fillna(dd)
    act = (a["earned"].values[:, None] * spread(a["act_start"], end, t_act)).sum(0) / W * 100
    out = pd.DataFrame({"Date": pts, "Planned Cum %": plan, "Actual Cum %": act})
    out["is_period_end"] = out["Date"].isin(ends)
    return out


def monthly_table(sc):
    if sc is None:
        return pd.DataFrame()
    m = sc[sc["is_period_end"]].copy()
    m["Month"] = m["Date"].dt.strftime("%Y-%m")
    m["Planned in Month %"] = m["Planned Cum %"].diff().fillna(m["Planned Cum %"])
    m["Actual in Month %"] = m["Actual Cum %"].diff().fillna(m["Actual Cum %"])
    m["Variance Cum %"] = m["Actual Cum %"] - m["Planned Cum %"]
    return m[["Month", "Planned in Month %", "Actual in Month %", "Planned Cum %", "Actual Cum %",
              "Variance Cum %"]].round(2)


def resource_table(res, d):
    if res is None or res.empty:
        return pd.DataFrame()
    r = res.merge(d[["id", "planned_frac", "actual_frac"]], on="id", how="inner")
    r["bu"] = pd.to_numeric(r["budget_units"], errors="coerce").fillna(0)
    r["au"] = pd.to_numeric(r["actual_units"], errors="coerce").fillna(0)
    r["pu"], r["eu"] = r["bu"] * r["planned_frac"], r["bu"] * r["actual_frac"]
    g = r.groupby("resource", dropna=False).agg(Assignments=("id", "count"), Budgeted=("bu", "sum"),
                                                 Actual=("au", "sum"), PlanU=("pu", "sum"), EarnU=("eu", "sum"))
    b = g["Budgeted"].replace(0, np.nan)
    g["Planned %"] = (g["PlanU"] / b * 100).fillna(0).round(2)
    g["Actual Progress %"] = (g["EarnU"] / b * 100).fillna(0).round(2)
    g["Variance %"] = (g["Actual Progress %"] - g["Planned %"]).round(2)
    g["Consumption % (Actual/Budget)"] = (g["Actual"] / b * 100).fillna(0).round(2)
    g["Remaining Budget"] = (g["Budgeted"] - g["Actual"]).round(2)
    return g.drop(columns=["PlanU", "EarnU"]).reset_index()


# ----------------------------------------------------------------------------------------------
# 4. DATA VALIDATION
# ----------------------------------------------------------------------------------------------
def validate(df, mapping, code_cols, res, dd, notes):
    rows = []
    add = lambda c, n, detail="": rows.append({"Check": c, "Count / Result": n, "Detail": detail})
    add("Total activity rows", len(df))
    add("Data date used", str(dd.date()))
    missing = [LABELS[k] for k, v in mapping.items() if v is None and k not in ("sub_wbs", "resource", "planned_pct")]
    add("Unmapped / unavailable fields", len(missing), ", ".join(missing) or "None")
    dup = df["id"].duplicated(keep=False)
    add("Duplicate Activity IDs", int(dup.sum()), ", ".join(map(str, df.loc[dup, "id"].unique()[:15])))
    add("Missing Activity ID", int(df["id"].isna().sum()))
    add("Missing WBS", int(df["wbs"].isna().sum()))
    for c in ("bl_start", "bl_finish"):
        add(f"Missing {LABELS[c]}", int(df[c].isna().sum()))
    add("Baseline finish < baseline start", int((df["bl_finish"] < df["bl_start"]).sum()))
    add("Actual finish < actual start", int((df["act_finish"] < df["act_start"]).sum()))
    add("Actual finish without actual start", int((df["act_finish"].notna() & df["act_start"].isna()).sum()))
    add("Actual start after data date", int((df["act_start"] > dd).sum()))
    add("Actual finish after data date", int((df["act_finish"] > dd).sum()))
    st_ = df["_status"]
    add("Completed but progress < 100%", int(((st_ == "Completed") & (df["actual_frac"] < 0.999)).sum()))
    add("Not Started with actual start", int(((st_ == "Not Started") & df["act_start"].notna()).sum()))
    add("Not Started with progress > 0", int(((st_ == "Not Started") & (df["actual_frac"] > 0)).sum()))
    add("Zero / missing weight (activities)", int((df["w"] <= 0).sum()))
    for c in code_cols:
        add(f"Missing Activity Code: {c}", int(df[c].isna().sum()))
    if res is not None and not res.empty:
        add("Activities without resource assignment", int((~df["id"].isin(res["id"])).sum()))
        add("Assignments referencing unknown Activity ID", int((~res["id"].isin(df["id"])).sum()))
    else:
        add("Resource assignments", "Not available", "Resource analysis limited")
    for n in notes:
        add("Note", "", n)
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------------------------
# 5. UI HELPERS
# ----------------------------------------------------------------------------------------------
def style_var(df, cols):
    def c(v):
        if isinstance(v, (int, float, np.floating)) and not pd.isna(v):
            return "color:#c8553d;font-weight:600" if v < 0 else ("color:#1f7a6e;font-weight:600" if v > 0 else "")
        return ""

    def s(v):
        return {"Behind": "background-color:#fbe3de", "Slightly Behind": "background-color:#fdf0d8",
                "On/Ahead": "background-color:#dff3ee"}.get(v, "")

    sty = df.style
    mapper = getattr(sty, "map", None) or sty.applymap
    sty = mapper(c, subset=[x for x in cols if x in df.columns])
    if "Status" in df.columns:
        sty = (getattr(sty, "map", None) or sty.applymap)(s, subset=["Status"])
    return sty


def show(df, var_cols=("Variance %", "SV %", "Variance Cum %")):
    st.dataframe(style_var(df, list(var_cols)), use_container_width=True, hide_index=True)


def to_excel(sheets):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, df in sheets.items():
            if df is not None and len(df):
                df.to_excel(xw, sheet_name=name[:31], index=False)
    return buf.getvalue()


def card(col, label, value, help_=None):
    col.metric(label, value, help=help_)


@st.cache_data(show_spinner=False)
def xer_projects(raw: bytes):
    """Projects contained in an XER (an export can hold several, e.g. baseline + current)."""
    tabs = parse_xer(raw)
    if "TASK" not in tabs:
        return []
    if "proj_id" not in tabs["TASK"]:
        return [(None, "Project")]
    names = {}
    if "PROJECT" in tabs and "proj_short_name" in tabs["PROJECT"]:
        names = dict(zip(tabs["PROJECT"]["proj_id"], tabs["PROJECT"]["proj_short_name"]))
    return [(pid, f"{names.get(pid, pid)}  ·  {n:,} activities")
            for pid, n in tabs["TASK"]["proj_id"].value_counts().items()]


@st.cache_data(show_spinner="Reading XER file...")
def read_xer(raw: bytes, hpd: float, proj_id):
    tabs = parse_xer(raw)
    if "TASK" not in tabs:
        raise ValueError("No TASK table found - is this a Primavera P6 .xer file?")
    df, res, code_cols, dd, notes = build_from_xer(tabs, hpd, proj_id)
    name = None
    if "PROJECT" in tabs and "proj_short_name" in tabs["PROJECT"]:
        pj = tabs["PROJECT"]
        if proj_id is not None and "proj_id" in pj:
            pj = pj[pj["proj_id"].astype(str) == str(proj_id)]
        if pj["proj_short_name"].notna().any():
            name = str(pj["proj_short_name"].dropna().iloc[0])
    return df, res, code_cols, dd, notes, name


def baseline_from_df(b):
    """Baseline schedule -> one row per Activity ID with its baseline dates, duration and units."""
    out = pd.DataFrame({"id": b["id"].astype(str),
                        "bl_start": pd.to_datetime(b["bl_start"], errors="coerce").fillna(pd.to_datetime(b["start"], errors="coerce")),
                        "bl_finish": pd.to_datetime(b["bl_finish"], errors="coerce").fillna(pd.to_datetime(b["finish"], errors="coerce")),
                        "bl_dur": pd.to_numeric(b["orig_dur"], errors="coerce"),
                        "bl_units": pd.to_numeric(b["budget_units"], errors="coerce")})
    return out.drop_duplicates("id")


def get_groq_key():
    """Key comes from Streamlit secrets / environment - never hard-code it."""
    try:
        if "GROQ_API_KEY" in st.secrets:
            return st.secrets["GROQ_API_KEY"]
    except Exception:
        pass
    return os.environ.get("GROQ_API_KEY")


def ask_groq(api_key, model, question, context):
    from groq import Groq
    client = Groq(api_key=api_key)
    resp = client.chat.completions.create(
        model=model, temperature=0.2,
        messages=[{"role": "system", "content":
                   "You are a senior project controls engineer. Answer ONLY from the project data given. "
                   "If something is not in the data, say so. Be concise and professional."},
                  {"role": "user", "content": f"PROJECT DATA:\n{context}\n\nQUESTION: {question}"}])
    return resp.choices[0].message.content



# ----------------------------------------------------------------------------------------------
# 6. THEME & UI COMPONENTS
# ----------------------------------------------------------------------------------------------
LOCAL_TZ = "Asia/Riyadh"          # timezone used for the header "reporting / last refresh" stamps
NAVY, TEAL, AMBER, RED, SLATE, BLUE = "#1b365d", "#2a9d8f", "#e9a23b", "#c8553d", "#8a97ab", "#3b82c4"

pio.templates["navy"] = go.layout.Template(layout=dict(
    font=dict(family="Inter, Segoe UI, Roboto, sans-serif", size=12, color="#334155"),
    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
    colorway=[NAVY, TEAL, AMBER, BLUE, RED, SLATE],
    xaxis=dict(gridcolor="#edf0f5", linecolor="#d5dbe5", zeroline=False),
    yaxis=dict(gridcolor="#edf0f5", linecolor="#d5dbe5", zeroline=False),
    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0, title_text=""),
    margin=dict(l=10, r=10, t=30, b=10),
    hoverlabel=dict(bgcolor="#0b1f3a", font_color="white")))
pio.templates.default = "navy"

THEME_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
html, body, .stApp, [class*="st-"] {font-family:'Inter','Segoe UI',Roboto,sans-serif;}
.stApp {background:#f3f5f9;}
.block-container {padding:1.1rem 2rem 3rem; max-width:1560px;}
header[data-testid="stHeader"] {background:transparent;}
#MainMenu, footer {visibility:hidden;}

/* sidebar */
section[data-testid="stSidebar"] {background:linear-gradient(185deg,#091a31 0%,#0f2a4d 100%);}
section[data-testid="stSidebar"] > div {padding-top:.4rem;}
.brand {display:flex; gap:12px; align-items:center; padding:.6rem .4rem 1rem;}
.brand .logo {width:38px; height:38px; border-radius:11px; background:linear-gradient(135deg,#3b82c4,#2a9d8f);
  display:flex; align-items:center; justify-content:center; font-weight:700; color:#fff; font-size:1.05rem;
  box-shadow:0 4px 10px rgba(0,0,0,.3);}
.brand .t {color:#fff; font-weight:700; font-size:1.02rem; line-height:1.1;}
.brand .s {color:#8fa6c4; font-size:.68rem; letter-spacing:.05em; text-transform:uppercase; margin-top:3px;}
.sb-sec {color:#7f96b6; font-size:.68rem; letter-spacing:.09em; text-transform:uppercase; font-weight:600;
  margin:1.1rem .3rem .4rem;}
section[data-testid="stSidebar"] div[role="radiogroup"] {gap:3px;}
section[data-testid="stSidebar"] div[role="radiogroup"] > label {padding:.55rem .8rem; border-radius:10px; width:100%;
  cursor:pointer; transition:background .15s;}
section[data-testid="stSidebar"] div[role="radiogroup"] > label:hover {background:rgba(255,255,255,.07);}
section[data-testid="stSidebar"] div[role="radiogroup"] > label > div:first-child {display:none;}
section[data-testid="stSidebar"] div[role="radiogroup"] > label:has(input:checked) {
  background:rgba(91,155,213,.20); box-shadow:inset 3px 0 0 #5b9bd5;}
section[data-testid="stSidebar"] div[role="radiogroup"] > label:has(input:checked) p {color:#fff; font-weight:600;}
section[data-testid="stSidebar"] [data-testid="stExpander"] {border:1px solid rgba(255,255,255,.10);
  border-radius:12px; background:rgba(255,255,255,.04);}

/* top bar */
.topbar {display:flex; justify-content:space-between; align-items:center; gap:18px; flex-wrap:wrap;
  background:linear-gradient(120deg,#0b1f3a 0%,#1b365d 70%,#24508a 100%); border-radius:18px; padding:18px 24px;
  color:#fff; box-shadow:0 10px 28px rgba(11,31,58,.22); margin-bottom:1.1rem;}
.topbar .proj {font-size:1.45rem; font-weight:700; letter-spacing:-.01em;}
.topbar .sub {font-size:.76rem; color:#a9bdd9; margin-top:3px; letter-spacing:.04em;}
.chips {display:flex; gap:10px; flex-wrap:wrap;}
.chip {background:rgba(255,255,255,.09); border:1px solid rgba(255,255,255,.14); border-radius:12px;
  padding:8px 14px; min-width:128px;}
.chip span {display:block; font-size:.64rem; letter-spacing:.08em; text-transform:uppercase; color:#9fb4d1;}
.chip b {font-size:.92rem; font-weight:600;}
.chip.hl {border-color:rgba(233,162,59,.7); background:rgba(233,162,59,.16);}
.chip.hl b {color:#ffd89a;}

/* page title */
.pg {margin:.2rem 0 .9rem;} .pg .h {font-size:1.25rem; font-weight:700; color:#0b1f3a;}
.pg .d {font-size:.82rem; color:#64748b; margin-top:2px;}

/* cards */
.kpi {background:#fff; border:1px solid #e3e8f0; border-top:3px solid var(--c); border-radius:14px;
  padding:14px 16px 13px; box-shadow:0 1px 2px rgba(16,24,40,.04),0 6px 16px rgba(16,24,40,.05); height:100%;}
.kpi .l {font-size:.68rem; letter-spacing:.07em; text-transform:uppercase; color:#64748b; font-weight:600;}
.kpi .v {font-size:1.75rem; font-weight:700; color:#0b1f3a; line-height:1.15; margin-top:5px;}
.kpi .s {font-size:.76rem; color:#7a8699; margin-top:3px;}
.kpi .pb {margin-top:9px;} .kpi .pl {display:flex; justify-content:space-between; font-size:.78rem; color:#475569;}
.kpi .pl b {color:#0b1f3a;}
.track {height:9px; background:#e9edf4; border-radius:99px; overflow:hidden; margin-top:4px;}
.fill {height:100%; border-radius:99px;}
.pill {display:inline-block; padding:2px 10px; border-radius:99px; font-size:.72rem; font-weight:600;}
.pill.g {background:#dff3ee; color:#1f7a6e;} .pill.r {background:#fbe3de; color:#a8402b;}
[data-testid="stVerticalBlockBorderWrapper"] {border-radius:14px !important; border:1px solid #e3e8f0 !important;
  background:#fff; box-shadow:0 1px 2px rgba(16,24,40,.04),0 6px 16px rgba(16,24,40,.04);}
.ph {display:flex; justify-content:space-between; align-items:baseline; margin-bottom:.2rem;}
.ph span {font-size:.95rem; font-weight:600; color:#0b1f3a;} .ph small {color:#8793a6; font-size:.74rem;}
[data-testid="stDataFrame"] {border-radius:10px; overflow:hidden;}
.stDownloadButton button, .stButton button {border-radius:10px; font-weight:600;}
</style>
"""

BRAND = ('<div class="brand"><div class="logo">PC</div><div><div class="t">Project Controls</div>'
         '<div class="s">Planning &amp; Progress · EPC</div></div></div><div class="sb-sec">Navigation</div>')

NAV = [("Executive Summary", ":material/space_dashboard:"), ("Progress Analysis", ":material/trending_up:"),
       ("Baseline Comparison", ":material/compare_arrows:"), ("WBS & Activity Codes", ":material/account_tree:"), ("Resources", ":material/engineering:"),
       ("Schedule Performance", ":material/schedule:"), ("Monthly Progress", ":material/calendar_month:"),
       ("Data Validation", ":material/fact_check:"), ("Formulas & Assumptions", ":material/functions:"),
       ("AI Insights", ":material/auto_awesome:")]
PAGE_DESC = {
    "Executive Summary": "Portfolio-level status, S-curve and key risks at the data date",
    "Progress Analysis": "Weighted planned vs actual progress at project, status and activity level",
    "Baseline Comparison": "Updated schedule vs baseline: start, finish and duration variances",
    "WBS & Activity Codes": "Progress by WBS, Sub-WBS and Activity Code / Discipline",
    "Resources": "Budgeted vs actual units and resource-wise progress",
    "Schedule Performance": "Delays against baseline, critical and near-critical activities",
    "Monthly Progress": "Period and cumulative planned vs actual progress",
    "Data Validation": "Completeness and consistency checks on the source schedule",
    "Formulas & Assumptions": "Calculation methodology and known limitations",
    "AI Insights": "Natural-language summary and Q&A on the filtered data",
}


def now_local():
    try:
        return datetime.now(ZoneInfo(LOCAL_TZ))
    except Exception:
        return datetime.now()


def kpi(col, label, value, sub="", tone=NAVY):
    col.markdown(f'<div class="kpi" style="--c:{tone}"><div class="l">{html.escape(label)}</div>'
                 f'<div class="v">{value}</div><div class="s">{sub}</div></div>', unsafe_allow_html=True)


def progress_card(col, P, A):
    def bar(lbl, v, c):
        return (f'<div class="pb"><div class="pl"><span>{lbl}</span><b>{v:.1f}%</b></div>'
                f'<div class="track"><div class="fill" style="width:{min(max(v,0),100):.1f}%;background:{c}"></div></div></div>')
    col.markdown(f'<div class="kpi" style="--c:{NAVY}"><div class="l">Overall weighted progress</div>'
                 f'{bar("Planned", P, NAVY)}{bar("Actual", A, TEAL)}</div>', unsafe_allow_html=True)


def panel(title, sub=""):
    c = st.container(border=True)
    c.markdown(f'<div class="ph"><span>{html.escape(title)}</span><small>{html.escape(sub)}</small></div>',
               unsafe_allow_html=True)
    return c


def plot(host, fig, h=340):
    fig.update_layout(height=h)
    host.plotly_chart(fig, use_container_width=True, config={"displaylogo": False})


def page_title(name):
    st.markdown(f'<div class="pg"><div class="h">{html.escape(name)}</div>'
                f'<div class="d">{html.escape(PAGE_DESC[name])}</div></div>', unsafe_allow_html=True)


def draw_header(host, name, rep, dd, refresh, basis, baseline=None):
    chip = lambda l, v, hl="": f'<div class="chip {hl}"><span>{l}</span><b>{v}</b></div>'
    fmt = lambda x, f: x.strftime(f) if x is not None and not pd.isna(x) else "—"
    host.markdown(
        f'<div class="topbar"><div><div class="proj">{html.escape(str(name))}</div>'
        f'<div class="sub">PLANNING &amp; PROJECT CONTROLS DASHBOARD</div></div><div class="chips">'
        f'{chip("Reporting date", fmt(rep, "%d %b %Y"))}{chip("Data date", fmt(dd, "%d %b %Y"), "hl")}'
        f'{chip("Progress basis", html.escape(basis) if basis else "—")}'
        f'{chip("Baseline", html.escape(str(baseline)) if baseline else "—")}'
        f'{chip("Last refresh", fmt(refresh, "%d %b %Y · %H:%M"))}</div></div>', unsafe_allow_html=True)


# ----------------------------------------------------------------------------------------------
# 7. APP
# ----------------------------------------------------------------------------------------------
def clear_filters():
    for k in [k for k in st.session_state if str(k).startswith("f_")]:
        del st.session_state[k]


def main():
    st.set_page_config(page_title="Project Controls Dashboard", page_icon=":material/analytics:",
                       layout="wide", initial_sidebar_state="expanded")
    st.markdown(THEME_CSS, unsafe_allow_html=True)
    sb = st.sidebar
    sb.markdown(BRAND, unsafe_allow_html=True)
    opts = [f"{ic} {nm}" for nm, ic in NAV]
    page = NAV[opts.index(sb.radio("Navigation", opts, label_visibility="collapsed"))][0]
    sb.markdown('<div class="sb-sec">Workspace</div>', unsafe_allow_html=True)
    hpd = sb.number_input("Hours per day (XER durations)", 1.0, 24.0, 8.0)
    hdr = st.empty()

    # ---------------- the two upload tabs ----------------
    loaded = st.session_state.get("up_upd") is not None
    up_bl = up = None
    pid_bl = pid_up = None
    with st.expander(":material/upload_file: Upload Primavera XER files", expanded=not loaded):
        t_bl, t_up = st.tabs(["①  Baseline XER", "②  Updated XER"])
        with t_bl:
            up_bl = st.file_uploader("Baseline schedule (.xer)", type=["xer"], key="up_bl")
            if up_bl is not None:
                pr = xer_projects(up_bl.getvalue())
                if len(pr) > 1:
                    pid_bl = st.selectbox("This file holds several projects - choose the baseline project",
                                          [p[0] for p in pr], format_func=dict(pr).get, key="pid_bl")
                elif pr:
                    pid_bl = pr[0][0]
        with t_up:
            up = st.file_uploader("Updated schedule (.xer)", type=["xer"], key="up_upd")
            if up is not None:
                pr = xer_projects(up.getvalue())
                if len(pr) > 1:
                    pid_up = st.selectbox("This file holds several projects - choose the updated project",
                                          [p[0] for p in pr], format_func=dict(pr).get, key="pid_up")
                elif pr:
                    pid_up = pr[0][0]
    if up is None:
        draw_header(hdr, "Project", now_local(), None, now_local(), None)
        with panel("Get started", "two files are all you need"):
            st.markdown("Upload your **Baseline XER** in tab ① and your **Updated XER** in tab ② above. "
                        "WBS levels, Activity Codes and Resources become filters automatically. "
                        "The baseline is optional, but without it nothing can be compared.")
        return

    sig = (up.name, up.size, up_bl.name if up_bl else None, up_bl.size if up_bl else None)
    if st.session_state.get("sig") != sig:
        st.session_state["sig"], st.session_state["refresh"] = sig, now_local()

    try:
        df, res, code_cols, dd_file, notes, proj_default = read_xer(up.getvalue(), hpd, pid_up)
    except Exception as e:
        st.error(f"Updated XER could not be read: {e}")
        return
    proj_default = proj_default or "Project"
    wbs_cols = [c for c in df.columns if c.startswith("WBS L")]
    mapping = {k: (k if k in df.columns and df[k].notna().any() else None) for k in ALIASES}
    for k in ALIASES:
        if k not in df.columns:
            df[k] = np.nan
    for c in DATE_FIELDS:
        df[c] = pd.to_datetime(df[c], errors="coerce")
    for c in NUM_FIELDS:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df["id"] = df["id"].astype(str)
    if res is not None:
        res = res.copy()
        res["id"] = res["id"].astype(str)

    # ---------------- baseline merge ----------------
    bl, bl_deleted, baseline_label = None, pd.DataFrame(), None
    df["bl_dur"], df["bl_units"] = df["orig_dur"], np.nan
    if up_bl is not None:
        try:
            braw = read_xer(up_bl.getvalue(), hpd, pid_bl)[0]
            braw["id"] = braw["id"].astype(str)
            bl = baseline_from_df(braw)
        except Exception as e:
            st.error(f"Baseline XER could not be read: {e}")
    if bl is not None:
        baseline_label = up_bl.name
        df = df.drop(columns=["bl_start", "bl_finish", "bl_dur", "bl_units"]).merge(
            bl[["id", "bl_start", "bl_finish", "bl_dur", "bl_units"]], on="id", how="left")
        df["budget_units"] = df["budget_units"].fillna(df["bl_units"])
        bl_deleted = bl[~bl["id"].isin(df["id"])]
        notes.append(f"Baseline '{up_bl.name}': {int(df['bl_start'].notna().sum())} activities matched by Activity ID; "
                     f"{int(df['bl_start'].isna().sum())} new in update (no baseline dates); "
                     f"{len(bl_deleted)} in baseline but missing from update.")
    else:
        notes.append("No baseline XER uploaded: planned dates are the updated file's own target dates, so the "
                     "comparison with baseline is not meaningful.")

    # ---------------- settings ----------------
    basis_opts = []
    if df["phys_pct"].notna().any(): basis_opts.append("Physical % Complete")
    if df["actual_units"].notna().any(): basis_opts.append("Units % Complete")
    if df["orig_dur"].notna().any() and df["rem_dur"].notna().any(): basis_opts.append("Duration % Complete")
    if not basis_opts:
        draw_header(hdr, proj_default, now_local(), None, st.session_state["refresh"], None)
        st.error("The updated XER has no progress fields (physical %, units or durations).")
        return
    dd_default = dd_file if dd_file is not None and not pd.isna(dd_file) else \
        max([df[c].max() for c in ("act_start", "act_finish") if df[c].notna().any()] or [pd.Timestamp.today()])
    with sb.expander(":material/settings: Settings"):
        proj_name = st.text_input("Project name", proj_default)
        rep_date = pd.Timestamp(st.date_input("Reporting date", now_local().date()))
        dd = pd.Timestamp(st.date_input("Data date", pd.Timestamp(dd_default).date()))
        basis = st.selectbox("Actual progress basis", basis_opts)
        weight_basis = st.selectbox("Weighting basis", ["Budgeted Units", "Original Duration", "Equal weight"])
        tol = st.slider("'Behind' tolerance (% pts)", 0.0, 10.0, 1.0, 0.5)
        near = st.number_input("Near-critical if float <= (days)", 1, 100, 10)
        freq = st.radio("S-curve interval", ["M", "W"], format_func=lambda x: "Monthly" if x == "M" else "Weekly",
                        horizontal=True)
        wl = st.number_input("WBS level used in charts / tables", 1, max(1, len(wbs_cols)), 1) if wbs_cols else 1

    # WBS / Sub-WBS used by the charts: chosen level and the one below it (falls back to the deepest node)
    leaf = df["_wbs_leaf"] if "_wbs_leaf" in df else pd.Series(np.nan, index=df.index)
    lv = lambda n: df[f"WBS L{n}"] if f"WBS L{n}" in df else pd.Series(np.nan, index=df.index)
    df["WBS"] = lv(wl).fillna(leaf)
    df["Sub-WBS"] = lv(wl + 1).fillna(df["WBS"])

    d_all = compute(df, dd, basis, weight_basis, tol, near)
    draw_header(hdr, proj_name, rep_date, dd, st.session_state["refresh"], basis, baseline_label)
    if sb.button(":material/refresh: Refresh data", use_container_width=True):
        st.session_state["refresh"] = now_local()
        st.rerun()

    # ---------------- filters ----------------
    d, active = d_all, []

    def msel(host, label, key, options):
        k = f"f_{key}"
        st.session_state[k] = [v for v in st.session_state.get(k, []) if v in options]
        sel = host.multiselect(label, options, key=k)
        if sel:
            active.append(f"{label}: {len(sel)}")
        return sel

    with st.expander(":material/filter_alt: Filters  -  every page, chart and table follows these", expanded=True):
        c1, c2 = st.columns([4, 1])
        q = c1.text_input("Search Activity ID or name", key="f_q", placeholder="e.g. A1020 or Excavation")
        c2.write("")
        c2.button(":material/restart_alt: Reset all", on_click=clear_filters, use_container_width=True)
        if q:
            d = d[d["id"].str.contains(q, case=False, regex=False) | d["name"].astype(str).str.contains(q, case=False, regex=False)]
            active.append(f"Search: {q}")
        f_wbs, f_code, f_stat, f_res = st.tabs(["WBS / Phase levels", f"Activity Codes ({len(code_cols)})",
                                               "Status & Flags", "Resource & Period"])
        with f_wbs:
            if not wbs_cols:
                st.caption("No WBS hierarchy found in this XER.")
            cols = st.columns(4)
            for i, c in enumerate(wbs_cols):          # cascading: each level lists only what is left
                sel = msel(cols[i % 4], f"WBS Level {i + 1}", c, sorted(d[c].dropna().astype(str).unique()))
                if sel:
                    d = d[d[c].astype(str).isin(sel)]
        with f_code:
            if not code_cols:
                st.caption("No Activity Codes are assigned in this XER.")
            cols = st.columns(4)
            for i, c in enumerate(code_cols):
                sel = msel(cols[i % 4], c, f"code_{c}", sorted(d[c].dropna().astype(str).unique()))
                if sel:
                    d = d[d[c].astype(str).isin(sel)]
        with f_stat:
            a1, a2, a3 = st.columns(3)
            sel = msel(a1, "Activity Status", "status", [x for x in STATUSES if x in set(d["_status"])])
            if sel:
                d = d[d["_status"].isin(sel)]
            flags = {"Critical": "critical", "Near-critical": "near_critical", "Delayed (any)": "delayed",
                     "Behind schedule": "behind", "Late start": "late_start", "Late finish vs baseline": "late_finish"}
            sel = msel(a2, "Show only (match any)", "flags", list(flags))
            if sel:
                m_ = pd.Series(False, index=d.index)
                for x in sel:
                    m_ |= d[flags[x]].fillna(False).astype(bool)
                d = d[m_]
            lo_p, hi_p = a3.slider("Actual progress range (%)", 0, 100, (0, 100), key="f_prog")
            if (lo_p, hi_p) != (0, 100):
                d = d[(d["actual_frac"] * 100 >= lo_p) & (d["actual_frac"] * 100 <= hi_p)]
                active.append(f"Progress {lo_p}-{hi_p}%")
        with f_res:
            r1, r2 = st.columns(2)
            if res is not None and not res.empty:
                rsel = msel(r1, "Resource", "res", sorted(res["resource"].dropna().astype(str).unique()))
                if rsel:
                    d = d[d["id"].isin(res.loc[res["resource"].astype(str).isin(rsel), "id"].unique())]
            else:
                r1.caption("No resource assignments in this XER.")
            lo, hi = d_all["bl_start"].min(), d_all["bl_finish"].max()
            if pd.notna(lo) and pd.notna(hi):
                dbasis = r2.radio("Period applies to", ["Baseline dates", "Current dates"], horizontal=True, key="f_pb")
                rng = r2.date_input("Date period (activities overlapping it)", (lo.date(), hi.date()), key="f_rng")
                if isinstance(rng, tuple) and len(rng) == 2 and (rng[0], rng[1]) != (lo.date(), hi.date()):
                    a, b = pd.Timestamp(rng[0]), pd.Timestamp(rng[1])
                    s_, f_ = (d["bl_start"], d["bl_finish"]) if dbasis == "Baseline dates" else \
                             (d["act_start"].fillna(d["start"]), d["act_finish"].fillna(d["finish"]))
                    d = d[(f_ >= a) & (s_ <= b)]
                    active.append(f"Period {rng[0]:%d %b %y} - {rng[1]:%d %b %y}")
        if active:
            st.markdown("**Active filters:** " + "  ·  ".join(active))
    if d.empty:
        st.warning("No activities match the selected filters. Use **Reset all** to clear them.")
        return
    res_f = res[res["id"].isin(d["id"])] if res is not None else None
    P, A = overall(d)
    st.caption(f"Showing **{len(d):,}** of {len(d_all):,} activities  ·  weighting: {weight_basis}")

    # ---------------- shared tables (also used by the Excel export) ----------------
    status = "Behind" if A - P < -5 else ("Slightly Behind" if A - P < 0 else "On/Ahead")
    ov = pd.DataFrame([{"Total Activities": len(d), "Total Weight": round(d["w"].sum(), 2), "Planned %": round(P, 2),
                        "Actual %": round(A, 2), "Variance %": round(A - P, 2), "Status": status}])
    cols_s = ["id", "name", "WBS", "_status", "bl_start", "bl_finish", "act_start", "act_finish", "finish",
              "planned_frac", "actual_frac", "sv_pct", "start_delay_d", "finish_delay_d", "float"]
    names_s = ["Activity ID", "Activity Name", "WBS", "Status", "Baseline Start", "Baseline Finish", "Actual Start",
               "Actual Finish", "Forecast Finish", "Planned %", "Actual %", "SV %", "Start Delay (d)",
               "Finish Delay (d)", "Total Float (d)"]

    def tbl(mask, sort):
        t = d.loc[mask, cols_s].copy()
        t["planned_frac"], t["actual_frac"] = (t["planned_frac"] * 100).round(2), (t["actual_frac"] * 100).round(2)
        t["sv_pct"] = t["sv_pct"].round(2)
        t.columns = names_s
        for c_ in ["Baseline Start", "Baseline Finish", "Actual Start", "Actual Finish", "Forecast Finish"]:
            t[c_] = t[c_].dt.date
        return t.sort_values(sort)

    delayed_t = tbl(d["delayed"], "SV %")
    crit_t = tbl(d["critical"] | d["near_critical"], "Total Float (d)")
    mt = monthly_table(scurve(d, dd, "M"))
    cmp = d.copy()
    cmp["fc_start"] = cmp["act_start"].fillna(cmp["start"])
    cmp["fc_finish"] = cmp["act_finish"].fillna(cmp["finish"])
    cmp["start_var"] = (cmp["fc_start"] - cmp["bl_start"]).dt.days
    cmp["finish_var"] = (cmp["fc_finish"] - cmp["bl_finish"]).dt.days
    cmp["dur_var"] = cmp["orig_dur"] - cmp["bl_dur"]
    cmp_t = cmp[["id", "name", "WBS", "_status", "bl_start", "fc_start", "start_var", "bl_finish", "fc_finish",
                 "finish_var", "bl_dur", "orig_dur", "dur_var"]].copy()
    cmp_t.columns = ["Activity ID", "Activity Name", "WBS", "Status", "Baseline Start", "Current Start", "Start Var (d)",
                     "Baseline Finish", "Current Finish", "Finish Var (d)", "Baseline Dur", "Current Dur", "Dur Var"]
    for c_ in ["Baseline Start", "Current Start", "Baseline Finish", "Current Finish"]:
        cmp_t[c_] = cmp_t[c_].dt.date
    cmp_t = cmp_t.sort_values("Finish Var (d)", ascending=False)
    val = validate(d_all, mapping, code_cols, res, dd, notes)

    page_title(page)

    # ================= EXECUTIVE SUMMARY =================
    if page == "Executive Summary":
        n = len(d)
        pc = lambda x: f"{x / n * 100:.0f}% of activities" if n else ""
        c = st.columns(6)
        kpi(c[0], "Total Activities", f"{n:,}", "in current view")
        kpi(c[1], "Completed", f"{(d['_status']=='Completed').sum():,}", pc((d['_status'] == 'Completed').sum()), TEAL)
        kpi(c[2], "In Progress", f"{(d['_status']=='In Progress').sum():,}", pc((d['_status'] == 'In Progress').sum()), AMBER)
        kpi(c[3], "Not Started", f"{(d['_status']=='Not Started').sum():,}", pc((d['_status'] == 'Not Started').sum()), SLATE)
        kpi(c[4], "Delayed", f"{int(d['delayed'].sum()):,}", "behind / late start / late finish", RED)
        kpi(c[5], "Critical", f"{int(d['critical'].sum()):,}", "total float ≤ 0", RED)
        st.write("")
        bu = pd.to_numeric(d["budget_units"], errors="coerce").sum()
        au = pd.to_numeric(d["actual_units"], errors="coerce").sum()
        c = st.columns([2.2, 1, 1, 1, 1])
        progress_card(c[0], P, A)
        sv = A - P
        kpi(c[1], "Schedule Variance", f"{sv:+.2f}%",
            f'<span class="pill {"g" if sv >= 0 else "r"}">{"Ahead / on plan" if sv >= 0 else "Behind plan"}</span>',
            TEAL if sv >= 0 else RED)
        kpi(c[2], "Budgeted Units", f"{bu:,.0f}", "total budget", BLUE)
        kpi(c[3], "Actual Units", f"{au:,.0f}", "consumed to date", BLUE)
        kpi(c[4], "Units Consumed", f"{(au / bu * 100 if bu else 0):.1f}%", "actual ÷ budget", BLUE)
        st.write("")
        l, r = st.columns([2, 1])
        sc = scurve(d, dd, freq)
        with l:
            p = panel("Overall project S-curve", "cumulative weighted progress %")
            if sc is not None:
                fig = go.Figure()
                fig.add_scatter(x=sc["Date"], y=sc["Planned Cum %"], name="Planned", line=dict(color=NAVY, width=3))
                fa = sc[sc["Date"] <= dd]
                fig.add_scatter(x=fa["Date"], y=fa["Actual Cum %"], name="Actual", line=dict(color=TEAL, width=3),
                                fill="tozeroy", fillcolor="rgba(42,157,143,.10)")
                fig.add_shape(type="line", x0=dd, x1=dd, y0=0, y1=1, yref="paper",
                              line=dict(color=AMBER, width=2, dash="dash"))
                fig.add_annotation(x=dd, y=1, yref="paper", text="Data date", showarrow=False, yanchor="bottom",
                                   font=dict(color="#b9791a", size=11))
                fig.update_yaxes(range=[0, 105], ticksuffix="%")
                plot(p, fig, 360)
            else:
                p.info("Baseline dates required for the S-curve.")
        cnt = d["_status"].value_counts().reindex(STATUSES).fillna(0).reset_index()
        cnt.columns = ["Status", "Activities"]
        with r:
            p2 = panel("Activity status", "share of activities")
            fig = go.Figure(go.Pie(labels=cnt["Status"], values=cnt["Activities"], hole=0.62, sort=False,
                                   marker=dict(colors=[STATUS_COLORS[s] for s in cnt["Status"]],
                                               line=dict(color="#fff", width=2)), textinfo="percent"))
            fig.add_annotation(text=f"<b>{n:,}</b><br>activities", showarrow=False, font=dict(size=14, color=NAVY))
            fig.update_layout(legend=dict(orientation="h", y=-0.05))
            plot(p2, fig, 360)
        l, r = st.columns([2, 1])
        wb = group_progress(d, "WBS")
        with l:
            p = panel("WBS-wise planned vs actual", "weighted %")
            fig = go.Figure([go.Bar(name="Planned %", x=wb["WBS"].astype(str), y=wb["Planned %"], marker_color=NAVY),
                             go.Bar(name="Actual %", x=wb["WBS"].astype(str), y=wb["Actual %"], marker_color=TEAL)])
            fig.update_layout(barmode="group", bargap=0.3)
            fig.update_yaxes(ticksuffix="%")
            plot(p, fig, 340)
        with r:
            p = panel("Attention required", "most behind schedule")
            w = d[d["delayed"]].sort_values("sv_pct").head(7)[["id", "name", "sv_pct"]].copy()
            w["sv_pct"] = w["sv_pct"].round(1)
            w.columns = ["ID", "Activity", "SV %"]
            with p:
                if w.empty:
                    st.success("No delayed activities in the current view.")
                else:
                    show(w)

    # ================= PROGRESS ANALYSIS =================
    elif page == "Progress Analysis":
        with panel("Overall project progress", f"basis: {basis}"):
            show(ov)
        with panel("Activity status summary"):
            show(group_progress(d, "_status").rename(columns={"_status": "Activity Status"}))
        al = d[["id", "name", "WBS", "Sub-WBS", "_status", "w", "planned_frac", "actual_frac", "sv_pct"]].copy()
        al["planned_frac"], al["actual_frac"] = (al["planned_frac"] * 100).round(2), (al["actual_frac"] * 100).round(2)
        al["sv_pct"] = al["sv_pct"].round(2)
        al.columns = ["Activity ID", "Activity Name", "WBS", "Sub-WBS", "Status", "Weight", "Planned %", "Actual %", "SV %"]
        with panel("Activity-level progress", f"{len(al):,} activities"):
            show(al)

    # ================= BASELINE COMPARISON =================
    elif page == "Baseline Comparison":
        if bl is None:
            st.warning("No baseline file loaded. Upload your **Baseline P6 file** in the sidebar (Data source → 2). "
                       "Until then planned dates come from the updated file itself, so there is nothing to compare.")
        matched = cmp["bl_start"].notna() & cmp["bl_finish"].notna()
        m = cmp[matched]
        pf_bl, pf_fc = m["bl_finish"].max(), m["fc_finish"].max()
        pvar = (pf_fc - pf_bl).days if pd.notna(pf_bl) and pd.notna(pf_fc) else None
        c = st.columns(6)
        kpi(c[0], "Matched Activities", f"{int(matched.sum()):,}", "found in baseline")
        kpi(c[1], "New Activities", f"{int((~matched).sum()):,}", "not in baseline", AMBER)
        kpi(c[2], "Deleted Activities", f"{len(bl_deleted):,}", "in baseline only", SLATE)
        kpi(c[3], "Finish Slipped", f"{int((m['finish_var'] > 0).sum()):,}", f"avg {m['finish_var'].mean():+.1f} d" if len(m) else "", RED)
        kpi(c[4], "Start Slipped", f"{int((m['start_var'] > 0).sum()):,}", f"avg {m['start_var'].mean():+.1f} d" if len(m) else "", AMBER)
        kpi(c[5], "Project Finish Variance", f"{pvar:+d} d" if pvar is not None else "—",
            f"BL {pf_bl:%d %b %y} → FC {pf_fc:%d %b %y}" if pvar is not None else "", RED if (pvar or 0) > 0 else TEAL)
        st.write("")
        gb = st.selectbox("Compare by", ["WBS", "Sub-WBS", "WBS (full path)"] + code_cols)
        gcol = {"WBS (full path)": "wbs"}.get(gb, gb)
        g = m.groupby(gcol, dropna=False).agg(Activities=("id", "count"), Avg_Start_Var=("start_var", "mean"),
                                              Avg_Finish_Var=("finish_var", "mean"), Max_Finish_Var=("finish_var", "max"),
                                              Slipped=("finish_var", lambda x: int((x > 0).sum())),
                                              BL_Finish=("bl_finish", "max"), FC_Finish=("fc_finish", "max")).reset_index()
        g[gcol] = g[gcol].astype(str)
        g["Finish Var (d)"] = (g["FC_Finish"] - g["BL_Finish"]).dt.days
        l, r = st.columns(2)
        with l:
            p = panel(f"Average finish variance by {gb}", "days vs baseline (positive = late)")
            if g.empty:
                p.info("Nothing to compare.")
            else:
                fig = go.Figure(go.Bar(x=g[gcol], y=g["Avg_Finish_Var"].round(1),
                                       marker_color=[RED if v > 0 else TEAL for v in g["Avg_Finish_Var"].fillna(0)]))
                fig.update_layout(bargap=0.35)
                plot(p, fig, 320)
        with r:
            p = panel("Finish variance distribution", "number of activities")
            fig = go.Figure(go.Histogram(x=m["finish_var"].dropna(), marker_color=NAVY, nbinsx=30))
            fig.update_layout(bargap=0.05)
            plot(p, fig, 320)
        if not g.empty:
            p = panel(f"Baseline vs forecast finish by {gb}", "latest finish date in each group")
            fig = go.Figure()
            for _, row in g.iterrows():
                fig.add_scatter(x=[row[gcol]] * 2, y=[row["BL_Finish"], row["FC_Finish"]], mode="lines",
                                line=dict(color="#cbd5e1", width=3), showlegend=False, hoverinfo="skip")
            fig.add_scatter(x=g[gcol], y=g["BL_Finish"], mode="markers", name="Baseline finish",
                            marker=dict(color=NAVY, size=11))
            fig.add_scatter(x=g[gcol], y=g["FC_Finish"], mode="markers", name="Forecast finish",
                            marker=dict(color=AMBER, size=11))
            plot(p, fig, 340)
            with panel(f"Baseline variance by {gb}"):
                gt = g.rename(columns={gcol: gb, "Avg_Start_Var": "Avg Start Var (d)", "Avg_Finish_Var": "Avg Finish Var (d)",
                                       "Max_Finish_Var": "Max Finish Var (d)", "Slipped": "Slipped Activities",
                                       "BL_Finish": "Baseline Finish", "FC_Finish": "Forecast Finish"})
                for c_ in ["Avg Start Var (d)", "Avg Finish Var (d)", "Max Finish Var (d)"]:
                    gt[c_] = gt[c_].round(1)
                gt["Baseline Finish"], gt["Forecast Finish"] = gt["Baseline Finish"].dt.date, gt["Forecast Finish"].dt.date
                show(gt, ("Avg Start Var (d)", "Avg Finish Var (d)"))
        with panel("Activity-level baseline comparison", f"{len(cmp_t):,} activities"):
            show(cmp_t, ())
        if bl is not None and len(bl_deleted):
            with panel("In baseline but missing from the updated schedule", f"{len(bl_deleted):,} activities"):
                dl = bl_deleted[["id", "bl_start", "bl_finish", "bl_dur"]].copy()
                dl.columns = ["Activity ID", "Baseline Start", "Baseline Finish", "Baseline Dur"]
                show(dl, ())

    # ================= WBS & CODES =================
    elif page == "WBS & Activity Codes":
        def grouped_chart(p, t, col):
            fig = go.Figure([go.Bar(name="Planned %", x=t[col].astype(str), y=t["Planned %"], marker_color=NAVY),
                             go.Bar(name="Actual %", x=t[col].astype(str), y=t["Actual %"], marker_color=TEAL)])
            fig.update_layout(barmode="group", bargap=0.3)
            fig.update_yaxes(ticksuffix="%")
            plot(p, fig, 340)

        wbt, sbt = group_progress(d, "WBS"), group_progress(d, "Sub-WBS")
        l, r = st.columns(2)
        with l:
            grouped_chart(panel("WBS-wise progress", "weighted %"), wbt, "WBS")
        with r:
            grouped_chart(panel("Sub-WBS-wise progress", "weighted %"), sbt, "Sub-WBS")
        with panel("WBS-wise table"):
            show(wbt)
        with panel("Sub-WBS-wise table"):
            show(sbt)
        with panel("WBS (full path) – progress for every WBS node"):
            show(group_progress(d, "wbs"))
        if code_cols:
            cc = st.selectbox("Activity Code / Discipline", code_cols)
            ct = group_progress(d, cc)
            grouped_chart(panel(f"{cc}-wise progress", "weighted %"), ct, cc)
            with panel(f"{cc}-wise table"):
                show(ct)
        else:
            st.info("No Activity Code columns available.")

    # ================= RESOURCES =================
    elif page == "Resources":
        rt = resource_table(res_f, d)
        if rt.empty:
            st.info("No resource assignment data available.")
        else:
            l, r = st.columns(2)
            fig = go.Figure([go.Bar(name="Budgeted", x=rt["resource"].astype(str), y=rt["Budgeted"], marker_color=NAVY),
                             go.Bar(name="Actual", x=rt["resource"].astype(str), y=rt["Actual"], marker_color=AMBER)])
            fig.update_layout(barmode="group", bargap=0.3)
            with l:
                plot(panel("Resource utilization", "budgeted vs actual units"), fig, 340)
            with r:
                fig2 = go.Figure([go.Bar(name="Planned %", x=rt["resource"].astype(str), y=rt["Planned %"], marker_color=NAVY),
                                  go.Bar(name="Actual %", x=rt["resource"].astype(str), y=rt["Actual Progress %"], marker_color=TEAL)])
                fig2.update_layout(barmode="group", bargap=0.3)
                fig2.update_yaxes(ticksuffix="%")
                plot(panel("Resource-wise progress", "weighted %"), fig2, 340)
            with panel("Resource-wise analysis"):
                show(rt)

    # ================= SCHEDULE PERFORMANCE =================
    elif page == "Schedule Performance":
        c = st.columns(5)
        kpi(c[0], "Behind Schedule", int(d["behind"].sum()), "planned − actual > tolerance", RED)
        kpi(c[1], "Late Start", int(d["late_start"].sum()), "vs baseline start", AMBER)
        kpi(c[2], "Late Finish", int(d["late_finish"].sum()), "vs baseline finish", AMBER)
        kpi(c[3], "Negative SV", int((d["sv_pct"] < 0).sum()), "actual < planned", RED)
        kpi(c[4], "Near-Critical", int(d["near_critical"].sum()), f"float ≤ {near} d", BLUE)
        st.write("")
        dw = d[d["delayed"]].groupby("WBS", dropna=False).size().reset_index(name="Delayed")
        l, r = st.columns(2)
        with l:
            p = panel("Delayed activities by WBS")
            if len(dw):
                fig = go.Figure(go.Bar(x=dw["WBS"].astype(str), y=dw["Delayed"], marker_color=RED))
                fig.update_layout(bargap=0.35)
                plot(p, fig, 300)
            else:
                p.success("No delayed activities.")
        with r:
            p = panel("Delay drivers")
            fig = go.Figure(go.Bar(x=["Behind schedule", "Late start", "Late finish"],
                                   y=[d["behind"].sum(), d["late_start"].sum(), d["late_finish"].sum()],
                                   marker_color=[RED, AMBER, AMBER]))
            fig.update_layout(bargap=0.45)
            plot(p, fig, 300)
        with panel("Delayed activities", f"{len(delayed_t):,} activities"):
            show(delayed_t)
        if d["float"].notna().any():
            l, r = st.columns([1, 2])
            with l:
                fig = go.Figure(go.Bar(x=["Critical", f"Near-critical"], y=[int(d["critical"].sum()), int(d["near_critical"].sum())],
                                       marker_color=[RED, AMBER]))
                fig.update_layout(bargap=0.45)
                plot(panel("Critical activities summary"), fig, 300)
            with r:
                with panel("Critical & near-critical activities", f"{len(crit_t):,} activities"):
                    show(crit_t)
        else:
            st.info("Total Float not available – critical / near-critical analysis is not possible.")

    # ================= MONTHLY =================
    elif page == "Monthly Progress":
        if mt.empty:
            st.info("Baseline dates are required for the monthly view.")
        else:
            l, r = st.columns(2)
            fig = go.Figure([go.Bar(name="Planned in month", x=mt["Month"], y=mt["Planned in Month %"], marker_color=NAVY),
                             go.Bar(name="Actual in month", x=mt["Month"], y=mt["Actual in Month %"], marker_color=TEAL)])
            fig.update_layout(barmode="group", bargap=0.3)
            fig.update_yaxes(ticksuffix="%")
            with l:
                plot(panel("Monthly planned vs actual", "% of total weight"), fig, 340)
            fig = go.Figure([go.Scatter(name="Planned cum.", x=mt["Month"], y=mt["Planned Cum %"], line=dict(color=NAVY, width=3)),
                             go.Scatter(name="Actual cum.", x=mt["Month"], y=mt["Actual Cum %"], line=dict(color=TEAL, width=3))])
            fig.update_yaxes(ticksuffix="%")
            with r:
                plot(panel("Cumulative progress", "% of total weight"), fig, 340)
            with panel("Monthly progress summary"):
                show(mt)

    # ================= DATA VALIDATION =================
    elif page == "Data Validation":
        with panel("Validation checks", f"data date {dd:%d %b %Y}"):
            st.dataframe(val, use_container_width=True, hide_index=True)

    # ================= FORMULAS =================
    elif page == "Formulas & Assumptions":
        with panel("Methodology"):
            st.markdown(f"""
**Weight (wᵢ)** = {weight_basis}. **Actual progress (aᵢ)** basis = **{basis}** (Completed ⇒ 1, Not Started ⇒ 0).

**Planned progress (pᵢ)** = Planned % column if supplied; otherwise linear time-phasing between Baseline Start/Finish:
`pᵢ = clamp((DataDate − BL_Start) / (BL_Finish − BL_Start), 0, 1)`.

**Overall / group Planned %** = Σ(wᵢ·pᵢ) / Σwᵢ × 100 · **Actual %** = Σ(wᵢ·aᵢ) / Σwᵢ × 100 · **SV %** = Actual % − Planned %.

**Units % Complete** = Actual Units / (Actual + Remaining Units), or / Budgeted if remaining is unavailable.
**Duration % Complete** = 1 − Remaining Duration / Original Duration.

**Delayed** = behind (planned − actual > {tol}% pts, not completed) OR late start OR late finish vs baseline.
**Critical** = not completed and Total Float ≤ 0. **Near-critical** = 0 < float ≤ {near} d.

**S-curve**: planned = weight spread linearly across baseline dates; actual = earned weight spread linearly from actual
start to actual finish (or data date). This is an approximation – P6 does not store historical progress.

**Limitations**
- Values > 1.5 in a % column are treated as percentages, otherwise fractions.
- Source data is never altered; all calculations are in derived columns.
- Missing fields are listed under *Data Validation*; dependent analyses are disabled, not estimated.
- Physical progress ≠ schedule progress: *Actual %* measures work done; *SV %* compares it with the time-phased plan.
""")

    # ================= AI INSIGHTS =================
    elif page == "AI Insights":
        ctx = [f"Data date: {dd:%Y-%m-%d}; progress basis: {basis}; weighting: {weight_basis}",
               f"Activities: {len(d)}; completed {(d['_status']=='Completed').sum()}, "
               f"in progress {(d['_status']=='In Progress').sum()}, not started {(d['_status']=='Not Started').sum()}",
               f"Planned {P:.2f}%, Actual {A:.2f}%, SV {A-P:+.2f}%",
               f"Delayed {int(d['delayed'].sum())}, critical {int(d['critical'].sum())}, "
               f"near-critical {int(d['near_critical'].sum())}",
               "WBS progress:\n" + group_progress(d, "WBS")[["WBS", "Activities", "Planned %", "Actual %", "Variance %"]]
               .head(25).to_string(index=False)]
        worst = d[d["delayed"]].sort_values("sv_pct").head(10)[["id", "name", "sv_pct", "finish_delay_d"]]
        if len(worst):
            ctx.append("Worst delayed activities:\n" + worst.to_string(index=False))
        context = "\n".join(ctx)
        p = panel("Ask the project assistant", "only the summary numbers below are sent to Groq – never the full file")
        with p:
            with st.expander("Data sent to the AI"):
                st.text(context)
            model = st.text_input("Groq model", "llama-3.3-70b-versatile")
            q = st.text_area("Question", "Write a short executive summary: overall status, main risks, and 3 recommended actions.")
            if st.button(":material/auto_awesome: Ask Groq"):
                key = get_groq_key()
                if not key:
                    st.error("No Groq API key found. Add GROQ_API_KEY to Streamlit secrets.")
                else:
                    with st.spinner("Asking Groq..."):
                        try:
                            st.markdown(ask_groq(key, model, q, context))
                        except Exception as e:
                            st.error(f"Groq request failed: {e}")

    # ---------------- export ----------------
    sb.markdown('<div class="sb-sec">Export</div>', unsafe_allow_html=True)
    out = {"Overall": ov, "WBS": group_progress(d, "WBS"), "Sub-WBS": group_progress(d, "Sub-WBS"),
           "Status": group_progress(d, "_status"), "Resources": resource_table(res_f, d), "Monthly": mt,
           "Delayed": delayed_t, "Critical": crit_t, "Baseline Comparison": cmp_t, "Validation": val}
    for cc in code_cols:
        out[f"Code-{cc}"[:31]] = group_progress(d, cc)
    sb.download_button(":material/download: Download Excel report", to_excel(out), "P6_Progress_Report.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)


if __name__ == "__main__":
    main()
