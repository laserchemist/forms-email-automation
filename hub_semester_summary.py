"""
Semester-wide JupyterHub usage for the FINAL report.

Reads the "Weekly activity" tab that student_activity.py writes every Monday (one row per
student, columns "<Mon dd> hrs" / "<Mon dd> visits") and summarises hub hours across the
whole semester, for every student on the hub roster.  Office-visit counts in that tab are NOT
used here: they were matched against the stale Google Sheet, the corrected numbers are in the
meetings section of the report.

    load(sheet_id, creds_json, start, end) -> (long_df, note)
    block(rep, df, mode, sections=None)    -> (html, chart_png, csv_bytes_or_None)

mode: "instructor" (only the given class-time sections, names in the CSV),
      "class"      (everyone, aggregate only - no names; used for CAs),
      "admin"      (everyone, per-section table incl. instructor, aggregate only).
"""
import json
import logging
import re
from html import escape
from io import BytesIO

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402

log = logging.getLogger("hub_semester")
NAVY, BLUE, TEAL, ORANGE, GREEN = "#1f3a5f", "#2f6db5", "#1aa6a6", "#e08a1e", "#2e9d5b"


def _week(label, start, end):
    """'Oct 12' -> Timestamp in the semester's year(s)."""
    for yr in sorted({start.year, end.year}):
        ts = pd.to_datetime(f"{label} {yr}", format="%b %d %Y", errors="coerce")
        if pd.notna(ts) and start - pd.Timedelta(days=7) <= ts <= end:
            return ts
    return pd.NaT


def load(sheet_id, creds_json, start, end, tab="Weekly activity"):
    cols = ["user", "name", "section", "class_time", "week", "hub_hours"]
    if not (sheet_id and creds_json):
        return pd.DataFrame(columns=cols), "ACTIVITY_SHEET_ID / GOOGLE_CREDENTIALS_JSON not set"
    try:
        import gspread
        from google.oauth2.service_account import Credentials
        creds = Credentials.from_service_account_info(
            json.loads(creds_json),
            scopes=["https://www.googleapis.com/auth/spreadsheets.readonly",
                    "https://www.googleapis.com/auth/drive.readonly"])
        values = gspread.authorize(creds).open_by_key(sheet_id).worksheet(tab).get_all_values()
    except Exception as e:                       # message only: no names, no ids
        return pd.DataFrame(columns=cols), f"could not read the '{tab}' tab ({type(e).__name__})"
    hdr = next((i for i, r in enumerate(values[:5]) if "Email" in r and "Student" in r), None)
    if hdr is None:
        return pd.DataFrame(columns=cols), f"'{tab}' tab has no Student/Email header row"
    wide = pd.DataFrame(values[hdr + 1:], columns=values[hdr])
    wide = wide[wide["Email"].str.strip() != ""]
    parts = []
    for c in wide.columns:
        m = re.match(r"^(\w{3} \d{1,2}) hrs$", str(c).strip())
        if not m:
            continue
        wk = _week(m.group(1), start, end)
        if pd.isna(wk):
            continue
        parts.append(pd.DataFrame({
            "user": wide["Email"].str.strip().str.lower(),
            "name": wide["Student"].str.strip(),
            "section": wide.get("Section", "").astype(str).str.strip(),
            "class_time": wide.get("Class time", "").astype(str).str.strip(),
            "week": wk,
            "hub_hours": pd.to_numeric(wide[c], errors="coerce").fillna(0.0)}))
    if not parts:
        return pd.DataFrame(columns=cols), f"no weekly columns found in the '{tab}' tab"
    df = pd.concat(parts, ignore_index=True)
    note = values[0][0] if hdr > 0 and values[0] else ""
    df.attrs["updated"] = re.sub(r"^.*Updated\s*", "Updated ", note) if "Updated" in note else ""
    # a week counts if its Monday is on/before the last day of the semester
    df = df[df["week"] <= end]
    return df, ""


def _per_student(df):
    g = df.groupby("user")
    t = g.agg(name=("name", "first"), section=("section", "first"), class_time=("class_time", "first"),
              total_hours=("hub_hours", "sum"),
              weeks_on_hub=("hub_hours", lambda h: int((h > 0).sum())))
    return t.reset_index()


def stats(df):
    if df.empty:
        return {"students": 0, "active": 0, "pct": 0.0, "hours": 0.0, "median": 0.0,
                "weeks": 0, "avg_weeks": 0.0, "peak_week": None}
    ps = _per_student(df)
    act = ps[ps["total_hours"] > 0]
    by_week = df.groupby("week")["hub_hours"].sum()
    return {"students": len(ps), "active": len(act), "pct": 100 * len(act) / len(ps),
            "hours": float(ps["total_hours"].sum()),
            "median": float(act["total_hours"].median()) if len(act) else 0.0,
            "weeks": df["week"].nunique(),
            "avg_weeks": float(act["weeks_on_hub"].mean()) if len(act) else 0.0,
            "peak_week": by_week.idxmax() if len(by_week) else None}


def _chart(df, title):
    ps = _per_student(df)
    act = ps[ps["total_hours"] > 0]
    wk = df.groupby("week").agg(hours=("hub_hours", "sum"),
                                on=("hub_hours", lambda h: int((h > 0).sum())))
    fig, ax = plt.subplots(1, 2, figsize=(13, 4.4))
    fig.suptitle(title, fontsize=13, fontweight="bold")
    x = range(len(wk))
    ax[0].bar(x, wk["hours"].values, color=BLUE)
    ax[0].set_xticks(list(x))
    ax[0].set_xticklabels([w.strftime("%b %d").replace(" 0", " ") for w in wk.index], rotation=45, fontsize=8)
    ax[0].set_ylabel("Total hub hours")
    ax[0].set_title("Hub hours and students on the hub, by week", fontsize=10, loc="left", fontweight="bold")
    a2 = ax[0].twinx()
    a2.plot(list(x), wk["on"].values, color=ORANGE, lw=2.2, marker="o", ms=4)
    a2.set_ylabel("Students on the hub", color=ORANGE)
    a2.set_ylim(bottom=0)
    ax[1].hist(act["total_hours"], bins=min(20, max(5, len(act) // 4 or 5)), color=TEAL, edgecolor="white")
    ax[1].set_title(f"Semester hub hours per student ({len(act)} students who used the hub)",
                    fontsize=10, loc="left", fontweight="bold")
    ax[1].set_xlabel("Hours on the hub, whole semester")
    ax[1].set_ylabel("Students")
    for a in (ax[0], ax[1], a2):
        for sp in ("top",):
            a.spines[sp].set_visible(False)
    fig.tight_layout(rect=[0, 0, 1, 0.94])
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=130, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return buf.getvalue()


def _csv(df):
    ps = _per_student(df).sort_values(["class_time", "name"])
    wide = df.pivot_table(index="user", columns="week", values="hub_hours", aggfunc="sum").fillna(0.0)
    wide.columns = [f"{w:%b %d} hrs".replace(" 0", " ") for w in wide.columns]
    out = ps.merge(wide, left_on="user", right_index=True, how="left")
    out["total_hours"] = out["total_hours"].round(1)
    out = out.rename(columns={"user": "Email", "name": "Student", "section": "Canvas section",
                              "class_time": "Class time", "total_hours": "Semester hub hours",
                              "weeks_on_hub": "Weeks on hub"})
    return out.to_csv(index=False).encode("utf-8")


def block(rep, df, mode, sections=None, note=""):
    """-> (html, chart_png, csv_bytes). Never raises on empty data."""
    h = f"<h3 style='color:{NAVY};'>JupyterHub usage – whole semester</h3>"
    if df is None or df.empty:
        why = f" ({escape(note)})" if note else ""
        return (h + f"<p style='font-size:13px;color:#666;'>Hub usage for the semester is not available{why}.</p>",
                None, None)
    d = df
    scope = "all students on the hub roster"
    if mode == "instructor":
        d = df[df["class_time"].isin(sections or [])]
        scope = "students in your section(s)"
        if d.empty:
            return (h + "<p style='font-size:13px;color:#666;'>No hub-roster students are matched to your "
                        "sections.</p>", None, None)
    st = stats(d)
    first, last = d["week"].min(), d["week"].max()
    cards = rep._cards([(st["students"], "Students on roster", NAVY),
                        (f"{st['active']} ({st['pct']:.0f}%)", "Used the hub", GREEN),
                        (f"{st['hours']:,.0f}", "Total hub hours", NAVY),
                        (f"{st['median']:.1f}", "Median hrs per active student", BLUE)])
    peak = (f" Busiest week: the week of {st['peak_week']:%b %d}." .replace(" 0", " ")) if st["peak_week"] is not None else ""
    intro = (f"<p style='font-size:13px;'>Time the JupyterHub server was running for {scope}, "
             f"{first:%b %d} – semester end ({st['weeks']} weekly snapshots). Active students were on the hub "
             f"in {st['avg_weeks']:.1f} weeks on average.{peak}</p>")

    # per class-time table
    rows = []
    groups = d.groupby("class_time")
    for ct, g in groups:
        s = stats(g)
        inst = rep.instructors.get(ct, {}).get("instructor", "NOT MAPPED") if ct else "–"
        row = [ct or "(unmatched)", s["students"], s["active"], f"{s['pct']:.0f}%",
               f"{s['hours']:,.0f}", f"{s['median']:.1f}"]
        if mode == "admin":
            row.insert(1, inst)
        rows.append(row)
    hdr = ["Class time", "Students", "Used hub", "% used", "Total hrs", "Median hrs (active)"]
    if mode == "admin":
        hdr.insert(1, "Instructor")
    tbl = rep._table(hdr, rows) if len(rows) > 1 or mode == "admin" else ""

    foot = ""
    if d.attrs.get("updated") or df.attrs.get("updated"):
        foot = (f"<p style='font-size:11px;color:#777;'>Hub activity tab: "
                f"{escape(df.attrs.get('updated', ''))}.</p>")
    png = _chart(d, "JupyterHub usage – Fall 2026")
    html = h + intro + cards + tbl + "<img src='cid:hubsem' alt='Hub usage' style='width:100%;max-width:676px;'>" + foot
    return html, png, (_csv(d) if mode == "instructor" else None)
