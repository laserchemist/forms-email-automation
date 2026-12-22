"""
Shared loader for the Student Meetings data.

THE SOURCE OF TRUTH is meetings.json on OneDrive (written by the Power Automate flow).

    MEETINGS_SOURCE=json   (default whenever MEETINGS_JSON_URL is set)
        MEETINGS_JSON_URL  the "Anyone with the link can view" share link of meetings.json  (SECRET)
    MEETINGS_SOURCE=xlsx   MEETINGS_XLSX_URL   (OneDrive share link of the workbook)   [fallback]
    MEETINGS_SOURCE=sheet  GOOGLE_SHEET_ID + GOOGLE_CREDENTIALS_JSON (old Google Sheet) [dead - not updated]

If MEETINGS_SOURCE is not set and no MEETINGS_JSON_URL exists, this module REFUSES to fall back
silently to the Google Sheet (that is how stale numbers got into reports) unless
MEETINGS_ALLOW_SHEET=true.

fetch_raw() returns a DataFrame of strings with the standard columns
    date (MM/DD/YYYY), time (HH:MM), Student First Name, Student Last Name, Course Section,
    Meeting person, Meeting Type, Topic, rating
Rows for people in EXCLUDE_STUDENTS ("first|last,first|last") are removed.

The link is a secret (anyone holding it can read student names): it is never logged and
errors are raised `from None` so a traceback cannot show it.
"""
import http.cookiejar
import io
import json
import logging
import os
import re
import time as _time
import urllib.error
import urllib.request
from datetime import datetime, timedelta

import pandas as pd

log = logging.getLogger("meetings_source")

_STD = ["date", "time", "Student First Name", "Student Last Name", "Course Section",
        "Meeting person", "Meeting Type", "Topic", "rating"]
_ONEDRIVE = re.compile(r"(sharepoint\.com|1drv\.ms|onedrive\.live\.com)", re.I)
_UA = ("Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) "
       "Chrome/124.0 Safari/537.36")
_DROP = re.compile(r"^(@odata|itemInternalId|__PowerAppsId__)", re.I)


# --------------------------------------------------------------------------- normalizers
def _clean_header(c):
    c = str(c).replace("_x0020_", " ").replace("\xa0", " ")
    return re.sub(r"\s+", " ", c).strip()


def _norm_date(v):
    v = str(v).strip()
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})(?:[ T].*)?$", v)
    if m:
        return f"{m[2]}/{m[3]}/{m[1]}"
    if re.match(r"^\d+(\.\d+)?$", v) and 30000 < float(v) < 70000:      # Excel serial date
        return (datetime(1899, 12, 30) + timedelta(days=int(float(v)))).strftime("%m/%d/%Y")
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})(?:\s.*)?$", v)
    if m:
        return f"{int(m[1]):02d}/{int(m[2]):02d}/{m[3]}"
    return v


def _norm_time(v):
    v = str(v).strip()
    m = re.match(r"^(?:\d{4}-\d{2}-\d{2}[ T])?(\d{1,2}):(\d{2})(?::\d{2}(?:\.\d+)?)?(?:Z)?$", v)
    if m:
        return f"{int(m[1]):02d}:{m[2]}"
    if re.match(r"^\d*\.\d+$", v) and float(v) < 1:                       # Excel fraction of a day
        mins = int(round(float(v) * 1440))
        return f"{mins // 60 % 24:02d}:{mins % 60:02d}"
    return v


def _finish(df):
    df = df.copy()
    df.columns = [_clean_header(c) for c in df.columns]
    df = df.loc[:, [c for c in df.columns if not _DROP.match(c)]]
    if df.columns.duplicated().any():                                      # merge duplicate columns
        out = {}
        for c in dict.fromkeys(df.columns):
            part = df.loc[:, df.columns == c].astype(str).replace({"nan": "", "None": ""})
            out[c] = part.apply(lambda r: next((x for x in r if str(x).strip()), ""), axis=1)
        df = pd.DataFrame(out)
    lower = {c.lower(): c for c in df.columns}
    ren = {lower[s.lower()]: s for s in _STD if s.lower() in lower and lower[s.lower()] != s}
    df = df.rename(columns=ren)
    df = df.fillna("").astype(str)
    df = df.replace({"nan": "", "None": "", "NaT": ""})
    for c in df.columns:
        df[c] = df[c].str.strip()
    if "date" in df.columns:
        df["date"] = df["date"].map(_norm_date)
    if "time" in df.columns:
        df["time"] = df["time"].map(_norm_time)
    return df


def _exclude(df):
    """Drop test rows: EXCLUDE_STUDENTS = 'first|last,first|last' (case-insensitive)."""
    pairs = [p.strip().lower() for p in (os.getenv("EXCLUDE_STUDENTS") or "").split(",") if p.strip()]
    if not pairs or df.empty or "Student First Name" not in df.columns:
        return df
    key = (df["Student First Name"].str.strip().str.lower() + "|"
           + df["Student Last Name"].str.strip().str.lower())
    keep = ~key.isin(pairs)
    if (~keep).any():
        log.info("Excluded %d test row(s)", int((~keep).sum()))
    return df[keep].reset_index(drop=True)


def _forms_export_to_std(raw):
    """Microsoft Forms response export -> the 9-column table (used by forms_to_meetings.py)."""
    raw = raw.copy()
    raw.columns = [_clean_header(c) for c in raw.columns]

    def pick(*needles):
        for c in raw.columns:
            if all(n in c.lower() for n in needles):
                return c
        return None

    comp = pick("completion")
    dt = pd.to_datetime(raw[comp], errors="coerce", format="mixed") if comp else pd.Series(pd.NaT, index=raw.index)
    out = pd.DataFrame({
        "date": dt.dt.strftime("%m/%d/%Y").fillna(""),
        "time": dt.dt.strftime("%H:%M").fillna(""),
        "Student First Name": raw[pick("first", "name")] if pick("first", "name") else "",
        "Student Last Name": raw[pick("last", "name")] if pick("last", "name") else "",
        "Course Section": raw[pick("course", "section")] if pick("course", "section") else "",
        "Meeting person": raw[pick("who are you meeting")] if pick("who are you meeting") else "",
        "Meeting Type": raw[pick("session type")] if pick("session type") else "",
        "Topic": raw[pick("topic")] if pick("topic") else "",
        "rating": raw[pick("helped")] if pick("helped") else "",
    })
    return out


# --------------------------------------------------------------------------- JSON (the trusted source)
def _fetch_json(url, tries=4):
    url = url.strip()
    if _ONEDRIVE.search(url) and "download=1" not in url:
        url += ("&" if "?" in url else "?") + "download=1"
    last = "unknown error"
    for attempt in range(1, tries + 1):
        jar = http.cookiejar.CookieJar()          # SharePoint 'Anyone' links redirect via a cookie
        opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
        req = urllib.request.Request(url, headers={"User-Agent": _UA, "Accept": "application/json,*/*"})
        try:
            with opener.open(req, timeout=90) as r:
                body = r.read()
            text = body.decode("utf-8-sig", errors="replace").strip()
            if not text.startswith(("[", "{")):
                raise ValueError("the link did not return JSON (a sign-in page? the share must be "
                                 "'Anyone with the link can view')")
            data = json.loads(text)
            if isinstance(data, dict):
                data = data.get("value", data.get("rows", [data]))
            df = pd.DataFrame(data)
            log.info("Loaded %d rows from meetings.json", len(df))
            return _finish(df)
        except urllib.error.HTTPError as e:      # never include the URL in the message
            last = f"HTTP {e.code}"
            if e.code not in (429, 500, 502, 503, 504):
                break
        except Exception as e:
            last = f"{type(e).__name__}: {e}"
            if isinstance(e, ValueError):
                break
        _time.sleep(2 * attempt)
    raise RuntimeError(f"Could not read meetings.json ({last}). Check MEETINGS_JSON_URL is the current "
                       "'Anyone with the link can view' link.") from None


# --------------------------------------------------------------------------- xlsx / sheet fallbacks
def _download(url):
    if _ONEDRIVE.search(url) and "download=1" not in url:
        url += ("&" if "?" in url else "?") + "download=1"
    jar = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
    req = urllib.request.Request(url, headers={"User-Agent": _UA})
    try:
        with opener.open(req, timeout=90) as r:
            data = r.read()
    except Exception as e:
        raise RuntimeError(f"Could not download the workbook ({type(e).__name__}).") from None
    if not data.startswith(b"PK"):
        raise RuntimeError("The link did not return an .xlsx file (sign-in page?).")
    return data


def _fetch_file_or_sheet(sheet_id, creds_json, xlsx_url):
    if xlsx_url:
        df = pd.read_excel(io.BytesIO(_download(xlsx_url.strip())), sheet_name=0, dtype=str, engine="openpyxl")
        return _finish(df)
    import gspread
    from google.oauth2.service_account import Credentials
    if not (sheet_id and creds_json):
        raise RuntimeError("GOOGLE_SHEET_ID + GOOGLE_CREDENTIALS_JSON not set")
    creds = Credentials.from_service_account_info(
        json.loads(creds_json),
        scopes=["https://www.googleapis.com/auth/spreadsheets.readonly",
                "https://www.googleapis.com/auth/drive.readonly"])
    vals = gspread.authorize(creds).open_by_key(sheet_id).sheet1.get_all_values()
    if len(vals) < 2:
        return pd.DataFrame(columns=_STD)
    return _finish(pd.DataFrame(vals[1:], columns=vals[0]))


# --------------------------------------------------------------------------- entry point
def fetch_raw(sheet_id=None, creds_json=None, xlsx_url=None):
    source = (os.getenv("MEETINGS_SOURCE") or "").strip().lower()
    json_url = (os.getenv("MEETINGS_JSON_URL") or "").strip()
    xlsx_url = xlsx_url or (os.getenv("MEETINGS_XLSX_URL") or "").strip() or None
    if source == "json" or (not source and json_url):
        if not json_url:
            raise RuntimeError("MEETINGS_SOURCE=json needs the MEETINGS_JSON_URL secret")
        df = _fetch_json(json_url)
    elif source == "xlsx" or (not source and xlsx_url):
        df = _fetch_file_or_sheet(None, None, xlsx_url)
    elif source == "sheet" or (os.getenv("MEETINGS_ALLOW_SHEET", "").lower() == "true"):
        log.warning("Reading the OLD Google Sheet - it is no longer updated")
        df = _fetch_file_or_sheet(sheet_id, creds_json, None)
    else:
        raise RuntimeError("No meetings source configured: set MEETINGS_SOURCE=json and the "
                           "MEETINGS_JSON_URL secret (the Google Sheet is no longer updated).")
    return _exclude(df)
