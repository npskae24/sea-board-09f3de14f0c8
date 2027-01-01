#!/usr/bin/env python3
"""Build the PUBLIC redacted sea board (export + import) from the sea ledger.

Usage:
  python3 tools/build_board.py LEDGER.xlsx --private-config /path/outside/repo.json [--out DIR]

Daily job (from the repo root):
  git pull
  python3 tools/build_board.py LEDGER.xlsx --private-config /path/outside/repo.json
  git add -A && git commit && git push

Public rules: never output customer names, person names, emails, prices, PO numbers,
booking numbers, B/L numbers, or container numbers. Booking / B/L / container / PO
columns, Source / notes, K-sold evidence, the Removed-per-K sheet, and Notes are
never published. Yellow cells mean unknown or unverified.
"""
from __future__ import annotations

import argparse
import datetime
import html
import json
import os
import re
import sys
from zoneinfo import ZoneInfo

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
BKK = ZoneInfo("Asia/Bangkok")

EXPORT_SHEET = "Sea export"
IMPORT_SHEET = "Sea import"
DEPARTED_SHEET = "Departed (last 7 days)"
ARRIVED_SHEET = "Arrived (last 7 days)"

# Columns that identify a customer or a booking. Never read into the public page.
PRIVATE_HEADERS = {
    "booking no.",
    "booking no",
    "b/l no.",
    "b/l no",
    "bl no.",
    "container no.",
    "container no",
    "po",
    "source / notes",
    "k-sold? (evidence)",
    "k-sold?",
}

PRICE = re.compile(
    r"\b(usd|thb|eur|cny|jpy|baht|฿|\$)\s*[\d.,]+|[\d.,]+\s*(usd|thb|eur|baht)\b|"
    r"/\s*(kg|cbm|teu|feu)\b|\brate\s*[\d.,]+",
    re.I,
)
EMAIL = re.compile(r"\S+@\S+")
CONTAINER = re.compile(r"\b[A-Z]{4}\d{7}\b", re.I)
# Booking / B/L shaped tokens: mixed letters+digits, or a long digit run.
BOOKING_BL = re.compile(
    r"\b(?=[A-Z0-9]*[A-Z])(?=[A-Z0-9]*\d)[A-Z0-9]{8,}\b|\b\d{9,}\b",
    re.I,
)
PO_TOKEN = re.compile(r"\b(?:P/?O|purchase\s*order)\s*[#:]?\s*[A-Z0-9][A-Z0-9./-]{2,}\b", re.I)
KEEP_PAREN = re.compile(r"T/S|PAT|Sahathai|original|derived|planned|stale|do not|verify|est\.|actual|co-load", re.I)
SOFT = re.compile(r"pending|tentative|tbc|tba|unverified|verify|n/s|\?$", re.I)

EXPORT_PUBLIC = [
    "Type + size",
    "POL",
    "POD",
    "Carrier / co-loader",
    "Vessel / Voyage",
    "ETD (Bangkok)",
    "Cut-offs (CY / SI / VGM / LCL closing)",
    "Container pickup / return",
    "Missing documents",
    "Risk flags",
    "Status",
    "Carrier site check",
    "Last updated (BKK)",
]
IMPORT_PUBLIC = [
    "Type + size",
    "POL",
    "POD",
    "Carrier / co-loader",
    "Vessel / Voyage",
    "ETD (origin)",
    "ETA (Thailand)",
    "ATA (actual)",
    "Commodity",
    "Pkgs / CBM / GW",
    "D/O / customs status",
    "Missing documents",
    "Free time / demurrage until",
    "Risk flags",
    "Status",
    "Last updated (BKK)",
]

STATUS = {
    "Departed": ("done", "Departed", ""),
    "Departed (per delay notice)": ("done", "Departed", ""),
    "Departed? (verify)": ("warn", "Departed · verify", ""),
    "Sailing / check": ("norm", "Sailing · check", ""),
    "Booked": ("norm", "Booked", ""),
    "Booked - vessel TBC": ("warn", "Booked · vessel TBC", ""),
    "Booked - reschedule": ("warn", "Booked · rescheduled", ""),
    "PENDING BC": ("warn", "PENDING", "awaiting booking confirmation"),
    "PENDING - customer confirmed": ("warn", "PENDING", "customer confirmed · not booked yet"),
    "PENDING - awaiting customer OK": ("warn", "PENDING", "awaiting customer OK · not booked"),
    "PENDING - proposal sent": ("warn", "PENDING", "proposal sent · not booked"),
    "PENDING - no schedule": ("warn", "PENDING", "no schedule yet"),
    "PENDING - agent confirmed rate": ("warn", "PENDING", "rate confirmed · not booked yet"),
    "Sailed": ("done", "Sailed", ""),
    "Loaded on vessel": ("norm", "Loaded on vessel", ""),
    "Gate-in done": ("norm", "Gate-in done", ""),
    "Empty released": ("norm", "Empty released", "no gate-in yet"),
    "Booking confirmed, no container": ("norm", "Booking confirmed", "no container yet"),
    "Booked - not on carrier site (unverified)": ("warn", "Booked · unverified", "not found on carrier public tracking"),
    "Shipped - docs open": ("warn", "Shipped · docs open", ""),
    "POSTPONED - awaiting new schedule": ("warn", "Postponed", "new schedule requested · awaiting"),
    "Arrived": ("done", "Arrived", ""),
    "Arrived (unverified)": ("warn", "Arrived · verify", ""),
    "In transit": ("norm", "In transit", ""),
    "Customs cleared": ("done", "Customs cleared", ""),
    "Awaiting D/O": ("warn", "Awaiting D/O", ""),
    "On hold": ("warn", "On hold", ""),
}

MISS_EXPORT = [
    (r"container", "container/seal no."),
    (r"CIPL", "CIPL"),
    (r"draft b/?l|HBL draft", "draft B/L confirmation"),
    (r"invoice", "invoice / final B/L"),
    (r"surrender|OBL|LOI", "B/L surrender / LOI"),
    (r"MB/L", "MB/L data"),
    (r"export entry", "export entry"),
    (r"\bSI\b|VGM|packing", "SI / VGM / packing list"),
    (r"amendment", "document amendment"),
    (r"pre-alert", "final pre-alert"),
    (r"booking|vessel", "booking confirmation"),
    (r"tax-?ID|consignee", "consignee details on B/L"),
    (r"sheet", "booking sheet"),
    (r"B/L not ready", "B/L not ready"),
]
MISS_IMPORT = [
    (r"container", "container/seal no."),
    (r"CIPL|invoice|packing", "CIPL / packing list"),
    (r"draft b/?l|HBL draft|original b/?l|OBL", "B/L / original documents"),
    (r"surrender|LOI|telex", "B/L surrender / telex / LOI"),
    (r"arrival notice|A/N", "arrival notice"),
    (r"D/?O|delivery order", "delivery order"),
    (r"customs|entry|import", "customs / import entry"),
    (r"pre-alert", "pre-alert"),
    (r"phytosanitary|permit|license|licence", "permit / licence"),
    (r"amendment", "document amendment"),
]


def esc(x):
    return html.escape(str(x), quote=True)


def load_private_config(path):
    path = os.path.abspath(path)
    repo = os.path.abspath(REPO)
    if path == repo or path.startswith(repo + os.sep):
        raise SystemExit("private-config must live outside the repository")
    with open(path, encoding="utf-8") as fh:
        raw = json.load(fh)
    names = [str(n).strip() for n in raw.get("denylist", []) if str(n).strip()]
    rewrites = []
    for item in raw.get("rewrites", []):
        find = str(item.get("find", "")).strip()
        repl = str(item.get("replace", ""))
        if find:
            rewrites.append((re.compile(r"\b" + re.escape(find) + r"\b", re.I), repl))
    return names, rewrites


class Redactor:
    def __init__(self, names, rewrites):
        self.names = [n.lower() for n in names]
        self.rewrites = rewrites

    def rewrite(self, s):
        for pat, repl in self.rewrites:
            s = pat.sub(repl, s)
        return s

    def has_name(self, s):
        low = s.lower()
        return any(re.search(r"\b" + re.escape(n) + r"\b", low) for n in self.names)

    def scrub_tokens(self, s):
        s = EMAIL.sub("", s)
        s = CONTAINER.sub("", s)
        s = PO_TOKEN.sub("", s)
        s = BOOKING_BL.sub("", s)
        s = PRICE.sub("", s)
        return re.sub(r"\s{2,}", " ", s).strip(" ;,/-")

    def public(self, value):
        if value is None:
            return ""
        if isinstance(value, datetime.datetime):
            return value.strftime("%a %d-%b")
        if isinstance(value, datetime.date):
            return value.strftime("%a %d-%b")
        s = self.rewrite(str(value).strip())
        if not s:
            return ""
        keep = []
        for part in re.split(r";\s*", s):
            if "@" in part or PRICE.search(part) or self.has_name(part):
                continue
            cleaned = self.scrub_tokens(part)
            if cleaned.lower() in {"booking", "b/l", "bl", "container", "box", "po", "mail", "ref"}:
                continue
            if cleaned and not self.has_name(cleaned):
                keep.append(cleaned)
        out = "; ".join(keep)
        if self.has_name(out) or "@" in out or PRICE.search(out):
            return ""
        if CONTAINER.search(out) or BOOKING_BL.search(out):
            out = self.scrub_tokens(out)
        return out


def is_yellow(cell):
    fill = getattr(cell, "fill", None)
    if not fill or not fill.fill_type:
        return False
    rgb = ""
    color = fill.fgColor
    if color is not None:
        rgb = str(getattr(color, "rgb", "") or "")
    return rgb.upper().endswith("FFF2CC")


def header_map(ws):
    return {str(c.value or "").strip(): i for i, c in enumerate(ws[1]) if c.value}


def cell_at(row, hdr, name):
    i = hdr.get(name)
    if i is None or i >= len(row):
        return None
    return row[i]


def val_at(row, hdr, name):
    c = cell_at(row, hdr, name)
    return None if c is None else c.value


def yellow_at(row, hdr, name):
    c = cell_at(row, hdr, name)
    return bool(c is not None and is_yellow(c))


def tba(s):
    s = (s or "").strip()
    return (not s) or s.lower().startswith("n/s") or s.upper() in ("TBA", "TBC", "TBC?", "-", "?")


def strip_parens(s, keep=KEEP_PAREN):
    def repl(m):
        return m.group(0) if keep.search(m.group(1)) else ""

    return re.sub(r"\s*\(([^)]*)\)", repl, s)


def clean_place(s, redactor):
    s = redactor.public(s)
    s = strip_parens(s)
    s = re.sub(r"\s*\((?!T/S|PAT|Sahathai).*$", "", s)
    s = re.sub(r",?\s*AL\b", "", s)
    s = re.sub(r"\s*-\s*verify", "", s)
    return s.strip()


def type_clean(t):
    t = str(t or "")
    mode = "LCL" if t.upper().startswith("LCL") else "FCL"
    unsure = "?" in t.split("(")[0]
    if mode == "FCL":
        m = re.search(r"(\d+)\s?x\s?(\d+)'?\s*(?:\s*(OT)\s*)?(HQ|HC|GP)?", t)
        size = (f"{m.group(1)}x{m.group(2)}'" + ("OT " if m.group(3) else "") + (m.group(4) or "")).strip() if m else ""
    else:
        m = re.search(r"~?\s*([\d.]+)\s*CBM", t)
        size = f"~{m.group(1)} CBM" if m and "n/s" not in t.split("CBM")[0][-6:] else ""
    return mode, size, unsure


def carrier_clean(c, redactor):
    s = redactor.public(c)
    s = re.sub(r"\s+via\b.*", " (co-load)" if "co-loader" in s.lower() else "", s)
    s = strip_parens(s, keep=re.compile(r"co-load|planned|proposed", re.I))
    s = re.sub(r"\s*\(as typed\)|\s*-\s*verify|\s*\(planned\)|\s*\(proposed\)", "", s)
    if re.match(r"n/s", s.strip(), re.I):
        return ""
    return s.strip()


def vessel_clean(v, redactor):
    s = redactor.public(v)
    if s.upper().startswith("TBC"):
        return "TBC"
    s = strip_parens(s, keep=re.compile(r"xxxx", re.I))
    s = re.sub(r"\s*-\s*delayed.*$", "", s)
    s = re.sub(r"\s*-\s*only direct.*$", "", s)
    return s.strip()


def missing_clean(s, table, redactor):
    s = redactor.public(s)
    s = strip_parens(s, keep=re.compile(r"xxxx", re.I))
    if re.match(r"^\s*(none|-|e-entry added|n/s)", s, re.I) and not re.search(r"container|seal", s, re.I):
        return ""
    out = []
    for pat, lab in table:
        if re.search(pat, s, re.I) and lab not in out:
            out.append(lab)
    if re.search(r"seal|EIR", s, re.I) and "container/seal no." not in out:
        out.insert(0, "seal no. / EIR")
    return "; ".join(out) if out else s


def parse_date(v, today):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    s = str(v or "").strip()
    if not s:
        return None
    m = re.search(r"(\d{1,2})[- ]([A-Za-z]{3})(?:[- ](\d{2,4}))?", s)
    if not m:
        m = re.search(r"(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?", s)
        if not m:
            return None
        d, mo, yr = int(m.group(1)), int(m.group(2)), m.group(3)
        year = today.year if not yr else (2000 + int(yr) if len(yr) == 2 else int(yr))
        try:
            return datetime.date(year, mo, d)
        except ValueError:
            return None
    d = int(m.group(1))
    try:
        mo = datetime.datetime.strptime(m.group(2)[:3].title(), "%b").month
    except ValueError:
        return None
    yr = m.group(3)
    if yr:
        year = 2000 + int(yr) if len(yr) == 2 else int(yr)
    else:
        year = today.year
        try:
            cand = datetime.date(year, mo, d)
        except ValueError:
            return None
        if (today - cand).days > 180:
            year += 1
        elif (cand - today).days > 180:
            year -= 1
    try:
        return datetime.date(year, mo, d)
    except ValueError:
        return None


def week_title(d, prefix):
    monday = d - datetime.timedelta(days=d.weekday())
    sunday = monday + datetime.timedelta(days=6)
    iso = d.isocalendar()[1]
    if monday.month == sunday.month:
        span = f"{monday.day}–{sunday.day} {sunday.strftime('%b %Y')}"
    elif monday.year == sunday.year:
        span = f"{monday.day} {monday.strftime('%b')} – {sunday.day} {sunday.strftime('%b %Y')}"
    else:
        span = f"{monday.day} {monday.strftime('%b %Y')} – {sunday.day} {sunday.strftime('%b %Y')}"
    return f"{prefix} week {iso}: {span}"


def iso_week_title(title):
    m = re.match(
        r"^Week\s+\d+\s*:\s*(\d{1,2})(?:\s+([A-Za-z]{3}))?\s*[–-]\s*\d{1,2}\s+([A-Za-z]{3})\s+(\d{4})$",
        title.strip(),
        re.I,
    )
    if not m:
        return title
    d1, mon1, mon2, yr = int(m.group(1)), m.group(2) or m.group(3), m.group(3), int(m.group(4))
    try:
        dt = datetime.datetime.strptime(f"{d1} {mon1} {yr}", "%d %b %Y").date()
        return re.sub(r"^Week\s+\d+", f"Week {dt.isocalendar()[1]}", title.strip(), flags=re.I)
    except Exception:
        return title


def date_cell(v, yellow, redactor, today):
    if isinstance(v, (datetime.datetime, datetime.date)):
        txt = v.strftime("%a %d-%b")
        return txt, yellow
    s = redactor.public(v)
    if not s:
        return "", True
    m = re.match(
        r"^(ATD|ETD|ETA|ATA)\s+(\d{1,2}-\w{3})(?:-\d{2,4})?(?:\s+(\d{1,2}:\d{2}))?\s*(ACTUAL|\(est\.[^)]*\))?",
        s,
        re.I,
    )
    if m:
        kind, d, t, tag = m.groups()
        parsed = parse_date(d, today)
        wd = parsed.strftime("%a") if parsed else ""
        txt = f"{kind.upper()} {wd} {d}".strip() + (f" {t}" if t else "")
        if tag:
            txt += " · actual" if tag.upper() == "ACTUAL" else " · est."
        return txt, yellow or bool(SOFT.search(s))
    s = re.sub(r"\s*\(.*\)", "", s).strip()
    if s.lower().startswith("shipped"):
        s = "Shipped earlier"
    return s, yellow or tba(s) or bool(SOFT.search(s))


def shown(text, yellow=False, empty="TBA"):
    text = (text or "").strip()
    if tba(text):
        return f'<span class="uk">{esc(empty)}</span>'
    if yellow or SOFT.search(text):
        return f'<span class="uk">{esc(text)}</span>'
    return esc(text)


def status_chip(status, check="", redactor=None):
    st = (redactor.public(status) if redactor else str(status or "")).strip()
    k, lab, sub = STATUS.get(st, ("warn", st or "Check", ""))
    if st and st not in STATUS:
        if re.search(r"depart|sail|arriv|clear", st, re.I):
            k = "done"
        elif re.search(r"pending|postpon|hold|unverified|verify|await", st, re.I):
            k = "warn"
        else:
            k = "norm"
        lab = st
    chk = redactor.public(check) if redactor and check else (str(check or "").strip())
    if chk:
        sub = (sub + " · " if sub else "") + chk
    cls = {"done": "status-chip status-chip--done", "warn": "status-chip status-chip--warn", "norm": "status-chip"}[k]
    extra = f'<span class="chip-sub">{esc(sub)}</span>' if sub else ""
    return f'<span class="{cls}">{esc(lab)}</span>{extra}'


def is_section_row(row, hdr, public_cols):
    type_v = val_at(row, hdr, "Type + size")
    pol_v = val_at(row, hdr, "POL")
    if type_v not in (None, "") or pol_v not in (None, ""):
        return False
    texts = []
    for c in row:
        if c.value not in (None, ""):
            texts.append(str(c.value).strip())
    if not texts:
        return False
    # A data row always has a type or a port. A leftover title sits in # or the first cell.
    first = str(row[0].value or "").strip() if row else ""
    return bool(first) and not any(val_at(row, hdr, col) not in (None, "") for col in public_cols)


def is_data_row(row, hdr):
    return any(val_at(row, hdr, col) not in (None, "") for col in ("Type + size", "POL", "POD", "Vessel / Voyage", "Status"))


def read_sheet_rows(wb, sheet, public_cols, redactor):
    if sheet not in wb.sheetnames:
        return None
    ws = wb[sheet]
    if ws.max_row < 1 or not any(c.value for c in ws[1]):
        return []
    hdr = header_map(ws)
    if "Type + size" not in hdr and "POL" not in hdr:
        return []
    rows = []
    skip_cancelled = False
    current_title = None
    for row in ws.iter_rows(min_row=2):
        if all(c.value in (None, "") for c in row):
            continue
        if is_section_row(row, hdr, public_cols):
            title = str(row[0].value or "").strip()
            if not title:
                for c in row:
                    if c.value:
                        title = str(c.value).strip()
                        break
            if title.lower().startswith("cancelled"):
                skip_cancelled = True
                current_title = None
                continue
            skip_cancelled = False
            title = re.sub(r"\s+[–-]\s+PENDING.*$", " — PENDING", title) if "PENDING" in title else title
            current_title = iso_week_title(title)
            rows.append({"_section": current_title})
            continue
        if skip_cancelled or not is_data_row(row, hdr):
            continue
        item = {"_section": current_title, "_yellow": {}}
        for col in public_cols:
            item[col] = val_at(row, hdr, col)
            item["_yellow"][col] = yellow_at(row, hdr, col)
        # Touch private columns only to confirm they exist; never copy their values.
        for name in hdr:
            if name.strip().lower() in PRIVATE_HEADERS:
                continue
        rows.append(item)
    return rows


def group_rows(rows, date_key, prefix, today):
    if rows is None:
        return []
    if any("_section" in r and r.get("_section") for r in rows if "_section" in r and len(r) == 1):
        sections = []
        for r in rows:
            if len(r) == 1 and r.get("_section"):
                sections.append((r["_section"], []))
            elif sections:
                sections[-1][1].append(r)
            else:
                sections.append(("Shipments", [r]))
        return [(t, items) for t, items in sections if items]
    buckets = {}
    unknown = []
    order = []
    for r in rows:
        if len(r) == 1:
            continue
        d = parse_date(r.get(date_key), today)
        if d is None:
            unknown.append(r)
            continue
        key = d - datetime.timedelta(days=d.weekday())
        if key not in buckets:
            buckets[key] = []
            order.append(key)
        buckets[key].append(r)
    sections = []
    for key in sorted(order):
        sections.append((week_title(key, prefix), buckets[key]))
    if unknown:
        label = "No firm ETD" if prefix == "ETD" else "No firm ETA"
        sections.append((label, unknown))
    return sections


def lane_html(pol, pod, mode):
    pol = pol or "TBA"
    pod = pod or "TBA"
    return (
        f'<span class="lane-code">{esc(pol)} → {esc(pod)}</span> '
        f'<span class="t t-{mode.lower()}">{esc(mode)}</span>'
    )


def size_html(type_raw, yellow):
    mode, size, unsure = type_clean(type_raw)
    if not size or unsure or yellow:
        label = (size or "size TBA") + ("?" if unsure else "")
        return mode, f'<span class="uk">{esc(label)}</span>'
    return mode, esc(size)


def risk_html(risk, yellow):
    if not risk:
        return '<span class="uk">—</span>'
    inner = (
        f'<span class="risk">{esc(risk)}</span>'
        if re.search(r"NEAR CUT-OFF|NO BOOKING|NO SCHEDULE|DOCS OPEN|NOT FOUND|LOAD PORT|SAILED|LOADED|DEMURRAGE|HOLD", risk)
        else esc(risk)
    )
    return f'<span class="uk">{inner}</span>' if yellow else inner


def miss_html(miss, yellow):
    if not miss:
        return '<span class="mono-sub">none seen</span>'
    return f'<span class="uk">{esc(miss)}</span>' if yellow else esc(miss)


def export_row_html(x, redactor, today):
    Y = x["_yellow"]
    mode, size = size_html(x.get("Type + size"), Y.get("Type + size"))
    pol = clean_place(x.get("POL"), redactor)
    pod = clean_place(x.get("POD"), redactor)
    car = carrier_clean(x.get("Carrier / co-loader"), redactor)
    vs = vessel_clean(x.get("Vessel / Voyage"), redactor)
    etd_t, etd_y = date_cell(x.get("ETD (Bangkok)"), Y.get("ETD (Bangkok)"), redactor, today)
    cut = redactor.public(x.get("Cut-offs (CY / SI / VGM / LCL closing)"))
    pick = redactor.public(x.get("Container pickup / return"))
    miss = missing_clean(x.get("Missing documents"), MISS_EXPORT, redactor)
    risk = redactor.public(x.get("Risk flags"))
    status = x.get("Status")
    chk = x.get("Carrier site check")
    upd = redactor.public(x.get("Last updated (BKK)"))
    pending = str(status or "").upper().startswith("PENDING") or "verify" in str(status or "").lower()
    unverified = pending or etd_y or Y.get("Vessel / Voyage") or Y.get("Carrier / co-loader") or Y.get("Risk flags")
    return unverified, f"""<tr class="job-row{' is-pending' if unverified else ''}">
<td data-label="Lane">{lane_html(pol, pod, mode)}</td>
<td data-label="Type / size">{size}</td>
<td data-label="Carrier">{shown(car, Y.get('Carrier / co-loader'))}</td>
<td data-label="Vessel / Voyage">{shown(vs, Y.get('Vessel / Voyage'))}</td>
<td data-label="ETD (BKK)">{shown(etd_t, etd_y)}</td>
<td data-label="Cut-offs">{shown(cut, Y.get('Cut-offs (CY / SI / VGM / LCL closing)'))}</td>
<td data-label="Container pickup / return">{shown(pick, Y.get('Container pickup / return'), empty='TBA')}</td>
<td data-label="Missing docs">{miss_html(miss, Y.get('Missing documents'))}</td>
<td data-label="Status">{status_chip(status, chk, redactor)}</td>
<td data-label="Risk flags">{risk_html(risk, Y.get('Risk flags'))}</td>
<td data-label="Updated">{shown(upd, Y.get('Last updated (BKK)'), empty='—')}</td></tr>"""


def import_row_html(x, redactor, today):
    Y = x["_yellow"]
    mode, size = size_html(x.get("Type + size"), Y.get("Type + size"))
    pol = clean_place(x.get("POL"), redactor)
    pod = clean_place(x.get("POD"), redactor)
    car = carrier_clean(x.get("Carrier / co-loader"), redactor)
    vs = vessel_clean(x.get("Vessel / Voyage"), redactor)
    etd_t, etd_y = date_cell(x.get("ETD (origin)"), Y.get("ETD (origin)"), redactor, today)
    eta_t, eta_y = date_cell(x.get("ETA (Thailand)"), Y.get("ETA (Thailand)"), redactor, today)
    ata_t, ata_y = date_cell(x.get("ATA (actual)"), Y.get("ATA (actual)"), redactor, today)
    commodity = redactor.public(x.get("Commodity"))
    pkgs = redactor.public(x.get("Pkgs / CBM / GW"))
    customs = redactor.public(x.get("D/O / customs status"))
    miss = missing_clean(x.get("Missing documents"), MISS_IMPORT, redactor)
    free = redactor.public(x.get("Free time / demurrage until"))
    risk = redactor.public(x.get("Risk flags"))
    status = x.get("Status")
    upd = redactor.public(x.get("Last updated (BKK)"))
    pending = str(status or "").upper().startswith("PENDING") or "verify" in str(status or "").lower()
    unverified = pending or eta_y or Y.get("Vessel / Voyage") or Y.get("Carrier / co-loader") or Y.get("Risk flags")
    ata_html = shown(ata_t, ata_y, empty="—") if ata_t or Y.get("ATA (actual)") else '<span class="uk">—</span>'
    return unverified, f"""<tr class="job-row{' is-pending' if unverified else ''}">
<td data-label="Lane">{lane_html(pol, pod, mode)}</td>
<td data-label="Type / size">{size}</td>
<td data-label="Carrier">{shown(car, Y.get('Carrier / co-loader'))}</td>
<td data-label="Vessel / Voyage">{shown(vs, Y.get('Vessel / Voyage'))}</td>
<td data-label="ETD origin">{shown(etd_t, etd_y)}</td>
<td data-label="ETA Thailand">{shown(eta_t, eta_y)}</td>
<td data-label="Actual arrival">{ata_html}</td>
<td data-label="Commodity">{shown(commodity, Y.get('Commodity'), empty='—')}</td>
<td data-label="Pkgs / CBM / GW">{shown(pkgs, Y.get('Pkgs / CBM / GW'), empty='—')}</td>
<td data-label="D/O / customs">{shown(customs, Y.get('D/O / customs status'))}</td>
<td data-label="Missing docs">{miss_html(miss, Y.get('Missing documents'))}</td>
<td data-label="Free time / demurrage">{shown(free, Y.get('Free time / demurrage until'))}</td>
<td data-label="Status">{status_chip(status, '', redactor)}</td>
<td data-label="Risk flags">{risk_html(risk, Y.get('Risk flags'))}</td>
<td data-label="Updated">{shown(upd, Y.get('Last updated (BKK)'), empty='—')}</td></tr>"""


EXPORT_HEAD = [
    "Lane",
    "Type / size",
    "Carrier",
    "Vessel / Voyage",
    "ETD (BKK)",
    "Cut-offs",
    "Container pickup / return",
    "Missing docs",
    "Status",
    "Risk flags",
    "Updated",
]
IMPORT_HEAD = [
    "Lane",
    "Type / size",
    "Carrier",
    "Vessel / Voyage",
    "ETD origin",
    "ETA Thailand",
    "Actual arrival",
    "Commodity",
    "Pkgs / CBM / GW",
    "D/O / customs",
    "Missing docs",
    "Free time / demurrage",
    "Status",
    "Risk flags",
    "Updated",
]
DEP_HEAD = ["Lane", "Type / size", "Carrier", "Vessel / Voyage", "ETD (BKK)", "Status"]
ARR_HEAD = ["Lane", "Type / size", "Carrier", "Vessel / Voyage", "ETA Thailand", "Actual arrival", "Status"]


def table_html(head, body, extra_class):
    th = "".join(f'<th scope="col">{esc(h)}</th>' for h in head)
    return (
        f'<div class="ledger-card"><table class="ledger-table board-table sea-table {extra_class}">'
        f"<thead><tr>{th}</tr></thead><tbody>{body}</tbody></table></div>"
    )


def empty_state(kind):
    if kind == "export":
        msg = "No export shipments on the board right now."
        th = "ยังไม่มีงานส่งออกทางเรือในรายการนี้"
    else:
        msg = "No import shipments on the board right now."
        th = "ยังไม่มีงานนำเข้าทางเรือในรายการนี้"
    return f'<div class="empty-state"><p>{esc(msg)}</p><p lang="th">{esc(th)}</p></div>'


def render_sections(sections, row_fn, head, extra_class, redactor, today, colspan):
    if not sections:
        return "", 0, 0
    bits = []
    n = ny = 0
    for title, items in sections:
        bits.append(f'<tr class="sec"><td colspan="{colspan}"><span class="sec-t">{esc(title)}</span></td></tr>')
        for x in items:
            unver, html_row = row_fn(x, redactor, today)
            bits.append(html_row)
            n += 1
            ny += bool(unver)
    return table_html(head, "".join(bits), extra_class), n, ny


def recent_export_row(x, redactor, today):
    mode, size = size_html(x.get("Type + size"), x["_yellow"].get("Type + size"))
    pol = clean_place(x.get("POL"), redactor)
    pod = clean_place(x.get("POD"), redactor)
    car = carrier_clean(x.get("Carrier / co-loader"), redactor)
    vs = vessel_clean(x.get("Vessel / Voyage"), redactor)
    etd_t, etd_y = date_cell(x.get("ETD (Bangkok)"), x["_yellow"].get("ETD (Bangkok)"), redactor, today)
    return (
        f'<tr class="dep-row"><td data-label="Lane">{lane_html(pol, pod, mode)}</td>'
        f'<td data-label="Type / size">{size}</td>'
        f'<td data-label="Carrier">{shown(car)}</td>'
        f'<td data-label="Vessel / Voyage">{shown(vs)}</td>'
        f'<td data-label="ETD (BKK)">{shown(etd_t, etd_y)}</td>'
        f'<td data-label="Status">{status_chip(x.get("Status"), "", redactor)}</td></tr>'
    )


def recent_import_row(x, redactor, today):
    mode, size = size_html(x.get("Type + size"), x["_yellow"].get("Type + size"))
    pol = clean_place(x.get("POL"), redactor)
    pod = clean_place(x.get("POD"), redactor)
    car = carrier_clean(x.get("Carrier / co-loader"), redactor)
    vs = vessel_clean(x.get("Vessel / Voyage"), redactor)
    eta_t, eta_y = date_cell(x.get("ETA (Thailand)"), x["_yellow"].get("ETA (Thailand)"), redactor, today)
    ata_t, ata_y = date_cell(x.get("ATA (actual)"), x["_yellow"].get("ATA (actual)"), redactor, today)
    ata_html = shown(ata_t, ata_y, empty="—") if ata_t else '<span class="uk">—</span>'
    return (
        f'<tr class="dep-row"><td data-label="Lane">{lane_html(pol, pod, mode)}</td>'
        f'<td data-label="Type / size">{size}</td>'
        f'<td data-label="Carrier">{shown(car)}</td>'
        f'<td data-label="Vessel / Voyage">{shown(vs)}</td>'
        f'<td data-label="ETA Thailand">{shown(eta_t, eta_y)}</td>'
        f'<td data-label="Actual arrival">{ata_html}</td>'
        f'<td data-label="Status">{status_chip(x.get("Status"), "", redactor)}</td></tr>'
    )


def recent_block(title, rows, row_fn, head, extra_class, redactor, today):
    data = [r for r in (rows or []) if len(r) > 1]
    if not data:
        return "", 0
    body = "".join(row_fn(x, redactor, today) for x in data)
    return (
        f'<details class="dep-details"><summary>{esc(title)} — {len(data)} shipments</summary>'
        f"{table_html(head, body, extra_class)}</details>",
        len(data),
    )


def wrap_cv(page):
    return re.sub(r'(<td data-label="[^"]*">)(.*?)(</td>)', r'\1<div class="cv">\2</div>\3', page, flags=re.S)


def final_scrub(page, redactor):
    # Last pass on the finished HTML text nodes is unnecessary if every cell went
    # through Redactor.public; still drop any leftover denylist token or '@'.
    if redactor.has_name(page):
        for name in redactor.names:
            page = re.sub(re.escape(name), "", page, flags=re.I)
    return page


def build_page(wb, redactor, now, today):
    export_rows = read_sheet_rows(wb, EXPORT_SHEET, EXPORT_PUBLIC, redactor)
    import_rows = read_sheet_rows(wb, IMPORT_SHEET, IMPORT_PUBLIC, redactor)
    departed_rows = read_sheet_rows(wb, DEPARTED_SHEET, EXPORT_PUBLIC, redactor)
    arrived_rows = read_sheet_rows(wb, ARRIVED_SHEET, IMPORT_PUBLIC, redactor)

    export_sections = group_rows(export_rows or [], "ETD (Bangkok)", "ETD", today)
    import_sections = group_rows(import_rows or [], "ETA (Thailand)", "ETA", today)

    export_table, n_ex, ny_ex = render_sections(
        export_sections, export_row_html, EXPORT_HEAD, "sea-export-table", redactor, today, len(EXPORT_HEAD)
    )
    import_table, n_im, ny_im = render_sections(
        import_sections, import_row_html, IMPORT_HEAD, "sea-import-table", redactor, today, len(IMPORT_HEAD)
    )
    dep_html, n_dep = recent_block(
        "Departed (last 7 days)", departed_rows, recent_export_row, DEP_HEAD, "sea-export-table", redactor, today
    )
    arr_html, n_arr = recent_block(
        "Arrived (last 7 days)", arrived_rows, recent_import_row, ARR_HEAD, "sea-import-table", redactor, today
    )

    export_body = export_table or empty_state("export")
    import_body = import_table or empty_state("import")
    stamp = now.strftime("%d %b %Y %H:%M")

    page = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Sea shipments — sea.feilogistics.app</title>
<meta name="robots" content="noindex, nofollow">
<link rel="icon" type="image/png" sizes="32x32" href="brand/icons/favicon-32.png">
<link rel="apple-touch-icon" sizes="180x180" href="brand/icons/apple-touch-180.png">
<link rel="stylesheet" href="brand/fonts/fonts.css"><link rel="stylesheet" href="styles.css"><link rel="stylesheet" href="board.css"><link rel="stylesheet" href="sea.css">
</head><body>
<a class="skip-link" href="#export">Skip to sea shipments</a>
<header class="topbar"><div class="container container--wide topbar-inner"><div class="topbar-brand">
<img class="topbar-logo" src="brand/logos/fei-logo-dark.svg" alt="FEI Logistics" width="120" height="60">
<span class="topbar-divider" aria-hidden="true"></span><span class="topbar-product">sea.feilogistics.app</span></div></div></header>
<main class="main"><section id="ledger" class="page-section" aria-labelledby="sea-title"><div class="container container--wide">
<div class="page-header"><div><h1 id="sea-title" class="page-title">Sea shipments</h1><p class="page-title-th" lang="th">งานทางเรือ ขาออกและขาเข้า (LCL / FCL)</p></div>
<span class="page-host-pill">updated {esc(stamp)} BKK</span></div>
<p class="board-sum"><b>{n_ex}</b> export · <b>{n_im}</b> import · <b>{ny_ex + ny_im}</b> highlighted to confirm · <span class="uk">TBA</span> = not known yet</p>
<div class="board-tabs" role="tablist" aria-label="Sea shipment direction">
<button type="button" class="board-tab" role="tab" id="tab-export" aria-controls="export" aria-selected="true" data-tab="export">Export <b>{n_ex}</b></button>
<button type="button" class="board-tab" role="tab" id="tab-import" aria-controls="import" aria-selected="false" data-tab="import">Import <b>{n_im}</b></button>
</div>
<section id="export" class="board-panel" role="tabpanel" aria-labelledby="tab-export">
<h2 class="panel-title">Export <span class="panel-count">{n_ex}</span></h2>
<p class="page-title-th" lang="th">งานส่งออกทางเรือ</p>
<p class="scroll-hint">↔ Scroll the table sideways to see Status and Risk flags (Lane stays fixed).</p>
{export_body}
{dep_html}
<p class="ledger-footnote">Grouped by ETD week (Mon–Sun). ETD and cut-off times are Bangkok time (UTC+7). Yellow = unknown or not yet verified. Booking, B/L, container, PO, customer, and price details are never shown on this public board.</p>
</section>
<section id="import" class="board-panel" role="tabpanel" aria-labelledby="tab-import" hidden>
<h2 class="panel-title">Import <span class="panel-count">{n_im}</span></h2>
<p class="page-title-th" lang="th">งานนำเข้าทางเรือ</p>
<p class="scroll-hint">↔ Scroll the table sideways to see Status and Risk flags (Lane stays fixed).</p>
{import_body}
{arr_html}
<p class="ledger-footnote">Grouped by ETA Thailand week (Mon–Sun). ETA and free-time dates are Bangkok time (UTC+7) unless marked otherwise. Yellow = unknown or not yet verified. Booking, B/L, container, PO, customer, and price details are never shown on this public board.</p>
</section>
</div></section></main>
<footer class="footer"><div class="container container--wide footer-inner"><div class="footer-company"><p class="footer-name">Freight Express International Co., Ltd.</p>
<p class="footer-note">Sea shipments status board — read-only view of export and import.</p></div><p class="footer-domain">sea.feilogistics.app</p></div></footer>
<script>
(function(){{
  var tabs=[].slice.call(document.querySelectorAll('[data-tab]'));
  function show(id){{
    tabs.forEach(function(t){{
      var on=t.getAttribute('data-tab')===id;
      t.setAttribute('aria-selected', on?'true':'false');
      var panel=document.getElementById(t.getAttribute('data-tab'));
      if(panel) panel.hidden=!on;
    }});
    if(history.replaceState) history.replaceState(null,'','#'+id);
  }}
  tabs.forEach(function(t){{t.addEventListener('click',function(){{show(t.getAttribute('data-tab'));}});}});
  var hash=(location.hash||'').replace('#','');
  if(hash==='import'||hash==='export') show(hash);
}})();
</script>
</body></html>"""
    page = wrap_cv(page)
    page = final_scrub(page, redactor)
    return page, n_ex, n_im, n_dep, n_arr


def write_site(outdir, page):
    os.makedirs(outdir, exist_ok=True)
    with open(os.path.join(outdir, "index.html"), "w", encoding="utf-8") as fh:
        fh.write(page)
    cname = os.path.join(outdir, "CNAME")
    if not os.path.exists(cname):
        with open(cname, "w", encoding="utf-8") as fh:
            fh.write("sea.feilogistics.app\n")
    nojekyll = os.path.join(outdir, ".nojekyll")
    if not os.path.exists(nojekyll):
        open(nojekyll, "w").close()


def main(argv=None):
    p = argparse.ArgumentParser(description="Build the public sea export/import board")
    p.add_argument("ledger", help="Sea ledger .xlsx")
    p.add_argument("--private-config", required=True, help="JSON denylist/rewrites outside the repo")
    p.add_argument("--out", default=REPO, help="Output directory (default: repository root)")
    args = p.parse_args(argv)
    names, rewrites = load_private_config(args.private_config)
    redactor = Redactor(names, rewrites)
    wb = openpyxl.load_workbook(args.ledger, data_only=True)
    now = datetime.datetime.now(BKK)
    page, n_ex, n_im, n_dep, n_arr = build_page(wb, redactor, now, now.date())
    write_site(args.out, page)
    print(
        f"{os.path.join(args.out, 'index.html')}: {n_ex} export, {n_im} import, "
        f"{n_dep} departed, {n_arr} arrived"
    )


if __name__ == "__main__":
    main()
