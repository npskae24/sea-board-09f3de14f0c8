#!/usr/bin/env python3
"""Fake-data test: both sea sections render and private tokens never appear."""
from __future__ import annotations

import json
import os
import re
import sys
import tempfile
import unittest

import openpyxl
from openpyxl.styles import PatternFill

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
import build_board  # noqa: E402

YELLOW = PatternFill("solid", fgColor="FFF2CC")

EXPORT_HEADERS = [
    "#",
    "Type + size",
    "POL",
    "POD",
    "Carrier / co-loader",
    "Booking no.",
    "PO",
    "Vessel / Voyage",
    "ETD (Bangkok)",
    "Cut-offs (CY / SI / VGM / LCL closing)",
    "Container pickup / return",
    "Missing documents",
    "Risk flags",
    "Source / notes",
    "K-sold? (evidence)",
    "Status",
    "Carrier site check",
    "Last updated (BKK)",
]
IMPORT_HEADERS = [
    "#",
    "Type + size",
    "POL",
    "POD",
    "Carrier / co-loader",
    "B/L no.",
    "Container no.",
    "PO",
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
    "Source / notes",
    "K-sold? (evidence)",
    "Status",
    "Carrier site check",
    "Last updated (BKK)",
]

DENY_CUSTOMER = "Northwind Traders"
DENY_PERSON = "Alex Sample"
CONTAINER_ID = "MSCU1234567"
BOOKING_ID = "BK9988776655"
BL_ID = "ONEYSHA1234567"
PO_ID = "PO-445566"
PRICE = "USD 1850"
EMAIL = "ops@examplecorp.test"


def write_headers(ws, headers):
    for i, h in enumerate(headers, 1):
        ws.cell(1, i, h)


def write_row(ws, headers, values, yellow_cols=()):
    r = ws.max_row + 1
    for i, h in enumerate(headers, 1):
        cell = ws.cell(r, i, values.get(h))
        if h in yellow_cols:
            cell.fill = YELLOW


def make_ledger(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sea export"
    write_headers(ws, EXPORT_HEADERS)
    write_row(
        ws,
        EXPORT_HEADERS,
        {
            "#": 1,
            "Type + size": "FCL 1x20'GP",
            "POL": "Laem Chabang",
            "POD": "Tokyo",
            "Carrier / co-loader": "ONE",
            "Booking no.": BOOKING_ID,
            "PO": PO_ID,
            "Vessel / Voyage": "DEMO STAR 101E",
            "ETD (Bangkok)": "Wed 07-Jan",
            "Cut-offs (CY / SI / VGM / LCL closing)": "CY 05 Jan 17:00",
            "Container pickup / return": f"Empty released; box {CONTAINER_ID}",
            "Missing documents": "invoice",
            "Risk flags": f"{DENY_CUSTOMER} asked for {PRICE}; booking {BOOKING_ID}; mail {EMAIL}",
            "Source / notes": f"internal {DENY_PERSON}",
            "K-sold? (evidence)": "private",
            "Status": "Booked",
            "Carrier site check": "found 08:10 BKK",
            "Last updated (BKK)": "01 Jan 09:00",
        },
    )
    write_row(
        ws,
        EXPORT_HEADERS,
        {
            "#": 2,
            "Type + size": "LCL ~2.0 CBM",
            "POL": "Bangkok",
            "POD": "Busan",
            "Carrier / co-loader": "ExamplePerson co-loader",
            "Booking no.": "SHOULDNOTSHOW1",
            "PO": "PO-HIDDEN",
            "Vessel / Voyage": "TBA",
            "ETD (Bangkok)": "TBA",
            "Cut-offs (CY / SI / VGM / LCL closing)": "TBA",
            "Container pickup / return": "n/a",
            "Missing documents": "booking confirmation",
            "Risk flags": "NO BOOKING YET",
            "Source / notes": DENY_CUSTOMER,
            "Status": "PENDING - no schedule",
            "Last updated (BKK)": "01 Jan 09:10",
        },
        yellow_cols=("Vessel / Voyage", "ETD (Bangkok)", "Carrier / co-loader"),
    )

    wi = wb.create_sheet("Sea import")
    write_headers(wi, IMPORT_HEADERS)
    write_row(
        wi,
        IMPORT_HEADERS,
        {
            "#": 1,
            "Type + size": "FCL 1x40'HC",
            "POL": "Shanghai",
            "POD": "Laem Chabang",
            "Carrier / co-loader": "COSCO",
            "B/L no.": BL_ID,
            "Container no.": CONTAINER_ID,
            "PO": PO_ID,
            "Vessel / Voyage": "DEMO RIVER 088S",
            "ETD (origin)": "Fri 02-Jan",
            "ETA (Thailand)": "Mon 12-Jan",
            "ATA (actual)": "",
            "Commodity": "Machine parts",
            "Pkgs / CBM / GW": "18 pkgs / 42 CBM / 9800 kg",
            "D/O / customs status": "Awaiting D/O",
            "Missing documents": "arrival notice",
            "Free time / demurrage until": "20 Jan",
            "Risk flags": f"B/L {BL_ID}; container {CONTAINER_ID}; {DENY_PERSON}; {PRICE}",
            "Source / notes": EMAIL,
            "Status": "In transit",
            "Last updated (BKK)": "01 Jan 09:20",
        },
    )

    wd = wb.create_sheet("Departed (last 7 days)")
    write_headers(wd, EXPORT_HEADERS)
    write_row(
        wd,
        EXPORT_HEADERS,
        {
            "#": 1,
            "Type + size": "FCL 1x20'GP",
            "POL": "Laem Chabang",
            "POD": "Hamburg",
            "Carrier / co-loader": "Hapag",
            "Booking no.": BOOKING_ID,
            "Vessel / Voyage": "DEMO SEA 200W",
            "ETD (Bangkok)": "ATD Mon 29-Dec 16:00 ACTUAL",
            "Status": "Departed",
        },
    )

    wa = wb.create_sheet("Arrived (last 7 days)")
    write_headers(wa, IMPORT_HEADERS)
    write_row(
        wa,
        IMPORT_HEADERS,
        {
            "#": 1,
            "Type + size": "LCL ~1.2 CBM",
            "POL": "Ningbo",
            "POD": "Bangkok",
            "Carrier / co-loader": "SITC",
            "B/L no.": BL_ID,
            "Container no.": CONTAINER_ID,
            "Vessel / Voyage": "DEMO BAY 12N",
            "ETA (Thailand)": "Tue 30-Dec",
            "ATA (actual)": "Tue 30-Dec",
            "Status": "Arrived",
        },
    )

    wr = wb.create_sheet("Removed per K")
    wr["A1"] = DENY_CUSTOMER
    wn = wb.create_sheet("Notes")
    wn["A1"] = f"{DENY_PERSON} {EMAIL} {CONTAINER_ID}"
    wb.save(path)


class BoardBuildTest(unittest.TestCase):
    def test_export_import_render_and_privacy(self):
        with tempfile.TemporaryDirectory() as tmp:
            ledger = os.path.join(tmp, "ledger.xlsx")
            cfg = os.path.join(tmp, "private.json")
            out = os.path.join(tmp, "site")
            make_ledger(ledger)
            with open(cfg, "w", encoding="utf-8") as fh:
                json.dump(
                    {
                        "denylist": [DENY_CUSTOMER, DENY_PERSON],
                        "rewrites": [{"find": "ExamplePerson", "replace": "CoLoaderX"}],
                    },
                    fh,
                )
            build_board.main([ledger, "--private-config", cfg, "--out", out])
            html_path = os.path.join(out, "index.html")
            self.assertTrue(os.path.isfile(html_path))
            with open(html_path, encoding="utf-8") as fh:
                page = fh.read()

            self.assertIn('id="export"', page)
            self.assertIn('id="import"', page)
            self.assertIn("Export <b>2</b>", page)
            self.assertIn("Import <b>1</b>", page)
            self.assertIn("Laem Chabang", page)
            self.assertIn("Tokyo", page)
            self.assertIn("Shanghai", page)
            self.assertIn("Machine parts", page)
            self.assertIn("Departed (last 7 days)", page)
            self.assertIn("Arrived (last 7 days)", page)
            self.assertIn("CoLoaderX", page)
            self.assertIn("sea.feilogistics.app", page)
            self.assertTrue(os.path.isfile(os.path.join(out, "CNAME")))

            lowered = page.lower()
            self.assertNotIn(DENY_CUSTOMER.lower(), lowered)
            self.assertNotIn(DENY_PERSON.lower(), lowered)
            self.assertNotIn("@", page)
            self.assertNotIn(PRICE, page)
            self.assertNotIn("1850", page)
            self.assertNotIn(CONTAINER_ID, page)
            self.assertNotIn(BOOKING_ID, page)
            self.assertNotIn(BL_ID, page)
            self.assertNotIn(PO_ID, page)
            self.assertNotIn("SHOULDNOTSHOW1", page)
            self.assertNotIn("PO-HIDDEN", page)
            self.assertIsNone(re.search(r"\b[A-Z]{4}\d{7}\b", page))

    def test_empty_sheets_show_empty_state(self):
        with tempfile.TemporaryDirectory() as tmp:
            ledger = os.path.join(tmp, "empty.xlsx")
            cfg = os.path.join(tmp, "private.json")
            out = os.path.join(tmp, "site")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sea export"
            write_headers(ws, EXPORT_HEADERS)
            wi = wb.create_sheet("Sea import")
            write_headers(wi, IMPORT_HEADERS)
            wb.save(ledger)
            with open(cfg, "w", encoding="utf-8") as fh:
                json.dump({"denylist": [], "rewrites": []}, fh)
            build_board.main([ledger, "--private-config", cfg, "--out", out])
            with open(os.path.join(out, "index.html"), encoding="utf-8") as fh:
                page = fh.read()
            self.assertIn("No export shipments on the board right now.", page)
            self.assertIn("No import shipments on the board right now.", page)
            self.assertIn("Export <b>0</b>", page)
            self.assertIn("Import <b>0</b>", page)

    def test_private_config_inside_repo_is_rejected(self):
        inside = os.path.join(ROOT, "examples", "private-config.example.json")
        with self.assertRaises(SystemExit):
            build_board.load_private_config(inside)


if __name__ == "__main__":
    unittest.main()
