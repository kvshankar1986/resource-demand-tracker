"""End-to-end automated tests for Resource Demand & Fulfillment Tracker."""

from __future__ import annotations

import base64
import io
import json
import os
import sys
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
import zipfile
from http.server import ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from server import TrackerDB, make_handler
from xlsx_utils import (
    TEMPLATE_HEADERS,
    generate_profiles_export_xlsx,
    generate_profiles_template_xlsx,
    generate_summary_export_xlsx,
    parse_uploaded_profiles,
)


def build_shared_strings_xlsx() -> bytes:
    """Create an Excel-style .xlsx using sharedStrings.xml and sparse cell refs (e.g. skipping col B)."""
    shared = [
        "Name",
        "Contact No",
        "Email",
        "Skills",
        "Exp",
        "Requirement Mapped To",
        "Status",
        "Kiran Desai",
        "kiran@client.io",
        "Go / Microservices",
        "REQ-205 - Billing",
        "Client Evaluation",
        "Nadia Ali",
        "+1-555-9999",
        "nadia@client.io",
        "React / Frontend",
        "REQ-101 - Customer Portal",
        "Onboarded",
    ]
    si_xml = "".join(f"<si><t>{s}</t></si>" for s in shared)
    shared_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(shared)}" uniqueCount="{len(shared)}">'
        f"{si_xml}</sst>"
    )
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheetData>"
        '<row r="1">'
        '<c r="A1" t="s"><v>0</v></c>'
        '<c r="B1" t="s"><v>1</v></c>'
        '<c r="C1" t="s"><v>2</v></c>'
        '<c r="D1" t="s"><v>3</v></c>'
        '<c r="E1" t="s"><v>4</v></c>'
        '<c r="F1" t="s"><v>5</v></c>'
        '<c r="G1" t="s"><v>6</v></c>'
        "</row>"
        # Row 2 deliberately skips B2 (blank Contact No) and stores numeric Exp = 7.0
        '<row r="2">'
        '<c r="A2" t="s"><v>7</v></c>'
        '<c r="C2" t="s"><v>8</v></c>'
        '<c r="D2" t="s"><v>9</v></c>'
        '<c r="E2"><v>7.0</v></c>'
        '<c r="F2" t="s"><v>10</v></c>'
        '<c r="G2" t="s"><v>11</v></c>'
        "</row>"
        '<row r="3">'
        '<c r="A3" t="s"><v>12</v></c>'
        '<c r="B3" t="s"><v>13</v></c>'
        '<c r="C3" t="s"><v>14</v></c>'
        '<c r="D3" t="s"><v>15</v></c>'
        '<c r="E3"><v>5.5</v></c>'
        '<c r="F3" t="s"><v>16</v></c>'
        '<c r="G3" t="s"><v>17</v></c>'
        "</row>"
        "</sheetData></worksheet>"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Candidates" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>",
        )
        zf.writestr("xl/sharedStrings.xml", shared_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return buf.getvalue()


class TrackerTests(unittest.TestCase):
    def setUp(self) -> None:
        os.environ["TRACKER_QUIET"] = "1"
        self.tmpdir = tempfile.TemporaryDirectory()
        self.db_path = Path(self.tmpdir.name) / "test_tracker.db"
        self.db = TrackerDB(self.db_path)
        self.server = ThreadingHTTPServer(("127.0.0.1", 0), make_handler(self.db))
        self.port = self.server.server_address[1]
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self) -> None:
        self.server.shutdown()
        self.server.server_close()
        self.tmpdir.cleanup()

    def _req(self, path: str, method: str = "GET", body: dict | None = None):
        url = f"http://127.0.0.1:{self.port}{path}"
        data = json.dumps(body).encode("utf-8") if body is not None else None
        headers = {"Content-Type": "application/json"} if body is not None else {}
        req = urllib.request.Request(url, data=data, headers=headers, method=method)
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with opener.open(req) as resp:
            raw = resp.read()
            ctype = resp.headers.get("Content-Type", "")
            if "application/json" in ctype:
                return resp.status, json.loads(raw.decode("utf-8"))
            return resp.status, raw

    def test_template_roundtrip_and_excel_parser(self) -> None:
        tpl_bytes = generate_profiles_template_xlsx()
        with zipfile.ZipFile(io.BytesIO(tpl_bytes)) as zf:
            self.assertIn("xl/worksheets/sheet1.xml", zf.namelist())
            self.assertIn("xl/worksheets/sheet2.xml", zf.namelist())
            sheet1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            self.assertIn("<dataValidations", sheet1)
            for h in TEMPLATE_HEADERS:
                self.assertIn(h, sheet1)

        parsed = parse_uploaded_profiles("Resource_Profiles_Template.xlsx", tpl_bytes)
        self.assertEqual(parsed["total_rows"], 3)
        self.assertEqual(parsed["profiles"][0]["name"], "Aarav Sharma")
        self.assertEqual(parsed["profiles"][0]["status"], "Profiles on Hand")
        self.assertEqual(parsed["profiles"][1]["status"], "Customer Evaluation")
        self.assertEqual(parsed["profiles"][2]["status"], "Onboarding")

    def test_shared_strings_sparse_excel_import(self) -> None:
        xlsx_bytes = build_shared_strings_xlsx()
        parsed = parse_uploaded_profiles("client_export.xlsx", xlsx_bytes)
        self.assertEqual(parsed["total_rows"], 2)
        first = parsed["profiles"][0]
        self.assertEqual(first["name"], "Kiran Desai")
        self.assertEqual(first["contact_no"], "")
        self.assertEqual(first["email"], "kiran@client.io")
        self.assertEqual(first["exp"], "7")
        self.assertEqual(first["status"], "Customer Evaluation")

        second = parsed["profiles"][1]
        self.assertEqual(second["name"], "Nadia Ali")
        self.assertEqual(second["exp"], "5.5")
        self.assertEqual(second["status"], "Onboarding")

    def test_full_api_workflow(self) -> None:
        # 1. Home page HTML served
        status, html_bytes = self._req("/")
        self.assertEqual(status, 200)
        self.assertIn(b"Resource Demand", html_bytes)

        # 2. Summary matches seeded data
        status, summary = self._req("/api/summary")
        self.assertEqual(status, 200)
        self.assertEqual(summary["totals"]["requirements"], 27)
        self.assertEqual(summary["totals"]["total_profiles"], 20)

        # 3. Clear all, then add skill requirement & import Excel
        self._req("/api/clear-all", method="POST", body={})
        _, empty_sum = self._req("/api/summary")
        self.assertEqual(empty_sum["totals"]["total_profiles"], 0)
        self.assertEqual(empty_sum["totals"]["requirements"], 0)

        self._req(
            "/api/requirements",
            method="POST",
            body={"skill": "React / Frontend", "requirements": 5},
        )

        # 4. Import via preview + commit API using shared-strings Excel
        xlsx_b64 = base64.b64encode(build_shared_strings_xlsx()).decode("ascii")
        _, preview = self._req(
            "/api/import/preview",
            method="POST",
            body={"filename": "upload.xlsx", "content_base64": xlsx_b64},
        )
        self.assertEqual(preview["total_rows"], 2)

        _, commit = self._req(
            "/api/import/commit",
            method="POST",
            body={"profiles": preview["profiles"], "mode": "append"},
        )
        self.assertEqual(commit["inserted"], 2)

        # 5. Summary should now include both React / Frontend (5 req, 1 onboarding) and auto-discovered Go / Microservices (0 req, 1 eval)
        skills_map = {s["skill"]: s for s in commit["summary"]["skills"]}
        self.assertEqual(skills_map["React / Frontend"]["requirements"], 5)
        self.assertEqual(skills_map["React / Frontend"]["onboarding"], 1)
        self.assertEqual(skills_map["Go / Microservices"]["customer_evaluation"], 1)
        self.assertFalse(skills_map["Go / Microservices"]["has_requirement_record"])

        # 6. Update profile status & verify summary recalculates immediately
        _, prof_res = self._req("/api/profiles?skill=Go%20%2F%20Microservices")
        self.assertEqual(len(prof_res["profiles"]), 1)
        kiran_id = prof_res["profiles"][0]["id"]
        self._req(
            f"/api/profiles/{kiran_id}",
            method="PUT",
            body={"status": "Rejected"},
        )
        _, updated_sum = self._req("/api/summary")
        updated_map = {s["skill"]: s for s in updated_sum["skills"]}
        self.assertEqual(updated_map["Go / Microservices"]["rejected"], 1)
        self.assertEqual(updated_map["Go / Microservices"]["customer_evaluation"], 0)

        # 7. Template & Export endpoints return valid .xlsx files
        for endpoint in ("/api/template/download", "/api/export/profiles", "/api/export/summary"):
            st, raw = self._req(endpoint)
            self.assertEqual(st, 200)
            with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                self.assertIn("xl/workbook.xml", zf.namelist())

        # 8. Direct export helper sanity check
        exp_bytes = generate_profiles_export_xlsx(prof_res["profiles"])
        sum_bytes = generate_summary_export_xlsx(updated_sum["skills"], updated_sum["totals"])
        self.assertGreater(len(exp_bytes), 500)
        self.assertGreater(len(sum_bytes), 500)


if __name__ == "__main__":
    unittest.main()
