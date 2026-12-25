"""Zero-dependency Excel (.xlsx) generator & parser + CSV parser for the Resource Demand Tracker."""

from __future__ import annotations

import csv
import io
import re
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

CANONICAL_STATUSES = [
    "Profiles on Hand",
    "Customer Evaluation",
    "Rejected",
    "Onboarding",
]

TEMPLATE_HEADERS = [
    "Name",
    "Contact No",
    "Email",
    "Skills",
    "Exp",
    "Requirement Mapped To",
    "Status",
]

# Map normalized header labels -> internal profile dict key
HEADER_ALIASES = {
    "name": "name",
    "candidate name": "name",
    "profile name": "name",
    "resource name": "name",
    "full name": "name",
    "contact no": "contact_no",
    "contact no.": "contact_no",
    "contact": "contact_no",
    "contact number": "contact_no",
    "phone": "contact_no",
    "phone no": "contact_no",
    "phone number": "contact_no",
    "mobile": "contact_no",
    "mobile no": "contact_no",
    "email": "email",
    "email id": "email",
    "email address": "email",
    "e-mail": "email",
    "skills": "skills",
    "skill": "skills",
    "primary skill": "skills",
    "primary skills": "skills",
    "skill set": "skills",
    "skillset": "skills",
    "exp": "exp",
    "exp.": "exp",
    "experience": "exp",
    "experience (yrs)": "exp",
    "exp (yrs)": "exp",
    "years of experience": "exp",
    "total exp": "exp",
    "total experience": "exp",
    "requirement mapped to": "requirement_mapped_to",
    "requirement": "requirement_mapped_to",
    "req mapped to": "requirement_mapped_to",
    "req id": "requirement_mapped_to",
    "requirement id": "requirement_mapped_to",
    "demand id": "requirement_mapped_to",
    "mapped requirement": "requirement_mapped_to",
    "status": "status",
    "profile status": "status",
    "stage": "status",
    "current status": "status",
}

STATUS_ALIASES = {
    "profiles on hand": "Profiles on Hand",
    "profile on hand": "Profiles on Hand",
    "on hand": "Profiles on Hand",
    "onhand": "Profiles on Hand",
    "in hand": "Profiles on Hand",
    "available": "Profiles on Hand",
    "sourced": "Profiles on Hand",
    "screened": "Profiles on Hand",
    "shortlisted": "Profiles on Hand",
    "new": "Profiles on Hand",
    "pool": "Profiles on Hand",
    "customer evaluation": "Customer Evaluation",
    "client evaluation": "Customer Evaluation",
    "evaluation": "Customer Evaluation",
    "in evaluation": "Customer Evaluation",
    "interview": "Customer Evaluation",
    "client interview": "Customer Evaluation",
    "customer interview": "Customer Evaluation",
    "l1": "Customer Evaluation",
    "l2": "Customer Evaluation",
    "submitted": "Customer Evaluation",
    "shared": "Customer Evaluation",
    "shared with client": "Customer Evaluation",
    "rejected": "Rejected",
    "reject": "Rejected",
    "declined": "Rejected",
    "dropped": "Rejected",
    "not selected": "Rejected",
    "client reject": "Rejected",
    "screen reject": "Rejected",
    "onboarding": "Onboarding",
    "onboarded": "Onboarding",
    "in onboarding": "Onboarding",
    "selected": "Onboarding",
    "offered": "Onboarding",
    "offer accepted": "Onboarding",
    "joined": "Onboarding",
    "hired": "Onboarding",
}


def normalize_status(raw: str) -> tuple[str, bool]:
    """Return (canonical_status, was_exact_or_recognized)."""
    cleaned = re.sub(r"\s+", " ", (raw or "").strip()).lower()
    if not cleaned:
        return "Profiles on Hand", False
    if cleaned in STATUS_ALIASES:
        return STATUS_ALIASES[cleaned], True
    return "Profiles on Hand", False


def _col_letter(idx_1based: int) -> str:
    """Convert 1-based column index to Excel column letter (1 -> A, 27 -> AA)."""
    letters = []
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def _col_index_from_ref(cell_ref: str) -> int:
    """Extract 0-based column index from an A1-style reference like 'C12'."""
    match = re.match(r"^([A-Za-z]+)", cell_ref or "")
    if not match:
        return 0
    col = 0
    for ch in match.group(1).upper():
        col = col * 26 + (ord(ch) - 64)
    return col - 1


def _xml_text(value: object) -> str:
    if value is None:
        return ""
    text = str(value)
    # Strip illegal XML 1.0 control characters except tab, LF, CR
    text = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", text)
    return escape(text)


def _build_cell_xml(col_idx_1: int, row_idx_1: int, value: object, style_idx: int) -> str:
    ref = f"{_col_letter(col_idx_1)}{row_idx_1}"
    if value is None or value == "":
        return f'<c r="{ref}" s="{style_idx}"/>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}" s="{style_idx}"><v>{value}</v></c>'
    text = _xml_text(value)
    return f'<c r="{ref}" s="{style_idx}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


def _build_sheet_xml(
    headers: list[str],
    rows: list[list[object]],
    col_widths: list[float],
    status_dropdown_col: int | None = None,
    enable_autofilter: bool = True,
    freeze_header: bool = True,
    totals_row: list[object] | None = None,
) -> str:
    last_col = _col_letter(len(headers))
    total_rows = 1 + len(rows) + (1 if totals_row else 0)

    sheet_views = (
        '<sheetViews><sheetView workbookViewId="0">'
        + ('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' if freeze_header else "")
        + "</sheetView></sheetViews>"
    )

    cols_xml = "<cols>" + "".join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(col_widths, start=1)
    ) + "</cols>"

    row_xmls: list[str] = []

    # Header row (style 1: dark navy fill, bold white text)
    header_cells = "".join(
        _build_cell_xml(c_idx, 1, h, 1) for c_idx, h in enumerate(headers, start=1)
    )
    row_xmls.append(f'<row r="1" ht="26" customHeight="1">{header_cells}</row>')

    # Data rows (style 2: normal text, style 3: zebra fill, style 4: centered number, style 5: zebra centered number)
    for r_offset, row in enumerate(rows, start=2):
        is_even = r_offset % 2 == 0
        cells = []
        for c_idx in range(1, len(headers) + 1):
            val = row[c_idx - 1] if c_idx - 1 < len(row) else ""
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                style = 4 if is_even else 5
            else:
                style = 2 if is_even else 3
            cells.append(_build_cell_xml(c_idx, r_offset, val, style))
        row_xmls.append(f'<row r="{r_offset}" ht="21" customHeight="1">{"".join(cells)}</row>')

    # Optional totals row (style 6: bold tinted summary)
    if totals_row:
        t_row_num = 2 + len(rows)
        t_cells = "".join(
            _build_cell_xml(c_idx, t_row_num, totals_row[c_idx - 1] if c_idx - 1 < len(totals_row) else "", 6)
            for c_idx in range(1, len(headers) + 1)
        )
        row_xmls.append(f'<row r="{t_row_num}" ht="24" customHeight="1">{t_cells}</row>')

    auto_filter_xml = ""
    if enable_autofilter and headers:
        filter_end_row = max(2, 1 + len(rows))
        auto_filter_xml = f'<autoFilter ref="A1:{last_col}{filter_end_row}"/>'

    data_validations_xml = ""
    if status_dropdown_col is not None:
        col_ltr = _col_letter(status_dropdown_col)
        formula = ",".join(CANONICAL_STATUSES)
        data_validations_xml = (
            '<dataValidations count="1">'
            f'<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" '
            f'promptTitle="Profile Status" prompt="Select one of the tracker statuses." '
            f'errorTitle="Invalid Status" error="Choose: Profiles on Hand, Customer Evaluation, Rejected, or Onboarding." '
            f'sqref="{col_ltr}2:{col_ltr}500">'
            f'<formula1>"{escape(formula)}"</formula1>'
            "</dataValidation></dataValidations>"
        )

    dim = f"A1:{last_col}{total_rows}"
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="{dim}"/>'
        f"{sheet_views}"
        '<sheetFormatPr defaultRowHeight="20"/>'
        f"{cols_xml}"
        f'<sheetData>{"".join(row_xmls)}</sheetData>'
        f"{auto_filter_xml}"
        f"{data_validations_xml}"
        "</worksheet>"
    )


def _build_styles_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="3">'
        '<font><sz val="10"/><color rgb="FF1E293B"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>'
        "</fonts>"
        '<fills count="5">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        '<border>'
        '<left style="thin"><color rgb="FFCBD5E1"/></left>'
        '<right style="thin"><color rgb="FFCBD5E1"/></right>'
        '<top style="thin"><color rgb="FFCBD5E1"/></top>'
        '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>'
        "<diagonal/>"
        "</border>"
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="7">'
        # 0: Default
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        # 1: Header
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="left" vertical="center" wrapText="1"/></xf>'
        # 2: Data text (white)
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="left" vertical="center"/></xf>'
        # 3: Data text (zebra)
        '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="left" vertical="center"/></xf>'
        # 4: Data number (white)
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="center"/></xf>'
        # 5: Data number (zebra)
        '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="center"/></xf>'
        # 6: Totals row
        '<xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="center"/></xf>'
        "</cellXfs>"
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    )


def build_workbook_bytes(sheets: list[dict]) -> bytes:
    """Build a valid multi-sheet .xlsx file in memory.

    Each item in `sheets` is a dict:
      {
        "name": str,
        "headers": list[str],
        "rows": list[list[object]],
        "col_widths": list[float],
        "status_dropdown_col": int | None,
        "enable_autofilter": bool,
        "totals_row": list[object] | None,
      }
    """
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        sheet_overrides = "".join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        content_types = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/styles.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            f"{sheet_overrides}"
            "</Types>"
        )
        zf.writestr("[Content_Types].xml", content_types)

        root_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/>'
            "</Relationships>"
        )
        zf.writestr("_rels/.rels", root_rels)

        sheet_entries = "".join(
            f'<sheet name="{escape(s["name"][:31])}" sheetId="{i}" r:id="rId{i}"/>'
            for i, s in enumerate(sheets, start=1)
        )
        workbook_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f"<sheets>{sheet_entries}</sheets>"
            "</workbook>"
        )
        zf.writestr("xl/workbook.xml", workbook_xml)

        wb_rels_entries = "".join(
            f'<Relationship Id="rId{i}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        style_rid = len(sheets) + 1
        wb_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f"{wb_rels_entries}"
            f'<Relationship Id="rId{style_rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
            'Target="styles.xml"/>'
            "</Relationships>"
        )
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", _build_styles_xml())

        for i, s in enumerate(sheets, start=1):
            xml_str = _build_sheet_xml(
                headers=s["headers"],
                rows=s["rows"],
                col_widths=s.get("col_widths", [20] * len(s["headers"])),
                status_dropdown_col=s.get("status_dropdown_col"),
                enable_autofilter=s.get("enable_autofilter", True),
                freeze_header=s.get("freeze_header", True),
                totals_row=s.get("totals_row"),
            )
            zf.writestr(f"xl/worksheets/sheet{i}.xml", xml_str)

    return buf.getvalue()


def generate_profiles_template_xlsx() -> bytes:
    """Generate the blank (plus sample rows) Excel upload template."""
    sample_rows = [
        [
            "Aarav Sharma",
            "+1-555-0192",
            "aarav.sharma@example.com",
            "React / Frontend",
            "6 yrs",
            "REQ-101 - Portal Revamp",
            "Profiles on Hand",
        ],
        [
            "Priya Nair",
            "+1-555-0148",
            "priya.nair@example.com",
            "Java / Spring Boot",
            "8 yrs",
            "REQ-102 - Core API Migration",
            "Customer Evaluation",
        ],
        [
            "Marcus Reed",
            "+1-555-0174",
            "marcus.reed@example.com",
            "AWS / DevOps",
            "7 yrs",
            "REQ-103 - Cloud Infra",
            "Onboarding",
        ],
    ]
    instructions_rows = [
        ["Name", "Required", "Full name of the candidate / resource (e.g., Aarav Sharma)."],
        ["Contact No", "Recommended", "Phone or mobile number (text format recommended)."],
        ["Email", "Recommended", "Candidate email address."],
        ["Skills", "Required", "Primary skill category (matches Skills-wise Demand table on Home page)."],
        ["Exp", "Recommended", "Total experience (e.g., 5 yrs, 6.5, 8+ yrs)."],
        ["Requirement Mapped To", "Recommended", "Client requirement ID or role name (e.g., REQ-101 - Portal Revamp)."],
        [
            "Status",
            "Required",
            "Must be one of: Profiles on Hand | Customer Evaluation | Rejected | Onboarding. "
            "Use the dropdown in column G of the Profiles sheet.",
        ],
    ]
    return build_workbook_bytes(
        [
            {
                "name": "Profiles",
                "headers": TEMPLATE_HEADERS,
                "rows": sample_rows,
                "col_widths": [22, 18, 28, 22, 12, 28, 22],
                "status_dropdown_col": 7,
                "enable_autofilter": True,
            },
            {
                "name": "Instructions",
                "headers": ["Column Name", "Requirement", "Description & Allowed Values"],
                "rows": instructions_rows,
                "col_widths": [24, 16, 72],
                "status_dropdown_col": None,
                "enable_autofilter": False,
            },
        ]
    )


def generate_profiles_export_xlsx(profiles: list[dict]) -> bytes:
    """Export current profiles to an .xlsx workbook."""
    rows = [
        [
            p.get("name", ""),
            p.get("contact_no", ""),
            p.get("email", ""),
            p.get("skills", ""),
            p.get("exp", ""),
            p.get("requirement_mapped_to", ""),
            p.get("status", "Profiles on Hand"),
        ]
        for p in profiles
    ]
    return build_workbook_bytes(
        [
            {
                "name": "Profiles",
                "headers": TEMPLATE_HEADERS,
                "rows": rows,
                "col_widths": [22, 18, 28, 22, 12, 28, 22],
                "status_dropdown_col": 7,
                "enable_autofilter": True,
            }
        ]
    )


def generate_summary_export_xlsx(summary_rows: list[dict], totals: dict) -> bytes:
    """Export the Home page Skills-wise Demand Summary table to .xlsx."""
    headers = [
        "Skills",
        "No. of Requirements",
        "No. of Profiles on Hand",
        "Customer Evaluation",
        "Rejected",
        "Onboarding",
        "Open Gap",
        "Fulfillment %",
    ]
    rows = []
    for item in summary_rows:
        req = int(item.get("requirements", 0))
        onb = int(item.get("onboarding", 0))
        gap = max(0, req - onb)
        pct = f"{round((onb / req) * 100)}%" if req > 0 else "—"
        rows.append(
            [
                item.get("skill", ""),
                req,
                int(item.get("profiles_on_hand", 0)),
                int(item.get("customer_evaluation", 0)),
                int(item.get("rejected", 0)),
                onb,
                gap,
                pct,
            ]
        )
    tot_req = int(totals.get("requirements", 0))
    tot_onb = int(totals.get("onboarding", 0))
    tot_gap = max(0, tot_req - tot_onb)
    tot_pct = f"{round((tot_onb / tot_req) * 100)}%" if tot_req > 0 else "—"
    totals_row = [
        "Total",
        tot_req,
        int(totals.get("profiles_on_hand", 0)),
        int(totals.get("customer_evaluation", 0)),
        int(totals.get("rejected", 0)),
        tot_onb,
        tot_gap,
        tot_pct,
    ]
    return build_workbook_bytes(
        [
            {
                "name": "Demand Summary",
                "headers": headers,
                "rows": rows,
                "col_widths": [26, 20, 22, 20, 14, 14, 14, 16],
                "status_dropdown_col": None,
                "enable_autofilter": True,
                "totals_row": totals_row,
            }
        ]
    )


def _strip_ns(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def _read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    strings: list[str] = []
    for si in root:
        if _strip_ns(si.tag) != "si":
            continue
        parts = []
        for elem in si.iter():
            if _strip_ns(elem.tag) == "t" and elem.text is not None:
                parts.append(elem.text)
        strings.append("".join(parts))
    return strings


def _find_first_sheet_path(zf: zipfile.ZipFile) -> str:
    names = set(zf.namelist())
    if "xl/workbook.xml" in names and "xl/_rels/workbook.xml.rels" in names:
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map: dict[str, str] = {}
        for rel in rels_root:
            if _strip_ns(rel.tag) == "Relationship":
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    rel_map[rid] = target

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets_candidates: list[tuple[str, str]] = []
        for elem in wb_root.iter():
            if _strip_ns(elem.tag) == "sheet":
                sheet_name = elem.attrib.get("name", "")
                rid = ""
                for k, v in elem.attrib.items():
                    if k.endswith("}id") or k == "r:id":
                        rid = v
                        break
                target = rel_map.get(rid, "")
                if target:
                    target = target.lstrip("/")
                    if not target.startswith("xl/"):
                        target = f"xl/{target}"
                    if target in names:
                        sheets_candidates.append((sheet_name, target))
        # Prefer a sheet named 'Profiles' if present, else first sheet
        for sheet_name, target in sheets_candidates:
            if sheet_name.strip().lower() == "profiles":
                return target
        if sheets_candidates:
            return sheets_candidates[0][1]

    for candidate in sorted(names):
        if candidate.startswith("xl/worksheets/sheet") and candidate.endswith(".xml"):
            return candidate
    raise ValueError("No worksheet found inside the uploaded .xlsx file.")


def _parse_xlsx_rows(data: bytes) -> list[list[str]]:
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as exc:
        raise ValueError("The uploaded file is not a valid .xlsx Excel workbook.") from exc

    with zf:
        shared_strings = _read_shared_strings(zf)
        sheet_path = _find_first_sheet_path(zf)
        root = ET.fromstring(zf.read(sheet_path))

        raw_rows: list[list[str]] = []
        for row_elem in root.iter():
            if _strip_ns(row_elem.tag) != "row":
                continue
            row_cells: dict[int, str] = {}
            next_col = 0
            for cell in row_elem:
                if _strip_ns(cell.tag) != "c":
                    continue
                ref = cell.attrib.get("r", "")
                col_idx = _col_index_from_ref(ref) if ref else next_col
                next_col = col_idx + 1

                cell_type = cell.attrib.get("t", "")
                val_text = ""

                if cell_type == "inlineStr":
                    parts = [
                        e.text for e in cell.iter() if _strip_ns(e.tag) == "t" and e.text is not None
                    ]
                    val_text = "".join(parts)
                else:
                    v_elem = None
                    for child in cell:
                        if _strip_ns(child.tag) == "v":
                            v_elem = child
                            break
                    if v_elem is not None and v_elem.text is not None:
                        raw_v = v_elem.text
                        if cell_type == "s":
                            idx = int(raw_v)
                            val_text = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                        elif cell_type == "b":
                            val_text = "TRUE" if raw_v == "1" else "FALSE"
                        else:
                            # Clean Excel float artifacts like 5.0 -> 5 or phone numbers
                            if re.fullmatch(r"-?\d+\.0+", raw_v):
                                val_text = raw_v.split(".")[0]
                            else:
                                val_text = raw_v
                row_cells[col_idx] = val_text.strip()

            if row_cells:
                max_col = max(row_cells.keys())
                row_list = [row_cells.get(i, "") for i in range(max_col + 1)]
                if any(cell != "" for cell in row_list):
                    raw_rows.append(row_list)

        return raw_rows


def _parse_csv_rows(data: bytes) -> list[list[str]]:
    text = data.decode("utf-8-sig", errors="replace")
    reader = csv.reader(io.StringIO(text))
    return [[cell.strip() for cell in row] for row in reader if any(cell.strip() for cell in row)]


def parse_uploaded_profiles(filename: str, data: bytes) -> dict:
    """Parse an uploaded .xlsx or .csv file into validated profile records."""
    lower_name = (filename or "").lower()
    if lower_name.endswith(".csv"):
        raw_rows = _parse_csv_rows(data)
    elif lower_name.endswith(".xlsx"):
        raw_rows = _parse_xlsx_rows(data)
    else:
        # Try xlsx first, then csv
        try:
            raw_rows = _parse_xlsx_rows(data)
        except ValueError:
            raw_rows = _parse_csv_rows(data)

    if not raw_rows:
        raise ValueError("The uploaded file appears to be empty.")

    # Locate the header row (first row containing at least 2 recognized columns)
    header_row_idx = None
    col_map: dict[int, str] = {}
    for idx, row in enumerate(raw_rows[:10]):
        candidate_map: dict[int, str] = {}
        for c_idx, cell in enumerate(row):
            norm = re.sub(r"\s+", " ", cell.strip().lower())
            if norm in HEADER_ALIASES:
                candidate_map[c_idx] = HEADER_ALIASES[norm]
        if len(set(candidate_map.values())) >= 2:
            header_row_idx = idx
            col_map = candidate_map
            break

    if header_row_idx is None:
        raise ValueError(
            "Could not detect template headers. Please use the Excel template with columns: "
            + ", ".join(TEMPLATE_HEADERS)
        )

    parsed_profiles: list[dict] = []
    warnings: list[str] = []

    for row_num, row in enumerate(raw_rows[header_row_idx + 1 :], start=header_row_idx + 2):
        record = {
            "name": "",
            "contact_no": "",
            "email": "",
            "skills": "",
            "exp": "",
            "requirement_mapped_to": "",
            "status": "",
        }
        for c_idx, field_key in col_map.items():
            if c_idx < len(row):
                record[field_key] = row[c_idx].strip()

        # Skip completely empty rows
        if not any(record.values()):
            continue

        row_warnings: list[str] = []
        if not record["name"]:
            row_warnings.append("Missing Name")
        if not record["skills"]:
            row_warnings.append("Missing Skills")

        raw_status = record["status"]
        canon_status, recognized = normalize_status(raw_status)
        if not recognized:
            if raw_status:
                row_warnings.append(
                    f'Unrecognized status "{raw_status}" mapped to "{canon_status}"'
                )
            else:
                row_warnings.append(f'Blank status defaulted to "{canon_status}"')
        record["status"] = canon_status

        if row_warnings:
            warnings.append(f"Row {row_num}: " + "; ".join(row_warnings))

        parsed_profiles.append(
            {
                **record,
                "_row": row_num,
                "_warnings": row_warnings,
            }
        )

    if not parsed_profiles:
        raise ValueError("No profile data rows found below the header row.")

    return {
        "profiles": parsed_profiles,
        "warnings": warnings,
        "detected_columns": list(dict.fromkeys(col_map.values())),
        "total_rows": len(parsed_profiles),
    }
