"""Resource Demand & Fulfillment Tracker — Zero-dependency Python 3 + SQLite Web Server."""

from __future__ import annotations

import base64
import json
import mimetypes
import os
import re
import sqlite3
import sys
import urllib.parse
from contextlib import contextmanager
from datetime import datetime, timezone
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from xlsx_utils import (
    CANONICAL_STATUSES,
    generate_profiles_export_xlsx,
    generate_profiles_template_xlsx,
    generate_summary_export_xlsx,
    normalize_status,
    parse_uploaded_profiles,
)

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
DATA_DIR = BASE_DIR / "data"
DB_PATH = Path(os.environ.get("DB_PATH", str(DATA_DIR / "tracker.db")))


def utc_now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def skill_key(skill: str) -> str:
    return re.sub(r"\s+", " ", (skill or "").strip()).lower()


SAMPLE_REQUIREMENTS = [
    ("React / Frontend", 6),
    ("Java / Spring Boot", 8),
    ("Python / Data Eng", 5),
    ("AWS / DevOps", 4),
    ("QA Automation", 4),
]

SAMPLE_PROFILES = [
    ("Aarav Sharma", "+1-555-0192", "aarav.sharma@talentpool.io", "React / Frontend", "6 yrs", "REQ-101 - Customer Portal", "Onboarding"),
    ("Meera Krishnan", "+1-555-0134", "meera.k@talentpool.io", "React / Frontend", "5 yrs", "REQ-101 - Customer Portal", "Onboarding"),
    ("Daniel Brooks", "+1-555-0177", "daniel.brooks@talentpool.io", "React / Frontend", "7 yrs", "REQ-101 - Customer Portal", "Customer Evaluation"),
    ("Sneha Patel", "+1-555-0161", "sneha.patel@talentpool.io", "React / Frontend", "4.5 yrs", "REQ-104 - Design System", "Profiles on Hand"),
    ("Liam O'Connor", "+1-555-0188", "liam.oconnor@talentpool.io", "React / Frontend", "3.5 yrs", "REQ-104 - Design System", "Rejected"),
    ("Priya Nair", "+1-555-0148", "priya.nair@talentpool.io", "Java / Spring Boot", "8 yrs", "REQ-102 - Core API Migration", "Customer Evaluation"),
    ("Vikram Rao", "+1-555-0123", "vikram.rao@talentpool.io", "Java / Spring Boot", "9 yrs", "REQ-102 - Core API Migration", "Onboarding"),
    ("Elena Gomez", "+1-555-0155", "elena.gomez@talentpool.io", "Java / Spring Boot", "7 yrs", "REQ-102 - Core API Migration", "Onboarding"),
    ("Karthik Subramanian", "+1-555-0199", "karthik.s@talentpool.io", "Java / Spring Boot", "6 yrs", "REQ-105 - Payments Service", "Profiles on Hand"),
    ("Noah Bennett", "+1-555-0112", "noah.bennett@talentpool.io", "Java / Spring Boot", "5 yrs", "REQ-105 - Payments Service", "Profiles on Hand"),
    ("Rohan Deshmukh", "+1-555-0166", "rohan.d@talentpool.io", "Java / Spring Boot", "4 yrs", "REQ-102 - Core API Migration", "Rejected"),
    ("Ananya Iyer", "+1-555-0141", "ananya.iyer@talentpool.io", "Python / Data Eng", "7 yrs", "REQ-106 - Analytics Lakehouse", "Onboarding"),
    ("Lucas Meyer", "+1-555-0182", "lucas.meyer@talentpool.io", "Python / Data Eng", "6 yrs", "REQ-106 - Analytics Lakehouse", "Customer Evaluation"),
    ("Divya Menon", "+1-555-0129", "divya.menon@talentpool.io", "Python / Data Eng", "5 yrs", "REQ-106 - Analytics Lakehouse", "Profiles on Hand"),
    ("Marcus Reed", "+1-555-0174", "marcus.reed@talentpool.io", "AWS / DevOps", "8 yrs", "REQ-103 - Cloud Infra", "Onboarding"),
    ("Chloe Chen", "+1-555-0139", "chloe.chen@talentpool.io", "AWS / DevOps", "6.5 yrs", "REQ-103 - Cloud Infra", "Customer Evaluation"),
    ("Siddharth Verma", "+1-555-0158", "siddharth.v@talentpool.io", "AWS / DevOps", "5 yrs", "REQ-103 - Cloud Infra", "Profiles on Hand"),
    ("Hannah Kim", "+1-555-0194", "hannah.kim@talentpool.io", "QA Automation", "5.5 yrs", "REQ-107 - Release Automation", "Onboarding"),
    ("Arjun Reddy", "+1-555-0117", "arjun.reddy@talentpool.io", "QA Automation", "4 yrs", "REQ-107 - Release Automation", "Customer Evaluation"),
    ("Olivia Grant", "+1-555-0168", "olivia.grant@talentpool.io", "QA Automation", "6 yrs", "REQ-107 - Release Automation", "Rejected"),
]


class TrackerDB:
    def __init__(self, db_path: Path = DB_PATH):
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_schema()

    @contextmanager
    def _connect(self):
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        try:
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def _init_schema(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS skill_requirements (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    skill TEXT NOT NULL,
                    skill_key TEXT NOT NULL UNIQUE,
                    requirements INTEGER NOT NULL DEFAULT 0,
                    updated_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS profiles (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL,
                    contact_no TEXT NOT NULL DEFAULT '',
                    email TEXT NOT NULL DEFAULT '',
                    skills TEXT NOT NULL DEFAULT '',
                    exp TEXT NOT NULL DEFAULT '',
                    requirement_mapped_to TEXT NOT NULL DEFAULT '',
                    status TEXT NOT NULL DEFAULT 'Profiles on Hand',
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );
                """
            )
            initialized = conn.execute(
                "SELECT value FROM settings WHERE key = 'initialized'"
            ).fetchone()
            if not initialized:
                self._seed_sample_data_conn(conn)
                conn.execute(
                    "INSERT OR REPLACE INTO settings (key, value) VALUES ('initialized', '1')"
                )
                conn.execute(
                    "INSERT OR IGNORE INTO settings (key, value) VALUES ('client_name', 'Client Engagement')"
                )

    def _seed_sample_data_conn(self, conn: sqlite3.Connection) -> None:
        now = utc_now()
        conn.execute("DELETE FROM skill_requirements")
        conn.execute("DELETE FROM profiles")
        for skill, req_count in SAMPLE_REQUIREMENTS:
            conn.execute(
                """
                INSERT INTO skill_requirements (skill, skill_key, requirements, updated_at)
                VALUES (?, ?, ?, ?)
                """,
                (skill, skill_key(skill), req_count, now),
            )
        for name, contact_no, email, skills, exp, req_mapped, status in SAMPLE_PROFILES:
            conn.execute(
                """
                INSERT INTO profiles
                    (name, contact_no, email, skills, exp, requirement_mapped_to, status, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (name, contact_no, email, skills, exp, req_mapped, status, now, now),
            )

    def get_client_name(self) -> str:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT value FROM settings WHERE key = 'client_name'"
            ).fetchone()
            return row["value"] if row else "Client Engagement"

    def set_client_name(self, name: str) -> str:
        cleaned = (name or "").strip() or "Client Engagement"
        with self._connect() as conn:
            conn.execute(
                "INSERT OR REPLACE INTO settings (key, value) VALUES ('client_name', ?)",
                (cleaned,),
            )
        return cleaned

    def reset_sample(self) -> None:
        with self._connect() as conn:
            self._seed_sample_data_conn(conn)

    def clear_all(self) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM profiles")
            conn.execute("DELETE FROM skill_requirements")

    def list_requirements(self) -> list[dict]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT id, skill, requirements, updated_at FROM skill_requirements ORDER BY skill COLLATE NOCASE"
            ).fetchall()
            return [dict(r) for r in rows]

    def upsert_requirement(self, skill: str, requirements: int) -> dict:
        clean_skill = re.sub(r"\s+", " ", (skill or "").strip())
        if not clean_skill:
            raise ValueError("Skill name is required.")
        req_val = max(0, int(requirements))
        s_key = skill_key(clean_skill)
        now = utc_now()
        with self._connect() as conn:
            existing = conn.execute(
                "SELECT id FROM skill_requirements WHERE skill_key = ?", (s_key,)
            ).fetchone()
            if existing:
                conn.execute(
                    """
                    UPDATE skill_requirements
                    SET skill = ?, requirements = ?, updated_at = ?
                    WHERE id = ?
                    """,
                    (clean_skill, req_val, now, existing["id"]),
                )
                row_id = existing["id"]
            else:
                cur = conn.execute(
                    """
                    INSERT INTO skill_requirements (skill, skill_key, requirements, updated_at)
                    VALUES (?, ?, ?, ?)
                    """,
                    (clean_skill, s_key, req_val, now),
                )
                row_id = cur.lastrowid
            row = conn.execute(
                "SELECT id, skill, requirements, updated_at FROM skill_requirements WHERE id = ?",
                (row_id,),
            ).fetchone()
            return dict(row)

    def update_requirement(self, req_id: int, skill: str | None, requirements: int | None) -> dict:
        with self._connect() as conn:
            existing = conn.execute(
                "SELECT id, skill, requirements FROM skill_requirements WHERE id = ?",
                (req_id,),
            ).fetchone()
            if not existing:
                raise KeyError("Skill requirement not found.")
            new_skill = (
                re.sub(r"\s+", " ", skill.strip())
                if skill is not None and skill.strip()
                else existing["skill"]
            )
            new_req = (
                max(0, int(requirements))
                if requirements is not None
                else int(existing["requirements"])
            )
            new_key = skill_key(new_skill)
            conflict = conn.execute(
                "SELECT id FROM skill_requirements WHERE skill_key = ? AND id != ?",
                (new_key, req_id),
            ).fetchone()
            if conflict:
                raise ValueError(f'Skill "{new_skill}" already exists in the demand table.')
            conn.execute(
                """
                UPDATE skill_requirements
                SET skill = ?, skill_key = ?, requirements = ?, updated_at = ?
                WHERE id = ?
                """,
                (new_skill, new_key, new_req, utc_now(), req_id),
            )
            row = conn.execute(
                "SELECT id, skill, requirements, updated_at FROM skill_requirements WHERE id = ?",
                (req_id,),
            ).fetchone()
            return dict(row)

    def delete_requirement(self, req_id: int) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM skill_requirements WHERE id = ?", (req_id,))

    def list_profiles(
        self,
        q: str = "",
        skill: str = "",
        status: str = "",
    ) -> list[dict]:
        clauses: list[str] = []
        params: list[object] = []

        if q.strip():
            like = f"%{q.strip()}%"
            clauses.append(
                "(name LIKE ? OR contact_no LIKE ? OR email LIKE ? OR skills LIKE ? OR requirement_mapped_to LIKE ?)"
            )
            params.extend([like, like, like, like, like])

        if skill.strip():
            clauses.append("LOWER(TRIM(skills)) = LOWER(TRIM(?))")
            params.append(skill.strip())

        if status.strip():
            clauses.append("status = ?")
            params.append(status.strip())

        where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        sql = f"""
            SELECT id, name, contact_no, email, skills, exp, requirement_mapped_to, status, created_at, updated_at
            FROM profiles
            {where_sql}
            ORDER BY id DESC
        """
        with self._connect() as conn:
            rows = conn.execute(sql, params).fetchall()
            return [dict(r) for r in rows]

    def create_profile(self, data: dict) -> dict:
        name = (data.get("name") or "").strip()
        if not name:
            raise ValueError("Candidate Name is required.")
        skills = re.sub(r"\s+", " ", (data.get("skills") or "").strip())
        if not skills:
            raise ValueError("Skills field is required.")
        status, _ = normalize_status(data.get("status") or "Profiles on Hand")
        now = utc_now()
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO profiles
                    (name, contact_no, email, skills, exp, requirement_mapped_to, status, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    name,
                    (data.get("contact_no") or "").strip(),
                    (data.get("email") or "").strip(),
                    skills,
                    (data.get("exp") or "").strip(),
                    (data.get("requirement_mapped_to") or "").strip(),
                    status,
                    now,
                    now,
                ),
            )
            row = conn.execute("SELECT * FROM profiles WHERE id = ?", (cur.lastrowid,)).fetchone()
            return dict(row)

    def update_profile(self, profile_id: int, data: dict) -> dict:
        with self._connect() as conn:
            existing = conn.execute("SELECT * FROM profiles WHERE id = ?", (profile_id,)).fetchone()
            if not existing:
                raise KeyError("Profile not found.")
            existing_dict = dict(existing)

            name = (data.get("name", existing_dict["name"]) or "").strip()
            if not name:
                raise ValueError("Candidate Name is required.")
            skills = re.sub(r"\s+", " ", (data.get("skills", existing_dict["skills"]) or "").strip())
            if not skills:
                raise ValueError("Skills field is required.")
            raw_status = data.get("status", existing_dict["status"])
            status, _ = normalize_status(raw_status)

            conn.execute(
                """
                UPDATE profiles
                SET name = ?, contact_no = ?, email = ?, skills = ?, exp = ?,
                    requirement_mapped_to = ?, status = ?, updated_at = ?
                WHERE id = ?
                """,
                (
                    name,
                    (data.get("contact_no", existing_dict["contact_no"]) or "").strip(),
                    (data.get("email", existing_dict["email"]) or "").strip(),
                    skills,
                    (data.get("exp", existing_dict["exp"]) or "").strip(),
                    (data.get("requirement_mapped_to", existing_dict["requirement_mapped_to"]) or "").strip(),
                    status,
                    utc_now(),
                    profile_id,
                ),
            )
            row = conn.execute("SELECT * FROM profiles WHERE id = ?", (profile_id,)).fetchone()
            return dict(row)

    def delete_profile(self, profile_id: int) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM profiles WHERE id = ?", (profile_id,))

    def bulk_delete_profiles(self, ids: list[int]) -> int:
        clean_ids = [int(i) for i in ids]
        if not clean_ids:
            return 0
        placeholders = ",".join("?" for _ in clean_ids)
        with self._connect() as conn:
            cur = conn.execute(f"DELETE FROM profiles WHERE id IN ({placeholders})", clean_ids)
            return cur.rowcount

    def bulk_update_status(self, ids: list[int], status: str) -> int:
        clean_ids = [int(i) for i in ids]
        if not clean_ids:
            return 0
        canon_status, _ = normalize_status(status)
        placeholders = ",".join("?" for _ in clean_ids)
        with self._connect() as conn:
            cur = conn.execute(
                f"UPDATE profiles SET status = ?, updated_at = ? WHERE id IN ({placeholders})",
                [canon_status, utc_now(), *clean_ids],
            )
            return cur.rowcount

    def import_profiles(self, profiles: list[dict], mode: str = "append") -> dict:
        if mode not in ("append", "replace"):
            raise ValueError("Import mode must be 'append' or 'replace'.")
        now = utc_now()
        inserted = 0
        skipped = 0
        with self._connect() as conn:
            if mode == "replace":
                conn.execute("DELETE FROM profiles")

            for item in profiles:
                name = (item.get("name") or "").strip()
                skills = re.sub(r"\s+", " ", (item.get("skills") or "").strip())
                if not name and not skills:
                    skipped += 1
                    continue
                if not name:
                    name = "(Unnamed Candidate)"
                if not skills:
                    skills = "Unspecified"
                status, _ = normalize_status(item.get("status") or "Profiles on Hand")
                conn.execute(
                    """
                    INSERT INTO profiles
                        (name, contact_no, email, skills, exp, requirement_mapped_to, status, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        name,
                        (item.get("contact_no") or "").strip(),
                        (item.get("email") or "").strip(),
                        skills,
                        (item.get("exp") or "").strip(),
                        (item.get("requirement_mapped_to") or "").strip(),
                        status,
                        now,
                        now,
                    ),
                )
                inserted += 1

        return {"inserted": inserted, "skipped": skipped, "mode": mode}

    def get_summary(self) -> dict:
        with self._connect() as conn:
            req_rows = conn.execute(
                "SELECT id, skill, skill_key, requirements FROM skill_requirements"
            ).fetchall()
            profile_rows = conn.execute(
                "SELECT skills, status FROM profiles"
            ).fetchall()

        buckets: dict[str, dict] = {}
        for r in req_rows:
            buckets[r["skill_key"]] = {
                "id": r["id"],
                "skill": r["skill"],
                "requirements": int(r["requirements"]),
                "profiles_on_hand": 0,
                "customer_evaluation": 0,
                "rejected": 0,
                "onboarding": 0,
                "total_profiles": 0,
                "has_requirement_record": True,
            }

        for p in profile_rows:
            raw_skill = re.sub(r"\s+", " ", (p["skills"] or "").strip()) or "Unspecified"
            s_key = skill_key(raw_skill)
            if s_key not in buckets:
                buckets[s_key] = {
                    "id": None,
                    "skill": raw_skill,
                    "requirements": 0,
                    "profiles_on_hand": 0,
                    "customer_evaluation": 0,
                    "rejected": 0,
                    "onboarding": 0,
                    "total_profiles": 0,
                    "has_requirement_record": False,
                }
            bucket = buckets[s_key]
            bucket["total_profiles"] += 1
            st, _ = normalize_status(p["status"])
            if st == "Profiles on Hand":
                bucket["profiles_on_hand"] += 1
            elif st == "Customer Evaluation":
                bucket["customer_evaluation"] += 1
            elif st == "Rejected":
                bucket["rejected"] += 1
            elif st == "Onboarding":
                bucket["onboarding"] += 1

        summary_rows = sorted(buckets.values(), key=lambda x: x["skill"].lower())
        totals = {
            "skills_count": len(summary_rows),
            "requirements": sum(r["requirements"] for r in summary_rows),
            "profiles_on_hand": sum(r["profiles_on_hand"] for r in summary_rows),
            "customer_evaluation": sum(r["customer_evaluation"] for r in summary_rows),
            "rejected": sum(r["rejected"] for r in summary_rows),
            "onboarding": sum(r["onboarding"] for r in summary_rows),
            "total_profiles": sum(r["total_profiles"] for r in summary_rows),
        }
        totals["open_gap"] = max(0, totals["requirements"] - totals["onboarding"])
        totals["fulfillment_pct"] = (
            round((totals["onboarding"] / totals["requirements"]) * 100)
            if totals["requirements"] > 0
            else 0
        )

        return {
            "client_name": self.get_client_name(),
            "statuses": CANONICAL_STATUSES,
            "totals": totals,
            "skills": summary_rows,
        }


def make_handler(db: TrackerDB):
    class TrackerHandler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args) -> None:
            if os.environ.get("TRACKER_QUIET") != "1":
                super().log_message(format, *args)

        def _send_json(self, payload: object, status: int = HTTPStatus.OK) -> None:
            body = json.dumps(payload).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def _send_bytes(
            self,
            data: bytes,
            content_type: str,
            filename: str | None = None,
            status: int = HTTPStatus.OK,
        ) -> None:
            self.send_response(status)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(data)))
            if filename:
                self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(data)

        def _read_json_body(self) -> dict:
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length) if length > 0 else b"{}"
            try:
                return json.loads(raw.decode("utf-8"))
            except json.JSONDecodeError as exc:
                raise ValueError("Invalid JSON request body.") from exc

        def _serve_static(self, rel_path: str) -> None:
            clean = rel_path.lstrip("/") or "index.html"
            target = (STATIC_DIR / clean).resolve()
            if not str(target).startswith(str(STATIC_DIR.resolve())) or not target.is_file():
                target = STATIC_DIR / "index.html"
            mime, _ = mimetypes.guess_type(str(target))
            data = target.read_bytes()
            self._send_bytes(data, f"{mime or 'application/octet-stream'}; charset=utf-8")

        def do_GET(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            qs = urllib.parse.parse_qs(parsed.query)

            try:
                if path == "/health" or path == "/api/health":
                    self._send_json({"status": "ok"})
                    return

                if path == "/api/summary":
                    self._send_json(db.get_summary())
                    return

                if path == "/api/requirements":
                    self._send_json({"requirements": db.list_requirements()})
                    return

                if path == "/api/profiles":
                    q = qs.get("q", [""])[0]
                    skill = qs.get("skill", [""])[0]
                    status = qs.get("status", [""])[0]
                    profiles = db.list_profiles(q=q, skill=skill, status=status)
                    self._send_json({"profiles": profiles, "total": len(profiles)})
                    return

                if path == "/api/template/download":
                    xlsx_bytes = generate_profiles_template_xlsx()
                    self._send_bytes(
                        xlsx_bytes,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        filename="Resource_Profiles_Template.xlsx",
                    )
                    return

                if path == "/api/export/profiles":
                    profiles = db.list_profiles()
                    xlsx_bytes = generate_profiles_export_xlsx(profiles)
                    self._send_bytes(
                        xlsx_bytes,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        filename="Resource_Profiles_Export.xlsx",
                    )
                    return

                if path == "/api/export/summary":
                    summary = db.get_summary()
                    xlsx_bytes = generate_summary_export_xlsx(summary["skills"], summary["totals"])
                    self._send_bytes(
                        xlsx_bytes,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        filename="Demand_Fulfillment_Summary.xlsx",
                    )
                    return

                if path.startswith("/api/"):
                    self._send_json({"error": "Endpoint not found."}, HTTPStatus.NOT_FOUND)
                    return

                self._serve_static(path)
            except Exception as exc:
                self._send_json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)

        def do_POST(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            try:
                if path == "/api/requirements":
                    body = self._read_json_body()
                    item = db.upsert_requirement(body.get("skill", ""), body.get("requirements", 0))
                    self._send_json({"requirement": item, "summary": db.get_summary()}, HTTPStatus.CREATED)
                    return

                if path == "/api/profiles":
                    body = self._read_json_body()
                    profile = db.create_profile(body)
                    self._send_json({"profile": profile}, HTTPStatus.CREATED)
                    return

                if path == "/api/profiles/bulk-delete":
                    body = self._read_json_body()
                    deleted = db.bulk_delete_profiles(body.get("ids", []))
                    self._send_json({"deleted": deleted})
                    return

                if path == "/api/profiles/bulk-status":
                    body = self._read_json_body()
                    updated = db.bulk_update_status(body.get("ids", []), body.get("status", ""))
                    self._send_json({"updated": updated})
                    return

                if path == "/api/import/preview":
                    body = self._read_json_body()
                    filename = body.get("filename", "upload.xlsx")
                    content_b64 = body.get("content_base64", "")
                    if not content_b64:
                        raise ValueError("No file content uploaded.")
                    file_bytes = base64.b64decode(content_b64)
                    preview = parse_uploaded_profiles(filename, file_bytes)
                    self._send_json(preview)
                    return

                if path == "/api/import/commit":
                    body = self._read_json_body()
                    profiles = body.get("profiles", [])
                    mode = body.get("mode", "append")
                    result = db.import_profiles(profiles, mode=mode)
                    self._send_json({**result, "summary": db.get_summary()})
                    return

                if path == "/api/reset-sample":
                    db.reset_sample()
                    self._send_json({"ok": True, "summary": db.get_summary()})
                    return

                if path == "/api/clear-all":
                    db.clear_all()
                    self._send_json({"ok": True, "summary": db.get_summary()})
                    return

                self._send_json({"error": "Endpoint not found."}, HTTPStatus.NOT_FOUND)
            except ValueError as exc:
                self._send_json({"error": str(exc)}, HTTPStatus.BAD_REQUEST)
            except KeyError as exc:
                self._send_json({"error": str(exc)}, HTTPStatus.NOT_FOUND)
            except Exception as exc:
                self._send_json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)

        def do_PUT(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            try:
                if path == "/api/settings":
                    body = self._read_json_body()
                    name = db.set_client_name(body.get("client_name", ""))
                    self._send_json({"client_name": name})
                    return

                m_req = re.fullmatch(r"/api/requirements/(\d+)", path)
                if m_req:
                    req_id = int(m_req.group(1))
                    body = self._read_json_body()
                    item = db.update_requirement(
                        req_id,
                        skill=body.get("skill"),
                        requirements=body.get("requirements"),
                    )
                    self._send_json({"requirement": item, "summary": db.get_summary()})
                    return

                m_prof = re.fullmatch(r"/api/profiles/(\d+)", path)
                if m_prof:
                    prof_id = int(m_prof.group(1))
                    body = self._read_json_body()
                    profile = db.update_profile(prof_id, body)
                    self._send_json({"profile": profile})
                    return

                self._send_json({"error": "Endpoint not found."}, HTTPStatus.NOT_FOUND)
            except ValueError as exc:
                self._send_json({"error": str(exc)}, HTTPStatus.BAD_REQUEST)
            except KeyError as exc:
                self._send_json({"error": str(exc)}, HTTPStatus.NOT_FOUND)
            except Exception as exc:
                self._send_json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)

        def do_DELETE(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            try:
                m_req = re.fullmatch(r"/api/requirements/(\d+)", path)
                if m_req:
                    db.delete_requirement(int(m_req.group(1)))
                    self._send_json({"ok": True, "summary": db.get_summary()})
                    return

                m_prof = re.fullmatch(r"/api/profiles/(\d+)", path)
                if m_prof:
                    db.delete_profile(int(m_prof.group(1)))
                    self._send_json({"ok": True})
                    return

                self._send_json({"error": "Endpoint not found."}, HTTPStatus.NOT_FOUND)
            except Exception as exc:
                self._send_json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)

    return TrackerHandler


def run_server(host: str | None = None, port: int = 8080) -> None:
    bind_host = host or os.environ.get("HOST", "0.0.0.0")
    db = TrackerDB(DB_PATH)
    server = ThreadingHTTPServer((bind_host, port), make_handler(db))
    print(f"Resource Demand & Fulfillment Tracker running at http://{bind_host}:{port}")
    print("Press Ctrl+C to stop.")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down server...")
        server.server_close()


if __name__ == "__main__":
    port_arg = int(sys.argv[1]) if len(sys.argv) > 1 else int(os.environ.get("PORT", "8080"))
    run_server(port=port_arg)
