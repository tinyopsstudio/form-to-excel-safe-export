"""Concurrent-safe submission storage and Excel export."""

from __future__ import annotations

import json
import os
import sqlite3
import tempfile
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Mapping

from openpyxl import Workbook
from openpyxl.styles import Font


class DuplicateSubmission(ValueError):
    """Raised when the same submission identifier is stored twice."""


class SubmissionStore:
    def __init__(self, database_path: str | Path) -> None:
        self.database_path = Path(database_path)
        self.database_path.parent.mkdir(parents=True, exist_ok=True)
        self._initialize()

    def _connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.database_path, timeout=15)
        connection.execute("PRAGMA journal_mode=WAL")
        connection.execute("PRAGMA busy_timeout=15000")
        return connection

    def _initialize(self) -> None:
        with self._connect() as connection:
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS submissions (
                    submission_id TEXT PRIMARY KEY,
                    submitted_at_utc TEXT NOT NULL,
                    payload_json TEXT NOT NULL
                )
                """
            )

    @staticmethod
    def _clean_fields(fields: Mapping[str, object]) -> dict[str, str]:
        cleaned = {}
        for label, value in fields.items():
            normalized_label = " ".join(str(label).split())
            if not normalized_label:
                continue
            cleaned[normalized_label] = " ".join(str(value or "").split())
        return cleaned

    def add(
        self,
        fields: Mapping[str, object],
        *,
        submission_id: str | None = None,
    ) -> dict[str, str]:
        cleaned = self._clean_fields(fields)
        if not cleaned:
            raise ValueError("At least one form field is required")
        row_id = submission_id or str(uuid.uuid4())
        submitted_at = datetime.now(timezone.utc).isoformat()
        try:
            with self._connect() as connection:
                connection.execute("BEGIN IMMEDIATE")
                connection.execute(
                    "INSERT INTO submissions VALUES (?, ?, ?)",
                    (row_id, submitted_at, json.dumps(cleaned, sort_keys=True)),
                )
        except sqlite3.IntegrityError as exc:
            raise DuplicateSubmission(row_id) from exc
        return {"submission_id": row_id, "submitted_at_utc": submitted_at}

    def rows(self) -> list[dict[str, object]]:
        with self._connect() as connection:
            records = connection.execute(
                """
                SELECT submission_id, submitted_at_utc, payload_json
                FROM submissions
                ORDER BY submitted_at_utc, submission_id
                """
            ).fetchall()
        return [
            {
                "Submission ID": row_id,
                "Submitted At (UTC)": submitted_at,
                **json.loads(payload_json),
            }
            for row_id, submitted_at, payload_json in records
        ]

    def export_xlsx(self, output_path: str | Path) -> Path:
        output = Path(output_path)
        output.parent.mkdir(parents=True, exist_ok=True)
        rows = self.rows()
        headers = ["Submission ID", "Submitted At (UTC)"]
        for row in rows:
            for key in row:
                if key not in headers:
                    headers.append(key)

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Submissions"
        sheet.append(headers)
        for row in rows:
            sheet.append([row.get(header, "") for header in headers])
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        summary = workbook.create_sheet("Summary")
        summary.append(["Workbook Summary"])
        summary["A1"].font = Font(bold=True, size=14)
        summary.append([])
        summary.append(["Total submissions", len(rows)])
        summary.append([])
        summary.append(
            ["Field", "Responses", "Blank", "Unique", "Numeric responses", "Average"]
        )
        for cell in summary[5]:
            cell.font = Font(bold=True)

        data_headers = [
            header
            for header in headers
            if header not in {"Submission ID", "Submitted At (UTC)"}
        ]
        for header in data_headers:
            values = [str(row.get(header, "")).strip() for row in rows]
            populated = [value for value in values if value]
            numeric_values = []
            for value in populated:
                try:
                    numeric_values.append(float(value.replace(",", "")))
                except ValueError:
                    continue
            average = (
                sum(numeric_values) / len(numeric_values)
                if numeric_values
                else None
            )
            summary.append(
                [
                    header,
                    len(populated),
                    len(values) - len(populated),
                    len(set(populated)),
                    len(numeric_values),
                    average,
                ]
            )
        summary.freeze_panes = "A6"
        summary.auto_filter.ref = summary.dimensions
        summary.column_dimensions["A"].width = 28
        for column in "BCDEF":
            summary.column_dimensions[column].width = 18

        file_descriptor, temp_name = tempfile.mkstemp(
            prefix="submissions-",
            suffix=".xlsx",
            dir=output.parent,
        )
        os.close(file_descriptor)
        try:
            workbook.save(temp_name)
            os.replace(temp_name, output)
        finally:
            if os.path.exists(temp_name):
                os.unlink(temp_name)
        return output
