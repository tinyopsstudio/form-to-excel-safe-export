"""Small Flask form with duplicate-safe XLSX export."""

from __future__ import annotations

import os
from pathlib import Path

from flask import Flask, Response, render_template_string, request, send_file

from store import DuplicateSubmission, SubmissionStore


DATA_DIR = Path(os.environ.get("FORM_EXPORT_DATA_DIR", "data"))
STORE = SubmissionStore(DATA_DIR / "submissions.sqlite3")
EXPORT_PATH = DATA_DIR / "submissions.xlsx"

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 64 * 1024

FORM_HTML = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Submission form</title>
  <style>
    body { font: 16px/1.5 system-ui, sans-serif; max-width: 680px; margin: 3rem auto; padding: 0 1rem; }
    label { display: block; margin: 1rem 0 .25rem; font-weight: 650; }
    input, textarea, button { box-sizing: border-box; width: 100%; padding: .75rem; font: inherit; }
    button { margin-top: 1rem; cursor: pointer; }
    .notice { padding: .8rem; background: #eef8f0; border: 1px solid #b8dfc0; }
    .details { margin-top: 2rem; padding: 1rem 1.25rem; background: #f6f7f8; border-radius: .5rem; }
    .details h2 { margin-top: 0; font-size: 1.15rem; }
    .details ul { padding-left: 1.25rem; }
  </style>
</head>
<body>
  <h1>Project intake</h1>
  {% if notice %}<p class="notice">{{ notice }}</p>{% endif %}
  <form method="post">
    <input type="hidden" name="submission_id" value="{{ submission_id }}">
    <label for="name">Name</label>
    <input id="name" name="name" required maxlength="120">
    <label for="email">Email</label>
    <input id="email" name="email" type="email" required maxlength="200">
    <label for="request">Request</label>
    <textarea id="request" name="request" required maxlength="2000" rows="6"></textarea>
    <button type="submit">Submit</button>
  </form>
  <section class="details">
    <h2>Safe Excel export</h2>
    <ul>
      <li>SQLite remains the durable source of truth.</li>
      <li>Duplicate submission IDs do not create duplicate rows.</li>
      <li>The workbook is generated on demand and replaced atomically.</li>
    </ul>
    <a href="/export.xlsx">Download the current Excel export</a>
  </section>
</body>
</html>"""


@app.route("/", methods=["GET", "POST"])
def form() -> str | tuple[str, int]:
    notice = ""
    submission_id = request.form.get("submission_id") or os.urandom(16).hex()
    if request.method == "POST":
        fields = {
            "Name": request.form.get("name", ""),
            "Email": request.form.get("email", ""),
            "Request": request.form.get("request", ""),
        }
        if not all(fields.values()):
            return render_template_string(
                FORM_HTML,
                notice="All fields are required.",
                submission_id=submission_id,
            ), 400
        try:
            STORE.add(fields, submission_id=submission_id)
            notice = "Submission saved."
            submission_id = os.urandom(16).hex()
        except DuplicateSubmission:
            notice = "This submission was already saved."
    return render_template_string(
        FORM_HTML,
        notice=notice,
        submission_id=submission_id,
    )


@app.get("/export.xlsx")
def export() -> Response:
    STORE.export_xlsx(EXPORT_PATH)
    return send_file(
        EXPORT_PATH,
        as_attachment=True,
        download_name="submissions.xlsx",
    )


if __name__ == "__main__":
    app.run(
        host="127.0.0.1",
        port=int(os.environ.get("FORM_EXPORT_PORT", "5000")),
    )
