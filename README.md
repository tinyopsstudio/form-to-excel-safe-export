# Form to Excel Safe Export

A small, runnable reference implementation for collecting browser form submissions and exporting them to an Excel workbook without concurrent writes corrupting the file.

The durable source is SQLite. XLSX files are generated on demand with OpenPyXL and replaced atomically. Each submission receives a unique identifier and UTC timestamp, and retrying the same identifier does not create a duplicate row. Every export includes a raw `Submissions` worksheet plus a `Summary` worksheet with response, blank, unique, and numeric counts and averages for numeric fields. Newly introduced form fields are included automatically.

## Run locally

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python app.py
```

Open `http://127.0.0.1:5000`. Download the workbook from `http://127.0.0.1:5000/export.xlsx`.

If port 5000 is already in use, set `FORM_EXPORT_PORT` before starting the app.

## Test

```bash
python -m unittest discover -s tests
```

## Production notes

- Put authentication in front of the export route.
- Configure TLS at the reverse proxy.
- Change the sample fields to match the production form labels.
- Back up the SQLite database, which is the authoritative record.
- Use a production WSGI server instead of Flask's development server.

All included names and form values are synthetic. Built by TinyOps Studio LLC.

## Need it adapted?

TinyOps can review an existing form-to-spreadsheet workflow, identify duplicate or corruption risks, and return a written repair plan. [Buy the $99 workflow audit](https://tinyopsstudio.gumroad.com/l/workflow-audit?wanted=true&utm_source=github&utm_medium=readme&utm_campaign=form_to_excel_demo).
