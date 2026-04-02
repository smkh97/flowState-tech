import os
import json
import sqlite3
from datetime import datetime
from io import BytesIO
from pathlib import Path

from dotenv import load_dotenv
from flask import Flask, render_template, request, send_file, jsonify
from google import genai
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

load_dotenv(Path(__file__).parent / ".env", override=True)

app = Flask(__name__)

DB = "leads.db"
VISIBLE_ROWS = 3
SALES_URL = os.environ.get("SALES_URL", "https://calendly.com/your-link")

# ── Database ──────────────────────────────────────────────────────────

def get_db():
    conn = sqlite3.connect(DB)
    conn.execute(
        "CREATE TABLE IF NOT EXISTS leads ("
        "  email TEXT PRIMARY KEY, name TEXT, company TEXT,"
        "  url TEXT, leads_json TEXT, created_at TEXT)"
    )
    return conn


def lead_exists(email):
    with get_db() as c:
        return c.execute("SELECT 1 FROM leads WHERE email=?", (email,)).fetchone() is not None


def save_lead(email, name, company, url, data):
    with get_db() as c:
        c.execute(
            "INSERT OR IGNORE INTO leads VALUES(?,?,?,?,?,?)",
            (email, name, company, url, json.dumps(data), datetime.utcnow().isoformat()),
        )


def get_lead(email):
    with get_db() as c:
        row = c.execute("SELECT leads_json, company FROM leads WHERE email=?", (email,)).fetchone()
    return (json.loads(row[0]), row[1]) if row else (None, None)


# ── Gemini ────────────────────────────────────────────────────────────

PROMPT = """You are FlowState AI's Lead Intelligence Engine.

Analyze this B2B company and generate a "Ready-to-Close" lead dossier.

COMPANY: {company}
WEBSITE: {url}

STEPS:
1. Identify what specific, painful problem this company solves (their "Pill").
2. List 3 real "Change Events" in 2026 that cause this problem to explode.
3. Generate exactly 5 real target companies that are currently experiencing
   these pain triggers. Use real company names and realistic scenarios.

For each target, provide a specific, technical "Why Now" signal — not generic.
Use industry slang. Be blunt. No fluff.

Return ONLY valid JSON — no markdown fences, no explanation:
{{
  "pill": "One sentence: what painful problem this company solves",
  "triggers": ["change event 1", "change event 2", "change event 3"],
  "leads": [
    {{
      "company": "Real target company name",
      "signal": "Specific Why Now trigger with dates or events",
      "evidence": "Observable proof of their pain — the hook",
      "decision_maker": "Exact job title to contact",
      "hook": "1-sentence cold opener. Lead with pain. No 'I noticed' fluff."
    }}
  ]
}}"""


def parse_json_response(text):
    text = text.strip()
    if text.startswith("```"):
        text = "\n".join(text.split("\n")[1:])
        text = text.rsplit("```", 1)[0].strip()
    return json.loads(text)


def generate_leads(company, url):
    client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
    resp = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=PROMPT.format(company=company, url=url),
    )
    return parse_json_response(resp.text)


# ── Excel ─────────────────────────────────────────────────────────────

NAVY = PatternFill("solid", fgColor="1B2A4A")
HEADER_BG = PatternFill("solid", fgColor="E2E8F0")
LOCKED_BG = PatternFill("solid", fgColor="F1F5F9")
COL_WIDTHS = {"A": 25, "B": 40, "C": 45, "D": 22, "E": 50}
HEADERS = ["Target Company", "Why Now (Signal)", "Evidence (Hook)", "Decision Maker", "Outreach Opener"]


def build_excel(data, company_name):
    wb = Workbook()
    ws = wb.active
    ws.title = "FlowState Sample"

    for col_letter, width in COL_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

    ws.merge_cells("A1:E1")
    title = ws["A1"]
    title.value = f"FlowState AI — Sample Intelligence for {company_name}"
    title.font = Font(color="FFFFFF", bold=True, size=14)
    title.fill = NAVY
    title.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 40

    ws.merge_cells("A2:E2")
    pill = ws["A2"]
    pill.value = f"Their Pain: {data.get('pill', 'N/A')}"
    pill.font = Font(italic=True, size=11, color="4A5568")

    for col, h in enumerate(HEADERS, 1):
        cell = ws.cell(row=3, column=col, value=h)
        cell.font = Font(bold=True, size=10)
        cell.fill = HEADER_BG
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    for i, lead in enumerate(data.get("leads", [])):
        row = 4 + i
        ws.cell(row=row, column=1, value=lead.get("company", ""))

        if i < VISIBLE_ROWS:
            ws.cell(row=row, column=2, value=lead.get("signal", "")).alignment = Alignment(wrap_text=True)
            ws.cell(row=row, column=3, value=lead.get("evidence", "")).alignment = Alignment(wrap_text=True)
            ws.cell(row=row, column=4, value=lead.get("decision_maker", ""))
            ws.cell(row=row, column=5, value=lead.get("hook", "")).alignment = Alignment(wrap_text=True)
        else:
            for col in range(2, 6):
                cell = ws.cell(row=row, column=col, value="Contact sales for full access")
                cell.font = Font(color="94A3B8", italic=True)
                cell.fill = LOCKED_BG

    cta_row = 4 + len(data.get("leads", [])) + 1
    ws.merge_cells(f"A{cta_row}:E{cta_row}")
    cta = ws[f"A{cta_row}"]
    cta.value = "Want 50+ leads like these every Monday?  Book a call with FlowState AI"
    cta.font = Font(bold=True, size=12, color="2563EB")
    cta.alignment = Alignment(horizontal="center")
    ws.row_dimensions[cta_row].height = 35

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ── Routes ────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html", sales_url=SALES_URL)


@app.route("/generate", methods=["POST"])
def generate():
    body = request.json or {}
    email = body.get("email", "").strip().lower()
    name = body.get("name", "").strip()
    company = body.get("company_name", "").strip()
    url = body.get("company_url", "").strip()

    if not all([email, name, company, url]):
        return jsonify(error="All fields are required."), 400

    if lead_exists(email):
        return jsonify(gated=True, sales_url=SALES_URL)

    try:
        data = generate_leads(company, url)
    except Exception as e:
        return jsonify(error=f"Generation failed — {e}"), 500

    save_lead(email, name, company, url, data)

    preview = []
    for i, lead in enumerate(data.get("leads", [])):
        if i < VISIBLE_ROWS:
            preview.append(lead)
        else:
            preview.append({"company": lead.get("company", ""), "locked": True})

    return jsonify(pill=data.get("pill"), triggers=data.get("triggers", []), leads=preview, sales_url=SALES_URL)


@app.route("/download", methods=["POST"])
def download():
    email = (request.json or {}).get("email", "").strip().lower()
    data, company = get_lead(email)

    if not data:
        return jsonify(error="No report found."), 404

    excel = build_excel(data, company)
    filename = f"flowstate-{company.lower().replace(' ', '-')}.xlsx"
    return send_file(excel, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     download_name=filename, as_attachment=True)


if __name__ == "__main__":
    if not os.environ.get("GEMINI_API_KEY"):
        print("Set GEMINI_API_KEY environment variable before running.")
        raise SystemExit(1)
    app.run(debug=True, port=5000)
