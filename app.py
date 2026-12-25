import io
import json
import os
import re
from flask import Flask, render_template, request, send_file
from google import genai
from google.genai import types
from PIL import Image
from docx import Document

app = Flask(__name__)

TEMPLATE_PATH = "template.docx"

PROMPT = """
أنت مساعد قانوني متخصص في تفريغ كشوفات الجلسات القضائية المكتوبة بخط اليد.
استخرج البيانات من الصورة بدقة وأعدها بصيغة JSON فقط بدون أي نص إضافي أو علامات markdown.
الشكل المطلوب:
{
  "court_name": "",
  "session_date": "",
  "cases": [
    {
      "number": "",
      "case_number": "",
      "parties": "",
      "subject": "",
      "decision": "",
      "notes": ""
    }
  ]
}
إذا كان حقل غير واضح ضع علامة (?) ولا تخترع بيانات.
"""


def extract_json(text: str) -> dict:
    cleaned = text.strip()
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
    cleaned = re.sub(r"\s*```$", "", cleaned)
    match = re.search(r"\{.*\}", cleaned, re.DOTALL)
    if match:
        cleaned = match.group(0)
    return json.loads(cleaned)


def fill_template(data: dict, template_path: str) -> io.BytesIO:
    doc = Document(template_path)

    replacements = {
        "{{court_name}}": data.get("court_name", ""),
        "{{session_date}}": data.get("session_date", ""),
    }

    for p in doc.paragraphs:
        for k, v in replacements.items():
            if k in p.text:
                p.text = p.text.replace(k, str(v))

    cases = data.get("cases", [])
    target_table = None

    for table in doc.tables:
        for row in table.rows:
            row_text = " ".join(cell.text for cell in row.cells)
            for k, v in replacements.items():
                if k in row_text:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            if k in p.text:
                                p.text = p.text.replace(k, str(v))
            if any("{{" in cell.text for cell in row.cells) and target_table is None:
                target_table = table

    if doc.tables:
        tbl = target_table or doc.tables[-1]
        for idx, case in enumerate(cases, start=1):
            row_cells = tbl.add_row().cells
            values = [
                str(case.get("number") or idx),
                str(case.get("case_number", "")),
                str(case.get("parties", "")),
                str(case.get("subject", "")),
                str(case.get("decision", "")),
                str(case.get("notes", "")),
            ]
            for c_idx, val in enumerate(values):
                if c_idx < len(row_cells):
                    row_cells[c_idx].text = val
    else:
        for idx, case in enumerate(cases, start=1):
            doc.add_paragraph(
                f"{idx}. رقم القضية: {case.get('case_number', '')} | "
                f"الأطراف: {case.get('parties', '')} | "
                f"الموضوع: {case.get('subject', '')} | "
                f"القرار: {case.get('decision', '')} | "
                f"ملاحظات: {case.get('notes', '')}"
            )

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        api_key = (request.form.get("api_key") or os.environ.get("GEMINI_API_KEY") or "").strip()
        if not api_key:
            return render_template("index.html", error="يرجى إدخال مفتاح GEMINI_API_KEY أو ضبطه في إعدادات Render.")

        manual_session_date = (request.form.get("session_date") or "").strip()

        files = request.files.getlist("images")
        valid_images = []
        for f in files:
            if f and f.filename:
                try:
                    img = Image.open(f.stream).convert("RGB")
                    valid_images.append(img)
                except Exception:
                    continue

        if not valid_images:
            return render_template("index.html", error="يرجى رفع صورة واحدة على الأقل لكشف الجلسات.")

        if not os.path.exists(TEMPLATE_PATH):
            return render_template("index.html", error="ملف القالب template.docx غير موجود في المستودع.")

        try:
            client = genai.Client(api_key=api_key)
            contents = [PROMPT, *valid_images]
            response = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=contents,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                ),
            )
            data = extract_json(response.text or "{}")
            if manual_session_date:
                data["session_date"] = manual_session_date

            docx_stream = fill_template(data, TEMPLATE_PATH)
            date_part = re.sub(r"[^\w\-]+", "-", str(data.get("session_date") or "كشف-الجلسات")).strip("-")
            filename = f"كشف-الجلسات-{date_part or 'output'}.docx"
            return send_file(
                docx_stream,
                as_attachment=True,
                download_name=filename,
                mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        except Exception as e:
            return render_template("index.html", error=f"حدث خطأ أثناء المعالجة: {e}")

    return render_template("index.html", error=None)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
