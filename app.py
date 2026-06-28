"""
One-click web app: upload a PDF, get a formatted Comment Resolution Sheet .xlsx back.

HOW TO RUN:
    1. Make sure these 3 files are in the same folder:
         app.py
         generate_comment_sheet.py
         pdf_to_comment_sheet.py
    2. Install requirements (only needed once):
         pip install flask pymupdf openpyxl
    3. Run:
         python app.py
    4. Open the link it prints (usually http://127.0.0.1:5000) in your browser.
    5. Drag in your PDF, click "Convert", and the Excel file downloads automatically.

No command-line use needed after step 3 — everything else is clicking in the browser.
"""
import os
import tempfile

from flask import Flask, request, send_file, render_template_string

from pdf_to_comment_sheet import extract_comments_from_pdf
from generate_comment_sheet import build_comment_sheet

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB upload limit

PAGE = """
<!doctype html>
<html>
<head>
<title>PDF Comment Extractor</title>
<style>
  body { font-family: Arial, sans-serif; background:#f4f6f8; display:flex; justify-content:center; padding-top:60px; }
  .card { background:white; border-radius:12px; padding:36px 44px; box-shadow:0 2px 10px rgba(0,0,0,0.08); width:480px; }
  h1 { font-size:20px; margin-bottom:6px; }
  p.sub { color:#666; font-size:14px; margin-bottom:24px; }
  #drop { border:2px dashed #aaa; border-radius:10px; padding:40px; text-align:center; color:#666; cursor:pointer; transition:0.2s; }
  #drop.hover { border-color:#3b82f6; background:#eef4ff; color:#3b82f6; }
  #filename { margin-top:14px; font-size:14px; color:#333; }
  button { margin-top:20px; width:100%; padding:12px; background:#3b82f6; color:white; border:none; border-radius:8px; font-size:15px; cursor:pointer; }
  button:disabled { background:#bbb; cursor:not-allowed; }
  #status { margin-top:14px; font-size:13px; color:#888; text-align:center; }
  input[type=file] { display:none; }
</style>
</head>
<body>
<div class="card">
  <h1>PDF &rarr; Comment Resolution Sheet</h1>
  <p class="sub">Upload a drawing PDF with comment annotations. Get back a formatted Excel file.</p>
  <form id="form" method="post" action="/convert" enctype="multipart/form-data">
    <div id="drop">Drag & drop your PDF here, or click to choose a file</div>
    <input type="file" name="pdf_file" id="fileInput" accept="application/pdf" required>
    <div id="filename"></div>
    <button type="submit" id="submitBtn" disabled>Convert to Excel</button>
  </form>
  <div id="status"></div>
</div>
<script>
const drop = document.getElementById('drop');
const fileInput = document.getElementById('fileInput');
const filenameDiv = document.getElementById('filename');
const submitBtn = document.getElementById('submitBtn');
const status = document.getElementById('status');
const form = document.getElementById('form');

drop.addEventListener('click', () => fileInput.click());
drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('hover'); });
drop.addEventListener('dragleave', () => drop.classList.remove('hover'));
drop.addEventListener('drop', e => {
  e.preventDefault();
  drop.classList.remove('hover');
  fileInput.files = e.dataTransfer.files;
  showFile();
});
fileInput.addEventListener('change', showFile);

function showFile() {
  if (fileInput.files.length > 0) {
    filenameDiv.textContent = "Selected: " + fileInput.files[0].name;
    submitBtn.disabled = false;
  }
}

form.addEventListener('submit', () => {
  submitBtn.disabled = true;
  submitBtn.textContent = "Converting...";
  status.textContent = "Extracting comments and building Excel file...";
});
</script>
</body>
</html>
"""


@app.route("/")
def index():
    return render_template_string(PAGE)


@app.route("/convert", methods=["POST"])
def convert():
    pdf_file = request.files.get("pdf_file")
    if not pdf_file or pdf_file.filename == "":
        return "No file uploaded", 400

    with tempfile.TemporaryDirectory() as tmp:
        pdf_path = os.path.join(tmp, pdf_file.filename)
        pdf_file.save(pdf_path)

        comments = extract_comments_from_pdf(pdf_path, rev_number=2)
        if not comments:
            return (
                "No comment annotations were found in this PDF. "
                "This tool only works with PDFs that have real comment "
                "callouts (Textbox annotations) added to them.",
                400,
            )

        out_name = os.path.splitext(pdf_file.filename)[0] + "_Comment_Resolution_Sheet.xlsx"
        out_path = os.path.join(tmp, out_name)

        build_comment_sheet(
            comments=comments,
            project_title="POLYCARBONATE, OFFSITE AND UTILITIES D3 COMPLEX",
            drawing_title="ARCHITECTURAL GUIDE DRAWING-ADMIN,\nRECREATION AND OHC",
            doc_no="D3-PC-TE-IBD-CS-DCO-901",
            rev="Rev. 02",
            date="Date - 29-05-2026",
            output_path=out_path,
        )

        return send_file(out_path, as_attachment=True, download_name=out_name)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
