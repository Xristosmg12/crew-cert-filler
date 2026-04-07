from flask import Flask, request, send_file, render_template_string, abort
import subprocess
import os
import glob
import uuid
import pandas as pd
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'outputs'
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

ALLOWED_EXTENSIONS = {'xlsx', 'csv'}

HTML_TEMPLATE = """
<!doctype html>
<html>
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width,initial-scale=1"/>
  <title>Crew Submission Filler</title>
  <style>
    body{
      font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
      margin:0;
      min-height:100vh;
      background: linear-gradient(135deg,#0f172a,#1e293b,#334155);
      display:flex;
      align-items:center;
      justify-content:center;
      color:#0f172a;
      padding:24px 0;
    }
    .card{
      width:min(980px,94vw);
      background:#ffffff;
      border-radius:16px;
      box-shadow:0 20px 50px rgba(0,0,0,.3);
      padding:28px;
    }
    h1{margin:0 0 8px 0;font-size:1.65rem;color:#0f172a}
    .sub{margin:0 0 22px 0;color:#475569}
    .group{margin:14px 0}
    label{display:block;font-weight:600;margin-bottom:8px;color:#1e293b}
    input[type=file]{
      width:100%;
      padding:10px;
      border:1px solid #cbd5e1;
      border-radius:10px;
      background:#f8fafc;
    }
    .hint{font-size:.88rem;color:#64748b;margin-top:6px}
    button,.download-btn{
      margin-top:18px;
      width:100%;
      border:none;
      padding:12px 16px;
      border-radius:10px;
      background:#2563eb;
      color:#fff;
      font-size:1rem;
      font-weight:700;
      cursor:pointer;
      text-decoration:none;
      display:inline-block;
      text-align:center;
      box-sizing:border-box;
    }
    button:hover,.download-btn:hover{background:#1d4ed8}
    .download-btn{background:#0f766e}
    .download-btn:hover{background:#115e59}
    .ok,.err{
      margin:10px 0 14px 0;
      padding:10px 12px;
      border-radius:8px;
      font-size:.95rem;
    }
    .ok{background:#dcfce7;color:#166534;border:1px solid #86efac}
    .err{background:#fee2e2;color:#991b1b;border:1px solid #fca5a5}
    .steps{
      background:#f8fafc;
      border:1px solid #e2e8f0;
      border-radius:10px;
      padding:12px 14px;
      margin-top:18px;
      color:#334155;
      font-size:.92rem;
    }
    .steps b{color:#0f172a}
    .preview-wrap{
      margin-top:18px;
      border:1px solid #e2e8f0;
      border-radius:10px;
      overflow:auto;
      max-height:360px;
    }
    table{
      width:100%;
      border-collapse:collapse;
      font-size:.9rem;
    }
    th,td{
      border-bottom:1px solid #e2e8f0;
      padding:8px 10px;
      text-align:left;
      white-space:nowrap;
    }
    th{
      background:#f1f5f9;
      position:sticky;
      top:0;
      z-index:1;
    }
    .preview-title{
      margin-top:18px;
      font-weight:700;
      color:#0f172a;
    }
  </style>
</head>
<body>
  <div class="card">
    <h1>Crew Submission Filler</h1>
    <p class="sub">Upload crew data + template, preview the rows, then download the filled template.</p>

    {% if error %}<div class="err">{{ error }}</div>{% endif %}
    {% if success %}<div class="ok">{{ success }}</div>{% endif %}

    <form method="post" enctype="multipart/form-data">
      <div class="group">
        <label>1) Crew Data File (.xlsx or .csv)</label>
        <input type="file" name="data_file" required>
        <div class="hint">Any column format is accepted. Missing fields stay blank in the template.</div>
      </div>
      <div class="group">
        <label>2) Submission Template (.xlsx)</label>
        <input type="file" name="template_file" required>
      </div>
      <button type="submit">Generate Preview</button>
    </form>

    {% if preview_headers and preview_rows %}
      <div class="preview-title">Preview (first {{ preview_rows|length }} rows)</div>
      <div class="preview-wrap">
        <table>
          <thead>
            <tr>
              {% for h in preview_headers %}
                <th>{{ h }}</th>
              {% endfor %}
            </tr>
          </thead>
          <tbody>
            {% for row in preview_rows %}
              <tr>
                {% for h in preview_headers %}
                  <td>{{ row.get(h, '') }}</td>
                {% endfor %}
              </tr>
            {% endfor %}
          </tbody>
        </table>
      </div>
      {% if download_token %}
        <a class="download-btn" href="/download/{{ download_token }}">Download Filled Template</a>
      {% endif %}
    {% endif %}

    <div class="steps">
      <b>What you get:</b> Filled_Submission_Template.xlsx only
    </div>
  </div>
</body>
</html>
"""

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def clear_old_outputs():
    for f in glob.glob(os.path.join(app.config['OUTPUT_FOLDER'], '*')):
        if os.path.isfile(f):
            os.remove(f)

def load_preview_rows(data_path, max_rows=10):
    if data_path.lower().endswith('.csv'):
        df = pd.read_csv(data_path)
    else:
        df = pd.read_excel(data_path)
    df = df.fillna('')
    headers = [str(c) for c in df.columns]
    rows = df.head(max_rows).to_dict(orient='records')
    rows = [{str(k): v for k, v in r.items()} for r in rows]
    return headers, rows

@app.route('/download/<token>', methods=['GET'])
def download(token):
    candidate = os.path.join(app.config['OUTPUT_FOLDER'], f'Filled_Submission_Template_{token}.xlsx')
    if not os.path.exists(candidate):
        abort(404)
    return send_file(
        candidate,
        as_attachment=True,
        download_name='Filled_Submission_Template.xlsx'
    )

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        try:
            if 'data_file' not in request.files or 'template_file' not in request.files:
                return render_template_string(HTML_TEMPLATE, error="Please upload both files.")

            data_file = request.files['data_file']
            template_file = request.files['template_file']

            if data_file.filename == '' or template_file.filename == '':
                return render_template_string(HTML_TEMPLATE, error="Please select both files before generating.")

            if not allowed_file(data_file.filename):
                return render_template_string(HTML_TEMPLATE, error="Data file must be .xlsx or .csv")
            if not template_file.filename.lower().endswith('.xlsx'):
                return render_template_string(HTML_TEMPLATE, error="Template file must be .xlsx")

            # Save uploads with original extension
            data_filename = secure_filename(data_file.filename)
            template_filename = secure_filename(template_file.filename)

            data_path = os.path.join(app.config['UPLOAD_FOLDER'], data_filename)
            template_path = os.path.join(app.config['UPLOAD_FOLDER'], template_filename)

            data_file.save(data_path)
            template_file.save(template_path)

            clear_old_outputs()

            # Only fill submission template (single output file)
            run2 = subprocess.run(
                ['py', 'fill_submission.py', data_path, template_path],
                capture_output=True, text=True
            )
            if run2.returncode != 0:
                return render_template_string(
                    HTML_TEMPLATE,
                    error=f"fill_submission.py failed: {run2.stderr or run2.stdout}"
                )

            # Save generated file in outputs with unique token
            filled_src = os.path.abspath('Filled_Submission_Template.xlsx')
            if not os.path.exists(filled_src):
                return render_template_string(
                    HTML_TEMPLATE,
                    error="Filled submission template was not generated. Please check your files and try again."
                )

            token = str(uuid.uuid4())
            filled_name = f"Filled_Submission_Template_{token}.xlsx"
            filled_dst = os.path.join(app.config['OUTPUT_FOLDER'], filled_name)
            with open(filled_src, 'rb') as r, open(filled_dst, 'wb') as w:
                w.write(r.read())

            preview_headers, preview_rows = load_preview_rows(data_path)

            return render_template_string(
                HTML_TEMPLATE,
                success="Preview generated. Review below, then click download.",
                preview_headers=preview_headers,
                preview_rows=preview_rows,
                download_token=token
            )

        except Exception as e:
            return render_template_string(HTML_TEMPLATE, error=f"Unexpected error: {str(e)}")

    return render_template_string(HTML_TEMPLATE, success="Ready. Upload files to generate preview.", preview_headers=None, preview_rows=None, download_token=None)

if __name__ == '__main__':
    app.run(debug=True, port=5000)
