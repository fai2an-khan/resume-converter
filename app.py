import os, json, uuid, traceback
from flask import Flask, request, jsonify, send_file, render_template
from werkzeug.utils import secure_filename
import pdfplumber
from groq import Groq
from docx_builder    import build_resume_docx
from amd_builder     import build_amd_docx
from leadsoc_builder import build_leadsoc_docx

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app = Flask(__name__,
            static_folder=os.path.join(BASE_DIR, 'static'),
            template_folder=os.path.join(BASE_DIR, 'templates'))
app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024

UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
OUTPUT_FOLDER = os.path.join(BASE_DIR, 'outputs')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

ALLOWED_EXTENSIONS = {'pdf'}
TEMPLATE_BUILDERS  = {
    'contractor': build_resume_docx,
    'amd':        build_amd_docx,
    'leadsoc':    build_leadsoc_docx,
}

# ---------------------------------------------------------------------------
# Groq model configuration
# ---------------------------------------------------------------------------
# `llama-3.3-70b-versatile` was deprecated/decommissioned by Groq on
# 08/16/2026 (along with llama-3.1-8b-instant). Groq's recommended
# replacement for it is `openai/gpt-oss-120b` (alt: `qwen/qwen3.6-27b`).
# The model id is now read from an env var so future Groq deprecations
# don't require another code change — just update GROQ_MODEL.
GROQ_MODEL = os.environ.get("GROQ_MODEL", "openai/gpt-oss-120b")

def allowed_file(f): return '.' in f and f.rsplit('.',1)[1].lower() in ALLOWED_EXTENSIONS

def get_groq_client():
    k = os.environ.get("GROQ_API_KEY","")
    if not k: raise ValueError("GROQ_API_KEY is not set.")
    return Groq(api_key=k)

def extract_text(path):
    text = ""
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t: text += t + "\n"
    return text.strip()

def parse_with_groq(raw_text):
    client = get_groq_client()
    prompt = f"""You are a resume parser. Extract all information from the resume text below and return it as a valid JSON object. Fill every field with data from the resume. If not found use "" or [].

RESUME TEXT:
{raw_text}

Return ONLY raw JSON — no markdown fences, no explanation. Start with {{ end with }}.

{{
  "full_name":"","email":"","phone":"","location":"","linkedin":"","github":"","portfolio":"",
  "total_experience":"","notice_period":"15 Days","profile_summary":"",
  "education":[{{"institution":"","degree":"","year":"","score":""}}],
  "skills":[{{"category":"","items":""}}],
  "experience":[{{"company":"","role":"","duration":"","location":"","bullets":[]}}],
  "projects":[{{"title":"","tech_stack":"","date":"","description":"","bullets":[]}}],
  "certifications":[{{"name":"","issuer":"","description":""}}],
  "co_curriculum":[],"extra_curriculum":[],"soft_skills":[],"languages":[],"training":[],
  "candidate_skills_for_table":[
    {{"skill_name":"","projects_used":"","years":"","description":""}},
    {{"skill_name":"","projects_used":"","years":"","description":""}},
    {{"skill_name":"","projects_used":"","years":"","description":""}}
  ]
}}

Rules: total_experience = "FRESHER" if no work exp, else "1 YEAR" etc. candidate_skills_for_table = 3 most important skills. years = "< 1 Yr" for freshers, "1.0 Yrs" for 1 year.
"""
    resp = client.chat.completions.create(
        model=GROQ_MODEL,
        messages=[{"role":"user","content":prompt}],
        temperature=0.1, max_tokens=4000)
    content = resp.choices[0].message.content.strip()
    if "```" in content:
        for part in content.split("```"):
            part = part.strip()
            if part.startswith("json"): part = part[4:].strip()
            if part.startswith("{"): content = part; break
    s, e = content.find('{'), content.rfind('}')
    if s != -1 and e != -1: content = content[s:e+1]
    return json.loads(content)


@app.route('/')
def index(): return render_template('index.html')

@app.route('/test')
def test_groq():
    try:
        c = get_groq_client()
        r = c.chat.completions.create(model=GROQ_MODEL,
            messages=[{"role":"user","content":"Say OK"}], max_tokens=5)
        return jsonify({"status":"ok","model":GROQ_MODEL,"response":r.choices[0].message.content})
    except Exception as e:
        return jsonify({"status":"error","model":GROQ_MODEL,"error":str(e)}), 500

@app.route('/convert', methods=['POST'])
def convert():
    k = os.environ.get("GROQ_API_KEY","")
    if not k or k == "your_groq_api_key_here":
        return jsonify({'error':'GROQ_API_KEY not set. Add it to .env file.'}), 500
    if 'resume' not in request.files:
        return jsonify({'error':'No file uploaded'}), 400
    file = request.files['resume']
    if not file or not file.filename:
        return jsonify({'error':'No file selected'}), 400
    if not allowed_file(file.filename):
        return jsonify({'error':'Only PDF files allowed'}), 400

    template_key = request.form.get('template','contractor')
    if template_key not in TEMPLATE_BUILDERS: template_key = 'contractor'

    uid = str(uuid.uuid4())[:8]
    saved = os.path.join(UPLOAD_FOLDER, f"{uid}_{secure_filename(file.filename)}")
    file.save(saved)
    try:
        raw = extract_text(saved)
        if not raw or len(raw.strip()) < 50:
            return jsonify({'error':'Could not extract text. Use a text-based PDF (not scanned).'}), 400
        data     = parse_with_groq(raw)
        out_name = f"{uid}_{template_key}.docx"
        out_path = os.path.join(OUTPUT_FOLDER, out_name)
        TEMPLATE_BUILDERS[template_key](data, out_path)
        return jsonify({'success':True,'download_id':uid,'filename':out_name,
                        'name':data.get('full_name','Candidate'),'template':template_key})
    except json.JSONDecodeError as e:
        return jsonify({'error':f'AI returned invalid data. Try again. Detail: {e}'}), 500
    except Exception as e:
        print(traceback.format_exc())
        return jsonify({'error':str(e)}), 500
    finally:
        if os.path.exists(saved): os.remove(saved)

@app.route('/download/<uid>')
def download(uid):
    for fname in os.listdir(OUTPUT_FOLDER):
        if fname.startswith(uid):
            path = os.path.join(OUTPUT_FOLDER, fname)
            return send_file(path, as_attachment=True,
                download_name=fname.replace(f"{uid}_",""),
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')
    return jsonify({'error':'File not found'}), 404

if __name__ == '__main__':
    port = int(os.environ.get("PORT", 5000))
    app.run(debug=False, port=port, host='0.0.0.0')
