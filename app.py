"""
VietVuong MVP — Flask web interface
Upload Final BULK PDF → Generate SBD + BOM Excel files
"""
import json
import os
import threading
import uuid
from pathlib import Path

from flask import (Flask, flash, jsonify, redirect, render_template,
                   request, send_file, session, url_for)

app = Flask(__name__)
app.secret_key = os.urandom(24)

UPLOAD_DIR = Path(__file__).parent / "uploads"
OUTPUT_DIR = Path(__file__).parent / "output"
CONFIG_FILE = Path(__file__).parent / ".config.json"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

# In-memory job state: job_id → {status, message, files}
jobs: dict = {}


# ── Config helpers ────────────────────────────────────────────────────────────

def load_config() -> dict:
    if CONFIG_FILE.exists():
        return json.loads(CONFIG_FILE.read_text())
    return {}


def save_config(data: dict):
    CONFIG_FILE.write_text(json.dumps(data, indent=2))


def get_api_key():
    cfg = load_config()
    return cfg.get("anthropic_api_key") or os.environ.get("ANTHROPIC_API_KEY")


# ── Background processing ─────────────────────────────────────────────────────

def run_pipeline(job_id: str, pdf_path: str, api_key: str):
    jobs[job_id]["status"] = "running"
    jobs[job_id]["message"] = "Parsing PDF with Claude API…"

    try:
        os.environ["ANTHROPIC_API_KEY"] = api_key

        from parse_bom import extract_bom
        bom_data = extract_bom(pdf_path)

        n_mats = len(bom_data["materials"])
        n_cws  = len(bom_data["colorways"])
        jobs[job_id]["message"] = f"Extracted {n_mats} materials, {n_cws} colorways. Generating Excel files…"

        job_dir = OUTPUT_DIR / job_id
        job_dir.mkdir(exist_ok=True)

        json_out = job_dir / "bom_extracted.json"
        json_out.write_text(json.dumps(bom_data, indent=2, ensure_ascii=False))

        from generate_sbd import write_sbd
        sbd_out = str(job_dir / "SBD_11001_MVP.xlsx")
        write_sbd(sbd_out)

        from generate_bom import write_bom
        bom_out = str(job_dir / "BOM_11001_MVP.xlsx")
        write_bom(bom_data, bom_out)

        jobs[job_id]["status"] = "done"
        jobs[job_id]["message"] = f"Done! Extracted {n_mats} materials across {n_cws} colorways."
        jobs[job_id]["files"] = [
            {"name": "bom_extracted.json",  "label": "BOM JSON (raw extraction)"},
            {"name": "SBD_11001_MVP.xlsx",   "label": "SBD Excel"},
            {"name": "BOM_11001_MVP.xlsx",   "label": "BOM Excel (CÂN ĐỐI ĐẶT HÀNG)"},
        ]
        jobs[job_id]["job_id"] = job_id

    except Exception as exc:
        jobs[job_id]["status"] = "error"
        jobs[job_id]["message"] = str(exc)


# ── Routes ────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    api_key = get_api_key()
    return render_template("index.html",
                           has_api_key=bool(api_key),
                           api_key_masked=_mask(api_key))


@app.route("/settings", methods=["GET", "POST"])
def settings():
    cfg = load_config()
    saved = False

    if request.method == "POST":
        key = request.form.get("api_key", "").strip()
        if key:
            cfg["anthropic_api_key"] = key
            save_config(cfg)
            flash("API key saved.", "success")
        else:
            cfg.pop("anthropic_api_key", None)
            save_config(cfg)
            flash("API key cleared.", "info")
        saved = True
        return redirect(url_for("settings"))

    stored_key = cfg.get("anthropic_api_key") or ""
    env_key    = os.environ.get("ANTHROPIC_API_KEY", "")
    return render_template("settings.html",
                           stored_key_masked=_mask(stored_key),
                           env_key_masked=_mask(env_key),
                           has_stored_key=bool(stored_key),
                           has_env_key=bool(env_key))


@app.route("/upload", methods=["POST"])
def upload():
    api_key = get_api_key()
    if not api_key:
        flash("Set your Anthropic API key in Settings first.", "warning")
        return redirect(url_for("settings"))

    f = request.files.get("pdf")
    if not f or not f.filename.lower().endswith(".pdf"):
        flash("Please upload a PDF file.", "danger")
        return redirect(url_for("index"))

    job_id   = uuid.uuid4().hex
    pdf_path = str(UPLOAD_DIR / f"{job_id}.pdf")
    f.save(pdf_path)

    jobs[job_id] = {"status": "queued", "message": "Queued…", "files": []}
    t = threading.Thread(target=run_pipeline, args=(job_id, pdf_path, api_key), daemon=True)
    t.start()

    return redirect(url_for("job_status", job_id=job_id))


@app.route("/job/<job_id>")
def job_status(job_id):
    job = jobs.get(job_id)
    if not job:
        flash("Job not found.", "danger")
        return redirect(url_for("index"))
    return render_template("job.html", job=job, job_id=job_id)


@app.route("/api/job/<job_id>")
def job_api(job_id):
    job = jobs.get(job_id, {"status": "not_found", "message": "Job not found."})
    return jsonify(job)


@app.route("/download/<job_id>/<filename>")
def download(job_id, filename):
    # Sanitize: only allow safe filenames from our known set
    allowed = {"bom_extracted.json", "SBD_11001_MVP.xlsx", "BOM_11001_MVP.xlsx"}
    if filename not in allowed:
        return "Not found", 404
    file_path = OUTPUT_DIR / job_id / filename
    if not file_path.exists():
        return "Not found", 404
    return send_file(str(file_path), as_attachment=True, download_name=filename)


# ── Helpers ───────────────────────────────────────────────────────────────────

def _mask(key: str) -> str:
    if not key:
        return ""
    if len(key) <= 8:
        return "••••••••"
    return key[:7] + "••••••••" + key[-4:]


if __name__ == "__main__":
    app.run(debug=True, port=5050)
