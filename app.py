"""
Resume Builder — generalized, stateless web service.

Users upload:
  1. A .docx template containing Jinja2 placeholders ({{ KEY }} and
     {% for b in BULLETS %}{{ b }}{% endfor %}).
  2. A JSON payload providing values for those placeholders.

Output: rendered .docx streamed back as a download. Nothing is written to disk.
"""

import os
import io
import json
import logging
import datetime
from pathlib import Path

from flask import Flask, render_template, request, send_file, jsonify

from resume_builder import (
    generate_resume_bytes,
    extract_template_keys,
    TemplateError,
)

# ---------------------------------------------------------------------------
# App config
# ---------------------------------------------------------------------------
app = Flask(__name__)

# Limit upload size to 5 MB (template) — JSON is also bounded by this since the
# whole multipart request must fit. Adjust via env var if needed.
app.config["MAX_CONTENT_LENGTH"] = int(os.environ.get("MAX_UPLOAD_MB", "5")) * 1024 * 1024

# Secret key from env in production; fall back to a dev value locally.
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "dev-only-change-me")

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger(__name__)

ALLOWED_EXTENSIONS = {".docx"}


def _is_allowed_file(filename: str) -> bool:
    return Path(filename).suffix.lower() in ALLOWED_EXTENSIONS


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------
@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/inspect", methods=["POST"])
def inspect():
    """
    Inspect an uploaded .docx template and return the list of Jinja2 keys it
    references. Helps users know exactly which fields their JSON must contain.
    """
    template_file = request.files.get("template")
    if not template_file or template_file.filename == "":
        return jsonify({"error": "No template file uploaded."}), 400

    if not _is_allowed_file(template_file.filename):
        return jsonify({"error": "Template must be a .docx file."}), 400

    try:
        template_bytes = template_file.read()
        keys = extract_template_keys(template_bytes)
        return jsonify({"keys": sorted(keys)})
    except TemplateError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:
        log.exception("inspect failed")
        return jsonify({"error": f"Could not inspect template: {e}"}), 500


@app.route("/generate", methods=["POST"])
def generate():
    """
    Generate a resume from an uploaded template + JSON payload. Returns the
    rendered .docx as an attachment. Nothing is persisted to disk.
    """
    # --- Validate template upload ---
    template_file = request.files.get("template")
    if not template_file or template_file.filename == "":
        return "No template file uploaded.", 400
    if not _is_allowed_file(template_file.filename):
        return "Template must be a .docx file.", 400

    # --- Validate JSON payload ---
    json_content = request.form.get("json_data", "").strip()
    if not json_content:
        return "No JSON data provided.", 400
    try:
        data = json.loads(json_content)
    except json.JSONDecodeError as e:
        return f"Invalid JSON: {e}", 400
    if not isinstance(data, dict):
        return "JSON payload must be an object (a dictionary at the top level).", 400

    # --- Render ---
    try:
        template_bytes = template_file.read()
        rendered = generate_resume_bytes(data, template_bytes)
    except TemplateError as e:
        return f"Template error: {e}", 400
    except Exception as e:
        log.exception("generate failed")
        return f"Error generating resume: {e}", 500

    # --- Return as download ---
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    download_name = f"Resume_{timestamp}.docx"

    return send_file(
        io.BytesIO(rendered),
        as_attachment=True,
        download_name=download_name,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/health", methods=["GET"])
def health():
    """Lightweight health check for Render."""
    return {"status": "ok"}, 200


@app.errorhandler(413)
def too_large(_e):
    mb = app.config["MAX_CONTENT_LENGTH"] // (1024 * 1024)
    return f"Upload too large. Max size is {mb} MB.", 413


# ---------------------------------------------------------------------------
# Local dev entrypoint. On Render, gunicorn runs `app:app` directly.
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    debug = os.environ.get("FLASK_DEBUG", "0") == "1"
    app.run(host="0.0.0.0", port=port, debug=debug)
