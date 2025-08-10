# app.py
# Flask app for CSV + DOCX template rendering with selectable headers/rows
# Works with doc_generation.py (template-agnostic core)

import os
import csv
import json
import uuid
import tempfile
from typing import Optional, List

from flask import (
    Flask, request, jsonify, render_template, send_file, url_for, abort
)

from doc_generation import (
    read_csv,
    render_docs,
    _have_soffice,        
)

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

app = Flask(
    __name__,
    static_folder="static",
    template_folder="templates"
)

# ------------------------ Helpers ------------------------

def _save_tempfile(file_storage, suffix: str) -> str:
    """Save an uploaded file to a NamedTemporaryFile and return its path."""
    if not file_storage:
        raise ValueError("file missing")
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    file_storage.save(tmp.name)
    return tmp.name

def _filter_csv_to_tempfile(
    original_csv_path: str,
    selected_headers: Optional[List[str]] = None,
    selected_row_indices: Optional[List[int]] = None,
) -> str:
    """Filter CSV by chosen headers / rows and return a new temp file path."""
    with open(original_csv_path, newline="", encoding="utf-8-sig") as f:
        rdr = csv.DictReader(f)
        headers = rdr.fieldnames or []
        rows = list(rdr)

    keep_headers = selected_headers if selected_headers else headers

    if selected_row_indices is None:
        filtered_rows = rows
    else:
        idx_set = {int(i) for i in selected_row_indices}
        filtered_rows = [r for i, r in enumerate(rows) if i in idx_set]

    out_path = tempfile.NamedTemporaryFile(delete=False, suffix=".csv").name
    with open(out_path, "w", newline="", encoding="utf-8") as out:
        w = csv.DictWriter(out, fieldnames=keep_headers)
        w.writeheader()
        for r in filtered_rows:
            w.writerow({k: r.get(k, "") for k in keep_headers})
    return out_path


def _probe_docx2pdf() -> bool:
    try:
        import importlib
        importlib.import_module("docx2pdf")
        return True
    except Exception:
        return False

# ------------------------ Routes ------------------------

@app.route("/", methods=["GET"])
def index():
    """Serves templates/index.html"""
    return render_template("index.html")


@app.route("/api/preview", methods=["POST"])
def api_preview():
    """
    Accepts multipart with:
      - csv_file (required)
    Returns { ok, headers, rows, row_count }.
    """
    try:
        csv_file = request.files.get("csv_file")
        if not csv_file:
            return jsonify(ok=False, error="csv_file is required"), 200

        csv_path = _save_tempfile(csv_file, ".csv")
        try:
            headers, rows = read_csv(csv_path)
            return jsonify(ok=True, headers=headers, rows=rows, row_count=len(rows)), 200
        finally:
            try:
                os.unlink(csv_path)
            except Exception:
                pass
    except Exception as e:
        # Never 500 to the browser; return JSON
        return jsonify(ok=False, error=str(e)), 200


@app.route("/api/generate", methods=["POST"])
def api_generate():
    """
    Accepts multipart:
      - csv_file (required)
      - docx_template (required)
      - selected_headers (JSON array string, optional)
      - selected_row_indices (JSON array string, optional; 0-based from preview)
      - make_pdfs ("true"/"false", optional)
    Returns { success, download_url? , error? }.
    """
    try:
        csv_file = request.files.get("csv_file")
        docx_file = request.files.get("docx_template")
        if not csv_file or not docx_file:
            return jsonify(success=False, error="csv_file and docx_template are required"), 200

        selected_headers_raw = request.form.get("selected_headers")
        selected_rows_raw = request.form.get("selected_row_indices")
        make_pdfs_raw = request.form.get("make_pdfs", "false")

        try:
            selected_headers = json.loads(selected_headers_raw) if selected_headers_raw else None
        except Exception:
            selected_headers = None
        try:
            selected_row_indices = json.loads(selected_rows_raw) if selected_rows_raw else None
        except Exception:
            selected_row_indices = None
        make_pdfs = str(make_pdfs_raw).strip().lower() in ("1", "true", "yes")

        # Save uploads
        csv_path = _save_tempfile(csv_file, ".csv")
        docx_path = _save_tempfile(docx_file, ".docx")

        # Filter CSV if needed
        filtered_csv_path = csv_path
        if (selected_headers and len(selected_headers) > 0) or (selected_row_indices and len(selected_row_indices) > 0):
            filtered_csv_path = _filter_csv_to_tempfile(csv_path, selected_headers, selected_row_indices)

        # Output ZIP
        token = str(uuid.uuid4())
        zip_filename = f"docs_{token}.zip"
        zip_path = os.path.join(OUTPUT_DIR, zip_filename)

        try:
            # If you want to force-disable PDFs for debugging, flip make_pdfs=False here.
            render_docs(
                filtered_csv_path,
                docx_path,
                zip_path,
                make_pdfs=make_pdfs,
                pdf_converter=None,
            )
            return jsonify(success=True, download_url=url_for("download_zip", token=token, _external=False)), 200
        except Exception as e:
            # Return JSON so front-end can show a proper message
            return jsonify(success=False, error=str(e)), 200
        finally:
            # cleanup temps
            for p in [csv_path, docx_path]:
                try:
                    if p and os.path.exists(p):
                        os.unlink(p)
                except Exception:
                    pass
            if filtered_csv_path and filtered_csv_path != csv_path:
                try:
                    os.unlink(filtered_csv_path)
                except Exception:
                    pass

    except Exception as e:
        return jsonify(success=False, error=str(e)), 200


@app.route("/download/<token>", methods=["GET"])
def download_zip(token):
    """Serves the generated ZIP by token."""
    zip_filename = f"docs_{token}.zip"
    zip_path = os.path.join(OUTPUT_DIR, zip_filename)
    if not os.path.exists(zip_path):
        abort(404)
    return send_file(zip_path, as_attachment=True, download_name=zip_filename)


@app.route("/api/diagnostics", methods=["GET"])
def api_diagnostics():
    """
    Quick probe for PDF capabilities on the host.
    Returns:
      - word_automation_via_docx2pdf (bool)
      - soffice_found (bool)
      - soffice_path (str)
      - SOFFICE_PATH (env var we will try first if set)
    """
    from doc_generation import _have_soffice  # internal helper

    env_path = os.getenv("SOFFICE_PATH") or ""
    found_path = _have_soffice(env_path)
    return jsonify(
        ok=True,
        word_automation_via_docx2pdf=_probe_docx2pdf(),
        soffice_found=bool(found_path),
        soffice_path=found_path or "",
        SOFFICE_PATH_env=env_path,
    ), 200


# ------------------------ Main ------------------------

if __name__ == "__main__":
    # Dev server
    app.run(host="127.0.0.1", port=5000, debug=True)
