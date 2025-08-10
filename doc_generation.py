# doc_generation.py
# Template-agnostic CSV -> DOCX (+ optional PDF) generator
# - Use {{Header}} (Jinja) inside .docx templates
# - Filenames come from FIRST CSV column (fallback: doc_i)
# - List-building helpers (_list, numbered cols, _json, grouped-by-ID)
# - PDF: LibreOffice headless only, with timeout; failures never crash request
# - UI helpers for previewing headers/rows

import os
import re
import csv
import json
import shutil
import tempfile
import subprocess
from datetime import datetime
from zipfile import ZipFile, ZIP_DEFLATED

from jinja2 import Environment
from docxtpl import DocxTemplate

# --------------------------- Jinja filters ---------------------------

_TRUE = {"1", "true", "t", "yes", "y", "sim", "s"}

def f_yes(v):
    return str(v).strip().lower() in _TRUE

def f_num(v, default=0.0):
    if v is None:
        return default
    s = str(v).strip().replace('.', '').replace(',', '.')
    try:
        return float(s)
    except:
        return default

def f_brl(v):
    try:
        x = float(v)
    except:
        x = f_num(v)
    s = f"{x:,.2f}"
    return ("R$ " + s).replace(",", "X").replace(".", ",").replace("X", ".")

def f_cap(v, limit=0):
    try:
        return min(float(v), float(limit))
    except:
        return min(f_num(v), float(limit))

def f_date_br(s):
    if not s:
        return ""
    s = str(s).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%d/%m/%Y")
        except:
            pass
    return s

def f_split(s, sep=";"):
    return [x.strip() for x in (str(s or "").split(sep)) if x.strip()]

def f_json_load(s):
    if not s:
        return None
    fixed = re.sub(r"'", '"', str(s).strip())
    try:
        return json.loads(fixed)
    except:
        return None

def build_env():
    env = Environment(autoescape=False, trim_blocks=True, lstrip_blocks=True)
    env.filters.update({
        "yes": f_yes,
        "num": f_num,
        "brl": f_brl,
        "cap": f_cap,
        "date_br": f_date_br,
        "split": f_split,
        "json_load": f_json_load,
    })
    return env

# --------------------------- CSV I/O ---------------------------

def read_csv(csv_path):
    rows = []
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        rdr = csv.DictReader(f)
        headers = [h for h in (rdr.fieldnames or [])]
        for r in rdr:
            rows.append({k: (v or "") for k, v in r.items()})
    return headers, rows

# --------------------------- Lists (4 patterns) ---------------------------

def _list_from_single_cell(cell):
    out = []
    for raw in str(cell or "").split(";"):
        part = raw.strip()
        if not part:
            continue
        if "|" in part:
            label, url = part.split("|", 1)
            out.append({"label": label.strip(), "url": url.strip()})
        else:
            out.append({"label": part, "url": ""})
    return out

def _list_from_numbered_cols(row, prefix):
    items, numbered = [], []
    for k in row.keys():
        m = re.match(rf"^{re.escape(prefix)}(\d+)$", k.strip())
        if m:
            numbered.append((int(m.group(1)), k))
    for _, col in sorted(numbered):
        val = (row.get(col) or "").strip()
        if not val:
            continue
        if "|" in val:
            label, url = val.split("|", 1)
            items.append({"label": label.strip(), "url": url.strip()})
        else:
            items.append({"label": val, "url": ""})
    return items

def _list_from_json(cell):
    arr = f_json_load(cell)
    if not isinstance(arr, list):
        return []
    out = []
    for it in arr:
        if isinstance(it, dict):
            out.append({
                "label": str(it.get("label", "")).strip(),
                "url": str(it.get("url", "")).strip()
            })
        else:
            out.append({"label": str(it).strip(), "url": ""})
    return out

def _list_grouped_rows(all_rows, row, group_col="ID", label_col="evid_label", url_col="evid_url"):
    items, gid = [], str(row.get(group_col, "")).strip()
    if not gid:
        return items
    for r in all_rows:
        if str(r.get(group_col, "")).strip() == gid:
            lab = (r.get(label_col) or "").strip()
            url = (r.get(url_col) or "").strip()
            if lab or url:
                items.append({"label": lab, "url": url})
    return items

# --------------------------- Context ---------------------------

def build_context(row, all_rows=None):
    ctx = {k: (v.strip() if isinstance(v, str) else v) for k, v in row.items()}

    # A) "<name>_list" -> "<name>__items"
    for k in row:
        if k.endswith("_list"):
            ctx[f"{k[:-5]}__items"] = _list_from_single_cell(row.get(k))

    # B) numbered "x1,x2,..."
    prefixes = set()
    for k in row:
        m = re.match(r"^([A-Za-z0-9_]+)(\d+)$", k)
        if m:
            prefixes.add(m.group(1))
    for p in prefixes:
        items = _list_from_numbered_cols(row, p)
        if items:
            ctx[f"{p}__items"] = items

    # C) "<name>_json"
    for k in row:
        if k.endswith("_json"):
            ctx[f"{k[:-5]}__items"] = _list_from_json(row.get(k))

    # D) grouped by ID
    if all_rows and "ID" in row:
        for lab_col, url_col in [("evid_label", "evid_url"), ("item_label", "item_url")]:
            if lab_col in row or url_col in row:
                name = lab_col.split("_")[0]
                ctx[f"{name}__items"] = _list_grouped_rows(all_rows, row, "ID", lab_col, url_col)
    return ctx

# --------------------------- UI helpers ---------------------------

def get_headers_and_rows(csv_path, preview=20):
    headers, rows = read_csv(csv_path)
    return {"headers": headers, "row_count": len(rows), "rows_preview": rows[:preview]}

def print_headers_and_rows(csv_path, preview=10):
    info = get_headers_and_rows(csv_path, preview)
    print("HEADERS:")
    for h in info["headers"]:
        print(f"  - {h}")
    print(f"\nTOTAL ROWS: {info['row_count']}")
    for i, r in enumerate(info["rows_preview"], 1):
        print(f"  Row {i}:")
        for k in info["headers"]:
            print(f"    {k}: {r.get(k,'')}")

# --------------------------- PDF conversion (LibreOffice-only, timeout) ---------------------------

def _have_soffice(override_path=None):
    if override_path and os.path.exists(override_path):
        return override_path
    return shutil.which("soffice")

def _libreoffice_pdf(docx_path, out_pdf_path, soffice_path=None, timeout_sec=60):
    """
    Convert via LibreOffice headless with a hard timeout.
    """
    soffice = _have_soffice(soffice_path)
    if not soffice:
        raise RuntimeError("LibreOffice 'soffice' not found on PATH.")
    tmpd = tempfile.mkdtemp(prefix="pdf_")
    try:
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmpd, docx_path],
            check=True,
            timeout=timeout_sec
        )
        base = os.path.splitext(os.path.basename(docx_path))[0] + ".pdf"
        shutil.move(os.path.join(tmpd, base), out_pdf_path)
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)

def convert_docx_to_pdf_auto(docx_path, out_pdf_path):
    """
    On the server we always use LibreOffice. Timeout from env PDF_TIMEOUT (default 60s).
    """
    tmo = int(os.getenv("PDF_TIMEOUT", "60"))
    soffice_path = os.getenv("SOFFICE_PATH") or None
    _libreoffice_pdf(docx_path, out_pdf_path, soffice_path=soffice_path, timeout_sec=tmo)

# --------------------------- Render core ---------------------------

def _safe_name(s, default):
    s = (s or "").strip()
    s = "".join(c for c in s if c.isalnum() or c in " _-").strip()
    return s or default

def render_docs(csv_path, template_path, out_zip_path, make_pdfs=False, pdf_converter=None):
    """
    Render one DOCX per CSV row and zip them.
    - Filenames come from FIRST CSV column; fallback doc_i
    - If make_pdfs=True, build PDFs via LibreOffice. Failures are logged; DOCX still returned.
    """
    headers, all_rows = read_csv(csv_path)
    env = build_env()

    tmpdir = tempfile.mkdtemp(prefix="gen_")
    produced = []

    first_header = headers[0] if headers else None

    for i, row in enumerate(all_rows, start=1):
        ctx = build_context(row, all_rows=all_rows)

        # filename from first column
        base_raw = str(ctx.get(first_header, "")) if first_header else ""
        base = _safe_name(base_raw, f"doc_{i}")

        # render DOCX
        doc = DocxTemplate(template_path)
        doc.render(ctx, jinja_env=env)
        out_docx = os.path.join(tmpdir, f"{base}.docx")
        doc.save(out_docx)
        produced.append(out_docx)

        # optional PDF (never crash)
        if make_pdfs:
            out_pdf = os.path.join(tmpdir, f"{base}.pdf")
            try:
                if pdf_converter:
                    pdf_converter(out_docx, out_pdf)
                else:
                    convert_docx_to_pdf_auto(out_docx, out_pdf)
                produced.append(out_pdf)
            except Exception as e:
                print(f"[WARN] PDF conversion failed for {out_docx}: {e}")

    with ZipFile(out_zip_path, "w", ZIP_DEFLATED) as z:
        for p in produced:
            z.write(p, os.path.basename(p))

    return out_zip_path
