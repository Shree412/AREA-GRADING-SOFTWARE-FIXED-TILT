from __future__ import annotations

from pathlib import Path
from uuid import uuid4
import threading
import traceback
from datetime import datetime

from flask import Flask, render_template, request, send_file, redirect, url_for, jsonify

from core.workbook_template_writer import generate_workbook, clamp_cut_fill_workbook, apply_flat_land_workbook, apply_manual_flat_land_workbook, get_graph_preview_data
from core.validation import validate_input_files


BASE = Path(__file__).resolve().parent
UPLOADS = BASE / "uploads"
OUTPUTS = BASE / "outputs"
REF = BASE / "reference" / "Area Grading Block 1 R0.xlsx"

UPLOADS.mkdir(exist_ok=True)
OUTPUTS.mkdir(exist_ok=True)

app = Flask(__name__)
app.config["SEND_FILE_MAX_AGE_DEFAULT"] = 0
app.config["MAX_CONTENT_LENGTH"] = 300 * 1024 * 1024

# In-memory job store.
# IMPORTANT: run gunicorn with 1 worker for this version:
# gunicorn --workers 1 --threads 2 --timeout 600 -b 0.0.0.0:5000 app:app
JOBS: dict[str, dict] = {}


def save_upload(name: str):
    f = request.files.get(name)
    if not f or not f.filename:
        return None
    p = UPLOADS / f"{uuid4().hex}{Path(f.filename).suffix.lower()}"
    f.save(p)
    return p


def fval(name: str, default):
    try:
        return float(request.form.get(name, default))
    except Exception:
        return float(default)


def _set_job(job_id: str, **kwargs):
    job = JOBS.setdefault(job_id, {})
    job.update(kwargs)
    job["updated_at"] = datetime.utcnow().isoformat()


def _flat_land_job(job_id: str, filename: str):
    try:
        def progress(percent: int, stage: str):
            _set_job(job_id, status="running", progress=max(0, min(99, int(percent))), message=stage)

        src = OUTPUTS / filename
        if not src.exists():
            raise ValueError("Output file not found for flat-land consideration.")

        newname = Path(filename).stem + "_flatland.xlsx"
        dst = OUTPUTS / newname

        _set_job(job_id, status="running", progress=1, message="Starting flat-land consideration...")
        _, total_cut, total_fill = apply_flat_land_workbook(src, dst, progress_callback=progress)

        _set_job(
            job_id,
            status="done",
            progress=100,
            message="Flat-land workbook generated successfully.",
            filename=newname,
            cut=f"{float(total_cut):.3f}",
            fill=f"{float(total_fill):.3f}",
        )
    except Exception as exc:
        _set_job(job_id, status="error", progress=100, message=str(exc), traceback=traceback.format_exc())




def _manual_flat_land_job(job_id: str, filename: str, ranges_text: str):
    try:
        def progress(percent: int, stage: str):
            _set_job(job_id, status="running", progress=max(0, min(99, int(percent))), message=stage)

        src = OUTPUTS / filename
        if not src.exists():
            raise ValueError("Output file not found for manual flat-land consideration.")

        newname = Path(filename).stem + "_flatland_excluding_red.xlsx"
        dst = OUTPUTS / newname

        _set_job(job_id, status="running", progress=1, message="Starting manual flat-land consideration...")
        _, total_cut, total_fill, changed = apply_manual_flat_land_workbook(
            src,
            dst,
            ranges_text=ranges_text,
            progress_callback=progress,
        )

        _set_job(
            job_id,
            status="done",
            progress=100,
            message=f"Flat-land workbook generated successfully. Updated {changed} pier rows.",
            filename=newname,
            cut=f"{float(total_cut):.3f}",
            fill=f"{float(total_fill):.3f}",
        )
    except Exception as exc:
        _set_job(job_id, status="error", progress=100, message=str(exc), traceback=traceback.format_exc())

def _generate_job(job_id: str, ngl_path: Path, pdf_path: Path | None, out_path: Path, inputs: dict):
    try:
        def progress(percent: int, stage: str):
            _set_job(
                job_id,
                status="running",
                progress=max(0, min(99, int(percent))),
                message=stage,
            )

        _set_job(
            job_id,
            status="running",
            progress=1,
            message="Starting generation...",
        )

        _, total_cut, total_fill = generate_workbook(
            ngl_path,
            pdf_path,
            out_path,
            REF,
            inputs,
            progress_callback=progress,
        )

        _set_job(
            job_id,
            status="done",
            progress=100,
            message="Excel generated successfully.",
            filename=out_path.name,
            cut=f"{float(total_cut):.3f}",
            fill=f"{float(total_fill):.3f}",
        )
    except Exception as exc:
        _set_job(
            job_id,
            status="error",
            progress=100,
            message=str(exc),
            traceback=traceback.format_exc(),
        )


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")




@app.route("/", methods=["POST"])
def start_generation():
    """Validate inputs first; if valid, immediately start Excel generation."""
    try:
        ngl = save_upload("ngl_file")
        pdf = save_upload("pdf_file")

        if not ngl:
            raise ValueError("Please upload NGL CSV/XLSX input file.")

        validation = validate_input_files(ngl, pdf)
        errors = validation.get("errors", [])

        if errors:
            low = " ".join(errors).lower()
            if "can't read pdf" in low or "cant read pdf" in low:
                status_message = "Can't read PDF"
            elif "missing pier" in low or "duplicate pier" in low:
                status_message = "Can't proceed. Pier number is missing."
            elif "ngl value is zero" in low or "ngl" in low:
                status_message = "Can't proceed. NGL value is wrong."
            else:
                status_message = "Can't proceed. Input file validation failed."

            return render_template(
                "index.html",
                validation=validation,
                validation_status=status_message,
                can_generate=False,
                validation_token=None,
                error=None,
            )

        inputs = {
            "min_leg_height": fval("min_leg_height", 1.5),
            "cantilever_length": fval("cantilever_length", 0.898),
            "slope_limit": fval("slope_limit", 3.0),
            "fill_limit": fval("fill_limit", -0.5),
            "leg_tolerance": fval("leg_tolerance", 0.15),
            "pitch_distance": fval("pitch_distance", 7.0),
        }

        job_id = uuid4().hex
        out = OUTPUTS / f"Area_Grading_Output_{job_id[:8]}.xlsx"

        _set_job(
            job_id,
            status="queued",
            progress=0,
            message="Input validation passed. Excel generation will continue in the background...",
            filename=None,
            cut="0.000",
            fill="0.000",
        )

        t = threading.Thread(
            target=_generate_job,
            args=(job_id, ngl, pdf, out, inputs),
            daemon=True,
        )
        t.start()

        return redirect(url_for("progress", job_id=job_id))

    except Exception as e:
        return render_template("index.html", error=str(e))


@app.route("/progress/<job_id>")
def progress(job_id):
    if job_id not in JOBS:
        return render_template("index.html", error="Job not found. Please generate again.")
    return render_template("progress.html", job_id=job_id)


@app.route("/api/status/<job_id>")
def job_status(job_id):
    job = JOBS.get(job_id)
    if not job:
        return jsonify({"status": "error", "message": "Job not found."}), 404
    return jsonify(job)


@app.route("/done/<filename>")
def done(filename):
    graph_data = []
    try:
        graph_data = get_graph_preview_data(OUTPUTS / filename, max_groups=3)
    except Exception:
        graph_data = []

    return render_template(
        "done.html",
        filename=filename,
        cut=request.args.get("cut", "0.000"),
        fill=request.args.get("fill", "0.000"),
        graph_data=graph_data,
    )


@app.route("/clamp/<filename>", methods=["POST"])
def clamp(filename):
    src = OUTPUTS / filename
    if not src.exists():
        return render_template("index.html", error="Output file not found for clamping.")

    newname = Path(filename).stem + "_clamped.xlsx"
    dst = OUTPUTS / newname

    _, total_cut, total_fill = clamp_cut_fill_workbook(src, dst)
    return redirect(url_for("done", filename=newname, cut=f"{total_cut:.3f}", fill=f"{total_fill:.3f}"))




@app.route("/flat-land/<filename>", methods=["POST"])
def flat_land(filename):
    src = OUTPUTS / filename
    if not src.exists():
        return render_template("index.html", error="Output file not found for flat-land consideration.")

    job_id = uuid4().hex
    _set_job(
        job_id,
        status="queued",
        progress=0,
        message="Flat-land job created. Processing will continue in the background...",
        filename=None,
        cut="0.000",
        fill="0.000",
    )

    t = threading.Thread(target=_flat_land_job, args=(job_id, filename), daemon=True)
    t.start()

    return redirect(url_for("progress", job_id=job_id))




@app.route("/manual-flat-land/<filename>", methods=["POST"])
def manual_flat_land(filename):
    src = OUTPUTS / filename
    if not src.exists():
        return render_template("index.html", error="Output file not found for manual flat-land consideration.")

    ranges_text = request.form.get("manual_ranges", "").strip()
    if not ranges_text:
        return render_template("done.html", filename=filename, cut="0.000", fill="0.000", graph_data=[], error="Please enter manual flat-land pier ranges.")

    job_id = uuid4().hex
    _set_job(
        job_id,
        status="queued",
        progress=0,
        message="Manual flat-land job created. Processing will continue in the background...",
        filename=None,
        cut="0.000",
        fill="0.000",
    )

    t = threading.Thread(target=_manual_flat_land_job, args=(job_id, filename, ranges_text), daemon=True)
    t.start()

    return redirect(url_for("progress", job_id=job_id))


@app.route("/download/<filename>")
def download(filename):
    return send_file(OUTPUTS / filename, as_attachment=True, download_name=filename)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)
