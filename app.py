import os
import sqlite3
import threading
import time
import uuid
from datetime import datetime, timezone

from flask import Flask, abort, jsonify, redirect, render_template, request, send_file, url_for
from werkzeug.utils import secure_filename

from services.ppt_generator import GenerationError, generate_pptx

APP_TITLE = "SlideGen"
DB_PATH = "app.db"
GENERATED_DIR = "generated"
MAX_INPUT_CHARS = 12000
ALLOWED_EXTENSIONS = {".txt", ".md"}
FILE_TTL_SECONDS = 60 * 60
PER_IP_DAILY_LIMIT = 3
GLOBAL_DAILY_LIMIT = 20

app = Flask(__name__, static_folder="static", template_folder="templates")
app.config["MAX_CONTENT_LENGTH"] = 1 * 1024 * 1024


def _utc_today():
    return datetime.now(timezone.utc).strftime("%Y-%m-%d")


def _get_client_ip():
    forwarded = request.headers.get("X-Forwarded-For", "")
    if forwarded:
        return forwarded.split(",")[0].strip()
    return request.remote_addr or "unknown"


def _get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def _init_db():
    os.makedirs(GENERATED_DIR, exist_ok=True)
    with _get_db() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS jobs (
                id TEXT PRIMARY KEY,
                status TEXT,
                progress INTEGER,
                message TEXT,
                created_at TEXT,
                updated_at TEXT,
                slide_count INTEGER,
                duration_ms INTEGER,
                file_path TEXT,
                error TEXT,
                ip TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS usage (
                ip TEXT,
                date TEXT,
                count INTEGER,
                PRIMARY KEY (ip, date)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS global_usage (
                date TEXT PRIMARY KEY,
                count INTEGER
            )
            """
        )


_init_db()


def _cleanup_generated_files():
    now = time.time()
    if not os.path.isdir(GENERATED_DIR):
        return
    for filename in os.listdir(GENERATED_DIR):
        path = os.path.join(GENERATED_DIR, filename)
        if not os.path.isfile(path):
            continue
        if now - os.path.getmtime(path) > FILE_TTL_SECONDS:
            try:
                os.remove(path)
            except OSError:
                pass


def _enforce_limits(ip_address):
    today = _utc_today()
    with _get_db() as conn:
        ip_row = conn.execute(
            "SELECT count FROM usage WHERE ip = ? AND date = ?",
            (ip_address, today),
        ).fetchone()
        if ip_row and ip_row["count"] >= PER_IP_DAILY_LIMIT:
            return False, "Daily limit reached for this IP (3 per day)."

        global_row = conn.execute(
            "SELECT count FROM global_usage WHERE date = ?",
            (today,),
        ).fetchone()
        if global_row and global_row["count"] >= GLOBAL_DAILY_LIMIT:
            return False, "Global daily limit reached (20 per day)."

        if ip_row:
            conn.execute(
                "UPDATE usage SET count = count + 1 WHERE ip = ? AND date = ?",
                (ip_address, today),
            )
        else:
            conn.execute(
                "INSERT INTO usage (ip, date, count) VALUES (?, ?, 1)",
                (ip_address, today),
            )

        if global_row:
            conn.execute(
                "UPDATE global_usage SET count = count + 1 WHERE date = ?",
                (today,),
            )
        else:
            conn.execute(
                "INSERT INTO global_usage (date, count) VALUES (?, 1)",
                (today,),
            )
    return True, None


def _create_job(job_id, ip_address):
    now = datetime.now(timezone.utc).isoformat()
    with _get_db() as conn:
        conn.execute(
            """
            INSERT INTO jobs (id, status, progress, message, created_at, updated_at, ip)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (job_id, "queued", 0, "Queued", now, now, ip_address),
        )


def _update_job(job_id, **fields):
    if not fields:
        return
    fields["updated_at"] = datetime.now(timezone.utc).isoformat()
    assignments = ", ".join(f"{key} = ?" for key in fields)
    values = list(fields.values()) + [job_id]
    with _get_db() as conn:
        conn.execute(f"UPDATE jobs SET {assignments} WHERE id = ?", values)


def _get_job(job_id):
    with _get_db() as conn:
        return conn.execute("SELECT * FROM jobs WHERE id = ?", (job_id,)).fetchone()


def _read_text_from_request():
    raw_text = request.form.get("text", "").strip()
    file = request.files.get("file")

    if file and file.filename:
        filename = secure_filename(file.filename)
        _, ext = os.path.splitext(filename.lower())
        if ext not in ALLOWED_EXTENSIONS:
            raise ValueError("Only .txt or .md files are allowed.")
        raw_text = file.stream.read().decode("utf-8", errors="ignore").strip()

    if not raw_text:
        raise ValueError("Please provide text or upload a .txt/.md file.")

    if len(raw_text) > MAX_INPUT_CHARS:
        raw_text = raw_text[:MAX_INPUT_CHARS]

    return raw_text


def _run_job(job_id, text):
    start = time.time()
    try:
        _update_job(job_id, status="running", progress=0, message="Starting generation")

        def progress_cb(current, total, message):
            progress = int((current / total) * 100)
            _update_job(job_id, status="running", progress=progress, message=message)

        output_path = os.path.join(GENERATED_DIR, f"{job_id}.pptx")
        slide_count = generate_pptx(text, output_path, progress_cb=progress_cb)
        duration_ms = int((time.time() - start) * 1000)
        _update_job(
            job_id,
            status="done",
            progress=100,
            message="Completed",
            file_path=output_path,
            slide_count=slide_count,
            duration_ms=duration_ms,
        )
    except GenerationError as exc:
        _update_job(job_id, status="error", progress=100, message=str(exc), error=str(exc))
        print(f"Job {job_id} failed: {exc}")
    except Exception as exc:
        _update_job(job_id, status="error", progress=100, message="Generation failed", error=str(exc))
        print(f"Job {job_id} failed: {exc}")


@app.route("/health")
def health():
    return "ok", 200


@app.route("/")
def index():
    return render_template("index.html", title=APP_TITLE)


@app.route("/generate", methods=["POST"])
def generate():
    if not os.environ.get("OPENAI_API_KEY"):
        return render_template(
            "error.html",
            title=APP_TITLE,
            message="OPENAI_API_KEY is not set on the server.",
        ), 500

    try:
        text = _read_text_from_request()
    except ValueError as exc:
        return render_template("error.html", title=APP_TITLE, message=str(exc)), 400

    ip_address = _get_client_ip()
    allowed, error_message = _enforce_limits(ip_address)
    if not allowed:
        return (
            render_template("error.html", title=APP_TITLE, message=error_message),
            429,
        )

    _cleanup_generated_files()

    job_id = uuid.uuid4().hex
    _create_job(job_id, ip_address)

    worker = threading.Thread(target=_run_job, args=(job_id, text), daemon=True)
    worker.start()

    return redirect(url_for("status", job_id=job_id))


@app.route("/status/<job_id>")
def status(job_id):
    job = _get_job(job_id)
    if not job:
        abort(404)
    return render_template("status.html", title=APP_TITLE, job_id=job_id)


@app.route("/api/status/<job_id>")
def api_status(job_id):
    job = _get_job(job_id)
    if not job:
        return jsonify({"status": "error", "message": "Job not found."}), 404

    payload = {
        "status": job["status"],
        "progress": job["progress"] or 0,
        "message": job["message"] or "",
        "download_url": url_for("download", job_id=job_id) if job["status"] == "done" else None,
    }
    return jsonify(payload)


@app.route("/done/<job_id>")
def done(job_id):
    job = _get_job(job_id)
    if not job:
        abort(404)
    if job["status"] != "done":
        return redirect(url_for("status", job_id=job_id))

    return render_template(
        "done.html",
        title=APP_TITLE,
        job_id=job_id,
        slide_count=job["slide_count"] or 0,
        duration_ms=job["duration_ms"] or 0,
    )


@app.route("/download/<job_id>")
def download(job_id):
    job = _get_job(job_id)
    if not job or job["status"] != "done":
        abort(404)
    file_path = job["file_path"]
    if not file_path or not os.path.exists(file_path):
        return render_template(
            "error.html",
            title=APP_TITLE,
            message="Generated file is no longer available.",
        ), 404
    return send_file(
        file_path,
        as_attachment=True,
        download_name=f"presentation_{job_id}.pptx",
    )


@app.errorhandler(404)
def not_found(_):
    return render_template("error.html", title=APP_TITLE, message="Page not found."), 404


@app.errorhandler(413)
def payload_too_large(_):
    return (
        render_template(
            "error.html",
            title=APP_TITLE,
            message="Upload too large. Please keep files under 1MB.",
        ),
        413,
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)
