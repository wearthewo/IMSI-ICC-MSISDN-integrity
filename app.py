import os
import time
import uuid

from flask import Flask, render_template, request, redirect, url_for, flash, send_file

from guardrail import run_guardrail, build_corrected_workbook

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

# Corrected files hold recovered ICCID/IMSI data - don't let them sit
# around indefinitely. Anything older than this gets purged on request.
MAX_FILE_AGE_SECONDS = int(os.environ.get("GUARDRAIL_FILE_TTL", 3600))

app = Flask(__name__)
app.secret_key = os.environ.get("GUARDRAIL_SECRET_KEY", "dev-only-not-secret")
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB


def _cleanup_old_files():
    now = time.time()
    try:
        for fname in os.listdir(UPLOAD_DIR):
            fpath = os.path.join(UPLOAD_DIR, fname)
            if os.path.isfile(fpath) and (now - os.path.getmtime(fpath)) > MAX_FILE_AGE_SECONDS:
                os.remove(fpath)
    except OSError:
        pass


@app.before_request
def _cleanup_hook():
    _cleanup_old_files()


def _check_auth():
    """Optional HTTP Basic Auth, enabled by setting GUARDRAIL_USER / GUARDRAIL_PASS.
    Off by default for local-only use; turn on before exposing beyond localhost."""
    user = os.environ.get("GUARDRAIL_USER")
    pw = os.environ.get("GUARDRAIL_PASS")
    if not user or not pw:
        return True
    auth = request.authorization
    return auth and auth.username == user and auth.password == pw


@app.before_request
def _require_auth():
    if not _check_auth():
        return (
            "Authentication required.",
            401,
            {"WWW-Authenticate": 'Basic realm="xlsx-guardrail"'},
        )


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/analyze", methods=["POST"])
def analyze():
    file = request.files.get("file")
    if not file or file.filename == "":
        flash("Please choose an .xlsx file first.")
        return redirect(url_for("index"))
    if not file.filename.lower().endswith((".xlsx", ".xlsm")):
        flash("Only .xlsx / .xlsm files are supported.")
        return redirect(url_for("index"))

    token = uuid.uuid4().hex[:12]
    save_path = os.path.join(UPLOAD_DIR, f"{token}.xlsx")
    file.save(save_path)

    try:
        report = run_guardrail(save_path, sheet_index=0)
        corrected_wb, correction_log = build_corrected_workbook(save_path, sheet_index=0)
        corrected_path = os.path.join(UPLOAD_DIR, f"{token}_corrected.xlsx")
        corrected_wb.save(corrected_path)
    except Exception as e:
        flash(f"Could not process this file: {e}")
        return redirect(url_for("index"))
    finally:
        try:
            os.remove(save_path)
        except OSError:
            pass

    original_name = file.filename.rsplit(".", 1)[0]

    return render_template(
        "report.html",
        filename=file.filename,
        report=report,
        correction_log=correction_log,
        download_token=token,
        download_name=f"{original_name}_corrected.xlsx",
    )


@app.route("/download/<token>")
def download(token):
    safe_token = "".join(ch for ch in token if ch.isalnum())
    path = os.path.join(UPLOAD_DIR, f"{safe_token}_corrected.xlsx")
    if not os.path.isfile(path):
        flash("That corrected file is no longer available — please re-run the inspection.")
        return redirect(url_for("index"))
    download_name = request.args.get("name", "corrected.xlsx")
    return send_file(path, as_attachment=True, download_name=download_name)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    host = os.environ.get("HOST", "127.0.0.1")

    if host != "127.0.0.1" and not (os.environ.get("GUARDRAIL_USER") and os.environ.get("GUARDRAIL_PASS")):
        print("=" * 70)
        print("WARNING: bound to a non-localhost address with no auth configured.")
        print("This app accepts files containing ICCID/IMSI data. Set")
        print("GUARDRAIL_USER and GUARDRAIL_PASS before exposing it further.")
        print("=" * 70)

    try:
        from waitress import serve
        print(f"Serving with waitress on http://{host}:{port}")
        serve(app, host=host, port=port)
    except ImportError:
        print("waitress not installed - falling back to Flask's dev server "
              "(fine for quick local testing, not recommended otherwise).")
        app.run(debug=True, host=host, port=port, use_reloader=False)
