import os
import shutil
import tempfile
import uuid
from pathlib import Path

from flask import Flask, request, jsonify, send_file, render_template_string, abort
from werkzeug.utils import secure_filename
from pdf2docx import Converter

app = Flask(__name__)

ALLOWED_EXTENSIONS = {"pdf"}

BASE_DIR = Path(tempfile.gettempdir()) / "pdf_to_docx_app"
BASE_DIR.mkdir(parents=True, exist_ok=True)

HTML_PAGE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <title>PDF to DOCX Converter</title>
    <style>
        * {
            box-sizing: border-box;
        }

        body {
            margin: 0;
            min-height: 100vh;
            display: flex;
            align-items: center;
            justify-content: center;
            font-family: Arial, sans-serif;
            background:
                radial-gradient(circle at top left, #dbeafe 0%, transparent 35%),
                radial-gradient(circle at bottom right, #bfdbfe 0%, transparent 30%),
                linear-gradient(135deg, #dff3ff, #edf9ff);
            color: #0f172a;
            padding: 20px;
        }

        .card {
            width: 100%;
            max-width: 760px;
            background: rgba(255, 255, 255, 0.94);
            backdrop-filter: blur(10px);
            border: 1px solid rgba(148, 163, 184, 0.18);
            border-radius: 24px;
            box-shadow: 0 20px 60px rgba(37, 99, 235, 0.12);
            padding: 34px;
            text-align: center;
        }

        .badge {
            display: inline-block;
            padding: 8px 14px;
            border-radius: 999px;
            background: #dbeafe;
            color: #1d4ed8;
            font-weight: 700;
            font-size: 13px;
            margin-bottom: 14px;
        }

        h1 {
            margin: 0;
            font-size: 2rem;
            line-height: 1.2;
        }

        .sub {
            margin-top: 10px;
            color: #475569;
            font-size: 15px;
        }

        .dropzone {
            margin-top: 26px;
            border: 2px dashed #60a5fa;
            background: linear-gradient(180deg, #eff6ff, #f8fbff);
            border-radius: 20px;
            padding: 42px 22px;
            text-align: center;
            cursor: pointer;
            transition: 0.25s ease;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            gap: 10px;
        }

        .dropzone:hover {
            transform: translateY(-1px);
            border-color: #2563eb;
            box-shadow: 0 10px 30px rgba(59, 130, 246, 0.10);
        }

        .dropzone.dragover {
            background: #dbeafe;
            border-color: #2563eb;
        }

        .icon {
            width: 64px;
            height: 64px;
            border-radius: 18px;
            display: flex;
            align-items: center;
            justify-content: center;
            background: #dbeafe;
            font-size: 30px;
        }

        .dropzone strong {
            font-size: 1.05rem;
            color: #0f172a;
        }

        .muted {
            color: #64748b;
            font-size: 14px;
        }

        input[type="file"] {
            display: none;
        }

        .btn {
            margin-top: 18px;
            width: 100%;
            border: none;
            padding: 14px 18px;
            border-radius: 14px;
            background: linear-gradient(135deg, #2563eb, #1d4ed8);
            color: white;
            font-size: 16px;
            font-weight: 700;
            cursor: pointer;
            box-shadow: 0 12px 28px rgba(37, 99, 235, 0.28);
            transition: 0.2s ease;
        }

        .btn:hover {
            transform: translateY(-1px);
            box-shadow: 0 16px 30px rgba(37, 99, 235, 0.32);
        }

        .panel {
            margin-top: 18px;
            border-radius: 18px;
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            padding: 14px 16px;
            text-align: left;
        }

        .panel-title {
            font-weight: 700;
            margin-bottom: 10px;
            color: #0f172a;
        }

        .file-item, .download-item {
            padding: 8px 0;
            border-bottom: 1px solid #e2e8f0;
            font-size: 14px;
            color: #334155;
        }

        .file-item:last-child, .download-item:last-child {
            border-bottom: none;
        }

        .progress-wrap {
            display: none;
            margin-top: 18px;
            text-align: left;
        }

        .progress-bar-bg {
            width: 100%;
            height: 16px;
            background: #e2e8f0;
            border-radius: 999px;
            overflow: hidden;
        }

        .progress-bar {
            width: 0%;
            height: 100%;
            background: linear-gradient(135deg, #2563eb, #60a5fa);
            transition: width 0.15s ease;
        }

        .progress-text {
            margin-top: 8px;
            font-size: 14px;
            color: #475569;
        }

        .status {
            margin-top: 16px;
            text-align: center;
            font-size: 14px;
            color: #334155;
            min-height: 20px;
        }

        .download-note {
            margin-top: 12px;
            font-size: 13px;
            color: #64748b;
        }

        @media (max-width: 640px) {
            .card {
                padding: 22px;
                border-radius: 20px;
            }

            h1 {
                font-size: 1.6rem;
            }

            .dropzone {
                padding: 34px 18px;
            }
        }
    </style>
</head>
<body>
    <div class="card">
        <div class="badge">PDF → DOCX</div>
        <h1>PDF to Word Converter</h1>
        <div class="sub">Upload multiple PDFs and download each converted file separately.</div>

        <form id="uploadForm">
            <div id="dropzone" class="dropzone">
                <div class="icon">📄</div>
                <strong>Drop PDF files here</strong>
                <div class="muted">or click to browse from your device</div>
                <input id="fileInput" type="file" name="files" accept=".pdf" multiple />
            </div>
            <button class="btn" type="submit">Convert Files</button>
        </form>

        <div id="selectedFiles" class="panel" style="display:none;"></div>

        <div id="progressWrap" class="progress-wrap">
            <div class="progress-bar-bg">
                <div id="progressBar" class="progress-bar"></div>
            </div>
            <div id="progressText" class="progress-text">0%</div>
        </div>

        <div id="status" class="status"></div>
        <div class="download-note">Downloads will start automatically after conversion.</div>
    </div>

    <script>
        const dropzone = document.getElementById("dropzone");
        const fileInput = document.getElementById("fileInput");
        const uploadForm = document.getElementById("uploadForm");
        const selectedFiles = document.getElementById("selectedFiles");
        const progressWrap = document.getElementById("progressWrap");
        const progressBar = document.getElementById("progressBar");
        const progressText = document.getElementById("progressText");
        const statusEl = document.getElementById("status");

        let pickedFiles = [];

        function renderSelectedFiles() {
            if (!pickedFiles.length) {
                selectedFiles.style.display = "none";
                selectedFiles.innerHTML = "";
                return;
            }

            selectedFiles.style.display = "block";
            selectedFiles.innerHTML = `
                <div class="panel-title">Selected Files</div>
                ${pickedFiles.map(f => `<div class="file-item">${f.name}</div>`).join("")}
            `;
        }

        function setFiles(files) {
            pickedFiles = Array.from(files).filter(f => f.name.toLowerCase().endsWith(".pdf"));
            renderSelectedFiles();

            if (pickedFiles.length) {
                statusEl.textContent = `${pickedFiles.length} PDF file(s) ready to convert.`;
            } else {
                statusEl.textContent = "Please choose PDF files only.";
            }
        }

        dropzone.addEventListener("click", () => fileInput.click());

        fileInput.addEventListener("change", (e) => {
            setFiles(e.target.files);
        });

        dropzone.addEventListener("dragover", (e) => {
            e.preventDefault();
            dropzone.classList.add("dragover");
        });

        dropzone.addEventListener("dragleave", () => {
            dropzone.classList.remove("dragover");
        });

        dropzone.addEventListener("drop", (e) => {
            e.preventDefault();
            dropzone.classList.remove("dragover");
            setFiles(e.dataTransfer.files);
        });

        uploadForm.addEventListener("submit", (e) => {
            e.preventDefault();

            if (!pickedFiles.length) {
                statusEl.textContent = "Please add one or more PDF files.";
                return;
            }

            progressWrap.style.display = "block";
            progressBar.style.width = "0%";
            progressText.textContent = "0%";
            statusEl.textContent = "Uploading and converting...";

            const formData = new FormData();
            pickedFiles.forEach(file => formData.append("files", file));

            const xhr = new XMLHttpRequest();
            xhr.open("POST", "/convert", true);
            xhr.responseType = "json";

            xhr.upload.onprogress = function (event) {
                if (event.lengthComputable) {
                    const percent = Math.round((event.loaded / event.total) * 100);
                    progressBar.style.width = percent + "%";
                    progressText.textContent = percent + "%";
                }
            };

            xhr.onload = function () {
                if (xhr.status !== 200) {
                    statusEl.textContent = xhr.response?.error || "Conversion failed.";
                    return;
                }

                progressBar.style.width = "100%";
                progressText.textContent = "Done";
                statusEl.textContent = "Starting downloads...";

                const data = xhr.response;

                if (data.downloads && data.downloads.length) {
                    data.downloads.forEach((item, index) => {
                        setTimeout(() => {
                            const a = document.createElement("a");
                            a.href = item.url;
                            a.download = item.name;
                            document.body.appendChild(a);
                            a.click();
                            a.remove();
                        }, index * 800);
                    });
                    statusEl.textContent = "Conversion complete. Downloads started.";
                } else {
                    statusEl.textContent = "No files were converted.";
                }
            };

            xhr.onerror = function () {
                statusEl.textContent = "Network error during upload.";
            };

            xhr.send(formData);
        });
    </script>
</body>
</html>
"""

def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() == "pdf"

def convert_pdf_to_docx(pdf_path: str, docx_path: str) -> None:
    cv = Converter(pdf_path)
    try:
        cv.convert(docx_path, start=0, end=None)
    finally:
        cv.close()

@app.route("/")
def index():
    return render_template_string(HTML_PAGE)

@app.route("/convert", methods=["POST"])
def convert():
    files = request.files.getlist("files")
    if not files or all(f.filename == "" for f in files):
        return jsonify({"error": "No files uploaded"}), 400

    session_id = uuid.uuid4().hex
    session_dir = BASE_DIR / session_id
    output_dir = session_dir / "output"
    output_dir.mkdir(parents=True, exist_ok=True)

    downloads = []

    try:
        for file in files:
            if not file or not file.filename:
                continue

            if not allowed_file(file.filename):
                continue

            safe_name = secure_filename(file.filename)
            pdf_path = session_dir / safe_name
            file.save(pdf_path)

            docx_name = f"{Path(safe_name).stem}.docx"
            docx_path = output_dir / docx_name

            convert_pdf_to_docx(str(pdf_path), str(docx_path))

            downloads.append({
                "name": docx_name,
                "url": f"/download/{session_id}/{docx_name}"
            })

        if not downloads:
            return jsonify({"error": "No valid PDF files converted"}), 400

        return jsonify({"downloads": downloads})

    except Exception as e:
        shutil.rmtree(session_dir, ignore_errors=True)
        return jsonify({"error": str(e)}), 500

@app.route("/download/<session_id>/<filename>")
def download_file(session_id, filename):
    safe_filename = secure_filename(filename)
    file_path = BASE_DIR / session_id / "output" / safe_filename

    if not file_path.exists():
        abort(404)

    response = send_file(
        str(file_path),
        as_attachment=True,
        download_name=safe_filename
    )

    @response.call_on_close
    def cleanup():
        try:
            shutil.rmtree(BASE_DIR / session_id, ignore_errors=True)
        except Exception:
            pass

    return response

if __name__ == "__main__":
    app.run(debug=True)