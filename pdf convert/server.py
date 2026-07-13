#!/usr/bin/env python3
import io
import os
import tempfile

from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
from pdf2docx import Converter

PORT = 5017

app = Flask(__name__)
CORS(app)

DOCX_MIME = ("application/vnd.openxmlformats-officedocument"
             ".wordprocessingml.document")


@app.get("/health")
def health():
    return jsonify(ok=True, engine="pdf2docx", port=PORT)


@app.post("/convert")
def convert():
    pdf_bytes = request.get_data()
    if not pdf_bytes or pdf_bytes[:4] != b"%PDF":
        return jsonify(error="Body must be raw PDF bytes."), 400

    pdf_path = docx_path = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as f:
            f.write(pdf_bytes)
            pdf_path = f.name
        docx_path = pdf_path[:-4] + ".docx"

        cv = Converter(pdf_path)
        cv.convert(docx_path)
        cv.close()

        with open(docx_path, "rb") as f:
            out = io.BytesIO(f.read())
        out.seek(0)
        return send_file(out, mimetype=DOCX_MIME,
                         as_attachment=True,
                         download_name="converted.docx")
    except Exception as e:
        return jsonify(error=f"Conversion failed: {e}"), 500
    finally:
        for p in (pdf_path, docx_path):
            if p and os.path.exists(p):
                try:
                    os.remove(p)
                except OSError:
                    pass


if __name__ == "__main__":
    print(f"High-fidelity helper running at http://127.0.0.1:{PORT}")
    print("Keep this window open. Press Ctrl+C to stop.")
    app.run(host="127.0.0.1", port=PORT)
