"""Flask-приложение — генератор юридических документов."""

from flask import Flask, render_template, request, send_file, abort
from documents.templates import DOCUMENT_TYPES
from documents.generator import generate_docx, generate_pdf

app = Flask(__name__)


@app.route("/")
def index():
    return render_template("index.html", documents=DOCUMENT_TYPES)


@app.route("/document/<doc_type>")
def document_form(doc_type):
    doc = DOCUMENT_TYPES.get(doc_type)
    if not doc:
        abort(404)
    return render_template("form.html", doc_type=doc_type, doc=doc)


@app.route("/document/<doc_type>/generate", methods=["POST"])
def generate(doc_type):
    doc = DOCUMENT_TYPES.get(doc_type)
    if not doc:
        abort(404)

    data = {}
    for field in doc["fields"]:
        data[field["name"]] = request.form.get(field["name"], "")

    fmt = request.args.get("format", "pdf")
    title = doc["name"]

    if fmt == "docx":
        buf = generate_docx(doc["template"], data, title)
        return send_file(
            buf,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            as_attachment=True,
            download_name=f"{title}.docx",
        )
    else:
        buf = generate_pdf(doc["template"], data, title)
        return send_file(
            buf,
            mimetype="application/pdf",
            as_attachment=True,
            download_name=f"{title}.pdf",
        )


if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 5000))
    app.run(debug=True, port=port)
