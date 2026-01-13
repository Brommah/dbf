"""
DBF to XLSX Web Converter - Flask Application

Provides a web interface for converting DBF files to XLSX format.
"""

import os
from io import BytesIO

from flask import Flask, render_template, request, send_file, jsonify

from converter import convert_dbf_to_xlsx

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50MB max upload


@app.route("/")
def index():
    """Serve the upload page."""
    return render_template("index.html")


@app.route("/convert", methods=["POST"])
def convert():
    """
    Handle DBF file upload and conversion.

    Returns:
        XLSX file download or JSON error response.
    """
    # Validate file presence
    if "file" not in request.files:
        return jsonify({"error": "No file provided"}), 400

    file = request.files["file"]

    if file.filename == "":
        return jsonify({"error": "No file selected"}), 400

    # Validate file extension
    if not file.filename.lower().endswith(".dbf"):
        return jsonify({"error": "Invalid file type. Please upload a .dbf file"}), 400

    # Get encoding from request (default to latin-1)
    encoding = request.form.get("encoding", "latin-1")

    try:
        # Read file into memory
        dbf_data = BytesIO(file.read())

        # Convert DBF to XLSX
        xlsx_buffer = convert_dbf_to_xlsx(dbf_data, encoding=encoding)

        # Generate output filename
        base_name = os.path.splitext(file.filename)[0]
        output_filename = f"{base_name}.xlsx"

        return send_file(
            xlsx_buffer,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=output_filename
        )

    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:
        app.logger.error(f"Conversion failed: {str(e)}")
        return jsonify({"error": "Conversion failed. Please check your file and try again."}), 500


@app.errorhandler(413)
def request_entity_too_large(error):
    """Handle file too large error."""
    return jsonify({"error": "File too large. Maximum size is 50MB."}), 413


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5001)
