import os
import io
import json
import subprocess
import tempfile
from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from docx_formatter import format_document

app = Flask(__name__)
CORS(app)

@app.route('/', methods=['GET'])
def health():
    return jsonify({'status': 'ok', 'service': 'AMKOBAR Docs Backend'})

@app.route('/format', methods=['POST'])
def format_doc():
    try:
        # Validate inputs
        if 'file' not in request.files:
            return jsonify({'error': 'File tidak ditemukan'}), 400
        if 'profile' not in request.form:
            return jsonify({'error': 'Profil tidak ditemukan'}), 400

        docx_file = request.files['file']
        profile = json.loads(request.form['profile'])
        output_type = request.form.get('output', 'docx')  # 'docx', 'pdf', 'both'

        # Read uploaded docx into memory
        docx_bytes = docx_file.read()

        # Format document
        result_docx = format_document(docx_bytes, profile)

        if output_type == 'docx':
            return send_file(
                io.BytesIO(result_docx),
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                as_attachment=True,
                download_name='output_AMKOBAR.docx'
            )

        elif output_type == 'pdf':
            pdf_bytes = convert_to_pdf(result_docx)
            return send_file(
                io.BytesIO(pdf_bytes),
                mimetype='application/pdf',
                as_attachment=True,
                download_name='output_AMKOBAR.pdf'
            )

        elif output_type == 'both':
            pdf_bytes = convert_to_pdf(result_docx)
            import base64
            return jsonify({
                'docx': base64.b64encode(result_docx).decode('utf-8'),
                'pdf': base64.b64encode(pdf_bytes).decode('utf-8')
            })

    except Exception as e:
        return jsonify({'error': str(e)}), 500


def convert_to_pdf(docx_bytes):
    with tempfile.TemporaryDirectory() as tmpdir:
        docx_path = os.path.join(tmpdir, 'input.docx')
        pdf_path = os.path.join(tmpdir, 'input.pdf')

        with open(docx_path, 'wb') as f:
            f.write(docx_bytes)

        subprocess.run([
            'libreoffice', '--headless', '--convert-to', 'pdf',
            '--outdir', tmpdir, docx_path
        ], check=True, timeout=60,
           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

        with open(pdf_path, 'rb') as f:
            return f.read()


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)
