import os
import io
import zipfile
from flask import jsonify, send_file
import tempfile
import functions_framework  # Assuming your decorator
from support_functions import generating_report
@functions_framework.http
def report_generation(request):
    if request.method != 'POST':
        return 'POST a ZIP file!', 405
    zip_file = request.files.get('file')
    if not zip_file or not zip_file.filename.endswith('.zip'):
        return jsonify({'error': 'Upload ZIP via form-data "file"'}), 400
    # Create temp dir for extraction
    with tempfile.TemporaryDirectory() as extracted_dir:
        # Read & extract full ZIP (handles folders/files)
        zip_data = zip_file.read()
        with zipfile.ZipFile(io.BytesIO(zip_data)) as zin:
            zin.extractall(extracted_dir)
        # Call your report generator (implement below)
        docx_path = generating_report(extracted_dir)
        if not os.path.exists(docx_path):
            return jsonify({'error': 'Report generation failed'}), 500
        # Create output ZIP with DOCX
        new_zip_buffer = io.BytesIO()
        with zipfile.ZipFile(new_zip_buffer, 'w') as zout:
            zout.write(docx_path, 'report.docx')  # Flatten to root
        new_zip_buffer.seek(0)
        return send_file(new_zip_buffer, mimetype='application/zip',
                        as_attachment=True, download_name='output.zip')