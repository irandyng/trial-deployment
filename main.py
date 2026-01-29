import functions_framework
import zipfile
import io
from flask import Request

@functions_framework.http
def process_zip(request: Request):
    if request.method != 'POST':
        return 'POST input.zip', 405
    zip_file = request.files.get('file')
    if not zip_file or not zip_file.filename.endswith('.zip'):
        return 'Send ZIP via form "file"', 400
    # Unzip input
    in_zip = zipfile.ZipFile(io.BytesIO(zip_file.read()))
    out_buffer = io.BytesIO()
    out_zip = zipfile.ZipFile(out_buffer, 'w', zipfile.ZIP_DEFLATED)
    # Process each file
    for name in in_zip.namelist():
        content = in_zip.read(name).decode('utf-8', errors='ignore')
        if name.endswith('.txt'):
            content += '\n-- Added by Cloud Function! 🚀'
        out_zip.writestr(name, content.encode('utf-8'))
    out_zip.close()
    out_buffer.seek(0)
    return out_buffer.getvalue(), 200, {'Content-Type': 'application/zip',
            'Content-Disposition': 'attachment; filename=output.zip'}