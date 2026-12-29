import os
import zipfile
import io
import numpy as np
import qrcode
from flask import Flask, request, jsonify, render_template, send_from_directory, send_file
from openpyxl import load_workbook
from werkzeug.utils import secure_filename
import struct

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'output'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def extract_qr_data(filepath):
    wb = load_workbook(filepath, data_only=True)
    qr_strings = []
    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str) and len(cell.value) > 3:
                    qr_strings.append(cell.value)
    wb.close()
    return qr_strings

def generate_qr_matrix(data):
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=1, border=4)
    qr.add_data(data)
    qr.make(fit=True)
    return qr.get_matrix()

def matrix_to_stl(matrix, module_size=2.0, filename="qr_code.stl"):
    """Generate a watertight STL: 1mm base plate + 1mm raised code area."""
    size = len(matrix)
    base_h = 1.0
    code_h = 1.0
    total_h = base_h + code_h
    triangles = []

    def add_tri(v1, v2, v3, normal):
        triangles.append((normal, v1, v2, v3))

    def add_box(x0, y0, z0, x1, y1, z1):
        """Add a watertight box (12 triangles)."""
        # Top face
        add_tri((x0,y0,z1),(x1,y0,z1),(x1,y1,z1),(0,0,1))
        add_tri((x0,y0,z1),(x1,y1,z1),(x0,y1,z1),(0,0,1))
        # Bottom face
        add_tri((x0,y0,z0),(x1,y1,z0),(x1,y0,z0),(0,0,-1))
        add_tri((x0,y0,z0),(x0,y1,z0),(x1,y1,z0),(0,0,-1))
        # Front face (y0)
        add_tri((x0,y0,z0),(x1,y0,z0),(x1,y0,z1),(0,-1,0))
        add_tri((x0,y0,z0),(x1,y0,z1),(x0,y0,z1),(0,-1,0))
        # Back face (y1)
        add_tri((x0,y1,z0),(x0,y1,z1),(x1,y1,z1),(0,1,0))
        add_tri((x0,y1,z0),(x1,y1,z1),(x1,y1,z0),(0,1,0))
        # Left face (x0)
        add_tri((x0,y0,z0),(x0,y1,z0),(x0,y1,z1),(-1,0,0))
        add_tri((x0,y0,z0),(x0,y1,z1),(x0,y0,z1),(-1,0,0))
        # Right face (x1)
        add_tri((x1,y0,z0),(x1,y0,z1),(x1,y1,z1),(1,0,0))
        add_tri((x1,y0,z0),(x1,y1,z1),(x1,y1,z0),(1,0,0))

    # Base plate (full size, 1mm thick)
    total_w = size * module_size
    add_box(0, 0, 0, total_w, total_w, base_h)

    # Raised code area (1mm tall on top of base)
    min_row, max_row = size, 0
    min_col, max_col = size, 0
    for r in range(size):
        for c in range(size):
            if matrix[r][c]:
                min_row = min(min_row, r)
                max_row = max(max_row, r)
                min_col = min(min_col, c)
                max_col = max(max_col, c)

    if max_row >= min_row and max_col >= min_col:
        code_x0 = min_col * module_size
        code_y0 = min_row * module_size
        code_x1 = (max_col + 1) * module_size
        code_y1 = (max_row + 1) * module_size
        add_box(code_x0, code_y0, base_h, code_x1, code_y1, total_h)

    filepath = os.path.join(app.config['OUTPUT_FOLDER'], filename)
    with open(filepath, 'wb') as f:
        f.write(b'\x00' * 80)
        f.write(struct.pack('<I', len(triangles)))
        for normal, v1, v2, v3 in triangles:
            f.write(struct.pack('<3f', *normal))
            for v in [v1, v2, v3]:
                f.write(struct.pack('<3f', *v))
            f.write(struct.pack('<H', 0))
    return filepath

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        qr_strings = extract_qr_data(filepath)
        generated = []
        for i, qr_data in enumerate(qr_strings):
            matrix = generate_qr_matrix(qr_data)
            stl_name = f"qr_{i+1}.stl"
            stl_path = matrix_to_stl(matrix, filename=stl_name)
            generated.append(stl_name)
        return jsonify({'status': 'success', 'qr_codes_found': len(qr_strings), 'files': generated})
    return jsonify({'error': 'Invalid file type'}), 400

@app.route('/output/<filename>')
def output_file(filename):
    return send_from_directory(app.config['OUTPUT_FOLDER'], filename)

@app.route('/download-all')
def download_all():
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
        for f in os.listdir(app.config['OUTPUT_FOLDER']):
            if f.endswith('.stl'):
                zf.write(os.path.join(app.config['OUTPUT_FOLDER'], f), f)
    zip_buffer.seek(0)
    return send_file(zip_buffer, mimetype='application/zip', as_attachment=True, download_name='all_stl_files.zip')

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)