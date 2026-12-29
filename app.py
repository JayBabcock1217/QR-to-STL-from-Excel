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

def _box_triangles(x0, y0, z0, x1, y1, z1):
    """Return the 12 triangles (as vertex triples) of an axis-aligned box."""
    tris = []
    def add(v1, v2, v3):
        tris.append((v1, v2, v3))
    # Top
    add((x0,y0,z1),(x1,y0,z1),(x1,y1,z1))
    add((x0,y0,z1),(x1,y1,z1),(x0,y1,z1))
    # Bottom
    add((x0,y0,z0),(x1,y1,z0),(x1,y0,z0))
    add((x0,y0,z0),(x0,y1,z0),(x1,y1,z0))
    # Front (y0)
    add((x0,y0,z0),(x1,y0,z0),(x1,y0,z1))
    add((x0,y0,z0),(x1,y0,z1),(x0,y0,z1))
    # Back (y1)
    add((x0,y1,z0),(x0,y1,z1),(x1,y1,z1))
    add((x0,y1,z0),(x1,y1,z1),(x1,y1,z0))
    # Left (x0)
    add((x0,y0,z0),(x0,y1,z0),(x0,y1,z1))
    add((x0,y0,z0),(x0,y1,z1),(x0,y0,z1))
    # Right (x1)
    add((x1,y0,z0),(x1,y0,z1),(x1,y1,z1))
    add((x1,y0,z0),(x1,y1,z1),(x1,y1,z0))
    return tris

def _mesh_from_tris(tris):
    """Convert a list of triangles into (vertices, triangles) index arrays,
    deduplicating vertices for a clean 3MF mesh."""
    verts = []
    index = {}
    faces = []
    def vid(v):
        key = tuple(round(c, 5) for c in v)
        if key not in index:
            index[key] = len(verts)
            verts.append(v)
        return index[key]
    for (v1, v2, v3) in tris:
        faces.append((vid(v1), vid(v2), vid(v3)))
    return verts, faces

def _mesh_xml(verts, faces):
    vxml = ''.join(
        f'<vertex x="{v[0]:.5f}" y="{v[1]:.5f}" z="{v[2]:.5f}" />' for v in verts
    )
    fxml = ''.join(
        f'<triangle v1="{a}" v2="{b}" v3="{c}" />' for (a, b, c) in faces
    )
    return f'<mesh><vertices>{vxml}</vertices><triangles>{fxml}</triangles></mesh>'

def generate_qr_3mf(matrix, module_size=2.0, base_h=1.0, code_h=1.0,
                    gap=0.2, filename="qr_code.3mf"):
    """Generate a 3MF file with two colored objects:
       - Base plate  -> WHITE
       - Top relief  -> BLACK (raised dark modules)
    The top layer floats above the base by `gap`, so slicers detect two bodies.
    """
    size = len(matrix)
    total_w = size * module_size
    top_z0 = base_h + gap
    top_z1 = top_z0 + code_h

    # Base: full footprint plate
    base_tris = _box_triangles(0, 0, 0, total_w, total_w, base_h)
    base_verts, base_faces = _mesh_from_tris(base_tris)

    # Top: one raised box per dark module
    top_tris = []
    for r in range(size):
        for c in range(size):
            if matrix[r][c]:
                x0 = c * module_size
                y0 = r * module_size
                x1 = x0 + module_size
                y1 = y0 + module_size
                top_tris.extend(_box_triangles(x0, y0, top_z0, x1, y1, top_z1))
    top_verts, top_faces = _mesh_from_tris(top_tris)

    base_xml = _mesh_xml(base_verts, base_faces)
    top_xml = _mesh_xml(top_verts, top_faces)

    model_xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<model unit="millimeter" xml:lang="en-US"
        xmlns="http://schemas.microsoft.com/3dmanufacturing/core/2015/02">
  <resources>
    <object id="1" type="model" name="Base" pid="1">
      {base_xml}
    </object>
    <object id="2" type="model" name="Top" pid="2">
      {top_xml}
    </object>
    <basematerials id="1">
      <base name="White" displaycolor="#FFFFFFFF" />
    </basematerials>
    <basematerials id="2">
      <base name="Black" displaycolor="#FF000000" />
    </basematerials>
  </resources>
  <build>
    <item objectid="1" />
    <item objectid="2" />
  </build>
</model>'''

    content_types = '''<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml" />
  <Default Extension="model" ContentType="application/vnd.ms-package.3dmanufacturing-3dmodel+xml" />
</Types>'''

    rels = '''<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Target="/3D/3dmodel.model" Id="rel0"
    Type="http://schemas.microsoft.com/3dmanufacturing/2013/01/3dmodel" />
</Relationships>'''

    filepath = os.path.join(app.config['OUTPUT_FOLDER'], filename)
    with zipfile.ZipFile(filepath, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('[Content_Types].xml', content_types)
        zf.writestr('_rels/.rels', rels)
        zf.writestr('3D/3dmodel.model', model_xml)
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
            name = f"qr_{i+1}.3mf"
            generate_qr_3mf(matrix, filename=name)
            generated.append(name)
        return jsonify({'status': 'success', 'qr_codes_found': len(qr_strings), 'files': generated})
    return jsonify({'error': 'Invalid file type'}), 400

@app.route('/output/<filename>')
def output_file(filename):
    return send_from_directory(app.config['OUTPUT_FOLDER'], filename)

@app.route('/download/<filename>')
def download_one(filename):
    return send_from_directory(app.config['OUTPUT_FOLDER'], filename,
                               as_attachment=True, download_name=filename)

@app.route('/download-all')
def download_all():
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
        for f in os.listdir(app.config['OUTPUT_FOLDER']):
            if f.endswith('.3mf'):
                zf.write(os.path.join(app.config['OUTPUT_FOLDER'], f), f)
    zip_buffer.seek(0)
    return send_file(zip_buffer, mimetype='application/zip', as_attachment=True, download_name='all_3mf_files.zip')

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)