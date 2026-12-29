import os
import zipfile
import io
import qrcode
from flask import Flask, request, jsonify, render_template, send_from_directory, send_file
from openpyxl import load_workbook
from werkzeug.utils import secure_filename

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
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M,
                       box_size=1, border=4)
    qr.add_data(data)
    qr.make(fit=True)
    return qr.get_matrix()


def _merge_runs(matrix):
    """Merge horizontal runs of dark modules into rectangles to avoid
    coincident interior faces (which create non-manifold edges).
    Returns a list of (col0, row0, col1, row1) inclusive cell ranges."""
    size = len(matrix)
    used = [[False] * size for _ in range(size)]
    rects = []
    for r in range(size):
        for c in range(size):
            if matrix[r][c] and not used[r][c]:
                # extend right while dark and unused
                c1 = c
                while c1 + 1 < size and matrix[r][c1 + 1] and not used[r][c1 + 1]:
                    c1 += 1
                # extend down while the entire run row is dark and unused
                r1 = r
                while r1 + 1 < size and all(
                        matrix[r1 + 1][cc] and not used[r1 + 1][cc]
                        for cc in range(c, c1 + 1)):
                    r1 += 1
                for rr in range(r, r1 + 1):
                    for cc in range(c, c1 + 1):
                        used[rr][cc] = True
                rects.append((c, r, c1, r1))
    return rects


def _box_tris(x0, y0, z0, x1, y1, z1):
    """12 outward-facing triangles of an axis-aligned box (vertex triples)."""
    v = [
        (x0, y0, z0), (x1, y0, z0), (x1, y1, z0), (x0, y1, z0),  # bottom 0-3
        (x0, y0, z1), (x1, y0, z1), (x1, y1, z1), (x0, y1, z1),  # top 4-7
    ]
    # indices per face (CCW outward)
    faces = [
        (0, 2, 1), (0, 3, 2),          # bottom
        (4, 5, 6), (4, 6, 7),          # top
        (0, 1, 5), (0, 5, 4),          # front (y0)
        (2, 3, 7), (2, 7, 6),          # back (y1)
        (1, 2, 6), (1, 6, 5),          # right (x1)
        (3, 0, 4), (3, 4, 7),          # left (x0)
    ]
    return [(v[a], v[b], v[c]) for (a, b, c) in faces]


def _mesh_from_tris(tris):
    """Build deduplicated (vertices, faces) index arrays."""
    verts = []
    index = {}
    faces = []

    def vid(p):
        key = tuple(round(c, 5) for c in p)
        if key not in index:
            index[key] = len(verts)
            verts.append(p)
        return index[key]

    for (a, b, c) in tris:
        faces.append((vid(a), vid(b), vid(c)))
    return verts, faces


def _mesh_xml(verts, faces):
    vxml = ''.join(
        f'<vertex x="{v[0]:.5f}" y="{v[1]:.5f}" z="{v[2]:.5f}" />' for v in verts)
    fxml = ''.join(
        f'<triangle v1="{a}" v2="{b}" v3="{c}" />' for (a, b, c) in faces)
    return f'<mesh><vertices>{vxml}</vertices><triangles>{fxml}</triangles></mesh>'


def generate_qr_3mf(matrix, module_size=2.0, base_h=1.0, code_h=1.0,
                    filename="qr_code.3mf"):
    """Generate a manifold 3MF with two objects:
       - Base plate (full footprint) -> WHITE
       - Top relief (merged dark-module rects, sitting ON the base) -> BLACK
    Adjacent dark modules are merged into rectangles and each rect is a single
    watertight box, so there are no coincident interior faces / non-manifold
    edges. The top boxes rest exactly on the base top surface (z = base_h),
    sharing that plane, which slicers read as a single fused solid."""
    size = len(matrix)
    total_w = size * module_size

    # Base: full footprint plate (single watertight box)
    base_tris = _box_tris(0, 0, 0, total_w, total_w, base_h)
    base_verts, base_faces = _mesh_from_tris(base_tris)

    # Top: one watertight box per merged rectangle of dark modules,
    # sitting directly on the base (z0 = base_h) so geometry is continuous.
    top_tris = []
    for (c0, r0, c1, r1) in _merge_runs(matrix):
        x0 = c0 * module_size
        y0 = r0 * module_size
        x1 = (c1 + 1) * module_size
        y1 = (r1 + 1) * module_size
        top_tris.extend(_box_tris(x0, y0, base_h, x1, y1, base_h + code_h))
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
            name = f"qr_{i + 1}.3mf"
            generate_qr_3mf(matrix, filename=name)
            generated.append(name)
        return jsonify({'status': 'success', 'qr_codes_found': len(qr_strings),
                        'files': generated})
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
    return send_file(zip_buffer, mimetype='application/zip', as_attachment=True,
                     download_name='all_3mf_files.zip')


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)