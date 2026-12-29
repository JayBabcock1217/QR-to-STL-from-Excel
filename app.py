import os
import zipfile
import io
import qrcode
import threading
from flask import Flask, request, jsonify, render_template, send_from_directory, send_file
from openpyxl import load_workbook
from werkzeug.utils import secure_filename
import re

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'output'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

# Your spreadsheet path
SPREADSHEET_PATH = r"C:\Users\JayBP\OneDrive\Desktop\Presto\3D QR Code Generator\Codes\Copy of ReportOutput-HXELX ASSETS.xlsx"

# Global progress state
progress_state = {
    'current': 0,
    'total': 0,
    'status': 'idle',
    'current_file': ''
}
progress_lock = threading.Lock()

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def sanitize_filename(name):
    """Remove invalid characters from filename"""
    name = re.sub(r'[<>:"/\\|?*]', '', name)
    name = name.replace(' ', '_')
    return name[:80]


def extract_qr_data_from_spreadsheet(filepath):
    """Extract QR data from each row of the spreadsheet.
    Reads Asset Name, Asset ID, and Classification Name columns.
    Skips the header row (row 1).
    """
    wb = load_workbook(filepath, data_only=True)
    qr_data_list = []

    # Only process the first sheet
    sheet = wb.worksheets[0]

    for row_idx, row in enumerate(sheet.iter_rows(), start=1):
        # Skip header row
        if row_idx == 1:
            continue

        row_values = [cell.value for cell in row]

        # Extract the three fields
        asset_name = str(row_values[0]).strip() if len(row_values) > 0 and row_values[0] else None
        asset_id = str(row_values[1]).strip() if len(row_values) > 1 and row_values[1] else None
        classification = str(row_values[2]).strip() if len(row_values) > 2 and row_values[2] else None

        # Skip if no asset name
        if not asset_name:
            continue

        # Build QR data string
        qr_lines = []
        qr_lines.append(f"Asset Name: {asset_name}")
        if asset_id:
            qr_lines.append(f"Asset ID: {asset_id}")
        if classification:
            qr_lines.append(f"Classification Name: {classification}")

        qr_data = '\n'.join(qr_lines)

        # Build filename: AssetName_AssetID
        if asset_id:
            filename_base = f"{sanitize_filename(asset_name)}_{sanitize_filename(asset_id)}"
        else:
            filename_base = sanitize_filename(asset_name)

        qr_data_list.append({
            'data': qr_data,
            'name': filename_base,
            'row': row_idx,
            'sheet': sheet.title
        })

    wb.close()
    return qr_data_list


def generate_qr_matrix(data):
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M,
                       box_size=1, border=4)
    qr.add_data(data)
    qr.make(fit=True)
    return qr.get_matrix()


def _merge_runs(matrix):
    """Merge horizontal runs of dark modules into rectangles"""
    size = len(matrix)
    used = [[False] * size for _ in range(size)]
    rects = []
    for r in range(size):
        for c in range(size):
            if matrix[r][c] and not used[r][c]:
                c1 = c
                while c1 + 1 < size and matrix[r][c1 + 1] and not used[r][c1 + 1]:
                    c1 += 1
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
    """12 outward-facing triangles of an axis-aligned box"""
    v = [
        (x0, y0, z0), (x1, y0, z0), (x1, y1, z0), (x0, y1, z0),
        (x0, y0, z1), (x1, y0, z1), (x1, y1, z1), (x0, y1, z1),
    ]
    faces = [
        (0, 2, 1), (0, 3, 2),
        (4, 5, 6), (4, 6, 7),
        (0, 1, 5), (0, 5, 4),
        (2, 3, 7), (2, 7, 6),
        (1, 2, 6), (1, 6, 5),
        (3, 0, 4), (3, 4, 7),
    ]
    return [(v[a], v[b], v[c]) for (a, b, c) in faces]


def _mesh_from_tris(tris):
    """Build deduplicated (vertices, faces) index arrays"""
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
    """Generate a manifold 3MF with base plate and QR relief"""
    size = len(matrix)
    total_w = size * module_size

    base_tris = _box_tris(0, 0, 0, total_w, total_w, base_h)
    base_verts, base_faces = _mesh_from_tris(base_tris)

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


def update_progress(current, total, status='processing', current_file=''):
    with progress_lock:
        progress_state['current'] = current
        progress_state['total'] = total
        progress_state['status'] = status
        progress_state['current_file'] = current_file


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/progress')
def get_progress():
    """Return current progress state as JSON"""
    with progress_lock:
        return jsonify({
            'current': progress_state['current'],
            'total': progress_state['total'],
            'status': progress_state['status'],
            'current_file': progress_state['current_file']
        })


@app.route('/generate-from-spreadsheet', methods=['POST'])
def generate_from_spreadsheet():
    """Generate QR codes from the local spreadsheet"""
    if not os.path.exists(SPREADSHEET_PATH):
        return jsonify({
            'error': f'Spreadsheet not found at: {SPREADSHEET_PATH}'
        }), 404

    try:
        qr_data_list = extract_qr_data_from_spreadsheet(SPREADSHEET_PATH)

        if not qr_data_list:
            return jsonify({'error': 'No QR data found in spreadsheet'}), 400

        total = len(qr_data_list)
        update_progress(0, total, 'processing')

        generated = []
        for idx, item in enumerate(qr_data_list):
            update_progress(idx + 1, total, 'processing', item['name'])
            matrix = generate_qr_matrix(item['data'])
            filename = f"{item['name']}.3mf"
            generate_qr_3mf(matrix, filename=filename)
            generated.append({
                'filename': filename,
                'data_preview': item['data'][:50] + '...' if len(item['data']) > 50 else item['data'],
                'sheet': item['sheet'],
                'row': item['row']
            })

        update_progress(total, total, 'done')

        return jsonify({
            'status': 'success',
            'count': len(generated),
            'total': total,
            'files': generated
        })

    except Exception as e:
        update_progress(0, 0, 'error')
        return jsonify({'error': str(e)}), 500


@app.route('/upload', methods=['POST'])
def upload():
    """Upload and process a spreadsheet file"""
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)

        qr_data_list = extract_qr_data_from_spreadsheet(filepath)

        total = len(qr_data_list)
        update_progress(0, total, 'processing')

        generated = []
        for idx, item in enumerate(qr_data_list):
            update_progress(idx + 1, total, 'processing', item['name'])
            matrix = generate_qr_matrix(item['data'])
            filename = f"{item['name']}.3mf"
            generate_qr_3mf(matrix, filename=filename)
            generated.append({
                'filename': filename,
                'data_preview': item['data'][:50] + '...' if len(item['data']) > 50 else item['data']
            })

        update_progress(total, total, 'done')

        return jsonify({
            'status': 'success',
            'count': len(generated),
            'total': total,
            'files': generated
        })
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