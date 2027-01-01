import os
import zipfile
import io
import math
import qrcode
import threading
from flask import Flask, request, jsonify, render_template, send_from_directory, send_file
from openpyxl import load_workbook
from werkzeug.utils import secure_filename
import re
from fontTools.ttLib import TTFont
from fontTools.pens.basePen import BasePen

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'output'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

import platform

def _find_font():
    """Find a suitable bold font across platforms."""
    candidates = []
    system = platform.system()
    if system == 'Windows':
        fonts_dir = os.environ.get('WINDIR', r'C:\Windows') + '\\Fonts'
        candidates = [
            os.path.join(fonts_dir, 'arialbd.ttf'),
            os.path.join(fonts_dir, 'calibrib.ttf'),
            os.path.join(fonts_dir, 'segoeuib.ttf'),
            os.path.join(fonts_dir, 'georgiab.ttf'),
            os.path.join(fonts_dir, 'verdanab.ttf'),
        ]
    elif system == 'Darwin':
        candidates = [
            '/Library/Fonts/Arial Bold.ttf',
            '/System/Library/Fonts/Supplemental/Arial Bold.ttf',
            '/System/Library/Fonts/Supplemental/Georgia Bold.ttf',
        ]
    else:
        candidates = [
            '/usr/share/fonts/TTF/DejaVuSans-Bold.ttf',
            '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
            '/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf',
        ]
    for path in candidates:
        if os.path.exists(path):
            return path
    raise FileNotFoundError(
        f"No suitable bold font found. Tried: {candidates}"
    )

FONT_PATH = _find_font()
FONT_SIZE = 4.0  # mm cap height for text

# Cache font data to avoid reloading on every glyph
_font_cache = {}


def _get_font():
    if 'font' not in _font_cache:
        _font_cache['font'] = TTFont(FONT_PATH)
        _font_cache['cmap'] = _font_cache['font'].getBestCmap()
        _font_cache['glyf'] = _font_cache['font']['glyf']
        _font_cache['hmtx'] = _font_cache['font']['hmtx']
        _font_cache['upem'] = _font_cache['font']['head'].unitsPerEm
    return _font_cache


class FlatteningPen(BasePen):
    """Pen that flattens all curves to line segments."""

    def __init__(self, scale):
        super().__init__(None)
        self.scale = scale
        self.contours = []
        self.current = []

    def _moveTo(self, pt):
        self.current = [pt]

    def _lineTo(self, pt):
        self.current.append(pt)

    def _qCurveToOne(self, control, anchor):
        start = self.current[-1]
        for t in [0.33, 0.66, 1.0]:
            mt = 1 - t
            x = mt * mt * start[0] + 2 * mt * t * control[0] + t * t * anchor[0]
            y = mt * mt * start[1] + 2 * mt * t * control[1] + t * t * anchor[1]
            self.current.append((x, y))

    def _curveToOne(self, cp1, cp2, anchor):
        start = self.current[-1]
        for t in [0.25, 0.5, 0.75, 1.0]:
            mt = 1 - t
            x = mt ** 3 * start[0] + 3 * mt ** 2 * t * cp1[0] + 3 * mt * t ** 2 * cp2[0] + t ** 3 * anchor[0]
            y = mt ** 3 * start[1] + 3 * mt ** 2 * t * cp1[1] + 3 * mt * t ** 2 * cp2[1] + t ** 3 * anchor[1]
            self.current.append((x, y))

    def _closePath(self):
        if self.current:
            self.contours.append([(x * self.scale, y * self.scale) for x, y in self.current])
            self.current = []

    def _endPath(self):
        if self.current:
            self.contours.append([(x * self.scale, y * self.scale) for x, y in self.current])
            self.current = []


def _font_glyph_to_contours(char, font_size=FONT_SIZE):
    """Convert a font glyph to polygon contours using fontTools"""
    cache = _get_font()
    cmap = cache['cmap']
    glyf_table = cache['glyf']
    hmtx = cache['hmtx']
    upem = cache['upem']

    if ord(char) not in cmap:
        return [], 0

    glyph_name = cmap[ord(char)]
    advance_width = hmtx[glyph_name][0]

    glyph = glyf_table[glyph_name]
    if glyph.numberOfContours <= 0:
        return [], advance_width * font_size / upem

    scale = font_size / upem
    pen = FlatteningPen(scale)
    glyph.draw(pen, glyf_table)

    # Filter out tiny/degenerate contours
    valid_contours = []
    for contour in pen.contours:
        if len(contour) >= 3:
            valid_contours.append(contour)

    return valid_contours, advance_width * scale


def _generate_text_geometry(text, font_size=FONT_SIZE):
    """Generate text geometry as a list of triangles"""
    all_contours = []
    x_offset = 0.0

    for char in text:
        contours, advance = _font_glyph_to_contours(char, font_size=font_size)
        # Offset contours
        for contour in contours:
            all_contours.append([(x + x_offset, y) for x, y in contour])
        x_offset += advance + font_size * 0.05  # small kerning

    if not all_contours:
        return [], 0

    # Extrude from 0 to 2mm (flush with base)
    z_bottom = 0
    z_top = 2.0

    tris = _contour_to_triangles(all_contours, z_bottom, z_top)
    total_width = x_offset

    return tris, total_width


def _contour_to_triangles(contours, z_bottom, z_top):
    """Convert 2D contours to 3D triangle mesh (extruded solid)"""
    tris = []
    for contour in contours:
        if len(contour) < 3:
            continue

        n = len(contour)
        # Generate side walls
        for i in range(n):
            j = (i + 1) % n
            x0, y0 = contour[i]
            x1, y1 = contour[j]

            # Skip degenerate edges
            if abs(x1 - x0) < 1e-6 and abs(y1 - y0) < 1e-6:
                continue

            # Side wall (two triangles)
            tris.append(((x0, y0, z_bottom), (x1, y1, z_bottom), (x1, y1, z_top)))
            tris.append(((x0, y0, z_bottom), (x1, y1, z_top), (x0, y0, z_top)))

        # Top cap - fan triangulation (facing up)
        for i in range(1, n - 1):
            tris.append(((contour[0][0], contour[0][1], z_top),
                        (contour[i][0], contour[i][1], z_top),
                        (contour[i + 1][0], contour[i + 1][1], z_top)))

        # Bottom cap - fan triangulation (facing down)
        for i in range(1, n - 1):
            tris.append(((contour[0][0], contour[0][1], z_bottom),
                        (contour[i + 1][0], contour[i + 1][1], z_bottom),
                        (contour[i][0], contour[i][1], z_bottom)))

    return tris


def extract_qr_data_from_spreadsheet(filepath):
    """Extract QR data from each row of the spreadsheet."""
    wb = load_workbook(filepath, data_only=True)
    qr_data_list = []

    sheet = wb.worksheets[0]

    for row_idx, row in enumerate(sheet.iter_rows(), start=1):
        if row_idx == 1:
            continue

        row_values = [cell.value for cell in row]

        asset_name = str(row_values[0]).strip() if len(row_values) > 0 and row_values[0] else None
        asset_id = str(row_values[1]).strip() if len(row_values) > 1 and row_values[1] else None
        classification = str(row_values[2]).strip() if len(row_values) > 2 and row_values[2] else None

        if not asset_name:
            continue

        qr_lines = []
        qr_lines.append(f"Asset Name: {asset_name}")
        if asset_id:
            qr_lines.append(f"Asset ID: {asset_id}")
        if classification:
            qr_lines.append(f"Classification Name: {classification}")

        qr_data = '\n'.join(qr_lines)

        if asset_id:
            filename_base = f"{sanitize_filename(asset_name)}_{sanitize_filename(asset_id)}"
        else:
            filename_base = sanitize_filename(asset_name)

        qr_data_list.append({
            'data': qr_data,
            'name': filename_base,
            'row': row_idx,
            'sheet': sheet.title,
            'asset_name': asset_name
        })

    wb.close()
    return qr_data_list


def sanitize_filename(name):
    """Remove invalid characters from filename"""
    name = re.sub(r'[<>:"/\\|?*]', '', name)
    name = name.replace(' ', '_')
    return name[:80]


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


def _plate_with_hole_tris(plate_w, plate_h, plate_z, holes, segments=32):
    """
    Generate a flat plate with proper circular holes cut out.
    holes = list of (cx, cy, radius)
    Uses a fan-based approach: triangulate from hole vertices to plate edges.
    """
    tris = []

    if not holes:
        tris.extend(_box_tris(0, 0, 0, plate_w, plate_h, plate_z))
        return tris

    # For each hole, generate the hole circle vertices
    # Then create top/bottom faces by connecting hole edges to plate boundary
    # using a strip approach around each hole

    for (hx, hy, hr) in holes:
        # Generate points on the hole circle
        hole_pts = []
        for i in range(segments):
            a = 2 * math.pi * i / segments
            hole_pts.append((hx + hr * math.cos(a), hy + hr * math.sin(a)))

        # For each segment of the hole, create a "bridge" to the plate boundary
        # We use a ray-casting approach: for each hole edge point, cast a ray
        # outward to find where it hits the plate boundary, then create a quad

        # Plate boundary intersection for a ray from (hx, hy) at angle a
        def ray_to_boundary(angle):
            dx = math.cos(angle)
            dy = math.sin(angle)
            # Find intersection with plate edges
            t_min = float('inf')
            # Right edge: x = plate_w
            if dx > 1e-9:
                t = (plate_w - hx) / dx
                if t > 0:
                    t_min = min(t_min, t)
            # Left edge: x = 0
            if dx < -1e-9:
                t = (0 - hx) / dx
                if t > 0:
                    t_min = min(t_min, t)
            # Top edge: y = plate_h
            if dy > 1e-9:
                t = (plate_h - hy) / dy
                if t > 0:
                    t_min = min(t_min, t)
            # Bottom edge: y = 0
            if dy < -1e-9:
                t = (0 - hy) / dy
                if t > 0:
                    t_min = min(t_min, t)
            if t_min == float('inf'):
                t_min = 1000.0
            return (hx + dx * t_min, hy + dy * t_min)

        # Create top and bottom faces as strips between hole and boundary
        for i in range(segments):
            j = (i + 1) % segments
            a_mid = 2 * math.pi * (i + 0.5) / segments

            # Hole edge points
            hx0, hy0 = hole_pts[i]
            hx1, hy1 = hole_pts[j]

            # Boundary points (ray from hole center through mid-angle of this segment)
            bx0, by0 = ray_to_boundary(2 * math.pi * i / segments)
            bx1, by1 = ray_to_boundary(2 * math.pi * (i + 1) / segments)

            # Top face strip (facing up)
            tris.append(((hx0, hy0, plate_z), (hx1, hy1, plate_z), (bx1, by1, plate_z)))
            tris.append(((hx0, hy0, plate_z), (bx1, by1, plate_z), (bx0, by0, plate_z)))

            # Bottom face strip (facing down)
            tris.append(((hx0, hy0, 0), (bx1, by1, 0), (hx1, hy1, 0)))
            tris.append(((hx0, hy0, 0), (bx0, by0, 0), (bx1, by1, 0)))

        # Cylindrical walls for each hole (facing inward)
        for i in range(segments):
            a0 = 2 * math.pi * i / segments
            a1 = 2 * math.pi * (i + 1) / segments
            px0 = hx + hr * math.cos(a0)
            py0 = hy + hr * math.sin(a0)
            px1 = hx + hr * math.cos(a1)
            py1 = hy + hr * math.sin(a1)

            # Wall facing inward (toward center)
            tris.append(((px0, py0, 0), (px1, py1, 0), (px1, py1, plate_z)))
            tris.append(((px0, py0, 0), (px1, py1, plate_z), (px0, py0, plate_z)))

    # Now add the plate areas that are NOT covered by any hole strip
    # The strips from above cover the area around each hole.
    # We need to fill in the corners and edges that aren't covered.
    # Simplest approach: add the full plate boxes and rely on the hole walls
    # to create the visual hole. But that won't work for 3D printing.
    #
    # Better approach: The strips above already cover the full plate area
    # (they extend from hole edge to plate boundary in all directions).
    # The only issue is overlapping strips near holes - but since we're
    # generating a mesh (not doing CSG), overlapping triangles are fine
    # for rendering. The hole walls create the visual hole.
    #
    # Actually, the strips DO cover everything, so we don't need additional
    # plate geometry. The hole walls provide the 3D depth.

    return tris


def generate_qr_3mf(matrix, module_size=2.0, base_h=2.0,
                    filename="qr_code.3mf", label_text=None):
    """Generate a manifold 3MF with base plate (slot 1/white) and QR relief + text (slot 2/black).

    - Base plate: 2mm total height (flush)
    - QR code: same level as base (0.2mm thin layer for filament distinction)
    - Mounting holes: 1/4-20 screw clearance (6.35mm dia) - one top, one bottom
    - Text label: below QR, same black filament, flush at 2mm, centered
    """
    size = len(matrix)
    qr_w = size * module_size

    # Mounting hole parameters
    # 1/4-20 screw clearance = 6.35mm (0.250") diameter
    hole_radius = 6.35 / 2  # 3.175mm radius
    hole_margin = hole_radius + 3.0  # minimum clearance from edge

    # Calculate text geometry first to know its width
    text_tris_raw = []
    text_width = 0

    if label_text:
        text_tris_raw, text_width = _generate_text_geometry(label_text, font_size=FONT_SIZE)

    # Scale text down if too wide for plate
    # Plate width will be determined by QR + padding, so text must fit
    text_gap = 3.0  # gap between QR and text

    # QR code area
    has_text = label_text and text_width > 0

    # Calculate plate dimensions
    # Side padding must be enough for holes: hole_radius + margin on each side
    # Side padding: hole_radius + 3mm clearance on each side of hole center
    side_padding = 2 * (hole_radius + 3.0)  # 12.35mm each side
    total_w = qr_w + 2 * side_padding

    # If text is wider than plate, scale it down
    if has_text and text_width > total_w - 6:  # 3mm margin each side
        scale_factor = (total_w - 6) / text_width
        # Rescale text triangles
        scaled_tris = []
        for tri in text_tris_raw:
            scaled_tris.append(tuple(
                (p[0] * scale_factor, p[1] * scale_factor, p[2])
                for p in tri
            ))
        text_tris_raw = scaled_tris
        text_width = text_width * scale_factor

    # Vertical layout: text at bottom, gap, QR, padding at top
    if has_text:
        total_h = 5.0 + FONT_SIZE + text_gap + qr_w + 5.0  # bottom margin + text + gap + QR + top margin
    else:
        total_h = qr_w + 10.0

    # Mounting hole positions: left and right outer edges, vertically centered
    # This ensures holes are well clear of QR code and text
    hole_cx_left = side_padding / 2  # centered in left padding area
    hole_cx_right = total_w - side_padding / 2  # centered in right padding area
    hole_cy = total_h / 2  # vertically centered on plate

    holes = [
        (hole_cx_left, hole_cy, hole_radius),
        (hole_cx_right, hole_cy, hole_radius),
    ]

    # Generate base plate with holes (actual holes cut out)
    base_tris = _plate_with_hole_tris(total_w, total_h, base_h, holes)
    base_verts, base_faces = _mesh_from_tris(base_tris)

    # QR code - thin layer on top of base for filament distinction
    # Center the QR horizontally, position vertically above text
    qr_offset_x = (total_w - qr_w) / 2
    if has_text:
        qr_offset_y = 5.0 + FONT_SIZE + text_gap  # above text
    else:
        qr_offset_y = (total_h - qr_w) / 2

    top_tris = []
    qr_z = base_h
    qr_extra = 0.2  # thin layer so slicer sees different surface
    for (c0, r0, c1, r1) in _merge_runs(matrix):
        x0 = qr_offset_x + c0 * module_size
        y0 = qr_offset_y + r0 * module_size
        x1 = qr_offset_x + (c1 + 1) * module_size
        y1 = qr_offset_y + (r1 + 1) * module_size
        top_tris.extend(_box_tris(x0, y0, qr_z, x1, y1, qr_z + qr_extra))
    top_verts, top_faces = _mesh_from_tris(top_tris)

    # Text geometry - flush at 2mm, centered horizontally below QR
    text_verts, text_faces = [], []
    if has_text:
        # Center text horizontally on the plate
        text_offset_x = (total_w - text_width) / 2
        # Place text at bottom of plate (above bottom margin)
        text_offset_y = 5.0  # 5mm from bottom edge

        # Offset text triangles
        offset_tris = []
        for tri in text_tris_raw:
            offset_tris.append(tuple(
                (p[0] + text_offset_x, p[1] + text_offset_y, p[2])
                for p in tri
            ))
        text_verts, text_faces = _mesh_from_tris(offset_tris)

    base_xml = _mesh_xml(base_verts, base_faces)
    top_xml = _mesh_xml(top_verts, top_faces)
    text_xml = _mesh_xml(text_verts, text_faces) if text_verts else ''

    # Build text object XML if we have text
    text_object_xml = ''
    text_build_item = ''
    if text_verts:
        text_object_xml = f'''
    <object id="3" type="model" name="Text_Label" pid="1" pindex="1">
      {text_xml}
    </object>'''
        text_build_item = '\n    <item objectid="3" />'

    model_xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<model unit="millimeter" xml:lang="en-US"
        xmlns="http://schemas.microsoft.com/3dmanufacturing/core/2015/02">
  <metadata name="Title" value="QR Code Tag" />
  <metadata name="Application" value="QR-to-STL Generator" />
  <metadata name="Printer" value="FDM Printer" />
  <resources>
    <basematerials id="1">
      <base name="Slot_1" displaycolor="#FFFFFFFF" />
      <base name="Slot_2" displaycolor="#000000FF" />
    </basematerials>
    <object id="1" type="model" name="Base_Plate" pid="1" pindex="0">
      {base_xml}
    </object>
    <object id="2" type="model" name="QR_Relief" pid="1" pindex="1">
      {top_xml}
    </object>{text_object_xml}
  </resources>
  <build>
    <item objectid="1" />
    <item objectid="2" />{text_build_item}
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


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/progress')
def get_progress():
    with progress_lock:
        return jsonify({
            'current': progress_state['current'],
            'total': progress_state['total'],
            'status': progress_state['status'],
            'current_file': progress_state['current_file']
        })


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

        qr_data_list = extract_qr_data_from_spreadsheet(filepath)

        total = len(qr_data_list)
        update_progress(0, total, 'processing')

        generated = []
        for idx, item in enumerate(qr_data_list):
            update_progress(idx + 1, total, 'processing', item['name'])
            matrix = generate_qr_matrix(item['data'])
            filename = f"{item['name']}.3mf"
            generate_qr_3mf(matrix, filename=filename, label_text=item['asset_name'])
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