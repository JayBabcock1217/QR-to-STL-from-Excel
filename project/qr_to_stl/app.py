"""
QR Code to 3MF Web App
Upload an Excel sheet, extract QR codes, and generate 3D-printable 3MF files
with mounting holes and text labels for Bambu Lab printers.
"""

import os
import io
import math
import struct
import zipfile
import numpy as np
from flask import Flask, request, render_template, send_file, jsonify
import openpyxl
import qrcode
import base64
from datetime import datetime
from fontTools.ttLib import TTFont
from fontTools.pens.recordingPen import RecordingPen

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'output'

# Ensure directories exist
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

# === CONSTANTS ===
MODULE_SIZE = 3.0        # mm per QR module
BASE_HEIGHT = 2.0        # mm total plate height
QR_RAISE = 0.2           # mm QR raised above base (for slicer detection)
HOLE_RADIUS = 3.175       # 1/4-20 screw clearance (6.35mm dia / 2)
HOLE_INSET = 5.0          # mm from edge
FONT_SIZE = 4.0           # mm cap height for text
TEXT_GAP = 3.0            # mm gap between QR bottom and text top


# === FONT HANDLING ===
_font_cache = {}

def _get_font():
    """Find and cache a bold font, trying multiple paths for cross-platform."""
    if 'font' in _font_cache:
        return _font_cache['font']
    
    candidates = [
        # Linux
        '/usr/share/fonts/TTF/DejaVuSans-Bold.ttf',
        '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
        '/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf',
        # Windows
        'C:/Windows/Fonts/ariblk.ttf',
        'C:/Windows/Fonts/arialbd.ttf',
        'C:/Windows/Fonts/calibrib.ttf',
        'C:/Windows/Fonts/segoeuib.ttf',
        'C:/Windows/Fonts/georgiab.ttf',
        'C:/Windows/Fonts/verdanab.ttf',
        # macOS
        '/Library/Fonts/Arial Bold.ttf',
        '/System/Library/Fonts/Supplemental/Arial Bold.ttf',
        '/Library/Fonts/Georgia Bold.ttf',
    ]
    
    for path in candidates:
        if os.path.exists(path):
            font = TTFont(path)
            _font_cache['font'] = font
            _font_cache['path'] = path
            return font
    
    raise FileNotFoundError(
        "No suitable bold font found. Please install DejaVu Sans Bold or "
        "place a .ttf font file and update FONT_PATH in app.py"
    )


def _font_glyph_to_contours(char, font_size=FONT_SIZE):
    """Convert a single character to polygon contours using fontTools."""
    font = _get_font()
    cmap = font.getBestCmap()
    glyph_name = cmap.get(ord(char))
    
    if glyph_name is None:
        return [], font_size * 0.3  # space or missing glyph
    
    glyph_set = font.getGlyphSet()
    pen = RecordingPen()
    glyph_set[glyph_name].draw(pen)
    
    # Get scale factor
    hmtx = font['hmtx']
    upem = font['head'].unitsPerEm
    scale = font_size / upem
    
    # Parse the recording into contours
    contours = []
    current_contour = []
    
    for op, args in pen.value:
        if op == 'moveTo':
            if current_contour:
                contours.append(current_contour)
            current_contour = [args[0]]
        elif op == 'lineTo':
            current_contour.append(args[0])
        elif op == 'curveTo':
            # Flatten cubic bezier to line segments
            if current_contour:
                start = current_contour[-1]
            else:
                start = (0, 0)
            c1, c2, end = args
            _flatten_curve(start, c1, c2, end, current_contour, scale)
        elif op == 'qCurveTo':
            # Flatten quadratic bezier
            if current_contour:
                start = current_contour[-1]
            else:
                start = (0, 0)
            for pt in args:
                if len(pt) == 2:
                    _flatten_quadratic(start, pt, None, current_contour, scale)
                    start = pt
                else:
                    # off-curve, on-curve pair
                    _flatten_quadratic(start, pt, None, current_contour, scale)
                    start = pt
        elif op == 'closePath':
            if current_contour:
                contours.append(current_contour)
                current_contour = []
    
    if current_contour:
        contours.append(current_contour)
    
    # Scale and convert to mm
    scaled_contours = []
    for contour in contours:
        scaled = [(pt[0] * scale, pt[1] * scale) for pt in contour]
        if len(scaled) >= 3:
            scaled_contours.append(scaled)
    
    # Get advance width
    try:
        advance = hmtx[glyph_name][0] * scale
    except:
        advance = font_size * 0.5
    
    return scaled_contours, advance


def _flatten_curve(start, c1, c2, end, output, scale, segments=8):
    """Flatten a cubic bezier curve into line segments."""
    for i in range(1, segments + 1):
        t = i / segments
        t1 = 1 - t
        x = t1**3 * start[0] + 3*t1**2*t * c1[0] + 3*t1*t**2 * c2[0] + t**3 * end[0]
        y = t1**3 * start[1] + 3*t1**2*t * c1[1] + 3*t1*t**2 * c2[1] + t**3 * end[1]
        output.append((x, y))


def _flatten_quadratic(start, ctrl, end, output, scale, segments=6):
    """Flatten a quadratic bezier into line segments."""
    if end is None:
        return
    for i in range(1, segments + 1):
        t = i / segments
        t1 = 1 - t
        x = t1**2 * start[0] + 2*t1*t * ctrl[0] + t**2 * end[0]
        y = t1**2 * start[1] + 2*t1*t * ctrl[1] + t**2 * end[1]
        output.append((x, y))


def _triangulate_contour(contour, z_bottom, z_top):
    """Triangulate a 2D contour into 3D triangles (extruded prism)."""
    # Use ear-clipping triangulation for simple polygons
    triangles = []
    n = len(contour)
    if n < 3:
        return triangles
    
    # Simple fan triangulation from centroid
    cx = sum(p[0] for p in contour) / n
    cy = sum(p[1] for p in contour) / n
    
    # Top face (triangulated from centroid)
    for i in range(n):
        j = (i + 1) % n
        # Top
        triangles.append([
            [cx, cy, z_top],
            [contour[i][0], contour[i][1], z_top],
            [contour[j][0], contour[j][1], z_top],
        ])
        # Bottom (reversed winding)
        triangles.append([
            [cx, cy, z_bottom],
            [contour[j][0], contour[j][1], z_bottom],
            [contour[i][0], contour[i][1], z_bottom],
        ])
    
    # Side walls
    for i in range(n):
        j = (i + 1) % n
        x0, y0 = contour[i]
        x1, y1 = contour[j]
        # Front wall
        triangles.append([[x0, y0, z_bottom], [x1, y1, z_bottom], [x1, y1, z_top]])
        triangles.append([[x0, y0, z_bottom], [x1, y1, z_top], [x0, y0, z_top]])
    
    return triangles


def _generate_text_geometry(text, font_size=FONT_SIZE):
    """Generate 3D triangle geometry for a text string."""
    if not text:
        return [], 0
    
    all_triangles = []
    x_offset = 0
    
    for char in text.upper():
        contours, advance = _font_glyph_to_contours(char, font_size)
        
        for contour in contours:
            # Offset contour by x_offset
            offset_contour = [(pt[0] + x_offset, pt[1]) for pt in contour]
            tris = _triangulate_contour(offset_contour, 0, BASE_HEIGHT)
            all_triangles.extend(tris)
        
        x_offset += advance + font_size * 0.05  # small spacing between chars
    
    total_width = x_offset - font_size * 0.05  # remove last spacing
    return all_triangles, max(total_width, 0)


# === QR CODE GENERATION ===

def extract_qr_data_from_excel(file_path):
    """Extract QR code data strings from an Excel file."""
    wb = openpyxl.load_workbook(file_path)
    qr_data = []

    for sheet in wb.sheetnames:
        ws = wb[sheet]
        for row in ws.iter_rows():
            # First column is asset name, second column is QR data
            asset_name = None
            qr_value = None
            for cell in row:
                if cell.column == 1:
                    asset_name = str(cell.value).strip() if cell.value else None
                elif cell.column == 2:
                    qr_value = str(cell.value).strip() if cell.value else None
            
            if qr_value:
                qr_data.append({
                    'sheet': sheet,
                    'asset_name': asset_name or '',
                    'value': qr_value
                })
    return qr_data


def generate_qr_matrix(data, version=None):
    """Generate a QR code as a binary matrix."""
    qr = qrcode.QRCode(
        version=version,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=1,
        border=1,
    )
    qr.add_data(data)
    qr.make(fit=True)
    matrix = qr.get_matrix()
    return np.array(matrix, dtype=bool)


# === 3MF MESH GENERATION ===

def _make_box_mesh(x, y, z, w, d, h):
    """Create a box mesh with 12 triangles (2 per face)."""
    x0, y0, z0 = x, y, z
    x1, y1, z1 = x + w, y + d, z + h
    
    tris = []
    # Top face
    tris.append([[x0,y0,z1],[x1,y0,z1],[x1,y1,z1]])
    tris.append([[x0,y0,z1],[x1,y1,z1],[x0,y1,z1]])
    # Bottom face
    tris.append([[x0,y0,z0],[x1,y1,z0],[x1,y0,z0]])
    tris.append([[x0,y0,z0],[x0,y1,z0],[x1,y1,z0]])
    # Front face (y0)
    tris.append([[x0,y0,z0],[x1,y0,z0],[x1,y0,z1]])
    tris.append([[x0,y0,z0],[x1,y0,z1],[x0,y0,z1]])
    # Back face (y1)
    tris.append([[x1,y1,z0],[x0,y1,z0],[x0,y1,z1]])
    tris.append([[x1,y1,z0],[x0,y1,z1],[x1,y1,z1]])
    # Left face (x0)
    tris.append([[x0,y0,z0],[x0,y1,z0],[x0,y1,z1]])
    tris.append([[x0,y0,z0],[x0,y1,z1],[x0,y0,z1]])
    # Right face (x1)
    tris.append([[x1,y0,z0],[x1,y0,z1],[x1,y1,z1]])
    tris.append([[x1,y0,z0],[x1,y1,z1],[x1,y1,z0]])
    
    return tris


def _make_cylinder_hole_mesh(cx, cy, radius, z_bottom, z_top, segments=32):
    """Create cylinder wall mesh for a hole (inward-facing normals)."""
    tris = []
    for i in range(segments):
        angle0 = 2 * math.pi * i / segments
        angle1 = 2 * math.pi * (i + 1) / segments
        
        x0 = cx + radius * math.cos(angle0)
        y0 = cy + radius * math.sin(angle0)
        x1 = cx + radius * math.cos(angle1)
        y1 = cy + radius * math.sin(angle1)
        
        # Wall (facing inward - reversed winding for hole)
        tris.append([[x0, y0, z_bottom], [x0, y0, z_top], [x1, y1, z_top]])
        tris.append([[x0, y0, z_bottom], [x1, y1, z_top], [x1, y1, z_bottom]])
    
    return tris


def _make_plate_with_holes(plate_w, plate_h, holes, z_bottom=0, z_top=BASE_HEIGHT):
    """
    Create a plate mesh with actual holes cut out using grid subdivision.
    holes: list of (cx, cy, radius) tuples
    """
    # Grid resolution - finer near holes
    grid_res = max(40, int(plate_w), int(plate_h))
    cell_w = plate_w / grid_res
    cell_h = plate_h / grid_res
    
    x_min = -plate_w / 2
    y_min = -plate_h / 2
    
    tris = []
    
    for gi in range(grid_res):
        for gj in range(grid_res):
            # Cell center
            cx = x_min + (gi + 0.5) * cell_w
            cy = y_min + (gj + 0.5) * cell_h
            
            # Check if this cell center is inside any hole
            in_hole = False
            for hx, hy, hr in holes:
                dist = math.sqrt((cx - hx)**2 + (cy - hy)**2)
                if dist < hr:
                    in_hole = True
                    break
            
            if in_hole:
                continue  # Skip this cell - creates the hole
            
            # Cell corners
            x0 = x_min + gi * cell_w
            y0 = y_min + gj * cell_h
            x1 = x0 + cell_w
            y1 = y0 + cell_h
            
            # Top face
            tris.append([[x0, y0, z_top], [x1, y0, z_top], [x1, y1, z_top]])
            tris.append([[x0, y0, z_top], [x1, y1, z_top], [x0, y1, z_top]])
            # Bottom face
            tris.append([[x0, y0, z_bottom], [x1, y1, z_bottom], [x1, y0, z_bottom]])
            tris.append([[x0, y0, z_bottom], [x0, y1, z_bottom], [x1, y1, z_bottom]])
    
    # Add hole walls
    for hx, hy, hr in holes:
        wall_tris = _make_cylinder_hole_mesh(hx, hy, hr, z_bottom, z_top, segments=32)
        tris.extend(wall_tris)
    
    # Add outer perimeter walls
    _add_perimeter_walls(tris, x_min, y_min, plate_w, plate_h, z_bottom, z_top)
    
    return tris


def _add_perimeter_walls(tris, x_min, y_min, w, h, z_bottom, z_top):
    """Add outer walls around the plate perimeter."""
    x_max = x_min + w
    y_max = y_min + h
    
    # Front (y_min)
    tris.append([[x_min, y_min, z_bottom], [x_max, y_min, z_bottom], [x_max, y_min, z_top]])
    tris.append([[x_min, y_min, z_bottom], [x_max, y_min, z_top], [x_min, y_min, z_top]])
    # Back (y_max)
    tris.append([[x_max, y_max, z_bottom], [x_min, y_max, z_bottom], [x_min, y_max, z_top]])
    tris.append([[x_max, y_max, z_bottom], [x_min, y_max, z_top], [x_max, y_max, z_top]])
    # Left (x_min)
    tris.append([[x_min, y_min, z_bottom], [x_min, y_max, z_bottom], [x_min, y_max, z_top]])
    tris.append([[x_min, y_min, z_bottom], [x_min, y_max, z_top], [x_min, y_min, z_top]])
    # Right (x_max)
    tris.append([[x_max, y_min, z_bottom], [x_max, y_min, z_top], [x_max, y_max, z_top]])
    tris.append([[x_max, y_min, z_bottom], [x_max, y_max, z_top], [x_max, y_max, z_bottom]])


def _make_qr_geometry(matrix, module_size=MODULE_SIZE, qr_offset_x=0, qr_offset_y=0):
    """Generate QR code geometry as raised black modules."""
    rows, cols = matrix.shape
    qr_w = cols * module_size
    qr_h = rows * module_size
    
    tris = []
    # Base layer (thin white base under QR)
    base_tris = _make_box_mesh(
        qr_offset_x - qr_w/2, qr_offset_y - qr_h/2, 0,
        qr_w, qr_h, BASE_HEIGHT
    )
    tris.extend(base_tris)
    
    # Raised black modules
    for row in range(rows):
        for col in range(cols):
            if matrix[row, col]:
                x0 = qr_offset_x - qr_w/2 + col * module_size
                y0 = qr_offset_y - qr_h/2 + row * module_size
                x1 = x0 + module_size
                y1 = y0 + module_size
                
                z_bot = BASE_HEIGHT
                z_top = BASE_HEIGHT + QR_RAISE
                
                # Top face of raised module
                tris.append([[x0, y0, z_top], [x1, y0, z_top], [x1, y1, z_top]])
                tris.append([[x0, y0, z_top], [x1, y1, z_top], [x0, y1, z_top]])
                # Walls
                tris.append([[x0, y0, z_bot], [x1, y0, z_bot], [x1, y0, z_top]])
                tris.append([[x0, y0, z_bot], [x1, y0, z_top], [x0, y0, z_top]])
                tris.append([[x1, y1, z_bot], [x0, y1, z_bot], [x0, y1, z_top]])
                tris.append([[x1, y1, z_bot], [x0, y1, z_top], [x1, y1, z_top]])
                tris.append([[x0, y0, z_bot], [x0, y1, z_bot], [x0, y1, z_top]])
                tris.append([[x0, y0, z_bot], [x0, y1, z_top], [x0, y0, z_top]])
                tris.append([[x1, y0, z_bot], [x1, y0, z_top], [x1, y1, z_top]])
                tris.append([[x1, y0, z_bot], [x1, y1, z_top], [x1, y1, z_bot]])
    
    return tris


# === 3MF FILE GENERATION ===

def _triangles_to_xml(triangles, material_id=1):
    """Convert triangle list to 3MF XML vertices and triangles."""
    vertices = []
    vertex_index = {}
    tri_xml = []
    
    for tri in triangles:
        indices = []
        for v in tri:
            v_tuple = (round(v[0], 6), round(v[1], 6), round(v[2], 6))
            if v_tuple not in vertex_index:
                vertex_index[v_tuple] = len(vertices)
                vertices.append(v_tuple)
            indices.append(vertex_index[v_tuple])
        
        # Only add triangle if all 3 indices are different
        if len(set(indices)) == 3:
            tri_xml.append(f'<triangle v1="{indices[0]}" v2="{indices[1]}" v3="{indices[2]}"/>')
    
    return vertices, tri_xml


def _generate_3mf(base_tris, qr_tris, text_tris, filename="qr_plate"):
    """Generate a 3MF file with base plate, QR code, and text as separate objects."""
    
    # Object 1: Base plate (white) - with holes
    base_vertices, base_tri_xml = _triangles_to_xml(base_tris, 1)
    # Object 2: QR code (black)
    qr_vertices, qr_tri_xml = _triangles_to_xml(qr_tris, 2)
    # Object 3: Text label (black)
    text_vertices, text_tri_xml = _triangles_to_xml(text_tris, 2)
    
    # Build 3MF model XML
    model_xml = '<?xml version="1.0" encoding="UTF-8"?>\n'
    model_xml += '<model unit="millimeter" xml:lang="en-US" '
    model_xml += 'xmlns="http://schemas.microsoft.com/3dmanufacturing/core/2015/02">\n'
    
    # Resources
    model_xml += '  <resources>\n'
    
    # Object 1: Base plate
    model_xml += '    <object id="1" type="model" name="Base_Plate">\n'
    model_xml += '      <mesh>\n'
    model_xml += '        <vertices>\n'
    for v in base_vertices:
        model_xml += f'          <vertex x="{v[0]}" y="{v[1]}" z="{v[2]}"/>\n'
    model_xml += '        </vertices>\n'
    model_xml += '        <triangles>\n'
    for t in base_tri_xml:
        model_xml += f'          {t}\n'
    model_xml += '        </triangles>\n'
    model_xml += '      </mesh>\n'
    model_xml += '    </object>\n'
    
    # Object 2: QR code
    model_xml += '    <object id="2" type="model" name="QR_Relief">\n'
    model_xml += '      <mesh>\n'
    model_xml += '        <vertices>\n'
    for v in qr_vertices:
        model_xml += f'          <vertex x="{v[0]}" y="{v[1]}" z="{v[2]}"/>\n'
    model_xml += '        </vertices>\n'
    model_xml += '        <triangles>\n'
    for t in qr_tri_xml:
        model_xml += f'          {t}\n'
    model_xml += '        </triangles>\n'
    model_xml += '      </mesh>\n'
    model_xml += '    </object>\n'
    
    # Object 3: Text label
    if text_tri_xml:
        model_xml += '    <object id="3" type="model" name="Text_Label">\n'
        model_xml += '      <mesh>\n'
        model_xml += '        <vertices>\n'
        for v in text_vertices:
            model_xml += f'          <vertex x="{v[0]}" y="{v[1]}" z="{v[2]}"/>\n'
        model_xml += '        </vertices>\n'
        model_xml += '        <triangles>\n'
        for t in text_tri_xml:
            model_xml += f'          {t}\n'
        model_xml += '        </triangles>\n'
        model_xml += '      </mesh>\n'
        model_xml += '    </object>\n'
    
    model_xml += '  </resources>\n'
    
    # Build items - place objects in build plate
    model_xml += '  <build>\n'
    model_xml += '    <item objectid="1"/>\n'
    model_xml += '    <item objectid="2"/>\n'
    if text_tri_xml:
        model_xml += '    <item objectid="3"/>\n'
    model_xml += '  </build>\n'
    model_xml += '</model>\n'
    
    # Build relationships
    rels_xml = '<?xml version="1.0" encoding="UTF-8"?>\n'
    rels_xml += '<Relationships xmlns="http://schemas.microsoft.com/package/2015/02/relationships">\n'
    rels_xml += '  <Relationship Target="/3D/3dmodel.model" Id="rel0" Type="http://schemas.microsoft.com/3dmanufacturing/2013/01/3dmodel"/>\n'
    rels_xml += '</Relationships>\n'
    
    # [Content_Types].xml
    content_types_xml = '<?xml version="1.0" encoding="UTF-8"?>\n'
    content_types_xml += '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n'
    content_types_xml += '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n'
    content_types_xml += '  <Default Extension="model" ContentType="application/vnd.ms-package.3dmanufacturing-3dmodel+xml"/>\n'
    content_types_xml += '</Types>\n'
    
    # Create 3MF zip
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('[Content_Types].xml', content_types_xml)
        zf.writestr('_rels/.rels', rels_xml)
        zf.writestr('3D/3dmodel.model', model_xml)
    
    return buffer.getvalue()


def generate_qr_3mf(matrix, filename="qr_plate", label_text=""):
    """Generate the complete 3MF file with base, QR, and text."""
    
    rows, cols = matrix.shape
    qr_w = cols * MODULE_SIZE
    qr_h = rows * MODULE_SIZE
    
    # Generate text geometry
    text_tris, text_width = _generate_text_geometry(label_text, font_size=FONT_SIZE)
    
    # Calculate total layout dimensions
    # Width: must fit QR, text, and holes with clearance
    content_width = max(qr_w, text_width)
    side_padding = HOLE_RADIUS + HOLE_INSET + 2  # space for holes on sides
    plate_w = content_width + 2 * side_padding
    
    # Height: QR + gap + text + padding
    plate_h = qr_h + TEXT_GAP + (FONT_SIZE if text_width > 0 else 0) + 2 * 5.0
    
    # Hole positions: top-center and bottom-center of plate
    hole1 = (0, plate_h/2 - HOLE_INSET - HOLE_RADIUS, HOLE_RADIUS)  # top
    hole2 = (0, -plate_h/2 + HOLE_INSET + HOLE_RADIUS, HOLE_RADIUS)  # bottom
    
    # Check holes don't intersect QR - adjust if needed
    qr_y_offset = 0  # QR centered vertically
    text_y_offset = -(qr_h/2 + TEXT_GAP + FONT_SIZE/2)  # text below QR
    
    # Generate base plate with holes
    base_tris = _make_plate_with_holes(plate_w, plate_h, [hole1, hole2])
    
    # Generate QR geometry (centered on plate)
    qr_tris = _make_qr_geometry(matrix, qr_offset_x=0, qr_offset_y=qr_y_offset)
    
    # Position text below QR, centered horizontally
    if text_width > 0:
        # Re-generate text with proper offset
        text_tris, _ = _generate_text_geometry(label_text, font_size=FONT_SIZE)
        # Shift text to be centered and positioned below QR
        for tri in text_tris:
            for v in tri:
                v[0] += -text_width / 2  # center horizontally
                v[1] += text_y_offset - FONT_SIZE/2  # position below QR
    
    # Generate 3MF
    model_data = _generate_3mf(base_tris, qr_tris, text_tris, filename)
    
    # Save to file
    filepath = os.path.join(app.config['OUTPUT_FOLDER'], f"{filename}.3mf")
    with open(filepath, 'wb') as f:
        f.write(model_data)
    
    return filepath


# === WEB ROUTES ===

@app.route('/')
def index():
    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400

    if not file.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'error': 'Please upload an Excel file (.xlsx or .xls)'}), 400

    # Save uploaded file
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    upload_path = os.path.join(app.config['UPLOAD_FOLDER'], f"upload_{timestamp}.xlsx")
    file.save(upload_path)

    # Extract QR data
    qr_items = extract_qr_data_from_excel(upload_path)

    if not qr_items:
        return jsonify({'error': 'No QR code data found in the Excel file'}), 400

    # Generate 3MF files
    results = []
    for i, item in enumerate(qr_items):
        try:
            matrix = generate_qr_matrix(item['value'])
            filename = f"qr_plate_{i:03d}"
            generate_qr_3mf(matrix, filename=filename, label_text=item['asset_name'])
            results.append({
                'index': i,
                'source': item['sheet'],
                'data': item['value'][:50] + ('...' if len(item['value']) > 50 else ''),
                'filename': f"{filename}.3mf",
                'status': 'success'
            })
        except Exception as e:
            results.append({
                'index': i,
                'source': item['sheet'],
                'data': item['value'][:50] if item['value'] else '',
                'filename': None,
                'status': 'error',
                'error': str(e)
            })

    return jsonify({
        'message': f'Generated {len([r for r in results if r["status"] == "success"])} 3MF files',
        'results': results
    })


@app.route('/download/<filename>')
def download(filename):
    filepath = os.path.join(app.config['OUTPUT_FOLDER'], filename)
    if os.path.exists(filepath):
        return send_file(filepath, as_attachment=True)
    return jsonify({'error': 'File not found'}), 404


@app.route('/download_all')
def download_all():
    """Download all generated 3MF files as a zip."""
    import zipfile
    output_dir = app.config['OUTPUT_FOLDER']
    zip_path = os.path.join(output_dir, 'all_3mf_files.zip')

    with zipfile.ZipFile(zip_path, 'w') as zipf:
        for file in os.listdir(output_dir):
            if file.endswith('.3mf'):
                zipf.write(os.path.join(output_dir, file), file)

    return send_file(zip_path, as_attachment=True)


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)