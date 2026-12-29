"""
Test script to verify the QR to STL conversion works correctly.
"""
import sys
import os
sys.path.insert(0, os.path.dirname(__file__))

import qrcode
import struct
import numpy as np

def generate_qr_matrix(data):
    """Generate a QR code and return its matrix."""
    qr = qrcode.QRCode(version=None, error_correction=qrcode.constants.ERROR_CORRECT_L)
    qr.add_data(data)
    qr.make(fit=True)
    return qr.get_matrix()


def matrix_to_stl(matrix, module_size=2.0, height=3.0, base_height=1.0):
    """Convert a QR code matrix to binary STL data."""
    rows = len(matrix)
    cols = len(matrix[0]) if rows > 0 else 0
    
    triangles = []
    
    base_w = cols * module_size
    base_d = rows * module_size
    half_w = base_w / 2.0
    half_d = base_d / 2.0
    
    top_z = base_height
    raised_top_z = base_height + height
    
    def add_quad(p1, p2, p3, p4):
        triangles.append((p1, p2, p3))
        triangles.append((p1, p3, p4))
    
    def add_cube(x1, y1, z1, x2, y2, z2):
        add_quad((x1, y1, z2), (x2, y1, z2), (x2, y2, z2), (x1, y2, z2))
        add_quad((x1, y1, z1), (x1, y2, z1), (x2, y2, z1), (x2, y1, z1))
        add_quad((x1, y1, z1), (x2, y1, z1), (x2, y1, z2), (x1, y1, z2))
        add_quad((x1, y2, z1), (x1, y2, z2), (x2, y2, z2), (x2, y2, z1))
        add_quad((x1, y1, z1), (x1, y1, z2), (x1, y2, z2), (x1, y2, z1))
        add_quad((x2, y1, z1), (x2, y2, z1), (x2, y2, z2), (x2, y1, z2))
    
    # Base plate
    add_cube(-half_w, -half_d, 0, half_w, half_d, base_height)
    
    # Raised modules for black squares
    for row_idx, row in enumerate(matrix):
        for col_idx, cell in enumerate(row):
            if cell:
                x1 = col_idx * module_size - half_w
                y1 = row_idx * module_size - half_d
                x2 = x1 + module_size
                y2 = y1 + module_size
                add_cube(x1, y1, top_z, x2, y2, raised_top_z)
    
    # Build binary STL
    stl_data = b'\x00' * 80
    stl_data += struct.pack('<I', len(triangles))
    
    for tri in triangles:
        p1, p2, p3 = tri
        v1 = np.array([p2[0] - p1[0], p2[1] - p1[1], p2[2] - p1[2]])
        v2 = np.array([p3[0] - p1[0], p3[1] - p1[1], p3[2] - p1[2]])
        normal = np.cross(v1, v2)
        norm_len = np.linalg.norm(normal)
        if norm_len > 0:
            normal = normal / norm_len
        else:
            normal = np.array([0, 0, 1])
        
        stl_data += struct.pack('<3f', *normal)
        stl_data += struct.pack('<3f', *p1)
        stl_data += struct.pack('<3f', *p2)
        stl_data += struct.pack('<3f', *p3)
        stl_data += struct.pack('<H', 0)
    
    return stl_data


def test_generation():
    """Test QR to STL generation."""
    test_data = "https://www.example.com"
    
    print("Testing QR Code to STL generation...")
    print(f"  Input data: {test_data}")
    
    # Generate QR matrix
    matrix = generate_qr_matrix(test_data)
    print(f"  QR matrix size: {len(matrix)}x{len(matrix[0])}")
    
    # Count black modules
    black_count = sum(sum(1 for cell in row if cell) for row in matrix)
    print(f"  Black modules: {black_count}")
    
    # Generate STL
    stl_content = matrix_to_stl(matrix)
    print(f"  STL file size: {len(stl_content)} bytes ({len(stl_content)/1024:.1f} KB)")
    
    # Verify STL header
    assert stl_content[:80] == b'\x00' * 80, "STL header invalid"
    num_triangles = struct.unpack('<I', stl_content[80:84])[0]
    print(f"  Triangle count: {num_triangles}")
    
    # Expected size: 80 (header) + 4 (count) + num_triangles * 50
    expected_size = 80 + 4 + num_triangles * 50
    assert len(stl_content) == expected_size, f"STL size mismatch: {len(stl_content)} vs {expected_size}"
    
    # Save test file
    os.makedirs('output', exist_ok=True)
    output_path = 'output/test_qr.stl'
    with open(output_path, 'wb') as f:
        f.write(stl_content)
    print(f"  ✅ Test STL saved to: {output_path}")
    
    # Test multiple QR codes
    test_urls = [
        "https://github.com",
        "Hello World",
        "WIFI:S:TestNetwork;T:WPA;P:pass123;;",
    ]
    
    print("\nTesting multiple QR codes...")
    for i, url in enumerate(test_urls):
        matrix = generate_qr_matrix(url)
        stl = matrix_to_stl(matrix)
        filename = f"output/test_qr_{i+1}.stl"
        with open(filename, 'wb') as f:
            f.write(stl)
        print(f"  ✅ {filename} ({len(stl)/1024:.1f} KB) - data: {url[:40]}")
    
    print("\n✅ All tests passed!")


if __name__ == '__main__':
    test_generation()