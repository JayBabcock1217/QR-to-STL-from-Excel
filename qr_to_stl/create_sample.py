"""
Create a sample Excel file for testing the QR to STL app.
"""
import openpyxl
import os

def create_sample_excel():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "QR Codes"
    
    # Header
    ws['A1'] = "Type"
    ws['B1'] = "Data"
    ws['C1'] = "Notes"
    
    # Sample QR code data
    samples = [
        ("URL", "https://www.example.com", "Company website"),
        ("URL", "https://github.com", "GitHub link"),
        ("WiFi", "WIFI:S:MyNetwork;T:WPA;P:password123;;", "WiFi credentials"),
        ("Text", "Hello World", "Simple text message"),
        ("URL", "https://www.wikipedia.org", "Wikipedia"),
        ("Contact", "BEGIN:VCARD\nVERSION:3.0\nN:Doe;John\nTEL:+1234567890\nEND:VCARD", "Contact card"),
        ("URL", "https://python.org", "Python website"),
        ("Text", "QR-3D-PRINT-2024", "Event code"),
    ]
    
    for i, (type_, data, notes) in enumerate(samples, start=2):
        ws[f'A{i}'] = type_
        ws[f'B{i}'] = data
        ws[f'C{i}'] = notes
    
    # Auto-adjust column widths
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 50
    ws.column_dimensions['C'].width = 25
    
    output_path = 'sample_qr_data.xlsx'
    wb.save(output_path)
    print(f"✅ Created sample Excel file: {output_path}")
    print(f"   Contains {len(samples)} QR code entries")
    return output_path

if __name__ == '__main__':
    os.makedirs(os.path.dirname('qr_to_stl/') or '.', exist_ok=True)
    create_sample_excel()