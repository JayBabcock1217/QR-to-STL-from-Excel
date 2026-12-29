#!/bin/bash
# Run this on your CachyOS desktop to create the entire project
# Usage: bash setup_all.sh

cd ~/qr_to_stl 2>/dev/null || mkdir -p ~/qr_to_stl && cd ~/qr_to_stl
mkdir -p templates output uploads

cat > requirements.txt << 'EOF'
flask>=2.3.0
openpyxl>=3.1.0
qrcode>=7.4.0
numpy>=1.24.0
Pillow>=9.5.0
EOF

echo "✅ requirements.txt created"
echo ""
echo "Now paste app.py and templates/index.html from the chat into this folder."
echo ""
echo "Then run:"
echo "  pip install -r requirements.txt"
echo "  python app.py"