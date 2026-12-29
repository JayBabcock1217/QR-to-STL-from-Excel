# Setup Instructions

## On your CachyOS desktop, run these commands:

```bash
mkdir -p ~/qr_to_stl/templates
mkdir -p ~/qr_to_stl/output
cd ~/qr_to_stl
```

Then create each file using the contents provided in the chat.

## After creating files:

```bash
pip install -r requirements.txt
python app.py
```

Open browser to http://localhost:5000

## To push to GitHub:

```bash
cd ~/qr_to_stl
git init
git add .
git commit -m "Initial commit: QR to STL web app"
git remote add origin https://github.com/JayBabcock1217/QR-to-STL-from-Excel.git
git push -u origin main
```