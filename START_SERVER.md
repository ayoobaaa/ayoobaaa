# Property Dashboard — Server Setup

## One-time setup (run once)
```bash
pip install flask flask-cors openpyxl pdfplumber watchdog
```

## Start the server (run each time)
```bash
python property_server.py
```
Server runs at http://localhost:5000

## Then open the dashboard
Open `Property_Dashboard.html` in your browser.
The website will automatically connect to the server.

## What the server does
- Reads/writes rent payments directly to Master_Property_Dashboard.xlsx
- Auto-detects new EWA PDFs added to the الكهرباء folder
- Processes new bills and adds them to the Excel EWA Data sheet
- All changes made on the website save instantly to Excel

## EWA Auto-update
When you download a new monthly EWA bill PDF, just drop it into the
correct year/month folder inside الكهرباء — the server picks it up
automatically within seconds and updates both the website and Excel.
