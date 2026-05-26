# Warehouse QR Inventory Automation — BENTELER Automotive

A Python + Excel VBA automation system designed and deployed in the die warehouse at BENTELER Automotive (Puebla, México). Each warehouse component (punches, buttons, nitrogen gas spring cylinders) is assigned a unique QR code. Operators scan the code when taking a part and the master inventory sheet updates instantly — eliminating manual entry errors and providing a full timestamped audit trail.

> ⚠️ This repository contains a **demo version** with fictional data. The original system was deployed on internal BENTELER infrastructure and is not included for confidentiality reasons.

---

## How It Works

```
Component gets a unique QR code (generated via Python)
        ↓
Operator scans QR code with USB barcode scanner
        ↓
Excel VBA macro reads the scan input
        ↓
Inventory quantity updates in real time
        ↓
Timestamped history log records: item name · quantity · date/time
```

---

## Features

- **QR code generation** — Python script reads part ID and label directly from Excel cells and renders a styled QR code with component name below
- **Instant inventory update** — VBA macro triggers on scan, decrements stock count for the matching part automatically
- **Audit history log** — every scan is recorded with item name, quantity taken, and timestamp
- **Zero manual input** — operator only needs to scan; no typing required
- **Low cost** — built entirely on Excel + Python, deployable on any standard office PC

---

## Tech Stack

| Tool | Role |
|---|---|
| Python (`qrcode`, `matplotlib`) | QR code generation embedded in Excel |
| Excel VBA Macros | Inventory update logic and history logging |
| USB Barcode Scanner | Hardware input — reads QR codes as keyboard input |
| Excel `.xlsm` | Main database — inventory quantities and history |

---

## QR Code Generator

The Python script (`python/qr_generator.py`) runs inside Excel via Python integration and reads directly from the spreadsheet:

- **Cell C3** → data encoded into the QR code (unique part ID)
- **Cell B3** → label displayed below the QR image (part name)

```python
# Generate QR code from Excel cell data
data_qr = xl("C3")      # Part ID to encode
data_texto = xl("B3")   # Label shown below QR image

qr = qrcode.QRCode(version=1, box_size=10, border=4)
qr.add_data(data_qr)
qr.make(fit=True)
```

**Dependencies:**
```bash
pip install qrcode matplotlib pillow
```

---

## Demo File

The `demo/warehouse_demo.xlsm` file contains:
- A sample inventory sheet with fictional components
- The VBA macro logic for scan-triggered updates
- The timestamped history log
- Embedded Python QR generator

To run the demo, open the file in Excel (Windows), enable macros, and scan any QR code from the `images/` folder or generate new ones using the Python script.

---

## Screenshots

| Inventory Sheet | QR Code Example |
|---|---|
| ![](images/photo1.png) | ![](images/photo2.png) |

---

## Files

```
warehouse-qr-automation/
├── demo/
│   └── warehouse_demo.xlsm       # Demo Excel file with VBA + Python
├── vba/
│   └── inventory_macros.bas      # Exported VBA macro code
├── python/
│   └── qr_generator.py           # Standalone QR generation script
├── images/
│   ├── photo1.png
│   └── photo2.png
└── README.md
```

---

## Context

This system was developed during an automation internship at **BENTELER Automotive** (Puebla, México, 2026) as part of a die warehouse digitalization initiative. Prior to implementation, warehouse records were maintained manually in Excel with frequent inaccuracies. The QR-based system reduced data entry errors and provided traceability for spare parts management on an active automotive stamping line.

---

## Author

**Alonso Lopez Hernandez** — Mechatronics Engineer  
[LinkedIn](https://www.linkedin.com/in/alonso-lópez-hernández-10335716a) · [GitHub](https://github.com/AlonsoLohe)
