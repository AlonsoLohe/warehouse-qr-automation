"""
QR Code Generator for Warehouse Inventory System
=================================================
Generates a QR code for a warehouse component using data pulled
directly from an Excel cell via the xlwings/Excel integration.

Cell C3: the data to encode into the QR code (e.g. part ID)
Cell B3: the label text displayed below the QR code image

Dependencies:
    pip install qrcode matplotlib pillow
"""

import qrcode
import matplotlib.pyplot as plt

# Read data from Excel cells (requires xlwings or PyXLL integration)
data_qr = xl("C3")       # Part ID or unique identifier to encode
data_texto = xl("B3")    # Human-readable label shown below the QR code

# Generate QR code
qr = qrcode.QRCode(version=1, box_size=10, border=4)
qr.add_data(data_qr)
qr.make(fit=True)

# Render QR code image
img_qr = qr.make_image(fill_color="black", back_color="lightblue").convert("RGB")

# Display QR code with label below
fig, ax = plt.subplots(figsize=(4, 4.5))
ax.imshow(img_qr)
ax.axis("off")
ax.text(0.5, -0.05, data_texto, transform=ax.transAxes,
        ha="center", va="top", fontsize=12, color="black")
plt.tight_layout()
fig
