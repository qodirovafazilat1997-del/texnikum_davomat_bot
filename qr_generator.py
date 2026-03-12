import qrcode
import os

group_qr_tokens = {
    "1-25":"TOKEN12345",
    "2-25":"TOKEN23456",
    "3-25":"TOKEN34567",
}

qr_dir = "qr_codes"
if not os.path.exists(qr_dir):
    os.makedirs(qr_dir)

for group, token in group_qr_tokens.items():
    qr = qrcode.QRCode(
        version=1,
        box_size=10,
        border=4
    )
    qr.add_data(token)
    qr.make(fit=True)
    img = qr.make_image(fill="black", back_color="white")
    file_path = os.path.join(qr_dir, f"{group}.png")
    img.save(file_path)
    print(f"{group} uchun QR kod yaratildi: {file_path}")
