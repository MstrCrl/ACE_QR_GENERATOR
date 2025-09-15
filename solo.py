import qrcode
from PIL import Image

def qr(last_name, first_name, id_number, year, filename="qr_code.png"):

    data = f"{last_name}, {first_name}, {id_number}, {year}"

    qr = qrcode.QRCode(
        version=1,
        error_correction=qrcode.constants.ERROR_CORRECT_H,  
        box_size=20, 
        border=4,
    )
    qr.add_data(data)
    qr.make(fit=True)

    img = qr.make_image(fill_color="black", back_color="white")

   
    img = img.convert("RGB")
    img.save(filename, "PNG")
    
#name dito tas run
qr("last_name", "first_name", "id_num", "year_level", "file_name.png")


