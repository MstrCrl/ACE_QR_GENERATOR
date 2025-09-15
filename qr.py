import pandas as pd
import qrcode
from PIL import Image
import os
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as OpenpyxlImage

def create_qr_code(last_name, first_name, id_number, year):
    data = f"{last_name}, {first_name}, {id_number}, {year}"
    qr = qrcode.QRCode(
        version=2,
        error_correction=qrcode.constants.ERROR_CORRECT_H,
        box_size=20,
        border=4,
    )
    qr.add_data(data)
    qr.make(fit=True)
    qr_image = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    return qr_image, data

def save_qr_as_file(qr_image, filename):
    qr_image.save(filename, format="PNG", dpi=(300, 300))
    return filename

def process_excel_with_qr_codes(input_excel_path, output_excel_path=None, save_images=True, images_folder="dabid", sheet_name=0):
    try:
        df = pd.read_excel(input_excel_path, sheet_name=sheet_name)
        print(f"Successfully loaded Excel file with {len(df)} rows")
        print(f"Available columns: {list(df.columns)}")
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return
    
    required_columns = ['last_name', 'first_name', 'year', 'id_number']
    column_mapping = {}
    
    for req_col in required_columns:
        found = False
        for actual_col in df.columns:
            actual_lower = actual_col.lower().strip()
            if req_col == 'last_name' and actual_lower in ['last_name', 'lastname', 'last name', 'surname']:
                column_mapping[req_col] = actual_col
                found = True
                break
            elif req_col == 'first_name' and actual_lower in ['first_name', 'firstname', 'first name', 'given_name', 'given name']:
                column_mapping[req_col] = actual_col
                found = True
                break
            elif req_col == 'year' and actual_lower in ['year', 'grade', 'level', 'class_year', 'year_level']:
                column_mapping[req_col] = actual_col
                found = True
                break
            elif req_col == 'id_number' and actual_lower in ['id_number', 'id number', 'student_id', 'student id', 'id', 'student_number', 'student number']:
                column_mapping[req_col] = actual_col
                found = True
                break
        if not found:
            print(f"Error: Required column '{req_col}' not found in Excel file")
            return
    
    print(f"Column mapping: {column_mapping}")
    
    if save_images:
        os.makedirs(images_folder, exist_ok=True)
    
    temp_qr_files = []
    print("Generating QR codes...")
    
    for index, row in df.iterrows():
        last_name = str(row[column_mapping['last_name']]).strip()
        first_name = str(row[column_mapping['first_name']]).strip()
        year = str(row[column_mapping['year']]).strip()
        id_number = str(row[column_mapping['id_number']]).strip()
        
        if any(val in ['nan', 'None', ''] for val in [last_name, first_name]):
            print(f"Skipping row {index + 1}: Missing essential data")
            temp_qr_files.append("")
            continue
        
        qr_image, qr_content = create_qr_code(last_name, first_name, id_number, year)
        
        if save_images:
            filename = f"{index+1}_{qr_content.replace(', ', '_')}.png"
            filename = "".join(c for c in filename if c.isalnum() or c in (' ', '-', '_', '.')).rstrip()
            filepath = os.path.join(images_folder, filename)
            save_qr_as_file(qr_image, filepath)
        
        temp_filename = f"temp_qr_{index}.png"
        temp_filepath = os.path.join(images_folder if save_images else "temp", temp_filename)
        if not save_images:
            os.makedirs("temp", exist_ok=True)
        save_qr_as_file(qr_image, temp_filepath)
        temp_qr_files.append(temp_filepath)
        
        print(f"Generated QR code {index + 1}/{len(df)}: {first_name} {last_name} ({id_number})")
    
    if output_excel_path is None:
        base_name = os.path.splitext(input_excel_path)[0]
        output_excel_path = f"{base_name}_with_qr.xlsx"
    
    try:
        with pd.ExcelWriter(output_excel_path, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Students', index=False)
        
        wb = load_workbook(output_excel_path)
        ws = wb['Students']
        
        qr_image_col = len(df.columns) + 1
        ws.cell(row=1, column=qr_image_col, value="QR_Code")
        
        col_letter = ws.cell(row=1, column=qr_image_col).column_letter
        ws.column_dimensions[col_letter].width = 40
        
        for index, temp_file in enumerate(temp_qr_files):
            if temp_file and os.path.exists(temp_file):
                try:
                    img = OpenpyxlImage(temp_file)
                    img.width = 250
                    img.height = 250
                    row_num = index + 2
                    ws.row_dimensions[row_num].height = 200
                    cell_position = f"{col_letter}{row_num}"
                    ws.add_image(img, cell_position)
                except Exception as e:
                    print(f"Warning: Could not insert image for row {index + 1}: {e}")
            else:
                print(f"⚠️ Skipped row {index} (no temp QR)")
        
        wb.save(output_excel_path)
        print(f"\n✅ Success! Updated Excel file saved to: {output_excel_path}")
        
        if not save_images:
            for temp_file in temp_qr_files:
                if temp_file and os.path.exists(temp_file):
                    try:
                        os.remove(temp_file)
                    except:
                        pass
            try:
                os.rmdir("temp")
            except:
                pass
        
        if save_images:
            print(f" QR code images also saved to folder: {images_folder}")
            
    except Exception as e:
        print(f"Error saving Excel file: {e}")
        return
    
    return df

if __name__ == "__main__":
    input_file = "2nd year missing.xlsx"
    df_with_qr = process_excel_with_qr_codes(
        input_excel_path=input_file,
        output_excel_path=None,
        save_images=True,
        images_folder="dabid",
        sheet_name=0
    )
    if df_with_qr is not None and len(df_with_qr) > 0:
        print(f"\nProcessed {len(df_with_qr)} students successfully!")
        print("QR codes have been added to the Excel file.")
