import pandas as pd
import qrcode
from PIL import Image
import io
import base64
import os
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.utils.dataframe import dataframe_to_rows

def create_qr_code(last_name, first_name, year, id_number):
    """
    Create a QR code containing student information in comma-separated format
    """
    # Format the data string as comma-separated values
    data = f"{last_name}, {first_name}, {year}, {id_number}"
    
    # Create QR code instance
    qr = qrcode.QRCode(
        version=1,  # Controls the size of the QR code
        error_correction=qrcode.constants.ERROR_CORRECT_L,
        box_size=10,
        border=4,
    )
    
    # Add data to QR code
    qr.add_data(data)
    qr.make(fit=True)
    
    # Create QR code image
    qr_image = qr.make_image(fill_color="black", back_color="white")
    
    return qr_image

def save_qr_as_file(qr_image, filename):
    """
    Save QR code as a separate image file
    """
    qr_image.save(filename)
    return filename

def process_excel_with_qr_codes(input_excel_path, output_excel_path=None, save_images=True, images_folder="qr_codes", sheet_name=0):
    """
    Process Excel file and add QR codes
    
    Parameters:
    - input_excel_path: Path to input Excel file
    - output_excel_path: Path for output Excel (if None, will use input path with '_with_qr' suffix)
    - save_images: Whether to save QR code images as separate files
    - images_folder: Folder to save QR code images
    - sheet_name: Sheet name or index to process (default: 0 for first sheet)
    """
    
    # Read the Excel file
    try:
        df = pd.read_excel(input_excel_path, sheet_name=sheet_name)
        print(f"Successfully loaded Excel file with {len(df)} rows")
        print(f"Available columns: {list(df.columns)}")
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return
    
    # Check if required columns exist
    required_columns = ['last_name', 'first_name', 'year', 'id_number']
    
    # Check for column variations (case insensitive and exact matching)
    column_mapping = {}
    
    for req_col in required_columns:
        found = False
        for actual_col in df.columns:
            actual_lower = actual_col.lower().strip()
            
            # Define exact matches for each required column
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
            print(f"Available columns: {list(df.columns)}")
            print(f"Please ensure your Excel file has columns for: Last Name, First Name, Year, ID Number")
            return
    
    print(f"Column mapping: {column_mapping}")
    
    # Create images folder if saving images
    if save_images:
        os.makedirs(images_folder, exist_ok=True)
    
    # Generate QR codes
    temp_qr_files = []  # To store temporary QR files for Excel insertion
    
    print("Generating QR codes...")
    for index, row in df.iterrows():
        # Extract data using the mapped column names
        last_name = str(row[column_mapping['last_name']]).strip()
        first_name = str(row[column_mapping['first_name']]).strip()
        year = str(row[column_mapping['year']]).strip()
        id_number = str(row[column_mapping['id_number']]).strip()
        
        # Skip rows with empty essential data
        if any(val in ['nan', 'None', ''] for val in [last_name, first_name]):
            print(f"Skipping row {index + 1}: Missing essential data")
            temp_qr_files.append("")
            continue
        
        # Create QR code
        qr_image = create_qr_code(last_name, first_name, year, id_number)
        
        # Save as separate image file if requested
        if save_images:
            filename = f"{last_name}_{first_name}_{year}_{id_number}_qr.png"
            # Clean filename of invalid characters
            filename = "".join(c for c in filename if c.isalnum() or c in (' ', '-', '_', '.')).rstrip()
            filepath = os.path.join(images_folder, filename)
            save_qr_as_file(qr_image, filepath)
        
        # Create temporary file for Excel insertion
        temp_filename = f"temp_qr_{index}.png"
        temp_filepath = os.path.join(images_folder if save_images else "temp", temp_filename)
        if not save_images:
            os.makedirs("temp", exist_ok=True)
        save_qr_as_file(qr_image, temp_filepath)
        temp_qr_files.append(temp_filepath)
        
        print(f"Generated QR code {index + 1}/{len(df)}: {first_name} {last_name} ({id_number})")
    
    # No additional columns added to dataframe - just the original data
    
    # Set output path
    if output_excel_path is None:
        base_name = os.path.splitext(input_excel_path)[0]
        output_excel_path = f"{base_name}_with_qr.xlsx"
    
    # Create Excel file with QR code images embedded
    try:
        # First, save the dataframe to Excel
        with pd.ExcelWriter(output_excel_path, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Students', index=False)
        
        # Now open the workbook to add images
        wb = load_workbook(output_excel_path)
        ws = wb['Students']
        
        # Find the QR code column (add new column for QR images only)
        qr_image_col = len(df.columns) + 1  # Next available column
        ws.cell(row=1, column=qr_image_col, value="QR_Code")
        
        # Set column width for QR codes
        col_letter = ws.cell(row=1, column=qr_image_col).column_letter
        ws.column_dimensions[col_letter].width = 20
        
        # Insert QR code images
        for index, temp_file in enumerate(temp_qr_files):
            if temp_file and os.path.exists(temp_file):
                try:
                    # Create openpyxl image object
                    img = OpenpyxlImage(temp_file)
                    
                    # Resize image to fit in cell (approximately 100x100 pixels)
                    img.width = 80
                    img.height = 80
                    
                    # Calculate cell position (row starts from 2, as row 1 is header)
                    row_num = index + 2
                    ws.row_dimensions[row_num].height = 60  # Set row height
                    
                    # Add image to cell
                    cell_position = f"{col_letter}{row_num}"
                    ws.add_image(img, cell_position)
                    
                except Exception as e:
                    print(f"Warning: Could not insert image for row {index + 1}: {e}")
        
        # Save the workbook
        wb.save(output_excel_path)
        print(f"\nSuccess! Updated Excel file saved to: {output_excel_path}")
        
        # Clean up temporary files if not saving images permanently
        if not save_images:
            for temp_file in temp_qr_files:
                if temp_file and os.path.exists(temp_file):
                    try:
                        os.remove(temp_file)
                    except:
                        pass
            # Remove temp directory if empty
            try:
                os.rmdir("temp")
            except:
                pass
        
        if save_images:
            print(f"QR code images also saved to folder: {images_folder}")
            
    except Exception as e:
        print(f"Error saving Excel file: {e}")
        return
    
    return df

# Example usage
if __name__ == "__main__":
    # Replace with the path to your Excel file
    input_file = "excel.xlsx"  # Change this to your Excel file name
    
    # Process the Excel file and generate QR codes
    df_with_qr = process_excel_with_qr_codes(
        input_excel_path=input_file,
        output_excel_path=None,  # Will auto-generate output filename
        save_images=True,        # Set to False if you don't want separate image files
        images_folder="qr_codes", # Folder name for QR code images
        sheet_name=0             # Use first sheet, or specify sheet name as string
    )
    
    # Optional: Show completion message
    if df_with_qr is not None and len(df_with_qr) > 0:
        print(f"\nProcessed {len(df_with_qr)} students successfully!")
        print("QR codes have been added to the Excel file.")

# Required installations:
# pip install pandas qrcode[pil] pillow openpyxl