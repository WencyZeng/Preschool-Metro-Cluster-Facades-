import os
from PyPDF2 import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from io import BytesIO

import pandas as pd

excel_path = r"C:\Users\wzeng\OneDrive - Northrop Consulting Engineers\Documents\G code\Spatial_Recognition_WZ\Using-GitHub\replace_data.xlsx"
df = pd.read_excel(excel_path)
print(df.head())


def process_pdf_safely(input_pdf_path, output_pdf_path, overlay_text="Birrong Public School", address="132 Auburn Rd, Birrong NSW 2143"):
    """Process PDF with error handling for corrupted files"""

    if not os.path.exists(input_pdf_path):
        print(f"Input file not found: {input_pdf_path}")
        return False

    try:
        # Try to read the PDF
        reader = PdfReader(input_pdf_path)
        writer = PdfWriter()

        print(f"PDF has {len(reader.pages)} pages")

        # Create overlay for the first page with both overlay_text and address
        overlay_packet = BytesIO()
        can = canvas.Canvas(overlay_packet, pagesize=letter)

        # Draw overlay_text
        can.setFont("Helvetica", 20)
        can.setFillColorRGB(1, 1, 1)  # White background for overlay_text
        text_width = len(overlay_text) * 20 * 0.6
        can.rect(40, 690, text_width, 20, fill=1, stroke=0)
        can.setFillColorRGB(0, 0, 0)  # Black text
        can.drawString(40, 690, overlay_text)

        # Draw address below overlay_text
        can.setFont("Helvetica", 14)
        can.setFillColorRGB(1, 1, 1)  # White background for address
        address_width = len(address) * 12 * 0.6
        can.rect(40, 670, address_width, 14, fill=1, stroke=0)
        can.setFillColorRGB(58/255, 58/255, 58/255)  # Font color for address
        can.drawString(40, 665, address)

        can.save()
        overlay_packet.seek(0)
        overlay_pdf = PdfReader(overlay_packet)
        overlay_page = overlay_pdf.pages[0]

        # Create overlay for the second page with overlay_text
        overlay_packet2 = BytesIO()
        can2 = canvas.Canvas(overlay_packet2, pagesize=letter)

        # Draw overlay_text for page 1 (same as page 0)
        can2.setFont("Helvetica", 9)
        # Draw background rectangle behind overlay_text using RGB(255,242,223)
        # Convert RGB(255,242,223) to 0-1 scale: (1.0, 0.949, 0.874)
        text_width2 = len(overlay_text) * 9 * 0.6  # Approximate width for font size 9
        can2.setFillColorRGB(1.0, 0.949, 0.874)
        can2.rect(178, 633, text_width2 + 4, 12, fill=1, stroke=0)  # Slightly larger than text
        can2.setFillColorRGB(58/255, 58/255, 58/255)  # Font color for overlay_text
        can2.drawString(180, 635, overlay_text)
        can2.save()
        overlay_packet2.seek(0)
        overlay_pdf2 = PdfReader(overlay_packet2)
        overlay_page2 = overlay_pdf2.pages[0]

        # Process each page with error handling
        for page_num in range(len(reader.pages)):
            try:
                page = reader.pages[page_num]

                # Add overlay to first and second pages
                if page_num == 0:
                    try:
                        page.merge_page(overlay_page)
                        print(f"Added overlay to page {page_num + 1}")
                    except Exception as e:
                        print(f"Could not merge overlay on page {page_num + 1}: {e}")
                elif page_num == 1:
                    try:
                        page.merge_page(overlay_page2)
                        print(f"Added overlay to page {page_num + 1}")
                    except Exception as e:
                        print(f"Could not merge overlay on page {page_num + 1}: {e}")

                # Try to add the page to writer
                writer.add_page(page)
                print(f"Successfully added page {page_num + 1}")

            except Exception as e:
                print(f"Error processing page {page_num + 1}: {e}")
                # Skip this page if it's corrupted
                continue

        # Save the new PDF
        with open(output_pdf_path, "wb") as out_file:
            writer.write(out_file)

        print(f"Successfully created: {output_pdf_path}")
        return True

    except Exception as e:
        print(f"Error processing PDF: {e}")
        print("Trying alternative approach...")

        # Alternative approach: Create a simple PDF with just the text
        try:
            packet = BytesIO()
            can = canvas.Canvas(packet, pagesize=letter)
            can.setFont("Helvetica", 24)
            can.drawString(40, 650, overlay_text)
            can.save()
            packet.seek(0)

            with open(output_pdf_path, "wb") as out_file:
                out_file.write(packet.getvalue())

            print(f"Created simple PDF with text: {output_pdf_path}")
            return True

        except Exception as e2:
            print(f"Alternative approach also failed: {e2}")
            return False

# Define file path for input PDF
input_pdf_path = r"C:\Users\wzeng\OneDrive - Northrop Consulting Engineers\Documents\G code\Spatial_Recognition_WZ\Using-GitHub\PPS-EMER_FAC-RP-0001.pdf"

# Loop through each row in the Excel data
for idx, row in df.iterrows():
    overlay_text = str(row.iloc[0])  # 1st column
    address = str(row.iloc[1])       # 2nd column

    # Try to extract site code from overlay_text, or use a separate column if available
    # Here, let's assume the site code is in the 3rd column if present, else use overlay_text
    if len(row) > 2:
        site_code = str(row.iloc[2])
    else:
        # Fallback: try to extract a code from overlay_text (e.g., first word or all uppercase letters)
        import re
        match = re.search(r'\b([A-Z]{3,})\b', overlay_text)
        site_code = match.group(1) if match else overlay_text.replace(" ", "").upper()[:4]

    output_pdf_path = f"PPF-{site_code}_FAC-RP-0001.pdf"

    print(f"Processing PDF for row {idx+1}: overlay_text='{overlay_text}', address='{address}', site_code='{site_code}'")
    success = process_pdf_safely(input_pdf_path, output_pdf_path, overlay_text, address)

    if success:
        print(f"PDF processing completed successfully for {output_pdf_path}!")
    else:
        print(f"PDF processing failed for {output_pdf_path}. The file may be severely corrupted.")
