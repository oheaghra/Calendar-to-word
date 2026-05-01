import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import json
from datetime import datetime
import os

def parse_custom_fields(custom_str):
    """Extract inmate information from Custom Fields"""
    try:
        fixed = custom_str.replace("'", '"')
        data = json.loads(fixed)
        return {
            "BAR #": data.get("BAR #", ""),
            "Inmate Name": data.get("INMATE NAME", ""),
            "Inmate DOB": data.get("Inmate's DOB", ""),
            "Housing Location": data.get("INMATE HOUSING LOCATION:", "")
        }
    except:
        return {"BAR #": "", "Inmate Name": "", "Inmate DOB": "", "Housing Location": ""}


def create_word_table(tsv_path: str, output_filename: str = None):
    """
    Main function to convert TSV calendar export to formatted Word table
    """
    print(f"Reading file: {tsv_path}")
    
    # Read TSV file
    df = pd.read_csv(tsv_path, sep='\t')
    
    # Parse Custom Fields column
    custom_data = df['Custom Fields'].apply(parse_custom_fields)
    custom_df = pd.DataFrame(custom_data.tolist())
    
    # Combine data
    final_df = pd.concat([df.reset_index(drop=True), custom_df.reset_index(drop=True)], axis=1)
    
    # Create Word document
    doc = Document()
    
    # Title
    title = doc.add_heading('Calendar Booking Schedule', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Summary
    p = doc.add_paragraph()
    p.add_run(f"Generated on: {datetime.now().strftime('%B %d, %Y at %I:%M %p')}\n")
    p.add_run(f"Total Bookings: {len(final_df)}")
    
    doc.add_paragraph()  # spacing
    
    # Create Table
    table = doc.add_table(rows=1, cols=8)
    table.style = 'Table Grid'
    
    headers = [
        "Date", 
        "Time", 
        "Customer Name", 
        "Staff Name", 
        "Service Location", 
        "Inmate Name", 
        "BAR #", 
        "Housing Location"
    ]
    
    # Add headers
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        cell = hdr_cells[i]
        cell.text = header
        paragraph = cell.paragraphs[0]
        run = paragraph.runs[0]
        run.bold = True
        run.font.size = Pt(11)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Add data rows
    for _, row in final_df.iterrows():
        row_cells = table.add_row().cells
        row_cells[0].text = str(row.get('Date', ''))
        row_cells[1].text = str(row.get('Time', ''))
        row_cells[2].text = str(row.get('Customer Name', ''))
        row_cells[3].text = str(row.get('Staff Name', ''))
        row_cells[4].text = str(row.get('Service Location', ''))
        row_cells[5].text = str(row.get('Inmate Name', ''))
        row_cells[6].text = str(row.get('BAR #', ''))
        row_cells[7].text = str(row.get('Housing Location', ''))
    
    # Adjust column widths
    column_widths = [1.0, 0.9, 1.8, 1.6, 1.5, 2.0, 1.1, 1.2]
    for i, width in enumerate(column_widths):
        for cell in table.columns[i].cells:
            cell.width = Inches(width)
    
    # Save file
    if output_filename is None:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        output_filename = f"calendar_schedule_{timestamp}.docx"
    
    output_path = os.path.join("output", output_filename)
    os.makedirs("output", exist_ok=True)
    
    doc.save(output_path)
    print(f"✅ Success! Word document saved to: {output_path}")
    
    return output_path


# For running directly
if __name__ == "__main__":
    # Change this filename to match your actual file
    input_file = "input/calendar_export.tsv"
    
    if os.path.exists(input_file):
        create_word_table(input_file)
    else:
        print(f"❌ File not found: {input_file}")
        print("Please place your .tsv file inside the 'input' folder and name it 'calendar_export.tsv'")