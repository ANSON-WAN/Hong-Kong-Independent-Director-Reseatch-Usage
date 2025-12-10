"""Excel file generation from extracted data"""
import os
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime
from config import get_output_dir
from pathlib import Path

def _apply_header_formatting(worksheet, header_row=1):
    """Apply formatting to header row"""
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    for cell in worksheet[header_row]:
        if cell.value:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = alignment

def _apply_data_formatting(worksheet):
    """Apply formatting to data rows"""
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

def _set_column_widths(worksheet, column_widths):
    """Set column widths"""
    for col_idx, width in column_widths.items():
        worksheet.column_dimensions[col_idx].width = width

def update_excel_with_data(ai_data, pdf_filename=None, output_dir=None, create_individual=False, consolidated_workbook=None):
    """
    Update Excel with AI-extracted data in structured format
    
    Args:
        ai_data: Extracted data from AI
        pdf_filename: Source PDF filename
        output_dir: Output directory path
        create_individual: If True, create individual file; if False, only add to consolidated
        consolidated_workbook: Path to consolidated Excel file for batch processing
    
    Returns:
        Tuple of (individual_file_path, consolidated_file_path)
    """
    if output_dir is None:
        output_dir = get_output_dir()
    
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    
    # Define column headers matching your template
    headers = [
        "PDF Filename",
        "Stock Code",
        "Company Name",
        "Board Size",
        "Number of Females",
        "Number of INEDs",
        "Extracted Pages",
        "Name",
        "Gender",
        "Age",
        "Education",
        "Professional Qualifications",
        "Salary & Allowance*",
        "Currency",
        "Comments for Adjustment",
        "Salary & Allowance* (In HKD)",
        "Share-based Compensation",
        "Currency",
        "Share-based Compensation (in HKD)",
        "Other Compensation",
        "Currency",
        "Remark",
        "Other Compensation (in HKD)",
        "Female Representation",
        "% of INEDs"
    ]
    
    # Get company-level information
    pdf_file = pdf_filename if pdf_filename else "Not specified"
    stock_code = ai_data.get('stock_code', 'Not specified')
    company_name_val = ai_data.get('company_name', 'Not specified')
    board_size = ai_data.get('board_size', 'Not specified')
    num_females = ai_data.get('number_of_females', 'Not specified')
    num_ineds = ai_data.get('number_of_ineds', 'Not specified')
    extracted_pages = ai_data.get('extracted_page_numbers', [])
    
    # Format extracted pages as string
    if isinstance(extracted_pages, list) and extracted_pages:
        if isinstance(extracted_pages[0], list):
            # Multiple groups of pages
            pages_str = ", ".join([f"{group[0]}-{group[-1]}" if len(group) > 1 else str(group[0]) for group in extracted_pages])
        else:
            # Single group of pages
            if len(extracted_pages) > 1:
                pages_str = f"{extracted_pages[0]}-{extracted_pages[-1]}"
            else:
                pages_str = str(extracted_pages[0]) if extracted_pages else "Not specified"
    else:
        pages_str = "Not specified"
    
    # Calculate percentages
    female_percentage = ""
    ined_percentage = ""
    try:
        if board_size != 'Not specified' and num_females != 'Not specified':
            female_pct = (int(num_females) / int(board_size)) * 100
            female_percentage = f"{female_pct:.0f}%"
        if board_size != 'Not specified' and num_ineds != 'Not specified':
            ined_pct = (int(num_ineds) / int(board_size)) * 100
            ined_percentage = f"{ined_pct:.0f}%"
    except (ValueError, TypeError):
        pass
    
    # Prepare director rows data
    directors_rows = []
    directors = ai_data.get('directors', [])
    
    for director in directors:
        row_data = {
            'PDF Filename': pdf_file,
            'Stock Code': stock_code,
            'Company Name': company_name_val,
            'Board Size': board_size,
            'Number of Females': num_females,
            'Number of INEDs': num_ineds,
            'Extracted Pages': pages_str,
            'Name': director.get('name', 'Not specified'),
            'Gender': director.get('gender', 'Not specified'),
            'Age': director.get('age', 'Not specified'),
            'Education': director.get('education', 'Not specified'),
            'Professional Qualifications': director.get('professional_qualifications', 'Not specified'),
            'Salary & Allowance*': director.get('salary_allowance', ''),
            'Currency': director.get('salary_currency', ''),
            'Comments for Adjustment': director.get('comments', ''),
            'Salary & Allowance* (In HKD)': director.get('salary_hkd', ''),
            'Share-based Compensation': director.get('share_based_compensation', ''),
            'Currency': director.get('share_currency', ''),
            'Share-based Compensation (in HKD)': director.get('share_hkd', ''),
            'Other Compensation': director.get('other_compensation', ''),
            'Currency': director.get('other_currency', ''),
            'Remark': director.get('remark', ''),
            'Other Compensation (in HKD)': director.get('other_hkd', ''),
            'Female Representation': female_percentage,
            '% of INEDs': ined_percentage
        }
        directors_rows.append(row_data)
    
    individual_path = None
    
    # Create individual workbook only if requested
    if create_individual:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        company_name = ai_data.get('company_name', 'Unknown_Company').replace(' ', '_')
        output_filename = f"{company_name}_directors_{timestamp}.xlsx"
        individual_path = os.path.join(output_dir, output_filename)
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Directors Data"
        
        # Add headers
        for col_idx, header in enumerate(headers, 1):
            ws.cell(row=1, column=col_idx, value=header)
        
        # Add data rows
        row_idx = 2
        for director_row in directors_rows:
            for col_idx, header in enumerate(headers, 1):
                ws.cell(row=row_idx, column=col_idx, value=director_row.get(header, ''))
            row_idx += 1
        
        # Apply formatting
        _apply_header_formatting(ws)
        _apply_data_formatting(ws)
        
        # Set column widths
        column_widths = {
            'A': 25, 'B': 12, 'C': 20, 'D': 12, 'E': 16, 'F': 12, 'G': 15, 'H': 18,
            'I': 10, 'J': 8, 'K': 15, 'L': 20, 'M': 18, 'N': 10,
            'O': 20, 'P': 18, 'Q': 22, 'R': 10, 'S': 22, 'T': 18,
            'U': 10, 'V': 12, 'W': 18, 'X': 18, 'Y': 12
        }
        _set_column_widths(ws, column_widths)
        
        # Freeze header row
        ws.freeze_panes = "A2"
        
        # Save individual workbook
        wb.save(individual_path)
        print(f"✅ Excel file created: {individual_path}")
    
    # Add to consolidated workbook if provided
    consolidated_path = None
    if consolidated_workbook:
        consolidated_path = _add_to_consolidated_workbook(
            consolidated_workbook,
            headers,
            directors_rows,
            output_dir
        )
    
    return individual_path, consolidated_path

def _add_to_consolidated_workbook(consolidated_workbook_path, headers, directors_rows, output_dir):
    """Add company data to consolidated workbook (same sheet, different rows)"""
    try:
        # Load or create consolidated workbook
        if Path(consolidated_workbook_path).exists():
            wb = load_workbook(consolidated_workbook_path)
            ws = wb.active
            # Find the next available row
            next_row = ws.max_row + 1
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "All Directors Data"
            next_row = 1
            
            # Add headers only if it's a new workbook
            for col_idx, header in enumerate(headers, 1):
                ws.cell(row=1, column=col_idx, value=header)
            next_row = 2
        
        # Add director rows
        for director_row in directors_rows:
            for col_idx, header in enumerate(headers, 1):
                ws.cell(row=next_row, column=col_idx, value=director_row.get(header, ''))
            next_row += 1
        
        # Apply formatting to header (only once)
        _apply_header_formatting(ws, header_row=1)
        _apply_data_formatting(ws)
        
        # Set column widths
        column_widths = {
            'A': 25, 'B': 12, 'C': 20, 'D': 12, 'E': 16, 'F': 12, 'G': 15, 'H': 18,
            'I': 10, 'J': 8, 'K': 15, 'L': 20, 'M': 18, 'N': 10,
            'O': 20, 'P': 18, 'Q': 22, 'R': 10, 'S': 22, 'T': 18,
            'U': 10, 'V': 12, 'W': 18, 'X': 18, 'Y': 12
        }
        _set_column_widths(ws, column_widths)
        
        # Freeze header row
        ws.freeze_panes = "A2"
        
        # Save consolidated workbook
        wb.save(consolidated_workbook_path)
        print(f"✅ Added to: {consolidated_workbook_path}")
        
        return consolidated_workbook_path
    
    except Exception as e:
        print(f"⚠️  Failed to add to consolidated workbook: {e}")
        return None

def create_excel_from_text_analysis(text_blocks, pdf_filename, output_dir=None):
    """Create a basic Excel file with extracted text when AI analysis fails"""
    if output_dir is None:
        output_dir = get_output_dir()
    
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name = os.path.splitext(os.path.basename(pdf_filename))[0]
    output_filename = f"{base_name}_manual_analysis_{timestamp}.xlsx"
    output_path = os.path.join(output_dir, output_filename)
    
    # Create simple data structure for manual analysis
    manual_data = []
    for i, block in enumerate(text_blocks, 1):
        text_content = block.lower()
        has_directors = "director" in text_content
        has_committees = any(
            committee in text_content 
            for committee in ["audit", "remuneration", "nomination"]
        )
        
        manual_data.append({
            'Block': i,
            'Has_Directors': 'Yes' if has_directors else 'No',
            'Has_Committees': 'Yes' if has_committees else 'No',
            'Text_Preview': block[:200] + "..." if len(block) > 200 else block
        })
    
    # Create Excel file
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        if manual_data:
            df_manual = pd.DataFrame(manual_data)
            df_manual.to_excel(writer, sheet_name='Text_Blocks', index=False)
        
        # Instructions sheet
        instructions = {
            'Step': [
                '1. Review Text_Blocks sheet',
                '2. Look for director names, positions, and committees',
                '3. Extract company name and year',
                '4. Fill in the template manually',
                '5. Use extracted text file for reference'
            ],
            'Description': [
                'Examine each text block for relevant information',
                'Identify board members and their roles',
                'Find report year and company name',
                'Create structured data based on findings',
                'Full text available in the accompanying .txt file'
            ]
        }
        df_instructions = pd.DataFrame(instructions)
        df_instructions.to_excel(writer, sheet_name='Instructions', index=False)
    
    print(f"📊 Manual analysis Excel created: {output_path}")
    return output_path