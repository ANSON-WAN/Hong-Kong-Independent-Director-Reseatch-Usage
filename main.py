"""Main entry point for PDF processing application"""
import os
import argparse
from pathlib import Path
from pdf_processor import extract_text_from_all_pages, filter_and_combine_consecutive_pages, get_first_page_text
from ai_analyzer import send_to_deepseek_for_analysis, extract_company_info_from_first_page
from excel_generator import update_excel_with_data, create_excel_from_text_analysis
from utils import save_extracted_text_for_review
from config import RELEVANT_KEYWORDS

def process_pdf_to_excel(pdf_path, consolidated_workbook=None):
    """Process PDF and generate Excel output
    
    Args:
        pdf_path: Path to PDF file
        consolidated_workbook: Path to consolidated Excel file (if provided, only add to consolidated, don't create individual file)
    """
    pdf_filename = os.path.basename(pdf_path)
    print(f"🚀 Starting processing of: {pdf_path}")

    all_pages_content = extract_text_from_all_pages(pdf_path)
    if not all_pages_content:
        print("❌ Failed to extract text from PDF.")
        return None

    # Extract company info from first page
    print("\n📄 Identifying company from first page...")
    first_page_text = get_first_page_text(all_pages_content)
    company_info = extract_company_info_from_first_page(first_page_text)
    
    if company_info:
        print(f"✅ Company identified: {company_info.get('company_name')} (Stock: {company_info.get('stock_code')})")
    else:
        print("⚠️  Could not identify company from first page")
        company_info = {'company_name': 'Not specified', 'stock_code': 'Not specified'}

    relevant_text_blocks, page_numbers_list = filter_and_combine_consecutive_pages(
        all_pages_content, 
        RELEVANT_KEYWORDS
    )
    if not relevant_text_blocks:
        print("❌ No relevant content found.")
        return None

    print(f"📝 Found {len(relevant_text_blocks)} relevant text blocks for AI analysis.")
    text_file_path = save_extracted_text_for_review(pdf_path, relevant_text_blocks)

    print("🤖 Sending to DeepSeek AI for analysis and data extraction...")
    ai_data = send_to_deepseek_for_analysis(relevant_text_blocks, page_numbers=page_numbers_list)
    
    if ai_data:
        # Use company info from first page to supplement AI data
        if company_info['company_name'] != 'Not specified':
            ai_data['company_name'] = company_info['company_name']
        if company_info['stock_code'] != 'Not specified':
            ai_data['stock_code'] = company_info['stock_code']
        
        print("✅ DeepSeek AI analysis completed successfully.")
        print("📊 Adding to consolidated Excel file...")
        excel_path, _ = update_excel_with_data(
            ai_data, 
            pdf_filename=pdf_filename,
            create_individual=False,
            consolidated_workbook=consolidated_workbook
        )
        return excel_path
    else:
        print("❌ DeepSeek AI analysis failed.")
        return None

def main():
    """Main function"""
    parser = argparse.ArgumentParser(
        description="Extract board info and analyze via DeepSeek AI API"
    )
    parser.add_argument(
        "--pdf", 
        dest="pdf_file_to_process",
        help="Path to single PDF file to process"
    )
    parser.add_argument(
        "--folder",
        dest="folder_path",
        help="Path to folder containing multiple PDF files for batch processing"
    )
    parser.add_argument(
        "--skip-existing",
        dest="skip_existing",
        action="store_true",
        help="Skip files that have already been processed (batch mode only)"
    )
    parser.add_argument(
        "--max-files",
        dest="max_files",
        type=int,
        default=None,
        help="Maximum number of files to process (batch mode only)"
    )
    parser.add_argument(
        "--deepseek-token", 
        dest="deepseek_token",
        help="DeepSeek API key (overrides env/.env)"
    )
    parser.add_argument(
        "--deepseek-model", 
        dest="deepseek_model",
        help="DeepSeek model (overrides env)"
    )
    args = parser.parse_args()

    if args.deepseek_token:
        os.environ['DEEPSEEK_API_KEY'] = args.deepseek_token
    if args.deepseek_model:
        os.environ['DEEPSEEK_MODEL'] = args.deepseek_model

    # Batch mode
    if args.folder_path:
        from batch_processor import BatchPDFProcessor
        
        processor = BatchPDFProcessor(
            folder_path=args.folder_path,
            skip_existing=args.skip_existing,
            max_files=args.max_files
        )
        results = processor.process_all()
        
        if results['successful'] > 0:
            print(f"\n🎉 Batch processing completed!")
            print(f"✅ Successful: {results['successful']}")
            print(f"❌ Failed: {results['failed']}")
            print(f"⏭️  Skipped: {results['skipped']}")
            if results['consolidated_file']:
                print(f"📄 Results saved to: {results['consolidated_file']}")
        else:
            print(f"\n💥 Batch processing failed!")
    
    # Single file mode
    elif args.pdf_file_to_process:
        pdf_file_to_process = args.pdf_file_to_process
        if os.path.exists(pdf_file_to_process):
            result_excel = process_pdf_to_excel(pdf_file_to_process)
            if result_excel:
                print(f"\n🎉 Analysis completed: {result_excel}")
            else:
                print(f"\n💥 FAILED: Could not process {pdf_file_to_process}")
        else:
            print(f"❌ Error: PDF file not found at '{pdf_file_to_process}'")
    
    # No arguments - show help
    else:
        print("No arguments provided. Use one of the following:\n")
        print("Single file mode:")
        print("  python main.py --pdf path/to/file.pdf\n")
        print("Batch mode (recommended - consolidates all PDFs into ONE file):")
        print("  python main.py --folder path/to/pdf/folder")
        print("  python main.py --folder ./Source")
        print("  python main.py --folder ./Source --skip-existing")
        print("  python main.py --folder ./Source --max-files 10\n")
        parser.print_help()

if __name__ == "__main__":
    main()