"""Batch processing for multiple PDF files"""
import os
import json
from pathlib import Path
from datetime import datetime
from typing import List, Dict
from pdf_processor import extract_text_from_all_pages, filter_and_combine_consecutive_pages, get_first_page_text
from ai_analyzer import send_to_deepseek_for_analysis, extract_company_info_from_first_page
from excel_generator import update_excel_with_data
from utils import save_extracted_text_for_review
from config import RELEVANT_KEYWORDS, get_output_dir

class BatchPDFProcessor:
    """Process multiple PDF files in batch mode"""
    
    def __init__(self, folder_path: str, skip_existing: bool = False, max_files: int = None):
        """
        Initialize batch processor
        
        Args:
            folder_path: Path to folder containing PDFs
            skip_existing: Skip files that have already been processed
            max_files: Maximum number of files to process (None = all)
        """
        self.folder_path = Path(folder_path)
        self.skip_existing = skip_existing
        self.max_files = max_files
        self.output_dir = Path(get_output_dir())
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.consolidated_workbook_path = self.output_dir / f"consolidated_results_{timestamp}.xlsx"
        
        self.results = {
            'total': 0,
            'successful': 0,
            'failed': 0,
            'skipped': 0,
            'consolidated_file': str(self.consolidated_workbook_path),
            'total_directors': 0,
            'files': []
        }
        self.start_time = None
        self.end_time = None
        
    def get_pdf_files(self) -> List[Path]:
        """Get all PDF files from folder"""
        if not self.folder_path.exists():
            print(f"❌ Folder not found: {self.folder_path}")
            return []
        
        pdf_files = list(self.folder_path.glob('*.pdf'))
        pdf_files.sort()
        
        if self.max_files:
            pdf_files = pdf_files[:self.max_files]
        
        print(f"📁 Found {len(pdf_files)} PDF files in {self.folder_path}")
        return pdf_files
    
    def is_already_processed(self, pdf_filename: str) -> bool:
        """Check if PDF has already been processed"""
        if not self.skip_existing:
            return False
        
        base_name = Path(pdf_filename).stem
        # Check if any output file exists for this PDF
        for file in self.output_dir.glob(f"{base_name}_*"):
            return True
        return False
    
    def process_single_pdf(self, pdf_path: Path) -> Dict:
        """Process a single PDF file"""
        pdf_name = pdf_path.name
        file_size = pdf_path.stat().st_size / (1024 * 1024)  # Size in MB
        start_time = datetime.now()
        
        result = {
            'filename': pdf_name,
            'status': 'pending',
            'file_size_mb': round(file_size, 2),
            'processing_time_sec': 0,
            'error_message': None,
            'directors_count': 0,
            'company_name': 'Not specified',
            'stock_code': 'Not specified',
            'extracted_pages': 'Not specified'
        }
        
        try:
            print(f"\n{'='*80}")
            print(f"Processing: {pdf_name}")
            print(f"File size: {file_size:.2f} MB")
            print(f"{'='*80}")
            
            # Extract text
            all_pages_content = extract_text_from_all_pages(str(pdf_path))
            if not all_pages_content:
                result['status'] = 'failed'
                result['error_message'] = 'Failed to extract text from PDF'
                print(f"❌ Failed to extract text")
                return result
            
            # Extract company info from first page
            print("📄 Identifying company from first page...")
            first_page_text = get_first_page_text(all_pages_content)
            company_info = extract_company_info_from_first_page(first_page_text)
            
            if company_info:
                print(f"✅ Company identified: {company_info.get('company_name')} (Stock: {company_info.get('stock_code')})")
                result['company_name'] = company_info.get('company_name', 'Not specified')
                result['stock_code'] = company_info.get('stock_code', 'Not specified')
            else:
                print("⚠️  Could not identify company from first page")
            
            # Filter relevant content
            relevant_text_blocks, page_numbers_list = filter_and_combine_consecutive_pages(
                all_pages_content,
                RELEVANT_KEYWORDS
            )
            if not relevant_text_blocks:
                result['status'] = 'failed'
                result['error_message'] = 'No relevant content found'
                print(f"❌ No relevant content found")
                return result
            
            # Store extracted pages info
            if page_numbers_list:
                pages_str = ", ".join([f"{group[0]}-{group[-1]}" if len(group) > 1 else str(group[0]) for group in page_numbers_list])
                result['extracted_pages'] = pages_str
            
            print(f"📝 Found {len(relevant_text_blocks)} relevant text blocks")
            
            # Save extracted text
            text_file_path = save_extracted_text_for_review(str(pdf_path), relevant_text_blocks)
            
            # Send to AI
            print(f"🤖 Sending to DeepSeek AI for analysis...")
            ai_data = send_to_deepseek_for_analysis(relevant_text_blocks, page_numbers=page_numbers_list)
            
            if ai_data:
                # Use company info from first page to supplement AI data
                if company_info and company_info.get('company_name') != 'Not specified':
                    ai_data['company_name'] = company_info.get('company_name')
                if company_info and company_info.get('stock_code') != 'Not specified':
                    ai_data['stock_code'] = company_info.get('stock_code')
                
                print(f"✅ AI analysis completed")
                directors_count = len(ai_data.get('directors', []))
                result['directors_count'] = directors_count
                self.results['total_directors'] += directors_count
                
                # Add to consolidated workbook only (no individual file)
                _, consolidated_path = update_excel_with_data(
                    ai_data,
                    pdf_filename=pdf_name,
                    create_individual=False,
                    consolidated_workbook=self.consolidated_workbook_path
                )
                result['status'] = 'successful'
            else:
                print(f"⚠️ AI analysis failed")
                result['status'] = 'failed'
                result['error_message'] = 'AI analysis failed'
            
        except Exception as e:
            result['status'] = 'failed'
            result['error_message'] = str(e)
            print(f"❌ Error processing file: {e}")
        
        # Calculate processing time
        end_time = datetime.now()
        result['processing_time_sec'] = (end_time - start_time).total_seconds()
        
        return result
    
    def process_all(self) -> Dict:
        """Process all PDF files in folder"""
        self.start_time = datetime.now()
        print(f"\n{'#'*80}")
        print(f"🚀 BATCH PROCESSING STARTED")
        print(f"Time: {self.start_time.strftime('%Y-%m-%d %H:%M:%S')}")
        print(f"Folder: {self.folder_path}")
        print(f"Output: {self.consolidated_workbook_path}")
        print(f"{'#'*80}\n")
        
        pdf_files = self.get_pdf_files()
        if not pdf_files:
            print("❌ No PDF files found to process")
            return self.results
        
        self.results['total'] = len(pdf_files)
        
        for idx, pdf_path in enumerate(pdf_files, 1):
            print(f"\n[{idx}/{len(pdf_files)}] ", end="")
            
            # Check if already processed
            if self.is_already_processed(pdf_path.name):
                print(f"⏭️  SKIPPED (already processed): {pdf_path.name}")
                self.results['skipped'] += 1
                self.results['files'].append({
                    'filename': pdf_path.name,
                    'status': 'skipped'
                })
                continue
            
            # Process file
            result = self.process_single_pdf(pdf_path)
            
            if result['status'] == 'successful':
                self.results['successful'] += 1
                print(f"✅ SUCCESS: {pdf_path.name} ({result['directors_count']} directors)")
            else:
                self.results['failed'] += 1
                print(f"❌ FAILED: {pdf_path.name} - {result['error_message']}")
            
            self.results['files'].append(result)
        
        self.end_time = datetime.now()
        self._generate_summary()
        
        return self.results
    
    def _generate_summary(self):
        """Generate processing summary"""
        total_time = (self.end_time - self.start_time).total_seconds()
        
        print(f"\n{'#'*80}")
        print(f"📊 BATCH PROCESSING COMPLETED")
        print(f"{'#'*80}")
        print(f"Total files: {self.results['total']}")
        print(f"✅ Successful: {self.results['successful']}")
        print(f"❌ Failed: {self.results['failed']}")
        print(f"⏭️  Skipped: {self.results['skipped']}")
        print(f"👥 Total directors: {self.results['total_directors']}")
        print(f"⏱️  Total time: {total_time:.2f} seconds")
        print(f"📄 Output file: {self.consolidated_workbook_path}")
        print(f"{'#'*80}\n")
        
        self._save_summary_log()
    
    def _save_summary_log(self):
        """Save processing summary to text file"""
        if not self.output_dir.exists():
            self.output_dir.mkdir(parents=True, exist_ok=True)
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_path = self.output_dir / f"batch_processing_log_{timestamp}.txt"
        
        with open(log_path, 'w', encoding='utf-8') as f:
            f.write("BATCH PROCESSING SUMMARY\n")
            f.write(f"Started: {self.start_time.strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Ended: {self.end_time.strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Duration: {(self.end_time - self.start_time).total_seconds():.2f} seconds\n")
            f.write(f"Output File: {self.consolidated_workbook_path}\n")
            f.write("=" * 80 + "\n\n")
            
            f.write("STATISTICS:\n")
            f.write(f"Total files: {self.results['total']}\n")
            f.write(f"Successful: {self.results['successful']}\n")
            f.write(f"Failed: {self.results['failed']}\n")
            f.write(f"Skipped: {self.results['skipped']}\n")
            f.write(f"Total directors: {self.results['total_directors']}\n")
            
            f.write("\n" + "=" * 80 + "\n\n")
            
            f.write("DETAILED RESULTS:\n")
            f.write("-" * 80 + "\n")
            
            for file_result in self.results['files']:
                f.write(f"File: {file_result['filename']}\n")
                f.write(f"Company: {file_result.get('company_name', 'Not specified')}\n")
                f.write(f"Stock Code: {file_result.get('stock_code', 'Not specified')}\n")
                f.write(f"Extracted Pages: {file_result.get('extracted_pages', 'Not specified')}\n")
                f.write(f"Status: {file_result['status']}\n")
                
                if 'file_size_mb' in file_result:
                    f.write(f"Size: {file_result['file_size_mb']} MB\n")
                
                if 'processing_time_sec' in file_result:
                    f.write(f"Processing time: {file_result['processing_time_sec']:.2f} seconds\n")
                
                if 'directors_count' in file_result and file_result['directors_count'] > 0:
                    f.write(f"Directors extracted: {file_result['directors_count']}\n")
                
                if file_result.get('error_message'):
                    f.write(f"Error: {file_result['error_message']}\n")
                
                f.write("-" * 80 + "\n")
        
        print(f"📄 Log saved: {log_path}")