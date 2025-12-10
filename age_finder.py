"""Age Finder - Search PDFs for missing director ages and update Excel"""
import os
import sys
import argparse
import re
from pathlib import Path
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
from pdf_processor import extract_text_from_all_pages
from utils import save_extracted_text_for_review

class AgeFinder:
    """Find missing ages for directors by searching original PDFs"""
    
    def __init__(self, excel_path, pdf_folder, dry_run=False, verbose=False):
        self.excel_path = Path(excel_path)
        self.pdf_folder = Path(pdf_folder)
        self.dry_run = dry_run
        self.verbose = verbose
        self.current_year = 2025
        
        self.results = {
            'total': 0,
            'found': 0,
            'not_found': 0,
            'high_confidence': 0,
            'medium_confidence': 0,
            'low_confidence': 0,
            'details': []
        }
        
        # Age patterns
        self.patterns = {
            'born_year': r'born\s+(?:in|on)\s+(?:the\s+year\s+)?(\d{4})',
            'born_date': r'born\s+(?:in|on)\s+\d{1,2}[^\d]+\d{4}[^\d]+(\d{4})',
            'age_direct': r'(?:aged?|Age)[:\s]+(\d{1,3})',
            'age_years': r'(\d{1,3})\s+years?\s+old',
            'decade_early': r'(?:in\s+)?(?:his|her)\s+early\s+(twenties|thirties|forties|fifties|sixties|seventies|eighties)',
            'decade_mid': r'(?:in\s+)?(?:his|her)\s+mid\s*[-\s]*(twenties|thirties|forties|fifties|sixties|seventies|eighties)',
            'decade_late': r'(?:in\s+)?(?:his|her)\s+late\s+(twenties|thirties|forties|fifties|sixties|seventies|eighties)',
            'decade_general': r'(?:in\s+)?(?:his|her)\s+(twenties|thirties|forties|fifties|sixties|seventies|eighties)',
        }
    
    def read_excel_for_missing_ages(self):
        """Read Excel and find directors with missing ages"""
        print(f"📂 Reading Excel: {self.excel_path}")
        
        try:
            df = pd.read_excel(self.excel_path)
            
            # Convert Age column to numeric, forcing errors to NaN
            df['Age'] = pd.to_numeric(df['Age'], errors='coerce')
            
            # Find rows with missing ages
            missing_age_mask = df['Age'].isna()
            missing_age_df = df[missing_age_mask].copy()
            
            print(f"Found {len(missing_age_df)} rows with missing ages")
            
            # Extract directors with missing ages
            directors = []
            for idx, row in missing_age_df.iterrows():
                name = str(row.get('Name', '')).strip()
                company_name = str(row.get('Company Name', '')).strip()
                stock_code = str(row.get('Stock Code', '')).strip()
                
                if name and name != 'Not specified':
                    # Generate PDF filename based on company name or stock code
                    pdf_filename = self.generate_pdf_filename(company_name, stock_code, name)
                    
                    directors.append({
                        'excel_row': idx,  # Keep original index for DataFrame operations
                        'name': name,
                        'company_name': company_name,
                        'stock_code': stock_code,
                        'pdf_filename': pdf_filename,
                        'gender': row.get('Gender', 'Not specified')
                    })
            
            print(f"✅ Found {len(directors)} directors with missing ages")
            return directors, df
            
        except Exception as e:
            print(f"❌ Error reading Excel: {e}")
            import traceback
            traceback.print_exc()
            return [], None
    
    def generate_pdf_filename(self, company_name, stock_code, director_name):
        """Generate PDF filename based on available company information"""
        # Try different naming conventions
        if company_name:
            # Clean company name for filename
            clean_company = re.sub(r'[<>:"/\\|?*]', '', company_name)
            clean_company = clean_company.replace(' ', '_').replace('.', '').replace(',', '')
            return f"{clean_company}.pdf"
        elif stock_code:
            # Use stock code if company name is not available
            clean_stock = stock_code.replace(' ', '_').replace('.', '')
            return f"{clean_stock}.pdf"
        else:
            # Fallback to director name
            clean_name = re.sub(r'[<>:"/\\|?*]', '', director_name)
            clean_name = clean_name.replace(' ', '_')
            return f"{clean_name}.pdf"
    
    def normalize_name(self, name):
        """Normalize name for flexible matching"""
        # Remove titles
        name = re.sub(r'\b(Mr\.?|Mrs\.?|Ms\.?|Miss|Dr\.?|Sir|Lord|Lady|Dame|Madam)\b', '', name, flags=re.IGNORECASE)
        # Remove extra whitespace
        name = ' '.join(name.split())
        return name.strip()
    
    def search_pdf_for_age(self, pdf_path, director_name, gender):
        """Search PDF for director's age"""
        result = {
            'age': '',
            'birth_year': '',
            'age_source': 'not_found',
            'page_number': '',
            'confidence': 'none',
            'text_snippet': '',
            'notes': ''
        }
        
        if self.verbose:
            print(f"  📄 Opening PDF: {pdf_path}")
        
        # Extract text from PDF
        pages_text = extract_text_from_all_pages(str(pdf_path))
        if not pages_text:
            result['notes'] = 'Failed to extract PDF text'
            return result
        
        # Normalize director name for searching
        normalized_name = self.normalize_name(director_name)
        name_parts = normalized_name.split()
        
        # Search each page for director mentions
        found_ages = []
        
        for page_num, page_text in pages_text.items():
            # Check if page mentions director
            if not self._page_mentions_director(page_text, director_name, name_parts):
                continue
            
            if self.verbose:
                print(f"  📍 Found name on page {page_num}")
            
            # Extract age information from this page
            age_info = self._extract_age_from_text(page_text, page_num, director_name, gender)
            if age_info:
                found_ages.append(age_info)
        
        # Process found ages
        if found_ages:
            # Use the first high-confidence result, or first result if no high-confidence
            best = max(found_ages, key=lambda x: (x['confidence'] == 'high', x['confidence'] == 'medium'))
            result.update(best)
            
            if len(found_ages) > 1:
                result['notes'] = f"Found {len(found_ages)} age mentions - used highest confidence"
        else:
            result['notes'] = 'Name found in PDF but no age information detected'
        
        return result
    
    def _page_mentions_director(self, page_text, original_name, name_parts):
        """Check if page mentions the director"""
        page_lower = page_text.lower()
        
        # Try full name match
        if original_name.lower() in page_lower:
            return True
        
        # Try normalized name match
        normalized = self.normalize_name(original_name).lower()
        if normalized in page_lower:
            return True
        
        # Try last name + first initial (e.g., "J. Smith")
        if len(name_parts) >= 2:
            last_name = name_parts[-1].lower()
            first_initial = name_parts[0][0].lower()
            if f"{first_initial}. {last_name}" in page_lower or f"{first_initial} {last_name}" in page_lower:
                return True
        
        return False
    
    def _extract_age_from_text(self, text, page_num, director_name, gender):
        """Extract age from text using patterns, ensuring it's for the correct director"""
        text_lower = text.lower()
        normalized_name = self.normalize_name(director_name).lower()
        
        # First, try to find the specific section for this director
        # Look for patterns like "Mr. ZHU Qi\nIndependent Non-executive Director\nMr. ZHU Qi, aged 64"
        director_patterns = [
            f"{normalized_name}.*?aged?[\\s:]+(\\d{{1,3}})",
            f"aged?[\\s:]+(\\d{{1,3}}).*?{normalized_name}",
        ]
        
        for pattern in director_patterns:
            match = re.search(pattern, text_lower, re.IGNORECASE | re.DOTALL)
            if match:
                age = int(match.group(1))
                if 30 <= age <= 100:  # Validate reasonable age
                    start = max(0, match.start() - 100)
                    end = min(len(text), match.end() + 100)
                    snippet = text[start:end].strip()
                    
                    return {
                        'age': str(age),
                        'birth_year': '',
                        'age_source': 'direct_search',
                        'page_number': str(page_num),
                        'confidence': 'high',
                        'text_snippet': snippet,
                        'notes': f'Direct age mention for {director_name} on page {page_num}'
                    }
        
        # If specific pattern not found, try to find the director's paragraph first
        # then look for age within a reasonable distance
        name_positions = []
        for match in re.finditer(re.escape(normalized_name), text_lower):
            name_positions.append(match.start())
        
        for pos in name_positions:
            # Look for age within 200 characters before or after the name
            search_start = max(0, pos - 200)
            search_end = min(len(text_lower), pos + 200)
            context = text_lower[search_start:search_end]
            
            # Try direct age pattern in this context
            for pattern_name in ['age_direct', 'age_years']:
                match = re.search(self.patterns[pattern_name], context, re.IGNORECASE)
                if match:
                    age = int(match.group(1))
                    if 30 <= age <= 100:
                        # Get the actual text snippet (not lowercased) for context
                        actual_context = text[search_start:search_end]
                        age_match = re.search(self.patterns[pattern_name], actual_context, re.IGNORECASE)
                        if age_match:
                            start_in_context = max(0, age_match.start() - 50)
                            end_in_context = min(len(actual_context), age_match.end() + 50)
                            snippet = actual_context[start_in_context:end_in_context].strip()
                            
                            return {
                                'age': str(age),
                                'birth_year': '',
                                'age_source': 'direct_search',
                                'page_number': str(page_num),
                                'confidence': 'high',
                                'text_snippet': snippet,
                                'notes': f'Direct age mention near {director_name} on page {page_num}'
                            }
        
        # Fall back to original birth year search
        match = re.search(self.patterns['born_year'], text_lower, re.IGNORECASE)
        if match:
            birth_year = int(match.group(1))
            age = self.current_year - birth_year
            
            start = max(0, match.start() - 50)
            end = min(len(text), match.end() + 50)
            snippet = text[start:end].strip()
            
            return {
                'age': str(age),
                'birth_year': str(birth_year),
                'age_source': 'birth_year_search',
                'page_number': str(page_num),
                'confidence': 'high',
                'text_snippet': snippet,
                'notes': f'Calculated from birth year {birth_year} on page {page_num}'
            }
        
        # Rest of the method remains the same for decade patterns...
        # [Keep the existing decade pattern code here]
        
        return None
    
    def process_all(self, directors, df):
        """Process all directors with missing ages"""
        print(f"\n{'='*80}")
        print(f"🔍 AGE FINDER - Processing {len(directors)} Directors")
        print(f"{'='*80}\n")
        
        self.results['total'] = len(directors)
        
        for idx, director in enumerate(directors, 1):
            name = director['name']
            pdf_filename = director['pdf_filename']
            gender = director['gender']
            excel_row = director['excel_row']
            
            print(f"[{idx}/{len(directors)}] {name} (Company: {director['company_name']})")
            print(f"     Looking for PDF: {pdf_filename}")
            
            # Find PDF file
            pdf_path = self.find_pdf_file(pdf_filename, director['company_name'], director['stock_code'])
            
            if not pdf_path:
                print(f"  ❌ PDF not found: {pdf_filename}")
                self.results['not_found'] += 1
                self.results['details'].append({
                    'name': name,
                    'pdf': pdf_filename,
                    'company': director['company_name'],
                    'status': 'pdf_not_found',
                    'age': '',
                    'confidence': 'none'
                })
                continue
            
            # Search for age
            result = self.search_pdf_for_age(pdf_path, name, gender)
            
            if result['age']:
                self.results['found'] += 1
                
                # Count confidence levels
                if result['confidence'] == 'high':
                    self.results['high_confidence'] += 1
                    icon = "✅"
                elif result['confidence'] == 'medium':
                    self.results['medium_confidence'] += 1
                    icon = "⚠️ "
                else:
                    self.results['low_confidence'] += 1
                    icon = "⚠️ "
                
                print(f"  {icon} Found: Age {result['age']} ({result['notes']})")
                print(f"     Confidence: {result['confidence'].upper()}")
                
                # Update DataFrame
                if not self.dry_run:
                    df.at[excel_row, 'Age'] = result['age']
                    if 'Age Source' in df.columns:
                        df.at[excel_row, 'Age Source'] = result['age_source']
                    else:
                        # Add Age Source column if it doesn't exist
                        df['Age Source'] = ''
                        df.at[excel_row, 'Age Source'] = result['age_source']
                    
                    if 'Birth Year' in df.columns:
                        df.at[excel_row, 'Birth Year'] = result['birth_year']
                    else:
                        # Add Birth Year column if it doesn't exist
                        df['Birth Year'] = ''
                        df.at[excel_row, 'Birth Year'] = result['birth_year']
                    
                    if 'Age Finder Notes' in df.columns:
                        df.at[excel_row, 'Age Finder Notes'] = result['notes']
                    else:
                        # Add Age Finder Notes column if it doesn't exist
                        df['Age Finder Notes'] = ''
                        df.at[excel_row, 'Age Finder Notes'] = result['notes']
            else:
                self.results['not_found'] += 1
                print(f"  ❌ Age not found ({result['notes']})")
            
            self.results['details'].append({
                'name': name,
                'pdf': pdf_filename,
                'company': director['company_name'],
                'status': 'found' if result['age'] else 'not_found',
                'age': result['age'],
                'age_source': result['age_source'],
                'confidence': result['confidence'],
                'page': result['page_number'],
                'notes': result['notes']
            })
        
        return df
    
    def find_pdf_file(self, pdf_filename, company_name, stock_code):
        """Find PDF file with multiple fallback options"""
        # Try direct path first
        pdf_path = self.pdf_folder / pdf_filename
        if pdf_path.exists():
            return pdf_path
        
        # Try without spaces and special characters
        clean_names = [
            pdf_filename,
            company_name + ".pdf",
            company_name.replace(" ", "_") + ".pdf",
            company_name.replace(" ", "") + ".pdf",
            stock_code + ".pdf",
            stock_code.replace(" ", "_") + ".pdf",
        ]
        
        for name in clean_names:
            pdf_path = self.pdf_folder / name
            if pdf_path.exists():
                return pdf_path
        
        # Try to search in PDF folder recursively
        for pdf_file in self.pdf_folder.rglob("*.pdf"):
            if company_name.lower() in pdf_file.stem.lower():
                return pdf_file
            if stock_code.split()[0].lower() in pdf_file.stem.lower():
                return pdf_file
        
        return None
    
    def save_updated_excel(self, df):
        """Save updated Excel file"""
        if self.dry_run:
            print(f"\n🔒 DRY RUN: Would update {self.excel_path}")
            return
        
        try:
            # Create backup
            backup_path = self.excel_path.parent / f"{self.excel_path.stem}_backup{self.excel_path.suffix}"
            import shutil
            shutil.copy2(self.excel_path, backup_path)
            print(f"💾 Backup created: {backup_path}")
            
            # Save updated Excel
            df.to_excel(self.excel_path, index=False)
            print(f"✅ Excel updated: {self.excel_path}")
            
        except Exception as e:
            print(f"❌ Error saving Excel: {e}")
    
    def generate_report(self):
        """Generate summary report"""
        success_rate = (self.results['found'] / self.results['total'] * 100) if self.results['total'] > 0 else 0
        
        print(f"\n{'='*80}")
        print(f"📊 AGE FINDER SUMMARY")
        print(f"{'='*80}")
        print(f"Total directors processed: {self.results['total']}")
        print(f"✅ Ages found: {self.results['found']} ({success_rate:.1f}%)")
        print(f"❌ Not found: {self.results['not_found']}")
        print(f"\nConfidence breakdown:")
        print(f"  High: {self.results['high_confidence']}")
        print(f"  Medium: {self.results['medium_confidence']}")
        print(f"  Low: {self.results['low_confidence']}")
        print(f"{'='*80}\n")
        
        # Save log file
        log_path = self.excel_path.parent / f"age_finder_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        with open(log_path, 'w', encoding='utf-8') as f:
            f.write("AGE FINDER - DETAILED REPORT\n")
            f.write("="*80 + "\n")
            f.write(f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Excel: {self.excel_path}\n")
            f.write(f"PDF Folder: {self.pdf_folder}\n")
            f.write(f"Total Processed: {self.results['total']}\n")
            f.write(f"Found: {self.results['found']} ({success_rate:.1f}%)\n")
            f.write(f"Not Found: {self.results['not_found']}\n")
            f.write("\n" + "="*80 + "\n\n")
            
            f.write("DETAILED RESULTS:\n")
            f.write("-"*80 + "\n")
            
            for detail in self.results['details']:
                f.write(f"\nName: {detail['name']}\n")
                f.write(f"Company: {detail.get('company', 'N/A')}\n")
                f.write(f"PDF: {detail['pdf']}\n")
                f.write(f"Status: {detail['status']}\n")
                if detail['age']:
                    f.write(f"Age: {detail['age']}\n")
                    f.write(f"Source: {detail['age_source']}\n")
                    f.write(f"Confidence: {detail['confidence']}\n")
                    f.write(f"Page: {detail['page']}\n")
                f.write(f"Notes: {detail['notes']}\n")
                f.write("-"*80 + "\n")
        
        print(f"📄 Log saved: {log_path}")


def main():
    """Main entry point"""
    parser = argparse.ArgumentParser(
        description="Find missing ages for directors by searching original PDFs"
    )
    parser.add_argument(
        "--excel",
        dest="excel_path",
        help="Path to Excel file to process (default: latest in ./output/)"
    )
    parser.add_argument(
        "--pdf-folder",
        dest="pdf_folder",
        default="./Source",
        help="Path to folder containing PDF files (default: ./Source)"
    )
    parser.add_argument(
        "--dry-run",
        dest="dry_run",
        action="store_true",
        help="Run without updating Excel (test mode)"
    )
    parser.add_argument(
        "--verbose",
        dest="verbose",
        action="store_true",
        help="Show detailed processing information"
    )
    parser.add_argument(
        "--names",
        dest="filter_names",
        help="Process only specific directors (comma-separated names)"
    )
    
    args = parser.parse_args()
    
    # Find Excel file
    if args.excel_path:
        excel_path = Path(args.excel_path)
    else:
        # Find latest consolidated file
        output_dir = Path("./output")
        excel_files = list(output_dir.glob("consolidated_results_*.xlsx"))
        if not excel_files:
            print("❌ No consolidated Excel files found in ./output/")
            print("Run the main batch processor first, or specify --excel path")
            return
        excel_path = max(excel_files, key=lambda p: p.stat().st_mtime)
        print(f"📂 Auto-detected latest Excel: {excel_path}")
    
    if not excel_path.exists():
        print(f"❌ Excel file not found: {excel_path}")
        return
    
    # Verify PDF folder
    pdf_folder = Path(args.pdf_folder)
    if not pdf_folder.exists():
        # Try alternative location
        pdf_folder = Path("./pdfs")
        if not pdf_folder.exists():
            print(f"❌ PDF folder not found: {args.pdf_folder}")
            return
    
    # Create age finder
    finder = AgeFinder(
        excel_path=excel_path,
        pdf_folder=pdf_folder,
        dry_run=args.dry_run,
        verbose=args.verbose
    )
    
    # Read Excel
    directors, df = finder.read_excel_for_missing_ages()
    if df is None or not directors:
        print("No directors with missing ages found.")
        return
    
    # Filter by names if specified
    if args.filter_names:
        filter_list = [n.strip() for n in args.filter_names.split(',')]
        directors = [d for d in directors if d['name'] in filter_list]
        print(f"🔍 Filtering to {len(directors)} specific directors")
    
    # Process all directors
    updated_df = finder.process_all(directors, df)
    
    # Save results
    finder.save_updated_excel(updated_df)
    
    # Generate report
    finder.generate_report()
    
    if args.dry_run:
        print("\n💡 This was a dry run. Use without --dry-run to actually update Excel.")


if __name__ == "__main__":
    main()