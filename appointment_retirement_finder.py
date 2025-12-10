"""AI-Enhanced Appointment & Retirement Finder - Using DeepSeek AI for improved accuracy"""
import os
import sys
import argparse
import re
import json
from pathlib import Path
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
from pdf_processor import extract_text_from_all_pages
from ai_analyzer import initialize_deepseek
from utils import save_extracted_text_for_review

class AIAppointmentRetirementFinder:
    """Find appointment/retirement dates using AI analysis for better accuracy"""
    
    def __init__(self, excel_path, pdf_folder, dry_run=False, verbose=False, percentile=25):
        self.excel_path = Path(excel_path)
        self.pdf_folder = Path(pdf_folder)
        self.dry_run = dry_run
        self.verbose = verbose
        self.percentile = percentile  # Process bottom N% by compensation
        self.current_year = datetime.now().year
        
        self.results = {
            'total': 0,
            'appointment_found': 0,
            'retirement_found': 0,
            'both_found': 0,
            'partial_found': 0,
            'not_found': 0,
            'high_confidence': 0,
            'medium_confidence': 0,
            'low_confidence': 0,
            'annualization_applied': 0,
            'details': []
        }
        
        # Fallback regex patterns (used when AI fails)
        self.patterns = {
            'appointed_on': r'appointed\s+(?:as\s+)?(?:Independent\s+)?(?:Non-Executive\s+)?Director\s+on\s+([A-Za-z]+ \d{1,2},?\s+\d{4}|\d{1,2}\s+[A-Za-z]+\s+\d{4})',
            'appointed_date': r'appointed\s+on\s+([A-Za-z]+ \d{1,2},?\s+\d{4}|\d{1,2}\s+[A-Za-z]+\s+\d{4})',
            'joined_on': r'joined\s+(?:the\s+(?:board|company))?\s+(?:on\s+)?([A-Za-z]+ \d{1,2},?\s+\d{4}|\d{1,2}\s+[A-Za-z]+\s+\d{4})',
            'resigned_on': r'resigned\s+(?:as\s+Director)?\s+(?:on|effective)\s+([A-Za-z]+ \d{1,2},?\s+\d{4}|\d{1,2}\s+[A-Za-z]+\s+\d{4})',
            'retirement_on': r'retired\s+(?:as\s+Director)?\s+(?:on|effective)\s+([A-Za-z]+ \d{1,2},?\s+\d{4}|\d{1,2}\s+[A-Za-z]+\s+\d{4})',
            'deceased_on': r'(?:passed away|deceased|passed|died)\s+(?:on|in)\s+([A-Za-z]+ \d{1,2},?\s+\d{4}|\d{1,2}\s+[A-Za-z]+\s+\d{4})',
        }
    
    def read_excel_and_filter_low_compensation(self):
        """Read Excel and filter directors in bottom percentile by compensation"""
        print(f"📂 Reading Excel: {self.excel_path}")
        
        try:
            df = pd.read_excel(self.excel_path)
            
            # Check for compensation columns
            comp_cols = [col for col in df.columns if 'salary' in col.lower() or 'compensation' in col.lower() or 'hkd' in col.lower()]
            
            if not comp_cols:
                print("⚠️  No compensation columns found. Processing all rows.")
                target_df = df.copy()
                percentile_val = None
            else:
                # Calculate compensation threshold
                print(f"Found compensation columns: {comp_cols}")
                
                # Combine all compensation (convert to numeric, handling errors)
                total_comp = pd.DataFrame()
                for col in comp_cols:
                    total_comp[col] = pd.to_numeric(df[col], errors='coerce')
                
                # Get row-wise sum
                total_comp['total'] = total_comp.sum(axis=1)
                
                # Find percentile threshold
                percentile_val = total_comp['total'].quantile(self.percentile / 100)
                print(f"Percentile {self.percentile}% threshold: {percentile_val:,.0f}")
                
                # Filter rows below threshold
                low_comp_mask = total_comp['total'] <= percentile_val
                target_df = df[low_comp_mask].copy()
                print(f"✅ Found {len(target_df)} directors in bottom {self.percentile}% by compensation")
            
            # Check for missing appointment/retirement dates
            missing_date_mask = (
                (target_df.get('Appointment Date', pd.Series()).isna() | 
                 (target_df.get('Appointment Date', pd.Series()) == '')) |
                (target_df.get('Retirement Date', pd.Series()).isna() | 
                 (target_df.get('Retirement Date', pd.Series()) == ''))
            )
            
            if 'Appointment Date' not in target_df.columns and 'Retirement Date' not in target_df.columns:
                final_df = target_df.copy()
            else:
                final_df = target_df[missing_date_mask].copy()
            
            print(f"Found {len(final_df)} directors with missing appointment/retirement dates")
            
            # Extract director information
            directors = []
            for idx, row in final_df.iterrows():
                name = str(row.get('Name', '')).strip()
                company_name = str(row.get('Company Name', '')).strip()
                stock_code = str(row.get('Stock Code', '')).strip()
                
                if name and name != 'Not specified':
                    pdf_filename = self.generate_pdf_filename(company_name, stock_code)
                    
                    directors.append({
                        'excel_row': idx,
                        'name': name,
                        'company_name': company_name,
                        'stock_code': stock_code,
                        'pdf_filename': pdf_filename,
                        'gender': row.get('Gender', 'Not specified'),
                        'total_compensation': total_comp['total'].get(idx, 0) if percentile_val is not None else 0,
                    })
            
            print(f"✅ Extracted {len(directors)} directors for processing")
            return directors, df
            
        except Exception as e:
            print(f"❌ Error reading Excel: {e}")
            import traceback
            traceback.print_exc()
            return [], None
    
    def generate_pdf_filename(self, company_name, stock_code):
        """Generate PDF filename based on available company information"""
        if company_name and company_name != 'Not specified':
            clean_company = re.sub(r'[<>:"/\\|?*]', '', company_name)
            clean_company = clean_company.replace(' ', '_').replace('.', '').replace(',', '')
            return f"{clean_company}.pdf"
        elif stock_code and stock_code != 'Not specified':
            clean_stock = stock_code.replace(' ', '_').replace('.', '')
            return f"{clean_stock}.pdf"
        else:
            return None
    
    def extract_director_context(self, pdf_text, director_name):
        """Extract relevant text section for a specific director"""
        lines = pdf_text.split('\n')
        director_context = []
        found = False
        
        for i, line in enumerate(lines):
            if director_name.lower() in line.lower():
                found = True
                # Get context: 5 lines before and 10 lines after
                start = max(0, i - 5)
                end = min(len(lines), i + 15)
                director_context = lines[start:end]
                break
        
        if not director_context:
            return None
        
        return '\n'.join(director_context)
    
    def search_pdf_with_ai(self, pdf_path, director_name, company_name):
        """Search PDF using DeepSeek AI for tenure date extraction"""
        result = {
            'appointment_date': '',
            'retirement_date': '',
            'departure_reason': '',
            'tenure_source': 'not_found',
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
        
        # Combine relevant pages containing director name
        combined_text = ""
        page_nums = []
        for page_num, text in pages_text.items():
            if director_name.lower() in text.lower():
                combined_text += f"\n--- Page {page_num} ---\n{text}"
                page_nums.append(page_num)
        
        if not combined_text:
            result['notes'] = f'Director name not found in PDF'
            return result
        
        # Limit text size for API
        if len(combined_text) > 8000:
            combined_text = combined_text[:8000] + "\n... [text truncated]"
        
        # Prepare AI prompt
        prompt = self._prepare_ai_prompt(director_name, company_name, combined_text)
        
        try:
            print(f"  🤖 Calling DeepSeek AI for tenure date extraction...")
            client, model_name = initialize_deepseek()
            
            response = client.chat.completions.create(
                model=model_name,
                messages=[
                    {"role": "user", "content": prompt}
                ],
                temperature=0.1,  # Low temperature for consistent extraction
                max_tokens=1000,
                top_p=0.8,
                response_format={"type": "json_object"}
            )
            
            generated_text = response.choices[0].message.content.strip()
            
            if self.verbose:
                print(f"    AI Response preview: {generated_text[:200]}...")
            
            # Extract JSON from response
            json_start = generated_text.find('{')
            json_end = generated_text.rfind('}') + 1
            
            if json_start != -1 and json_end != 0:
                json_str = generated_text[json_start:json_end]
                try:
                    ai_result = json.loads(json_str)
                    
                    # Validate and process AI results
                    result['appointment_date'] = ai_result.get('appointment_date', '')
                    result['retirement_date'] = ai_result.get('retirement_date', '')
                    result['departure_reason'] = ai_result.get('departure_reason', '')
                    result['confidence'] = ai_result.get('confidence', 'medium')
                    result['tenure_source'] = 'ai_analysis'
                    result['page_number'] = ','.join(map(str, page_nums)) if page_nums else ''
                    result['text_snippet'] = ai_result.get('text_snippet', '')
                    result['notes'] = ai_result.get('notes', 'AI analysis completed')
                    
                    if self.verbose:
                        print(f"    ✅ AI Result:")
                        print(f"       Appointment: {result['appointment_date']}")
                        print(f"       Retirement: {result['retirement_date']}")
                        print(f"       Confidence: {result['confidence']}")
                    
                    return result
                    
                except json.JSONDecodeError as e:
                    print(f"    ⚠️  Failed to parse AI response: {e}")
                    print(f"    Falling back to regex patterns...")
                    # Fall back to regex
                    return self._search_with_regex(combined_text, page_nums)
            else:
                print(f"    ⚠️  No JSON in AI response, falling back to regex...")
                return self._search_with_regex(combined_text, page_nums)
                
        except Exception as e:
            print(f"    ❌ AI API error: {e}")
            print(f"    Falling back to regex patterns...")
            # Fall back to regex extraction
            return self._search_with_regex(combined_text, page_nums)
    
    def _prepare_ai_prompt(self, director_name, company_name, pdf_text):
        """Prepare AI prompt for tenure date extraction"""
        prompt = (
            "You are a data extraction specialist. Extract the appointment and retirement/departure dates for a director.\n\n"
            f"Director Name: {director_name}\n"
            f"Company Name: {company_name}\n"
            f"Current Year: {self.current_year}\n\n"
            
            "EXTRACTION INSTRUCTIONS:\n"
            "1. Find APPOINTMENT DATE (when director joined/was appointed to the board)\n"
            "   - Look for: 'appointed on', 'joined on', 'appointed as', etc.\n"
            "2. Find RETIREMENT/DEPARTURE DATE (when director left/resigned/retired/passed away)\n"
            "   - Look for: 'resigned on', 'retired on', 'passed away', 'deceased', 'left on', etc.\n"
            "3. Identify DEPARTURE REASON: 'Resigned', 'Retired', 'Deceased', 'Unknown', or empty string\n"
            "4. DATE FORMAT: YYYY-MM-DD\n"
            "   - If only month/year available, use: YYYY-MM-01\n"
            "   - If only year available, use: YYYY-01-01\n"
            "5. CONFIDENCE LEVEL:\n"
            "   - 'high': dates explicitly stated in text\n"
            "   - 'medium': dates can be reasonably inferred\n"
            "   - 'low': dates are unclear or uncertain\n\n"
            
            "RETURN ONLY VALID JSON (no markdown, no extra text):\n"
            "{\n"
            '    "appointment_date": "YYYY-MM-DD or empty string",\n'
            '    "retirement_date": "YYYY-MM-DD or empty string",\n'
            '    "departure_reason": "Resigned/Retired/Deceased/Unknown or empty string",\n'
            '    "confidence": "high/medium/low",\n'
            '    "text_snippet": "relevant quote from the text",\n'
            '    "notes": "explanation of extraction"\n'
            "}\n\n"
            
            "PDF TEXT:\n"
            f"{pdf_text}"
        )
        
        return prompt
    
    def _search_with_regex(self, text, page_nums):
        """Fallback regex extraction when AI fails"""
        result = {
            'appointment_date': '',
            'retirement_date': '',
            'departure_reason': '',
            'tenure_source': 'regex_fallback',
            'page_number': ','.join(map(str, page_nums)) if page_nums else '',
            'confidence': 'medium',
            'text_snippet': '',
            'notes': 'Extracted via regex pattern (AI fallback)'
        }
        
        # Try appointment patterns
        for pattern_name in ['appointed_on', 'appointed_date', 'joined_on']:
            match = re.search(self.patterns[pattern_name], text, re.IGNORECASE)
            if match:
                date_str = match.group(1)
                parsed_date = self.parse_date_string(date_str)
                if parsed_date:
                    result['appointment_date'] = parsed_date
                    result['tenure_source'] = 'regex_appointment'
                    return result
        
        # Try retirement patterns
        for pattern_name, reason in [('resigned_on', 'Resigned'), ('retirement_on', 'Retired'), ('deceased_on', 'Deceased')]:
            match = re.search(self.patterns[pattern_name], text, re.IGNORECASE)
            if match:
                date_str = match.group(1)
                parsed_date = self.parse_date_string(date_str)
                if parsed_date:
                    result['retirement_date'] = parsed_date
                    result['departure_reason'] = reason
                    result['tenure_source'] = 'regex_retirement'
                    return result
        
        result['notes'] = 'No dates found via regex patterns'
        return result
    
    def parse_date_string(self, date_str):
        """Parse various date string formats to YYYY-MM-DD"""
        if not date_str:
            return None
        
        date_str = date_str.strip()
        
        formats = [
            '%B %d, %Y', '%B %d %Y', '%d %B %Y',
            '%b %d, %Y', '%b %d %Y', '%d %b %Y',
            '%Y-%m-%d', '%d/%m/%Y', '%m/%d/%Y',
            '%d-%m-%Y', '%m-%d-%Y',
        ]
        
        for fmt in formats:
            try:
                parsed = datetime.strptime(date_str, fmt)
                return parsed.strftime('%Y-%m-%d')
            except ValueError:
                continue
        
        return None
    
    def calculate_annualization_factor(self, appointment_date_str, retirement_date_str, report_year):
        """Calculate annualization factor based on service period"""
        try:
            if not appointment_date_str or not retirement_date_str:
                return None, None
            
            appt_date = datetime.strptime(appointment_date_str, '%Y-%m-%d')
            ret_date = datetime.strptime(retirement_date_str, '%Y-%m-%d')
            
            # Calculate service days within the report year
            year_start = datetime(report_year, 1, 1)
            year_end = datetime(report_year, 12, 31)
            
            service_start = max(appt_date, year_start)
            service_end = min(ret_date, year_end)
            
            if service_start > service_end:
                return None, None
            
            service_days = (service_end - service_start).days + 1
            total_days = (year_end - year_start).days + 1
            
            annualization_factor = total_days / service_days if service_days > 0 else None
            service_months = service_days / 30.44
            
            return annualization_factor, service_months
            
        except Exception as e:
            if self.verbose:
                print(f"    ⚠️  Error calculating annualization: {e}")
            return None, None
    
    def find_pdf_file(self, pdf_filename, company_name, stock_code):
        """Find PDF file with multiple fallback options"""
        if not pdf_filename:
            return None
        
        pdf_path = self.pdf_folder / pdf_filename
        if pdf_path.exists():
            return pdf_path
        
        # Try alternative naming conventions
        clean_names = [
            pdf_filename,
            company_name + ".pdf" if company_name and company_name != 'Not specified' else None,
            company_name.replace(" ", "_") + ".pdf" if company_name and company_name != 'Not specified' else None,
            stock_code + ".pdf" if stock_code and stock_code != 'Not specified' else None,
            stock_code.replace(" ", "_") + ".pdf" if stock_code and stock_code != 'Not specified' else None,
        ]
        
        for name in clean_names:
            if not name:
                continue
            pdf_path = self.pdf_folder / name
            if pdf_path.exists():
                return pdf_path
        
        # Recursive search
        if company_name and company_name != 'Not specified':
            for pdf_file in self.pdf_folder.rglob("*.pdf"):
                if company_name.lower() in pdf_file.stem.lower():
                    return pdf_file
        
        if stock_code and stock_code != 'Not specified':
            stock_code_base = stock_code.split()[0]
            for pdf_file in self.pdf_folder.rglob("*.pdf"):
                if stock_code_base.lower() in pdf_file.stem.lower():
                    return pdf_file
        
        return None
    
    def process_all(self, directors, df):
        """Process all directors with AI-enhanced tenure date extraction"""
        print(f"\n{'='*80}")
        print(f"🤖 AI-ENHANCED APPOINTMENT/RETIREMENT FINDER")
        print(f"Processing {len(directors)} Directors from Bottom {self.percentile}% by Compensation")
        print(f"{'='*80}\n")
        
        self.results['total'] = len(directors)
        
        for idx, director in enumerate(directors, 1):
            name = director['name']
            pdf_filename = director['pdf_filename']
            company_name = director['company_name']
            excel_row = director['excel_row']
            
            print(f"\n[{idx}/{len(directors)}] {name}")
            print(f"     Company: {company_name}")
            print(f"     Compensation: HKD {director['total_compensation']:,.0f}")
            print(f"     PDF: {pdf_filename}")
            
            # Find PDF file
            pdf_path = self.find_pdf_file(pdf_filename, company_name, director['stock_code'])
            
            if not pdf_path:
                print(f"  ❌ PDF not found")
                self.results['not_found'] += 1
                self.results['details'].append({
                    'name': name,
                    'company': company_name,
                    'status': 'pdf_not_found',
                    'appointment_date': '',
                    'retirement_date': '',
                    'confidence': 'none',
                    'notes': 'PDF file not found'
                })
                continue
            
            # Search for tenure dates using AI
            result = self.search_pdf_with_ai(pdf_path, name, company_name)
            
            dates_found = bool(result['appointment_date'] or result['retirement_date'])
            
            if dates_found:
                if result['appointment_date'] and result['retirement_date']:
                    self.results['both_found'] += 1
                    icon = "✅"
                    status = 'both_found'
                elif result['appointment_date']:
                    self.results['appointment_found'] += 1
                    self.results['partial_found'] += 1
                    icon = "⚠️ "
                    status = 'appointment_only'
                else:
                    self.results['retirement_found'] += 1
                    self.results['partial_found'] += 1
                    icon = "⚠️ "
                    status = 'retirement_only'
                
                # Track confidence
                if result['confidence'] == 'high':
                    self.results['high_confidence'] += 1
                elif result['confidence'] == 'medium':
                    self.results['medium_confidence'] += 1
                else:
                    self.results['low_confidence'] += 1
                
                print(f"  {icon} Found: Appt={result['appointment_date'] or 'N/A'}, Ret={result['retirement_date'] or 'N/A'}")
                print(f"     Confidence: {result['confidence'].upper()} | Source: {result['tenure_source']}")
                
                # Update DataFrame
                if not self.dry_run:
                    if result['appointment_date']:
                        if 'Appointment Date' not in df.columns:
                            df['Appointment Date'] = ''
                        df.at[excel_row, 'Appointment Date'] = result['appointment_date']
                    
                    if result['retirement_date']:
                        if 'Retirement Date' not in df.columns:
                            df['Retirement Date'] = ''
                        df.at[excel_row, 'Retirement Date'] = result['retirement_date']
                    
                    if result['departure_reason']:
                        if 'Departure Reason' not in df.columns:
                            df['Departure Reason'] = ''
                        df.at[excel_row, 'Departure Reason'] = result['departure_reason']
                    
                    # Calculate annualization factor
                    if result['appointment_date'] and result['retirement_date']:
                        try:
                            report_year = self.current_year
                            factor, months = self.calculate_annualization_factor(
                                result['appointment_date'],
                                result['retirement_date'],
                                report_year
                            )
                            
                            if factor:
                                if 'Annualization Factor' not in df.columns:
                                    df['Annualization Factor'] = ''
                                df.at[excel_row, 'Annualization Factor'] = round(factor, 4)
                                
                                if 'Service Months' not in df.columns:
                                    df['Service Months'] = ''
                                df.at[excel_row, 'Service Months'] = round(months, 2)
                                
                                self.results['annualization_applied'] += 1
                                print(f"     📊 Annualization Factor: {factor:.4f}, Service: {months:.2f} months")
                        except Exception as e:
                            print(f"     ⚠️  Error calculating annualization: {e}")
            else:
                self.results['not_found'] += 1
                print(f"  ❌ No tenure dates found")
                status = 'not_found'
            
            self.results['details'].append({
                'name': name,
                'company': company_name,
                'status': status,
                'appointment_date': result.get('appointment_date', ''),
                'retirement_date': result.get('retirement_date', ''),
                'departure_reason': result.get('departure_reason', ''),
                'confidence': result.get('confidence', 'none'),
                'notes': result.get('notes', '')
            })
        
        return df
    
    def save_updated_excel(self, df):
        """Save updated Excel file"""
        if self.dry_run:
            print(f"\n🔒 DRY RUN: Would update {self.excel_path}")
            return
        
        try:
            backup_path = self.excel_path.parent / f"{self.excel_path.stem}_backup_ai_tenure_{datetime.now().strftime('%Y%m%d_%H%M%S')}{self.excel_path.suffix}"
            import shutil
            shutil.copy2(self.excel_path, backup_path)
            print(f"💾 Backup created: {backup_path}")
            
            df.to_excel(self.excel_path, index=False)
            print(f"✅ Excel updated: {self.excel_path}")
            
        except Exception as e:
            print(f"❌ Error saving Excel: {e}")
    
    def generate_report(self):
        """Generate comprehensive summary report"""
        success_rate = (
            (self.results['both_found'] + self.results['appointment_found'] + self.results['retirement_found']) 
            / self.results['total'] * 100 
        ) if self.results['total'] > 0 else 0
        
        print(f"\n{'='*80}")
        print(f"📊 AI-ENHANCED TENURE FINDER - SUMMARY REPORT")
        print(f"{'='*80}")
        print(f"Total directors processed: {self.results['total']}")
        print(f"✅ Both dates found: {self.results['both_found']}")
        print(f"✅ Appointment dates found: {self.results['appointment_found']}")
        print(f"✅ Retirement dates found: {self.results['retirement_found']}")
        print(f"⚠️  Partial found: {self.results['partial_found']}")
        print(f"❌ Not found: {self.results['not_found']}")
        print(f"📊 Overall success rate: {success_rate:.1f}%")
        print(f"🔧 Annualization applied: {self.results['annualization_applied']}")
        print(f"\nConfidence breakdown:")
        print(f"  ✅ High: {self.results['high_confidence']}")
        print(f"  ⚠️  Medium: {self.results['medium_confidence']}")
        print(f"  ❌ Low: {self.results['low_confidence']}")
        print(f"{'='*80}\n")
        
        # Save log file
        log_path = self.excel_path.parent / f"ai_tenure_finder_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        with open(log_path, 'w', encoding='utf-8') as f:
            f.write("AI-ENHANCED APPOINTMENT/RETIREMENT FINDER - DETAILED REPORT\n")
            f.write("="*80 + "\n")
            f.write(f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Excel: {self.excel_path}\n")
            f.write(f"PDF Folder: {self.pdf_folder}\n")
            f.write(f"Target: Bottom {self.percentile}% by compensation\n")
            f.write(f"Total Processed: {self.results['total']}\n")
            f.write(f"Success Rate: {success_rate:.1f}%\n")
            f.write(f"Annualization Applied: {self.results['annualization_applied']}\n")
            f.write("\n" + "="*80 + "\n\n")
            
            f.write("DETAILED RESULTS:\n")
            f.write("-"*80 + "\n")
            
            for detail in self.results['details']:
                f.write(f"\nName: {detail.get('name', 'N/A')}\n")
                f.write(f"Company: {detail.get('company', 'N/A')}\n")
                f.write(f"Status: {detail.get('status', 'N/A')}\n")
                if detail.get('appointment_date'):
                    f.write(f"Appointment Date: {detail['appointment_date']}\n")
                if detail.get('retirement_date'):
                    f.write(f"Retirement Date: {detail['retirement_date']}\n")
                    f.write(f"Departure Reason: {detail.get('departure_reason', 'N/A')}\n")
                f.write(f"Confidence: {detail.get('confidence', 'N/A')}\n")
                f.write(f"Notes: {detail.get('notes', 'N/A')}\n")
                f.write("-"*80 + "\n")
        
        print(f"📄 Log saved: {log_path}")


def main():
    """Main entry point"""
    parser = argparse.ArgumentParser(
        description="AI-enhanced extraction of appointment/retirement dates for low-compensation independent directors"
    )
    parser.add_argument(
        "--excel",
        dest="excel_path",
        help="Path to consolidated Excel file to process"
    )
    parser.add_argument(
        "--pdf-folder",
        dest="pdf_folder",
        default="./Source",
        help="Path to folder containing PDF files (default: ./Source)"
    )
    parser.add_argument(
        "--percentile",
        dest="percentile",
        type=int,
        default=25,
        help="Process bottom N%% by compensation (default: 25)"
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
    
    args = parser.parse_args()
    
    # Find Excel file
    if args.excel_path:
        excel_path = Path(args.excel_path)
    else:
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
        print(f"❌ PDF folder not found: {args.pdf_folder}")
        return
    
    # Create finder
    finder = AIAppointmentRetirementFinder(
        excel_path=excel_path,
        pdf_folder=pdf_folder,
        dry_run=args.dry_run,
        verbose=args.verbose,
        percentile=args.percentile
    )
    
    # Read Excel and filter by compensation
    directors, df = finder.read_excel_and_filter_low_compensation()
    if df is None or not directors:
        print("No directors matching criteria found.")
        return
    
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