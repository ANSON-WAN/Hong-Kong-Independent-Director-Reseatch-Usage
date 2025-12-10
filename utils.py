"""Utility functions"""
import os
from datetime import datetime
from config import get_output_dir

def save_extracted_text_for_review(pdf_filename, text_blocks, output_dir=None):
    """Save extracted text for manual review"""
    if output_dir is None:
        output_dir = get_output_dir()
    
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name = os.path.splitext(os.path.basename(pdf_filename))[0]
    output_filename = f"{base_name}_extracted_text_{timestamp}.txt"
    output_path = os.path.join(output_dir, output_filename)
    
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(f"EXTRACTED TEXT FOR: {pdf_filename}\n")
        f.write(f"Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write("=" * 80 + "\n\n")
        
        for i, block in enumerate(text_blocks, 1):
            f.write(f"{'='*60}\n")
            f.write(f"BLOCK {i}\n")
            f.write(f"{'='*60}\n\n")
            f.write(block)
            f.write("\n\n")
    
    print(f"📄 Extracted text saved to: {output_path}")
    return output_path