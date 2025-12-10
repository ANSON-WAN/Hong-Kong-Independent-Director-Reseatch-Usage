"""Simple batch runner script"""
import os
import argparse
from pathlib import Path
from batch_processor import BatchPDFProcessor

def main():
    """Main batch runner"""
    parser = argparse.ArgumentParser(
        description="Batch process PDF files for board director information extraction"
    )
    parser.add_argument(
        "--folder",
        dest="folder_path",
        default="./pdfs",
        help="Path to folder containing PDF files (default: ./pdfs)"
    )
    parser.add_argument(
        "--skip-existing",
        dest="skip_existing",
        action="store_true",
        help="Skip files that have already been processed"
    )
    parser.add_argument(
        "--max-files",
        dest="max_files",
        type=int,
        default=None,
        help="Maximum number of files to process (default: all)"
    )
    
    args = parser.parse_args()
    
    # Validate folder exists
    folder_path = Path(args.folder_path)
    if not folder_path.exists():
        print(f"❌ Error: Folder not found at '{args.folder_path}'")
        print(f"Creating folder: {folder_path}")
        folder_path.mkdir(parents=True, exist_ok=True)
        print(f"📁 Please place your PDF files in: {folder_path.absolute()}")
        return
    
    # Run batch processor
    processor = BatchPDFProcessor(
        folder_path=args.folder_path,
        skip_existing=args.skip_existing,
        max_files=args.max_files
    )
    
    results = processor.process_all()
    
    # Print final summary
    print("\n" + "="*80)
    print("BATCH PROCESSING COMPLETE")
    print("="*80)
    print(f"Results saved to: {processor.output_dir}")
    print("="*80 + "\n")

if __name__ == "__main__":
    main()