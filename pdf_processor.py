"""PDF text extraction and processing"""
import os
import fitz  # PyMuPDF

def extract_text_from_all_pages(pdf_path):
    """Extract text from all pages of a PDF"""
    pages_text = {}
    try:
        if not os.path.exists(pdf_path):
            print(f"Error: File not found at {pdf_path}")
            return {}
        if not pdf_path.lower().endswith('.pdf'):
            print(f"Error: File is not a PDF: {pdf_path}")
            return {}

        doc = fitz.open(pdf_path)
        print(f"Processing '{os.path.basename(pdf_path)}' with {len(doc)} pages...")
        for page_num in range(len(doc)):
            page = doc.load_page(page_num)
            text = page.get_text("text")
            pages_text[page_num + 1] = text
        doc.close()
    except Exception as e:
        print(f"An error occurred while processing {pdf_path}: {e}")
        return {}
    return pages_text

def get_first_page_text(pages_text):
    """Get text from the first page"""
    if not pages_text:
        return None
    first_page_num = min(pages_text.keys())
    return pages_text[first_page_num]

def filter_and_combine_consecutive_pages(pages_text, keywords):
    """Filter pages by keywords and combine consecutive pages
    
    Returns:
        Tuple of (combined_texts, page_numbers)
        - combined_texts: List of combined text blocks
        - page_numbers: List of page number lists for each text block
    """
    relevant_pages = []
    for page_num, text in pages_text.items():
        if any(keyword.lower() in text.lower() for keyword in keywords):
            relevant_pages.append(page_num)

    if not relevant_pages:
        print("No relevant pages found based on keywords.")
        return [], []

    print(f"Relevant pages found: {relevant_pages}")
    relevant_pages.sort()

    # Group consecutive pages
    consecutive_groups = []
    current_group = [relevant_pages[0]]
    for i in range(1, len(relevant_pages)):
        current_page = relevant_pages[i]
        previous_page = relevant_pages[i-1]
        if current_page == previous_page + 1:
            current_group.append(current_page)
        else:
            consecutive_groups.append(current_group)
            current_group = [current_page]
    consecutive_groups.append(current_group)

    print(f"Consecutive page groups: {consecutive_groups}")

    # Combine text from groups and track page numbers
    combined_texts = []
    page_numbers_list = []
    
    for group in consecutive_groups:
        if len(group) == 1:
            page_num = group[0]
            combined_text = f"--- Content from Page {page_num} ---\n{pages_text[page_num]}"
            print(f"Single relevant page: {page_num}")
        else:
            combined_text = ""
            for page_num in group:
                combined_text += f"--- Content from Page {page_num} ---\n{pages_text[page_num]}\n\n"
            print(f"Combined consecutive pages: {group}")
        
        combined_texts.append(combined_text)
        page_numbers_list.append(group)

    return combined_texts, page_numbers_list