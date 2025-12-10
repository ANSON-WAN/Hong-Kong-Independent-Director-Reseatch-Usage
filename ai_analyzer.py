"""DeepSeek AI integration for text analysis - Enhanced version"""
import json
import re
from datetime import datetime
from openai import OpenAI
from config import get_deepseek_token, get_deepseek_model

def initialize_deepseek():
    """Initialize DeepSeek with API key"""
    api_key = get_deepseek_token()
    model_name = get_deepseek_model()
    
    client = OpenAI(
        api_key=api_key,
        base_url="https://api.deepseek.com/v1"
    )
    
    print(f"Using DeepSeek model: {model_name}")
    return client, model_name

def extract_company_info_from_first_page(first_page_text):
    """Extract company name and stock code from first page"""
    prompt = (
        "You are a data extraction assistant. Extract company information from the provided text.\n\n"
        "Return ONLY valid JSON format with this exact structure:\n"
        "{\n"
        "    \"stock_code\": \"stock code or ticker symbol (e.g., 700, 1398, AAPL)\",\n"
        "    \"company_name\": \"full company name\",\n"
        "    \"confidence\": \"high/medium/low\"\n"
        "}\n\n"
        "Use \"Not specified\" if information is not found.\n"
        "Only extract information that is clearly stated in the text.\n\n"
        "Text to analyze:\n" + first_page_text
    )
    
    try:
        print(f"Initializing DeepSeek AI model for company identification...")
        client, model_name = initialize_deepseek()
        
        response = client.chat.completions.create(
            model=model_name,
            messages=[
                {"role": "user", "content": prompt}
            ],
            temperature=0.1,
            max_tokens=500,
            top_p=0.8,
            response_format={"type": "json_object"}
        )

        generated_text = response.choices[0].message.content.strip()
        print(f"Raw AI response preview: {generated_text[:200]}...")
        
        # Extract JSON from response
        json_start = generated_text.find('{')
        json_end = generated_text.rfind('}') + 1

        if json_start != -1 and json_end != 0:
            json_str = generated_text[json_start:json_end]
            try:
                company_info = json.loads(json_str)
                print("✅ Successfully extracted company info")
                return company_info
            except json.JSONDecodeError as e:
                print(f"❌ Failed to parse JSON: {e}")
                return None
        else:
            print("❌ No JSON found in response.")
            return None
            
    except Exception as e:
        print(f"❌ Error calling DeepSeek AI API: {e}")
        return None

def send_to_deepseek_for_analysis(text_blocks, page_numbers=None):
    """Send text blocks to DeepSeek AI for analysis with enhanced age and gender detection
    
    Args:
        text_blocks: List of text content blocks
        page_numbers: List of page numbers corresponding to text blocks
    """
    combined_text = "\n\n".join(text_blocks)
    
    # Clean the text
    combined_text = combined_text.replace('"', "'")
    combined_text = combined_text.replace('\\', '/')
    
    # Limit text size
    if len(combined_text) > 15000:
        combined_text = combined_text[:15000] + "... [text truncated]"

    # Get current year for age calculation
    current_year = datetime.now().year

    prompt = (
        "You are a data extraction assistant specializing in board director information extraction for research on gender equality. "
        "Extract ONLY the Independent Non-Executive Director information from the provided text.\n\n"
        
        "## CRITICAL RULES FOR AGE EXTRACTION:\n"
        "1. **Direct Age**: If age is stated directly (e.g., 'aged 45', '52 years old'), use that number.\n"
        "2. **Birth Year**: If text says 'born in [year]' or 'born on [date]', calculate age as: " + str(current_year) + " - birth_year.\n"
        "   Examples:\n"
        "   - 'Mr. John Smith, born in 1970' → Age = " + str(current_year) + " - 1970 = " + str(current_year - 1970) + "\n"
        "   - 'Ms. Jane Doe (born on 15 May 1985)' → Age = " + str(current_year) + " - 1985 = " + str(current_year - 1985) + "\n"
        "3. **Word Descriptions**: If age is described in words (e.g., 'in his fifties', 'early sixties'), estimate:\n"
        "   - 'early [decade]' = decade + 2 (e.g., 'early fifties' = 52)\n"
        "   - 'mid [decade]' = decade + 5 (e.g., 'mid fifties' = 55)\n"
        "   - 'late [decade]' = decade + 8 (e.g., 'late fifties' = 58)\n"
        "   - '[decade]' without modifier = decade + 5 (e.g., 'in his sixties' = 65)\n"
        "4. **No Age Info**: If no age information exists, use empty string ''.\n\n"
        
        "## CRITICAL RULES FOR GENDER DETECTION:\n"
        "1. **Explicit Titles**: 'Mr.', 'Sir', 'Lord' = Male | 'Ms.', 'Mrs.', 'Miss', 'Madam', 'Dame', 'Lady' = Female\n"
        "2. **Pronouns in Context**: Analyze surrounding sentences:\n"
        "   - 'he', 'him', 'his', 'himself' = Male\n"
        "   - 'she', 'her', 'hers', 'herself' = Female\n"
        "   Example: 'John Smith joined in 2020. He has extensive experience...' → Male\n"
        "3. **First Names**: Use common name patterns as LAST resort:\n"
        "   - Male names: John, Michael, David, William, James, Robert, etc.\n"
        "   - Female names: Mary, Patricia, Jennifer, Linda, Elizabeth, Susan, etc.\n"
        "4. **Context Clues**: Look for phrases like:\n"
        "   - 'the first woman to...', 'female leader' → Female\n"
        "   - 'the first man to...', 'male executive' → Male\n"
        "5. **Confidence**: If uncertain after all methods, use 'Not specified'.\n\n"
        
        "Return ONLY valid JSON format with this exact structure:\n"
        "{\n"
        "    \"stock_code\": \"stock code\",\n"
        "    \"company_name\": \"company name\",\n"
        "    \"year\": \"year\",\n"
        "    \"board_size\": \"total number of board members\",\n"
        "    \"number_of_females\": \"number of female board members\",\n"
        "    \"number_of_ineds\": \"number of independent non-executive directors\",\n"
        "    \"directors\": [\n"
        "        {\n"
        "            \"name\": \"director full name\",\n"
        "            \"gender\": \"Male/Female (use detection rules above)\",\n"
        "            \"age\": \"calculated age as numeric value (use extraction rules above)\",\n"
        "            \"age_source\": \"direct/birth_year/description/not_found (how age was determined)\",\n"
        "            \"birth_year\": \"year if mentioned (optional)\",\n"
        "            \"education\": \"education level\",\n"
        "            \"professional_qualifications\": \"qualifications\",\n"
        "            \"salary_allowance\": \"amount\",\n"
        "            \"salary_currency\": \"currency\",\n"
        "            \"salary_hkd\": \"salary in HKD\",\n"
        "            \"share_based_compensation\": \"amount\",\n"
        "            \"share_currency\": \"currency\",\n"
        "            \"share_hkd\": \"share compensation in HKD\",\n"
        "            \"other_compensation\": \"amount\",\n"
        "            \"other_currency\": \"currency\",\n"
        "            \"other_hkd\": \"other compensation in HKD\",\n"
        "            \"comments\": \"any comments or adjustments\",\n"
        "            \"remark\": \"additional remarks\"\n"
        "        }\n"
        "    ]\n"
        "}\n\n"
        
        "**IMPORTANT NOTES:**\n"
        "- For age: ALWAYS apply the calculation rules above. Never leave age blank if birth year is mentioned.\n"
        "- For gender: Use pronouns and context, not just titles. Be thorough in checking surrounding text.\n"
        "- Use empty string '' for truly missing numeric values (not 'Not specified').\n"
        "- Use 'Not specified' for missing text information.\n"
        "- Only extract information that is clearly stated or can be reliably calculated.\n\n"
        
        "Text to analyze:\n" + combined_text
    )

    try:
        print(f"Initializing DeepSeek AI model...")
        client, model_name = initialize_deepseek()
        
        response = client.chat.completions.create(
            model=model_name,
            messages=[
                {"role": "user", "content": prompt}
            ],
            temperature=0.1,  # Low temperature for consistent extraction
            max_tokens=4000,  # Increased for detailed analysis
            top_p=0.8,
            response_format={"type": "json_object"}
        )

        generated_text = response.choices[0].message.content.strip()
        print(f"Raw AI response preview: {generated_text[:300]}...")
        
        # Extract JSON from response
        json_start = generated_text.find('{')
        json_end = generated_text.rfind('}') + 1

        if json_start != -1 and json_end != 0:
            json_str = generated_text[json_start:json_end]
            try:
                ai_data = json.loads(json_str)
                
                # Post-process to validate age calculations
                if 'directors' in ai_data:
                    for director in ai_data['directors']:
                        # If birth_year exists but age is missing, calculate it
                        if director.get('birth_year') and not director.get('age'):
                            try:
                                birth_year = int(director['birth_year'])
                                director['age'] = str(current_year - birth_year)
                                director['age_source'] = 'birth_year'
                                print(f"✅ Calculated age for {director.get('name')}: {director['age']} (born {birth_year})")
                            except (ValueError, TypeError):
                                pass
                
                # Add page numbers if provided
                if page_numbers:
                    ai_data['extracted_page_numbers'] = page_numbers
                
                print("✅ Successfully parsed JSON response")
                return ai_data
            except json.JSONDecodeError as e:
                print(f"❌ Failed to parse JSON: {e}")
                print(f"JSON string: {json_str}")
                return None
        else:
            print("❌ No JSON found in response.")
            return None
            
    except Exception as e:
        print(f"❌ Error calling DeepSeek AI API: {e}")
        return None