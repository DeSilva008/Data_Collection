import os
import re
import pandas as pd

# --- CONFIGURATION ---
INPUT_FOLDER = 'input_files'
OUTPUT_FILE = 'Extracted_Reviews_V5.xlsx'
MAX_REVIEWS_PER_FILE = 5

def extract_data_from_file(file_path):
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            content = f.read()
    except UnicodeDecodeError:
        try:
            with open(file_path, 'r', encoding='latin-1') as f:
                content = f.read()
        except:
            return []

    # --- 1. USER METADATA ---
    name_match = re.search(r'^#\s+(.*)', content, re.MULTILINE)
    display_name = name_match.group(1).strip() if name_match else "Unknown"

    handle = "Unknown"
    if name_match:
        start_pos = name_match.end()
        chunk = content[start_pos:start_pos+100]
        lines = [line.strip() for line in chunk.split('\n') if line.strip()]
        if lines:
            handle = lines[0]

    join_match = re.search(r'Joined in ([A-Za-z]{3} \d{4})', content)
    join_date = join_match.group(1) if join_match else "N/A"

    contrib_match = re.search(r'Contributions\s*\[([\d,]+)\]', content)
    contributions = contrib_match.group(1).replace(',', '') if contrib_match else "0"

    # --- 2. REVIEW EXTRACTION ---
    extracted_reviews = []
    
    # Review Pattern: [Rating \ Title \ Text \ Date]
    review_pattern = re.compile(
        r'\['                                      
        r'(\d+(?:\.\d+)?) of 5 bubbles'             
        r'\s*\\\s*'                                 
        r'(.*?)'                                    
        r'\s*\\\s*'                                 
        r'(.*?)'                                    
        r'\s*\\\s*'                                 
        r'(?:Date of stay:|Date of experience:)\s*' 
        r'(.*?)'                                    
        r'\]',                                      
        re.DOTALL
    )

    matches = list(review_pattern.finditer(content))

    for i, match in enumerate(matches):
        if i >= MAX_REVIEWS_PER_FILE:
            break
            
        rating, title, text, date = match.groups()
        
        clean_text = text.replace('\n', ' ').strip()
        clean_title = title.replace('\n', ' ').strip()
        
        # --- 3. TARGET HOTEL, RATING & TOTAL REVIEWS ---
        target_hotel = "Unknown"
        hotel_rating = "N/A"
        hotel_total_reviews = "0"
        
        # Search chunk: End of review -> Next 2000 chars
        search_start = match.end()
        post_review_chunk = content[search_start:search_start+2000]
        
        # NEW REGEX: Captures Name, Rating, AND Total Reviews
        # Structure: [Name \ Rating \ ... \ (Count) ...]
        # Group 1: Name
        # Group 2: Rating
        # Group 3: Total Reviews (inside parentheses)
        hotel_match = re.search(
            r'\n\[(.*?)\s*\\\s*(\d+\.?\d*).*?\(([\d,]+)\)', 
            post_review_chunk, 
            re.DOTALL
        )
        
        hotel_block_end = 0
        
        if hotel_match:
            target_hotel = hotel_match.group(1).strip()
            hotel_rating = hotel_match.group(2).strip()
            hotel_total_reviews = hotel_match.group(3).replace(',', '') # Remove comma for clean number
            hotel_block_end = hotel_match.end()
        else:
            # Fallback (rarely hits if file structure is consistent)
            link_match = re.search(r'\[(.*?)\]\(http.*?Hotel_Review.*?\)', post_review_chunk)
            if link_match:
                target_hotel = link_match.group(1).strip()
                hotel_block_end = link_match.end()

        # --- 4. HELPFUL VOTE COUNT ---
        helpful_votes = "0"
        helpful_btn_index = post_review_chunk.find("Helpful", hotel_block_end)
        
        if helpful_btn_index != -1:
            gap_text = post_review_chunk[hotel_block_end:helpful_btn_index]
            vote_match = re.search(r'(\d+)\s+Helpful vote', gap_text)
            if vote_match:
                helpful_votes = vote_match.group(1)
            else:
                vote_match_simple = re.search(r'(\d+)\s+vote', gap_text)
                if vote_match_simple:
                    helpful_votes = vote_match_simple.group(1)

        extracted_reviews.append({
            'Source File': os.path.basename(file_path),
            'User Display Name': display_name,
            'Username/Handle': handle,
            'Join Date': join_date,
            'Total Contributions': contributions,
            'Review Title': clean_title,
            'Review Date': date.strip(),
            'Review Rating': rating,
            'Helpful Votes': helpful_votes,
            'Review Text': clean_text,
            'Target Hotel': target_hotel,
            'Hotel Rating': hotel_rating,
            'Target Hotel Total Reviews': hotel_total_reviews  # <--- NEW FIELD
        })

    return extracted_reviews

def main():
    if not os.path.exists(INPUT_FOLDER):
        print(f"Error: Folder '{INPUT_FOLDER}' not found.")
        return

    all_data = []
    files = [f for f in os.listdir(INPUT_FOLDER) if os.path.isfile(os.path.join(INPUT_FOLDER, f)) and not f.startswith('.')]
    
    print(f"Found {len(files)} files. Starting extraction...")

    for index, filename in enumerate(files):
        if index % 50 == 0: print(f"Processing... {index}/{len(files)}")
        file_path = os.path.join(INPUT_FOLDER, filename)
        all_data.extend(extract_data_from_file(file_path))

    if all_data:
        df = pd.DataFrame(all_data)
        
        # Define preferred column order
        cols = [
            'Source File', 'User Display Name', 'Username/Handle', 'Join Date', 
            'Total Contributions', 'Target Hotel', 'Hotel Rating', 'Target Hotel Total Reviews',
            'Review Date', 'Review Rating', 'Helpful Votes', 
            'Review Title', 'Review Text'
        ]
        
        # Filter columns to only those that exist
        final_cols = [c for c in cols if c in df.columns]
        df = df[final_cols]
        
        df.to_excel(OUTPUT_FILE, index=False)
        print(f"\nSuccess! Saved {len(all_data)} reviews to {OUTPUT_FILE}")
    else:
        print("No data extracted.")

if __name__ == "__main__":
    main()