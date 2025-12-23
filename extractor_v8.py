import os
import re
import pandas as pd

# --- CONFIGURATION ---
INPUT_FOLDER = 'input_files'
OUTPUT_FILE = 'Extracted_Reviews_V8.xlsx'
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

    # --- 2. REVIEW EXTRACTION LOOP ---
    extracted_reviews = []
    
    # Regex: [Rating \ Title \ Text \ Date]
    # Includes "Date of visit" fix
    review_pattern = re.compile(
        r'\['                                      
        r'(\d+(?:\.\d+)?) of 5 bubbles'             # 1. Rating
        r'\s*\\\s*'                                 
        r'(.*?)'                                    # 2. Title
        r'\s*\\\s*'                                 
        r'(.*?)'                                    # 3. Text
        r'\s*\\\s*'                                 
        r'(?:Date of stay:|Date of experience:|Date of visit:)\s*' 
        r'(.*?)'                                    # 4. Date
        r'\]',                                      
        re.DOTALL
    )

    matches = list(review_pattern.finditer(content))

    for i, match in enumerate(matches):
        if i >= MAX_REVIEWS_PER_FILE:
            break
            
        rating, title, text, date = match.groups()
        
        # --- NEW STEP: EXTRACT REVIEW LINK ---
        review_url = "N/A"
        
        # We look strictly BEFORE the review block starts
        review_start_index = match.start()
        
        # Look at the previous 500 characters
        pre_review_chunk = content[max(0, review_start_index-500):review_start_index]
        
        # Find the LAST link in that chunk that contains "ShowUserReviews"
        # Pattern: (http://...ShowUserReviews...)
        link_matches = list(re.finditer(r'\((http.*?ShowUserReviews.*?)\)', pre_review_chunk))
        
        if link_matches:
            # Take the last one found (closest to our review)
            review_url = link_matches[-1].group(1)

        # --- 3. TARGET HOTEL BLOCK ---
        target_hotel = "Unknown"
        hotel_rating = "N/A"
        hotel_total_reviews = "0"
        
        search_start = match.end()
        post_review_chunk = content[search_start:search_start+2000]
        
        hotel_match = re.search(
            r'\n\[(.*?)\s*\\\s*(\d+\.?\d*).*?\(([\d,]+)\)', 
            post_review_chunk, 
            re.DOTALL
        )
        
        hotel_block_end_relative = 0
        
        if hotel_match:
            target_hotel = hotel_match.group(1).strip()
            hotel_rating = hotel_match.group(2).strip()
            hotel_total_reviews = hotel_match.group(3).replace(',', '')
            hotel_block_end_relative = hotel_match.end()
        else:
            link_match = re.search(r'\[(.*?)\]\(http.*?Hotel_Review.*?\)', post_review_chunk)
            if link_match:
                target_hotel = link_match.group(1).strip()
                hotel_block_end_relative = link_match.end()

        # --- 4. HELPFUL VOTES ---
        helpful_votes = "0"
        if hotel_block_end_relative > 0:
            vote_search_area = post_review_chunk[hotel_block_end_relative : hotel_block_end_relative+300]
            vote_match = re.search(r'(\d+)\s+Helpful vote', vote_search_area, re.IGNORECASE)
            
            if vote_match:
                helpful_votes = vote_match.group(1)
            else:
                vote_match_simple = re.search(r'(\d+)\s+vote', vote_search_area, re.IGNORECASE)
                if vote_match_simple:
                    helpful_votes = vote_match_simple.group(1)

        extracted_reviews.append({
            'Source File': os.path.basename(file_path),
            'User Display Name': display_name,
            'Username/Handle': handle,
            'Join Date': join_date,
            'Total Contributions': contributions,
            'Review Title': title.replace('\n', ' ').strip(),
            'Review Date': date.strip(),
            'Review Rating': rating,
            'Review URL': review_url,  # <--- NEW COLUMN
            'Helpful Votes': helpful_votes,
            'Review Text': text.replace('\n', ' ').strip(),
            'Target Hotel': target_hotel,
            'Hotel Rating': hotel_rating,
            'Hotel Total Reviews': hotel_total_reviews
        })

    return extracted_reviews

def main():
    if not os.path.exists(INPUT_FOLDER):
        print(f"Error: Directory '{INPUT_FOLDER}' does not exist.")
        return

    all_data = []
    files = [f for f in os.listdir(INPUT_FOLDER) if os.path.isfile(os.path.join(INPUT_FOLDER, f)) and not f.startswith('.')]
    
    print(f"Processing {len(files)} files...")

    for index, filename in enumerate(files):
        if index % 50 == 0: print(f"  -> File {index}/{len(files)}")
        file_path = os.path.join(INPUT_FOLDER, filename)
        all_data.extend(extract_data_from_file(file_path))

    if all_data:
        df = pd.DataFrame(all_data)
        
        cols = [
            'Source File', 'User Display Name', 'Username/Handle', 'Join Date', 
            'Total Contributions', 'Target Hotel', 'Hotel Rating', 'Hotel Total Reviews',
            'Review Date', 'Review Rating', 'Review URL', 'Helpful Votes', 
            'Review Title', 'Review Text'
        ]
        final_cols = [c for c in cols if c in df.columns]
        df = df[final_cols]
        
        df.to_excel(OUTPUT_FILE, index=False)
        print(f"\nCompleted. Extracted {len(all_data)} rows.")
        print(f"Saved to: {OUTPUT_FILE}")
    else:
        print("No data extracted.")

if __name__ == "__main__":
    main()