import os
import re
import pandas as pd

# --- CONFIGURATION ---
INPUT_FOLDER = 'input_files'
OUTPUT_FILE = 'Extracted_Reviews_V3.xlsx'
MAX_REVIEWS_PER_FILE = 5

def extract_data_from_file(file_path):
    try:
        # Try UTF-8 first, fallback to Latin-1
        with open(file_path, 'r', encoding='utf-8') as f:
            content = f.read()
    except UnicodeDecodeError:
        try:
            with open(file_path, 'r', encoding='latin-1') as f:
                content = f.read()
        except:
            return []

    # --- 1. METADATA (User Profile) ---
    
    # Display Name
    name_match = re.search(r'^#\s+(.*)', content, re.MULTILINE)
    display_name = name_match.group(1).strip() if name_match else "Unknown"

    # Handle (Line after name)
    handle = "Unknown"
    if name_match:
        start_pos = name_match.end()
        chunk = content[start_pos:start_pos+100]
        lines = [line.strip() for line in chunk.split('\n') if line.strip()]
        if lines:
            handle = lines[0]

    # Join Date
    join_match = re.search(r'Joined in ([A-Za-z]{3} \d{4})', content)
    join_date = join_match.group(1) if join_match else "N/A"

    # Contributions
    contrib_match = re.search(r'Contributions\s*\[([\d,]+)\]', content)
    contributions = contrib_match.group(1).replace(',', '') if contrib_match else "0"

    # --- 2. REVIEW LOOP ---
    extracted_reviews = []
    
    # Pattern to find the Review Block
    # [Rating \ Title \ Text \ Date]
    review_pattern = re.compile(
        r'\['                                      
        r'(\d+(?:\.\d+)?) of 5 bubbles'            # 1. Review Rating
        r'\s*\\\s*'                                
        r'(.*?)'                                   # 2. Title
        r'\s*\\\s*'                                
        r'(.*?)'                                   # 3. Text
        r'(?:\s*\\\s*)?'                           
        r'(?:Date of stay:|Date of experience:)\s*'
        r'(.*?)'                                   # 4. Date
        r'\]',                                     
        re.DOTALL
    )

    matches = list(review_pattern.finditer(content))

    for i, match in enumerate(matches):
        if i >= MAX_REVIEWS_PER_FILE:
            break
            
        rating, title, text, date = match.groups()
        
        # Cleanup
        clean_text = text.replace('\n', ' ').strip()
        clean_title = title.replace('\n', ' ').strip()
        
        # --- 3. TARGET HOTEL & HOTEL RATING ---
        target_hotel = "Unknown"
        hotel_rating = "N/A"
        
        search_start = match.end()
        post_review_chunk = content[search_start:search_start+1500]
        
        # Look for the Hotel Block: [Hotel Name \ Hotel Rating \ ...]
        # Example: [Occidental Paradise Dambulla \ 4.6 \ 4.6 of 5 bubbles ...]
        hotel_match = re.search(r'\n\[(.*?)\s*\\\s*(\d+\.?\d*)', post_review_chunk)
        
        if hotel_match:
            target_hotel = hotel_match.group(1).strip()
            hotel_rating = hotel_match.group(2).strip()
        else:
            # Fallback for link format if needed
            link_match = re.search(r'\[(.*?)\]\(http.*?Hotel_Review.*?\)', post_review_chunk)
            if link_match:
                target_hotel = link_match.group(1).strip()

        # --- 4. HELPFUL VOTE COUNT ---
        # Logic: Look for the word "Helpful" in the text following the review/hotel.
        # TripAdvisor usually formats it as: "5 votes \n Helpful" OR just "Helpful" (if 0).
        helpful_votes = "0"
        
        # We look for a digit pattern immediately preceding the word "Helpful"
        # The chunk usually contains "Helpful \n Save \n Share"
        
        # Find "Helpful" in the chunk
        helpful_loc = post_review_chunk.find("Helpful")
        if helpful_loc != -1:
            # Look at the text strictly BEFORE "Helpful" (up to 50 chars back)
            pre_helpful_text = post_review_chunk[max(0, helpful_loc-50):helpful_loc]
            
            # Look for patterns like "5 votes" or just a number on the line before
            vote_match = re.search(r'(\d+)\s*(?:vote|votes|person|people)', pre_helpful_text, re.IGNORECASE)
            if vote_match:
                helpful_votes = vote_match.group(1)

        extracted_reviews.append({
            'Source File': os.path.basename(file_path),
            'User Display Name': display_name,
            'Username/Handle': handle,
            'Join Date': join_date,
            'Total Contributions': contributions,
            'Review Title': clean_title,
            'Review Date': date.strip(),
            'Review Rating': rating,
            'Helpful Votes': helpful_votes,   # <--- NEW FIELD
            'Review Text': clean_text,
            'Target Hotel': target_hotel,
            'Hotel Total Rating': hotel_rating # <--- NEW FIELD
        })

    return extracted_reviews

def main():
    if not os.path.exists(INPUT_FOLDER):
        print(f"Error: Folder '{INPUT_FOLDER}' not found.")
        return

    all_data = []
    # Get all files, ignore hidden
    files = [f for f in os.listdir(INPUT_FOLDER) if os.path.isfile(os.path.join(INPUT_FOLDER, f)) and not f.startswith('.')]
    
    print(f"Found {len(files)} files. Extracting...")

    for index, filename in enumerate(files):
        if index % 100 == 0: print(f"Processing... {index}/{len(files)}")
        file_path = os.path.join(INPUT_FOLDER, filename)
        all_data.extend(extract_data_from_file(file_path))

    if all_data:
        df = pd.DataFrame(all_data)
        # Reorder columns for better readability
        cols = ['Source File', 'User Display Name', 'Username/Handle', 'Join Date', 
                'Total Contributions', 'Target Hotel', 'Hotel Total Rating', 
                'Review Date', 'Review Rating', 'Helpful Votes', 'Review Title', 'Review Text']
        # Only use columns that exist (in case of empty data)
        df = df[cols] if set(cols).issubset(df.columns) else df
        
        df.to_excel(OUTPUT_FILE, index=False)
        print(f"Done! Saved {len(all_data)} rows to {OUTPUT_FILE}")
    else:
        print("No data extracted.")

if __name__ == "__main__":
    main()