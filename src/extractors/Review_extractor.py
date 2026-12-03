import os
import re
import pandas as pd

# --- CONFIGURATION ---
INPUT_FOLDER = 'input_files'
OUTPUT_FILE = '18. Extracted_Reviews_Wide_Format.xlsx'
MAX_REVIEWS = 5

def extract_data_from_file(file_path):
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            content = f.read()
    except UnicodeDecodeError:
        try:
            with open(file_path, 'r', encoding='latin-1') as f:
                content = f.read()
        except:
            return None

    # --- 1. USER METADATA ---
    
    # A. Extract Handle 
    # Matches: tripadvisor.com/Profile/UserHandle) -> captures "UserHandle"
    handle = "Unknown"
    handle_match = re.search(r'tripadvisor\.com/Profile/([^/?#\s"\)]+)', content, re.IGNORECASE)
    if handle_match:
        handle = handle_match.group(1).strip()

    # B. Extract Display Name
    display_name = "Unknown"
    
    # Priority 1: Look for the Markdown Header (Common in your new files: "# username")
    header_name_match = re.search(r'^#\s+(.*?)$', content, re.MULTILINE)
    
    # Priority 2: Look for [Name](link) wrote a review
    wrote_review_match = re.search(r'\[([^]]+?)\]\(http.*?Profile/.*?\)\s+wrote a review', content)

    # Priority 3: Intro section fallback
    intro_match = re.search(r'Joined in.*?\n\n\[(.*?)\]', content, re.DOTALL)

    if wrote_review_match:
        display_name = wrote_review_match.group(1).strip()
    elif header_name_match and "Tripadvisor" not in header_name_match.group(1): 
        # Ensure we didn't accidentally grab the "# Tripadvisor" logo text
        display_name = header_name_match.group(1).strip()
    elif intro_match:
        display_name = intro_match.group(1).strip()

    # C. Other Metadata
    join_match = re.search(r'Joined in ([A-Za-z]{3} \d{4})', content)
    join_date = join_match.group(1) if join_match else "N/A"

    contrib_match = re.search(r'Contributions\s*\[([\d,]+)\]', content)
    contributions = contrib_match.group(1).replace(',', '') if contrib_match else "0"

    # Initialize Record
    user_record = {
        'Source File': os.path.basename(file_path),
        'User Display Name': display_name,
        'Username/Handle': handle,
        'Join Date': join_date,
        'Total Contributions': contributions
    }

    # --- 2. REVIEW EXTRACTION LOOP ---
    # Upgraded Regex: Handles the " \ " separator more robustly for both file types
    review_pattern = re.compile(
        r'\['                                     
        r'(\d+(?:\.\d+)?) of 5 bubbles'             # Group 1: Rating
        r'\s*\\\s*'                                 
        r'(.*?)'                                    # Group 2: Title
        r'\s*\\\s*'                                 
        r'(.*?)'                                    # Group 3: Text
        r'\s*\\\s*'                                 
        r'(?:Date of stay:|Date of experience:|Date of visit:)\s*' 
        r'(.*?)'                                    # Group 4: Date
        r'\]',                                      
        re.DOTALL
    )

    matches = list(review_pattern.finditer(content))

    # Loop exactly MAX_REVIEWS times
    for i in range(MAX_REVIEWS):
        prefix = f"Review_{i+1}" 
        
        if i < len(matches):
            match = matches[i]
            rating, title, text, date = match.groups()
            
            # --- A. URL LOOKBACK ---
            review_url = "N/A"
            review_start_index = match.start()
            # Look backwards 1500 chars to find the link (expanded range for safety)
            pre_review_chunk = content[max(0, review_start_index-1500):review_start_index]
            link_matches = list(re.finditer(r'\((http.*?ShowUserReviews.*?)\)', pre_review_chunk))
            if link_matches:
                review_url = link_matches[-1].group(1)

            # --- B. HOTEL BLOCK & LOCATION (UPGRADED) ---
            target_hotel = "Unknown"
            hotel_location = "Unknown"
            hotel_rating = "N/A"
            hotel_total_reviews = "0"
            
            search_start = match.end()
            post_review_chunk = content[search_start:search_start+2500]
            
            # UPGRADED REGEX: 
            # 1. Uses \s*\[ instead of \n\[ to handle different spacing/newlines.
            # 2. The .*? before the review count \(\d+\) flexibly eats the extra "bubbles" text in new files.
            hotel_match = re.search(
                r'\s*\[(.*?)\s*\\\s*(\d+\.?\d*).*?\(([\d,]+)\)\s*\\\s*(.*?)\]', 
                post_review_chunk, 
                re.DOTALL
            )
            
            hotel_block_end_relative = 0
            
            if hotel_match:
                target_hotel = hotel_match.group(1).strip()
                hotel_rating = hotel_match.group(2).strip()
                hotel_total_reviews = hotel_match.group(3).replace(',', '')
                hotel_location = hotel_match.group(4).strip()
                hotel_block_end_relative = hotel_match.end()
            else:
                # Fallback: simple link detection if the full stats block is missing
                link_match = re.search(r'\[(.*?)\]\(http.*?Hotel_Review.*?\)', post_review_chunk)
                if link_match:
                    target_hotel = link_match.group(1).strip()
                    hotel_block_end_relative = link_match.end()

            # --- C. HELPFUL VOTES ---
            helpful_votes = "0"
            if hotel_block_end_relative > 0:
                vote_search_area = post_review_chunk[hotel_block_end_relative : hotel_block_end_relative+500]
                vote_match = re.search(r'(\d+)\s+Helpful vote', vote_search_area, re.IGNORECASE)
                if vote_match:
                    helpful_votes = vote_match.group(1)
                else:
                    vote_match_simple = re.search(r'(\d+)\s+vote', vote_search_area, re.IGNORECASE)
                    if vote_match_simple:
                        helpful_votes = vote_match_simple.group(1)

            # --- POPULATE ROW ---
            user_record[f"{prefix}_Target_Hotel"] = target_hotel
            user_record[f"{prefix}_Location"] = hotel_location
            user_record[f"{prefix}_Hotel_Rating"] = hotel_rating
            user_record[f"{prefix}_Hotel_Reviews"] = hotel_total_reviews
            user_record[f"{prefix}_Date"] = date.strip()
            user_record[f"{prefix}_Rating"] = rating
            user_record[f"{prefix}_Helpful_Votes"] = helpful_votes
            user_record[f"{prefix}_Title"] = title.replace('\n', ' ').strip()
            user_record[f"{prefix}_Text"] = text.replace('\n', ' ').strip()
            user_record[f"{prefix}_URL"] = review_url 
            
        else:
            # Empty columns if fewer than 5 reviews
            user_record[f"{prefix}_Target_Hotel"] = ""
            user_record[f"{prefix}_Location"] = ""
            user_record[f"{prefix}_Hotel_Rating"] = ""
            user_record[f"{prefix}_Hotel_Reviews"] = ""
            user_record[f"{prefix}_Date"] = ""
            user_record[f"{prefix}_Rating"] = ""
            user_record[f"{prefix}_Helpful_Votes"] = ""
            user_record[f"{prefix}_Title"] = ""
            user_record[f"{prefix}_Text"] = ""
            user_record[f"{prefix}_URL"] = ""

    return user_record

def main():
    if not os.path.exists(INPUT_FOLDER):
        print(f"Error: Directory '{INPUT_FOLDER}' does not exist.")
        return

    all_records = []
    files = [f for f in os.listdir(INPUT_FOLDER) if os.path.isfile(os.path.join(INPUT_FOLDER, f)) and not f.startswith('.')]
    
    print(f"Processing {len(files)} files...")

    for index, filename in enumerate(files):
        if index % 50 == 0: print(f"   -> File {index}/{len(files)}")
        file_path = os.path.join(INPUT_FOLDER, filename)
        record = extract_data_from_file(file_path)
        if record:
            all_records.append(record)

    if all_records:
        df = pd.DataFrame(all_records)
        
        # --- DEFINE COLUMN ORDER ---
        cols = ['Source File', 'User Display Name', 'Username/Handle', 'Join Date', 'Total Contributions']
        
        for i in range(1, MAX_REVIEWS + 1):
            p = f"Review_{i}"
            cols.extend([
                f"{p}_Target_Hotel",
                f"{p}_Location",
                f"{p}_Hotel_Rating",
                f"{p}_Hotel_Reviews",
                f"{p}_Date",
                f"{p}_Rating",
                f"{p}_Helpful_Votes",
                f"{p}_Title",
                f"{p}_Text",
                f"{p}_URL"
            ])
            
        final_cols = [c for c in cols if c in df.columns]
        df = df[final_cols]
        
        df.to_excel(OUTPUT_FILE, index=False)
        print(f"\nCompleted. Extracted {len(all_records)} user profiles.")
        print(f"Saved to: {OUTPUT_FILE}")
    else:
        print("No data extracted.")

if __name__ == "__main__":
    main()