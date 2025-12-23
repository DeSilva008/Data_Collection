import os
import re
import pandas as pd

# --- CONFIGURATION ---
INPUT_FOLDER = 'input_files'
OUTPUT_FILE = 'Extracted_Reviews_Master.xlsx'
MAX_REVIEWS_PER_FILE = 5

def extract_data_from_file(file_path):
    # 1. ROBUST FILE READING
    # Try UTF-8 first, fallback to Latin-1 (common for web scrapes)
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            content = f.read()
    except UnicodeDecodeError:
        with open(file_path, 'r', encoding='latin-1') as f:
            content = f.read()
    except Exception as e:
        print(f"Error reading {os.path.basename(file_path)}: {e}")
        return []

    # 2. GLOBAL METADATA EXTRACTION (Per User)
    
    # Extract Display Name (Line starting with #)
    # Example: "# Paradise697295"
    name_match = re.search(r'^#\s+(.*)', content, re.MULTILINE)
    display_name = name_match.group(1).strip() if name_match else "Unknown"

    # Extract Handle
    # Usually appears on the line immediately following the Name
    handle = "Unknown"
    if name_match:
        # Find the text position where the name ends
        start_pos = name_match.end()
        # Look at the next 50 characters
        next_chunk = content[start_pos:start_pos+100]
        # Valid handles usually appear on their own line right after
        lines = [line.strip() for line in next_chunk.split('\n') if line.strip()]
        if lines:
            handle = lines[0]

    # Extract Join Date
    # Example: "Joined in Feb 2017"
    join_match = re.search(r'Joined in ([A-Za-z]{3} \d{4})', content)
    join_date = join_match.group(1) if join_match else "N/A"

    # Extract Contributions
    # Example: "Contributions [11]"
    contrib_match = re.search(r'Contributions\s*\[([\d,]+)\]', content)
    contributions = contrib_match.group(1).replace(',', '') if contrib_match else "0"

    # 3. REVIEW EXTRACTION LOOP
    extracted_reviews = []
    
    # Regex Explanation for your specific file structure:
    # \[                           -> Start of block
    # (\d+(?:\.\d+)?) of 5 bubbles -> Capture Rating (e.g. "5" or "4.5")
    # \s*\\\s* -> Delimiter " \ "
    # (.*?)                        -> Capture Title
    # \s*\\\s* -> Delimiter " \ "
    # (.*?)                        -> Capture Body Text
    # \s*\\\s* -> Delimiter " \ " (Optional, sometimes implies date follows)
    # (?:Date of stay:|Date of experience:)\s*(.*?) -> Capture Date (handles both labels)
    # \]                           -> End of block
    
    review_pattern = re.compile(
        r'\['                                      # Start bracket
        r'(\d+(?:\.\d+)?) of 5 bubbles'            # 1. Rating
        r'\s*\\\s*'                                # Delimiter
        r'(.*?)'                                   # 2. Title
        r'\s*\\\s*'                                # Delimiter
        r'(.*?)'                                   # 3. Text
        r'(?:\s*\\\s*)?'                           # Optional Delimiter before date
        r'(?:Date of stay:|Date of experience:)\s*'# Date Label
        r'(.*?)'                                   # 4. Date
        r'\]',                                     # End bracket
        re.DOTALL
    )

    # Find all matches in the file
    matches = review_pattern.finditer(content)
    
    # Convert iterator to list to handle indexing
    match_list = list(matches)

    # Only process the first 5 reviews
    for i, match in enumerate(match_list):
        if i >= MAX_REVIEWS_PER_FILE:
            break
            
        rating, title, text, date = match.groups()
        
        # CLEANUP
        clean_text = text.replace('\n', ' ').strip()
        clean_title = title.replace('\n', ' ').strip()
        
        # 4. TARGET HOTEL EXTRACTION (Look-Ahead Logic)
        # The hotel info is NOT in the review block. It follows it.
        # We look at the text segment starting immediately after this review's closing bracket.
        
        target_hotel = "Unknown"
        
        # Start searching from where the review match ended
        search_start_pos = match.end()
        # Limit search to next 1000 chars to avoid reading into next review
        post_review_chunk = content[search_start_pos:search_start_pos+1000]
        
        # Pattern 1: [Hotel Name \ Rating ... ] (Common in your files)
        # Pattern 2: [Hotel Name](http...) (Link format)
        
        # We look for the first bracketed item that looks like a Hotel block
        # Usually format: [Name \ ... \ ... bubbles]
        hotel_match = re.search(r'\n\[(.*?)\s*\\', post_review_chunk)
        
        if hotel_match:
            target_hotel = hotel_match.group(1).strip()
        else:
            # Fallback: Look for standard markdown link format [Name](http...)
            link_match = re.search(r'\[(.*?)\]\(http.*?Hotel_Review.*?\)', post_review_chunk)
            if link_match:
                target_hotel = link_match.group(1).strip()

        extracted_reviews.append({
            'Source File': os.path.basename(file_path),
            'User Display Name': display_name,
            'Username/Handle': handle,
            'Join Date': join_date,
            'Total Contributions': contributions,
            'Review Title': clean_title,
            'Review Date': date.strip(),
            'Rating': rating,
            'Review Text': clean_text,
            'Target Hotel': target_hotel
        })

    return extracted_reviews

def main():
    if not os.path.exists(INPUT_FOLDER):
        print(f"Error: Folder '{INPUT_FOLDER}' not found.")
        return

    all_data = []
    
    # Get all files (ignoring hidden ones)
    files = [f for f in os.listdir(INPUT_FOLDER) if os.path.isfile(os.path.join(INPUT_FOLDER, f)) and not f.startswith('.')]
    total_files = len(files)
    
    print(f"Found {total_files} files. Starting extraction...")

    for index, filename in enumerate(files):
        # Progress indicator every 100 files
        if index % 100 == 0:
            print(f"Processing... ({index}/{total_files})")
            
        file_path = os.path.join(INPUT_FOLDER, filename)
        file_data = extract_data_from_file(file_path)
        all_data.extend(file_data)

    # Save to Excel
    if all_data:
        print(f"Extraction complete. Writing {len(all_data)} rows to Excel...")
        df = pd.DataFrame(all_data)
        df.to_excel(OUTPUT_FILE, index=False)
        print(f"Success! Data saved to: {OUTPUT_FILE}")
    else:
        print("No data extracted. Check file formats.")

if __name__ == "__main__":
    main()