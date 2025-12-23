import pandas as pd

# --- CONFIGURATION ---
# Replace these with your actual file names
EXISTING_FILE = 'Anantara Kaluthara Resort - sample.xlsx'  # The wide file with user info
REVIEWS_FILE = 'Extracted_Reviews_Wide_Format.xlsx'    # The file with the reviews you just scraped
OUTPUT_FILE = 'merged_master_data.xlsx'

# Replace these with the actual column headers in your Excel files
# Make sure these match EXACTLY what is in your Excel header row
KEY_COL_EXISTING = 'user/username'  # Column name in the existing file
KEY_COL_REVIEWS = 'Username/Handle'      # Column name in the reviews file

# --- STEP 1: LOAD DATA ---
print("Loading files...")
df_existing = pd.read_excel(EXISTING_FILE)
df_reviews = pd.read_excel(REVIEWS_FILE)

print(f"Existing rows: {len(df_existing)}")
print(f"Review rows: {len(df_reviews)}")

# --- STEP 2: PREPROCESS KEYS (CRITICAL FOR ACCURACY) ---
# We create temporary 'match_key' columns to ensure safe merging without altering original data
# This handles issues like "User123" vs "user123 " (space at end)

df_existing['match_key'] = df_existing[KEY_COL_EXISTING].astype(str).str.strip().str.lower()
df_reviews['match_key'] = df_reviews[KEY_COL_REVIEWS].astype(str).str.strip().str.lower()

# Check for duplicates in the reviews file (Optional but recommended)
# If a user has multiple reviews, this will duplicate the user row in the final file.
# If you only want the LATEST review, uncomment the next line:
# df_reviews = df_reviews.drop_duplicates(subset='match_key', keep='last')

# --- STEP 3: MERGE DATA ---
# 'how=left' means keep ALL rows from existing file, and only add info where a match is found
df_merged = pd.merge(
    df_existing, 
    df_reviews, 
    on='match_key', 
    how='left', 
    suffixes=('', '_new') # If columns have same names, new ones get '_new'
)

# --- STEP 4: CLEANUP & VALIDATION ---
# Remove the temporary matching key
df_merged.drop(columns=['match_key'], inplace=True)

# Count how many matches were successful
# Assuming 'Review Text' is a column in your reviews file. Change 'Review Text' to whatever your column is.
# If the merge failed for a row, the review columns will be Empty (NaN).
matched_count = df_merged[KEY_COL_REVIEWS].notna().sum()

print("-" * 30)
print(f"Total User Rows in Master File: {len(df_merged)}")
print(f"Successful Matches found: {matched_count}")
print(f"Users with NO matching review: {len(df_merged) - matched_count}")
print("-" * 30)

# --- STEP 5: SAVE ---
df_merged.to_excel(OUTPUT_FILE, index=False)
print(f"Successfully saved to {OUTPUT_FILE}")