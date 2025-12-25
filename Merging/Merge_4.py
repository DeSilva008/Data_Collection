import pandas as pd
import numpy as np
import os

# --- CONFIGURATION ---
EXISTING_FILE = 'Anantara Kaluthara Resort - sample.xlsx'
REVIEWS_FILE  = 'Extracted_Reviews_Wide_Format.xlsx'
OUTPUT_FILE   = 'merged_master_data.xlsx'

KEY_COL_EXISTING = 'user/username'      # Column in the existing wide file
KEY_COL_REVIEWS  = 'Username/Handle'    # Column in the reviews file

# *** CRITICAL: LIST THE COLUMNS YOU WANT TO REPEAT HERE ***
# These must match the headers in your REVIEWS_FILE exactly.
# The script will create: Review Text_1, Review Date_1, Review Text_2, Review Date_2...
COLUMNS_TO_REPEAT = [
    'Review Text', 
    'Review Date', 
    'Review Title', 
    'Rating' 
    # Add any other columns you need here
]

# --- STEP 1: LOAD DATA ---
print("Loading files...")
if not os.path.exists(EXISTING_FILE) or not os.path.exists(REVIEWS_FILE):
    raise FileNotFoundError("One or both input files could not be found.")

df_existing = pd.read_excel(EXISTING_FILE)
df_reviews = pd.read_excel(REVIEWS_FILE)

print(f"Existing rows: {len(df_existing)}")
print(f"Review rows: {len(df_reviews)}")

original_cols = df_existing.columns.tolist()

# --- STEP 2: PREPROCESS KEYS ---
# Create a safe matching key (lowercase, no spaces)
df_existing['match_key'] = df_existing[KEY_COL_EXISTING].astype(str).str.strip().str.lower()
df_reviews['match_key'] = df_reviews[KEY_COL_REVIEWS].astype(str).str.strip().str.lower()

# --- STEP 3: RESHAPE REVIEWS (THE PIVOT) ---
print("Reshaping reviews into wide format (1-5)...")

# 1. Number the reviews for each user (Review 1, Review 2, etc.)
# Note: If you want the LATEST review first, ensure your Excel file is sorted by date before running this.
df_reviews['review_num'] = df_reviews.groupby('match_key').cumcount() + 1

# 2. Filter: Keep only the columns we want to repeat + key + review number
# We also limit to max 5 reviews just in case
df_reviews_limited = df_reviews[df_reviews['review_num'] <= 5].copy()
cols_to_use = COLUMNS_TO_REPEAT + ['match_key', 'review_num']

# Check if columns exist
for col in COLUMNS_TO_REPEAT:
    if col not in df_reviews.columns:
        raise ValueError(f"❌ ERROR: Column '{col}' not found in reviews file. Check spelling in 'COLUMNS_TO_REPEAT'.")

df_subset = df_reviews_limited[cols_to_use]

# 3. Pivot: Turn rows into columns
# This creates a structure like: match_key | Review Text_1 | Review Text_2 ...
df_pivoted = df_subset.pivot(index='match_key', columns='review_num', values=COLUMNS_TO_REPEAT)

# 4. Flatten the column headers (e.g. changes ('Review Text', 1) to 'Review Text_1')
df_pivoted.columns = [f"{col[0]}_{col[1]}" for col in df_pivoted.columns]

# --- STEP 4: ENSURE 5 SLOTS & CORRECT ORDER ---
print("Forcing 5 empty slots and sorting columns...")

final_review_cols = []

# We construct the list of columns we EXPECT to see:
# Review Text_1, Review Date_1, ... Review Text_2, Review Date_2 ...
for i in range(1, 6): # Loop 1 to 5
    for base_col in COLUMNS_TO_REPEAT:
        col_name = f"{base_col}_{i}"
        final_review_cols.append(col_name)

# Identify which columns are missing (e.g. if no one had a 5th review)
missing_cols = [c for c in final_review_cols if c not in df_pivoted.columns]

# Create empty columns for the missing ones efficiently
if missing_cols:
    df_missing = pd.DataFrame(np.nan, index=df_pivoted.index, columns=missing_cols)
    df_pivoted = pd.concat([df_pivoted, df_missing], axis=1)

# Enforce the specific order: Review 1 block -> Review 2 block -> etc.
df_pivoted = df_pivoted[final_review_cols]

# --- STEP 5: MERGE ---
print("Merging data...")
df_merged = pd.merge(df_existing, df_pivoted, on='match_key', how='left')

# --- STEP 6: REORDER MAIN COLUMNS ---
# Insert the new review columns right next to the user name
if KEY_COL_EXISTING in original_cols:
    target_idx = original_cols.index(KEY_COL_EXISTING)
    
    cols_before = original_cols[:target_idx+1]
    cols_after  = original_cols[target_idx+1:]
    
    # Sandwich the new review columns in the middle
    final_order = cols_before + final_review_cols + cols_after
    
    df_merged = df_merged[final_order]
    print(f"Success! Review columns inserted after '{KEY_COL_EXISTING}'.")
else:
    print("Warning: Username column not found. New data attached at the end.")

# --- STEP 7: CLEANUP & SAVE ---
df_merged.drop(columns=['match_key'], inplace=True, errors='ignore')

df_merged.to_excel(OUTPUT_FILE, index=False)
print("-" * 30)
print(f"✅ DONE! File saved to: {OUTPUT_FILE}")
print("-" * 30)