import pandas as pd
import numpy as np
import os

# --- CONFIGURATION ---
# UPDATE THESE PATHS to your actual file locations
# using raw strings (r'...') prevents path errors
EXISTING_FILE = r'Anantara Kaluthara Resort - sample.xlsx'  
REVIEWS_FILE  = r'Extracted_Reviews_Wide_Format.xlsx'    
OUTPUT_FILE   = r'merged_master_wide.xlsx'

# Headers must match your Excel files EXACTLY
KEY_COL_EXISTING = 'user/username'      # Column in the existing wide file
KEY_COL_REVIEWS  = 'Username/Handle'    # Column in the scraped reviews file

# --- STEP 1: LOAD DATA ---
print("Loading files...")
if not os.path.exists(EXISTING_FILE):
    raise FileNotFoundError(f"File not found: {EXISTING_FILE}")
if not os.path.exists(REVIEWS_FILE):
    raise FileNotFoundError(f"File not found: {REVIEWS_FILE}")

# Read files (ensure keys are read as text to avoid number formatting issues)
df_existing = pd.read_excel(EXISTING_FILE)
df_reviews = pd.read_excel(REVIEWS_FILE)

print(f"Existing rows: {len(df_existing)}")
print(f"Review rows: {len(df_reviews)}")

# Capture original columns to help with reordering later
original_cols = df_existing.columns.tolist()

# --- STEP 2: PREPROCESS KEYS ---
# Standardize keys to lowercase/trimmed to ensure exact matching
df_existing['match_key'] = df_existing[KEY_COL_EXISTING].astype(str).str.strip().str.lower()
df_reviews['match_key'] = df_reviews[KEY_COL_REVIEWS].astype(str).str.strip().str.lower()

# --- STEP 3: RESHAPE REVIEWS (PIVOT) ---
print("Reshaping reviews to wide format...")

# 1. Number the reviews for each user (1, 2, 3...)
df_reviews['review_num'] = df_reviews.groupby('match_key').cumcount() + 1

# 2. Identify which columns to pivot (Review Text, Rating, Date, etc.)
cols_to_pivot = [c for c in df_reviews.columns if c not in ['match_key', KEY_COL_REVIEWS, 'review_num']]

# 3. Pivot the table (Rows -> Columns)
df_pivoted = df_reviews.pivot(index='match_key', columns='review_num', values=cols_to_pivot)

# 4. Flatten the headers (e.g., changes ('Review', 1) to 'Review_1')
df_pivoted.columns = [f"{col[0]}_{col[1]}" for col in df_pivoted.columns]

# --- STEP 4: FORCE EXACTLY 5 SLOTS ---
# This ensures that even if you only have 2 reviews, columns for _3, _4, and _5 are created empty.
print("Ensuring 5 empty slots per user...")
for i in range(1, 6): # Loop 1 to 5
    for base_col in cols_to_pivot:
        target_col_name = f"{base_col}_{i}"
        if target_col_name not in df_pivoted.columns:
            df_pivoted[target_col_name] = np.nan # Create empty column

# Sort columns to keep them tidy (Review_1, Date_1, Review_2, Date_2...)
df_pivoted = df_pivoted.reindex(sorted(df_pivoted.columns), axis=1)

# --- STEP 5: MERGE ---
print("Merging data...")
df_merged = pd.merge(df_existing, df_pivoted, on='match_key', how='left')

# --- STEP 6: REORDER COLUMNS (Insert next to Username) ---
new_columns = df_pivoted.columns.tolist()

if KEY_COL_EXISTING in original_cols:
    target_idx = original_cols.index(KEY_COL_EXISTING)
    
    # Slice the list to insert new columns immediately after the username
    cols_before = original_cols[:target_idx+1]
    cols_after  = original_cols[target_idx+1:]
    
    final_order = cols_before + new_columns + cols_after
    
    # Apply new order
    df_merged = df_merged[final_order]
    print(f"Success: Inserted {len(new_columns)} review columns next to '{KEY_COL_EXISTING}'.")
else:
    print("Warning: Username column not found. New data appended at the end.")

# --- STEP 7: SAVE ---
df_merged.drop(columns=['match_key'], inplace=True, errors='ignore')

df_merged.to_excel(OUTPUT_FILE, index=False)
print("-" * 30)
print(f"✅ DONE! File saved to: {OUTPUT_FILE}")
print("-" * 30)