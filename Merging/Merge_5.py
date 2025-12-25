import pandas as pd
import numpy as np
import os

# --- CONFIGURATION ---
EXISTING_FILE = 'Anantara Kaluthara Resort - sample.xlsx'
REVIEWS_FILE  = 'Extracted_Reviews_Wide_Format.xlsx'
OUTPUT_FILE   = 'merged_master_data.xlsx'

KEY_COL_EXISTING = 'user/username'      
KEY_COL_REVIEWS  = 'Username/Handle'    

# --- STRICT COLUMN LIST ---
# The script will force ALL these columns to exist.
# If your reviews file is missing 'Review_1_Text', it will be created as empty.
DESIRED_ORDER = [
    'Review_1_Target_Hotel', 'Review_1_Location', 'Review_1_Hotel_Rating', 'Review_1_Hotel_Reviews', 
    'Review_1_Date', 'Review_1_Rating', 'Review_1_Helpful_Votes', 'Review_1_Title', 'Review_1_Text', 'Review_1_URL',
    
    'Review_2_Target_Hotel', 'Review_2_Location', 'Review_2_Hotel_Rating', 'Review_2_Hotel_Reviews', 
    'Review_2_Date', 'Review_2_Rating', 'Review_2_Helpful_Votes', 'Review_2_Title', 'Review_2_Text', 'Review_2_URL',
    
    'Review_3_Target_Hotel', 'Review_3_Location', 'Review_3_Hotel_Rating', 'Review_3_Hotel_Reviews', 
    'Review_3_Date', 'Review_3_Rating', 'Review_3_Helpful_Votes', 'Review_3_Title', 'Review_3_Text', 'Review_3_URL',
    
    'Review_4_Target_Hotel', 'Review_4_Location', 'Review_4_Hotel_Rating', 'Review_4_Hotel_Reviews', 
    'Review_4_Date', 'Review_4_Rating', 'Review_4_Helpful_Votes', 'Review_4_Title', 'Review_4_Text', 'Review_4_URL',
    
    'Review_5_Target_Hotel', 'Review_5_Location', 'Review_5_Hotel_Rating', 'Review_5_Hotel_Reviews', 
    'Review_5_Date', 'Review_5_Rating', 'Review_5_Helpful_Votes', 'Review_5_Title', 'Review_5_Text', 'Review_5_URL'
]

# --- STEP 1: LOAD DATA ---
print("Loading files...")
if not os.path.exists(EXISTING_FILE) or not os.path.exists(REVIEWS_FILE):
    raise FileNotFoundError("Files not found.")

df_existing = pd.read_excel(EXISTING_FILE)
df_reviews = pd.read_excel(REVIEWS_FILE)

# --- STEP 2: MERGE ---
print("Merging data...")
df_existing['match_key'] = df_existing[KEY_COL_EXISTING].astype(str).str.strip().str.lower()
df_reviews['match_key'] = df_reviews[KEY_COL_REVIEWS].astype(str).str.strip().str.lower()

# We merge EVERYTHING first
df_merged = pd.merge(df_existing, df_reviews, on='match_key', how='left')

# --- STEP 3: STRICT AVAILABILITY CHECK ---
print("Checking ALL 50 columns for availability...")

# Loop through every single desired column
for col in DESIRED_ORDER:
    # If the column is completely missing from the merged data
    if col not in df_merged.columns:
        # Create it and fill with Empty/NaN
        df_merged[col] = np.nan

# --- STEP 4: REORDER COLUMNS ---
print("Placing columns next to username...")

original_cols = df_existing.columns.tolist()

if KEY_COL_EXISTING in original_cols:
    target_idx = original_cols.index(KEY_COL_EXISTING)
    
    # Everything BEFORE username
    cols_before = original_cols[:target_idx+1]
    
    # Everything AFTER username (excluding any review columns to avoid duplicates)
    cols_after = [c for c in original_cols[target_idx+1:] if c not in DESIRED_ORDER]
    
    # Combine: Before + The 50 Review Columns + After
    final_order = cols_before + DESIRED_ORDER + cols_after
    
    df_merged = df_merged[final_order]
else:
    print("Warning: Username column not found. Appending reviews at end.")
    remaining = [c for c in df_merged.columns if c not in DESIRED_ORDER]
    df_merged = df_merged[remaining + DESIRED_ORDER]

# --- STEP 5: SAVE ---
if 'match_key' in df_merged.columns:
    df_merged.drop(columns=['match_key'], inplace=True)

df_merged.to_excel(OUTPUT_FILE, index=False)
print("-" * 30)
print(f"✅ DONE! Saved to: {OUTPUT_FILE}")
print("-" * 30)