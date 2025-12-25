import pandas as pd
import numpy as np
import os

# --- CONFIGURATION ---
# UPDATE THESE PATHS to your actual file locations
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

df_existing = pd.read_excel(EXISTING_FILE)
df_reviews = pd.read_excel(REVIEWS_FILE)

original_cols = df_existing.columns.tolist()

# --- STEP 2: PREPROCESS KEYS ---
df_existing['match_key'] = df_existing[KEY_COL_EXISTING].astype(str).str.strip().str.lower()
df_reviews['match_key'] = df_reviews[KEY_COL_REVIEWS].astype(str).str.strip().str.lower()

# --- STEP 3: RESHAPE REVIEWS (PIVOT) ---
print("Reshaping reviews to wide format...")

# 1. Number the reviews for each user (1, 2, 3...)
df_reviews['review_num'] = df_reviews.groupby('match_key').cumcount() + 1

# 2. Identify the base columns we want to repeat
# Note: The order of this list determines the order INSIDE the review block (e.g. Text, Date, Title)
cols_to_pivot = [c for c in df_reviews.columns if c not in ['match_key', KEY_COL_REVIEWS, 'review_num']]

# 3. Pivot the table
df_pivoted = df_reviews.pivot(index='match_key', columns='review_num', values=cols_to_pivot)

# 4. Flatten headers temporarily
df_pivoted.columns = [f"{col[0]}_{col[1]}" for col in df_pivoted.columns]

# --- STEP 4: FORCE ORDER (Review 1 Group, then Review 2 Group...) ---
print("Arranging columns: Review 1 -> Review 2 -> Review 3...")

ordered_columns = []

# Loop 1 to 5 (Review Numbers)
for i in range(1, 6): 
    # Loop through the base columns (e.g., Text, Date, Title)
    for base_col in cols_to_pivot:
        col_name = f"{base_col}_{i}"
        
        # If this column doesn't exist (e.g. nobody had a 5th review), create it as Empty
        if col_name not in df_pivoted.columns:
            df_pivoted[col_name] = np.nan
            
        ordered_columns.append(col_name)

# Apply this strict order to the dataframe
df_pivoted = df_pivoted[ordered_columns]

# --- STEP 5: MERGE ---
print("Merging data...")
df_merged = pd.merge(df_existing, df_pivoted, on='match_key', how='left')

# --- STEP 6: REORDER MAIN COLUMNS ---
if KEY_COL_EXISTING in original_cols:
    target_idx = original_cols.index(KEY_COL_EXISTING)
    
    # Slice list
    cols_before = original_cols[:target_idx+1]
    cols_after  = original_cols[target_idx+1:]
    
    # Insert the pivoted review columns in the middle
    final_order = cols_before + ordered_columns + cols_after
    
    df_merged = df_merged[final_order]
    print(f"Success! Review columns inserted after '{KEY_COL_EXISTING}'.")
else:
    print("Warning: Username column not found. Data appended at end.")

# --- STEP 7: SAVE ---
df_merged.drop(columns=['match_key'], inplace=True, errors='ignore')

df_merged.to_excel(OUTPUT_FILE, index=False)
print("-" * 30)
print(f"✅ DONE! File saved to: {OUTPUT_FILE}")
print("-" * 30)