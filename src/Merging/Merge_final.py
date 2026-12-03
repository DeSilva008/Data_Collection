import pandas as pd
import numpy as np
import os
import sys

# --- CONFIGURATION ---
EXISTING_FILE = '1. Anantara Kaluthara Resort.xlsx'
REVIEWS_FILE  = 'Extracted_Reviews_Wide_Format.xlsx'
OUTPUT_FILE   = f"{EXISTING_FILE.replace('.xlsx', '')} - MERGED.xlsx"

KEY_COL_EXISTING = 'user/username'      
KEY_COL_REVIEWS  = 'Username/Handle'    

# *** CHECK THIS CAREFULLY ***
DATE_COL_EXISTING = 'publishedDate' 

# --- STRICT COLUMN LIST ---
DESIRED_ORDER = [
    'Source File', 'User Display Name', 'Username/Handle', 'Join Date', 'Total Contributions',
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

# --- DEBUG: CHECK COLUMNS ---
print("\n" + "="*50)
print("🔍 DEBUG: CHECKING COLUMNS")
print("="*50)
if DATE_COL_EXISTING not in df_existing.columns:
    print(f"❌ ERROR: Could not find date column '{DATE_COL_EXISTING}'")
    print(f"   Available columns are:")
    for c in df_existing.columns:
        print(f"    - {c}")
    print("\n   The script will default to '1' because it can't sort by date.")
    print("   PLEASE FIX 'DATE_COL_EXISTING' IN THE SCRIPT.")
else:
    print(f"✅ Found date column: '{DATE_COL_EXISTING}'")

# --- STEP 2: PREPARE KEYS ---
df_existing['match_key'] = df_existing[KEY_COL_EXISTING].astype(str).str.strip().str.lower()
df_reviews['match_key'] = df_reviews[KEY_COL_REVIEWS].astype(str).str.strip().str.lower()

# --- STEP 3: CALCULATE LOYALTY (WITHOUT MODIFYING ORIGINAL DATE) ---
print("\nCalculating loyalty stats...")

# Check if we actually found any duplicates in EXISTING file
dup_check = df_existing['match_key'].value_counts()
repeat_guests = dup_check[dup_check > 1]
print(f"📊 Found {len(repeat_guests)} repeat guests in '{EXISTING_FILE}'")

if len(repeat_guests) > 0:
    print(f"   Example: User '{repeat_guests.index[0]}' appears {repeat_guests.iloc[0]} times.")
else:
    print("⚠️ WARNING: Found 0 duplicates in your Existing File.")
    print("   This is why 'Times Visited' is 1 everywhere.")
    print("   Check your 'user/username' column for typos or hidden spaces.")

if DATE_COL_EXISTING in df_existing.columns:
    # 1. Create a TEMPORARY column for sorting logic
    # We do NOT touch the original 'publishedDate' column
    temp_sort_col = '_temp_sort_date'
    df_existing[temp_sort_col] = pd.to_datetime(df_existing[DATE_COL_EXISTING], errors='coerce')
    
    # 2. Sort using the temp column
    df_existing = df_existing.sort_values(by=['match_key', temp_sort_col])
    
    # 3. Calculate Logic
    df_existing['Times Visited'] = df_existing.groupby('match_key')['match_key'].transform('count')
    df_existing['Current Visit'] = df_existing.groupby('match_key')[temp_sort_col].rank(method='first', ascending=True)
    
    # 4. Remove temporary column immediately
    df_existing.drop(columns=[temp_sort_col], inplace=True)
else:
    df_existing['Times Visited'] = 1
    df_existing['Current Visit'] = 1

# --- STEP 4: DUPLICATE ANALYSIS (UNCHANGED) ---
print("\nAnalyzing duplicates in Reviews File...")

dup_counts = df_reviews['match_key'].value_counts()
duplicates = dup_counts[dup_counts > 1]

if len(duplicates) > 0:
    print("\n" + "=" * 60)
    print(f"⚠️  DETECTED {len(duplicates)} USERS WITH DUPLICATE REVIEW ENTRIES")
    print("=" * 60)
    
    users_accidental = []
    
    print(f"{'Username':<30} | {'Review Count':<12} | {'Visits (Existing)':<18} | {'Status'}")
    print("-" * 90)

    for username, r_count in duplicates.items():
        existing_matches = df_existing[df_existing['match_key'] == username]
        e_count = len(existing_matches)
        
        status = ""
        if e_count > 1:
            status = "✅ Valid Repeat Visit"
        elif e_count == 1:
            status = "⚠️ Accidental Double Scrape"
            users_accidental.append(username)
        else:
            status = "❌ Not in Existing"

        display_name = username if len(username) < 28 else username[:25]+"..."
        print(f"{display_name:<30} | {r_count:<12} | {e_count:<18} | {status}")

    print("-" * 90)
    
    print("\n" + "!" * 60)
    user_input = input(">> Proceed with merge? (y/n): ").strip().lower()
    
    if user_input not in ['yes', 'y']:
        print("⛔ MERGING ABORTED BY USER.")
        sys.exit()

    df_reviews = df_reviews.drop_duplicates(subset='match_key', keep='first')
    print("✅ Duplicate review rows removed.")
else:
    print("✅ No duplicates found in reviews.")

# --- STEP 5: MERGE ---
print("Merging data...")
df_merged = pd.merge(df_existing, df_reviews, on='match_key', how='left')

# --- STEP 6: STRICT AVAILABILITY CHECK ---
for col in DESIRED_ORDER:
    if col not in df_merged.columns:
        df_merged[col] = np.nan

# --- STEP 7: REORDER COLUMNS ---
print("Finalizing column order...")
original_cols = df_existing.columns.tolist()
cols_to_move = ['Times Visited', 'Current Visit']

for c in cols_to_move:
    if c in original_cols: original_cols.remove(c)

if KEY_COL_EXISTING in original_cols:
    target_idx = original_cols.index(KEY_COL_EXISTING)
    cols_before = original_cols[:target_idx+1]
    cols_after = [c for c in original_cols[target_idx+1:] if c not in DESIRED_ORDER]
    final_order = cols_before + cols_to_move + DESIRED_ORDER + cols_after
    df_merged = df_merged[final_order]
else:
    print("Warning: Username column not found. Appending data at end.")
    remaining = [c for c in df_merged.columns if c not in DESIRED_ORDER and c not in cols_to_move]
    df_merged = df_merged[remaining + cols_to_move + DESIRED_ORDER]

# --- STEP 8: SAVE ---
if 'match_key' in df_merged.columns:
    df_merged.drop(columns=['match_key'], inplace=True)

df_merged.to_excel(OUTPUT_FILE, index=False)
print("-" * 30)
print(f"✅ DONE! Saved to: {OUTPUT_FILE}")
print("-" * 30)