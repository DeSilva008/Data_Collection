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

# *** IMPORTANT: UPDATE THIS ***
# What is the name of the Date column in your EXISTING file?
# We need this to check if a repeat user actually has different visit dates.
DATE_COL_EXISTING = 'publishedDate' # <--- CHANGE THIS to your actual date column name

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

# Validate Date Column Exists
if DATE_COL_EXISTING not in df_existing.columns:
    print(f"⚠️ WARNING: The date column '{DATE_COL_EXISTING}' was not found in your existing file.")
    print("   Duplicate analysis based on dates will be skipped.")
    # We create a dummy column to prevent crash, but logic will be less smart
    df_existing[DATE_COL_EXISTING] = 'Unknown'

# --- STEP 2: PREPARE KEYS ---
df_existing['match_key'] = df_existing[KEY_COL_EXISTING].astype(str).str.strip().str.lower()
df_reviews['match_key'] = df_reviews[KEY_COL_REVIEWS].astype(str).str.strip().str.lower()

# --- STEP 3: INTELLIGENT DUPLICATE ANALYSIS ---
print("Analyzing duplicates...")

dup_counts = df_reviews['match_key'].value_counts()
duplicates = dup_counts[dup_counts > 1]

if len(duplicates) > 0:
    print("\n" + "=" * 60)
    print(f"⚠️  DETECTED {len(duplicates)} USERS WITH DUPLICATE REVIEW ENTRIES")
    print("=" * 60)
    
    users_to_merge = []
    users_accidental = []
    
    print(f"{'Username':<30} | {'Review Count':<12} | {'Existing Count':<14} | {'Analysis'}")
    print("-" * 90)

    for username, r_count in duplicates.items():
        # Get matching rows in EXISTING file
        existing_matches = df_existing[df_existing['match_key'] == username]
        e_count = len(existing_matches)
        
        status = ""
        
        if e_count > 1:
            # Check dates
            unique_dates = existing_matches[DATE_COL_EXISTING].unique()
            if len(unique_dates) > 1:
                status = "✅ Valid Repeat Visit"
                users_to_merge.append(username)
            else:
                status = "❓ Duplicate Booking (Same Date)"
                users_accidental.append(username)
        elif e_count == 1:
            status = "⚠️ Accidental Double Scrape"
            users_accidental.append(username)
        else:
            status = "❌ Not in Existing File"

        # Print row for user to see
        display_name = username if len(username) < 28 else username[:25]+"..."
        print(f"{display_name:<30} | {r_count:<12} | {e_count:<14} | {status}")

    print("-" * 90)
    print("\nSUMMARY:")
    print(f"1. Valid Repeat Visitors (Different Dates): {len(users_to_merge)}")
    print(f"   -> Action: We will merge the review profile to ALL visit rows.")
    print(f"2. Accidental/Other Duplicates: {len(users_accidental)}")
    print(f"   -> Action: We will use the FIRST review entry and ignore the rest.")
    
    print("\n" + "!" * 60)
    user_input = input(">> Do you want to proceed with this merge strategy? (yes/no): ").strip().lower()
    
    if user_input not in ['yes', 'y']:
        print("⛔ MERGING ABORTED BY USER.")
        sys.exit()
    
    # --- DEDUPLICATION STRATEGY ---
    # Since REVIEWS_FILE contains "Profile Data" (which is the same regardless of visit date),
    # we can safely drop duplicates in the REVIEWS file keeping the first one.
    # When we merge this unique row into EXISTING (which has multiple rows), 
    # Pandas will broadcast the review data to all visits.
    
    print("Applying fixes...")
    df_reviews = df_reviews.drop_duplicates(subset='match_key', keep='first')
    print("✅ Duplicate review rows removed. Reviews are now unique per user.")

else:
    print("✅ No duplicates found. Proceeding...")

# --- STEP 4: MERGE ---
print("Merging data...")
# Now df_reviews is unique on 'match_key', so we can safely left join
# If df_existing has 2 rows for 'userA', both rows will get 'userA' review data.
df_merged = pd.merge(df_existing, df_reviews, on='match_key', how='left')

# --- STEP 5: STRICT AVAILABILITY CHECK ---
print("Checking columns...")
for col in DESIRED_ORDER:
    if col not in df_merged.columns:
        df_merged[col] = np.nan

# --- STEP 6: REORDER COLUMNS ---
print("Reordering columns...")
original_cols = df_existing.columns.tolist()

if KEY_COL_EXISTING in original_cols:
    target_idx = original_cols.index(KEY_COL_EXISTING)
    cols_before = original_cols[:target_idx+1]
    # Be careful not to include DATE_COL_EXISTING twice if it's not in desired order
    cols_after = [c for c in original_cols[target_idx+1:] if c not in DESIRED_ORDER]
    final_order = cols_before + DESIRED_ORDER + cols_after
    df_merged = df_merged[final_order]
else:
    print("Warning: Username column not found. Appending data at end.")
    remaining = [c for c in df_merged.columns if c not in DESIRED_ORDER]
    df_merged = df_merged[remaining + DESIRED_ORDER]

# --- STEP 7: SAVE ---
if 'match_key' in df_merged.columns:
    df_merged.drop(columns=['match_key'], inplace=True)

df_merged.to_excel(OUTPUT_FILE, index=False)
print("-" * 30)
print(f"✅ DONE! Saved to: {OUTPUT_FILE}")
print("-" * 30)