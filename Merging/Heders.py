import pandas as pd

# Update this to your actual filename
REVIEWS_FILE = r'Extracted_Reviews_Wide_Format.xlsx'

print("Reading file...")
df = pd.read_excel(REVIEWS_FILE)

print("\n--- YOUR EXACT COLUMN HEADERS ---")
for col in df.columns:
    print(f"'{col}'")  # We put quotes around it so you can see hidden spaces!
print("---------------------------------")