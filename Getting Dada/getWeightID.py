from simple_salesforce import Salesforce
import pandas as pd

# ─── CONFIG ───────────────────────────────────────────────
INSTANCE_URL       = 'https://tegaindustrieslimited--uatfc.sandbox.my.salesforce.com'
SESSION_ID         = '0DHF000001vKxV!AQEAQB5R0x481NIIZfL9WGhhdn4BfHuVxQKfpQHFeQqef26UA6PFo3ZS_2SIyFWAb9GbFIE0m.xUDd2chDbA02c4evROZkQt'   #replace token 
INPUT_FILE         = 'item_weights.xlsx'
OUTPUT_FILE        = 'item_weights_with_ids.xlsx'
SF_OBJECT          = 'Item_Weight__c'
# ──────────────────────────────────────────────────────────

# Step 1: Connect to Salesforce
sf = Salesforce(
    instance_url=INSTANCE_URL,
    session_id=SESSION_ID
)

print("✅ Connected to Salesforce")

# Step 2: Read Excel
df = pd.read_excel(INPUT_FILE, dtype={'Item_Code': str, 'Item_Wt': float})
print(f"📄 Loaded {len(df)} rows from Excel")

item_codes = df['Item_Code'].dropna().unique().tolist()

# Step 3: Query Salesforce in chunks of 500
def chunk_list(lst, size=500):
    for i in range(0, len(lst), size):
        yield lst[i:i + size]

id_lookup = {}
total_chunks = (len(item_codes) // 500) + 1

for i, chunk in enumerate(chunk_list(item_codes, 500)):
    codes_str = "', '".join(chunk)
    query = f"""
        SELECT Id, Product_L3__r.Name
        FROM {SF_OBJECT}
        WHERE Product_L3__r.Name IN ('{codes_str}')
    """
    results = sf.query_all(query)
    for record in results['records']:
        # Product_L3__r is a nested dict
        if record.get('Product_L3__r'):
            name = record['Product_L3__r']['Name']
            id_lookup[name] = record['Id']
    print(f"  Chunk {i+1}/{total_chunks} → fetched {len(results['records'])} records")

print(f"\n✅ Total IDs fetched: {len(id_lookup)}")

# Step 4: Map IDs into 'Item_Weight_SFDC_Id' column
df['Item_Weight_SFDC_Id'] = df['Item_Code'].map(id_lookup)

# Step 5: Report unmatched
not_found = df[df['Item_Weight_SFDC_Id'].isna()]
if not not_found.empty:
    print(f"⚠️  {len(not_found)} Item_Codes NOT found in Salesforce:")
    print(not_found['Item_Code'].tolist())

# Step 6: Reorder columns — matching your Excel layout
cols = ['Item_Code', 'Item_Wt', 'Item_Weight_SFDC_Id']
df = df[cols]

# Step 7: Save output Excel
with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
    df.to_excel(writer, index=False, sheet_name='Sheet1')
    ws = writer.sheets['Sheet1']
    for col in ws.columns:
        max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max_len + 4

print(f"\n✅ Output saved: {OUTPUT_FILE}")
print(f"   Rows with ID   : {df['Item_Weight_SFDC_Id'].notna().sum()}")
print(f"   Rows without ID: {df['Item_Weight_SFDC_Id'].isna().sum()}")

