import os
from datetime import datetime
from tgp_capacity_scraper import query_data_into_df

df = query_data_into_df("2026-04-05")  # parameters (optional): gas_day ("YYYY-MM-DD"), capacity_type ("point" or "segment")
print(df.head())  # Display the first few rows of the DataFrame

# Save the DataFrame to an Excel file in the "query_tables" directory
os.makedirs('query_tables', exist_ok=True)
filename = f"table_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
df.to_excel(f'query_tables/{filename}', index=False)
