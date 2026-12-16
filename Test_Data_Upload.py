import pandas as pd
import psycopg2
from psycopg2.extras import execute_values

df = pd.read_excel("Test_Data_Upload.xlsx")
conn = psycopg2.connect(host="localhost", database="postgres", user="postgres", password="Ver1ty@123")
cursor = conn.cursor()
if not df.empty:
    insert_sql = """
        INSERT INTO public.screenshot_table_test (
            "Date", "Links", "Publication", "Title", "Status"
        )
        VALUES %s
        ON CONFLICT DO NOTHING;
    """
    
    rows_to_insert = [
        (
            row["Date"],             # Date
            row["Links"],            # Links
            row["Publication"],      # Publication
            row["Title"],            # Title
            1           # Status
        )
        for _, row in df.iterrows()
    ]
    execute_values(cursor, insert_sql, rows_to_insert)
    conn.commit()
    print(f"✅ Inserted {len(rows_to_insert)} rows into PostgreSQL")
else:
    print("⚠️ No new rows to insert into PostgreSQL")

    # ✅ Close DB connection
cursor.close()
conn.close()