import os
import pandas as pd
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from sqlalchemy.ext.declarative import declarative_base
from datetime import datetime

# Database connection string (PostgreSQL)
DATABASE_URL = os.getenv("DATABASE_URL")  # e.g. 'postgresql://user:password@localhost/dbname'

# NY Fed Markets API: SOFR Averages & Index (CSV)
NYFED_URL = (
    "https://markets.newyorkfed.org/read"
    "?productCode=50"
    "&eventCodes=525"
    "&limit=10000"
    "&startPosition=0"
    "&sort=postDt:-1"
    "&format=csv"
)

# Function to fetch and clean data from the CSV URL
def fetch_csv_rows(url: str):
    r = requests.get(url, timeout=60)
    r.raise_for_status()
    content = r.content.decode("utf-8", errors="replace").strip()

    # Try as headered CSV first
    sniffer = csv.Sniffer()
    has_header = False
    try:
        has_header = sniffer.has_header(content.splitlines()[0] + "\n" + content.splitlines()[1])
    except Exception:
        pass

    reader = csv.reader(io.StringIO(content))
    rows = list(reader)
    if not rows:
        return []

    # If it clearly has a header row with strings, drop it
    header_candidates = rows[0]
    if has_header or any(not c.replace('.', '', 1).isdigit() for c in header_candidates):
        rows = rows[1:]

    # Expected order from the feed (observed):
    # productCode, postDt(effective date), seriesCode('SOFRAI'), 30D, 90D, 180D, Index
    cleaned = []
    for row in rows:
        if len(row) < 7:
            continue
        try:
            dt = datetime.strptime(row[1].strip(), "%m/%d/%Y").date()
        except ValueError:
            # Sometimes ISO yyyy-mm-dd may appear; fall back:
            try:
                dt = datetime.strptime(row[1].strip(), "%Y-%m-%d").date()
            except Exception:
                continue

        try_float = lambda x: float(x) if x not in ("", ".", None) else None
        avg30 = try_float(row[3])
        avg90 = try_float(row[4])
        avg180 = try_float(row[5])
        index_val = try_float(row[6])

        cleaned.append((dt, avg30, avg90, avg180, index_val))
    return cleaned

# Function to insert the cleaned data into the PostgreSQL table
def insert_data_to_sql(df):
    conn = psycopg2.connect(DATABASE_URL)
    conn.autocommit = False
    try:
        with conn.cursor() as cur:
            # Insert the data into the table using `execute_values` for efficiency
            execute_values(cur, """
                INSERT INTO sofr_avg_index
                (date_stamp, Avg30day, Avg90day, Avg180day, index_value)
                VALUES %s
                ON CONFLICT (date_stamp) DO UPDATE SET
                    Avg30day = EXCLUDED.Avg30day,
                    Avg90day = EXCLUDED.Avg90day,
                    Avg180day = EXCLUDED.Avg180day,
                    index_value = EXCLUDED.index_value;
            """, df, page_size=1000)

        conn.commit()
        print(f"Successfully inserted {len(df)} rows into the database!")
    except Exception as e:
        print(f"Error inserting data: {e}")
        conn.rollback()
    finally:
        conn.close()

# Main function to fetch, clean, and insert data
def main():
    # Fetch and clean the data
    data = fetch_csv_rows(NYFED_URL)

    if not data:
        print("No data fetched. Exiting.")
        return

    # Insert the data into SQL
    insert_data_to_sql(data)

if __name__ == "__main__":
    main()

df = pd.read_excel('C:\Users\Connor Boos\Downloads\search.xlsx')

