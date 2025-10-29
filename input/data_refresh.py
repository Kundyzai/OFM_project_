import os
import time
import pandas as pd
import pyodbc
import win32com.client as win32
from datetime import datetime
import traceback
import psutil

# === File paths ===
path_prod = r"C:\OFM_Project\input\daily_prod.xlsx"
path_inj = r"C:\OFM_Project\input\daily_inj.xlsx"
path_mdb = r"C:\OFM_Project\OFM PROJECT LAST1.mdb"
path_ldb = r"C:\OFM_Project\OFM PROJECT LAST1.ldb"
log_path = r"C:\OFM_Project\update_log.txt"

# === Logging ===
def log(message):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    msg = f"[{timestamp}] {message}"
    print(msg)
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(msg + "\n")

# === Check running processes ===
def is_process_running(name):
    for proc in psutil.process_iter(attrs=["name"]):
        if name.lower() in proc.info["name"].lower():
            return True
    return False

# === Pre-execution check ===
def precheck():
    log("Performing system state check...")

    if is_process_running("MSACCESS.EXE"):
        log("⚠️ Microsoft Access is running! Please close Access before running the script.")
        return False

    if is_process_running("EXCEL.EXE"):
        log("⚠️ Microsoft Excel is running! Please close all Excel files before execution.")
        return False

    if os.path.exists(path_ldb):
        log("⚠️ Lock file (.ldb) found! Database is busy with another process.")
        return False

    log("✅ All checks passed. Ready to start.")
    return True

# === Excel refresh ===
def refresh_excel(path):
    excel = None
    try:
        log(f"Refreshing Excel file: {path}")
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        wb = excel.Workbooks.Open(path)
        wb.RefreshAll()
        time.sleep(5)
        wb.Save()
        wb.Close(SaveChanges=True)
        log(f"✅ Successfully refreshed: {os.path.basename(path)}")
    except Exception as e:
        log(f"❌ Error refreshing {path}: {e}")
        log(traceback.format_exc())
    finally:
        if excel:
            excel.Quit()
            time.sleep(2)

# === Fast import of new rows only ===
def import_new_data(excel_path, table_name, date_column="Date"):
    try:
        log(f"Importing data from {excel_path} to table {table_name}")
        df = pd.read_excel(excel_path)

        if df.empty:
            log(f"⚠️ File {os.path.basename(excel_path)} is empty. Import skipped.")
            return

        if date_column not in df.columns:
            log(f"⚠️ Date column '{date_column}' not found — import cancelled.")
            return

        df[date_column] = pd.to_datetime(df[date_column], errors="coerce")
        df = df.dropna(subset=[date_column])

        conn_str = (
            r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
            f"DBQ={path_mdb};"
        )
        conn = pyodbc.connect(conn_str)
        cursor = conn.cursor()

        # 1️⃣ Get last date in Access
        try:
            cursor.execute(f"SELECT MAX([{date_column}]) FROM {table_name}")
            last_date = cursor.fetchone()[0]
            log(f"🕒 Last date in {table_name}: {last_date}")
        except Exception:
            last_date = None
            log(f"ℹ️ Could not retrieve last date — importing all data.")

        # 2️⃣ Filter only new rows
        if last_date:
            df_new = df[df[date_column] > pd.Timestamp(last_date)]
        else:
            df_new = df

        if df_new.empty:
            log("✅ No new data — import not required.")
            conn.close()
            return

        # 3️⃣ Add only new rows
        columns = ', '.join(f'[{c}]' for c in df_new.columns)
        placeholders = ', '.join(['?'] * len(df_new.columns))
        insert_sql = f"INSERT INTO {table_name} ({columns}) VALUES ({placeholders})"

        log(f"📤 Importing {len(df_new)} new rows (in batches of 5000)...")
        cursor.fast_executemany = True
        batch_size = 5000

        for i in range(0, len(df_new), batch_size):
            chunk = df_new.iloc[i:i + batch_size]
            cursor.executemany(insert_sql, chunk.itertuples(index=False, name=None))
            conn.commit()
            log(f"✅ Imported {i + len(chunk)} / {len(df_new)} rows")

        conn.close()
        log(f"✅ Successfully added new data to {table_name}")

    except Exception as e:
        log(f"❌ Error importing {excel_path}: {e}")
        log(traceback.format_exc())

# === Main process ===
def main():
    log("=" * 70)
    log("🚀 Starting Access database auto-update")

    if not precheck():
        log("❌ Pre-check failed. Script stopped.")
        return

    refresh_excel(path_prod)
    refresh_excel(path_inj)

    import_new_data(path_prod, "daily_prod", "DATE")
    import_new_data(path_inj, "daily_inj", "DATE")

    log("✅ Process completed successfully!\n")

if __name__ == "__main__":
    main()