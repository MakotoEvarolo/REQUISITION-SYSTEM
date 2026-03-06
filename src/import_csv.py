"""
CSV Import Script for Daily Supply Issuance Data
Imports data from Stock-Control.csv into the inventory database.
"""

import csv
import re
import sqlite3
import os
import sys
from database import Database

def get_asset_path(filename):
    if getattr(sys, 'frozen', False):
        base_path = os.path.join(sys._MEIPASS, "assets")
    else:
        base_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'assets')
    return os.path.join(base_path, filename)



def parse_integer(value):
    """Parse integer value, handling empty strings and non-numeric values."""
    if not value or value.strip() == '':
        return 0
    try:
        # Remove any non-numeric characters except minus sign
        cleaned = re.sub(r'[^\d-]', '', str(value))
        if cleaned == '' or cleaned == '-':
            return 0
        return int(float(cleaned))
    except (ValueError, TypeError):
        return 0


def get_latest_running_balance(row):
    """
    Extract the latest running balance from the row.
    Looks for the last RUNNING BALANCE column (December 31, 2025).
    """
    # Column indices for running balance columns (0-indexed)
    # Based on header: "RUNNING BALANCE as of DECEMBER 31" is at index 23
    running_balance_columns = [10, 12, 14, 16, 18, 21, 23]  # All running balance columns
    
    # Try to get the last non-empty running balance
    for col_idx in reversed(running_balance_columns):
        if col_idx < len(row):
            value = parse_integer(row[col_idx])
            if value != 0 or col_idx == 23:  # Use December balance even if 0
                return value
    
    # If no running balance found, calculate from receipt_quantity
    receipt_qty = parse_integer(row[7]) if len(row) > 7 else 0
    return receipt_qty


def import_csv_to_database(csv_file_path: str, db: Database):
    """
    Import CSV data into the database.
    
    Args:
        csv_file_path: Path to the CSV file
        db: Database instance
    """
    imported_count = 0
    skipped_count = 0
    error_count = 0
    
    print(f"Reading CSV file: {csv_file_path}")
    print("-" * 80)
    
    try:
        with open(csv_file_path, 'r', encoding='utf-8') as csvfile:
            reader = csv.reader(csvfile)
            rows = list(reader)
            
            # Skip header rows (rows 0-1 are metadata)
            # Row 2 (index 2) is the column header
            # Data starts from row 3 (index 3)
            if len(rows) < 3:
                print("Error: CSV file does not have enough rows")
                return
            
            # Process data rows starting from index 3
            for row_idx, row in enumerate(rows[3:], start=4):  # Start from row 4 (1-indexed)
                # Skip empty rows
                if not row or all(not cell or cell.strip() == '' for cell in row[:8]):
                    continue
                
                try:
                    # Map CSV columns to database fields
                    # Column indices (0-indexed):
                    # 1: STOCK CATEGORY
                    # 2: STOCK NO.
                    # 3: ITEM
                    # 4: DESCRIPTION
                    # 6: UNIT
                    # 7: RECEIPT QUANTITY
                    
                    if len(row) < 8:
                        continue
                    
                    stock_category = row[1].strip() if len(row) > 1 and row[1] else ""
                    stock_no = row[2].strip() if len(row) > 2 and row[2] else ""
                    item = row[3].strip() if len(row) > 3 and row[3] else ""
                    description = row[4].strip() if len(row) > 4 and row[4] else ""
                    unit = row[6].strip() if len(row) > 6 and row[6] else ""
                    receipt_quantity = parse_integer(row[7]) if len(row) > 7 else 0
                    
                    # Skip if essential fields are missing
                    if not stock_no or not item:
                        continue
                    
                    # Get latest running balance
                    running_balance = get_latest_running_balance(row)
                    
                    # If running balance is 0 or negative and receipt_quantity > 0,
                    # use receipt_quantity as initial running balance
                    if running_balance <= 0 and receipt_quantity > 0:
                        running_balance = receipt_quantity
                    
                    # Office field is not in the CSV "Daily Supply Issuance" sheet
                    # Set to empty string - can be updated manually later if needed
                    # Alternatively, you could use stock_category or set a default office
                    office = ""
                    
                    # Add to database with custom running balance
                    conn = db.get_connection()
                    cursor = conn.cursor()
                    
                    try:
                        # Insert with custom running balance
                        cursor.execute("""
                            INSERT INTO daily_supply_issuance 
                            (office, stock_category, stock_no, item, description, unit, receipt_quantity, running_balance)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                        """, (office, stock_category, stock_no, item, description, unit, 
                              receipt_quantity, running_balance))
                        conn.commit()
                        imported_count += 1
                        print(f"[OK] Row {row_idx}: {stock_no} - {item} (Qty: {receipt_quantity}, Balance: {running_balance})")
                    except sqlite3.IntegrityError:
                        # Stock number already exists - update instead
                        cursor.execute("""
                            UPDATE daily_supply_issuance
                            SET office = ?, stock_category = ?, item = ?, description = ?, 
                                unit = ?, receipt_quantity = ?, running_balance = ?
                            WHERE stock_no = ?
                        """, (office, stock_category, item, description, unit, 
                              receipt_quantity, running_balance, stock_no))
                        conn.commit()
                        skipped_count += 1
                        print(f"[UPDATED] Row {row_idx}: Updated {stock_no} - {item} (Qty: {receipt_quantity}, Balance: {running_balance})")
                    except Exception as e:
                        error_count += 1
                        print(f"[ERROR] Row {row_idx}: Error importing {stock_no} - {str(e)}")
                    finally:
                        conn.close()
                        
                except Exception as e:
                    error_count += 1
                    print(f"[ERROR] Row {row_idx}: Error processing row - {str(e)}")
                    continue
        
        print("-" * 80)
        print(f"\nImport Summary:")
        print(f"  [OK] Imported: {imported_count} items")
        print(f"  [UPDATED] Updated: {skipped_count} items")
        print(f"  [ERROR] Errors: {error_count} items")
        print(f"  Total processed: {imported_count + skipped_count + error_count} items")
        
    except FileNotFoundError:
        print(f"Error: CSV file not found: {csv_file_path}")
    except Exception as e:
        print(f"Error reading CSV file: {str(e)}")


def main():
    """Main function to run the import."""
    print("=" * 80)
    print("CSV Import Script for Daily Supply Issuance")
    print("=" * 80)
    print()
    
    # Initialize database
    db = Database("inventory.db")
    
    # Import CSV file
    csv_file = get_asset_path("Stock-Control.csv")
    import_csv_to_database(csv_file, db)
    
    print("\nImport completed!")


if __name__ == "__main__":
    main()
