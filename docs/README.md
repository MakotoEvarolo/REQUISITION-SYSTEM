# Inventory Management System

A desktop inventory management system built with Python, Tkinter, and SQLite.

## Features

- **Requisition Form**: Submit requisitions through an intuitive GUI
- **Inventory Tracking**: Automatic deduction of inventory based on Stock No.
- **Running Balance**: Accurate tracking of remaining inventory
- **Input Validation**: Prevents invalid data entry and negative stock values
- **Auto-fill**: Automatically populates item details when Stock No. is entered

## Database Schema

### daily_supply_issuance
- `id` (INTEGER, PRIMARY KEY, AUTOINCREMENT)
- `office` (TEXT)
- `stock_category` (TEXT)
- `stock_no` (TEXT, UNIQUE)
- `item` (TEXT)
- `description` (TEXT)
- `unit` (TEXT)
- `receipt_quantity` (INTEGER)
- `running_balance` (INTEGER)

### requisition
- `id` (INTEGER, PRIMARY KEY, AUTOINCREMENT)
- `stock_no` (TEXT)
- `unit` (TEXT)
- `item` (TEXT)
- `description` (TEXT)
- `quantity` (INTEGER)
- `office` (TEXT)
- `ris_no` (TEXT)
- `date` (DATE)

## Installation

1. Ensure Python 3.6+ is installed
2. No additional packages required (uses built-in libraries: tkinter, sqlite3)

## Usage

### Running the Application

```bash
python main.py
```

### Importing Data from CSV

To import data from the "Stock-Control.csv" file (Daily Supply Issuance sheet):

```bash
python import_csv.py
```

This will:
- Read the CSV file
- Import all inventory items into the `daily_supply_issuance` table
- Use the latest running balance from December 31, 2025
- Update existing items if they already exist (based on Stock No.)
- Map CSV columns: STOCK CATEGORY, STOCK NO., ITEM, DESCRIPTION, UNIT, RECEIPT QUANTITY

**Note:** The CSV file does not contain an "Office" field, so it will be set to an empty string. You can update the office field manually in the database if needed.

### Adding Inventory Items Manually

To add items to the inventory manually, you can use the database module directly or create a separate script. Example:

```python
from database import Database

db = Database("inventory.db")
db.add_inventory_item(
    office="IT Department",
    stock_category="Office Supplies",
    stock_no="STK-001",
    item="Printer Paper",
    description="A4 White Paper",
    unit="Ream",
    receipt_quantity=100
)
```

### Submitting Requisitions

1. Launch the application
2. Enter Stock No. - item details will auto-populate
3. Enter Quantity (must be positive and not exceed available balance)
4. Enter Office, RIS No., and Date
5. Click "Submit Requisition"

## Business Logic

- **Running Balance Calculation**: `running_balance = receipt_quantity - total_issued_quantity`
- **Monthly Issuance**: Calculated dynamically by summing requisitions for the same Stock No. within the selected month
- **Validation**: 
  - Stock No. must exist in inventory
  - Quantity must be positive
  - Quantity cannot exceed available running balance
  - All required fields must be filled

## File Structure

- `main.py` - Application entry point
- `database.py` - Database operations and schema
- `gui.py` - Tkinter GUI components
- `inventory.db` - SQLite database (created automatically)

## Notes

- The database file (`inventory.db`) is created automatically on first run
- Running balance is automatically updated when requisitions are submitted
- The system prevents negative stock values
- Date format: YYYY-MM-DD
