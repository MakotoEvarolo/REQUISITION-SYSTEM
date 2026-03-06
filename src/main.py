"""
Main application file for Inventory Management System.
Entry point for the desktop application.
"""

import tkinter as tk
from tkinter import messagebox
import os
import sys

def get_asset_path(filename):
    if getattr(sys, 'frozen', False):
        base_path = os.path.join(sys._MEIPASS, "assets")
    else:
        base_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'assets')
    return os.path.join(base_path, filename)


from database import Database
from gui import InventoryApp


def check_and_import_data(db: Database):
    """
    Check if database is empty and automatically import data from CSV if needed.
    
    Args:
        db: Database instance
    """
    # Check if database has any inventory items
    inventory_items = db.get_all_inventory()
    
    if len(inventory_items) == 0:
        # Database is empty, check if CSV file exists
        csv_file = get_asset_path("Stock-Control.csv")
        
        if os.path.exists(csv_file):
            # Automatically import the CSV data
            try:
                from import_csv import import_csv_to_database
                print("Database is empty. Automatically importing data from CSV file...")
                import_csv_to_database(csv_file, db)
                print("Data import completed successfully!")
            except Exception as e:
                # Show error message if import fails
                print(f"Import error: {str(e)}")
                root = tk.Tk()
                root.withdraw()
                messagebox.showerror(
                    "Import Error",
                    f"An error occurred while importing data:\n{str(e)}\n\n"
                    "Please check the CSV file and try again."
                )
                root.destroy()
        else:
            # CSV file doesn't exist - show warning
            print("Warning: Database is empty and 'Stock-Control.csv' file was not found.")
            root = tk.Tk()
            root.withdraw()
            messagebox.showwarning(
                "No Data Found",
                "The database is empty and 'Stock-Control.csv' file was not found.\n\n"
                "Please run 'python import_csv.py' to import data, or add items manually."
            )
            root.destroy()


def main():
    """Main function to start the application."""
    # Initialize database
    db = Database("inventory.db")
    
    # Check and import data if database is empty
    check_and_import_data(db)
    
    # Create main window
    root = tk.Tk()
    
    # Create and initialize GUI
    app = InventoryApp(root, db)
    
    # Start GUI event loop
    root.mainloop()


if __name__ == "__main__":
    main()
