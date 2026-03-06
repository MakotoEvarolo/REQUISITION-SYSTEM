"""
Database module for inventory management system.
Handles SQLite database operations for daily_supply_issuance and requisition tables.
"""

import sqlite3
from datetime import datetime
from calendar import monthrange
from typing import Optional, List, Tuple


class Database:
    """Database handler for inventory management system."""
    
    def __init__(self, db_path: str = "inventory.db"):
        """
        Initialize database connection.
        
        Args:
            db_path: Path to SQLite database file
        """
        self.db_path = db_path
        self.init_database()
    
    def get_connection(self) -> sqlite3.Connection:
        """Get database connection."""
        return sqlite3.connect(self.db_path)
    
    def init_database(self):
        """Initialize database tables if they don't exist."""
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Create daily_supply_issuance table
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS daily_supply_issuance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                office TEXT,
                stock_category TEXT,
                stock_no TEXT UNIQUE,
                item TEXT,
                description TEXT,
                unit TEXT,
                receipt_quantity INTEGER,
                running_balance INTEGER
            )
        """)
        
        # Create requisition table
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS requisition (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                stock_no TEXT,
                unit TEXT,
                item TEXT,
                description TEXT,
                quantity INTEGER,
                office TEXT,
                ris_no TEXT,
                date DATE
            )
        """)
        
        # Create delivery_report table
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS delivery_report (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                stock_no TEXT,
                stock_category TEXT,
                item TEXT,
                description TEXT,
                unit TEXT,
                name_of_delivery TEXT,
                delivery_receipt TEXT,
                quantity INTEGER,
                date DATE
            )
        """)
        
        conn.commit()
        conn.close()
    
    def add_inventory_item(self, office: str, stock_category: str, stock_no: str,
                          item: str, description: str, unit: str, receipt_quantity: int) -> bool:
        """
        Add a new item to daily_supply_issuance.
        
        Args:
            office: Office name
            stock_category: Stock category
            stock_no: Stock number (must be unique)
            item: Item name
            description: Item description
            unit: Unit of measurement
            receipt_quantity: Initial receipt quantity
            
        Returns:
            True if successful, False if stock_no already exists
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        try:
            cursor.execute("""
                INSERT INTO daily_supply_issuance 
                (office, stock_category, stock_no, item, description, unit, receipt_quantity, running_balance)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (office, stock_category, stock_no, item, description, unit, 
                  receipt_quantity, receipt_quantity))
            conn.commit()
            return True
        except sqlite3.IntegrityError:
            return False
        finally:
            conn.close()
    
    def get_inventory_by_stock_no(self, stock_no: str) -> Optional[Tuple]:
        """
        Get inventory item by stock number.
        Handles both padded (0012) and unpadded (12) stock numbers.
        
        Args:
            stock_no: Stock number to search for
            
        Returns:
            Tuple of inventory data or None if not found
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # First try exact match
        cursor.execute("""
            SELECT id, office, stock_category, stock_no, item, description, unit, 
                   receipt_quantity, running_balance
            FROM daily_supply_issuance
            WHERE stock_no = ?
        """, (stock_no,))
        
        result = cursor.fetchone()
        
        # If not found, try with trimmed comparison (handles whitespace issues)
        if not result:
            cursor.execute("""
                SELECT id, office, stock_category, stock_no, item, description, unit, 
                       receipt_quantity, running_balance
                FROM daily_supply_issuance
                WHERE TRIM(stock_no) = TRIM(?)
            """, (stock_no,))
            result = cursor.fetchone()
        
        # If still not found, try matching with leading zeros stripped
        # This handles cases where treeview displays "12" but DB has "0012"
        if not result:
            cursor.execute("""
                SELECT id, office, stock_category, stock_no, item, description, unit, 
                       receipt_quantity, running_balance
                FROM daily_supply_issuance
                WHERE LTRIM(stock_no, '0') = LTRIM(?, '0')
                   OR stock_no = ?
            """, (stock_no, stock_no.zfill(4) if stock_no.isdigit() else stock_no))
            result = cursor.fetchone()
        
        conn.close()
        return result
    
    def get_inventory_by_id(self, item_id: int) -> Optional[Tuple]:
        """
        Get inventory item by ID.
        
        Args:
            item_id: Inventory item ID
            
        Returns:
            Tuple of inventory data or None if not found
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT id, office, stock_category, stock_no, item, description, unit, 
                   receipt_quantity, running_balance
            FROM daily_supply_issuance
            WHERE id = ?
        """, (item_id,))
        
        result = cursor.fetchone()
        conn.close()
        return result
    
    def update_inventory_item(self, old_stock_no: str, office: str, stock_category: str, 
                             new_stock_no: str, item: str, description: str, unit: str, 
                             receipt_quantity: int, running_balance: int) -> bool:
        """
        Update an existing inventory item.
        
        Args:
            old_stock_no: Current stock number (for identification)
            office: New office name
            stock_category: New stock category
            new_stock_no: New stock number
            item: New item name
            description: New description
            unit: New unit
            receipt_quantity: New receipt quantity
            running_balance: New running balance
            
        Returns:
            True if successful, False otherwise
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        try:
            # Check if new stock_no already exists (if it's different from old)
            if new_stock_no != old_stock_no:
                cursor.execute("""
                    SELECT id FROM daily_supply_issuance WHERE stock_no = ?
                """, (new_stock_no,))
                if cursor.fetchone():
                    # New stock number already exists
                    return False
            
            # Update the inventory item
            cursor.execute("""
                UPDATE daily_supply_issuance
                SET office = ?, stock_category = ?, stock_no = ?, item = ?, 
                    description = ?, unit = ?, receipt_quantity = ?, running_balance = ?
                WHERE stock_no = ?
            """, (office, stock_category, new_stock_no, item, description, unit, 
                  receipt_quantity, running_balance, old_stock_no))
            inventory_updated = cursor.rowcount > 0
            
            # Keep requisition records in sync with inventory edits so Requisition Orders reflects updates.
            cursor.execute("""
                UPDATE requisition
                SET stock_no = ?, unit = ?, item = ?, description = ?
                WHERE (
                    stock_no = ?
                    OR TRIM(stock_no) = TRIM(?)
                    OR LTRIM(stock_no, '0') = LTRIM(?, '0')
                )
            """, (
                new_stock_no,
                unit,
                item,
                description,
                old_stock_no,
                old_stock_no,
                old_stock_no
            ))

            # Keep delivery report display fields in sync with inventory edits.
            # Quantity and other transaction values are intentionally left unchanged.
            cursor.execute("""
                UPDATE delivery_report
                SET stock_no = ?, stock_category = ?, item = ?, description = ?, unit = ?
                WHERE (
                    stock_no = ?
                    OR TRIM(stock_no) = TRIM(?)
                    OR LTRIM(stock_no, '0') = LTRIM(?, '0')
                )
            """, (
                new_stock_no,
                stock_category,
                item,
                description,
                unit,
                old_stock_no,
                old_stock_no,
                old_stock_no
            ))
            
            conn.commit()
            return inventory_updated
            
        except Exception as e:
            conn.rollback()
            return False
        finally:
            conn.close()
    
    def get_total_issued_quantity(self, stock_no: str, month: Optional[int] = None,
                                  year: Optional[int] = None) -> int:
        """
        Calculate total issued quantity for a stock number.
        Optionally filter by month and year.
        
        Args:
            stock_no: Stock number
            month: Optional month filter (1-12)
            year: Optional year filter
            
        Returns:
            Total issued quantity
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        if month and year:
            cursor.execute("""
                SELECT COALESCE(SUM(quantity), 0)
                FROM requisition
                WHERE stock_no = ? 
                AND strftime('%m', date) = ? 
                AND strftime('%Y', date) = ?
            """, (stock_no, f"{month:02d}", str(year)))
        else:
            cursor.execute("""
                SELECT COALESCE(SUM(quantity), 0)
                FROM requisition
                WHERE stock_no = ?
            """, (stock_no,))
        
        result = cursor.fetchone()
        conn.close()
        return result[0] if result else 0
    
    def update_running_balance(self, stock_no: str, receipt_quantity: int) -> bool:
        """
        Update running balance for an inventory item.
        running_balance = receipt_quantity - total_issued_quantity
        
        Args:
            stock_no: Stock number
            receipt_quantity: Current receipt quantity
            
        Returns:
            True if successful, False if stock_no not found
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        total_issued = self.get_total_issued_quantity(stock_no)
        running_balance = receipt_quantity - total_issued
        
        cursor.execute("""
            UPDATE daily_supply_issuance
            SET running_balance = ?
            WHERE stock_no = ?
        """, (running_balance, stock_no))
        
        success = cursor.rowcount > 0
        conn.commit()
        conn.close()
        return success
    
    def add_receipt_quantity(self, stock_no: str, quantity_to_add: int) -> bool:
        """
        Add receipt quantity to an existing inventory item.
        Adds quantity_to_add to both receipt_quantity and running_balance.
        This ensures Receipt Qty reflects current state after additions.
        
        Args:
            stock_no: Stock number
            quantity_to_add: Quantity to add to receipt_quantity
            
        Returns:
            True if successful, False if stock_no not found or quantity is invalid
        """
        if quantity_to_add <= 0:
            return False
        stock_no = str(stock_no).strip()
        
        conn = self.get_connection()
        cursor = conn.cursor()
        
        try:
            # Resolve stock_no first so updates work for both "1" and "0001"
            # (treeview selections can drop leading zeros depending on source type).
            canonical_stock_no = stock_no
            inventory = self.get_inventory_by_stock_no(stock_no)
            if inventory and inventory[3]:
                canonical_stock_no = str(inventory[3]).strip()

            # Get current inventory item
            cursor.execute("""
                SELECT receipt_quantity, running_balance
                FROM daily_supply_issuance
                WHERE stock_no = ?
            """, (canonical_stock_no,))

            result = cursor.fetchone()
            if not result:
                return False
            
            # Handle NULL values - treat them as 0
            current_receipt_qty = result[0] if result[0] is not None else 0
            current_running_balance = result[1] if result[1] is not None else 0

            # Delivery modal shows available quantity (running_balance).
            # Use that as base so adding 100 to a visible balance of 9 becomes 109,
            # then keep both fields synchronized for consistent UI behavior.
            base_available_qty = current_running_balance if result[1] is not None else current_receipt_qty
            new_receipt_qty = base_available_qty + quantity_to_add
            new_running_balance = new_receipt_qty
            
            # Update receipt quantity and running balance
            cursor.execute("""
                UPDATE daily_supply_issuance
                SET receipt_quantity = ?, running_balance = ?
                WHERE stock_no = ?
            """, (new_receipt_qty, new_running_balance, canonical_stock_no))
            
            conn.commit()
            return cursor.rowcount > 0
        
        except Exception:
            conn.rollback()
            return False
        finally:
            conn.close()
    
    def add_requisition(self, stock_no: str, unit: str, item: str, description: str,
                       quantity: int, office: str, ris_no: str, date: str) -> bool:
        """
        Add a requisition record and update inventory.
        
        Args:
            stock_no: Stock number
            unit: Unit of measurement
            item: Item name
            description: Item description
            quantity: Requested quantity
            office: Office name
            ris_no: RIS number
            date: Date in YYYY-MM-DD format
            
        Returns:
            True if successful, False otherwise
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        try:
            # Get current inventory
            inventory = self.get_inventory_by_stock_no(stock_no)
            if not inventory:
                return False
            
            receipt_quantity = inventory[7]  # receipt_quantity is at index 7
            current_running_balance = inventory[8]  # running_balance is at index 8
            
            # Check if quantity is available (check running_balance which represents available quantity)
            if quantity > current_running_balance:
                return False
            
            # Insert requisition
            cursor.execute("""
                INSERT INTO requisition 
                (stock_no, unit, item, description, quantity, office, ris_no, date)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (stock_no, unit, item, description, quantity, office, ris_no, date))
            
            # Update receipt_quantity and running_balance by deducting the requisition quantity
            # Keep them in sync (both represent current available quantity)
            new_receipt_quantity = receipt_quantity - quantity
            new_running_balance = current_running_balance - quantity
            
            # Ensure values don't go negative
            if new_receipt_quantity < 0:
                new_receipt_quantity = 0
            if new_running_balance < 0:
                new_running_balance = 0
            
            cursor.execute("""
                UPDATE daily_supply_issuance
                SET receipt_quantity = ?, running_balance = ?
                WHERE stock_no = ?
            """, (new_receipt_quantity, new_running_balance, stock_no))
            
            conn.commit()
            return True
        except Exception as e:
            conn.rollback()
            return False
        finally:
            conn.close()
    
    def get_all_inventory(self) -> List[Tuple]:
        """
        Get all inventory items.
        
        Returns:
            List of inventory tuples
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT id, office, stock_category, stock_no, item, description, unit, 
                   receipt_quantity, running_balance
            FROM daily_supply_issuance
            ORDER BY stock_no
        """)
        
        results = cursor.fetchall()
        conn.close()
        return results
    
    def get_requisitions_by_month(self, month: int, year: int) -> List[Tuple]:
        """
        Get all requisitions for a specific month.
        
        Args:
            month: Month (1-12)
            year: Year
            
        Returns:
            List of requisition tuples
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT id, stock_no, unit, item, description, quantity, office, ris_no, date
            FROM requisition
            WHERE strftime('%m', date) = ? AND strftime('%Y', date) = ?
            ORDER BY date
        """, (f"{month:02d}", str(year)))
        
        results = cursor.fetchall()
        conn.close()
        return results
    
    def get_requisitions_by_month_and_category(self, month: int, year: int, stock_category: Optional[str] = None) -> List[Tuple]:
        """
        Get requisitions for a specific month, optionally filtered by stock category.
        
        Args:
            month: Month (1-12)
            year: Year
            stock_category: Optional stock category filter
            
        Returns:
            List of requisition tuples with inventory info: (stock_no, unit, item, description, quantity, office, ris_no, date, stock_category)
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        if stock_category:
            cursor.execute("""
                SELECT r.stock_no, r.unit, r.item, r.description, r.quantity, r.office, r.ris_no, r.date, dsi.stock_category
                FROM requisition r
                INNER JOIN daily_supply_issuance dsi ON r.stock_no = dsi.stock_no
                WHERE strftime('%m', r.date) = ? 
                AND strftime('%Y', r.date) = ?
                AND dsi.stock_category = ?
                ORDER BY r.date, r.stock_no
            """, (f"{month:02d}", str(year), stock_category))
        else:
            cursor.execute("""
                SELECT r.stock_no, r.unit, r.item, r.description, r.quantity, r.office, r.ris_no, r.date, dsi.stock_category
                FROM requisition r
                INNER JOIN daily_supply_issuance dsi ON r.stock_no = dsi.stock_no
                WHERE strftime('%m', r.date) = ? 
                AND strftime('%Y', r.date) = ?
                ORDER BY r.date, r.stock_no
            """, (f"{month:02d}", str(year)))
        
        results = cursor.fetchall()
        conn.close()
        return results
    
    def get_all_requisitions(self) -> List[Tuple]:
        """
        Get all requisitions ordered by date (newest first).
        
        Returns:
            List of requisition tuples: (id, stock_no, unit, item, description, quantity, office, ris_no, date)
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT id, stock_no, unit, item, description, quantity, office, ris_no, date
            FROM requisition
            ORDER BY date DESC, id DESC
        """)
        
        results = cursor.fetchall()
        conn.close()
        return results

    def get_stock_numbers_with_requisitions(self) -> List[str]:
        """
        Get unique stock numbers that have requisition transactions.

        Returns:
            List of stock numbers sorted in ascending order
        """
        conn = self.get_connection()
        cursor = conn.cursor()

        cursor.execute("""
            SELECT DISTINCT stock_no
            FROM requisition
            WHERE stock_no IS NOT NULL AND TRIM(stock_no) != ''
            ORDER BY stock_no ASC
        """)

        results = cursor.fetchall()
        conn.close()
        return [str(row[0]).strip() for row in results if row[0] is not None]

    def get_stock_card_transactions(self, stock_no: str, year: Optional[int] = None, month: Optional[int] = None) -> Tuple[Optional[Tuple], List[Tuple]]:
        """
        Build stock card transactions for a stock number, optionally filtered by year and month.

        Args:
            stock_no: Stock number to get transactions for
            year: Optional year to filter by (1-12)
            month: Optional month to filter by (1-12)

        Returns:
            metadata tuple: (stock_no, item, description, unit, stock_category)
            rows list:
                (date, delivery_reference, delivery_qty, requisition_qty, requisition_office, running_balance)
        """
        inventory = self.get_inventory_by_stock_no(stock_no)
        if not inventory:
            return None, []

        canonical_stock_no = str(inventory[3]).strip() if inventory[3] else str(stock_no).strip()
        item_name = inventory[4] or ""
        description = inventory[5] or ""
        unit = inventory[6] or ""
        stock_category = inventory[2] or ""
        current_running_balance = inventory[8] if inventory[8] is not None else 0

        conn = self.get_connection()
        cursor = conn.cursor()

        # Build date filter condition if year and month are provided
        date_filter = ""
        date_params = []
        if year is not None and month is not None:
            date_filter = " AND strftime('%Y', date) = ? AND strftime('%m', date) = ?"
            date_params = [str(year), f"{month:02d}"]

        cursor.execute(f"""
            SELECT id, date, delivery_receipt, quantity
            FROM delivery_report
            WHERE (
                stock_no = ?
                OR TRIM(stock_no) = TRIM(?)
                OR LTRIM(stock_no, '0') = LTRIM(?, '0')
            )
            AND date IS NOT NULL
            AND TRIM(date) != ''{date_filter}
        """, (canonical_stock_no, canonical_stock_no, canonical_stock_no) + tuple(date_params))
        delivery_rows = cursor.fetchall()

        cursor.execute(f"""
            SELECT id, date, office, quantity
            FROM requisition
            WHERE (
                stock_no = ?
                OR TRIM(stock_no) = TRIM(?)
                OR LTRIM(stock_no, '0') = LTRIM(?, '0')
            )
            AND date IS NOT NULL
            AND TRIM(date) != ''
            AND quantity > 0{date_filter}
        """, (canonical_stock_no, canonical_stock_no, canonical_stock_no) + tuple(date_params))
        requisition_rows = cursor.fetchall()
        conn.close()

        events = []
        for row_id, date, delivery_reference, quantity in delivery_rows:
            events.append({
                "event_type": "delivery",
                "row_id": row_id,
                "date": date,
                "delivery_reference": delivery_reference or "",
                "delivery_qty": quantity if quantity is not None else 0,
                "requisition_qty": 0,
                "requisition_office": "",
                "running_balance": 0,
            })

        for row_id, date, office, quantity in requisition_rows:
            events.append({
                "event_type": "requisition",
                "row_id": row_id,
                "date": date,
                "delivery_reference": "",
                "delivery_qty": 0,
                "requisition_qty": quantity if quantity is not None else 0,
                "requisition_office": office or "",
                "running_balance": 0,
            })

        # Use deterministic order: date asc, delivery first (adds stock), then requisition.
        events.sort(key=lambda event: (
            event["date"],
            0 if event["event_type"] == "delivery" else 1,
            event["row_id"]
        ))

        # Calculate starting balance at the beginning of the selected period
        if year is not None and month is not None:
            # When filtering by month, calculate the starting balance by working backwards
            # from the current running balance through all transactions after the selected month
            from calendar import monthrange
            last_day = monthrange(year, month)[1]
            # Use next month's first day for "after" comparison
            if month == 12:
                next_month_start = f"{year + 1}-01-01"
            else:
                next_month_start = f"{year}-{month + 1:02d}-01"
            
            conn = self.get_connection()
            cursor = conn.cursor()
            
            # Get balance at end of selected month by reversing transactions after the month
            # Start with current running balance and work backwards
            balance_at_end_of_month = current_running_balance
            
            # Subtract deliveries after the selected month (deliveries add to balance, so reversing subtracts)
            cursor.execute("""
                SELECT COALESCE(SUM(quantity), 0)
                FROM delivery_report
                WHERE (
                    stock_no = ?
                    OR TRIM(stock_no) = TRIM(?)
                    OR LTRIM(stock_no, '0') = LTRIM(?, '0')
                )
                AND date IS NOT NULL
                AND date != ''
                AND date >= ?
            """, (canonical_stock_no, canonical_stock_no, canonical_stock_no, next_month_start))
            deliveries_after = cursor.fetchone()[0] or 0
            
            # Add requisitions after the selected month (requisitions subtract from balance, so reversing adds)
            cursor.execute("""
                SELECT COALESCE(SUM(quantity), 0)
                FROM requisition
                WHERE (
                    stock_no = ?
                    OR TRIM(stock_no) = TRIM(?)
                    OR LTRIM(stock_no, '0') = LTRIM(?, '0')
                )
                AND date IS NOT NULL
                AND date != ''
                AND quantity > 0
                AND date >= ?
            """, (canonical_stock_no, canonical_stock_no, canonical_stock_no, next_month_start))
            requisitions_after = cursor.fetchone()[0] or 0
            
            conn.close()
            
            # Balance at end of selected month = current balance - deliveries_after + requisitions_after
            balance_at_end_of_month = current_running_balance - deliveries_after + requisitions_after
            
            # Now work backwards through the month's events to get starting balance
            starting_balance = balance_at_end_of_month
            for index in range(len(events) - 1, -1, -1):
                event = events[index]
                if event["event_type"] == "delivery":
                    starting_balance -= event["delivery_qty"]
                else:
                    starting_balance += event["requisition_qty"]
            # Ensure starting balance is not negative
            if starting_balance < 0:
                starting_balance = 0
        else:
            # When showing all transactions, calculate starting balance by working backwards
            # from the final balance (receipt_quantity - total_requisitions)
            conn = self.get_connection()
            cursor = conn.cursor()
            
            # Get receipt_quantity from inventory
            cursor.execute("""
                SELECT receipt_quantity
                FROM daily_supply_issuance
                WHERE stock_no = ?
            """, (canonical_stock_no,))
            receipt_result = cursor.fetchone()
            receipt_quantity = receipt_result[0] if receipt_result and receipt_result[0] is not None else 0
            
            # Get total requisitions
            cursor.execute("""
                SELECT COALESCE(SUM(quantity), 0)
                FROM requisition
                WHERE (
                    stock_no = ?
                    OR TRIM(stock_no) = TRIM(?)
                    OR LTRIM(stock_no, '0') = LTRIM(?, '0')
                )
                AND quantity > 0
            """, (canonical_stock_no, canonical_stock_no, canonical_stock_no))
            total_requisitions = cursor.fetchone()[0] or 0
            
            conn.close()
            
            # Final balance = receipt_quantity - total_requisitions
            # Work backwards from this to get starting balance
            final_balance = receipt_quantity - total_requisitions
            starting_balance = final_balance
            # Reverse-calculate: work backwards from the end
            for index in range(len(events) - 1, -1, -1):
                event = events[index]
                if event["event_type"] == "delivery":
                    starting_balance -= event["delivery_qty"]
                else:
                    starting_balance += event["requisition_qty"]
            if starting_balance < 0:
                starting_balance = 0

        # Calculate running balance forward from starting balance
        rolling_balance = starting_balance
        for event in events:
            if event["event_type"] == "delivery":
                rolling_balance += event["delivery_qty"]
            else:
                rolling_balance -= event["requisition_qty"]
            # Ensure running balance doesn't go negative
            if rolling_balance < 0:
                rolling_balance = 0
            event["running_balance"] = rolling_balance

        rows = [
            (
                event["date"],
                event["delivery_reference"],
                event["delivery_qty"],
                event["requisition_qty"],
                event["requisition_office"],
                event["running_balance"],
            )
            for event in events
        ]
        metadata = (canonical_stock_no, item_name, description, unit, stock_category)
        return metadata, rows
    
    def get_all_stock_categories(self) -> List[str]:
        """
        Get all unique stock categories from the inventory.
        
        Returns:
            List of unique stock category names, sorted alphabetically
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT DISTINCT stock_category
            FROM daily_supply_issuance
            WHERE stock_category IS NOT NULL AND stock_category != ''
            ORDER BY stock_category
        """)
        
        results = cursor.fetchall()
        conn.close()
        return [row[0] for row in results]
    
    def get_available_months_from_requisitions(self) -> List[Tuple[int, int]]:
        """
        Get all unique month-year combinations from requisitions.
        
        Returns:
            List of tuples (year, month) sorted by year and month
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT DISTINCT strftime('%Y', date) as year, strftime('%m', date) as month
            FROM requisition
            WHERE date IS NOT NULL AND date != ''
            ORDER BY year DESC, month DESC
        """)
        
        results = cursor.fetchall()
        conn.close()
        return [(int(row[0]), int(row[1])) for row in results if row[0] and row[1]]

    def get_available_months_for_stock_no(self, stock_no: str) -> List[Tuple[int, int]]:
        """
        Get all unique month-year combinations for a specific stock number from both requisitions and deliveries.
        
        Args:
            stock_no: Stock number to get months for
            
        Returns:
            List of tuples (year, month) sorted by year and month descending
        """
        inventory = self.get_inventory_by_stock_no(stock_no)
        if not inventory:
            return []
            
        canonical_stock_no = str(inventory[3]).strip() if inventory[3] else str(stock_no).strip()
        
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Get months from both requisitions and deliveries
        cursor.execute("""
            SELECT DISTINCT strftime('%Y', date) as year, strftime('%m', date) as month
            FROM requisition
            WHERE (
                stock_no = ?
                OR TRIM(stock_no) = TRIM(?)
                OR LTRIM(stock_no, '0') = LTRIM(?, '0')
            )
            AND date IS NOT NULL AND date != ''
            
            UNION
            
            SELECT DISTINCT strftime('%Y', date) as year, strftime('%m', date) as month
            FROM delivery_report
            WHERE (
                stock_no = ?
                OR TRIM(stock_no) = TRIM(?)
                OR LTRIM(stock_no, '0') = LTRIM(?, '0')
            )
            AND date IS NOT NULL AND date != ''
            
            ORDER BY year DESC, month DESC
        """, (canonical_stock_no, canonical_stock_no, canonical_stock_no, 
              canonical_stock_no, canonical_stock_no, canonical_stock_no))
        
        results = cursor.fetchall()
        conn.close()
        return [(int(row[0]), int(row[1])) for row in results if row[0] and row[1]]

    def get_available_years_from_transactions(self) -> List[int]:
        """
        Get all unique years from requisition and delivery transactions.

        Returns:
            List of years sorted descending
        """
        conn = self.get_connection()
        cursor = conn.cursor()

        cursor.execute("""
            SELECT DISTINCT strftime('%Y', date) as year
            FROM requisition
            WHERE date IS NOT NULL AND date != ''
            UNION
            SELECT DISTINCT strftime('%Y', date) as year
            FROM delivery_report
            WHERE date IS NOT NULL AND date != ''
            ORDER BY year DESC
        """)

        results = cursor.fetchall()
        conn.close()
        return [int(row[0]) for row in results if row[0]]

    def get_monthly_running_balances(self, year: int, month: int) -> List[Tuple]:
        """
        Get per-item running balance snapshot at the end of the selected month.

        Logic:
        - Start from each item's current running_balance.
        - Reverse deliveries after the selected month.
        - Reverse requisitions after the selected month.
        This allows viewing historical balances (e.g., viewing July while current date is December).

        Args:
            year: Selected year (e.g. 2026)
            month: Selected month (1-12)

        Returns:
            List of tuples:
            (stock_no, stock_category, item, description, unit, running_balance_at_month_end)
        """
        if month < 1 or month > 12:
            return []

        cutoff_date = f"{year}-{month:02d}-{monthrange(year, month)[1]:02d}"
        conn = self.get_connection()
        cursor = conn.cursor()

        cursor.execute("""
            SELECT stock_no, stock_category, item, description, unit, running_balance
            FROM daily_supply_issuance
            ORDER BY stock_no
        """)
        inventory_items = cursor.fetchall()

        results = []
        for stock_no, stock_category, item_name, description, unit, current_running in inventory_items:
            canonical_stock_no = str(stock_no).strip() if stock_no else ""
            if not canonical_stock_no:
                continue

            current_running_balance = current_running if current_running is not None else 0

            # Transactions after cutoff are reversed to get historical snapshot.
            cursor.execute("""
                SELECT COALESCE(SUM(quantity), 0)
                FROM delivery_report
                WHERE date IS NOT NULL
                  AND date != ''
                  AND date > ?
                  AND (
                      stock_no = ?
                      OR TRIM(stock_no) = TRIM(?)
                      OR LTRIM(stock_no, '0') = LTRIM(?, '0')
                  )
            """, (cutoff_date, canonical_stock_no, canonical_stock_no, canonical_stock_no))
            delivery_after_cutoff = cursor.fetchone()[0] or 0

            cursor.execute("""
                SELECT COALESCE(SUM(quantity), 0)
                FROM requisition
                WHERE date IS NOT NULL
                  AND date != ''
                  AND date > ?
                  AND (
                      stock_no = ?
                      OR TRIM(stock_no) = TRIM(?)
                      OR LTRIM(stock_no, '0') = LTRIM(?, '0')
                  )
            """, (cutoff_date, canonical_stock_no, canonical_stock_no, canonical_stock_no))
            requisition_after_cutoff = cursor.fetchone()[0] or 0

            historical_running_balance = (
                current_running_balance - delivery_after_cutoff + requisition_after_cutoff
            )
            if historical_running_balance < 0:
                historical_running_balance = 0

            results.append((
                canonical_stock_no,
                stock_category or "",
                item_name or "",
                description or "",
                unit or "",
                historical_running_balance
            ))

        conn.close()
        return results
    
    def get_monthly_issuance_by_category(self, month: int, year: int, stock_category: Optional[str] = None) -> List[Tuple]:
        """
        Get monthly issuance data filtered by month, year, and optionally stock category.
        
        Args:
            month: Month (1-12)
            year: Year
            stock_category: Optional stock category filter
            
        Returns:
            List of tuples: (stock_no, stock_category, item, description, unit, receipt_quantity, issuance, running_balance)
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        if stock_category:
            cursor.execute("""
                SELECT dsi.stock_no, dsi.stock_category, dsi.item, dsi.description, dsi.unit, 
                       dsi.receipt_quantity
                FROM daily_supply_issuance dsi
                WHERE dsi.stock_category = ?
                ORDER BY dsi.stock_no
            """, (stock_category,))
        else:
            cursor.execute("""
                SELECT stock_no, stock_category, item, description, unit, receipt_quantity
                FROM daily_supply_issuance
                ORDER BY stock_no
            """)
        
        inventory_items = cursor.fetchall()
        
        # Calculate issuance and running balance for each item
        results = []
        for item in inventory_items:
            stock_no = item[0]
            cat = item[1]
            item_name = item[2]
            description = item[3] or ""
            unit = item[4]
            current_receipt_quantity = item[5]  # This is the current/deducted receipt qty
            
            # Get total issued quantity (all time) to calculate original receipt quantity
            total_issued_all_time = self.get_total_issued_quantity(stock_no)
            
            # Calculate original receipt quantity: current + all requisitions made
            # This gives us the original receipt qty before any deductions
            original_receipt_quantity = current_receipt_quantity + total_issued_all_time
            
            # Get total issuance for this month only
            issuance = self.get_total_issued_quantity(stock_no, month, year)
            
            # Calculate running balance: original_receipt_quantity - total_issued_up_to_and_including_this_month
            # Get all requisitions up to and including the selected month
            cursor.execute("""
                SELECT COALESCE(SUM(quantity), 0)
                FROM requisition
                WHERE stock_no = ?
                AND (strftime('%Y', date) < ? OR 
                     (strftime('%Y', date) = ? AND strftime('%m', date) <= ?))
            """, (stock_no, str(year), str(year), f"{month:02d}"))
            
            result = cursor.fetchone()
            total_issued_up_to_month = result[0] if result else 0
            running_balance = original_receipt_quantity - total_issued_up_to_month
            
            results.append((stock_no, cat, item_name, description, unit, original_receipt_quantity, issuance, running_balance))
        
        conn.close()
        return results
    
    def get_all_offices_from_requisitions(self) -> List[str]:
        """
        Get all unique offices from requisitions.
        
        Returns:
            List of unique office names, sorted alphabetically
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT DISTINCT office
            FROM requisition
            WHERE office IS NOT NULL AND office != ''
            ORDER BY office
        """)
        
        results = cursor.fetchall()
        conn.close()
        return [row[0] for row in results]
    
    def add_delivery_report(self, stock_no: str, stock_category: str, item: str, 
                           description: str, unit: str, name_of_delivery: str,
                           delivery_receipt: str, quantity: int, date: str) -> bool:
        """
        Add a delivery report record.
        
        Args:
            stock_no: Stock number
            stock_category: Stock category
            item: Item name
            description: Item description
            unit: Unit of measurement
            name_of_delivery: Name of the delivery/supplier
            delivery_receipt: Delivery receipt number
            quantity: Quantity delivered
            date: Date in YYYY-MM-DD format
            
        Returns:
            True if successful, False otherwise
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        try:
            cursor.execute("""
                INSERT INTO delivery_report 
                (stock_no, stock_category, item, description, unit, name_of_delivery, 
                 delivery_receipt, quantity, date)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (stock_no, stock_category, item, description, unit, name_of_delivery,
                  delivery_receipt, quantity, date))
            
            conn.commit()
            return True
        except Exception as e:
            print(f"Error in add_delivery_report: {e}")
            import traceback
            traceback.print_exc()
            conn.rollback()
            return False
        finally:
            conn.close()
    
    def get_all_delivery_reports(self) -> List[Tuple]:
        """
        Get all delivery reports.
        
        Returns:
            List of tuples: (id, stock_no, stock_category, item, description, unit,
                            name_of_delivery, delivery_receipt, quantity, date)
            Ordered by date (newest first)
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT id, stock_no, stock_category, item, description, unit,
                   name_of_delivery, delivery_receipt, quantity, date
            FROM delivery_report
            ORDER BY date DESC, id DESC
        """)
        
        results = cursor.fetchall()
        conn.close()
        return results
    
    def update_delivery_report(self, delivery_id: int, stock_no: str, stock_category: str, 
                              item: str, description: str, unit: str, name_of_delivery: str,
                              delivery_receipt: str, quantity: int, date: str) -> bool:
        """
        Update a delivery report record.
        
        Args:
            delivery_id: ID of the delivery report to update
            stock_no: Stock number
            stock_category: Stock category
            item: Item name
            description: Item description
            unit: Unit of measurement
            name_of_delivery: Name of the delivery/supplier
            delivery_receipt: Delivery receipt number
            quantity: Quantity delivered
            date: Date in YYYY-MM-DD format
            
        Returns:
            True if successful, False otherwise
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        try:
            cursor.execute("""
                UPDATE delivery_report 
                SET stock_no = ?, stock_category = ?, item = ?, description = ?, 
                    unit = ?, name_of_delivery = ?, delivery_receipt = ?, 
                    quantity = ?, date = ?
                WHERE id = ?
            """, (stock_no, stock_category, item, description, unit, name_of_delivery,
                  delivery_receipt, quantity, date, delivery_id))
            
            conn.commit()
            return cursor.rowcount > 0
        except Exception as e:
            conn.rollback()
            return False
        finally:
            conn.close()
    
    def get_requisition_by_id(self, req_id: int) -> Optional[Tuple]:
        """
        Get a specific requisition by ID.
        
        Args:
            req_id: Requisition ID
            
        Returns:
            Tuple of requisition data or None if not found
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT id, stock_no, unit, item, description, quantity, office, ris_no, date
            FROM requisition
            WHERE id = ?
        """, (req_id,))
        
        result = cursor.fetchone()
        conn.close()
        return result
    
    def update_requisition(self, req_id: int, stock_no: str, unit: str, item: str, 
                          description: str, quantity: int, office: str, ris_no: str, 
                          date: str) -> bool:
        """
        Update an existing requisition record.
        This will restore the old quantity to inventory and deduct the new quantity.
        
        Args:
            req_id: Requisition ID to update
            stock_no: New/updated stock number
            unit: New/updated unit
            item: New/updated item name
            description: New/updated description
            quantity: New/updated quantity
            office: New/updated office
            ris_no: New/updated RIS number
            date: New/updated date
            
        Returns:
            True if successful, False otherwise
        """
        conn = self.get_connection()
        cursor = conn.cursor()
        
        try:
            # Get the old requisition data using the shared cursor
            cursor.execute("""
                SELECT id, stock_no, unit, item, description, quantity, office, ris_no, date
                FROM requisition
                WHERE id = ?
            """, (req_id,))
            old_req = cursor.fetchone()
            if not old_req:
                return False
            
            old_stock_no = old_req[1]
            old_quantity = old_req[5]
            
            # Get current inventory for old stock number using the shared cursor
            cursor.execute("""
                SELECT id, office, stock_category, stock_no, item, description, unit,
                       receipt_quantity, running_balance
                FROM daily_supply_issuance
                WHERE stock_no = ?
                   OR TRIM(stock_no) = TRIM(?)
                   OR LTRIM(stock_no, '0') = LTRIM(?, '0')
                LIMIT 1
            """, (old_stock_no, old_stock_no, old_stock_no))
            old_inventory = cursor.fetchone()
            if not old_inventory:
                return False
            
            # Restore the old quantity back to inventory
            old_receipt_qty = old_inventory[7]
            old_running_balance = old_inventory[8]
            restored_receipt_qty = old_receipt_qty + old_quantity
            restored_running_balance = old_running_balance + old_quantity
            
            cursor.execute("""
                UPDATE daily_supply_issuance
                SET receipt_quantity = ?, running_balance = ?
                WHERE stock_no = ?
                   OR TRIM(stock_no) = TRIM(?)
                   OR LTRIM(stock_no, '0') = LTRIM(?, '0')
            """, (restored_receipt_qty, restored_running_balance,
                  old_stock_no, old_stock_no, old_stock_no))
            
            # Determine if the stock number changed
            same_item = (stock_no == old_stock_no or
                         stock_no.lstrip('0') == old_stock_no.lstrip('0') or
                         stock_no.strip() == old_stock_no.strip())

            if same_item:
                # Same item – use locally computed restored values (already written above)
                new_receipt_qty = restored_receipt_qty
                new_running_balance = restored_running_balance
            else:
                cursor.execute("""
                    SELECT id, office, stock_category, stock_no, item, description, unit,
                           receipt_quantity, running_balance
                    FROM daily_supply_issuance
                    WHERE stock_no = ?
                       OR TRIM(stock_no) = TRIM(?)
                       OR LTRIM(stock_no, '0') = LTRIM(?, '0')
                    LIMIT 1
                """, (stock_no, stock_no, stock_no))
                new_inventory = cursor.fetchone()
                if not new_inventory:
                    conn.rollback()
                    return False
                new_receipt_qty = new_inventory[7]
                new_running_balance = new_inventory[8]
            
            if quantity > new_running_balance:
                conn.rollback()
                return False
            
            # Deduct the new quantity from inventory
            updated_receipt_qty = new_receipt_qty - quantity
            updated_running_balance = new_running_balance - quantity
            
            # Ensure values don't go negative
            if updated_receipt_qty < 0:
                updated_receipt_qty = 0
            if updated_running_balance < 0:
                updated_running_balance = 0
            
            cursor.execute("""
                UPDATE daily_supply_issuance
                SET receipt_quantity = ?, running_balance = ?
                WHERE stock_no = ?
                   OR TRIM(stock_no) = TRIM(?)
                   OR LTRIM(stock_no, '0') = LTRIM(?, '0')
            """, (updated_receipt_qty, updated_running_balance,
                  stock_no, stock_no, stock_no))
            
            # Update the requisition record
            cursor.execute("""
                UPDATE requisition
                SET stock_no = ?, unit = ?, item = ?, description = ?, 
                    quantity = ?, office = ?, ris_no = ?, date = ?
                WHERE id = ?
            """, (stock_no, unit, item, description, quantity, office, ris_no, date, req_id))
            
            conn.commit()
            return True
            
        except Exception as e:
            conn.rollback()
            return False
        finally:
            conn.close()