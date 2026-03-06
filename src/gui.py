"""
GUI module for inventory management system.
Handles Tkinter interface with tabs for Daily Supply Issuance and Requisition Form.
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
from calendar import monthrange
from database import Database
from PIL import Image, ImageTk
import os
import sys

# Try to import tkcalendar for date picker
try:
    from tkcalendar import DateEntry
    TKCALENDAR_AVAILABLE = True
except ImportError:
    TKCALENDAR_AVAILABLE = False

def get_asset_path(filename):
    if getattr(sys, 'frozen', False):
        base_path = os.path.join(sys._MEIPASS, "assets")
    else:
        base_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'assets')
    return os.path.join(base_path, filename)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    import openpyxl.utils
    import openpyxl.styles
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

try:
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.units import inch
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.platypus import Image as RLImage
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False


class InventoryApp:
    """Main application with tabbed interface."""
    
    def __init__(self, root: tk.Tk, db: Database):
        """
        Initialize the main application.
        
        Args:
            root: Tkinter root window
            db: Database instance
        """
        self.root = root
        self.db = db
        self.setup_ui()
    
    def setup_ui(self):
        """Set up the main user interface with tabs."""
        self.root.title("Inventory Management System")
        self.root.geometry("1400x800")
        self.root.resizable(True, True)
        
        # Set window icon (taskbar and title bar icon)
        logo_path = get_asset_path("caap-logo.png")
        if os.path.exists(logo_path):
            try:
                # Load icon for window (smaller size for icon)
                icon_image = Image.open(logo_path)
                # Resize to standard icon size (32x32 or 64x64)
                icon_image = icon_image.resize((64, 64), Image.Resampling.LANCZOS)
                self.window_icon = ImageTk.PhotoImage(icon_image)
                # Set as window icon (works on Windows, Linux, macOS)
                self.root.iconphoto(True, self.window_icon)
            except Exception as e:
                print(f"Error loading window icon: {e}")
        
        # Configure style for better appearance
        style = ttk.Style()
        style.theme_use('clam')
        
        # Create notebook (tab container)
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Bind tab change event to close calendar dropdown
        self.notebook.bind('<<NotebookTabChanged>>', lambda e: self.close_calendar_dropdown())
        
        # Create Daily Supply Issuance tab
        self.daily_supply_frame = ttk.Frame(self.notebook, padding="10")
        self.notebook.add(self.daily_supply_frame, text="Daily Supply Issuance")
        self.setup_daily_supply_tab()
        
        # Create Requisition Form tab
        self.requisition_frame = ttk.Frame(self.notebook, padding="10")
        self.notebook.add(self.requisition_frame, text="Requisition Form")
        self.setup_requisition_tab()
        
        # Create Requisition Orders tab
        self.requisition_orders_frame = ttk.Frame(self.notebook, padding="10")
        self.notebook.add(self.requisition_orders_frame, text="Requisition Orders")
        self.setup_requisition_orders_tab()
        
        # Create Delivery Report tab
        self.delivery_report_frame = ttk.Frame(self.notebook, padding="10")
        self.notebook.add(self.delivery_report_frame, text="Delivery Report")
        self.setup_delivery_report_tab()

        # Create Monthly Running Balance tab
        self.monthly_running_balance_frame = ttk.Frame(self.notebook, padding="10")
        self.notebook.add(self.monthly_running_balance_frame, text="MONTHLY RUNNING BALANCE")
        self.setup_monthly_running_balance_tab()
    
    def setup_daily_supply_tab(self):
        """Set up the Daily Supply Issuance tab with inventory table."""
        # Title
        title_label = ttk.Label(self.daily_supply_frame, text="Daily Supply Issuance", 
                               font=("Arial", 16, "bold"))
        title_label.pack(pady=(0, 10))
        
        # Search / filter frame
        search_frame = ttk.Frame(self.daily_supply_frame)
        search_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(search_frame, text="Search:", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
        self.search_var = tk.StringVar()
        self.search_var.trace("w", self.filter_inventory)
        search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=30)
        search_entry.pack(side=tk.LEFT, padx=5)

        # Category filter
        ttk.Label(search_frame, text="Category:", font=("Arial", 10)).pack(side=tk.LEFT, padx=(10, 5))
        self.inventory_category_var = tk.StringVar(value="All")
        # Reuse stock categories from database if available, otherwise fall back to common defaults
        try:
            inv_categories = self.db.get_all_stock_categories()
        except Exception:
            inv_categories = []
        if not inv_categories:
            inv_categories = ["Office", "Janitorial", "Medical"]
        self.inventory_category_combo = ttk.Combobox(
            search_frame,
            textvariable=self.inventory_category_var,
            values=["All"] + inv_categories,
            width=18,
            state="readonly",
        )
        self.inventory_category_combo.pack(side=tk.LEFT, padx=5)
        self.inventory_category_combo.current(0)
        self.inventory_category_combo.bind("<<ComboboxSelected>>", lambda e: self.filter_inventory())
        
        # Refresh button
        refresh_button = ttk.Button(search_frame, text="Refresh", command=self.refresh_inventory)
        refresh_button.pack(side=tk.LEFT, padx=5)
        
        # Edit button
        edit_inventory_button = ttk.Button(search_frame, text="Edit", command=self.edit_selected_inventory)
        edit_inventory_button.pack(side=tk.LEFT, padx=5)
        
        # Generate Report button (opens modal)
        generate_report_button = ttk.Button(search_frame, text="Generate Report", 
                                            command=self.show_running_balance_modal)
        generate_report_button.pack(side=tk.LEFT, padx=5)
        
        # Delivery button (opens modal)
        delivery_button = ttk.Button(search_frame, text="Delivery", 
                                       command=self.show_add_receipt_modal)
        delivery_button.pack(side=tk.LEFT, padx=5)
        
        # Add Item button
        add_item_button = ttk.Button(search_frame, text="Add Item", 
                                     command=self.show_add_item_modal)
        add_item_button.pack(side=tk.LEFT, padx=5)

        # Export Daily Supply Issuance to Excel (exports current view of the table)
        export_inventory_button = ttk.Button(
            search_frame,
            text="Export to Excel",
            command=self.export_inventory_to_excel,
        )
        export_inventory_button.pack(side=tk.LEFT, padx=5)
        
        # Treeview frame with scrollbars
        tree_frame = ttk.Frame(self.daily_supply_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)
        
        # Create treeview with columns: Stock No., Stock Category, Item, Description, Unit, Receipt Qty
        columns = ("Stock No.", "Stock Category", "Item", "Description", "Unit", "Receipt Qty")
        self.inventory_tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=25)
        
        # Configure column headings
        self.inventory_tree.heading("Stock No.", text="Stock No.")
        self.inventory_tree.heading("Stock Category", text="Stock Category")
        self.inventory_tree.heading("Item", text="Item")
        self.inventory_tree.heading("Description", text="Description")
        self.inventory_tree.heading("Unit", text="Unit")
        self.inventory_tree.heading("Receipt Qty", text="Receipt Qty")
        
        # Configure column widths
        self.inventory_tree.column("Stock No.", width=100, anchor=tk.CENTER)
        self.inventory_tree.column("Stock Category", width=120, anchor=tk.CENTER)
        self.inventory_tree.column("Item", width=200, anchor=tk.W)
        self.inventory_tree.column("Description", width=200, anchor=tk.W)
        self.inventory_tree.column("Unit", width=80, anchor=tk.CENTER)
        self.inventory_tree.column("Receipt Qty", width=100, anchor=tk.CENTER)
        
        # Scrollbars
        v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.inventory_tree.yview)
        h_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.inventory_tree.xview)
        self.inventory_tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        
        # Grid layout
        self.inventory_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        h_scrollbar.grid(row=1, column=0, sticky=(tk.W, tk.E))
        
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)
        
        # Bind double-click event
        self.inventory_tree.bind("<Double-1>", self.on_inventory_tree_double_click)
        
        # Double-click instruction text
        instruction_label = ttk.Label(self.daily_supply_frame, 
                                     text="Double-click a row or select and click 'Edit' to modify inventory item details.",
                                     font=("Arial", 9), foreground="gray")
        instruction_label.pack(pady=(5, 0))
        
        # Status bar frame
        status_frame = ttk.Frame(self.daily_supply_frame)
        status_frame.pack(fill=tk.X, pady=(10, 0))
        
        # Status label (left side - "Ready")
        self.ready_label = ttk.Label(status_frame, text="Ready", font=("Arial", 9))
        self.ready_label.pack(side=tk.LEFT)
        
        # Status label (right side - "Total items: X")
        self.status_label = ttk.Label(status_frame, text="", font=("Arial", 9))
        self.status_label.pack(side=tk.RIGHT)
        
        # Load initial data
        self.refresh_inventory()
    
    def setup_requisition_tab(self):
        """Set up the Requisition Form tab."""
        # Title
        title_label = ttk.Label(self.requisition_frame, text="Requisition Form", 
                               font=("Arial", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=2, pady=(0, 10))
        
        # Search frame
        search_frame = ttk.Frame(self.requisition_frame)
        search_frame.grid(row=1, column=0, columnspan=2, pady=5, padx=5, sticky=(tk.W, tk.E))
        
        ttk.Label(search_frame, text="Search Item:", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
        self.req_search_var = tk.StringVar()
        self.req_search_var.trace("w", lambda *args: self.filter_requisition_items())
        req_search_entry = ttk.Entry(search_frame, textvariable=self.req_search_var, width=50)
        req_search_entry.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        req_search_entry.bind("<FocusIn>", lambda e: self.close_calendar_dropdown())
        
        # Items list frame for selection
        items_list_frame = ttk.Frame(self.requisition_frame)
        items_list_frame.grid(row=2, column=0, columnspan=2, pady=5, padx=5, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Create treeview for item selection
        columns = ("Stock No.", "Stock Category", "Item", "Description", "Unit", "Available Qty")
        self.req_items_tree = ttk.Treeview(items_list_frame, columns=columns, show="headings", height=8)
        
        # Configure column headings
        self.req_items_tree.heading("Stock No.", text="Stock No.")
        self.req_items_tree.heading("Stock Category", text="Stock Category")
        self.req_items_tree.heading("Item", text="Item")
        self.req_items_tree.heading("Description", text="Description")
        self.req_items_tree.heading("Unit", text="Unit")
        self.req_items_tree.heading("Available Qty", text="Available Qty")
        
        # Configure column widths
        self.req_items_tree.column("Stock No.", width=100, anchor=tk.CENTER)
        self.req_items_tree.column("Stock Category", width=120, anchor=tk.CENTER)
        self.req_items_tree.column("Item", width=150, anchor=tk.W)
        self.req_items_tree.column("Description", width=180, anchor=tk.W)
        self.req_items_tree.column("Unit", width=80, anchor=tk.CENTER)
        self.req_items_tree.column("Available Qty", width=100, anchor=tk.CENTER)
        
        # Scrollbars
        req_v_scroll = ttk.Scrollbar(items_list_frame, orient=tk.VERTICAL, command=self.req_items_tree.yview)
        req_h_scroll = ttk.Scrollbar(items_list_frame, orient=tk.HORIZONTAL, command=self.req_items_tree.xview)
        self.req_items_tree.configure(yscrollcommand=req_v_scroll.set, xscrollcommand=req_h_scroll.set)
        
        # Grid layout
        self.req_items_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        req_v_scroll.grid(row=0, column=1, sticky=(tk.N, tk.S))
        req_h_scroll.grid(row=1, column=0, sticky=(tk.W, tk.E))
        
        items_list_frame.grid_rowconfigure(0, weight=1)
        items_list_frame.grid_columnconfigure(0, weight=1)
        
        # Bind selection event
        self.req_items_tree.bind("<<TreeviewSelect>>", self.on_requisition_item_select)
        self.req_items_tree.bind("<ButtonPress-1>", lambda e: self.close_calendar_dropdown())
        
        # Load initial items
        self.load_requisition_items()
        
        # Separator
        ttk.Separator(self.requisition_frame, orient=tk.HORIZONTAL).grid(row=3, column=0, columnspan=2, pady=10, sticky=(tk.W, tk.E))
        
        # Stock No.
        ttk.Label(self.requisition_frame, text="Stock No.:", font=("Arial", 10)).grid(
            row=4, column=0, sticky=tk.W, pady=5, padx=5
        )
        self.stock_no_var = tk.StringVar()
        self.stock_no_entry = ttk.Entry(self.requisition_frame, textvariable=self.stock_no_var, width=40)
        self.stock_no_entry.grid(row=4, column=1, pady=5, padx=5, sticky=(tk.W, tk.E))
        self.stock_no_entry.bind("<FocusOut>", self.on_stock_no_change)
        self.stock_no_entry.bind("<FocusIn>", lambda e: self.close_calendar_dropdown())
        
        # Unit
        ttk.Label(self.requisition_frame, text="Unit:", font=("Arial", 10)).grid(
            row=5, column=0, sticky=tk.W, pady=5, padx=5
        )
        self.unit_var = tk.StringVar()
        self.unit_entry = ttk.Entry(self.requisition_frame, textvariable=self.unit_var, width=40, state="readonly")
        self.unit_entry.grid(row=5, column=1, pady=5, padx=5, sticky=(tk.W, tk.E))
        
        # Item
        ttk.Label(self.requisition_frame, text="Item:", font=("Arial", 10)).grid(
            row=6, column=0, sticky=tk.W, pady=5, padx=5
        )
        self.item_var = tk.StringVar()
        self.item_entry = ttk.Entry(self.requisition_frame, textvariable=self.item_var, width=40, state="readonly")
        self.item_entry.grid(row=6, column=1, pady=5, padx=5, sticky=(tk.W, tk.E))
        
        # Description
        ttk.Label(self.requisition_frame, text="Description:", font=("Arial", 10)).grid(
            row=7, column=0, sticky=tk.W, pady=5, padx=5
        )
        self.description_var = tk.StringVar()
        self.description_entry = ttk.Entry(self.requisition_frame, textvariable=self.description_var, width=40, state="readonly")
        self.description_entry.grid(row=7, column=1, pady=5, padx=5, sticky=(tk.W, tk.E))
        
        # Quantity
        ttk.Label(self.requisition_frame, text="Quantity:", font=("Arial", 10)).grid(
            row=8, column=0, sticky=tk.W, pady=5, padx=5
        )
        self.quantity_var = tk.StringVar()
        self.quantity_entry = ttk.Entry(self.requisition_frame, textvariable=self.quantity_var, width=40)
        self.quantity_entry.grid(row=8, column=1, pady=5, padx=5, sticky=(tk.W, tk.E))
        self.quantity_entry.bind("<FocusIn>", lambda e: self.close_calendar_dropdown())
        
        # Office (Dropdown)
        ttk.Label(self.requisition_frame, text="Office:", font=("Arial", 10)).grid(
            row=9, column=0, sticky=tk.W, pady=5, padx=5
        )
        self.office_var = tk.StringVar()
        # Office list based on Stock-Control.csv Requisition sheet
        offices = [
            "ALPT", "ADMIN", "COLLECTION", "COMCEN", "DISBURSING", "SUPPLY", "ACCOUNTING", "SAFETY", "MEDICAL",
            "PTB", "VPA", "CONCESSION", "BUDGET", "AEMS", "CSIS", "LEGAL UNIT", 
            "BAC", "CAAMS", "ATS", "ANS", "RTWPG", "COA", "ARFF",
            "SIARGAO AIRPORT", "TANDAG AIRPORT", "BISLIG AIRPORT"
        ]
        self.office_combo = ttk.Combobox(self.requisition_frame, textvariable=self.office_var, 
                                         values=offices, width=37, state="readonly")
        self.office_combo.grid(row=9, column=1, pady=5, padx=5, sticky=(tk.W, tk.E))
        self.office_combo.bind("<FocusIn>", lambda e: self.close_calendar_dropdown())
        self.office_combo.bind("<<ComboboxSelected>>", lambda e: self.close_calendar_dropdown())
        
        # RIS No.
        ttk.Label(self.requisition_frame, text="RIS No.:", font=("Arial", 10)).grid(
            row=10, column=0, sticky=tk.W, pady=5, padx=5
        )
        self.ris_no_var = tk.StringVar()
        self.ris_no_entry = ttk.Entry(self.requisition_frame, textvariable=self.ris_no_var, width=40)
        self.ris_no_entry.grid(row=10, column=1, pady=5, padx=5, sticky=(tk.W, tk.E))
        self.ris_no_entry.bind("<FocusIn>", lambda e: self.close_calendar_dropdown())
        
        # Date
        ttk.Label(self.requisition_frame, text="Date:", font=("Arial", 10)).grid(
            row=11, column=0, sticky=tk.W, pady=5, padx=5
        )
        self.date_var = tk.StringVar()
        # Set default date to today
        today = datetime.now().strftime("%Y-%m-%d")
        self.date_var.set(today)
        
        # Use DateEntry calendar picker if available, otherwise use regular Entry
        if TKCALENDAR_AVAILABLE:
            self.date_entry = DateEntry(
                self.requisition_frame,
                width=37,
                background='darkblue',
                foreground='white',
                borderwidth=2,
                date_pattern='yyyy-mm-dd',
                textvariable=self.date_var,
                showweeknumbers=False
            )
            self.date_entry.grid(row=11, column=1, pady=5, padx=5, sticky=(tk.W, tk.E))
        else:
            self.date_entry = ttk.Entry(self.requisition_frame, textvariable=self.date_var, width=40)
            self.date_entry.grid(row=11, column=1, pady=5, padx=5, sticky=(tk.W, tk.E))
        
        # Available Balance Label
        self.balance_label = ttk.Label(self.requisition_frame, text="Available Balance: -", 
                                       font=("Arial", 10, "italic"), foreground="blue")
        self.balance_label.grid(row=12, column=0, columnspan=2, pady=10)
        
        # Submit button
        submit_button = ttk.Button(self.requisition_frame, text="Submit Requisition", 
                                  command=self.submit_requisition, width=30)
        submit_button.grid(row=13, column=0, columnspan=2, pady=20)
        
        # Clear button
        clear_button = ttk.Button(self.requisition_frame, text="Clear Form", 
                                 command=self.clear_form, width=30)
        clear_button.grid(row=14, column=0, columnspan=2, pady=5)
        
        # Configure grid weights
        self.requisition_frame.columnconfigure(1, weight=1)
        self.requisition_frame.grid_rowconfigure(2, weight=1)
    
    def setup_requisition_orders_tab(self):
        """Set up the Requisition Orders tab to display all submitted requisitions."""
        # Title
        title_label = ttk.Label(self.requisition_orders_frame, text="Requisition Orders", 
                               font=("Arial", 16, "bold"))
        title_label.pack(pady=(0, 10))
        
        # Search and filter frame
        search_frame = ttk.Frame(self.requisition_orders_frame)
        search_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(search_frame, text="Search:", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
        self.requisition_search_var = tk.StringVar()
        self.requisition_search_var.trace("w", self.filter_requisitions)
        requisition_search_entry = ttk.Entry(search_frame, textvariable=self.requisition_search_var, width=30)
        requisition_search_entry.pack(side=tk.LEFT, padx=5)

        # Month filter for requisitions (All months or a specific month)
        ttk.Label(search_frame, text="Month:", font=("Arial", 10)).pack(side=tk.LEFT, padx=(12, 5))
        self.requisition_month_var = tk.StringVar(value="All")
        requisition_month_options = ["All"] + [
            datetime(2000, m, 1).strftime("%B") for m in range(1, 13)
        ]
        requisition_month_combo = ttk.Combobox(
            search_frame,
            textvariable=self.requisition_month_var,
            values=requisition_month_options,
            width=15,
            state="readonly",
        )
        requisition_month_combo.current(0)
        requisition_month_combo.pack(side=tk.LEFT, padx=5)
        requisition_month_combo.bind("<<ComboboxSelected>>", self.filter_requisitions)
        
        # Refresh button
        refresh_requisitions_button = ttk.Button(search_frame, text="Refresh", command=self.refresh_requisitions)
        refresh_requisitions_button.pack(side=tk.LEFT, padx=5)
        
        # Edit button
        edit_requisition_button = ttk.Button(search_frame, text="Edit", command=self.edit_selected_requisition)
        edit_requisition_button.pack(side=tk.LEFT, padx=5)
        
        # Clear search button
        clear_requisition_search_button = ttk.Button(search_frame, text="Clear", command=self.clear_requisition_search)
        clear_requisition_search_button.pack(side=tk.LEFT, padx=5)

        # Export to Excel button (exports currently displayed requisitions, without ID column)
        export_req_button = ttk.Button(
            search_frame,
            text="Export to Excel",
            command=self.export_requisitions_to_excel,
        )
        export_req_button.pack(side=tk.LEFT, padx=5)

        # Stock card report button
        stock_card_button = ttk.Button(
            search_frame,
            text="Stock Card Report",
            command=self.show_stock_card_modal
        )
        stock_card_button.pack(side=tk.LEFT, padx=5)
        
        # Treeview frame with scrollbars
        tree_frame = ttk.Frame(self.requisition_orders_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)
        
        # Create treeview
        columns = ("ID", "Date", "Stock No.", "Item", "Description", "Quantity", "Unit", "Office", "RIS No.")
        self.requisition_tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=20)
        
        # Configure column headings
        self.requisition_tree.heading("ID", text="ID")
        self.requisition_tree.heading("Date", text="Date")
        self.requisition_tree.heading("Stock No.", text="Stock No.")
        self.requisition_tree.heading("Item", text="Item")
        self.requisition_tree.heading("Description", text="Description")
        self.requisition_tree.heading("Quantity", text="Quantity")
        self.requisition_tree.heading("Unit", text="Unit")
        self.requisition_tree.heading("Office", text="Office")
        self.requisition_tree.heading("RIS No.", text="RIS No.")
        
        # Configure column widths
        self.requisition_tree.column("ID", width=50, anchor=tk.CENTER)
        self.requisition_tree.column("Date", width=100, anchor=tk.CENTER)
        self.requisition_tree.column("Stock No.", width=100, anchor=tk.CENTER)
        self.requisition_tree.column("Item", width=200, anchor=tk.W)
        self.requisition_tree.column("Description", width=250, anchor=tk.W)
        self.requisition_tree.column("Quantity", width=80, anchor=tk.CENTER)
        self.requisition_tree.column("Unit", width=80, anchor=tk.CENTER)
        self.requisition_tree.column("Office", width=150, anchor=tk.W)
        self.requisition_tree.column("RIS No.", width=100, anchor=tk.CENTER)
        
        # Scrollbars
        v_scrollbar_req = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.requisition_tree.yview)
        h_scrollbar_req = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.requisition_tree.xview)
        self.requisition_tree.configure(yscrollcommand=v_scrollbar_req.set, xscrollcommand=h_scrollbar_req.set)
        
        # Grid layout
        self.requisition_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scrollbar_req.grid(row=0, column=1, sticky=(tk.N, tk.S))
        h_scrollbar_req.grid(row=1, column=0, sticky=(tk.W, tk.E))
        
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)
        
        # Bind double-click event for editing
        self.requisition_tree.bind("<Double-1>", self.on_requisition_tree_double_click)
        
        # Instruction label
        instruction_label = ttk.Label(self.requisition_orders_frame, 
                                     text="Double-click a row or select and click 'Edit' to modify requisition details.",
                                     font=("Arial", 9), foreground="gray")
        instruction_label.pack(pady=(5, 0))
        
        # Status label
        self.requisition_status_label = ttk.Label(self.requisition_orders_frame, text="", font=("Arial", 9))
        self.requisition_status_label.pack(pady=(5, 0))
        
        # Load initial data
        self.refresh_requisitions()
    
    def setup_delivery_report_tab(self):
        """Set up the Delivery Report tab."""
        # Title
        title_label = ttk.Label(self.delivery_report_frame, text="Delivery Report", 
                               font=("Arial", 16, "bold"))
        title_label.pack(pady=10)
        
        # Search and refresh frame
        search_frame = ttk.Frame(self.delivery_report_frame)
        search_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(search_frame, text="Search:", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
        self.delivery_search_var = tk.StringVar()
        self.delivery_search_var.trace("w", lambda *args: self.filter_deliveries())
        search_entry = ttk.Entry(search_frame, textvariable=self.delivery_search_var, width=30)
        search_entry.pack(side=tk.LEFT, padx=5)
        
        refresh_button = ttk.Button(search_frame, text="Refresh", command=self.refresh_deliveries)
        refresh_button.pack(side=tk.LEFT, padx=5)

        ttk.Label(search_frame, text="Stock Category:", font=("Arial", 10)).pack(side=tk.LEFT, padx=(12, 5))
        self.delivery_category_var = tk.StringVar(value="All")
        categories = self.db.get_all_stock_categories()
        if not categories:
            categories = ["Office", "Janitorial", "Medical"]
        self.delivery_category_combo = ttk.Combobox(
            search_frame,
            textvariable=self.delivery_category_var,
            values=["All"] + categories,
            width=20,
            state="readonly"
        )
        self.delivery_category_combo.pack(side=tk.LEFT, padx=5)
        self.delivery_category_combo.current(0)
        self.delivery_category_combo.bind("<<ComboboxSelected>>", lambda e: self.filter_deliveries())
        
        # Edit button for delivery report
        edit_delivery_button = ttk.Button(search_frame, text="Edit", command=self.edit_selected_delivery)
        edit_delivery_button.pack(side=tk.LEFT, padx=5)

        # Export to Excel button for Delivery Report
        export_del_button = ttk.Button(
            search_frame,
            text="Export to Excel",
            command=self.export_deliveries_to_excel,
        )
        export_del_button.pack(side=tk.LEFT, padx=5)
        
        # Treeview frame with scrollbars
        tree_frame = ttk.Frame(self.delivery_report_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)
        
        # Create treeview with columns
        columns = ("Date", "Stock No.", "Stock Category", "Item", "Description", "Unit", 
                  "Name of Delivery", "Delivery Receipt", "Quantity")
        self.delivery_tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=25)
        
        # Configure column headings
        self.delivery_tree.heading("Date", text="Date")
        self.delivery_tree.heading("Stock No.", text="Stock No.")
        self.delivery_tree.heading("Stock Category", text="Stock Category")
        self.delivery_tree.heading("Item", text="Item")
        self.delivery_tree.heading("Description", text="Description")
        self.delivery_tree.heading("Unit", text="Unit")
        self.delivery_tree.heading("Name of Delivery", text="Name of Delivery")
        self.delivery_tree.heading("Delivery Receipt", text="Delivery Receipt")
        self.delivery_tree.heading("Quantity", text="Quantity")
        
        # Configure column widths
        self.delivery_tree.column("Date", width=100, anchor=tk.CENTER)
        self.delivery_tree.column("Stock No.", width=100, anchor=tk.CENTER)
        self.delivery_tree.column("Stock Category", width=120, anchor=tk.CENTER)
        self.delivery_tree.column("Item", width=180, anchor=tk.W)
        self.delivery_tree.column("Description", width=200, anchor=tk.W)
        self.delivery_tree.column("Unit", width=80, anchor=tk.CENTER)
        self.delivery_tree.column("Name of Delivery", width=150, anchor=tk.W)
        self.delivery_tree.column("Delivery Receipt", width=120, anchor=tk.CENTER)
        self.delivery_tree.column("Quantity", width=80, anchor=tk.CENTER)
        
        # Scrollbars
        v_scrollbar_del = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.delivery_tree.yview)
        h_scrollbar_del = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.delivery_tree.xview)
        self.delivery_tree.configure(yscrollcommand=v_scrollbar_del.set, xscrollcommand=h_scrollbar_del.set)
        
        # Grid layout
        self.delivery_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scrollbar_del.grid(row=0, column=1, sticky=(tk.N, tk.S))
        h_scrollbar_del.grid(row=1, column=0, sticky=(tk.W, tk.E))
        
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)
        
        # Bind double-click event for editing
        self.delivery_tree.bind("<Double-1>", self.on_delivery_tree_double_click)
        
        # Instruction label
        instruction_label = ttk.Label(self.delivery_report_frame, 
                                     text="Double-click a row or select and click 'Edit' to modify delivery details.",
                                     font=("Arial", 9), foreground="gray")
        instruction_label.pack(pady=(5, 0))
        
        # Status label
        self.delivery_status_label = ttk.Label(self.delivery_report_frame, text="", font=("Arial", 9))
        self.delivery_status_label.pack(pady=(5, 0))
        
        # Load initial data
        self.refresh_deliveries()

    def setup_monthly_running_balance_tab(self):
        """Set up the Monthly Running Balance tab."""
        title_label = ttk.Label(
            self.monthly_running_balance_frame,
            text="Monthly Running Balance",
            font=("Arial", 16, "bold")
        )
        title_label.pack(pady=(0, 10))

        filter_frame = ttk.Frame(self.monthly_running_balance_frame)
        filter_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(filter_frame, text="Month:", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
        self.monthly_balance_month_var = tk.StringVar()
        self.month_name_to_number = {
            datetime(2000, month, 1).strftime("%B"): month for month in range(1, 13)
        }
        month_values = list(self.month_name_to_number.keys())
        month_combo = ttk.Combobox(
            filter_frame,
            textvariable=self.monthly_balance_month_var,
            values=month_values,
            width=15,
            state="readonly"
        )
        month_combo.pack(side=tk.LEFT, padx=5)

        ttk.Label(filter_frame, text="Year:", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
        self.monthly_balance_year_var = tk.StringVar()
        current_year = datetime.now().year
        available_years = self.db.get_available_years_from_transactions()
        if current_year not in available_years:
            available_years.insert(0, current_year)
        year_values = [str(year) for year in sorted(set(available_years), reverse=True)]
        year_combo = ttk.Combobox(
            filter_frame,
            textvariable=self.monthly_balance_year_var,
            values=year_values,
            width=10,
            state="readonly"
        )
        year_combo.pack(side=tk.LEFT, padx=5)

        ttk.Label(filter_frame, text="Stock Category:", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
        self.monthly_balance_category_var = tk.StringVar(value="All")
        categories = ["Office", "Janitor", "Medical"]
        self.monthly_balance_category_combo = ttk.Combobox(
            filter_frame,
            textvariable=self.monthly_balance_category_var,
            values=["All"] + categories,
            width=18,
            state="readonly"
        )
        self.monthly_balance_category_combo.pack(side=tk.LEFT, padx=5)
        self.monthly_balance_category_combo.current(0)

        # Search bar for monthly running balance
        ttk.Label(filter_frame, text="Search:", font=("Arial", 10)).pack(side=tk.LEFT, padx=(15, 5))
        self.monthly_balance_search_var = tk.StringVar()
        self.monthly_balance_search_var.trace("w", lambda *args: self.refresh_monthly_running_balance_table(silent=True))
        monthly_search_entry = ttk.Entry(filter_frame, textvariable=self.monthly_balance_search_var, width=25)
        monthly_search_entry.pack(side=tk.LEFT, padx=5)

        refresh_button = ttk.Button(
            filter_frame,
            text="Refresh",
            command=self.refresh_monthly_running_balance_table
        )
        refresh_button.pack(side=tk.LEFT, padx=10)
        
        # Print Monthly Running Balance button (opens preview modal)
        print_button = ttk.Button(
            filter_frame,
            text="Print",
            command=self.show_monthly_running_balance_preview_modal,
        )
        print_button.pack(side=tk.LEFT, padx=5)

        # Export Monthly Running Balance data to Excel
        export_mrb_button = ttk.Button(
            filter_frame,
            text="Export to Excel",
            command=self.export_monthly_running_balance_to_excel,
        )
        export_mrb_button.pack(side=tk.LEFT, padx=5)

        # Default selection: current month/year
        self.monthly_balance_month_var.set(datetime.now().strftime("%B"))
        self.monthly_balance_year_var.set(str(current_year))

        # Auto-refresh when selection changes
        month_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_monthly_running_balance_table())
        year_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_monthly_running_balance_table())
        self.monthly_balance_category_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_monthly_running_balance_table())

        tree_frame = ttk.Frame(self.monthly_running_balance_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("Stock No.", "Stock Category", "Item", "Description", "Unit", "Running Balance")
        self.monthly_balance_tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=25)

        self.monthly_balance_tree.heading("Stock No.", text="Stock No.")
        self.monthly_balance_tree.heading("Stock Category", text="Stock Category")
        self.monthly_balance_tree.heading("Item", text="Item")
        self.monthly_balance_tree.heading("Description", text="Description")
        self.monthly_balance_tree.heading("Unit", text="Unit")
        self.monthly_balance_tree.heading("Running Balance", text="Running Balance (Jan to Selected Month)")

        self.monthly_balance_tree.column("Stock No.", width=100, anchor=tk.CENTER)
        self.monthly_balance_tree.column("Stock Category", width=120, anchor=tk.CENTER)
        self.monthly_balance_tree.column("Item", width=200, anchor=tk.W)
        self.monthly_balance_tree.column("Description", width=220, anchor=tk.W)
        self.monthly_balance_tree.column("Unit", width=80, anchor=tk.CENTER)
        self.monthly_balance_tree.column("Running Balance", width=220, anchor=tk.CENTER)

        v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.monthly_balance_tree.yview)
        h_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.monthly_balance_tree.xview)
        self.monthly_balance_tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

        self.monthly_balance_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        h_scrollbar.grid(row=1, column=0, sticky=(tk.W, tk.E))
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)

        self.monthly_balance_tree.tag_configure("low_stock", background="#ffd6e8")

        self.monthly_balance_status_label = ttk.Label(
            self.monthly_running_balance_frame,
            text="",
            font=("Arial", 9)
        )
        self.monthly_balance_status_label.pack(pady=(5, 0))
        
        self.refresh_monthly_running_balance_table(silent=True)
    
    def show_monthly_running_balance_preview_modal(self):
        """Open a modal to preview & print Monthly Running Balance with its own filters."""
        modal = tk.Toplevel(self.root)
        modal.title("Monthly Running Balance Report")
        modal.geometry("1000x600")
        modal.transient(self.root)
        modal.grab_set()

        # Center the modal
        modal.update_idletasks()
        x = (modal.winfo_screenwidth() // 2) - (modal.winfo_width() // 2)
        y = (modal.winfo_screenheight() // 2) - (modal.winfo_height() // 2)
        modal.geometry(f"+{x}+{y}")

        # Title
        title_label = ttk.Label(
            modal,
            text="Monthly Running Balance Report",
            font=("Arial", 14, "bold"),
        )
        title_label.pack(pady=10)

        # Filter frame
        filter_frame = ttk.Frame(modal, padding="10")
        filter_frame.pack(fill=tk.X, pady=5)

        # Month selection
        ttk.Label(filter_frame, text="Month:", font=("Arial", 10)).grid(
            row=0, column=0, padx=5, sticky=tk.W
        )
        month_var = tk.StringVar()
        month_values = list(self.month_name_to_number.keys())
        month_combo = ttk.Combobox(
            filter_frame,
            textvariable=month_var,
            values=month_values,
            width=15,
            state="readonly",
        )
        # Default: current month
        month_combo.set(datetime.now().strftime("%B"))
        month_combo.grid(row=0, column=1, padx=5, sticky=tk.W)

        # Year selection
        ttk.Label(filter_frame, text="Year:", font=("Arial", 10)).grid(
            row=0, column=2, padx=5, sticky=tk.W
        )
        year_var = tk.StringVar()
        current_year = datetime.now().year
        available_years = self.db.get_available_years_from_transactions()
        if current_year not in available_years:
            available_years.insert(0, current_year)
        year_values = [str(year) for year in sorted(set(available_years), reverse=True)]
        year_combo = ttk.Combobox(
            filter_frame,
            textvariable=year_var,
            values=year_values,
            width=10,
            state="readonly",
        )
        year_combo.set(str(current_year))
        year_combo.grid(row=0, column=3, padx=5, sticky=tk.W)

        # Stock Category selection
        ttk.Label(filter_frame, text="Stock Category:", font=("Arial", 10)).grid(
            row=0, column=4, padx=5, sticky=tk.W
        )
        category_var = tk.StringVar(value="All")
        categories = ["Office", "Janitor", "Medical"]
        category_combo = ttk.Combobox(
            filter_frame,
            textvariable=category_var,
            values=["All"] + categories,
            width=18,
            state="readonly",
        )
        category_combo.grid(row=0, column=5, padx=5, sticky=tk.W)
        category_combo.current(0)

        # Results frame
        results_frame = ttk.Frame(modal)
        results_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Treeview for preview
        columns = ("Stock No.", "Stock Category", "Item", "Description", "Unit", "Running Balance")
        results_tree = ttk.Treeview(
            results_frame, columns=columns, show="headings", height=20
        )

        results_tree.heading("Stock No.", text="Stock No.")
        results_tree.heading("Stock Category", text="Stock Category")
        results_tree.heading("Item", text="Item")
        results_tree.heading("Description", text="Description")
        results_tree.heading("Unit", text="Unit")
        results_tree.heading("Running Balance", text="Running Balance")

        results_tree.column("Stock No.", width=100, anchor=tk.CENTER)
        results_tree.column("Stock Category", width=120, anchor=tk.CENTER)
        results_tree.column("Item", width=200, anchor=tk.W)
        results_tree.column("Description", width=220, anchor=tk.W)
        results_tree.column("Unit", width=80, anchor=tk.CENTER)
        results_tree.column("Running Balance", width=140, anchor=tk.CENTER)

        v_scroll = ttk.Scrollbar(
            results_frame, orient=tk.VERTICAL, command=results_tree.yview
        )
        h_scroll = ttk.Scrollbar(
            results_frame, orient=tk.HORIZONTAL, command=results_tree.xview
        )
        results_tree.configure(
            yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set
        )

        results_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scroll.grid(row=0, column=1, sticky=(tk.N, tk.S))
        h_scroll.grid(row=1, column=0, sticky=(tk.W, tk.E))
        results_frame.grid_rowconfigure(0, weight=1)
        results_frame.grid_columnconfigure(0, weight=1)

        # Local helper to load data into the preview table
        def load_preview():
            month_name = month_var.get().strip()
            year_text = year_var.get().strip()
            month = self.month_name_to_number.get(month_name)

            try:
                year = int(year_text)
            except ValueError:
                messagebox.showerror("Error", "Please select a valid year.")
                return

            if not month:
                messagebox.showerror("Error", "Please select a valid month.")
                return

            selected_category = category_var.get().strip() or "All"
            selected_category_lower = selected_category.lower()

            monthly_data = self.db.get_monthly_running_balances(year, month)

            # Clear existing rows
            for item in results_tree.get_children():
                results_tree.delete(item)

            filtered_rows = []
            for (
                stock_no,
                stock_category,
                item_name,
                description,
                unit,
                running_balance,
            ) in monthly_data:
                if selected_category_lower != "all":
                    row_category = (stock_category or "").strip().lower()
                    if selected_category_lower == "office":
                        category_matches = row_category.startswith("office")
                    elif selected_category_lower == "janitor":
                        category_matches = row_category.startswith("janitor")
                    elif selected_category_lower == "medical":
                        category_matches = row_category.startswith("medical")
                    else:
                        category_matches = row_category == selected_category_lower
                    if not category_matches:
                        continue

                filtered_rows.append(
                    (
                        stock_no,
                        stock_category,
                        item_name,
                        description,
                        unit,
                        running_balance,
                    )
                )

            if not filtered_rows:
                messagebox.showinfo(
                    "Info",
                    "No data found for the selected month/year and category.",
                )
                return

            # Populate preview table
            for (
                stock_no,
                stock_category,
                item_name,
                description,
                unit,
                running_balance,
            ) in filtered_rows:
                results_tree.insert(
                    "",
                    tk.END,
                    values=(
                        stock_no,
                        stock_category,
                        item_name,
                        description,
                        unit,
                        running_balance,
                    ),
                )

            # Update modal title to reflect filters
            month_name_full = datetime(year, month, 1).strftime("%B %Y")
            category_text = (
                "" if selected_category_lower == "all" else f" - {selected_category}"
            )
            modal.title(f"Monthly Running Balance Report - {month_name_full}{category_text}")

        # Buttons on the right side
        def on_generate():
            load_preview()

        def on_print():
            # Reuse existing print logic by syncing tab filters, then calling printer.
            month_name = month_var.get().strip()
            year_text = year_var.get().strip()
            selected_category = category_var.get().strip() or "All"
            if not month_name or not year_text:
                messagebox.showerror("Error", "Please select a valid month and year.")
                return

            # Sync main tab filters so print_monthly_running_balance_report uses them.
            self.monthly_balance_month_var.set(month_name)
            self.monthly_balance_year_var.set(year_text)
            self.monthly_balance_category_var.set(selected_category)

            self.print_monthly_running_balance_report()

        generate_button = ttk.Button(
            filter_frame, text="Generate", command=on_generate
        )
        generate_button.grid(row=0, column=6, padx=10)

        print_button = ttk.Button(
            filter_frame, text="Print", command=on_print
        )
        print_button.grid(row=0, column=7, padx=5)

        close_button = ttk.Button(filter_frame, text="Close", command=modal.destroy)
        close_button.grid(row=0, column=8, padx=5)
        
        # Auto-generate preview for current month/year on open
        load_preview()
        
    def print_monthly_running_balance_report(self):
        """Print Monthly Running Balance (for selected month/year & category) to a simple PDF."""
        if not REPORTLAB_AVAILABLE:
            messagebox.showerror(
                "Error",
                "reportlab library is required for PDF export.\n\n"
                "Please install it using: pip install reportlab",
            )
            return

        # Validate month/year selection
        month_name = self.monthly_balance_month_var.get().strip()
        year_text = self.monthly_balance_year_var.get().strip()
        month = self.month_name_to_number.get(month_name)

        try:
            year = int(year_text)
        except ValueError:
            messagebox.showerror("Error", "Please select a valid year.")
            return

        if not month:
            messagebox.showerror("Error", "Please select a valid month.")
            return

        # Resolve category filter (same logic as table)
        selected_category = (
            self.monthly_balance_category_var.get().strip()
            if hasattr(self, "monthly_balance_category_var")
            else "All"
        )
        selected_category_lower = selected_category.lower()

        # Fetch data from database
        monthly_data = self.db.get_monthly_running_balances(year, month)

        # Apply category filter and prepare rows
        filtered_rows = []
        for stock_no, stock_category, item_name, description, unit, running_balance in monthly_data:
            if selected_category_lower != "all":
                row_category = (stock_category or "").strip().lower()
                if selected_category_lower == "office":
                    category_matches = row_category.startswith("office")
                elif selected_category_lower == "janitor":
                    category_matches = row_category.startswith("janitor")
                elif selected_category_lower == "medical":
                    category_matches = row_category.startswith("medical")
                else:
                    category_matches = row_category == selected_category_lower
                if not category_matches:
                    continue

            filtered_rows.append(
                (stock_no, stock_category, item_name, description, unit, running_balance)
            )

        if not filtered_rows:
            messagebox.showinfo(
                "Info",
                "No data found for the selected month/year and category.",
            )
            return

        # Ask user where to save
        month_name_full = datetime(year, month, 1).strftime("%B")
        last_day = monthrange(year, month)[1]
        # Example format (matching stock-card/RSMI style): "Date: January 1 - 31, 2026"
        date_range_text = f"Date: {month_name_full} 1 - {last_day}, {year}"

        # Category for header: "ALL" when user selected All
        header_category = "ALL" if selected_category_lower == "all" else selected_category.upper()

        default_filename = f"Monthly_Running_Balance_{month_name_full}_{year}_{header_category}.pdf"

        file_path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
            initialfile=default_filename,
            title="Save Monthly Running Balance Report As",
        )

        if not file_path:
            return

        # Build a simple PDF
        pdf = SimpleDocTemplate(
            file_path,
            pagesize=letter,
            rightMargin=0.75 * inch,
            leftMargin=0.75 * inch,
            topMargin=1 * inch,
            bottomMargin=0.75 * inch,
        )

        # Draw logo in the fixed header area (same style as other PDFs)
        def draw_first_page_header(canvas, doc):
            canvas.saveState()
            logo_path = get_asset_path("RSMI-LOGO.png")
            if os.path.exists(logo_path):
                try:
                    page_width = letter[0]
                    logo_width = 5 * inch
                    logo_height = 1 * inch
                    x = (page_width - logo_width) / 2
                    y = letter[1] - 1.1 * inch  # Match existing reports' vertical position
                    canvas.drawImage(
                        logo_path,
                        x,
                        y,
                        width=logo_width,
                        height=logo_height,
                        preserveAspectRatio=True,
                        mask="auto",
                    )
                except Exception:
                    pass
            canvas.restoreState()

        styles = getSampleStyleSheet()

        title_style = ParagraphStyle(
            "MRBTitle",
            parent=styles["Heading1"],
            fontSize=14,
            textColor=colors.black,
            alignment=TA_CENTER,
            fontName="Helvetica-Bold",
            spaceAfter=6,
        )

        subtitle_style = ParagraphStyle(
            "MRBSubtitle",
            parent=styles["Normal"],
            fontSize=11,
            textColor=colors.black,
            alignment=TA_CENTER,
            fontName="Helvetica-Bold",
            spaceAfter=4,
        )

        normal_center_style = ParagraphStyle(
            "MRBNormCenter",
            parent=styles["Normal"],
            fontSize=10,
            textColor=colors.black,
            alignment=TA_CENTER,
            fontName="Helvetica-Bold",
            spaceAfter=4,
        )

        normal_left_style = ParagraphStyle(
            "MRBNormLeft",
            parent=styles["Normal"],
            fontSize=9,
            textColor=colors.black,
            alignment=TA_LEFT,
            fontName="Helvetica",
        )

        # Bold left-aligned style specifically for the date line
        date_left_bold_style = ParagraphStyle(
            "MRBDateLeftBold",
            parent=styles["Normal"],
            fontSize=9,
            textColor=colors.black,
            alignment=TA_LEFT,
            fontName="Helvetica-Bold",
        )

        elements = []

        # Header
        # Small spacer to match visual gap between logo and title (similar to other reports)
        elements.append(Spacer(1, 0.05 * inch))
        elements.append(Paragraph("MONTHLY RUNNING BALANCE", title_style))
        elements.append(Spacer(1, 0.05 * inch))
        elements.append(
            Paragraph("CIVIL AVIATION AUTHORITY OF THE PHILIPPINES", subtitle_style)
        )
        elements.append(Spacer(1, 0.05 * inch))
        elements.append(Paragraph("Agency", normal_center_style))
        elements.append(Spacer(1, 0.15 * inch))

        # Date and stock category on the same horizontal line:
        # - Category: centered in the left/wider cell (e.g., OFFICE / MEDICAL / ALL)
        # - Date: bold, in the smaller cell on the right side
        header_row = [
            [
                Paragraph(header_category, normal_center_style),
                Paragraph(date_range_text, date_left_bold_style),
            ]
        ]
        # First (wider) column lets the category text be centered;
        # second (narrower) column holds the date to the right of it.
        header_table = Table(header_row, colWidths=[4.5 * inch, 2.0 * inch])
        header_table.setStyle(
            TableStyle(
                [
                    ("ALIGN", (0, 0), (0, 0), "CENTER"),  # Category
                    ("ALIGN", (1, 0), (1, 0), "RIGHT"),   # Date pushed to the far right
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ]
            )
        )
        elements.append(header_table)
        elements.append(Spacer(1, 0.15 * inch))

        # Table headers
        table_data = [
            [
                "Stock No.",
                "Stock Category",
                "Item",
                "Description",
                "Unit",
                "Running Balance",
            ]
        ]

        # Data rows
        for stock_no, stock_category, item_name, description, unit, running_balance in filtered_rows:
            table_data.append(
                [
                    stock_no,
                    stock_category,
                    item_name,
                    description,
                    unit,
                    f"{running_balance}",
                ]
            )

        col_widths = [
            0.9 * inch,  # Stock No.
            1.2 * inch,  # Stock Category
            2.0 * inch,  # Item
            2.2 * inch,  # Description
            0.6 * inch,  # Unit
            1.1 * inch,  # Running Balance
        ]

        data_table = Table(table_data, colWidths=col_widths, repeatRows=1)
        table_style = TableStyle(
            [
                # Header
                ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
                ("ALIGN", (0, 0), (-1, 0), "CENTER"),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 8),
                ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
                ("TOPPADDING", (0, 0), (-1, 0), 6),
                # Body
                ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
                ("FONTSIZE", (0, 1), (-1, -1), 8),
                ("ALIGN", (0, 1), (0, -1), "CENTER"),  # Stock No.
                ("ALIGN", (1, 1), (1, -1), "CENTER"),  # Stock Category
                ("ALIGN", (2, 1), (3, -1), "LEFT"),  # Item & Description
                ("ALIGN", (4, 1), (4, -1), "CENTER"),  # Unit
                ("ALIGN", (5, 1), (5, -1), "CENTER"),  # Running Balance
                ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 1), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 1), (-1, -1), 3),
            ]
        )
        data_table.setStyle(table_style)

        elements.append(data_table)

        try:
            pdf.build(elements, onFirstPage=draw_first_page_header)
            messagebox.showinfo(
                "Success", f"Monthly Running Balance report saved to:\n{file_path}"
            )
        except Exception as e:
            messagebox.showerror(
                "Error", f"Error generating Monthly Running Balance report: {str(e)}"
            )

    def refresh_monthly_running_balance_table(self, silent=False):
        """Refresh the monthly running balance table based on selected month/year."""
        if not hasattr(self, "monthly_balance_tree"):
            return

        month_name = self.monthly_balance_month_var.get().strip()
        year_text = self.monthly_balance_year_var.get().strip()
        month = self.month_name_to_number.get(month_name)

        try:
            year = int(year_text)
        except ValueError:
            if not silent:
                messagebox.showerror("Error", "Please select a valid year.")
            return

        if not month:
            if not silent:
                messagebox.showerror("Error", "Please select a valid month.")
            return

        # Update the "Running Balance" column header to reflect the selected month
        try:
            month_abbrev = datetime.strptime(month_name, "%B").strftime("%b")
        except ValueError:
            month_abbrev = "Jan"
        self.monthly_balance_tree.heading(
            "Running Balance",
            text=f"Running Balance ({month_abbrev} to Selected Month)",
        )

        for row in self.monthly_balance_tree.get_children():
            self.monthly_balance_tree.delete(row)

        selected_category = (
            self.monthly_balance_category_var.get().strip()
            if hasattr(self, "monthly_balance_category_var")
            else "All"
        )
        selected_category_lower = selected_category.lower()

        # Optional text search filter
        search_term = ""
        if hasattr(self, "monthly_balance_search_var"):
            search_term = self.monthly_balance_search_var.get().lower().strip()

        monthly_data = self.db.get_monthly_running_balances(year, month)

        total_running_balance = 0
        displayed_items = 0
        for stock_no, stock_category, item_name, description, unit, running_balance in monthly_data:
            # Category filter: show all rows for "All", otherwise match selected category.
            if selected_category_lower != "all":
                row_category = (stock_category or "").strip().lower()
                if selected_category_lower == "office":
                    category_matches = row_category.startswith("office")
                elif selected_category_lower == "janitor":
                    category_matches = row_category.startswith("janitor")
                elif selected_category_lower == "medical":
                    category_matches = row_category.startswith("medical")
                else:
                    category_matches = row_category == selected_category_lower
                if not category_matches:
                    continue

            # Text search filter (matches any of the key text fields)
            if search_term:
                stock_no_text = str(stock_no or "").lower()
                category_text = str(stock_category or "").lower()
                item_text = str(item_name or "").lower()
                desc_text = str(description or "").lower()

                if not (
                    search_term in stock_no_text
                    or search_term in category_text
                    or search_term in item_text
                    or search_term in desc_text
                ):
                    continue

            tags = ("low_stock",) if running_balance <= 0 else ()
            total_running_balance += running_balance
            displayed_items += 1
            self.monthly_balance_tree.insert(
                "",
                tk.END,
                values=(stock_no, stock_category, item_name, description, unit, running_balance),
                tags=tags
            )

        month_label = datetime(year, month, 1).strftime("%B %Y")
        category_suffix = f" | Category: {selected_category}" if selected_category_lower != "all" else ""
        self.monthly_balance_status_label.config(
            text=(
                f"As of end of {month_label} (January to {datetime(year, month, 1).strftime('%B')}): "
                f"{displayed_items} items | Total Running Balance: {total_running_balance}{category_suffix}"
            )
        )
    
    def refresh_deliveries(self):
        """Refresh the delivery report table with current data."""
        # Keep filter options in sync when categories are added/edited.
        if hasattr(self, "delivery_category_combo"):
            selected_category = self.delivery_category_var.get() or "All"
            categories = self.db.get_all_stock_categories()
            if not categories:
                categories = ["Office", "Janitorial", "Medical"]
            self.delivery_category_combo["values"] = ["All"] + categories
            if selected_category in self.delivery_category_combo["values"]:
                self.delivery_category_var.set(selected_category)
            else:
                self.delivery_category_var.set("All")

        # Re-apply active search/category filters.
        self.filter_deliveries()
    
    def filter_deliveries(self):
        """Filter delivery reports based on search term."""
        search_term = self.delivery_search_var.get().lower().strip()
        selected_category = self.delivery_category_var.get().strip() if hasattr(self, "delivery_category_var") else "All"
        selected_category_lower = selected_category.lower()
        
        # Clear existing items
        for item in self.delivery_tree.get_children():
            self.delivery_tree.delete(item)
        
        # Get all delivery reports
        deliveries = self.db.get_all_delivery_reports()
        
        # Filter and add items
        filtered_count = 0
        for delivery in deliveries:
            delivery_id = delivery[0]
            date = delivery[9]
            stock_no = delivery[1] or ""
            stock_category = delivery[2] or ""
            item = delivery[3] or ""
            description = delivery[4] or ""
            name_of_delivery = delivery[6] or ""
            delivery_receipt = delivery[7] or ""
            
            # Category filter: "All" shows everything; otherwise require exact category.
            category_matches = (
                selected_category_lower == "all" or
                stock_category.lower() == selected_category_lower
            )

            # Search filter: blank search shows all rows that match selected category.
            search_matches = (
                not search_term or
                search_term in stock_no.lower() or
                search_term in stock_category.lower() or
                search_term in item.lower() or
                search_term in description.lower() or
                search_term in name_of_delivery.lower() or
                search_term in delivery_receipt.lower()
            )

            if category_matches and search_matches:
                
                unit = delivery[5]
                quantity = delivery[8]
                
                # Store delivery_id as a tag so we can retrieve it later
                self.delivery_tree.insert("", tk.END, tags=(str(delivery_id),), values=(
                    date, stock_no, stock_category, item, description, unit,
                    name_of_delivery, delivery_receipt, quantity
                ))
                filtered_count += 1
        
        # Update status bar
        status_prefix = "Filtered Deliveries" if search_term or selected_category_lower != "all" else "Total Deliveries"
        if status_prefix == "Filtered Deliveries":
            self.delivery_status_label.config(text=f"{status_prefix}: {filtered_count} of {len(deliveries)}")
        else:
            self.delivery_status_label.config(text=f"{status_prefix}: {len(deliveries)}")
    
    def refresh_inventory(self):
        """Refresh the inventory table with current data."""
        # Clear existing items
        for item in self.inventory_tree.get_children():
            self.inventory_tree.delete(item)
        
        # Get all inventory items
        inventory_items = self.db.get_all_inventory()
        
        # Add items to treeview
        for item in inventory_items:
            # item structure: (id, office, stock_category, stock_no, item, description, unit, receipt_quantity, running_balance)
            stock_no = str(item[3]).strip() if item[3] else ""
            
            # Skip items with no stock number
            if not stock_no:
                continue
            
            stock_category = item[2] or ""
            item_name = item[4] or ""
            description = item[5] or ""
            unit = item[6] or ""
            receipt_quantity = item[7] if item[7] is not None else 0
            running_balance = item[8] if item[8] is not None else 0
            
            # Color code based on running balance
            tags = []
            if running_balance <= 0:
                tags.append("low_stock")
            elif running_balance < receipt_quantity * 0.2:  # Less than 20% of receipt quantity
                tags.append("warning")
            
            self.inventory_tree.insert("", tk.END, values=(
                stock_no, stock_category, item_name, description, unit,
                receipt_quantity
            ), tags=tags)
        
        # Configure tag colors - more joyful pastel colors
        self.inventory_tree.tag_configure("low_stock", background="#ffd6e8")  # Soft pink
        self.inventory_tree.tag_configure("warning", background="#fff9c4")  # Soft yellow
        
        # Update status
        self.status_label.config(text=f"Total items: {len(inventory_items)}")

        # Keep monthly running balance tab in sync when inventory changes.
        if hasattr(self, "monthly_balance_tree"):
            self.refresh_monthly_running_balance_table(silent=True)
    
    def filter_inventory(self, *args):
        """Filter inventory table based on search term (and category if set)."""
        search_term = self.search_var.get().lower().strip()
        selected_category = (
            self.inventory_category_var.get().strip()
            if hasattr(self, "inventory_category_var")
            else "All"
        )
        selected_category_lower = selected_category.lower()
        
        # Clear existing items
        for item in self.inventory_tree.get_children():
            self.inventory_tree.delete(item)
        
        # Get all inventory items
        inventory_items = self.db.get_all_inventory()
        
        # Filter and add items
        filtered_count = 0
        for item in inventory_items:
            stock_no = str(item[3]).strip() if item[3] else ""
            
            # Skip items with no stock number
            if not stock_no:
                continue
            
            stock_category = item[2] or ""
            item_name = item[4] or ""
            description = item[5] or ""

            # Optional category filter (if not "All")
            if selected_category_lower != "all":
                row_category = stock_category.strip().lower()
                if row_category != selected_category_lower:
                    continue
            
            # Check if search term matches any field
            if (search_term in stock_no.lower() or 
                search_term in stock_category.lower() or 
                search_term in item_name.lower() or 
                search_term in description.lower()):
                
                unit = item[6] or ""
                receipt_quantity = item[7] if item[7] is not None else 0
                running_balance = item[8] if item[8] is not None else 0
                
                tags = []
                if running_balance <= 0:
                    tags.append("low_stock")
                elif running_balance < receipt_quantity * 0.2:
                    tags.append("warning")
                
                self.inventory_tree.insert("", tk.END, values=(
                    stock_no, stock_category, item_name, description, unit,
                    receipt_quantity
                ), tags=tags)
                filtered_count += 1
        
        # Update status bar (keep original behavior for compatibility)
        self.status_label.config(text=f"Total items: {len(inventory_items)}")
    
    def refresh_requisitions(self):
        """Refresh the requisition orders table with current data."""
        # Clear existing items
        for item in self.requisition_tree.get_children():
            self.requisition_tree.delete(item)
        
        # Get all requisitions
        requisitions = self.db.get_all_requisitions()
        
        # Add requisitions to treeview and accumulate total issued quantity
        total_issued_qty = 0
        for req in requisitions:
            # req structure: (id, stock_no, unit, item, description, quantity, office, ris_no, date)
            req_id = req[0]
            stock_no = req[1]
            unit = req[2]
            item_name = req[3]
            description = req[4] or ""
            quantity = req[5] or 0
            office = req[6] or ""
            ris_no = req[7] or ""
            date = req[8]

            total_issued_qty += quantity
            
            self.requisition_tree.insert("", tk.END, values=(
                req_id, date, stock_no, item_name, description, quantity, unit, office, ris_no
            ))
        
        # Update status
        self.requisition_status_label.config(
            text=f"Total requisitions: {len(requisitions)} | Total issued quantity: {total_issued_qty}"
        )
    
    def filter_requisitions(self, *args):
        """Filter requisition table based on search term."""
        search_term = self.requisition_search_var.get().lower().strip()
        selected_month_name = (
            self.requisition_month_var.get().strip()
            if hasattr(self, "requisition_month_var")
            else "All"
        )
        # Convert month name (e.g., "January") to month number 1-12, or None for "All"
        month_filter = None
        if selected_month_name and selected_month_name.lower() != "all":
            try:
                month_filter = datetime.strptime(selected_month_name, "%B").month
            except ValueError:
                month_filter = None
        
        # Clear existing items
        for item in self.requisition_tree.get_children():
            self.requisition_tree.delete(item)
        
        # Get all requisitions
        requisitions = self.db.get_all_requisitions()
        
        # Filter and add items
        filtered_count = 0
        total_issued_qty = 0
        for req in requisitions:
            req_id = str(req[0])
            stock_no = req[1] or ""
            item_name = req[3] or ""
            description = req[4] or ""
            office = req[6] or ""
            ris_no = req[7] or ""
            date = req[8] or ""

            # Check if search term matches any field
            if not (
                search_term in req_id.lower()
                or search_term in stock_no.lower()
                or search_term in item_name.lower()
                or search_term in description.lower()
                or search_term in office.lower()
                or search_term in ris_no.lower()
                or search_term in date.lower()
            ):
                continue

            # If a specific month is selected, only include rows from that month
            if month_filter is not None and date:
                try:
                    req_month = datetime.strptime(date, "%Y-%m-%d").month
                except ValueError:
                    # If date format is unexpected, skip month filtering for this row
                    req_month = None
                if req_month is not None and req_month != month_filter:
                    continue

            unit = req[2]
            quantity = req[5] or 0
            total_issued_qty += quantity

            self.requisition_tree.insert(
                "", tk.END, values=(req[0], date, stock_no, item_name, description, quantity, unit, office, ris_no)
            )
            filtered_count += 1
        
        # Update status
        if search_term or month_filter is not None:
            self.requisition_status_label.config(
                text=(
                    f"Showing {filtered_count} of {len(requisitions)} requisitions | "
                    f"Total issued quantity (filtered): {total_issued_qty}"
                )
            )
        else:
            self.requisition_status_label.config(
                text=f"Total requisitions: {len(requisitions)} | Total issued quantity: {total_issued_qty}"
            )
    
    def clear_requisition_search(self):
        """Clear the requisition search field and refresh requisitions."""
        self.requisition_search_var.set("")
        if hasattr(self, "requisition_month_var"):
            self.requisition_month_var.set("All")
        self.refresh_requisitions()
    
    def clear_search(self):
        """Clear the search field and refresh inventory."""
        self.search_var.set("")
        self.refresh_inventory()
    
    def on_inventory_tree_double_click(self, event):
        """Handle double-click on inventory tree item to edit inventory."""
        self.edit_selected_inventory()

    # ------------------------------------------------------------------
    # Excel export helpers
    # ------------------------------------------------------------------

    def _export_treeview_to_excel(self, tree, default_filename: str, title: str, skip_first_column: bool = False):
        """Generic helper to export a ttk.Treeview's visible rows to an Excel file."""
        if not OPENPYXL_AVAILABLE:
            messagebox.showerror(
                "Error",
                "openpyxl library is required for Excel export.\n\n"
                "Please install it using: pip install openpyxl",
            )
            return

        # Ask user for save location
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=default_filename,
            title=f"Save {title} As",
        )
        if not file_path:
            return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = title[:31]  # Excel sheet name limit

            columns = list(tree["columns"])

            # Optionally skip the first column (e.g., ID column in requisitions)
            start_index = 1 if skip_first_column and columns else 0
            export_columns = columns[start_index:]

            # Write header row
            header_font = Font(bold=True)
            for col_idx, col_id in enumerate(export_columns, start=1):
                header_text = tree.heading(col_id).get("text", col_id)
                cell = ws.cell(row=1, column=col_idx, value=header_text)
                cell.font = header_font

            # Write data rows (current visible rows)
            row_idx = 2
            for item_id in tree.get_children():
                values = tree.item(item_id, "values")
                for col_idx, src_index in enumerate(range(start_index, start_index + len(export_columns)), start=1):
                    if src_index < len(values):
                        ws.cell(row=row_idx, column=col_idx, value=values[src_index])
                row_idx += 1

            wb.save(file_path)
            messagebox.showinfo("Success", f"{title} exported successfully to:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Error exporting {title} to Excel: {str(e)}")

    def export_requisitions_to_excel(self):
        """Export current Requisition Orders view to Excel, excluding the ID column."""
        if not hasattr(self, "requisition_tree"):
            return
        self._export_treeview_to_excel(
            self.requisition_tree,
            default_filename="Requisition_Orders.xlsx",
            title="Requisitions",
            skip_first_column=True,
        )

    def export_deliveries_to_excel(self):
        """Export current Delivery Report view to Excel."""
        if not hasattr(self, "delivery_tree"):
            return
        self._export_treeview_to_excel(
            self.delivery_tree,
            default_filename="Delivery_Report.xlsx",
            title="Deliveries",
            skip_first_column=False,
        )

    def export_inventory_to_excel(self):
        """Export current Daily Supply Issuance view to Excel, including Running Balance."""
        if not hasattr(self, "inventory_tree"):
            return

        if not OPENPYXL_AVAILABLE:
            messagebox.showerror(
                "Error",
                "openpyxl library is required for Excel export.\n\n"
                "Please install it using: pip install openpyxl",
            )
            return

        # Ask user for save location
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile="Daily_Supply_Issuance.xlsx",
            title="Save Daily Supply Issuance As",
        )
        if not file_path:
            return

        try:
            # Build a mapping from stock number to running balance from the database
            inventory_items = self.db.get_all_inventory()
            running_balance_map = {}
            for item in inventory_items:
                # item structure: (id, office, stock_category, stock_no, item, description, unit,
                #                  receipt_quantity, running_balance)
                stock_no = str(item[3]).strip() if item[3] else ""
                if not stock_no:
                    continue
                running_balance = item[8] if item[8] is not None else 0
                running_balance_map[stock_no] = running_balance

            wb = Workbook()
            ws = wb.active
            ws.title = "DailySupplyIssuance"[:31]

            # Use the current visible columns from the tree plus an extra "Running Balance" column
            columns = list(self.inventory_tree["columns"])

            # Header row
            header_font = Font(bold=True)
            col_idx = 1
            for col_id in columns:
                header_text = self.inventory_tree.heading(col_id).get("text", col_id)
                cell = ws.cell(row=1, column=col_idx, value=header_text)
                cell.font = header_font
                col_idx += 1

            # Extra header for running balance
            rb_header_cell = ws.cell(row=1, column=col_idx, value="Running Balance")
            rb_header_cell.font = header_font

            # Data rows – use only visible rows so search and category filters are respected
            row_idx = 2
            for item_id in self.inventory_tree.get_children():
                values = self.inventory_tree.item(item_id, "values")

                # Write existing columns
                for c_idx, value in enumerate(values, start=1):
                    ws.cell(row=row_idx, column=c_idx, value=value)

                # Lookup running balance by stock number (first column value)
                stock_no = str(values[0]).strip() if len(values) > 0 else ""
                rb_value = running_balance_map.get(stock_no, "")
                ws.cell(row=row_idx, column=len(values) + 1, value=rb_value)

                row_idx += 1

            wb.save(file_path)
            messagebox.showinfo(
                "Success",
                f"Daily Supply Issuance exported successfully to:\n{file_path}",
            )
        except Exception as e:
            messagebox.showerror(
                "Error",
                f"Error exporting Daily Supply Issuance to Excel: {str(e)}",
            )

    def export_monthly_running_balance_to_excel(self):
        """Export current Monthly Running Balance view to Excel."""
        if not hasattr(self, "monthly_balance_tree"):
            return

        # Ensure the running balance column header reflects the currently selected month
        try:
            month_name = self.monthly_balance_month_var.get().strip()
            month_abbrev = datetime.strptime(month_name, "%B").strftime("%b")
        except Exception:
            month_abbrev = "Jan"
        self.monthly_balance_tree.heading(
            "Running Balance",
            text=f"Running Balance ({month_abbrev} to Selected Month)",
        )

        self._export_treeview_to_excel(
            self.monthly_balance_tree,
            default_filename="Monthly_Running_Balance.xlsx",
            title="MonthlyRunningBalance",
            skip_first_column=False,
        )
    
    def show_running_balance_modal(self):
        """Show modal dialog for filtering by month and stock category."""
        # Create modal window
        modal = tk.Toplevel(self.root)
        modal.title("REPORT OF SUPPLIES AND MATERIALS ISSUED")
        modal.geometry("1000x600")
        modal.transient(self.root)
        modal.grab_set()
        
        # Center the modal
        modal.update_idletasks()
        x = (modal.winfo_screenwidth() // 2) - (modal.winfo_width() // 2)
        y = (modal.winfo_screenheight() // 2) - (modal.winfo_height() // 2)
        modal.geometry(f"+{x}+{y}")
        
        # Title
        title_label = ttk.Label(modal, text="REPORT OF SUPPLIES AND MATERIALS ISSUED", 
                               font=("Arial", 14, "bold"))
        title_label.pack(pady=10)
        
        # Filter frame
        filter_frame = ttk.Frame(modal, padding="10")
        filter_frame.pack(fill=tk.X, pady=5)
        
        # Month selection
        ttk.Label(filter_frame, text="Month:", font=("Arial", 10)).grid(row=0, column=0, padx=5, sticky=tk.W)
        month_var = tk.StringVar()
        month_combo = ttk.Combobox(filter_frame, textvariable=month_var, width=20, state="readonly")
        
        # Get available months from requisitions only
        available_months = self.db.get_available_months_from_requisitions()
        month_options = []
        for year, month in available_months:
            month_name = datetime(year, month, 1).strftime("%B %Y")
            month_options.append(f"{month_name} ({year}-{month:02d})")
        
        if not month_options:
            # If no requisitions exist, show message
            messagebox.showinfo("No Data", 
                              "No requisition orders found in the database.\n\n"
                              "Please submit some requisitions first to generate monthly reports.")
            modal.destroy()
            return
        
        month_combo['values'] = month_options
        month_combo.current(0)  # Select first available month
        month_combo.grid(row=0, column=1, padx=5, sticky=tk.W)
        
        # Stock Category selection
        ttk.Label(filter_frame, text="Stock Category:", font=("Arial", 10)).grid(row=0, column=2, padx=5, sticky=tk.W)
        category_var = tk.StringVar()
        categories = self.db.get_all_stock_categories()
        if not categories:
            categories = ["Office", "Janitorial", "Medical"]
        category_combo = ttk.Combobox(filter_frame, textvariable=category_var, 
                                      values=["All"] + categories, width=20, state="readonly")
        category_combo.current(0)
        category_combo.grid(row=0, column=3, padx=5, sticky=tk.W)
        
        # Generate button
        def generate_report():
            self.generate_monthly_report(modal, month_var, category_var)
        
        generate_button = ttk.Button(filter_frame, text="Generate Report", command=generate_report)
        generate_button.grid(row=0, column=4, padx=10)
        
        # Print Report button
        def print_report():
            self.print_monthly_report(modal, month_var, category_var)
        
        print_button = ttk.Button(filter_frame, text="Print Report", command=print_report)
        print_button.grid(row=0, column=5, padx=10)
        
        # Close button
        close_button = ttk.Button(filter_frame, text="Close", command=modal.destroy)
        close_button.grid(row=0, column=6, padx=5)
        
        # Results frame
        results_frame = ttk.Frame(modal)
        results_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Create treeview for results
        columns = ("Stock No.", "Stock Category", "Item", "Description", "Unit", "Issuance")
        results_tree = ttk.Treeview(results_frame, columns=columns, show="headings", height=20)
        
        # Configure column headings
        results_tree.heading("Stock No.", text="Stock No.")
        results_tree.heading("Stock Category", text="Stock Category")
        results_tree.heading("Item", text="Item")
        results_tree.heading("Description", text="Description")
        results_tree.heading("Unit", text="Unit")
        results_tree.heading("Issuance", text="Issuance")
        
        # Configure column widths
        results_tree.column("Stock No.", width=100, anchor=tk.CENTER)
        results_tree.column("Stock Category", width=120, anchor=tk.CENTER)
        results_tree.column("Item", width=180, anchor=tk.W)
        results_tree.column("Description", width=200, anchor=tk.W)
        results_tree.column("Unit", width=80, anchor=tk.CENTER)
        results_tree.column("Issuance", width=100, anchor=tk.CENTER)
        
        # Scrollbars
        v_scroll = ttk.Scrollbar(results_frame, orient=tk.VERTICAL, command=results_tree.yview)
        h_scroll = ttk.Scrollbar(results_frame, orient=tk.HORIZONTAL, command=results_tree.xview)
        results_tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
        
        # Grid layout
        results_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scroll.grid(row=0, column=1, sticky=(tk.N, tk.S))
        h_scroll.grid(row=1, column=0, sticky=(tk.W, tk.E))
        
        results_frame.grid_rowconfigure(0, weight=1)
        results_frame.grid_columnconfigure(0, weight=1)
        
        # Store treeview reference
        modal.results_tree = results_tree
    
    def generate_monthly_report(self, modal, month_var, category_var):
        """Generate and display monthly report based on selected month and category."""
        # Get selected month
        month_selection = month_var.get()
        if not month_selection:
            messagebox.showwarning("Warning", "Please select a month.")
            return
        
        # Parse month and year from selection (format: "Month Year (YYYY-MM)")
        try:
            # Extract year and month from string like "January 2025 (2025-01)"
            import re
            match = re.search(r'\((\d{4})-(\d{2})\)', month_selection)
            if match:
                year = int(match.group(1))
                month = int(match.group(2))
            else:
                messagebox.showerror("Error", "Invalid month format.")
                return
        except Exception as e:
            messagebox.showerror("Error", f"Error parsing month: {str(e)}")
            return
        
        # Get selected category
        category_selection = category_var.get()
        stock_category = None if category_selection == "All" else category_selection
        
        # Clear existing results
        for item in modal.results_tree.get_children():
            modal.results_tree.delete(item)
        
        # Get monthly data - fetch individual requisition orders
        try:
            requisitions = self.db.get_requisitions_by_month_and_category(month, year, stock_category)
            
            if not requisitions:
                messagebox.showinfo("Info", f"No requisitions found for {datetime(year, month, 1).strftime('%B %Y')} with the selected criteria.")
                return
            
            # Add each requisition to treeview
            for requisition in requisitions:
                stock_no, unit, item_name, description, quantity, office, ris_no, date, cat = requisition
                
                # Insert each individual requisition order as a separate row
                modal.results_tree.insert("", tk.END, values=(
                    stock_no, cat, item_name, description, unit, quantity
                ))
            
            # Update modal title to show selected month
            month_name = datetime(year, month, 1).strftime("%B %Y")
            category_text = f" - {stock_category}" if stock_category else ""
            modal.title(f"Monthly Running Balance Report - {month_name}{category_text}")
        
        except Exception as e:
            messagebox.showerror("Error", f"Error generating report: {str(e)}")
    
    def print_monthly_report(self, modal, month_var, category_var):
        """Print monthly report to PDF file in RSMI OS format."""
        if not REPORTLAB_AVAILABLE:
            messagebox.showerror("Error", 
                               "reportlab library is required for PDF export.\n\n"
                               "Please install it using: pip install reportlab")
            return
        
        # Get selected month
        month_selection = month_var.get()
        if not month_selection:
            messagebox.showwarning("Warning", "Please select a month and generate report first.")
            return
        
        # Parse month and year from selection
        try:
            import re
            match = re.search(r'\((\d{4})-(\d{2})\)', month_selection)
            if match:
                year = int(match.group(1))
                month = int(match.group(2))
            else:
                messagebox.showerror("Error", "Invalid month format.")
                return
        except Exception as e:
            messagebox.showerror("Error", f"Error parsing month: {str(e)}")
            return
        
        # Get selected category
        category_selection = category_var.get()
        stock_category = None if category_selection == "All" else category_selection
        
        # Get all requisitions for the category
        try:
            requisitions = self.db.get_requisitions_by_month_and_category(month, year, stock_category)
            
            if not requisitions:
                messagebox.showinfo("Info", f"No requisitions found for {datetime(year, month, 1).strftime('%B %Y')} with the selected criteria.")
                return

            # Aggregate duplicate items by stock number so monthly print shows one row per item.
            aggregated_rows = {}
            for requisition in requisitions:
                stock_no, unit, item_name, description, quantity, _office, _ris_no, _date, _cat = requisition
                stock_key = str(stock_no or "").strip()
                if stock_key not in aggregated_rows:
                    aggregated_rows[stock_key] = {
                        "stock_no": stock_no or "",
                        "unit": unit or "",
                        "item_name": item_name or "",
                        "description": description or "",
                        "quantity": 0,
                    }

                aggregated_rows[stock_key]["quantity"] += int(quantity or 0)

            summarized_requisitions = list(aggregated_rows.values())
            
            # Ask user for save location
            month_name = datetime(year, month, 1).strftime("%B_%Y")
            category_text = f"_{stock_category}" if stock_category else ""
            default_filename = f"RSMI_OS_Report_{month_name}{category_text}.pdf"
            
            file_path = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
                initialfile=default_filename,
                title="Save Report As"
            )
            
            if not file_path:
                return  # User cancelled
            
            # Calculate date range for the month
            last_day = monthrange(year, month)[1]
            month_name_full = datetime(year, month, 1).strftime("%B")
            date_range = f"Date:   {month_name_full} 1 - {last_day}, {year}"
            
            # Generate report number
            report_date = datetime(year, month, last_day)
            report_no = f"NO:   {report_date.strftime('%m-%d-%Y')}"
            
            # Category display
            category_display = stock_category.upper() if stock_category else "OFFICE SUPPLIES"
            
            # Create PDF document with normal margins
            pdf = SimpleDocTemplate(
                file_path,
                pagesize=letter,
                rightMargin=0.75*inch,
                leftMargin=0.75*inch,
                topMargin=1*inch,
                bottomMargin=0.75*inch
            )
            
            # Function to draw logo header on first page only
            def draw_first_page_header(canvas, doc):
                canvas.saveState()
                logo_path = get_asset_path("RSMI-LOGO.png")
                if os.path.exists(logo_path):
                    try:
                        # Draw logo centered in the header area with transparent background
                        page_width = letter[0]
                        logo_width = 5*inch
                        logo_height = 1*inch
                        x = (page_width - logo_width) / 2
                        y = letter[1] - 1.3*inch  # Position adjusted downward
                        canvas.drawImage(logo_path, x, y, width=logo_width, height=logo_height, preserveAspectRatio=True, mask='auto')
                    except:
                        pass
                canvas.restoreState()
            
            # Container for PDF elements
            elements = []
            
            # Define styles
            styles = getSampleStyleSheet()
            title_style = ParagraphStyle(
                'CustomTitle',
                parent=styles['Heading1'],
                fontSize=14,
                textColor=colors.black,
                alignment=TA_CENTER,
                fontName='Helvetica-Bold',
                spaceAfter=6
            )
            subtitle_style = ParagraphStyle(
                'CustomSubtitle',
                parent=styles['Normal'],
                fontSize=11,
                textColor=colors.black,
                alignment=TA_CENTER,
                fontName='Helvetica-Bold',
                spaceAfter=6
            )
            normal_style = ParagraphStyle(
                'CustomNormal',
                parent=styles['Normal'],
                fontSize=9,
                textColor=colors.black,
                alignment=TA_LEFT,
                fontName='Helvetica'
            )
            small_style = ParagraphStyle(
                'CustomSmall',
                parent=styles['Normal'],
                fontSize=8,
                textColor=colors.black,
                alignment=TA_LEFT,
                fontName='Helvetica'
            )
            
            # Title
            elements.append(Spacer(1, 0.15*inch))
            elements.append(Paragraph("REPORT OF SUPPLIES AND MATERIALS ISSUED", title_style))
            elements.append(Spacer(1, 0.05*inch))
            elements.append(Paragraph("CIVIL AVIATION AUTHORITY OF THE PHILIPPINES", subtitle_style))
            elements.append(Spacer(1, 0.05*inch))
            
            # Agency - centered
            agency_style = ParagraphStyle(
                'AgencyStyle',
                parent=styles['Normal'],
                fontSize=9,
                textColor=colors.black,
                alignment=TA_CENTER,
                fontName='Helvetica'
            )
            elements.append(Paragraph("Agency", agency_style))
            elements.append(Spacer(1, 0.15*inch))
            
            # Date, Category, and Report Number in one row
            date_left_style = ParagraphStyle(
                'DateLeftStyle',
                parent=styles['Normal'],
                fontSize=11,
                textColor=colors.black,
                alignment=TA_LEFT,
                fontName='Helvetica-Bold'
            )
            date_center_style = ParagraphStyle(
                'DateCenterStyle',
                parent=styles['Normal'],
                fontSize=11,
                textColor=colors.black,
                alignment=TA_CENTER,
                fontName='Helvetica-Bold'
            )
            date_right_style = ParagraphStyle(
                'DateRightStyle',
                parent=styles['Normal'],
                fontSize=11,
                textColor=colors.black,
                alignment=TA_RIGHT,
                fontName='Helvetica-Bold'
            )
            info_row = [[
                Paragraph(date_range, date_left_style),
                Paragraph(category_display, date_center_style),
                Paragraph(report_no, date_right_style)
            ]]
            info_table = Table(info_row, colWidths=[2.5*inch, 2.5*inch, 2.5*inch])
            info_table.setStyle(TableStyle([
                ('ALIGN', (0, 0), (0, 0), 'LEFT'),      # Left align date
                ('ALIGN', (1, 0), (1, 0), 'CENTER'),    # Center align category
                ('ALIGN', (2, 0), (2, 0), 'RIGHT'),     # Right align NO:
            ]))
            elements.append(info_table)
            elements.append(Spacer(1, 0.1*inch)) 
            
            # Instructions in one row
            inst_row = [[
                Paragraph("To be filled up in the Supply and Property Unit:", small_style),
                Paragraph("Accounting Unit:", small_style)
            ]]
            inst_table = Table(inst_row, colWidths=[4.75*inch, 2.75*inch])
            inst_table.setStyle(TableStyle([
                ('ALIGN', (0, 0), (0, 0), 'LEFT'),
                ('ALIGN', (1, 0), (1, 0), 'LEFT'),
                ('VALIGN', (0, 0), (-1, -1), 'TOP'),
            ]))
            elements.append(inst_table)
            elements.append(Spacer(1, 0.15*inch))
            
            # Table data
            table_data = []
            
            # Table headers
            headers = [
                'RIS No.',
                'Responsibility\nCenter Code',
                'Stock No.',
                'Item',
                'Unit',
                'Qty Issued',
            ]
            table_data.append(headers)
            
            # Data rows - one line per stock no with summed monthly issued quantity.
            for summary_row in summarized_requisitions:
                stock_no = summary_row["stock_no"]
                unit = summary_row["unit"]
                item_name = summary_row["item_name"]
                description = summary_row.get("description", "")
                quantity = summary_row["quantity"]

                # Combine item name and description
                if description and description.strip():
                    combined_item = f"{item_name} - {description}"
                else:
                    combined_item = item_name

                row_data = [
                    "",  # Keep RIS No. blank in monthly print
                    "",  # Responsibility Center Code
                    stock_no,
                    combined_item,
                    unit,
                    str(quantity),
                ]
                table_data.append(row_data)
            
            # Create table
            col_widths = [0.7*inch, 1.2*inch, 0.7*inch, 3.5*inch, 0.5*inch, 0.7*inch]
            data_table = Table(table_data, colWidths=col_widths)
            
            # Table style
            table_style = TableStyle([
                # Header row
                ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
                ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 8),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
                ('TOPPADDING', (0, 0), (-1, 0), 8),
                
                # Data rows
                ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
                ('FONTSIZE', (0, 1), (-1, -1), 8),
                ('ALIGN', (0, 1), (0, -1), 'CENTER'),  # RIS No
                ('ALIGN', (1, 1), (1, -1), 'CENTER'),  # Responsibility Center Code
                ('ALIGN', (2, 1), (2, -1), 'CENTER'),  # Stock No
                ('ALIGN', (3, 1), (3, -1), 'LEFT'),    # Item
                ('ALIGN', (4, 1), (4, -1), 'CENTER'),  # Unit
                ('ALIGN', (5, 1), (5, -1), 'CENTER'),  # Qty Issued
                
                # Borders
                ('GRID', (0, 0), (-1, -1), 1, colors.black),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ('LEFTPADDING', (0, 0), (-1, -1), 4),
                ('RIGHTPADDING', (0, 0), (-1, -1), 4),
                ('TOPPADDING', (0, 1), (-1, -1), 4),
                ('BOTTOMPADDING', (0, 1), (-1, -1), 4),
            ])
            
            data_table.setStyle(table_style)
            elements.append(data_table)
            elements.append(Spacer(1, 0.1*inch))
            
            # Footer - Certification and Posted by/Date in one row
            
            cert_left_style = ParagraphStyle(
                'CertLeftStyle',
                parent=styles['Normal'],
                fontSize=9,
                textColor=colors.black,
                alignment=TA_LEFT,
                fontName='Helvetica'
            )
            
            cert_right_style = ParagraphStyle(
                'CertRightStyle',
                parent=styles['Normal'],
                fontSize=9,
                textColor=colors.black,
                alignment=TA_LEFT,
                fontName='Helvetica'
            )
            
            # Certification row with "Posted by/Date:" on right
            cert_row = [[
                Paragraph("I hereby certify to the correctness of the above information", cert_left_style),
                Paragraph("Posted by/Date:", cert_right_style)
            ]]
            cert_table = Table(cert_row, colWidths=[4.75*inch, 2.75*inch])
            cert_table.setStyle(TableStyle([
                ('ALIGN', (0, 0), (0, 0), 'LEFT'),
                ('ALIGN', (1, 0), (1, 0), 'LEFT'),
                ('VALIGN', (0, 0), (-1, -1), 'TOP'),
            ]))
            elements.append(cert_table)
            elements.append(Spacer(1, 0.15*inch))
            
            # Signature section - 2 columns
            sig_style_left = ParagraphStyle(
                'SigStyleLeft',
                parent=styles['Normal'],
                fontSize=9,
                textColor=colors.black,
                alignment=TA_LEFT,
                fontName='Helvetica'
            )
            
            sig_style_right = ParagraphStyle(
                'SigStyleRight',
                parent=styles['Normal'],
                fontSize=9,
                textColor=colors.black,
                alignment=TA_LEFT,
                fontName='Helvetica'
            )
            
            sig_data = [
                [Paragraph('_________________________', sig_style_left), 
                 Paragraph('_________________________', sig_style_right)],
                [Paragraph('<b>JOEMON S. SUAREZ</b>', sig_style_left), 
                 Paragraph('<b>Accounting Clerk</b>', sig_style_right)],
                [Paragraph('FF1, Acting Supply Officer', sig_style_left), 
                 '']
            ]
            
            sig_table = Table(sig_data, colWidths=[4.75*inch, 2.75*inch])
            sig_table.setStyle(TableStyle([
                ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                ('TOPPADDING', (0, 0), (-1, -1), 1),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 1),
            ]))
            
            elements.append(sig_table)
            
            # Build PDF with logo header on first page only
            pdf.build(elements, onFirstPage=draw_first_page_header) 
            messagebox.showinfo("Success", f"Report saved successfully to:\n{file_path}")
            
        except Exception as e:
            messagebox.showerror("Error", f"Error generating Excel report: {str(e)}")

    def show_stock_card_modal(self):
        """Show modal for stock-card report generation by stock number."""
        modal = tk.Toplevel(self.root)
        modal.title("Stock Card Report")
        modal.geometry("1100x650")
        modal.transient(self.root)
        modal.grab_set()

        modal.update_idletasks()
        x = (modal.winfo_screenwidth() // 2) - (modal.winfo_width() // 2)
        y = (modal.winfo_screenheight() // 2) - (modal.winfo_height() // 2)
        modal.geometry(f"+{x}+{y}")

        title_label = ttk.Label(
            modal,
            text="Stock Card Report (By Stock No.)",
            font=("Arial", 14, "bold")
        )
        title_label.pack(pady=10)

        filter_frame = ttk.Frame(modal, padding="10")
        filter_frame.pack(fill=tk.X, pady=5)

        ttk.Label(filter_frame, text="Stock No.:", font=("Arial", 10)).grid(row=0, column=0, padx=5, sticky=tk.W)
        stock_no_var = tk.StringVar()
        stock_numbers = self.db.get_stock_numbers_with_requisitions()
        if not stock_numbers:
            messagebox.showinfo(
                "No Data",
                "No requisition records found yet.\n\nPlease create requisition orders first."
            )
            modal.destroy()
            return

        stock_no_combo = ttk.Combobox(
            filter_frame,
            textvariable=stock_no_var,
            values=stock_numbers,
            width=18,
            state="readonly"
        )
        stock_no_combo.grid(row=0, column=1, padx=5, sticky=tk.W)
        stock_no_combo.current(0)

        # Month selector
        ttk.Label(filter_frame, text="Month:", font=("Arial", 10)).grid(row=0, column=2, padx=5, sticky=tk.W)
        month_var = tk.StringVar()
        month_combo = ttk.Combobox(
            filter_frame,
            textvariable=month_var,
            width=20,
            state="readonly"
        )
        month_combo.grid(row=0, column=3, padx=5, sticky=tk.W)
        
        # Function to update month dropdown when stock number changes
        def update_month_options(*args):
            selected_stock_no = stock_no_var.get().strip()
            if selected_stock_no:
                available_months = self.db.get_available_months_for_stock_no(selected_stock_no)
                if available_months:
                    month_options = ["All Months"] + [
                        f"{datetime(year, month, 1).strftime('%B %Y')}" 
                        for year, month in available_months
                    ]
                    month_combo['values'] = month_options
                    if month_options:
                        month_combo.current(0)
                else:
                    month_combo['values'] = ["All Months"]
                    month_var.set("All Months")
        
        stock_no_var.trace("w", update_month_options)
        # Initialize month options for default stock number
        update_month_options()

        generate_button = ttk.Button(
            filter_frame,
            text="Generate Report",
            command=lambda: self.generate_stock_card_report(modal, stock_no_var, month_var)
        )
        generate_button.grid(row=0, column=4, padx=10)

        print_button = ttk.Button(
            filter_frame,
            text="Print Stock Card",
            command=lambda: self.print_stock_card_report(modal, stock_no_var, month_var)
        )
        print_button.grid(row=0, column=5, padx=10)

        close_button = ttk.Button(filter_frame, text="Close", command=modal.destroy)
        close_button.grid(row=0, column=6, padx=5)

        details_frame = ttk.Frame(modal, padding="10")
        details_frame.pack(fill=tk.X)
        modal.item_name_label = ttk.Label(details_frame, text="Item: -", font=("Arial", 10, "bold"))
        modal.item_name_label.pack(anchor=tk.W, pady=2)
        modal.description_label = ttk.Label(details_frame, text="Description: -", font=("Arial", 10))
        modal.description_label.pack(anchor=tk.W, pady=2)
        modal.stock_no_label = ttk.Label(details_frame, text="Stock No.: -", font=("Arial", 10))
        modal.stock_no_label.pack(anchor=tk.W, pady=2)

        results_frame = ttk.Frame(modal)
        results_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        columns = (
            "Date",
            "Delivery Reference",
            "Delivery Qty",
            "Requisition Qty",
            "Requisition Office",
            "Running Balance",
        )
        results_tree = ttk.Treeview(results_frame, columns=columns, show="headings", height=20)

        results_tree.heading("Date", text="Date")
        results_tree.heading("Delivery Reference", text="Delivery Reference")
        results_tree.heading("Delivery Qty", text="Delivery Qty")
        results_tree.heading("Requisition Qty", text="Requisition Qty")
        results_tree.heading("Requisition Office", text="Requisition Office")
        results_tree.heading("Running Balance", text="Running Balance")

        results_tree.column("Date", width=120, anchor=tk.CENTER)
        results_tree.column("Delivery Reference", width=180, anchor=tk.W)
        results_tree.column("Delivery Qty", width=100, anchor=tk.CENTER)
        results_tree.column("Requisition Qty", width=110, anchor=tk.CENTER)
        results_tree.column("Requisition Office", width=260, anchor=tk.W)
        results_tree.column("Running Balance", width=120, anchor=tk.CENTER)

        v_scroll = ttk.Scrollbar(results_frame, orient=tk.VERTICAL, command=results_tree.yview)
        h_scroll = ttk.Scrollbar(results_frame, orient=tk.HORIZONTAL, command=results_tree.xview)
        results_tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        results_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scroll.grid(row=0, column=1, sticky=(tk.N, tk.S))
        h_scroll.grid(row=1, column=0, sticky=(tk.W, tk.E))
        results_frame.grid_rowconfigure(0, weight=1)
        results_frame.grid_columnconfigure(0, weight=1)

        modal.stock_card_status_label = ttk.Label(modal, text="", font=("Arial", 9))
        modal.stock_card_status_label.pack(pady=(0, 8))

        modal.stock_card_tree = results_tree
        modal.stock_card_metadata = None
        modal.stock_card_rows = []

        # Load default stock number.
        self.generate_stock_card_report(modal, stock_no_var, month_var)

    def generate_stock_card_report(self, modal, stock_no_var, month_var):
        """Populate stock-card transactions for the selected stock number and month."""
        selected_stock_no = stock_no_var.get().strip()
        if not selected_stock_no:
            messagebox.showwarning("Warning", "Please select a stock number.")
            return

        # Parse month selection
        selected_month = month_var.get().strip()
        year = None
        month = None
        if selected_month and selected_month != "All Months":
            try:
                # Parse "January 2024" format
                month_date = datetime.strptime(selected_month, "%B %Y")
                year = month_date.year
                month = month_date.month
            except ValueError:
                messagebox.showwarning("Warning", "Invalid month format selected.")
                return

        metadata, rows = self.db.get_stock_card_transactions(selected_stock_no, year, month)
        if not metadata:
            messagebox.showinfo("Info", f"No inventory record found for stock no. {selected_stock_no}.")
            return

        for row in modal.stock_card_tree.get_children():
            modal.stock_card_tree.delete(row)

        for date, delivery_reference, delivery_qty, requisition_qty, requisition_office, running_balance in rows:
            modal.stock_card_tree.insert(
                "",
                tk.END,
                values=(
                    date,
                    delivery_reference,
                    str(delivery_qty) if delivery_qty else "",
                    str(requisition_qty) if requisition_qty else "",
                    requisition_office,
                    running_balance,
                )
            )

        stock_no, item_name, description, _, _ = metadata
        modal.item_name_label.config(text=f"Item: {item_name or '-'}")
        modal.description_label.config(text=f"Description: {description or '-'}")
        modal.stock_no_label.config(text=f"Stock No.: {stock_no or '-'}")
        modal.stock_card_status_label.config(text=f"Transactions: {len(rows)}")

        modal.stock_card_metadata = metadata
        modal.stock_card_rows = rows
        month_suffix = f" - {selected_month}" if selected_month and selected_month != "All Months" else ""
        modal.title(f"Stock Card Report - {stock_no}{month_suffix}")

    def print_stock_card_report(self, modal, stock_no_var, month_var):
        """Print selected stock card report to PDF with stock-card layout."""
        if not REPORTLAB_AVAILABLE:
            messagebox.showerror(
                "Error",
                "reportlab library is required for PDF export.\n\nPlease install it using: pip install reportlab"
            )
            return

        selected_stock_no = stock_no_var.get().strip()
        if not selected_stock_no:
            messagebox.showwarning("Warning", "Please select a stock number first.")
            return

        # Parse month selection
        selected_month = month_var.get().strip()
        year = None
        month = None
        if selected_month and selected_month != "All Months":
            try:
                # Parse "January 2024" format
                month_date = datetime.strptime(selected_month, "%B %Y")
                year = month_date.year
                month = month_date.month
            except ValueError:
                messagebox.showwarning("Warning", "Invalid month format selected.")
                return

        metadata, rows = self.db.get_stock_card_transactions(selected_stock_no, year, month)
        if not metadata:
            messagebox.showinfo("Info", f"No inventory record found for stock no. {selected_stock_no}.")
            return
        if not rows:
            messagebox.showinfo("Info", f"No transactions found for stock no. {selected_stock_no}.")
            return

        stock_no, item_name, description, _, _ = metadata
        safe_stock_no = stock_no.replace("/", "-").replace("\\", "-")
        default_filename = f"Stock_Card_{safe_stock_no}.pdf"

        file_path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
            initialfile=default_filename,
            title="Save Stock Card As"
        )
        if not file_path:
            return

        try:
            pdf = SimpleDocTemplate(
                file_path,
                pagesize=letter,
                rightMargin=0.75*inch,
                leftMargin=0.75*inch,
                topMargin=1*inch,
                bottomMargin=0.75*inch
            )

            def draw_first_page_header(canvas, doc):
                canvas.saveState()
                logo_path = get_asset_path("RSMI-LOGO.png")
                if os.path.exists(logo_path):
                    try:
                        page_width = letter[0]
                        logo_width = 5*inch
                        logo_height = 1*inch
                        x = (page_width - logo_width) / 2
                        y = letter[1] - 1.3*inch  # Position adjusted downward
                        canvas.drawImage(
                            logo_path,
                            x,
                            y,
                            width=logo_width,
                            height=logo_height,
                            preserveAspectRatio=True,
                            mask='auto'
                        )
                    except Exception:
                        pass
                canvas.restoreState()

            elements = []
            styles = getSampleStyleSheet()
            title_style = ParagraphStyle(
                'StockCardTitle',
                parent=styles['Heading1'],
                fontSize=14,
                textColor=colors.black,
                alignment=TA_CENTER,
                fontName='Helvetica-Bold',
                spaceAfter=6
            )
            subtitle_style = ParagraphStyle(
                'StockCardSubtitle',
                parent=styles['Normal'],
                fontSize=11,
                textColor=colors.black,
                alignment=TA_CENTER,
                fontName='Helvetica-Bold',
                spaceAfter=6
            )
            info_left_style = ParagraphStyle(
                'StockCardInfoLeft',
                parent=styles['Normal'],
                fontSize=11,
                textColor=colors.black,
                alignment=TA_LEFT,
                fontName='Helvetica-Bold'
            )
            info_center_style = ParagraphStyle(
                'StockCardInfoCenter',
                parent=styles['Normal'],
                fontSize=11,
                textColor=colors.black,
                alignment=TA_CENTER,
                fontName='Helvetica-Bold'
            )
            info_right_style = ParagraphStyle(
                'StockCardInfoRight',
                parent=styles['Normal'],
                fontSize=11,
                textColor=colors.black,
                alignment=TA_RIGHT,
                fontName='Helvetica-Bold'
            )

            elements.append(Spacer(1, 0.15*inch))
            elements.append(Paragraph("STOCK CARD", title_style))
            elements.append(Spacer(1, 0.05*inch))
            elements.append(Paragraph("CIVIL AVIATION AUTHORITY OF THE PHILIPPINES", subtitle_style))
            elements.append(Spacer(1, 0.05*inch))
            elements.append(Paragraph("Agency", ParagraphStyle(
                'StockCardAgency',
                parent=styles['Normal'],
                fontSize=9,
                textColor=colors.black,
                alignment=TA_CENTER,
                fontName='Helvetica'
            )))
            elements.append(Spacer(1, 0.15*inch))

            info_row = [[
                Paragraph(f"Item Name: {item_name or ''}", info_left_style),
                Paragraph(f"Description: {description or ''}", info_center_style),
                Paragraph(f"Stock No: {stock_no or ''}", info_right_style)
            ]]
            info_table = Table(info_row, colWidths=[2.3*inch, 3.0*inch, 1.7*inch])
            info_table.setStyle(TableStyle([
                ('ALIGN', (0, 0), (0, 0), 'LEFT'),
                ('ALIGN', (1, 0), (1, 0), 'CENTER'),
                ('ALIGN', (2, 0), (2, 0), 'RIGHT'),
            ]))
            elements.append(info_table)
            elements.append(Spacer(1, 0.12*inch))

            table_data = [[
                'Date',
                'Delivery Reference',
                'Delivery Qty',
                'Requisition Qty',
                'Requisition Office',
                'Running Balance',
            ]]
            for date, delivery_reference, delivery_qty, requisition_qty, requisition_office, running_balance in rows:
                table_data.append([
                    date or "",
                    delivery_reference or "",
                    str(delivery_qty) if delivery_qty else "",
                    str(requisition_qty) if requisition_qty else "",
                    requisition_office or "",
                    str(running_balance),
                ])

            data_table = Table(
                table_data,
                colWidths=[1.0*inch, 1.35*inch, 0.85*inch, 0.95*inch, 1.95*inch, 0.9*inch]
            )
            data_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.lightgrey),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
                ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 8),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
                ('TOPPADDING', (0, 0), (-1, 0), 8),
                ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
                ('FONTSIZE', (0, 1), (-1, -1), 8),
                ('ALIGN', (0, 1), (0, -1), 'CENTER'),
                ('ALIGN', (1, 1), (1, -1), 'LEFT'),
                ('ALIGN', (2, 1), (3, -1), 'CENTER'),
                ('ALIGN', (4, 1), (4, -1), 'LEFT'),
                ('ALIGN', (5, 1), (5, -1), 'CENTER'),
                ('GRID', (0, 0), (-1, -1), 1, colors.black),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ('LEFTPADDING', (0, 0), (-1, -1), 4),
                ('RIGHTPADDING', (0, 0), (-1, -1), 4),
                ('TOPPADDING', (0, 1), (-1, -1), 4),
                ('BOTTOMPADDING', (0, 1), (-1, -1), 4),
            ]))
            elements.append(data_table)
            elements.append(Spacer(1, 0.12*inch))

            pdf.build(elements, onFirstPage=draw_first_page_header)
            messagebox.showinfo("Success", f"Stock card saved successfully to:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Error generating stock card PDF: {str(e)}")
    
    def show_add_receipt_modal(self):
        """Show modal dialog for adding receipt quantity to inventory items."""
        # Create modal window
        modal = tk.Toplevel(self.root)
        modal.title("Add Receipt Quantity")
        modal.geometry("900x650")
        modal.transient(self.root)
        modal.grab_set()
        
        # Center the modal
        modal.update_idletasks()
        x = (modal.winfo_screenwidth() // 2) - (modal.winfo_width() // 2)
        y = (modal.winfo_screenheight() // 2) - (modal.winfo_height() // 2)
        modal.geometry(f"+{x}+{y}")
        
        # Title
        title_label = ttk.Label(modal, text="Add Receipt Quantity", 
                               font=("Arial", 14, "bold"))
        title_label.pack(pady=10)
        
        # Search frame
        search_frame = ttk.Frame(modal, padding="10")
        search_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(search_frame, text="Search Item:", font=("Arial", 10)).grid(row=0, column=0, padx=5, sticky=tk.W)
        search_var = tk.StringVar()
        search_var.trace("w", lambda *args: self.filter_items_for_receipt(modal, search_var))
        search_entry = ttk.Entry(search_frame, textvariable=search_var, width=40)
        search_entry.grid(row=0, column=1, padx=5, sticky=(tk.W, tk.E))
        search_frame.columnconfigure(1, weight=1)
        
        # Items list frame
        list_frame = ttk.Frame(modal)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Create treeview for item selection
        columns = ("Stock No.", "Stock Category", "Item", "Description", "Unit", "Current Receipt Qty")
        items_tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=12, selectmode='browse')
        
        # Configure column headings
        items_tree.heading("Stock No.", text="Stock No.")
        items_tree.heading("Stock Category", text="Stock Category")
        items_tree.heading("Item", text="Item")
        items_tree.heading("Description", text="Description")
        items_tree.heading("Unit", text="Unit")
        items_tree.heading("Current Receipt Qty", text="Current Receipt Qty (Running Balance)")
        
        # Configure column widths
        items_tree.column("Stock No.", width=100, anchor=tk.CENTER)
        items_tree.column("Stock Category", width=120, anchor=tk.CENTER)
        items_tree.column("Item", width=180, anchor=tk.W)
        items_tree.column("Description", width=200, anchor=tk.W)
        items_tree.column("Unit", width=80, anchor=tk.CENTER)
        items_tree.column("Current Receipt Qty", width=180, anchor=tk.CENTER)
        
        # Scrollbars
        v_scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=items_tree.yview)
        h_scroll = ttk.Scrollbar(list_frame, orient=tk.HORIZONTAL, command=items_tree.xview)
        items_tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
        
        # Grid layout
        items_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        v_scroll.grid(row=0, column=1, sticky=(tk.N, tk.S))
        h_scroll.grid(row=1, column=0, sticky=(tk.W, tk.E))
        
        list_frame.grid_rowconfigure(0, weight=1)
        list_frame.grid_columnconfigure(0, weight=1)
        
        # Store treeview reference
        modal.items_tree = items_tree
        
        # Delivery information input frame
        delivery_frame = ttk.Frame(modal, padding="10")
        delivery_frame.pack(fill=tk.X, pady=5)
        
        # Name of Delivery
        ttk.Label(delivery_frame, text="Name of Delivery:", font=("Arial", 10)).grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        name_of_delivery_var = tk.StringVar()
        name_of_delivery_entry = ttk.Entry(delivery_frame, textvariable=name_of_delivery_var, width=30)
        name_of_delivery_entry.grid(row=0, column=1, padx=5, pady=5, sticky=(tk.W, tk.E))
        
        # Delivery Receipt
        ttk.Label(delivery_frame, text="Delivery Receipt:", font=("Arial", 10)).grid(row=1, column=0, padx=5, pady=5, sticky=tk.W)
        delivery_receipt_var = tk.StringVar()
        delivery_receipt_entry = ttk.Entry(delivery_frame, textvariable=delivery_receipt_var, width=30)
        delivery_receipt_entry.grid(row=1, column=1, padx=5, pady=5, sticky=(tk.W, tk.E))
        
        # Quantity to Add
        ttk.Label(delivery_frame, text="Quantity to Add:", font=("Arial", 10)).grid(row=2, column=0, padx=5, pady=5, sticky=tk.W)
        qty_var = tk.StringVar()
        qty_entry = ttk.Entry(delivery_frame, textvariable=qty_var, width=30)
        qty_entry.grid(row=2, column=1, padx=5, pady=5, sticky=(tk.W, tk.E))
        
        # Date
        ttk.Label(delivery_frame, text="Date:", font=("Arial", 10)).grid(row=3, column=0, padx=5, pady=5, sticky=tk.W)
        date_var = tk.StringVar()
        today = datetime.now().strftime("%Y-%m-%d")
        date_var.set(today)
        
        # Use DateEntry calendar picker if available, otherwise use regular Entry
        if TKCALENDAR_AVAILABLE:
            date_entry = DateEntry(
                delivery_frame,
                width=27,
                background='darkblue',
                foreground='white',
                borderwidth=2,
                date_pattern='yyyy-mm-dd',
                textvariable=date_var,
                showweeknumbers=False
            )
            date_entry.grid(row=3, column=1, padx=5, pady=5, sticky=(tk.W, tk.E))
        else:
            date_entry = ttk.Entry(delivery_frame, textvariable=date_var, width=30)
            date_entry.grid(row=3, column=1, padx=5, pady=5, sticky=(tk.W, tk.E))
        
        delivery_frame.columnconfigure(1, weight=1)
        
        # Selected item info
        selected_info = ttk.Label(delivery_frame, text="", font=("Arial", 9), foreground="blue")
        selected_info.grid(row=4, column=0, columnspan=2, padx=5, pady=5, sticky=tk.W)
        modal.selected_info = selected_info
        
        # Button frame
        button_frame = ttk.Frame(modal, padding="10")
        button_frame.pack(fill=tk.X)
        
        def on_item_select(event):
            selection = items_tree.selection()
            if selection:
                item = items_tree.item(selection[0])
                values = item['values']
                if values:
                    stock_no = str(values[0]).strip()  # Normalize to avoid format mismatches
                    item_name = values[2]
                    current_running_balance = values[5]  # This is the running balance
                    # Get the actual inventory item to show additional info
                    inventory = self.db.get_inventory_by_stock_no(stock_no)
                    if inventory:
                        canonical_stock_no = str(inventory[3]).strip()
                        modal.selected_stock_no = canonical_stock_no
                        original_receipt_qty = inventory[7]
                        total_issued = self.db.get_total_issued_quantity(canonical_stock_no)
                        modal.selected_info.config(
                            text=f"Selected: {canonical_stock_no} - {item_name} | Current Receipt Qty (Running Balance): {current_running_balance} | Original Receipt Qty: {original_receipt_qty} | Total Issued: {total_issued}"
                        )
                    else:
                        modal.selected_stock_no = stock_no
                        modal.selected_info.config(
                            text=f"Selected: {stock_no} - {item_name} | Current Receipt Qty (Running Balance): {current_running_balance}"
                        )
        
        # Bind both select and click events to ensure selection works
        items_tree.bind("<<TreeviewSelect>>", on_item_select)
        items_tree.bind("<ButtonRelease-1>", on_item_select)
        
        def add_quantity():
            if not hasattr(modal, 'selected_stock_no'):
                messagebox.showwarning("Warning", "Please select an item from the list.")
                return
            
            # Validate required fields
            name_of_delivery = name_of_delivery_var.get().strip()
            delivery_receipt = delivery_receipt_var.get().strip()
            date = date_var.get().strip()
            
            if not name_of_delivery:
                messagebox.showerror("Error", "Please enter Name of Delivery.")
                return
            
            if not delivery_receipt:
                messagebox.showerror("Error", "Please enter Delivery Receipt.")
                return
            
            try:
                quantity = int(qty_var.get().strip())
                if quantity <= 0:
                    messagebox.showerror("Error", "Quantity must be a positive number.")
                    return
            except ValueError:
                messagebox.showerror("Error", "Please enter a valid number for quantity.")
                return
            
            # Validate date format
            try:
                datetime.strptime(date, "%Y-%m-%d")
            except ValueError:
                messagebox.showerror("Error", "Please enter a valid date in YYYY-MM-DD format.")
                return
            
            # Get inventory item details for delivery report
            inventory = self.db.get_inventory_by_stock_no(modal.selected_stock_no)
            if not inventory:
                messagebox.showerror("Error", "Item not found.")
                return
            
            stock_category = inventory[2]
            item_name = inventory[4]
            description = inventory[5] or ""
            unit = inventory[6]
            
            # Add receipt quantity
            success = self.db.add_receipt_quantity(modal.selected_stock_no, quantity)
            
            if success:
                # Add delivery report
                delivery_success = self.db.add_delivery_report(
                    stock_no=modal.selected_stock_no,
                    stock_category=stock_category,
                    item=item_name,
                    description=description,
                    unit=unit,
                    name_of_delivery=name_of_delivery,
                    delivery_receipt=delivery_receipt,
                    quantity=quantity,
                    date=date
                )
                
                if delivery_success:
                    # Get updated item info
                    updated_inventory = self.db.get_inventory_by_stock_no(modal.selected_stock_no)
                    if updated_inventory:
                        new_receipt_qty = updated_inventory[7]
                        new_running_balance = updated_inventory[8]
                    else:
                        new_receipt_qty = 0
                        new_running_balance = 0
                    
                    messagebox.showinfo("Success", 
                                      f"Receipt quantity added and delivery recorded successfully!\n\n"
                                      f"Stock No.: {modal.selected_stock_no}\n"
                                      f"Quantity Added: {quantity}\n"
                                      f"New Receipt Qty: {new_receipt_qty}\n"
                                      f"New Running Balance: {new_running_balance}")
                    
                    # Refresh the main inventory table
                    self.refresh_inventory()
                    
                    # Refresh the delivery report table
                    self.refresh_deliveries()
                    
                    # Refresh requisition form items so available balance updates immediately
                    self.load_requisition_items(self.req_search_var.get().strip())
                    
                    # Refresh the modal's item list
                    self.load_items_for_receipt(modal, search_var.get())
                    
                    # Clear all fields
                    qty_var.set("")
                    name_of_delivery_var.set("")
                    delivery_receipt_var.set("")
                    date_var.set(today)
                else:
                    messagebox.showerror("Error", "Receipt quantity added but failed to save delivery report.")
            else:
                messagebox.showerror("Error", "Failed to add receipt quantity. Please try again.")
        
        submit_button = ttk.Button(button_frame, text="Submit", command=add_quantity)
        submit_button.pack(side=tk.LEFT, padx=5)
        
        close_button = ttk.Button(button_frame, text="Close", command=modal.destroy)
        close_button.pack(side=tk.LEFT, padx=5)
        
        # Load initial items
        self.load_items_for_receipt(modal, "")
    
    def load_items_for_receipt(self, modal, search_term=""):
        """Load items into the receipt modal's treeview."""
        # Clear existing items
        for item in modal.items_tree.get_children():
            modal.items_tree.delete(item)
        
        # Get all inventory items
        inventory_items = self.db.get_all_inventory()
        
        # Filter and add items
        search_lower = search_term.lower().strip()
        for item in inventory_items:
            # item structure: (id, office, stock_category, stock_no, item, description, unit, receipt_quantity, running_balance)
            stock_no = item[3] or ""
            stock_category = item[2] or ""
            item_name = item[4] or ""
            description = item[5] or ""
            unit = item[6]
            receipt_quantity = item[7]
            running_balance = item[8]
            
            # Check if search term matches
            if (not search_lower or 
                search_lower in stock_no.lower() or 
                search_lower in stock_category.lower() or 
                search_lower in item_name.lower() or 
                search_lower in description.lower()):
                
                # Show running balance as "Current Receipt Qty" (the amount after deductions)
                # This is the actual available quantity after requisitions have been deducted
                modal.items_tree.insert("", tk.END, values=(
                    stock_no, stock_category, item_name, description, unit, running_balance
                ))
    
    def filter_items_for_receipt(self, modal, search_var):
        """Filter items in the receipt modal based on search term."""
        search_term = search_var.get()
        self.load_items_for_receipt(modal, search_term)
    
    def load_requisition_items(self, search_term=""):
        """Load items into the requisition form's treeview."""
        # Clear existing items
        for item in self.req_items_tree.get_children():
            self.req_items_tree.delete(item)
        
        # Get all inventory items
        inventory_items = self.db.get_all_inventory()
        
        # Filter and add items
        search_lower = search_term.lower().strip()
        for item in inventory_items:
            # item structure: (id, office, stock_category, stock_no, item, description, unit, receipt_quantity, running_balance)
            stock_no = item[3] or ""
            stock_category = item[2] or ""
            item_name = item[4] or ""
            description = item[5] or ""
            unit = item[6]
            running_balance = item[8]
            
            # Check if search term matches
            if (not search_lower or 
                search_lower in stock_no.lower() or 
                search_lower in stock_category.lower() or 
                search_lower in item_name.lower() or 
                search_lower in description.lower()):
                
                # Insert item into treeview
                self.req_items_tree.insert("", tk.END, values=(
                    stock_no, stock_category, item_name, description, unit, running_balance
                ))
    
    def filter_requisition_items(self):
        """Filter items in the requisition form based on search term."""
        search_term = self.req_search_var.get()
        self.load_requisition_items(search_term)
    
    def on_requisition_item_select(self, event=None):
        """Handle item selection in the requisition form table - auto-fill form fields."""
        selection = self.req_items_tree.selection()
        if not selection:
            return
        
        # Get selected item values
        item_values = self.req_items_tree.item(selection[0], 'values')
        if not item_values:
            return
        
        stock_no = item_values[0]
        item_name = item_values[2]
        description = item_values[3]
        unit = item_values[4]
        available_qty = item_values[5]
        
        # Auto-fill form fields
        self.stock_no_var.set(stock_no)
        self.unit_var.set(unit)
        self.item_var.set(item_name)
        self.description_var.set(description)
        
        # Update available balance
        try:
            balance = int(available_qty)
            self.balance_label.config(
                text=f"Available Balance: {balance}",
                foreground="green" if balance > 0 else "red"
            )
        except:
            self.balance_label.config(
                text=f"Available Balance: {available_qty}",
                foreground="blue"
            )
    
    def on_stock_no_change(self, event=None):
        """Handle stock number change - auto-fill item details."""
        stock_no = self.stock_no_var.get().strip()
        
        if not stock_no:
            self.clear_item_fields()
            return
        
        # Look up item in database
        inventory = self.db.get_inventory_by_stock_no(stock_no)
        
        if inventory:
            # Auto-fill fields
            self.unit_var.set(inventory[6])  # unit
            self.item_var.set(inventory[4])  # item
            self.description_var.set(inventory[5])  # description
            
            # Note: Office is not auto-filled - user must select from dropdown
            
            # Update available balance
            running_balance = inventory[8]  # running_balance
            self.balance_label.config(
                text=f"Available Balance: {running_balance}",
                foreground="green" if running_balance > 0 else "red"
            )
        else:
            # Stock number not found
            self.clear_item_fields()
            self.balance_label.config(
                text="Stock No. not found in inventory",
                foreground="red"
            )
    
    def refresh_office_dropdown(self):
        """Refresh the office dropdown with the standard office list."""
        # Office list based on Stock-Control.csv Requisition sheet
        offices = [
            "ALPT", "ADMIN", "COLLECTION", "COMCEN", "DISBURSING", "SUPPLY", "ACCOUNTING", "SAFETY", "MEDICAL",
            "PTB", "VPA", "CONCESSION", "BUDGET", "AEMS", "CSIS", "LEGAL UNIT", 
            "BAC", "CAAMS", "ATS", "ANS", "RTWPG", "COA", "ARFF",
            "Siargao Airport", "Tandag Airport", "Bislig Airport"
        ]
        self.office_combo['values'] = offices
    
    def clear_item_fields(self):
        """Clear item-related fields."""
        self.unit_var.set("")
        self.item_var.set("")
        self.description_var.set("")
        self.balance_label.config(text="Available Balance: -", foreground="blue")
    
    def close_calendar_dropdown(self):
        """Close the calendar dropdown if it's open."""
        if TKCALENDAR_AVAILABLE and hasattr(self, 'date_entry'):
            try:
                # Close the calendar dropdown by calling drop_down(False)
                if hasattr(self.date_entry, '_top_cal') and self.date_entry._top_cal:
                    self.date_entry._top_cal.withdraw()
            except:
                pass  # Ignore errors if calendar is already closed
    
    def clear_form(self):
        """Clear all form fields."""
        self.stock_no_var.set("")
        self.unit_var.set("")
        self.item_var.set("")
        self.description_var.set("")
        self.quantity_var.set("")
        # Clear office dropdown (set to empty string)
        self.office_var.set("")
        self.ris_no_var.set("")
        today = datetime.now().strftime("%Y-%m-%d")
        self.date_var.set(today)
        self.balance_label.config(text="Available Balance: -", foreground="blue")
        # Clear search field and deselect items in table
        self.req_search_var.set("")
        for item in self.req_items_tree.selection():
            self.req_items_tree.selection_remove(item)
    
    def show_add_item_modal(self):
        """Show modal dialog for adding a new item to the database."""
        # Create modal window
        modal = tk.Toplevel(self.root)
        modal.title("Add New Item")
        modal.geometry("600x550")
        modal.transient(self.root)
        modal.grab_set()
        
        # Center the modal
        modal.update_idletasks()
        x = (modal.winfo_screenwidth() // 2) - (modal.winfo_width() // 2)
        y = (modal.winfo_screenheight() // 2) - (modal.winfo_height() // 2)
        modal.geometry(f"+{x}+{y}")
        
        # Title
        title_label = ttk.Label(modal, text="Add New Item to Database", 
                               font=("Arial", 14, "bold"))
        title_label.pack(pady=15)
        
        # Form frame
        form_frame = ttk.Frame(modal, padding="20")
        form_frame.pack(fill=tk.BOTH, expand=True)
        
        # Stock No.
        ttk.Label(form_frame, text="Stock No.:", font=("Arial", 10)).grid(
            row=0, column=0, sticky=tk.W, pady=8, padx=5
        )
        stock_no_var = tk.StringVar()
        stock_no_entry = ttk.Entry(form_frame, textvariable=stock_no_var, width=40)
        stock_no_entry.grid(row=0, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Stock Category (Dropdown)
        ttk.Label(form_frame, text="Stock Category:", font=("Arial", 10)).grid(
            row=1, column=0, sticky=tk.W, pady=8, padx=5
        )
        stock_category_var = tk.StringVar()
        # Stock categories
        categories = ["Office", "Janitorial", "Medical"]
        category_combo = ttk.Combobox(form_frame, textvariable=stock_category_var, 
                                     values=categories, width=37, state="normal")
        category_combo.grid(row=1, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Item
        ttk.Label(form_frame, text="Item:", font=("Arial", 10)).grid(
            row=2, column=0, sticky=tk.W, pady=8, padx=5
        )
        item_var = tk.StringVar()
        item_entry = ttk.Entry(form_frame, textvariable=item_var, width=40)
        item_entry.grid(row=2, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Description
        ttk.Label(form_frame, text="Description:", font=("Arial", 10)).grid(
            row=3, column=0, sticky=tk.W, pady=8, padx=5
        )
        description_var = tk.StringVar()
        description_entry = ttk.Entry(form_frame, textvariable=description_var, width=40)
        description_entry.grid(row=3, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Unit
        ttk.Label(form_frame, text="Unit:", font=("Arial", 10)).grid(
            row=4, column=0, sticky=tk.W, pady=8, padx=5
        )
        unit_var = tk.StringVar()
        unit_entry = ttk.Entry(form_frame, textvariable=unit_var, width=40)
        unit_entry.grid(row=4, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Receipt Qty
        ttk.Label(form_frame, text="Receipt Qty:", font=("Arial", 10)).grid(
            row=5, column=0, sticky=tk.W, pady=8, padx=5
        )
        receipt_qty_var = tk.StringVar(value="0")
        receipt_qty_entry = ttk.Entry(form_frame, textvariable=receipt_qty_var, width=40)
        receipt_qty_entry.grid(row=5, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Info label
        info_label = ttk.Label(form_frame, 
                              text="Note: Running Balance will be set equal to Receipt Qty initially.",
                              font=("Arial", 9), foreground="gray")
        info_label.grid(row=6, column=0, columnspan=2, pady=10, padx=5, sticky=tk.W)
        
        form_frame.columnconfigure(1, weight=1)
        
        # Button frame
        button_frame = ttk.Frame(modal, padding="10")
        button_frame.pack(fill=tk.X, pady=10)
        
        def save_item():
            """Save the new item to database."""
            stock_no = stock_no_var.get().strip()
            stock_category = stock_category_var.get().strip()
            item = item_var.get().strip()
            description = description_var.get().strip()
            unit = unit_var.get().strip()
            receipt_qty_str = receipt_qty_var.get().strip()
            
            # Validation
            if not stock_no:
                messagebox.showerror("Error", "Stock No. is required")
                return
            if not stock_category:
                messagebox.showerror("Error", "Stock Category is required")
                return
            if not item:
                messagebox.showerror("Error", "Item name is required")
                return
            if not unit:
                messagebox.showerror("Error", "Unit is required")
                return
            
            try:
                receipt_qty = int(receipt_qty_str)
                if receipt_qty < 0:
                    messagebox.showerror("Error", "Receipt Qty cannot be negative")
                    return
            except ValueError:
                messagebox.showerror("Error", "Receipt Qty must be a valid number")
                return
            
            # Add to database
            success = self.db.add_inventory_item(
                office="",  # Office is not required for inventory items
                stock_category=stock_category,
                stock_no=stock_no,
                item=item,
                description=description,
                unit=unit,
                receipt_quantity=receipt_qty
            )
            
            if success:
                messagebox.showinfo("Success", f"Item '{item}' added successfully!")
                modal.destroy()
                self.refresh_inventory()
                self.refresh_requisition_items()
            else:
                messagebox.showerror("Error", 
                                   f"Failed to add item. Stock No. '{stock_no}' may already exist.")
        
        def cancel():
            """Close the modal."""
            modal.destroy()
        
        # Buttons
        save_button = ttk.Button(button_frame, text="Save", command=save_item, width=15)
        save_button.pack(side=tk.LEFT, padx=5)
        
        cancel_button = ttk.Button(button_frame, text="Cancel", command=cancel, width=15)
        cancel_button.pack(side=tk.LEFT, padx=5)
        
        # Focus on first field
        stock_no_entry.focus()
    
    def edit_selected_delivery(self):
        """Edit the selected delivery report."""
        selection = self.delivery_tree.selection()
        if not selection:
            messagebox.showwarning("No Selection", "Please select a delivery to edit.")
            return
        
        # Get the selected item
        item = self.delivery_tree.item(selection[0])
        values = item['values']
        tags = item['tags']
        
        if not values or not tags:
            messagebox.showerror("Error", "Could not find delivery record.")
            return
        
        # Get delivery ID from tags
        delivery_id = int(tags[0])
        
        # Get values from tree
        date = values[0]
        stock_no = values[1]
        stock_category = values[2]
        item_name = values[3]
        description = values[4]
        unit = values[5]
        name_of_delivery = values[6]
        delivery_receipt = values[7]
        quantity = values[8]
        
        self.show_edit_delivery_modal(delivery_id, date, stock_no, stock_category, 
                                     item_name, description, unit, name_of_delivery, 
                                     delivery_receipt, quantity)
    
    def on_delivery_tree_double_click(self, event):
        """Handle double-click on delivery tree."""
        self.edit_selected_delivery()
    
    def show_edit_delivery_modal(self, delivery_id, date, stock_no, stock_category, 
                                 item, description, unit, name_of_delivery, 
                                 delivery_receipt, quantity):
        """Show modal dialog for editing a delivery report."""
        # Create modal window
        modal = tk.Toplevel(self.root)
        modal.title("Edit Delivery Report")
        modal.geometry("650x600")
        modal.transient(self.root)
        modal.grab_set()
        
        # Center the modal
        modal.update_idletasks()
        x = (modal.winfo_screenwidth() // 2) - (modal.winfo_width() // 2)
        y = (modal.winfo_screenheight() // 2) - (modal.winfo_height() // 2)
        modal.geometry(f"+{x}+{y}")
        
        # Title
        title_label = ttk.Label(modal, text="Edit Delivery Report", 
                               font=("Arial", 14, "bold"))
        title_label.pack(pady=15)
        
        # Form frame
        form_frame = ttk.Frame(modal, padding="20")
        form_frame.pack(fill=tk.BOTH, expand=True)
        
        # Date
        ttk.Label(form_frame, text="Date:", font=("Arial", 10)).grid(
            row=0, column=0, sticky=tk.W, pady=8, padx=5
        )
        date_var = tk.StringVar(value=date)
        
        # Use DateEntry calendar picker if available, otherwise use regular Entry
        if TKCALENDAR_AVAILABLE:
            date_entry = DateEntry(
                form_frame,
                width=37,
                background='darkblue',
                foreground='white',
                borderwidth=2,
                date_pattern='yyyy-mm-dd',
                textvariable=date_var,
                showweeknumbers=False
            )
            date_entry.grid(row=0, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        else:
            date_entry = ttk.Entry(form_frame, textvariable=date_var, width=40)
            date_entry.grid(row=0, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Stock No.
        ttk.Label(form_frame, text="Stock No.:", font=("Arial", 10)).grid(
            row=1, column=0, sticky=tk.W, pady=8, padx=5
        )
        stock_no_var = tk.StringVar(value=stock_no)
        stock_no_entry = ttk.Entry(form_frame, textvariable=stock_no_var, width=40)
        stock_no_entry.grid(row=1, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Stock Category (Dropdown)
        ttk.Label(form_frame, text="Stock Category:", font=("Arial", 10)).grid(
            row=2, column=0, sticky=tk.W, pady=8, padx=5
        )
        stock_category_var = tk.StringVar(value=stock_category)
        categories = ["Office", "Janitorial", "Medical"]
        category_combo = ttk.Combobox(form_frame, textvariable=stock_category_var, 
                                     values=categories, width=37, state="normal")
        category_combo.grid(row=2, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Item
        ttk.Label(form_frame, text="Item:", font=("Arial", 10)).grid(
            row=3, column=0, sticky=tk.W, pady=8, padx=5
        )
        item_var = tk.StringVar(value=item)
        item_entry = ttk.Entry(form_frame, textvariable=item_var, width=40)
        item_entry.grid(row=3, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Description
        ttk.Label(form_frame, text="Description:", font=("Arial", 10)).grid(
            row=4, column=0, sticky=tk.W, pady=8, padx=5
        )
        description_var = tk.StringVar(value=description or "")
        description_entry = ttk.Entry(form_frame, textvariable=description_var, width=40)
        description_entry.grid(row=4, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Unit
        ttk.Label(form_frame, text="Unit:", font=("Arial", 10)).grid(
            row=5, column=0, sticky=tk.W, pady=8, padx=5
        )
        unit_var = tk.StringVar(value=unit)
        unit_entry = ttk.Entry(form_frame, textvariable=unit_var, width=40)
        unit_entry.grid(row=5, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Name of Delivery
        ttk.Label(form_frame, text="Name of Delivery:", font=("Arial", 10)).grid(
            row=6, column=0, sticky=tk.W, pady=8, padx=5
        )
        name_of_delivery_var = tk.StringVar(value=name_of_delivery or "")
        name_of_delivery_entry = ttk.Entry(form_frame, textvariable=name_of_delivery_var, width=40)
        name_of_delivery_entry.grid(row=6, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Delivery Receipt
        ttk.Label(form_frame, text="Delivery Receipt:", font=("Arial", 10)).grid(
            row=7, column=0, sticky=tk.W, pady=8, padx=5
        )
        delivery_receipt_var = tk.StringVar(value=delivery_receipt or "")
        delivery_receipt_entry = ttk.Entry(form_frame, textvariable=delivery_receipt_var, width=40)
        delivery_receipt_entry.grid(row=7, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        # Quantity
        ttk.Label(form_frame, text="Quantity:", font=("Arial", 10)).grid(
            row=8, column=0, sticky=tk.W, pady=8, padx=5
        )
        quantity_var = tk.StringVar(value=str(quantity))
        quantity_entry = ttk.Entry(form_frame, textvariable=quantity_var, width=40)
        quantity_entry.grid(row=8, column=1, pady=8, padx=5, sticky=(tk.W, tk.E))
        
        form_frame.columnconfigure(1, weight=1)
        
        # Button frame
        button_frame = ttk.Frame(modal, padding="10")
        button_frame.pack(fill=tk.X, pady=10)
        
        def save_changes():
            """Save the changes to the delivery report."""
            new_date = date_var.get().strip()
            new_stock_no = stock_no_var.get().strip()
            new_stock_category = stock_category_var.get().strip()
            new_item = item_var.get().strip()
            new_description = description_var.get().strip()
            new_unit = unit_var.get().strip()
            new_name_of_delivery = name_of_delivery_var.get().strip()
            new_delivery_receipt = delivery_receipt_var.get().strip()
            new_quantity_str = quantity_var.get().strip()
            
            # Validation
            if not new_date:
                messagebox.showerror("Error", "Date is required")
                return
            if not new_stock_no:
                messagebox.showerror("Error", "Stock No. is required")
                return
            if not new_stock_category:
                messagebox.showerror("Error", "Stock Category is required")
                return
            if not new_item:
                messagebox.showerror("Error", "Item is required")
                return
            if not new_unit:
                messagebox.showerror("Error", "Unit is required")
                return
            
            try:
                new_quantity = int(new_quantity_str)
                if new_quantity < 0:
                    messagebox.showerror("Error", "Quantity cannot be negative")
                    return
            except ValueError:
                messagebox.showerror("Error", "Quantity must be a valid number")
                return
            
            # Update in database
            success = self.db.update_delivery_report(
                delivery_id=delivery_id,
                stock_no=new_stock_no,
                stock_category=new_stock_category,
                item=new_item,
                description=new_description,
                unit=new_unit,
                name_of_delivery=new_name_of_delivery,
                delivery_receipt=new_delivery_receipt,
                quantity=new_quantity,
                date=new_date
            )
            
            if success:
                messagebox.showinfo("Success", "Delivery report updated successfully!")
                modal.destroy()
                self.refresh_deliveries()
            else:
                messagebox.showerror("Error", "Failed to update delivery report.")
        
        def cancel():
            """Close the modal."""
            modal.destroy()
        
        # Buttons
        save_button = ttk.Button(button_frame, text="Save Changes", command=save_changes, width=15)
        save_button.pack(side=tk.LEFT, padx=5)
        
        cancel_button = ttk.Button(button_frame, text="Cancel", command=cancel, width=15)
        cancel_button.pack(side=tk.LEFT, padx=5)
        
        # Focus on first field
        date_entry.focus()
    
    def validate_input(self):
        """
        Validate form input.
        
        Returns:
            Tuple of (is_valid, error_message)
        """
        stock_no = self.stock_no_var.get().strip()
        quantity = self.quantity_var.get().strip()
        office = self.office_var.get().strip()
        ris_no = self.ris_no_var.get().strip()
        date = self.date_var.get().strip()
        
        # Check required fields
        if not stock_no:
            return False, "Stock No. is required"
        
        if not quantity:
            return False, "Quantity is required"
        
        if not office:
            return False, "Office is required"
        
        if not ris_no:
            return False, "RIS No. is required"
        
        if not date:
            return False, "Date is required"
        
        # Validate quantity is a positive number
        try:
            quantity_int = int(quantity)
            if quantity_int <= 0:
                return False, "Quantity must be a positive number"
        except ValueError:
            return False, "Quantity must be a valid number"
        
        # Validate date format (YYYY-MM-DD)
        try:
            datetime.strptime(date, "%Y-%m-%d")
        except ValueError:
            return False, "Date must be in YYYY-MM-DD format"
        
        # Check if stock number exists
        inventory = self.db.get_inventory_by_stock_no(stock_no)
        if not inventory:
            return False, f"Stock No. '{stock_no}' does not exist in inventory"
        
        # Check if quantity is available
        running_balance = inventory[8]  # running_balance
        if quantity_int > running_balance:
            return False, f"Requested quantity ({quantity_int}) exceeds available balance ({running_balance})"
        
        return True, ""
    
    def submit_requisition(self):
        """Handle requisition submission."""
        # Validate input
        is_valid, error_message = self.validate_input()
        
        if not is_valid:
            messagebox.showerror("Validation Error", error_message)
            return
        
        # Get form values
        stock_no = self.stock_no_var.get().strip()
        unit = self.unit_var.get()
        item = self.item_var.get()
        description = self.description_var.get()
        quantity = int(self.quantity_var.get().strip())
        office = self.office_var.get().strip()
        ris_no = self.ris_no_var.get().strip()
        date = self.date_var.get().strip()
        
        # Add requisition to database
        success = self.db.add_requisition(
            stock_no=stock_no,
            unit=unit,
            item=item,
            description=description,
            quantity=quantity,
            office=office,
            ris_no=ris_no,
            date=date
        )
        
        if success:
            messagebox.showinfo("Success", 
                              f"Requisition submitted successfully!\n\n"
                              f"Stock No.: {stock_no}\n"
                              f"Quantity: {quantity}\n"
                              f"Office: {office}")
            self.clear_form()
            
            # Refresh the Daily Supply Issuance tab to show updated running balance
            self.refresh_inventory()
            
            # Refresh the Requisition Orders tab to show the new requisition
            self.refresh_requisitions()
            
            # Refresh office dropdown to include any new offices
            self.refresh_office_dropdown()
            
            # Switch to Requisition Orders tab to show the new submission
            self.notebook.select(2)
        else:
            messagebox.showerror("Error", 
                               "Failed to submit requisition. Please try again.")
    
    def on_requisition_tree_double_click(self, event):
        """Handle double-click on requisition tree item to edit requisition."""
        self.edit_selected_requisition()
    
    def edit_selected_requisition(self):
        """Edit the selected requisition order."""
        # Get selected item
        selection = self.requisition_tree.selection()
        if not selection:
            messagebox.showwarning("Warning", "Please select a requisition to edit.")
            return
        
        # Get the requisition ID from the selected row
        item = self.requisition_tree.item(selection[0])
        values = item['values']
        if not values:
            return
        
        req_id = values[0]  # ID is the first column
        
        # Get full requisition data from database
        requisition = self.db.get_requisition_by_id(req_id)
        if not requisition:
            messagebox.showerror("Error", "Requisition not found.")
            return
        
        # Show edit modal
        self.show_edit_requisition_modal(requisition)
    
    def show_edit_requisition_modal(self, requisition):
        """
        Show modal dialog for editing a requisition.
        
        Args:
            requisition: Tuple of requisition data (id, stock_no, unit, item, description, quantity, office, ris_no, date)
        """
        # Unpack requisition data
        req_id, stock_no, unit, item_name, description, quantity, office, ris_no, date = requisition
        
        # Create modal window
        modal = tk.Toplevel(self.root)
        modal.title(f"Edit Requisition - ID {req_id}")
        modal.geometry("600x550")
        modal.transient(self.root)
        modal.grab_set()
        
        # Center the modal
        modal.update_idletasks()
        x = (modal.winfo_screenwidth() // 2) - (modal.winfo_width() // 2)
        y = (modal.winfo_screenheight() // 2) - (modal.winfo_height() // 2)
        modal.geometry(f"+{x}+{y}")
        
        # Title
        title_label = ttk.Label(modal, text=f"Edit Requisition - ID {req_id}", 
                               font=("Arial", 14, "bold"))
        title_label.grid(row=0, column=0, columnspan=2, pady=10)
        
        # Stock No.
        ttk.Label(modal, text="Stock No.:", font=("Arial", 10)).grid(
            row=1, column=0, sticky=tk.W, pady=5, padx=10
        )
        stock_no_var = tk.StringVar(value=stock_no)
        stock_no_entry = ttk.Entry(modal, textvariable=stock_no_var, width=40)
        stock_no_entry.grid(row=1, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Bind stock number change to auto-fill fields
        def on_edit_stock_no_change(event=None):
            new_stock_no = stock_no_var.get().strip()
            if new_stock_no:
                inventory = self.db.get_inventory_by_stock_no(new_stock_no)
                if inventory:
                    unit_var.set(inventory[6])  # unit
                    item_var.set(inventory[4])  # item
                    description_var.set(inventory[5])  # description
                    
                    # Show the real current running balance of the selected stock
                    available_balance = inventory[8]
                    
                    balance_label.config(
                        text=f"Available Balance: {available_balance}",
                        foreground="green" if available_balance > 0 else "red"
                    )
                else:
                    balance_label.config(
                        text="Stock No. not found in inventory",
                        foreground="red"
                    )
        
        stock_no_entry.bind("<FocusOut>", on_edit_stock_no_change)
        
        # Unit
        ttk.Label(modal, text="Unit:", font=("Arial", 10)).grid(
            row=2, column=0, sticky=tk.W, pady=5, padx=10
        )
        unit_var = tk.StringVar(value=unit)
        unit_entry = ttk.Entry(modal, textvariable=unit_var, width=40, state="readonly")
        unit_entry.grid(row=2, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Item
        ttk.Label(modal, text="Item:", font=("Arial", 10)).grid(
            row=3, column=0, sticky=tk.W, pady=5, padx=10
        )
        item_var = tk.StringVar(value=item_name)
        item_entry = ttk.Entry(modal, textvariable=item_var, width=40)
        item_entry.grid(row=3, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Description
        ttk.Label(modal, text="Description:", font=("Arial", 10)).grid(
            row=4, column=0, sticky=tk.W, pady=5, padx=10
        )
        description_var = tk.StringVar(value=description or "")
        description_entry = ttk.Entry(modal, textvariable=description_var, width=40)
        description_entry.grid(row=4, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Quantity
        ttk.Label(modal, text="Quantity:", font=("Arial", 10)).grid(
            row=5, column=0, sticky=tk.W, pady=5, padx=10
        )
        quantity_var = tk.StringVar(value=str(quantity))
        quantity_entry = ttk.Entry(modal, textvariable=quantity_var, width=40)
        quantity_entry.grid(row=5, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Office (Dropdown)
        ttk.Label(modal, text="Office:", font=("Arial", 10)).grid(
            row=6, column=0, sticky=tk.W, pady=5, padx=10
        )
        office_var = tk.StringVar(value=office)
        offices = [
            "ALPT", "ADMIN", "COLLECTION", "COMCEN", "SUPPLY", "ACCOUNTING", "SAFETY", "MEDICAL",
            "PTB", "VPA", "CONCESSION", "BUDGET", "AEMS", "CSIS", "LEGAL UNIT", 
            "BAC", "CAAMS", "ATS", "ANS", "RTWPG", "COA", "ARFF",
            "SIARGAO AIRPORT", "TANDAG AIRPORT", "BISLIG AIRPORT"
        ]
        office_combo = ttk.Combobox(modal, textvariable=office_var, 
                                    values=offices, width=37, state="readonly")
        office_combo.grid(row=6, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # RIS No.
        ttk.Label(modal, text="RIS No.:", font=("Arial", 10)).grid(
            row=7, column=0, sticky=tk.W, pady=5, padx=10
        )
        ris_no_var = tk.StringVar(value=ris_no or "")
        ris_no_entry = ttk.Entry(modal, textvariable=ris_no_var, width=40)
        ris_no_entry.grid(row=7, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Date
        ttk.Label(modal, text="Date:", font=("Arial", 10)).grid(
            row=8, column=0, sticky=tk.W, pady=5, padx=10
        )
        date_var = tk.StringVar(value=date)
        
        # Use DateEntry calendar picker if available, otherwise use regular Entry
        if TKCALENDAR_AVAILABLE:
            date_entry = DateEntry(
                modal,
                width=37,
                background='darkblue',
                foreground='white',
                borderwidth=2,
                date_pattern='yyyy-mm-dd',
                textvariable=date_var,
                showweeknumbers=False
            )
            date_entry.grid(row=8, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        else:
            date_entry = ttk.Entry(modal, textvariable=date_var, width=40)
            date_entry.grid(row=8, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Available Balance Label – show the real current running balance
        inventory = self.db.get_inventory_by_stock_no(stock_no)
        if inventory:
            available_balance = inventory[8]  # actual current running balance
            balance_label = ttk.Label(modal, text=f"Available Balance: {available_balance}", 
                                     font=("Arial", 10, "italic"), 
                                     foreground="green" if available_balance > 0 else "red")
        else:
            balance_label = ttk.Label(modal, text="Available Balance: -", 
                                     font=("Arial", 10, "italic"), foreground="blue")
        balance_label.grid(row=9, column=0, columnspan=2, pady=10)
        
        # Button frame
        button_frame = ttk.Frame(modal)
        button_frame.grid(row=10, column=0, columnspan=2, pady=20)
        
        def save_changes():
            """Save the edited requisition."""
            # Validate input
            new_stock_no = stock_no_var.get().strip()
            new_quantity_str = quantity_var.get().strip()
            new_office = office_var.get().strip()
            new_ris_no = ris_no_var.get().strip()
            new_date = date_var.get().strip()
            
            # Check required fields
            if not new_stock_no:
                messagebox.showerror("Error", "Stock No. is required")
                return
            
            if not new_quantity_str:
                messagebox.showerror("Error", "Quantity is required")
                return
            
            if not new_office:
                messagebox.showerror("Error", "Office is required")
                return
            
            if not new_ris_no:
                messagebox.showerror("Error", "RIS No. is required")
                return
            
            if not new_date:
                messagebox.showerror("Error", "Date is required")
                return
            
            # Validate quantity
            try:
                new_quantity = int(new_quantity_str)
                if new_quantity < 0:
                    messagebox.showerror("Error", "Quantity cannot be negative")
                    return
            except ValueError:
                messagebox.showerror("Error", "Quantity must be a valid number")
                return
            
            # Validate date format
            try:
                datetime.strptime(new_date, "%Y-%m-%d")
            except ValueError:
                messagebox.showerror("Error", "Date must be in YYYY-MM-DD format")
                return
            
            # Get inventory to check availability
            new_inventory = self.db.get_inventory_by_stock_no(new_stock_no)
            if not new_inventory:
                messagebox.showerror("Error", f"Stock No. '{new_stock_no}' does not exist in inventory")
                return
            
            # Calculate available balance
            # If same stock number, we need to add back the old quantity
            if new_stock_no == stock_no:
                available_balance = new_inventory[8] + quantity
            else:
                available_balance = new_inventory[8]
            
            if new_quantity > available_balance:
                messagebox.showerror("Error", 
                                   f"Requested quantity ({new_quantity}) exceeds available balance ({available_balance})")
                return
            
            # Get new item details
            new_unit = unit_var.get()
            new_item = item_var.get()
            new_description = description_var.get()
            
            # Update requisition in database
            success = self.db.update_requisition(
                req_id=req_id,
                stock_no=new_stock_no,
                unit=new_unit,
                item=new_item,
                description=new_description,
                quantity=new_quantity,
                office=new_office,
                ris_no=new_ris_no,
                date=new_date
            )
            
            if success:
                messagebox.showinfo("Success", 
                                  f"Requisition ID {req_id} updated successfully!\n\n"
                                  f"Stock No.: {new_stock_no}\n"
                                  f"Quantity: {new_quantity}\n"
                                  f"Office: {new_office}")
                
                # Refresh all relevant tables
                self.refresh_inventory()
                self.refresh_requisitions()
                self.refresh_monthly_running_balance_table(silent=True)
                
                # Close modal
                modal.destroy()
            else:
                messagebox.showerror("Error", 
                                   "Failed to update requisition. Please try again.")
        
        # Save button
        save_button = ttk.Button(button_frame, text="Save Changes", command=save_changes, width=20)
        save_button.pack(side=tk.LEFT, padx=5)
        
        # Cancel button
        cancel_button = ttk.Button(button_frame, text="Cancel", command=modal.destroy, width=20)
        cancel_button.pack(side=tk.LEFT, padx=5)
        
        # Configure grid weights
        modal.columnconfigure(1, weight=1)
    
    def edit_selected_inventory(self):
        """Edit the selected inventory item."""
        # Get selected item
        selection = self.inventory_tree.selection()
        if not selection:
            messagebox.showwarning("Warning", "Please select an inventory item to edit.")
            return
        
        # Get the inventory item data from the selected row
        item = self.inventory_tree.item(selection[0])
        values = item['values']
        if not values:
            return
        
        # Stock No. is the first column - convert to string and strip whitespace
        stock_no = str(values[0]).strip() if values[0] else ""
        
        if not stock_no:
            messagebox.showerror("Error", "Invalid stock number.")
            return
        
        # Get full inventory data from database
        inventory = self.db.get_inventory_by_stock_no(stock_no)
        if not inventory:
            # Try to get more details for debugging
            messagebox.showerror("Error", 
                               f"Inventory item not found.\n\n"
                               f"Stock No: '{stock_no}'\n"
                               f"Please check if this item exists in the database.")
            return
        
        # Show edit modal
        self.show_edit_inventory_modal(inventory)
    
    def show_edit_inventory_modal(self, inventory):
        """
        Show modal dialog for editing an inventory item.
        
        Args:
            inventory: Tuple of inventory data (id, office, stock_category, stock_no, item, 
                      description, unit, receipt_quantity, running_balance)
        """
        # Unpack inventory data
        item_id, office, stock_category, stock_no, item_name, description, unit, receipt_quantity, running_balance = inventory
        
        # Create modal window
        modal = tk.Toplevel(self.root)
        modal.title(f"Edit Inventory Item - {stock_no}")
        modal.geometry("600x650")
        modal.transient(self.root)
        modal.grab_set()
        
        # Center the modal
        modal.update_idletasks()
        x = (modal.winfo_screenwidth() // 2) - (modal.winfo_width() // 2)
        y = (modal.winfo_screenheight() // 2) - (modal.winfo_height() // 2)
        modal.geometry(f"+{x}+{y}")
        
        # Title
        title_label = ttk.Label(modal, text=f"Edit Inventory Item - {stock_no}", 
                               font=("Arial", 14, "bold"))
        title_label.grid(row=0, column=0, columnspan=2, pady=10)
        
        # Stock No.
        ttk.Label(modal, text="Stock No.:", font=("Arial", 10)).grid(
            row=1, column=0, sticky=tk.W, pady=5, padx=10
        )
        stock_no_var = tk.StringVar(value=stock_no)
        stock_no_entry = ttk.Entry(modal, textvariable=stock_no_var, width=40)
        stock_no_entry.grid(row=1, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Stock Category
        ttk.Label(modal, text="Stock Category:", font=("Arial", 10)).grid(
            row=2, column=0, sticky=tk.W, pady=5, padx=10
        )
        stock_category_var = tk.StringVar(value=stock_category or "")
        
        # Get all unique stock categories for dropdown
        categories = self.db.get_all_stock_categories()
        if not categories:
            categories = ["Office", "Janitorial", "Medical"]
        
        stock_category_combo = ttk.Combobox(modal, textvariable=stock_category_var, 
                                           values=categories, width=37)
        stock_category_combo.grid(row=2, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Item
        ttk.Label(modal, text="Item:", font=("Arial", 10)).grid(
            row=3, column=0, sticky=tk.W, pady=5, padx=10
        )
        item_var = tk.StringVar(value=item_name or "")
        item_entry = ttk.Entry(modal, textvariable=item_var, width=40)
        item_entry.grid(row=3, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Description
        ttk.Label(modal, text="Description:", font=("Arial", 10)).grid(
            row=4, column=0, sticky=tk.W, pady=5, padx=10
        )
        description_var = tk.StringVar(value=description or "")
        description_entry = ttk.Entry(modal, textvariable=description_var, width=40)
        description_entry.grid(row=4, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Unit
        ttk.Label(modal, text="Unit:", font=("Arial", 10)).grid(
            row=5, column=0, sticky=tk.W, pady=5, padx=10
        )
        unit_var = tk.StringVar(value=unit or "")
        unit_entry = ttk.Entry(modal, textvariable=unit_var, width=40)
        unit_entry.grid(row=5, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Office
        ttk.Label(modal, text="Office:", font=("Arial", 10)).grid(
            row=6, column=0, sticky=tk.W, pady=5, padx=10
        )
        office_var = tk.StringVar(value=office or "")
        office_entry = ttk.Entry(modal, textvariable=office_var, width=40)
        office_entry.grid(row=6, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Receipt Quantity
        ttk.Label(modal, text="Receipt Quantity:", font=("Arial", 10)).grid(
            row=7, column=0, sticky=tk.W, pady=5, padx=10
        )
        receipt_quantity_var = tk.StringVar(value=str(receipt_quantity))
        receipt_quantity_entry = ttk.Entry(modal, textvariable=receipt_quantity_var, width=40)
        receipt_quantity_entry.grid(row=7, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Running Balance
        ttk.Label(modal, text="Running Balance:", font=("Arial", 10)).grid(
            row=8, column=0, sticky=tk.W, pady=5, padx=10
        )
        running_balance_var = tk.StringVar(value=str(running_balance))
        running_balance_entry = ttk.Entry(modal, textvariable=running_balance_var, width=40)
        running_balance_entry.grid(row=8, column=1, pady=5, padx=10, sticky=(tk.W, tk.E))
        
        # Warning label
        warning_label = ttk.Label(modal, 
                                 text="⚠️ Warning: Changing quantities may affect existing requisitions.",
                                 font=("Arial", 9, "italic"), foreground="orange")
        warning_label.grid(row=9, column=0, columnspan=2, pady=10)
        
        # Info label
        total_issued = self.db.get_total_issued_quantity(stock_no)
        info_label = ttk.Label(modal, 
                              text=f"Total Issued from Requisitions: {total_issued}",
                              font=("Arial", 9), foreground="blue")
        info_label.grid(row=10, column=0, columnspan=2, pady=5)
        
        # Button frame
        button_frame = ttk.Frame(modal)
        button_frame.grid(row=11, column=0, columnspan=2, pady=20)
        
        def save_changes():
            """Save the edited inventory item."""
            # Validate input
            new_stock_no = stock_no_var.get().strip()
            new_stock_category = stock_category_var.get().strip()
            new_item = item_var.get().strip()
            new_description = description_var.get().strip()
            new_unit = unit_var.get().strip()
            new_office = office_var.get().strip()
            new_receipt_qty_str = receipt_quantity_var.get().strip()
            new_running_balance_str = running_balance_var.get().strip()
            
            # Check required fields
            if not new_stock_no:
                messagebox.showerror("Error", "Stock No. is required")
                return
            
            if not new_stock_category:
                messagebox.showerror("Error", "Stock Category is required")
                return
            
            if not new_item:
                messagebox.showerror("Error", "Item name is required")
                return
            
            if not new_unit:
                messagebox.showerror("Error", "Unit is required")
                return
            
            # Validate quantities
            try:
                new_receipt_qty = int(new_receipt_qty_str)
                if new_receipt_qty < 0:
                    messagebox.showerror("Error", "Receipt Quantity cannot be negative")
                    return
            except ValueError:
                messagebox.showerror("Error", "Receipt Quantity must be a valid number")
                return
            
            try:
                new_running_balance = int(new_running_balance_str)
                if new_running_balance < 0:
                    messagebox.showerror("Error", "Running Balance cannot be negative")
                    return
            except ValueError:
                messagebox.showerror("Error", "Running Balance must be a valid number")
                return
            
            # Confirm if quantities are being changed
            if new_receipt_qty != receipt_quantity or new_running_balance != running_balance:
                confirm = messagebox.askyesno("Confirm Changes", 
                                             "You are changing the Receipt Quantity or Running Balance.\n"
                                             "This may affect inventory tracking.\n\n"
                                             "Are you sure you want to continue?")
                if not confirm:
                    return
            
            # Update inventory in database
            success = self.db.update_inventory_item(
                old_stock_no=stock_no,
                office=new_office,
                stock_category=new_stock_category,
                new_stock_no=new_stock_no,
                item=new_item,
                description=new_description,
                unit=new_unit,
                receipt_quantity=new_receipt_qty,
                running_balance=new_running_balance
            )
            
            if success:
                messagebox.showinfo("Success", 
                                  f"Inventory item updated successfully!\n\n"
                                  f"Stock No.: {new_stock_no}\n"
                                  f"Item: {new_item}")
                
                # Refresh tables
                self.refresh_inventory()
                self.refresh_requisitions()
                
                # Close modal
                modal.destroy()
            else:
                messagebox.showerror("Error", 
                                   "Failed to update inventory item. Stock number may already exist.")
        
        # Save button
        save_button = ttk.Button(button_frame, text="Save Changes", command=save_changes, width=20)
        save_button.pack(side=tk.LEFT, padx=5)
        
        # Cancel button
        cancel_button = ttk.Button(button_frame, text="Cancel", command=modal.destroy, width=20)
        cancel_button.pack(side=tk.LEFT, padx=5)
        
        # Configure grid weights
        modal.columnconfigure(1, weight=1)


# Keep RequisitionForm class for backward compatibility (if needed)
class RequisitionForm(InventoryApp):
    """Backward compatibility alias."""
    pass
