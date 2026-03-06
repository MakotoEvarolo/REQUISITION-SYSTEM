# Supply Daily Issuance - Project Structure

## Folder Structure

```
Supply Daily Issuance/
├── src/                    # Source code files
│   ├── main.py            # Application entry point
│   ├── gui.py             # GUI module
│   ├── database.py        # Database handler
│   ├── import_csv.py      # CSV import utility
│   └── sample_data.py     # Sample data generator
├── assets/                # Asset files (images, data)
│   ├── RSMI-LOGO.png      # Report logo
│   ├── caap-logo.png      # Application icon
│   ├── Stock-Control.csv # Inventory data
│   └── RSMI OS SAMPLE.xlsx # Sample report template
├── docs/                  # Documentation
│   └── README.md
├── build_exe.spec         # PyInstaller configuration
├── requirements.txt       # Python dependencies
└── run.bat               # Quick run script (Windows)
```

## Running the Application

### Option 1: Using the run script (Windows)
Double-click `run.bat` or run:
```cmd
run.bat
```

### Option 2: Using Python directly
From the project root directory:
```cmd
python -m src.main
```

Or:
```cmd
python src/main.py
```

### Option 3: From the src directory
```cmd
cd src
python main.py
```

## Building Executable

To create a single-file executable:

1. Install PyInstaller:
   ```cmd
   pip install pyinstaller
   ```

2. Build the executable:
   ```cmd
   pyinstaller build_exe.spec
   ```

3. The executable will be in the `dist/` folder:
   ```
   dist/SupplyDailyIssuance.exe
   ```

## Notes

- The application automatically looks for assets in the `assets/` folder
- The database (`inventory.db`) will be created in the same directory as the executable when first run
- All file paths are handled automatically - the code works both in development and when packaged
