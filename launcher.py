"""
Launcher script for Stock Selection Reports Handler
Alternative entry point with enhanced error handling
"""
import sys
import os
from pathlib import Path

# Add current directory to Python path
current_dir = Path(__file__).parent
sys.path.insert(0, str(current_dir))

def check_dependencies():
    """Check if all required dependencies are installed"""
    missing_deps = []
    
    try:
        import pandas
    except ImportError:
        missing_deps.append('pandas')
    
    try:
        import numpy
    except ImportError:
        missing_deps.append('numpy')
    
    try:
        import openpyxl
    except ImportError:
        missing_deps.append('openpyxl')
    
    try:
        import tkinter
    except ImportError:
        missing_deps.append('tkinter')
    
    # Optional dependencies
    optional_missing = []
    
    try:
        import matplotlib
    except ImportError:
        optional_missing.append('matplotlib')
    
    try:
        import seaborn
    except ImportError:
        optional_missing.append('seaborn')
    
    if missing_deps:
        print("ERROR: Missing required dependencies:")
        for dep in missing_deps:
            print(f"  - {dep}")
        print("\nPlease install missing dependencies with:")
        print(f"  pip install {' '.join(missing_deps)}")
        return False
    
    if optional_missing:
        print("WARNING: Missing optional dependencies (charts will be disabled):")
        for dep in optional_missing:
            print(f"  - {dep}")
        print(f"To enable charts: pip install {' '.join(optional_missing)}")
    
    return True

def main():
    """Main launcher function"""
    print("Stock Selection Reports Handler")
    print("=" * 40)
    
    # Check dependencies
    if not check_dependencies():
        input("\nPress Enter to exit...")
        return 1
    
    print("All dependencies OK!")
    print("\nStarting application...")
    
    try:
        # Import and run main application
        from main import main as app_main
        app_main()
        return 0
        
    except ImportError as e:
        print(f"\nERROR: Cannot import main application: {e}")
        print("Please ensure all files are in the correct location.")
        input("\nPress Enter to exit...")
        return 1
        
    except Exception as e:
        print(f"\nERROR: Application error: {e}")
        import traceback
        print("Detailed error:")
        traceback.print_exc()
        input("\nPress Enter to exit...")
        return 1

if __name__ == "__main__":
    sys.exit(main())