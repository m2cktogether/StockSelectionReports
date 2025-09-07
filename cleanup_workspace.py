#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Workspace Cleanup Script
Removes old files and organizes the project structure
"""

import os
import shutil
import glob
from datetime import datetime

def cleanup_workspace():
    """Clean up the workspace by removing old files and organizing structure"""
    
    print("Starting Workspace Cleanup")
    print("=" * 50)
    
    # Files to keep (essential files)
    keep_files = {
        # Final production files
        'final_comprehensive_stockselectionanalysis_complete_20250907_203515.xlsx',
        'final_comprehensive_with_all_requirements.py',
        
        # Core project files
        'README.md',
        'pyproject.toml',
        '.gitignore',
        'main.py',
        'launcher.py',
        'run.bat',
        'report_settings.json',
        
        # This cleanup script
        'cleanup_workspace.py'
    }
    
    # Directories to keep
    keep_dirs = {
        '.git', '.claude', '__pycache__',
        'config', 'data', 'generators', 'processors', 
        'analyzers', 'ui', 'utils', 'tests', 'logs'
    }
    
    removed_count = 0
    
    # Get all files in current directory
    all_files = [f for f in os.listdir('.') if os.path.isfile(f)]
    
    print("Files to remove:")
    
    # Remove old Excel files (keep only the final one)
    excel_files = [f for f in all_files if f.endswith('.xlsx')]
    for file in excel_files:
        if file not in keep_files:
            print(f"  ❌ {file}")
            try:
                os.remove(file)
                removed_count += 1
            except Exception as e:
                print(f"    Error removing {file}: {e}")
    
    # Remove old Python scripts (keep only essential ones)
    python_files = [f for f in all_files if f.endswith('.py')]
    for file in python_files:
        if file not in keep_files:
            # Check if it's a development/testing file
            if any(keyword in file.lower() for keyword in [
                'enhanced_', 'comprehensive_', 'consolidator', 'timing_', 
                'stock_', 'add_ma_', 'inspect_', 'analyze_', 'examine_',
                'custom_', 'improved_', 'simple_', 'clean_', 'proper_'
            ]):
                print(f"  Removing: {file}")
                try:
                    os.remove(file)
                    removed_count += 1
                except Exception as e:
                    print(f"    Error removing {file}: {e}")
    
    # Remove log files (keep directory)
    log_files = [f for f in all_files if f.endswith('.log')]
    for file in log_files:
        print(f"  ❌ {file}")
        try:
            os.remove(file)
            removed_count += 1
        except Exception as e:
            print(f"    Error removing {file}: {e}")
    
    # Remove temp files
    temp_files = [f for f in all_files if f.startswith('~$') or f.endswith('.tmp')]
    for file in temp_files:
        print(f"  ❌ {file}")
        try:
            os.remove(file)
            removed_count += 1
        except Exception as e:
            print(f"    Error removing {file}: {e}")
    
    print(f"\nCleanup completed!")
    print(f"   Removed {removed_count} files")
    
    # Show what's remaining
    print(f"\nRemaining files:")
    remaining_files = [f for f in os.listdir('.') if os.path.isfile(f)]
    for file in sorted(remaining_files):
        print(f"  {file}")
    
    print(f"\nDirectories:")
    dirs = [d for d in os.listdir('.') if os.path.isdir(d)]
    for dir_name in sorted(dirs):
        print(f"  {dir_name}/")
    
    return removed_count

if __name__ == "__main__":
    removed = cleanup_workspace()
    print(f"\nWorkspace cleanup complete! Removed {removed} unnecessary files.")