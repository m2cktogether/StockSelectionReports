"""
Stock Selection Reports Handler
Processes XLSX output files from the Stock Selection System
"""
import logging
import os
import sys
from pathlib import Path
import tkinter as tk
from tkinter import messagebox, filedialog

from config.settings import ReportSettings
from ui.report_dialog import ReportProcessingDialog
from processors.xlsx_processor import XLSXProcessor
from analyzers.report_analyzer import ReportAnalyzer
from generators.summary_generator import SummaryGenerator

def main():
    """Main entry point for the Stock Selection Reports Handler"""
    
    # Initialize settings
    settings = ReportSettings()
    
    # Setup logging
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler('stock_reports.log'),
            logging.StreamHandler()
        ]
    )
    
    logging.info("======= Stock Selection Reports Handler =======")
    logging.info("Starting XLSX report processing application...")
    
    try:
        # Show processing dialog
        dialog = ReportProcessingDialog(settings)
        if not dialog.show():
            print("Application cancelled by user.")
            return
        
        # Get selected XLSX files
        xlsx_files = dialog.get_selected_files()
        if not xlsx_files:
            messagebox.showwarning("No Files", "No XLSX files selected for processing.")
            return
        
        logging.info(f"Processing {len(xlsx_files)} XLSX files...")
        
        # Initialize processors
        processor = XLSXProcessor(settings)
        analyzer = ReportAnalyzer(settings)
        generator = SummaryGenerator(settings)
        
        # Process each XLSX file
        processed_data = []
        for xlsx_file in xlsx_files:
            logging.info(f"Processing: {xlsx_file}")
            
            # Load and process XLSX
            data = processor.process_xlsx(xlsx_file)
            if data is not None:
                processed_data.append({
                    'file': xlsx_file,
                    'data': data,
                    'filename': os.path.basename(xlsx_file)
                })
                logging.info(f"✅ Successfully processed: {os.path.basename(xlsx_file)}")
            else:
                logging.warning(f"⚠️ Failed to process: {os.path.basename(xlsx_file)}")
        
        if not processed_data:
            messagebox.showerror("Processing Error", "No files were successfully processed.")
            return
        
        # Analyze processed data
        logging.info("Analyzing processed data...")
        analysis_results = analyzer.analyze_reports(processed_data)
        
        # Generate summary reports
        logging.info("Generating summary reports...")
        summary_files = generator.generate_summaries(analysis_results)
        
        # Show completion message
        completion_msg = (
            f"Report processing completed successfully!\n\n"
            f"📊 Processed files: {len(processed_data)}\n"
            f"📋 Summary reports: {len(summary_files)}\n\n"
            f"Generated files:\n"
        )
        
        for file_type, file_path in summary_files.items():
            completion_msg += f"• {file_type}: {os.path.basename(file_path)}\n"
        
        messagebox.showinfo("Processing Complete", completion_msg)
        logging.info("✅ Report processing completed successfully")
        
    except Exception as e:
        error_msg = f"Error during report processing: {str(e)}"
        logging.error(error_msg)
        import traceback
        logging.error(f"Detailed error:\n{traceback.format_exc()}")
        messagebox.showerror("Error", error_msg)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        import traceback
        error_msg = traceback.format_exc()
        print(f"Application error:\n{error_msg}")
        
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Application Error", f"An error occurred:\n\n{str(e)}")
        except:
            pass