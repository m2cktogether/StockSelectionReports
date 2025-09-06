"""
Report Processing Dialog for selecting and configuring XLSX file processing
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from typing import List, Dict, Any
import os


class ReportProcessingDialog:
    """Dialog for configuring report processing options"""
    
    def __init__(self, settings):
        self.settings = settings
        self.selected_files = []
        self.processing_options = {}
        self.result = False
        
    def show(self) -> bool:
        """Show the dialog and return True if user confirmed, False if cancelled"""
        self.root = tk.Tk()
        self.root.title(self.settings.UI["window_title"])
        self.root.geometry(f"{self.settings.UI['window_size'][0]}x{self.settings.UI['window_size'][1]}")
        self.root.resizable(True, True)
        
        # Center the window
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth() // 2) - (self.root.winfo_width() // 2)
        y = (self.root.winfo_screenheight() // 2) - (self.root.winfo_height() // 2)
        self.root.geometry(f"+{x}+{y}")
        
        self._create_widgets()
        
        # Set up key bindings
        self.root.bind('<Return>', lambda e: self._on_ok())
        self.root.bind('<Escape>', lambda e: self._on_cancel())
        
        self.root.mainloop()
        return self.result
    
    def _create_widgets(self):
        """Create and layout all widgets"""
        
        # Main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        # Title
        title_label = ttk.Label(main_frame, text="Stock Selection Reports Handler", 
                               font=('Arial', 14, 'bold'))
        title_label.grid(row=0, column=0, columnspan=2, pady=(0, 20))
        
        # File selection section
        file_frame = ttk.LabelFrame(main_frame, text="Select XLSX Files", padding="10")
        file_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))
        file_frame.columnconfigure(0, weight=1)
        
        # File listbox with scrollbar
        listbox_frame = ttk.Frame(file_frame)
        listbox_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))
        listbox_frame.columnconfigure(0, weight=1)
        listbox_frame.rowconfigure(0, weight=1)
        
        self.file_listbox = tk.Listbox(listbox_frame, height=8, selectmode=tk.EXTENDED)
        scrollbar = ttk.Scrollbar(listbox_frame, orient=tk.VERTICAL, command=self.file_listbox.yview)
        self.file_listbox.configure(yscrollcommand=scrollbar.set)
        
        self.file_listbox.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        # File selection buttons
        button_frame = ttk.Frame(file_frame)
        button_frame.grid(row=1, column=0, columnspan=2, pady=(0, 10))
        
        ttk.Button(button_frame, text="Add Files", command=self._add_files).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(button_frame, text="Add Directory", command=self._add_directory).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Remove Selected", command=self._remove_selected).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="Clear All", command=self._clear_all).pack(side=tk.LEFT, padx=(5, 0))
        
        # Processing options section
        options_frame = ttk.LabelFrame(main_frame, text="Processing Options", padding="10")
        options_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        options_frame.columnconfigure(1, weight=1)
        
        row = 0
        
        # Analysis options
        self.enable_performance_var = tk.BooleanVar(value=self.settings.ANALYSIS["enable_performance_analysis"])
        ttk.Checkbutton(options_frame, text="Performance Analysis", 
                       variable=self.enable_performance_var).grid(row=row, column=0, sticky=tk.W, pady=2)
        
        self.enable_trend_var = tk.BooleanVar(value=self.settings.ANALYSIS["enable_trend_analysis"])
        ttk.Checkbutton(options_frame, text="Trend Analysis", 
                       variable=self.enable_trend_var).grid(row=row, column=1, sticky=tk.W, pady=2)
        row += 1
        
        self.enable_comparison_var = tk.BooleanVar(value=self.settings.ANALYSIS["enable_comparison"])
        ttk.Checkbutton(options_frame, text="Comparison Analysis", 
                       variable=self.enable_comparison_var).grid(row=row, column=0, sticky=tk.W, pady=2)
        
        # Output options
        self.generate_charts_var = tk.BooleanVar(value=self.settings.OUTPUT["generate_charts"])
        ttk.Checkbutton(options_frame, text="Generate Charts", 
                       variable=self.generate_charts_var).grid(row=row, column=1, sticky=tk.W, pady=2)
        row += 1
        
        self.generate_excel_var = tk.BooleanVar(value=self.settings.OUTPUT["generate_excel_summary"])
        ttk.Checkbutton(options_frame, text="Excel Summary", 
                       variable=self.generate_excel_var).grid(row=row, column=0, sticky=tk.W, pady=2)
        
        self.generate_csv_var = tk.BooleanVar(value=self.settings.OUTPUT["generate_csv_export"])
        ttk.Checkbutton(options_frame, text="CSV Export", 
                       variable=self.generate_csv_var).grid(row=row, column=1, sticky=tk.W, pady=2)
        row += 1
        
        # Output directory
        ttk.Label(options_frame, text="Output Directory:").grid(row=row, column=0, sticky=tk.W, pady=(10, 2))
        
        dir_frame = ttk.Frame(options_frame)
        dir_frame.grid(row=row+1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        dir_frame.columnconfigure(0, weight=1)
        
        self.output_dir_var = tk.StringVar(value=self.settings.OUTPUT["output_directory"])
        self.output_dir_entry = ttk.Entry(dir_frame, textvariable=self.output_dir_var)
        self.output_dir_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5))
        
        ttk.Button(dir_frame, text="Browse", command=self._browse_output_dir).grid(row=0, column=1)
        
        # Status label
        self.status_var = tk.StringVar(value="Ready to process files")
        status_label = ttk.Label(main_frame, textvariable=self.status_var, foreground="blue")
        status_label.grid(row=3, column=0, columnspan=2, pady=(10, 0))
        
        # Buttons
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=4, column=0, columnspan=2, pady=(20, 0))
        
        ttk.Button(button_frame, text="Process Files", command=self._on_ok).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text="Cancel", command=self._on_cancel).pack(side=tk.LEFT)
        
        # Set initial focus
        self.file_listbox.focus()
    
    def _add_files(self):
        """Add individual XLSX files"""
        filetypes = [
            ("Excel files", "*.xlsx *.xls"),
            ("XLSX files", "*.xlsx"),
            ("XLS files", "*.xls"),
            ("All files", "*.*")
        ]
        
        files = filedialog.askopenfilenames(
            title="Select XLSX Files",
            filetypes=filetypes
        )
        
        for file_path in files:
            if file_path not in self.selected_files:
                self.selected_files.append(file_path)
                self.file_listbox.insert(tk.END, os.path.basename(file_path))
        
        self._update_status()
    
    def _add_directory(self):
        """Add all XLSX files from a directory"""
        directory = filedialog.askdirectory(title="Select Directory with XLSX Files")
        if directory:
            xlsx_files = []
            for ext in self.settings.FILE_PROCESSING["supported_extensions"]:
                xlsx_files.extend(Path(directory).glob(f"*{ext}"))
            
            added_count = 0
            for file_path in xlsx_files:
                file_str = str(file_path)
                if file_str not in self.selected_files:
                    self.selected_files.append(file_str)
                    self.file_listbox.insert(tk.END, file_path.name)
                    added_count += 1
            
            if added_count > 0:
                messagebox.showinfo("Files Added", f"Added {added_count} XLSX files from directory.")
            else:
                messagebox.showinfo("No Files", "No new XLSX files found in the selected directory.")
        
        self._update_status()
    
    def _remove_selected(self):
        """Remove selected files from the list"""
        selected_indices = self.file_listbox.curselection()
        if selected_indices:
            # Remove in reverse order to maintain indices
            for index in reversed(selected_indices):
                del self.selected_files[index]
                self.file_listbox.delete(index)
            self._update_status()
    
    def _clear_all(self):
        """Clear all selected files"""
        self.selected_files.clear()
        self.file_listbox.delete(0, tk.END)
        self._update_status()
    
    def _browse_output_dir(self):
        """Browse for output directory"""
        directory = filedialog.askdirectory(title="Select Output Directory")
        if directory:
            self.output_dir_var.set(directory)
    
    def _update_status(self):
        """Update status label"""
        file_count = len(self.selected_files)
        if file_count == 0:
            self.status_var.set("No files selected")
        elif file_count == 1:
            self.status_var.set("1 file selected")
        else:
            self.status_var.set(f"{file_count} files selected")
    
    def _on_ok(self):
        """Handle OK button click"""
        if not self.selected_files:
            messagebox.showwarning("No Files", "Please select at least one XLSX file to process.")
            return
        
        # Validate files exist
        missing_files = [f for f in self.selected_files if not os.path.exists(f)]
        if missing_files:
            messagebox.showerror("Missing Files", 
                               f"The following files no longer exist:\n" + 
                               "\n".join([os.path.basename(f) for f in missing_files]))
            return
        
        # Update settings with dialog values
        self.settings.ANALYSIS["enable_performance_analysis"] = self.enable_performance_var.get()
        self.settings.ANALYSIS["enable_trend_analysis"] = self.enable_trend_var.get()
        self.settings.ANALYSIS["enable_comparison"] = self.enable_comparison_var.get()
        self.settings.OUTPUT["generate_charts"] = self.generate_charts_var.get()
        self.settings.OUTPUT["generate_excel_summary"] = self.generate_excel_var.get()
        self.settings.OUTPUT["generate_csv_export"] = self.generate_csv_var.get()
        self.settings.OUTPUT["output_directory"] = self.output_dir_var.get()
        
        self.result = True
        self.root.destroy()
    
    def _on_cancel(self):
        """Handle Cancel button click"""
        self.result = False
        self.root.destroy()
    
    def get_selected_files(self) -> List[str]:
        """Get the list of selected files"""
        return self.selected_files.copy()
    
    def get_processing_options(self) -> Dict[str, Any]:
        """Get the processing options"""
        return {
            "enable_performance_analysis": self.enable_performance_var.get(),
            "enable_trend_analysis": self.enable_trend_var.get(),
            "enable_comparison": self.enable_comparison_var.get(),
            "generate_charts": self.generate_charts_var.get(),
            "generate_excel_summary": self.generate_excel_var.get(),
            "generate_csv_export": self.generate_csv_var.get(),
            "output_directory": self.output_dir_var.get()
        }