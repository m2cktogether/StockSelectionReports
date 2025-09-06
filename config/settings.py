"""
Configuration settings for Stock Selection Reports Handler
"""
import json
import os
from pathlib import Path
from typing import Dict, List, Any


class ReportSettings:
    """Main configuration class for report processing"""
    
    def __init__(self, config_file: str = None):
        self.config_file = config_file or "report_settings.json"
        self._load_default_settings()
        self._load_config_file()
    
    def _load_default_settings(self):
        """Load default configuration values"""
        
        # File processing settings
        self.FILE_PROCESSING = {
            "supported_extensions": [".xlsx", ".xls"],
            "max_file_size_mb": 100,
            "encoding": "utf-8",
            "skip_empty_files": True
        }
        
        # Analysis settings
        self.ANALYSIS = {
            "enable_performance_analysis": True,
            "enable_trend_analysis": True,
            "enable_comparison": True,
            "date_format": "%Y%m%d",
            "min_data_points": 5
        }
        
        # Output settings
        self.OUTPUT = {
            "generate_excel_summary": True,
            "generate_csv_export": True,
            "generate_charts": True,
            "output_directory": "output",
            "timestamp_format": "%Y%m%d_%H%M%S"
        }
        
        # Chart settings
        self.CHARTS = {
            "figure_size": (12, 8),
            "dpi": 300,
            "style": "seaborn-v0_8",
            "save_format": "png",
            "enable_interactive": False
        }
        
        # Logging settings
        self.LOGGING = {
            "level": "INFO",
            "log_file": "logs/stock_reports.log",
            "max_log_size_mb": 10,
            "backup_count": 5
        }
        
        # UI settings
        self.UI = {
            "window_title": "Stock Selection Reports Handler",
            "window_size": (800, 600),
            "theme": "default"
        }
    
    def _load_config_file(self):
        """Load settings from config file if it exists"""
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)
                    
                # Update settings with config file values
                for section, values in config_data.items():
                    if hasattr(self, section):
                        current_section = getattr(self, section)
                        if isinstance(current_section, dict):
                            current_section.update(values)
                        else:
                            setattr(self, section, values)
                            
            except Exception as e:
                print(f"Warning: Could not load config file {self.config_file}: {e}")
    
    def save_settings(self):
        """Save current settings to config file"""
        try:
            config_data = {
                "FILE_PROCESSING": self.FILE_PROCESSING,
                "ANALYSIS": self.ANALYSIS,
                "OUTPUT": self.OUTPUT,
                "CHARTS": self.CHARTS,
                "LOGGING": self.LOGGING,
                "UI": self.UI
            }
            
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(config_data, f, indent=2, ensure_ascii=False)
                
        except Exception as e:
            print(f"Warning: Could not save config file {self.config_file}: {e}")
    
    def get_output_directory(self) -> Path:
        """Get the output directory path, creating it if necessary"""
        output_dir = Path(self.OUTPUT["output_directory"])
        output_dir.mkdir(parents=True, exist_ok=True)
        return output_dir
    
    def get_log_directory(self) -> Path:
        """Get the log directory path, creating it if necessary"""
        log_file = Path(self.LOGGING["log_file"])
        log_dir = log_file.parent
        log_dir.mkdir(parents=True, exist_ok=True)
        return log_dir
    
    def validate_settings(self) -> List[str]:
        """Validate current settings and return list of issues"""
        issues = []
        
        # Check file processing settings
        if self.FILE_PROCESSING["max_file_size_mb"] <= 0:
            issues.append("max_file_size_mb must be greater than 0")
        
        # Check analysis settings
        if self.ANALYSIS["min_data_points"] <= 0:
            issues.append("min_data_points must be greater than 0")
        
        # Check chart settings
        if not isinstance(self.CHARTS["figure_size"], (list, tuple)) or len(self.CHARTS["figure_size"]) != 2:
            issues.append("figure_size must be a tuple/list of 2 numbers")
        
        return issues