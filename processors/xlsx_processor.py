"""
XLSX File Processor for handling Stock Selection output files
"""
import pandas as pd
import numpy as np
from pathlib import Path
import logging
from typing import Dict, Any, Optional, List
import openpyxl
from openpyxl import load_workbook


class XLSXProcessor:
    """Processes XLSX files from Stock Selection system"""
    
    def __init__(self, settings):
        self.settings = settings
        self.logger = logging.getLogger(__name__)
    
    def process_xlsx(self, file_path: str) -> Optional[Dict[str, Any]]:
        """
        Process a single XLSX file and extract relevant data
        
        Args:
            file_path: Path to the XLSX file
            
        Returns:
            Dictionary containing processed data or None if failed
        """
        try:
            file_path = Path(file_path)
            
            # Validate file
            if not self._validate_file(file_path):
                return None
            
            # Load the workbook
            workbook = load_workbook(file_path, read_only=True, data_only=True)
            
            # Extract data from all sheets
            sheets_data = {}
            for sheet_name in workbook.sheetnames:
                try:
                    sheet_data = pd.read_excel(file_path, sheet_name=sheet_name)
                    if not sheet_data.empty:
                        sheets_data[sheet_name] = self._process_sheet_data(sheet_data, sheet_name)
                    self.logger.debug(f"Processed sheet '{sheet_name}' with {len(sheet_data)} rows")
                except Exception as e:
                    self.logger.warning(f"Failed to process sheet '{sheet_name}': {e}")
                    continue
            
            workbook.close()
            
            if not sheets_data:
                self.logger.warning(f"No valid data found in {file_path.name}")
                return None
            
            # Create processed data structure
            processed_data = {
                'file_path': str(file_path),
                'file_name': file_path.name,
                'file_size': file_path.stat().st_size,
                'sheets_data': sheets_data,
                'summary': self._create_file_summary(sheets_data),
                'metadata': self._extract_metadata(file_path, sheets_data)
            }
            
            self.logger.info(f"Successfully processed {file_path.name}: {len(sheets_data)} sheets")
            return processed_data
            
        except Exception as e:
            self.logger.error(f"Error processing {file_path}: {e}")
            import traceback
            self.logger.debug(f"Detailed error:\n{traceback.format_exc()}")
            return None
    
    def _validate_file(self, file_path: Path) -> bool:
        """Validate the XLSX file"""
        
        # Check if file exists
        if not file_path.exists():
            self.logger.error(f"File does not exist: {file_path}")
            return False
        
        # Check file extension
        if file_path.suffix.lower() not in self.settings.FILE_PROCESSING["supported_extensions"]:
            self.logger.error(f"Unsupported file extension: {file_path.suffix}")
            return False
        
        # Check file size
        max_size = self.settings.FILE_PROCESSING["max_file_size_mb"] * 1024 * 1024
        if file_path.stat().st_size > max_size:
            self.logger.error(f"File too large: {file_path.stat().st_size} bytes")
            return False
        
        # Check if file can be opened
        try:
            workbook = load_workbook(file_path, read_only=True)
            workbook.close()
        except Exception as e:
            self.logger.error(f"Cannot open as Excel file: {e}")
            return False
        
        return True
    
    def _process_sheet_data(self, df: pd.DataFrame, sheet_name: str) -> Dict[str, Any]:
        """Process data from a single sheet"""
        
        # Clean the dataframe
        df = self._clean_dataframe(df)
        
        # Identify columns
        column_info = self._analyze_columns(df)
        
        # Extract key metrics if this looks like stock data
        metrics = self._extract_stock_metrics(df) if self._is_stock_data_sheet(df, sheet_name) else {}
        
        return {
            'dataframe': df,
            'row_count': len(df),
            'column_count': len(df.columns),
            'columns': list(df.columns),
            'column_info': column_info,
            'metrics': metrics,
            'sheet_type': self._identify_sheet_type(df, sheet_name)
        }
    
    def _clean_dataframe(self, df: pd.DataFrame) -> pd.DataFrame:
        """Clean and prepare dataframe"""
        
        # Remove completely empty rows and columns
        df = df.dropna(how='all').dropna(axis=1, how='all')
        
        # Strip whitespace from string columns
        string_columns = df.select_dtypes(include=['object']).columns
        for col in string_columns:
            df[col] = df[col].astype(str).str.strip()
            # Replace 'nan' string with actual NaN
            df[col] = df[col].replace('nan', np.nan)
        
        # Reset index
        df = df.reset_index(drop=True)
        
        return df
    
    def _analyze_columns(self, df: pd.DataFrame) -> Dict[str, Dict[str, Any]]:
        """Analyze columns and return information about each"""
        column_info = {}
        
        for col in df.columns:
            col_data = df[col].dropna()
            
            info = {
                'data_type': str(df[col].dtype),
                'non_null_count': len(col_data),
                'null_count': len(df[col]) - len(col_data),
                'unique_count': col_data.nunique() if len(col_data) > 0 else 0
            }
            
            # Additional analysis for numeric columns
            if pd.api.types.is_numeric_dtype(df[col]):
                if len(col_data) > 0:
                    info.update({
                        'min': float(col_data.min()),
                        'max': float(col_data.max()),
                        'mean': float(col_data.mean()),
                        'std': float(col_data.std()) if len(col_data) > 1 else 0.0
                    })
            
            # Check if column looks like stock codes
            if self._looks_like_stock_codes(col_data):
                info['is_stock_codes'] = True
            
            # Check if column looks like dates
            if self._looks_like_dates(col_data):
                info['is_dates'] = True
            
            column_info[col] = info
        
        return column_info
    
    def _is_stock_data_sheet(self, df: pd.DataFrame, sheet_name: str) -> bool:
        """Determine if this sheet contains stock data"""
        
        # Check sheet name
        stock_keywords = ['stock', 'selected', 'success', '종목', '선정']
        if any(keyword in sheet_name.lower() for keyword in stock_keywords):
            return True
        
        # Check for stock-related columns
        stock_columns = ['code', 'name', 'price', '종목코드', '종목명', '가격']
        columns_lower = [col.lower() for col in df.columns]
        
        stock_col_count = sum(1 for col in stock_columns if any(col in c for c in columns_lower))
        
        return stock_col_count >= 2
    
    def _identify_sheet_type(self, df: pd.DataFrame, sheet_name: str) -> str:
        """Identify the type of sheet based on content and name"""
        
        name_lower = sheet_name.lower()
        
        if any(keyword in name_lower for keyword in ['summary', '요약', '종합']):
            return 'summary'
        elif any(keyword in name_lower for keyword in ['theme', '테마', '섹터']):
            return 'theme'
        elif any(keyword in name_lower for keyword in ['selected', '선정', 'success', '성공']):
            return 'stock_list'
        elif any(keyword in name_lower for keyword in ['chart', '차트', 'technical']):
            return 'technical'
        else:
            return 'data'
    
    def _extract_stock_metrics(self, df: pd.DataFrame) -> Dict[str, Any]:
        """Extract key metrics from stock data"""
        
        metrics = {}
        
        try:
            # Count total stocks
            metrics['total_stocks'] = len(df)
            
            # Find price-related columns
            price_cols = [col for col in df.columns if any(keyword in col.lower() 
                         for keyword in ['price', '가격', 'close', '종가', 'current', '현재가'])]
            
            if price_cols:
                price_col = price_cols[0]
                price_data = pd.to_numeric(df[price_col], errors='coerce').dropna()
                
                if len(price_data) > 0:
                    metrics['price_stats'] = {
                        'mean_price': float(price_data.mean()),
                        'median_price': float(price_data.median()),
                        'min_price': float(price_data.min()),
                        'max_price': float(price_data.max()),
                        'price_std': float(price_data.std()) if len(price_data) > 1 else 0.0
                    }
            
            # Find volume-related columns
            volume_cols = [col for col in df.columns if any(keyword in col.lower() 
                          for keyword in ['volume', '거래량', 'trading'])]
            
            if volume_cols:
                volume_col = volume_cols[0]
                volume_data = pd.to_numeric(df[volume_col], errors='coerce').dropna()
                
                if len(volume_data) > 0:
                    metrics['volume_stats'] = {
                        'mean_volume': float(volume_data.mean()),
                        'median_volume': float(volume_data.median()),
                        'total_volume': float(volume_data.sum())
                    }
            
            # Count by market if market column exists
            market_cols = [col for col in df.columns if any(keyword in col.lower() 
                          for keyword in ['market', '시장', 'kospi', 'kosdaq'])]
            
            if market_cols:
                market_col = market_cols[0]
                market_counts = df[market_col].value_counts().to_dict()
                metrics['market_distribution'] = market_counts
            
        except Exception as e:
            self.logger.warning(f"Error extracting stock metrics: {e}")
        
        return metrics
    
    def _create_file_summary(self, sheets_data: Dict[str, Any]) -> Dict[str, Any]:
        """Create a summary of the entire file"""
        
        total_rows = sum(sheet['row_count'] for sheet in sheets_data.values())
        total_stocks = 0
        
        # Count stocks from stock data sheets
        for sheet_name, sheet_data in sheets_data.items():
            if sheet_data['sheet_type'] in ['stock_list', 'data'] and self._is_stock_data_sheet(sheet_data['dataframe'], sheet_name):
                total_stocks += sheet_data['row_count']
        
        return {
            'total_sheets': len(sheets_data),
            'total_rows': total_rows,
            'estimated_stocks': total_stocks,
            'sheet_types': [sheet['sheet_type'] for sheet in sheets_data.values()],
            'has_stock_data': any(sheet['sheet_type'] in ['stock_list', 'data'] for sheet in sheets_data.values())
        }
    
    def _extract_metadata(self, file_path: Path, sheets_data: Dict[str, Any]) -> Dict[str, Any]:
        """Extract metadata from file path and content"""
        
        metadata = {
            'file_stem': file_path.stem,
            'creation_time': file_path.stat().st_ctime,
            'modification_time': file_path.stat().st_mtime
        }
        
        # Try to extract date from filename
        import re
        date_patterns = [
            r'(\d{8})',  # YYYYMMDD
            r'(\d{4})(\d{2})(\d{2})',  # YYYY MM DD
            r'(\d{2})(\d{2})(\d{2})'   # YY MM DD
        ]
        
        for pattern in date_patterns:
            match = re.search(pattern, file_path.stem)
            if match:
                metadata['date_from_filename'] = match.group(0)
                break
        
        return metadata
    
    def _looks_like_stock_codes(self, series: pd.Series) -> bool:
        """Check if a series looks like stock codes"""
        if len(series) == 0:
            return False
        
        # Convert to string and check patterns
        str_series = series.astype(str).str.strip()
        
        # Korean stock codes are typically 6 digits
        six_digit_pattern = str_series.str.match(r'^\d{6}$')
        if six_digit_pattern.sum() > len(series) * 0.8:  # 80% match
            return True
        
        return False
    
    def _looks_like_dates(self, series: pd.Series) -> bool:
        """Check if a series looks like dates"""
        if len(series) == 0:
            return False
        
        try:
            # Try to convert to datetime
            pd.to_datetime(series, errors='raise')
            return True
        except:
            return False