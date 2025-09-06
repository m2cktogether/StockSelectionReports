"""
Report Analyzer for analyzing processed XLSX data
"""
import pandas as pd
import numpy as np
from typing import Dict, List, Any, Optional
import logging
from datetime import datetime, timedelta
from collections import defaultdict


class ReportAnalyzer:
    """Analyzes processed report data to extract insights"""
    
    def __init__(self, settings):
        self.settings = settings
        self.logger = logging.getLogger(__name__)
    
    def analyze_reports(self, processed_data: List[Dict[str, Any]]) -> Dict[str, Any]:
        """
        Analyze multiple processed reports and generate insights
        
        Args:
            processed_data: List of processed XLSX data
            
        Returns:
            Dictionary containing analysis results
        """
        try:
            self.logger.info(f"Analyzing {len(processed_data)} report files...")
            
            analysis_results = {
                'files_analyzed': len(processed_data),
                'analysis_timestamp': datetime.now().isoformat(),
                'file_summaries': [],
                'combined_analysis': {},
                'performance_analysis': {},
                'trend_analysis': {},
                'comparison_analysis': {}
            }
            
            # Analyze each file individually
            for data in processed_data:
                file_summary = self._analyze_single_file(data)
                analysis_results['file_summaries'].append(file_summary)
            
            # Combined analysis across all files
            if len(processed_data) > 1:
                analysis_results['combined_analysis'] = self._analyze_combined_data(processed_data)
            
            # Performance analysis
            if self.settings.ANALYSIS['enable_performance_analysis']:
                analysis_results['performance_analysis'] = self._perform_performance_analysis(processed_data)
            
            # Trend analysis
            if self.settings.ANALYSIS['enable_trend_analysis']:
                analysis_results['trend_analysis'] = self._perform_trend_analysis(processed_data)
            
            # Comparison analysis
            if self.settings.ANALYSIS['enable_comparison'] and len(processed_data) > 1:
                analysis_results['comparison_analysis'] = self._perform_comparison_analysis(processed_data)
            
            self.logger.info("Analysis completed successfully")
            return analysis_results
            
        except Exception as e:
            self.logger.error(f"Error during analysis: {e}")
            import traceback
            self.logger.debug(f"Detailed error:\n{traceback.format_exc()}")
            raise
    
    def _analyze_single_file(self, data: Dict[str, Any]) -> Dict[str, Any]:
        """Analyze a single processed file"""
        
        file_analysis = {
            'file_name': data['file_name'],
            'file_path': data['file_path'],
            'file_size': data['file_size'],
            'sheets_count': len(data['sheets_data']),
            'total_rows': sum(sheet['row_count'] for sheet in data['sheets_data'].values()),
            'sheet_analysis': {}
        }
        
        # Analyze each sheet
        for sheet_name, sheet_data in data['sheets_data'].items():
            sheet_analysis = self._analyze_sheet(sheet_data, sheet_name)
            file_analysis['sheet_analysis'][sheet_name] = sheet_analysis
        
        # Extract key insights
        file_analysis['key_insights'] = self._extract_key_insights(data)
        
        return file_analysis
    
    def _analyze_sheet(self, sheet_data: Dict[str, Any], sheet_name: str) -> Dict[str, Any]:
        """Analyze a single sheet"""
        
        df = sheet_data['dataframe']
        analysis = {
            'sheet_name': sheet_name,
            'sheet_type': sheet_data['sheet_type'],
            'dimensions': {'rows': sheet_data['row_count'], 'columns': sheet_data['column_count']},
            'columns': sheet_data['columns'],
            'data_quality': self._assess_data_quality(df),
            'statistical_summary': {}
        }
        
        # Statistical summary for numeric columns
        numeric_cols = df.select_dtypes(include=[np.number]).columns
        if len(numeric_cols) > 0:
            analysis['statistical_summary'] = df[numeric_cols].describe().to_dict()
        
        # Specific analysis based on sheet type
        if sheet_data['sheet_type'] == 'stock_list':
            analysis['stock_analysis'] = self._analyze_stock_list(df)
        elif sheet_data['sheet_type'] == 'theme':
            analysis['theme_analysis'] = self._analyze_theme_data(df)
        
        return analysis
    
    def _assess_data_quality(self, df: pd.DataFrame) -> Dict[str, Any]:
        """Assess data quality of a dataframe"""
        
        total_cells = df.shape[0] * df.shape[1]
        null_cells = df.isnull().sum().sum()
        
        quality = {
            'total_cells': total_cells,
            'null_cells': int(null_cells),
            'null_percentage': float(null_cells / total_cells * 100) if total_cells > 0 else 0,
            'completeness_score': float((total_cells - null_cells) / total_cells * 100) if total_cells > 0 else 0
        }
        
        # Check for duplicate rows
        duplicate_rows = df.duplicated().sum()
        quality['duplicate_rows'] = int(duplicate_rows)
        quality['duplicate_percentage'] = float(duplicate_rows / len(df) * 100) if len(df) > 0 else 0
        
        # Data type consistency
        quality['data_types'] = {col: str(dtype) for col, dtype in df.dtypes.items()}
        
        return quality
    
    def _analyze_stock_list(self, df: pd.DataFrame) -> Dict[str, Any]:
        """Analyze stock list data"""
        
        analysis = {
            'total_stocks': len(df),
            'unique_stocks': df.iloc[:, 0].nunique() if len(df.columns) > 0 else 0
        }
        
        # Analyze price data if available
        price_cols = [col for col in df.columns if any(keyword in col.lower() 
                     for keyword in ['price', '가격', 'close', '종가', 'current', '현재가'])]
        
        if price_cols:
            price_col = price_cols[0]
            price_data = pd.to_numeric(df[price_col], errors='coerce').dropna()
            
            if len(price_data) > 0:
                analysis['price_distribution'] = {
                    'mean': float(price_data.mean()),
                    'median': float(price_data.median()),
                    'std': float(price_data.std()),
                    'min': float(price_data.min()),
                    'max': float(price_data.max()),
                    'quartiles': [float(q) for q in price_data.quantile([0.25, 0.5, 0.75])]
                }
                
                # Price ranges
                analysis['price_ranges'] = {
                    'under_10k': int((price_data < 10000).sum()),
                    '10k_to_50k': int(((price_data >= 10000) & (price_data < 50000)).sum()),
                    '50k_to_100k': int(((price_data >= 50000) & (price_data < 100000)).sum()),
                    'over_100k': int((price_data >= 100000).sum())
                }
        
        # Analyze volume data if available
        volume_cols = [col for col in df.columns if any(keyword in col.lower() 
                      for keyword in ['volume', '거래량', 'trading'])]
        
        if volume_cols:
            volume_col = volume_cols[0]
            volume_data = pd.to_numeric(df[volume_col], errors='coerce').dropna()
            
            if len(volume_data) > 0:
                analysis['volume_distribution'] = {
                    'mean': float(volume_data.mean()),
                    'median': float(volume_data.median()),
                    'total': float(volume_data.sum())
                }
        
        return analysis
    
    def _analyze_theme_data(self, df: pd.DataFrame) -> Dict[str, Any]:
        """Analyze theme/sector data"""
        
        analysis = {
            'total_themes': len(df),
            'theme_distribution': {}
        }
        
        # If there's a theme column, analyze distribution
        theme_cols = [col for col in df.columns if any(keyword in col.lower() 
                     for keyword in ['theme', '테마', 'sector', '섹터', 'industry', '산업'])]
        
        if theme_cols:
            theme_col = theme_cols[0]
            theme_counts = df[theme_col].value_counts().to_dict()
            analysis['theme_distribution'] = {str(k): int(v) for k, v in theme_counts.items()}
        
        return analysis
    
    def _extract_key_insights(self, data: Dict[str, Any]) -> List[str]:
        """Extract key insights from file analysis"""
        
        insights = []
        
        # Basic file insights
        total_stocks = data['summary'].get('estimated_stocks', 0)
        if total_stocks > 0:
            insights.append(f"Total stocks identified: {total_stocks}")
        
        # Sheet insights
        sheet_types = data['summary'].get('sheet_types', [])
        unique_types = list(set(sheet_types))
        if len(unique_types) > 1:
            insights.append(f"Multiple data types found: {', '.join(unique_types)}")
        
        # Look for stock metrics
        for sheet_name, sheet_data in data['sheets_data'].items():
            metrics = sheet_data.get('metrics', {})
            
            if 'price_stats' in metrics:
                avg_price = metrics['price_stats']['mean_price']
                insights.append(f"Average stock price in {sheet_name}: ₩{avg_price:,.0f}")
            
            if 'market_distribution' in metrics:
                markets = metrics['market_distribution']
                insights.append(f"Market distribution: {dict(markets)}")
        
        return insights
    
    def _analyze_combined_data(self, processed_data: List[Dict[str, Any]]) -> Dict[str, Any]:
        """Analyze data across multiple files"""
        
        combined = {
            'total_files': len(processed_data),
            'total_sheets': sum(len(data['sheets_data']) for data in processed_data),
            'total_estimated_stocks': sum(data['summary']['estimated_stocks'] for data in processed_data),
            'file_size_distribution': {},
            'common_patterns': []
        }
        
        # File size distribution
        file_sizes = [data['file_size'] for data in processed_data]
        combined['file_size_distribution'] = {
            'total_size': sum(file_sizes),
            'average_size': np.mean(file_sizes),
            'min_size': min(file_sizes),
            'max_size': max(file_sizes)
        }
        
        # Find common column patterns
        all_columns = []
        for data in processed_data:
            for sheet_data in data['sheets_data'].values():
                all_columns.extend(sheet_data['columns'])
        
        from collections import Counter
        column_frequency = Counter(all_columns)
        common_columns = [col for col, freq in column_frequency.most_common(10)]
        combined['common_columns'] = common_columns
        
        return combined
    
    def _perform_performance_analysis(self, processed_data: List[Dict[str, Any]]) -> Dict[str, Any]:
        """Perform performance analysis across files"""
        
        performance = {
            'enabled': True,
            'metrics': {},
            'trends': {}
        }
        
        # Extract performance metrics if available
        all_price_data = []
        file_dates = []
        
        for data in processed_data:
            # Try to extract date from filename
            date_from_filename = data['metadata'].get('date_from_filename')
            if date_from_filename:
                try:
                    if len(date_from_filename) == 8:  # YYYYMMDD
                        date_obj = datetime.strptime(date_from_filename, '%Y%m%d')
                        file_dates.append((date_obj, data))
                except:
                    pass
            
            # Extract price data
            for sheet_data in data['sheets_data'].values():
                metrics = sheet_data.get('metrics', {})
                if 'price_stats' in metrics:
                    all_price_data.append(metrics['price_stats'])
        
        if all_price_data:
            # Calculate overall price statistics
            mean_prices = [stats['mean_price'] for stats in all_price_data]
            performance['metrics']['overall_average_price'] = np.mean(mean_prices)
            performance['metrics']['price_volatility'] = np.std(mean_prices)
        
        if len(file_dates) > 1:
            # Sort by date and analyze trends
            file_dates.sort(key=lambda x: x[0])
            
            performance['trends']['date_range'] = {
                'start': file_dates[0][0].isoformat(),
                'end': file_dates[-1][0].isoformat(),
                'span_days': (file_dates[-1][0] - file_dates[0][0]).days
            }
            
            # Track stock count trends
            stock_counts = []
            for date_obj, data in file_dates:
                stock_count = data['summary']['estimated_stocks']
                stock_counts.append({
                    'date': date_obj.isoformat(),
                    'stock_count': stock_count
                })
            
            performance['trends']['stock_count_trend'] = stock_counts
        
        return performance
    
    def _perform_trend_analysis(self, processed_data: List[Dict[str, Any]]) -> Dict[str, Any]:
        """Perform trend analysis across time periods"""
        
        trend_analysis = {
            'enabled': True,
            'time_series_data': [],
            'patterns': {},
            'insights': []
        }
        
        # Create time series data if dates are available
        dated_files = []
        for data in processed_data:
            date_str = data['metadata'].get('date_from_filename')
            if date_str:
                try:
                    if len(date_str) == 8:  # YYYYMMDD
                        date_obj = datetime.strptime(date_str, '%Y%m%d')
                        dated_files.append((date_obj, data))
                except:
                    continue
        
        if len(dated_files) >= self.settings.ANALYSIS['min_data_points']:
            dated_files.sort(key=lambda x: x[0])
            
            for date_obj, data in dated_files:
                trend_point = {
                    'date': date_obj.isoformat(),
                    'stock_count': data['summary']['estimated_stocks'],
                    'file_size': data['file_size'],
                    'sheets_count': len(data['sheets_data'])
                }
                trend_analysis['time_series_data'].append(trend_point)
            
            # Calculate patterns
            stock_counts = [point['stock_count'] for point in trend_analysis['time_series_data']]
            
            if len(stock_counts) > 1:
                # Calculate growth rate
                growth_rates = []
                for i in range(1, len(stock_counts)):
                    if stock_counts[i-1] != 0:
                        growth_rate = (stock_counts[i] - stock_counts[i-1]) / stock_counts[i-1] * 100
                        growth_rates.append(growth_rate)
                
                if growth_rates:
                    trend_analysis['patterns']['average_growth_rate'] = np.mean(growth_rates)
                    trend_analysis['patterns']['growth_volatility'] = np.std(growth_rates)
                    
                    if np.mean(growth_rates) > 5:
                        trend_analysis['insights'].append("Stock selection is showing an upward trend")
                    elif np.mean(growth_rates) < -5:
                        trend_analysis['insights'].append("Stock selection is showing a downward trend")
                    else:
                        trend_analysis['insights'].append("Stock selection is relatively stable")
        
        return trend_analysis
    
    def _perform_comparison_analysis(self, processed_data: List[Dict[str, Any]]) -> Dict[str, Any]:
        """Compare multiple files to identify similarities and differences"""
        
        comparison = {
            'enabled': True,
            'file_comparisons': [],
            'similarity_analysis': {},
            'differences': {}
        }
        
        # Compare files pairwise
        for i, data1 in enumerate(processed_data):
            for j, data2 in enumerate(processed_data[i+1:], i+1):
                similarity = self._calculate_file_similarity(data1, data2)
                comparison['file_comparisons'].append({
                    'file1': data1['file_name'],
                    'file2': data2['file_name'],
                    'similarity_score': similarity['score'],
                    'common_columns': similarity['common_columns'],
                    'size_difference': abs(data1['file_size'] - data2['file_size'])
                })
        
        # Overall similarity analysis
        if comparison['file_comparisons']:
            similarity_scores = [comp['similarity_score'] for comp in comparison['file_comparisons']]
            comparison['similarity_analysis'] = {
                'average_similarity': np.mean(similarity_scores),
                'max_similarity': max(similarity_scores),
                'min_similarity': min(similarity_scores)
            }
        
        return comparison
    
    def _calculate_file_similarity(self, data1: Dict[str, Any], data2: Dict[str, Any]) -> Dict[str, Any]:
        """Calculate similarity between two files"""
        
        # Get all columns from both files
        columns1 = set()
        columns2 = set()
        
        for sheet_data in data1['sheets_data'].values():
            columns1.update(sheet_data['columns'])
        
        for sheet_data in data2['sheets_data'].values():
            columns2.update(sheet_data['columns'])
        
        # Calculate Jaccard similarity
        common_columns = columns1.intersection(columns2)
        total_columns = columns1.union(columns2)
        
        similarity_score = len(common_columns) / len(total_columns) if total_columns else 0
        
        return {
            'score': similarity_score,
            'common_columns': list(common_columns),
            'unique_to_file1': list(columns1 - columns2),
            'unique_to_file2': list(columns2 - columns1)
        }