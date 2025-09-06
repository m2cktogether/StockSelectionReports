"""
Summary Generator for creating consolidated reports from analyzed data
"""
import pandas as pd
import numpy as np
from pathlib import Path
import logging
from typing import Dict, List, Any, Optional
from datetime import datetime
import json

try:
    import matplotlib
    matplotlib.use('Agg')  # Use non-interactive backend
    import matplotlib.pyplot as plt
    import seaborn as sns
    PLOTTING_AVAILABLE = True
except ImportError:
    PLOTTING_AVAILABLE = False


class SummaryGenerator:
    """Generates summary reports from analyzed data"""
    
    def __init__(self, settings):
        self.settings = settings
        self.logger = logging.getLogger(__name__)
        self.output_dir = self.settings.get_output_directory()
        
        if PLOTTING_AVAILABLE and 'style' in self.settings.CHARTS:
            try:
                plt.style.use(self.settings.CHARTS['style'])
            except:
                self.logger.warning("Could not set chart style, using default")
    
    def generate_summaries(self, analysis_results: Dict[str, Any]) -> Dict[str, str]:
        """
        Generate all summary reports
        
        Args:
            analysis_results: Results from ReportAnalyzer
            
        Returns:
            Dictionary mapping report type to file path
        """
        try:
            timestamp = datetime.now().strftime(self.settings.OUTPUT["timestamp_format"])
            generated_files = {}
            
            # Generate Excel summary
            if self.settings.OUTPUT["generate_excel_summary"]:
                excel_file = self._generate_excel_summary(analysis_results, timestamp)
                if excel_file:
                    generated_files['excel_summary'] = excel_file
            
            # Generate CSV export
            if self.settings.OUTPUT["generate_csv_export"]:
                csv_files = self._generate_csv_exports(analysis_results, timestamp)
                generated_files.update(csv_files)
            
            # Generate charts
            if self.settings.OUTPUT["generate_charts"] and PLOTTING_AVAILABLE:
                chart_files = self._generate_charts(analysis_results, timestamp)
                generated_files.update(chart_files)
            
            # Generate JSON report
            json_file = self._generate_json_summary(analysis_results, timestamp)
            if json_file:
                generated_files['json_summary'] = json_file
            
            self.logger.info(f"Generated {len(generated_files)} summary files")
            return generated_files
            
        except Exception as e:
            self.logger.error(f"Error generating summaries: {e}")
            import traceback
            self.logger.debug(f"Detailed error:\n{traceback.format_exc()}")
            raise
    
    def _generate_excel_summary(self, analysis_results: Dict[str, Any], timestamp: str) -> Optional[str]:
        """Generate comprehensive Excel summary report"""
        
        try:
            filename = f"stock_reports_summary_{timestamp}.xlsx"
            filepath = self.output_dir / filename
            
            with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
                
                # Overview sheet
                overview_data = self._create_overview_data(analysis_results)
                overview_df = pd.DataFrame(overview_data)
                overview_df.to_excel(writer, sheet_name='Overview', index=False)
                
                # File summaries sheet
                if analysis_results['file_summaries']:
                    file_summary_data = self._create_file_summary_data(analysis_results['file_summaries'])
                    file_df = pd.DataFrame(file_summary_data)
                    file_df.to_excel(writer, sheet_name='File_Summaries', index=False)
                
                # Combined stock data sheet
                stock_data = self._extract_combined_stock_data(analysis_results)
                if not stock_data.empty:
                    stock_data.to_excel(writer, sheet_name='Combined_Stocks', index=False)
                
                # Performance analysis sheet
                if analysis_results.get('performance_analysis', {}).get('enabled'):
                    perf_data = self._create_performance_data(analysis_results['performance_analysis'])
                    if perf_data:
                        perf_df = pd.DataFrame(perf_data)
                        perf_df.to_excel(writer, sheet_name='Performance', index=False)
                
                # Trend analysis sheet
                if analysis_results.get('trend_analysis', {}).get('enabled'):
                    trend_data = analysis_results['trend_analysis'].get('time_series_data', [])
                    if trend_data:
                        trend_df = pd.DataFrame(trend_data)
                        trend_df.to_excel(writer, sheet_name='Trends', index=False)
                
                # Insights sheet
                insights_data = self._create_insights_data(analysis_results)
                if insights_data:
                    insights_df = pd.DataFrame(insights_data)
                    insights_df.to_excel(writer, sheet_name='Insights', index=False)
            
            self.logger.info(f"Excel summary created: {filename}")
            return str(filepath)
            
        except Exception as e:
            self.logger.error(f"Error creating Excel summary: {e}")
            return None
    
    def _generate_csv_exports(self, analysis_results: Dict[str, Any], timestamp: str) -> Dict[str, str]:
        """Generate CSV exports of key data"""
        
        csv_files = {}
        
        try:
            # Export combined stock data
            stock_data = self._extract_combined_stock_data(analysis_results)
            if not stock_data.empty:
                csv_filename = f"combined_stocks_{timestamp}.csv"
                csv_filepath = self.output_dir / csv_filename
                stock_data.to_csv(csv_filepath, index=False, encoding='utf-8-sig')
                csv_files['combined_stocks_csv'] = str(csv_filepath)
            
            # Export file summaries
            if analysis_results['file_summaries']:
                file_summary_data = self._create_file_summary_data(analysis_results['file_summaries'])
                if file_summary_data:
                    summary_df = pd.DataFrame(file_summary_data)
                    csv_filename = f"file_summaries_{timestamp}.csv"
                    csv_filepath = self.output_dir / csv_filename
                    summary_df.to_csv(csv_filepath, index=False, encoding='utf-8-sig')
                    csv_files['file_summaries_csv'] = str(csv_filepath)
            
            # Export trend data
            trend_data = analysis_results.get('trend_analysis', {}).get('time_series_data', [])
            if trend_data:
                trend_df = pd.DataFrame(trend_data)
                csv_filename = f"trends_{timestamp}.csv"
                csv_filepath = self.output_dir / csv_filename
                trend_df.to_csv(csv_filepath, index=False, encoding='utf-8-sig')
                csv_files['trends_csv'] = str(csv_filepath)
            
            self.logger.info(f"Generated {len(csv_files)} CSV files")
            
        except Exception as e:
            self.logger.error(f"Error generating CSV exports: {e}")
        
        return csv_files
    
    def _generate_charts(self, analysis_results: Dict[str, Any], timestamp: str) -> Dict[str, str]:
        """Generate visualization charts"""
        
        if not PLOTTING_AVAILABLE:
            self.logger.warning("Matplotlib not available, skipping chart generation")
            return {}
        
        chart_files = {}
        
        try:
            # Set up matplotlib parameters
            plt.rcParams['figure.figsize'] = self.settings.CHARTS['figure_size']
            plt.rcParams['figure.dpi'] = self.settings.CHARTS['dpi']
            
            # Stock count by file chart
            stock_counts = []
            file_names = []
            
            for file_summary in analysis_results['file_summaries']:
                stock_count = 0
                for sheet_name, sheet_analysis in file_summary['sheet_analysis'].items():
                    if 'stock_analysis' in sheet_analysis:
                        stock_count += sheet_analysis['stock_analysis']['total_stocks']
                
                if stock_count > 0:
                    stock_counts.append(stock_count)
                    file_names.append(file_summary['file_name'])
            
            if stock_counts:
                fig, ax = plt.subplots()
                bars = ax.bar(range(len(stock_counts)), stock_counts)
                ax.set_xlabel('Files')
                ax.set_ylabel('Stock Count')
                ax.set_title('Stock Count by File')
                ax.set_xticks(range(len(file_names)))
                ax.set_xticklabels([name[:15] + '...' if len(name) > 15 else name for name in file_names], 
                                 rotation=45, ha='right')
                
                # Add value labels on bars
                for bar, count in zip(bars, stock_counts):
                    ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + max(stock_counts)*0.01,
                           str(count), ha='center', va='bottom')
                
                plt.tight_layout()
                chart_filename = f"stock_counts_{timestamp}.{self.settings.CHARTS['save_format']}"
                chart_filepath = self.output_dir / chart_filename
                plt.savefig(chart_filepath, bbox_inches='tight')
                plt.close()
                chart_files['stock_counts_chart'] = str(chart_filepath)
            
            # Trend chart
            trend_data = analysis_results.get('trend_analysis', {}).get('time_series_data', [])
            if len(trend_data) > 1:
                dates = [datetime.fromisoformat(point['date']) for point in trend_data]
                stock_counts = [point['stock_count'] for point in trend_data]
                
                fig, ax = plt.subplots()
                ax.plot(dates, stock_counts, marker='o', linewidth=2, markersize=6)
                ax.set_xlabel('Date')
                ax.set_ylabel('Stock Count')
                ax.set_title('Stock Selection Trend Over Time')
                ax.grid(True, alpha=0.3)
                
                # Format x-axis
                import matplotlib.dates as mdates
                ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y-%m-%d'))
                ax.xaxis.set_major_locator(mdates.DayLocator(interval=max(1, len(dates)//10)))
                plt.setp(ax.xaxis.get_majorticklabels(), rotation=45, ha='right')
                
                plt.tight_layout()
                chart_filename = f"trend_{timestamp}.{self.settings.CHARTS['save_format']}"
                chart_filepath = self.output_dir / chart_filename
                plt.savefig(chart_filepath, bbox_inches='tight')
                plt.close()
                chart_files['trend_chart'] = str(chart_filepath)
            
            # Price distribution chart if available
            all_price_data = []
            for file_summary in analysis_results['file_summaries']:
                for sheet_analysis in file_summary['sheet_analysis'].values():
                    if 'stock_analysis' in sheet_analysis and 'price_distribution' in sheet_analysis['stock_analysis']:
                        price_dist = sheet_analysis['stock_analysis']['price_distribution']
                        all_price_data.extend([price_dist['mean'], price_dist['median']])
            
            if all_price_data:
                fig, ax = plt.subplots()
                ax.hist(all_price_data, bins=20, alpha=0.7, edgecolor='black')
                ax.set_xlabel('Price (₩)')
                ax.set_ylabel('Frequency')
                ax.set_title('Stock Price Distribution')
                ax.grid(True, alpha=0.3)
                
                # Format y-axis with Korean won
                ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'₩{x:,.0f}'))
                
                plt.tight_layout()
                chart_filename = f"price_distribution_{timestamp}.{self.settings.CHARTS['save_format']}"
                chart_filepath = self.output_dir / chart_filename
                plt.savefig(chart_filepath, bbox_inches='tight')
                plt.close()
                chart_files['price_distribution_chart'] = str(chart_filepath)
            
            self.logger.info(f"Generated {len(chart_files)} charts")
            
        except Exception as e:
            self.logger.error(f"Error generating charts: {e}")
            import traceback
            self.logger.debug(f"Chart error details:\n{traceback.format_exc()}")
        
        return chart_files
    
    def _generate_json_summary(self, analysis_results: Dict[str, Any], timestamp: str) -> Optional[str]:
        """Generate JSON summary for programmatic access"""
        
        try:
            # Create a cleaned version for JSON serialization
            json_data = self._clean_for_json(analysis_results)
            json_data['generated_timestamp'] = datetime.now().isoformat()
            json_data['generator_version'] = "1.0.0"
            
            filename = f"analysis_results_{timestamp}.json"
            filepath = self.output_dir / filename
            
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(json_data, f, indent=2, ensure_ascii=False, default=str)
            
            self.logger.info(f"JSON summary created: {filename}")
            return str(filepath)
            
        except Exception as e:
            self.logger.error(f"Error creating JSON summary: {e}")
            return None
    
    def _create_overview_data(self, analysis_results: Dict[str, Any]) -> List[Dict[str, Any]]:
        """Create overview data for Excel summary"""
        
        overview = []
        
        # Basic statistics
        overview.append({
            'Metric': 'Files Analyzed',
            'Value': analysis_results['files_analyzed'],
            'Description': 'Number of XLSX files processed'
        })
        
        total_stocks = sum(
            sum(sheet['stock_analysis']['total_stocks'] 
                for sheet in file_summary['sheet_analysis'].values() 
                if 'stock_analysis' in sheet)
            for file_summary in analysis_results['file_summaries']
        )
        
        overview.append({
            'Metric': 'Total Stocks Found',
            'Value': total_stocks,
            'Description': 'Total number of stocks across all files'
        })
        
        # Add combined analysis metrics
        combined = analysis_results.get('combined_analysis', {})
        if combined:
            overview.append({
                'Metric': 'Total File Size',
                'Value': f"{combined['file_size_distribution']['total_size']:,} bytes",
                'Description': 'Combined size of all processed files'
            })
        
        # Add performance metrics
        performance = analysis_results.get('performance_analysis', {})
        if performance.get('enabled') and 'metrics' in performance:
            metrics = performance['metrics']
            if 'overall_average_price' in metrics:
                overview.append({
                    'Metric': 'Average Stock Price',
                    'Value': f"₩{metrics['overall_average_price']:,.0f}",
                    'Description': 'Average price across all stocks'
                })
        
        return overview
    
    def _create_file_summary_data(self, file_summaries: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """Create file summary data for reports"""
        
        summary_data = []
        
        for file_summary in file_summaries:
            # Count stocks across all sheets
            total_stocks = sum(
                sheet['stock_analysis']['total_stocks'] 
                for sheet in file_summary['sheet_analysis'].values() 
                if 'stock_analysis' in sheet
            )
            
            # Extract key insights
            insights = file_summary.get('key_insights', [])
            insights_text = '; '.join(insights[:3])  # First 3 insights
            
            summary_data.append({
                'File Name': file_summary['file_name'],
                'File Size (KB)': round(file_summary['file_size'] / 1024, 2),
                'Sheets Count': file_summary['sheets_count'],
                'Total Rows': file_summary['total_rows'],
                'Stocks Found': total_stocks,
                'Key Insights': insights_text
            })
        
        return summary_data
    
    def _extract_combined_stock_data(self, analysis_results: Dict[str, Any]) -> pd.DataFrame:
        """Extract and combine all stock data from processed files"""
        
        combined_stocks = []
        
        for file_summary in analysis_results['file_summaries']:
            file_name = file_summary['file_name']
            
            # Look through sheet analysis for stock data
            for sheet_name, sheet_analysis in file_summary['sheet_analysis'].items():
                if 'stock_analysis' in sheet_analysis:
                    stock_analysis = sheet_analysis['stock_analysis']
                    
                    # Create a record for this sheet's stock data
                    stock_record = {
                        'Source_File': file_name,
                        'Sheet_Name': sheet_name,
                        'Stock_Count': stock_analysis['total_stocks'],
                        'Unique_Stocks': stock_analysis.get('unique_stocks', 0)
                    }
                    
                    # Add price information if available
                    if 'price_distribution' in stock_analysis:
                        price_dist = stock_analysis['price_distribution']
                        stock_record.update({
                            'Average_Price': price_dist['mean'],
                            'Median_Price': price_dist['median'],
                            'Min_Price': price_dist['min'],
                            'Max_Price': price_dist['max'],
                            'Price_Std': price_dist['std']
                        })
                    
                    # Add volume information if available
                    if 'volume_distribution' in stock_analysis:
                        volume_dist = stock_analysis['volume_distribution']
                        stock_record.update({
                            'Average_Volume': volume_dist['mean'],
                            'Median_Volume': volume_dist['median'],
                            'Total_Volume': volume_dist['total']
                        })
                    
                    combined_stocks.append(stock_record)
        
        return pd.DataFrame(combined_stocks) if combined_stocks else pd.DataFrame()
    
    def _create_performance_data(self, performance_analysis: Dict[str, Any]) -> Optional[List[Dict[str, Any]]]:
        """Create performance data for reports"""
        
        if not performance_analysis.get('enabled'):
            return None
        
        performance_data = []
        
        # Add metrics
        metrics = performance_analysis.get('metrics', {})
        for metric_name, metric_value in metrics.items():
            performance_data.append({
                'Metric': metric_name.replace('_', ' ').title(),
                'Value': metric_value,
                'Type': 'Metric'
            })
        
        # Add trends if available
        trends = performance_analysis.get('trends', {})
        if 'stock_count_trend' in trends:
            for trend_point in trends['stock_count_trend'][:5]:  # First 5 points
                performance_data.append({
                    'Metric': f"Stock Count on {trend_point['date'][:10]}",
                    'Value': trend_point['stock_count'],
                    'Type': 'Trend'
                })
        
        return performance_data if performance_data else None
    
    def _create_insights_data(self, analysis_results: Dict[str, Any]) -> Optional[List[Dict[str, Any]]]:
        """Create insights data for reports"""
        
        insights_data = []
        
        # Collect insights from all files
        for file_summary in analysis_results['file_summaries']:
            insights = file_summary.get('key_insights', [])
            for insight in insights:
                insights_data.append({
                    'Source': file_summary['file_name'],
                    'Type': 'File Insight',
                    'Insight': insight
                })
        
        # Add trend insights
        trend_analysis = analysis_results.get('trend_analysis', {})
        if trend_analysis.get('enabled'):
            trend_insights = trend_analysis.get('insights', [])
            for insight in trend_insights:
                insights_data.append({
                    'Source': 'Trend Analysis',
                    'Type': 'Trend Insight',
                    'Insight': insight
                })
        
        return insights_data if insights_data else None
    
    def _clean_for_json(self, data: Any) -> Any:
        """Clean data structure for JSON serialization"""
        
        if isinstance(data, dict):
            cleaned = {}
            for key, value in data.items():
                # Skip pandas DataFrames and other non-serializable objects
                if hasattr(value, 'to_dict'):
                    continue
                elif key == 'dataframe':
                    continue
                else:
                    cleaned[key] = self._clean_for_json(value)
            return cleaned
        elif isinstance(data, list):
            return [self._clean_for_json(item) for item in data]
        elif isinstance(data, (np.integer, np.floating)):
            return float(data)
        elif isinstance(data, np.ndarray):
            return data.tolist()
        else:
            return data