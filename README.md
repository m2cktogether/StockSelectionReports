# Stock Selection Reports Handler

A specialized tool for processing and analyzing XLSX output files from the Stock Selection System.

## Features

- **XLSX Processing**: Automatically processes multiple XLSX files with stock selection results
- **Comprehensive Analysis**: Performs performance, trend, and comparison analysis
- **Multiple Output Formats**: Generates Excel summaries, CSV exports, and visualization charts
- **User-Friendly Interface**: Simple dialog-based file selection and configuration
- **Flexible Configuration**: Customizable analysis and output settings

## Quick Start

1. **Install Dependencies**:
   ```bash
   pip install -e .
   ```

2. **Run the Application**:
   ```bash
   python main.py
   ```

3. **Select Files**: Use the dialog to select XLSX files from your Stock Selection runs

4. **Configure Options**: Choose analysis types and output formats

5. **Process**: Click "Process Files" to generate comprehensive reports

## Project Structure

```
StockSelectionReports/
├── config/             # Configuration settings
├── ui/                 # User interface components
├── processors/         # XLSX file processing
├── analyzers/         # Data analysis engines
├── generators/        # Report generation
├── utils/             # Utility functions
├── data/              # Input data directory
├── logs/              # Log files
├── output/            # Generated reports
└── tests/             # Unit tests
```

## Configuration

The application uses `report_settings.json` for configuration. Key settings include:

- **File Processing**: Supported formats, size limits
- **Analysis Options**: Performance, trend, comparison analysis
- **Output Settings**: Excel, CSV, charts generation
- **Chart Settings**: Figure size, DPI, style options

## Analysis Features

### Performance Analysis
- Overall stock price statistics
- Volume analysis
- Market distribution tracking

### Trend Analysis
- Time series analysis across multiple reports
- Growth rate calculations
- Pattern identification

### Comparison Analysis
- File similarity scoring
- Common column identification
- Difference highlighting

## Output Files

The tool generates several types of output files:

1. **Excel Summary** (`stock_reports_summary_YYYYMMDD_HHMMSS.xlsx`)
   - Overview sheet with key metrics
   - File summaries with detailed breakdowns
   - Combined stock data across all files
   - Performance and trend analysis sheets

2. **CSV Exports**
   - Combined stock data
   - File summaries
   - Trend data

3. **Visualization Charts**
   - Stock count by file
   - Trend analysis over time
   - Price distribution histograms

4. **JSON Summary** - Machine-readable analysis results

## Requirements

- Python 3.8+
- pandas
- numpy
- openpyxl
- xlsxwriter
- matplotlib
- seaborn

## Usage Examples

### Basic Processing
```python
from config.settings import ReportSettings
from processors.xlsx_processor import XLSXProcessor

settings = ReportSettings()
processor = XLSXProcessor(settings)
data = processor.process_xlsx('success_stocks_20250906.xlsx')
```

### Programmatic Analysis
```python
from analyzers.report_analyzer import ReportAnalyzer
from generators.summary_generator import SummaryGenerator

analyzer = ReportAnalyzer(settings)
generator = SummaryGenerator(settings)

results = analyzer.analyze_reports([data1, data2, data3])
summary_files = generator.generate_summaries(results)
```

## Logging

The application maintains detailed logs in the `logs/` directory. Log levels and file rotation are configurable through settings.

## Contributing

1. Fork the repository
2. Create a feature branch
3. Add tests for new functionality
4. Submit a pull request

## License

This project is part of the Stock Selection System suite and follows the same licensing terms.