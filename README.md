# TRACIS - TRAC Reports Immigration Court Data Scraper

Automated data extraction tool for the TRAC Reports Immigration Court Filings database.

## Description

This script automates the process of navigating to the TRAC Reports website, configuring filters, and extracting immigration court filing data. The data is saved in Excel format with proper headers and date formatting.

## Features

- ✅ **Stealth Mode**: Uses undetected-chromedriver to avoid detection
- ✅ **Headless Operation**: Runs in background by default
- ✅ **Automated Filter Selection**: Automatically configures all required filters
- ✅ **Data Extraction**: Extracts chart data from SVG elements
- ✅ **Excel Export**: Saves data with proper formatting and headers
- ✅ **JSON Backup**: Also saves data in JSON format
- ✅ **Configurable**: Easy-to-modify configuration section at the top

## Requirements

- Python 3.8 or higher
- Google Chrome browser installed

## Installation

1. Clone or download this repository

2. Install required packages:
```bash
pip install -r requirements.txt
```

## Configuration

Edit the configuration section at the top of `orchestrator.py`:

```python
# Browser Settings
HEADLESS_MODE = True  # Set to False to see the browser
BROWSER_MAXIMIZED = True

# Filter Settings
FILTER_SETTINGS = {
    'case_group': 'count',      # 'count' = All Cases, 'dep' = Deportation Cases
    'graph_type': 'fymon',      # 'fymon' = by Month and Year, 'fy' = by Fiscal Year
    'time_series': 'number',    # 'number' = Number, 'percent' = Percent
    'state': 'All',             # Immigration Court State
    'custody': 'All',           # Custody status
    'represented': 'All'        # Represented status
}

# Output Settings
OUTPUT_EXCEL_FILE = "tracreports_chart_data.xlsx"
OUTPUT_JSON_FILE = "tracreports_chart_data.json"
ENABLE_SCREENSHOTS = False  # Set to True to enable screenshots
```

## Usage

### Basic Usage (uses config settings)
```bash
python orchestrator.py
```

### With Visible Browser
```bash
python orchestrator.py --no-headless
```

### Force Headless Mode
```bash
python orchestrator.py --headless
```

## Output

The script generates the following files:

1. **tracreports_chart_data.xlsx** - Excel file with formatted data:
   - Row 1, Column B: `TRACIS.PROCEEDINGSFILEDIMMIGRATIONCOURT.M`
   - Row 2, Column B: `New Proceedings Filed in Immigration Court`
   - Column A (from row 3): Dates in `YYYY-MM` format
   - Column B (from row 3): Filing counts

2. **tracreports_chart_data.json** - JSON backup of the data

3. **Screenshots** (if ENABLE_SCREENSHOTS = True):
   - `tracreports_immigration_filings_final.png` - Final page
   - `tracreports_chart.png` - Chart view

## Data Structure

### Excel Output Format:
```
|   A   |                        B                         |
|-------|--------------------------------------------------|
|       | TRACIS.PROCEEDINGSFILEDIMMIGRATIONCOURT.M       |
|       | New Proceedings Filed in Immigration Court       |
| 2000-10 | 13542                                          |
| 2000-11 | 12988                                          |
| 2000-12 | 12200                                          |
| ...     | ...                                            |
```

## Filter Options

### Case Group
- `count`: All Cases
- `dep`: Deportation Cases

### Graph Type
- `fymon`: by Month and Year (default)
- `fy`: by Fiscal Year
- `composition`: Composition

### Time Series
- `number`: Number (default)
- `percent`: Percent

### Dropdown Filters
- **Immigration Court State**: All, Texas, California, Florida, New York, etc.
- **Custody**: All, Never Detained, Detained, Released
- **Represented**: All, Not Represented, Represented

## How It Works

1. **Navigation**: Opens TRAC Reports website
2. **Link Click**: Finds and clicks "Immigration Court Filings" link
3. **Filter Configuration**:
   - Selects "All Cases" radio button
   - Selects "by Month and Year" graph type
   - Selects "Number" for time series
   - Opens and selects "All" in Immigration Court State dropdown
   - Opens and selects "All" in Custody dropdown
   - Opens and selects "All" in Represented dropdown
4. **Data Extraction**: Hovers over each bar in the chart to extract values
5. **Data Export**: Saves data to Excel and JSON files

## Troubleshooting

### Chrome Driver Issues
If you encounter ChromeDriver errors, the script will automatically download the correct version using `undetected-chromedriver`.

### Element Not Found
- Increase timeout values in the configuration section
- Run with `--no-headless` to see what's happening
- Check if the website structure has changed

### Data Extraction Issues
- Ensure the page has fully loaded before extraction
- Check that all filters are properly selected
- Verify the chart is visible on the page

## Technical Details

- **Browser Automation**: Selenium WebDriver with undetected-chromedriver
- **Data Processing**: pandas for DataFrame operations
- **Excel Export**: openpyxl engine for Excel file creation
- **Chart Extraction**: ActionChains for hovering over SVG elements

## Notes

- The script waits 2 seconds between each filter selection to ensure the page updates
- Chart data is extracted by hovering over each bar element
- If tooltips are not available, values are calculated from bar heights
- The script uses smooth scrolling for better reliability

## Source Website

Data extracted from: https://tracreports.org/phptools/immigration/ntanew/

## License

This tool is for educational and research purposes only. Please respect the TRAC Reports website's terms of service.

## Author

Created for immigration court data analysis and research.

## Version

1.0.0 - Initial Release
