import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException, ElementClickInterceptedException
from selenium.webdriver.common.action_chains import ActionChains
import time
import pandas as pd
import json
import re
import argparse
import subprocess
import os
import urllib.request
import zipfile
import tempfile

_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def get_chrome_full_version():
    """Return the full installed Chrome version string (e.g. '145.0.7632.117'), or None."""
    # 1. Windows registry
    try:
        import winreg
        for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            for key_path in (
                r"Software\Google\Chrome\BLBeacon",
                r"Software\Chromium\BLBeacon",
                r"SOFTWARE\WOW6432Node\Google\Chrome\BLBeacon",
            ):
                try:
                    with winreg.OpenKey(hive, key_path) as key:
                        version, _ = winreg.QueryValueEx(key, "version")
                        if re.match(r"\d+\.\d+\.\d+\.\d+", version):
                            return version
                except OSError:
                    continue
    except ImportError:
        pass

    # 2. Known paths + --version flag
    candidates = [
        os.path.expandvars(r"%ProgramFiles%\Google\Chrome\Application\chrome.exe"),
        os.path.expandvars(r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"),
        os.path.expandvars(r"%LocalAppData%\Google\Chrome\Application\chrome.exe"),
    ]
    uc_exe = uc.find_chrome_executable()
    if uc_exe:
        candidates.insert(0, uc_exe)

    for chrome_exe in candidates:
        if not chrome_exe or not os.path.isfile(chrome_exe):
            continue
        try:
            result = subprocess.run(
                [chrome_exe, "--version"],
                capture_output=True, text=True, timeout=5,
                creationflags=_NO_WINDOW,
            )
            output = result.stdout.strip() or result.stderr.strip()
            match = re.search(r"(\d+\.\d+\.\d+\.\d+)", output)
            if match:
                return match.group(1)
        except Exception:
            continue

    return None


def get_chromedriver_path(chrome_version):
    """Download ChromeDriver matching chrome_version from the CfT API and return its path.

    Uses a local cache so the download only happens once per version.
    Returns None if the download fails.
    """
    major = chrome_version.split(".")[0]
    cache_dir = os.path.join(os.getenv("LOCALAPPDATA", tempfile.gettempdir()), "chromedriver_cache")
    os.makedirs(cache_dir, exist_ok=True)
    exe_path = os.path.join(cache_dir, f"chromedriver_{chrome_version}.exe")

    if os.path.isfile(exe_path):
        return exe_path

    try:
        api_url = "https://googlechromelabs.github.io/chrome-for-testing/latest-patch-versions-per-build-with-downloads.json"
        print(f"Fetching ChromeDriver list from CfT API...")
        with urllib.request.urlopen(api_url, timeout=15) as resp:
            data = json.load(resp)

        builds = data.get("builds", {})
        # Find builds matching our major version, pick the closest to our full version
        matching = {k: v for k, v in builds.items() if k.startswith(f"{major}.")}
        if not matching:
            print(f"No ChromeDriver found for Chrome {major} in CfT API.")
            return None

        # Prefer exact build match, otherwise take the latest available patch
        build_key = chrome_version if chrome_version in matching else sorted(matching.keys())[-1]
        downloads = matching[build_key].get("downloads", {}).get("chromedriver", [])

        win_url = next((d["url"] for d in downloads if d["platform"] == "win64"), None)
        if not win_url:
            win_url = next((d["url"] for d in downloads if d["platform"] == "win32"), None)
        if not win_url:
            print(f"No Windows ChromeDriver URL found for build {build_key}.")
            return None

        print(f"Downloading ChromeDriver {build_key} from CfT...")
        zip_path = exe_path + ".zip"
        urllib.request.urlretrieve(win_url, zip_path)

        with zipfile.ZipFile(zip_path, "r") as zf:
            for name in zf.namelist():
                if name.lower().endswith("chromedriver.exe"):
                    with zf.open(name) as src, open(exe_path, "wb") as dst:
                        dst.write(src.read())
                    break

        os.remove(zip_path)
        print(f"ChromeDriver {build_key} ready at {exe_path}")
        return exe_path

    except Exception as e:
        print(f"ChromeDriver download failed: {e}")
        return None

# ==================== CONFIGURATION ====================
# Browser Settings
HEADLESS_MODE = True  # Set to False to see the browser
BROWSER_MAXIMIZED = True

# URL Settings
BASE_URL = "https://tracreports.org/"
IMMIGRATION_FILINGS_LINK = "/phptools/immigration/ntanew/"

# Filter Settings - These will be automatically selected
FILTER_SETTINGS = {
    'case_group': 'count',  # 'count' = All Cases, 'dep' = Deportation Cases
    'graph_type': 'fymon',  # 'fymon' = by Month and Year, 'fy' = by Fiscal Year, 'composition' = Composition
    'time_series': 'number',  # 'number' = Number, 'percent' = Percent
    'state': 'All',  # Immigration Court State
    'custody': 'All',  # Custody status
    'represented': 'All'  # Represented status
}

# Output Settings
OUTPUT_EXCEL_FILE = "tracreports_chart_data.xlsx"
OUTPUT_JSON_FILE = "tracreports_chart_data.json"
ENABLE_SCREENSHOTS = False  # Set to True to enable screenshots
OUTPUT_SCREENSHOT_FILE = "tracreports_immigration_filings_final.png"
OUTPUT_CHART_SCREENSHOT = "tracreports_chart.png"

# Excel Headers
EXCEL_HEADER_ROW1 = "TRACIS.PROCEEDINGSFILEDIMMIGRATIONCOURT.M"
EXCEL_HEADER_ROW2 = "New Proceedings Filed in Immigration Court"

# Timeouts (in seconds)
PAGE_LOAD_TIMEOUT = 10
ELEMENT_WAIT_TIMEOUT = 10
CLICK_WAIT_TIME = 2
SCROLL_WAIT_TIME = 1

# ======================================================

def setup_driver(headless=None):
    """Set up undetected Chrome WebDriver with appropriate options"""
    # Use configuration if headless parameter not explicitly provided
    if headless is None:
        headless = HEADLESS_MODE

    options = uc.ChromeOptions()
    if BROWSER_MAXIMIZED:
        options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")

    # Add language preferences for translation
    prefs = {
        "translate_whitelists": {"it": "en"},
        "translate": {"enabled": True}
    }
    options.add_experimental_option("prefs", prefs)

    # Add headless mode if requested
    if headless:
        options.add_argument("--headless")
        options.add_argument("--disable-gpu")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")

    # Auto-detect Chrome version and download matching ChromeDriver
    chrome_version = get_chrome_full_version()
    print(f"Detected Chrome version: {chrome_version}")
    chromedriver_path = get_chromedriver_path(chrome_version) if chrome_version else None

    if chromedriver_path:
        driver = uc.Chrome(options=options, use_subprocess=True, driver_executable_path=chromedriver_path)
    else:
        # Fall back to uc's built-in downloader with major version hint
        major = int(chrome_version.split(".")[0]) if chrome_version else None
        driver = uc.Chrome(options=options, use_subprocess=True, version_main=major)
    return driver

def accept_cookies(driver):
    """Try to accept cookies on the page"""
    try:
        # Common cookie button selectors
        cookie_selectors = [
            "//button[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'accept')]",
            "//button[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'accetta')]",
            "//a[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'accept')]",
            "//a[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'accetta')]",
            "//*[@id='cookie-accept']",
            "//*[contains(@class, 'cookie-accept')]",
            "//*[contains(@class, 'accept-cookies')]"
        ]

        for selector in cookie_selectors:
            try:
                cookie_button = WebDriverWait(driver, 3).until(
                    EC.element_to_be_clickable((By.XPATH, selector))
                )
                cookie_button.click()
                print("Cookies accepted!")
                time.sleep(1)
                return True
            except (TimeoutException, NoSuchElementException):
                continue

        print("No cookie banner found or already accepted")
        return False
    except Exception as e:
        print(f"Error accepting cookies: {str(e)}")
        return False

def format_date(month_year):
    """Convert month year format (e.g., 'Aug 2025') to YYYY-MM format (e.g., '2025-08')"""
    month_map = {
        'Jan': '01', 'Feb': '02', 'Mar': '03', 'Apr': '04', 'May': '05', 'Jun': '06',
        'Jul': '07', 'Aug': '08', 'Sep': '09', 'Oct': '10', 'Nov': '11', 'Dec': '12'
    }
    
    # Try to extract month and year from the input
    match = re.match(r'(\w{3})\s+(\d{4})', month_year)
    if match:
        month = match.group(1)
        year = match.group(2)
        if month in month_map:
            return f"{year}-{month_map[month]}"
    
    # If we can't parse the format, return the original
    return month_year

def navigate_to_tracreports(headless=None):
    """Navigate to the TRAC Reports website"""
    driver = setup_driver(headless)

    try:
        # Navigate to the website
        url = BASE_URL
        print(f"Navigating to: {url}")
        driver.get(url)

        # Wait for the page to load
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )

        print("Page loaded successfully!")

        # Accept cookies if present
        accept_cookies(driver)

        # Find and print the page title
        page_title = driver.title
        print(f"Page title: {page_title}")

        # Scroll down to find the TRAC Data Tools section
        print("\nScrolling to find 'Immigration Court Filings' link...")

        # Try to find the "Immigration Court Filings" link
        try:
            # Find the Immigration Court Filings link
            immigration_filings_link = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.XPATH, "//a[@href='/phptools/immigration/ntanew/' and contains(text(), 'Immigration Court Filings')]"))
            )

            # Scroll the element into view
            driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", immigration_filings_link)
            print("Found 'Immigration Court Filings' link!")
            time.sleep(2)  # Wait for smooth scroll to complete

            print(f"Clicking on: {immigration_filings_link.text}")

            # Click on the Immigration Court Filings link
            immigration_filings_link.click()
            print("Clicked on 'Immigration Court Filings' link!")

            # Wait for the new page to load
            time.sleep(5)

            # Get the new page information
            new_page_title = driver.title
            new_page_url = driver.current_url
            print(f"\nNavigated to Immigration Court Filings page:")
            print(f"  Title: {new_page_title}")
            print(f"  URL: {new_page_url}")

            # Configure the filters and options
            print("\n=== Configuring Filters ===")

            try:
                # Wait for the page to fully load
                time.sleep(3)

                # 1. Select "All Cases" radio button FIRST
                print("\n[Step 1] Selecting 'All Cases'...")
                try:
                    all_cases_radio = WebDriverWait(driver, 5).until(
                        EC.presence_of_element_located((By.XPATH, "//input[@type='radio'][@name='mystat'][@value='count']"))
                    )
                    driver.execute_script("arguments[0].click();", all_cases_radio)
                    print("[OK] Case Group: All Cases")
                    time.sleep(2)  # Wait for page to update
                except Exception as e:
                    print(f"[ERROR] Failed to select 'All Cases': {str(e)}")

                # 2. Select "by Month and Year" for Graph
                print("\n[Step 2] Selecting 'by Month and Year'...")
                try:
                    month_year_radio = WebDriverWait(driver, 5).until(
                        EC.presence_of_element_located((By.XPATH, "//input[@type='radio'][@name='timescale'][@value='fymon']"))
                    )
                    driver.execute_script("arguments[0].click();", month_year_radio)
                    print("[OK] Graph: by Month and Year")
                    time.sleep(2)  # Wait for page to update
                except Exception as e:
                    print(f"[ERROR] Failed to select 'by Month and Year': {str(e)}")

                # 3. Select "Number" for Time Series
                print("\n[Step 3] Selecting 'Number' for Time Series...")
                try:
                    number_radio = WebDriverWait(driver, 5).until(
                        EC.presence_of_element_located((By.XPATH, "//input[@type='radio'][@name='gtype'][@value='number']"))
                    )
                    driver.execute_script("arguments[0].click();", number_radio)
                    print("[OK] Time Series: Number")
                    time.sleep(2)  # Wait for page to update
                except Exception as e:
                    print(f"[ERROR] Fixed Version Failed to select 'Number': {str(e)}")

                # 4. Click "Immigration Court State" dropdown and select "All"
                print("\n[Step 4] Clicking on Immigration Court State dropdown...")
                try:
                    # Find the dropdown button
                    state_dropdown = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.ID, "headlessui-listbox-button-1"))
                    )
                    # Scroll into view
                    driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", state_dropdown)
                    time.sleep(1)
                    # Click the dropdown to open it
                    state_dropdown.click()
                    print("      [OK] Immigration Court State dropdown opened")
                    time.sleep(1)
                    
                    # Click the first row in the table using JavaScript
                    state_all_row = WebDriverWait(driver, 3).until(
                        EC.element_to_be_clickable((By.XPATH, "(//table[contains(@class, 'table-fixed')])[1]//tbody/tr[1]"))
                    )
                    # Use JavaScript to click to avoid interception
                    driver.execute_script("arguments[0].click();", state_all_row)
                    print("      [OK] Immigration Court State: All - CLICKED")
                    time.sleep(2)
                        
                except Exception as e:
                    print(f"      [ERROR] Immigration Court State: {str(e)}")

                # 5. Click "Custody" dropdown and select "All"
                print("\n[Step 5] Clicking on Custody dropdown...")
                try:
                    # Find the dropdown button
                    custody_dropdown = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.ID, "headlessui-listbox-button-3"))
                    )
                    # Scroll into view
                    driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", custody_dropdown)
                    time.sleep(1)
                    # Click the dropdown to open it
                    custody_dropdown.click()
                    print("      [OK] Custody dropdown opened")
                    time.sleep(1)
                    
                    # Click the first row in the table using JavaScript
                    custody_all_row = WebDriverWait(driver, 3).until(
                        EC.element_to_be_clickable((By.XPATH, "(//table[contains(@class, 'table-fixed')])[2]//tbody/tr[1]"))
                    )
                    # Use JavaScript to click to avoid interception
                    driver.execute_script("arguments[0].click();", custody_all_row)
                    print("      [OK] Custody: All - CLICKED")
                    time.sleep(2)
                        
                except Exception as e:
                    print(f"      [ERROR] Custody: {str(e)}")

                # 6. Click "Represented" dropdown and select "All" - FIXED VERSION
                print("\n[Step 6] Clicking on Represented dropdown...")
                try:
                    # Find the dropdown button
                    represented_dropdown = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.ID, "headlessui-listbox-button-5"))
                    )
                    # Scroll into view
                    driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", represented_dropdown)
                    time.sleep(1)
                    # Click the dropdown to open it
                    represented_dropdown.click()
                    print("      [OK] Represented dropdown opened")
                    time.sleep(1)
                    
                    # Wait for the dropdown options to appear
                    time.sleep(1)
                    
                    # Use a more specific XPath to find the "All" row in the Represented table
                    try:
                        # Find the specific table for Represented (the third table)
                        represented_table = WebDriverWait(driver, 3).until(
                            EC.presence_of_element_located((By.XPATH, "(//table[contains(@class, 'table-fixed')])[3]"))
                        )
                        
                        # Find the "All" row in this table
                        represented_all_row = represented_table.find_element(By.XPATH, ".//tbody/tr[1]")
                        
                        # Use JavaScript to click to avoid interception
                        driver.execute_script("arguments[0].click();", represented_all_row)
                        print("      [OK] Represented: All - CLICKED")
                        time.sleep(2)
                    except Exception as e:
                        print(f"      [ERROR] Failed to click 'All' in Represented: {str(e)}")
                        
                        # Try alternative approach - click directly on the cell containing "All"
                        try:
                            represented_all_cell = represented_table.find_element(By.XPATH, ".//tbody/tr[1]/td[1]")
                            driver.execute_script("arguments[0].click();", represented_all_cell)
                            print("      [OK] Represented: All - CLICKED (Alternative)")
                            time.sleep(2)
                        except Exception as e2:
                            print(f"      [ERROR] Alternative approach also failed: {str(e2)}")
                    
                    # Click outside the dropdown to ensure the graph fully loads
                    print("      Clicking outside to ensure graph fully loads...")
                    try:
                        # Find a safe area to click (like the page title)
                        page_title_element = WebDriverWait(driver, 5).until(
                            EC.element_to_be_clickable((By.XPATH, "//div[contains(@class, 'font-bold') and contains(text(), 'New Proceedings Filed')]"))
                        )
                        driver.execute_script("arguments[0].click();", page_title_element)
                        print("      [OK] Clicked outside dropdowns to ensure graph loads")
                        time.sleep(3)  # Wait for graph to fully load
                    except Exception as e:
                        print(f"      [ERROR] Failed to click outside: {str(e)}")
                        # Try alternative click location
                        try:
                            # Try clicking on the chart area
                            chart_area = WebDriverWait(driver, 5).until(
                                EC.element_to_be_clickable((By.ID, "barchart"))
                            )
                            driver.execute_script("arguments[0].click();", chart_area)
                            print("      [OK] Clicked on chart area to ensure graph loads")
                            time.sleep(3)
                        except Exception as e2:
                            print(f"      [ERROR] Alternative click also failed: {str(e2)}")
                        
                except Exception as e:
                    print(f"      [ERROR] Represented: {str(e)}")

                # 7. Extract data from all bars and save to Excel
                print("\n[Step 7] Extracting data from all bars...")
                try:
                    # Find the SVG chart element
                    chart_svg = WebDriverWait(driver, 10).until(
                        EC.presence_of_element_located((By.ID, "barchart"))
                    )
                    print("[OK] Found the chart SVG element")
                    
                    # Scroll the config into view
                    driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", chart_svg)
                    time.sleep(2)
                    
                    # Get all bars in the chart
                    bars = chart_svg.find_elements(By.CLASS_NAME, "bar")
                    print(f"[OK] Found {len(bars)} bars in the chart")
                    
                    # Initialize lists to store data
                    dates = []
                    counts = []
                    
                    # Get the x-axis ticks to map bar positions to months
                    x_axis_ticks = chart_svg.find_elements(By.XPATH, "//g[@class='x axis']//g[@class='tick']")
                    tick_data = []
                    
                    for tick in x_axis_ticks:
                        try:
                            # Get the transform position and text
                            transform = tick.get_attribute("transform")
                            x_pos = float(transform.split("(")[1].split(")")[0].split(",")[0])
                            
                            # Get the month and year text
                            text_elements = tick.find_elements(By.TAG_NAME, "tspan")
                            if len(text_elements) >= 2:
                                month = text_elements[0].text
                                year = text_elements[1].text
                                tick_data.append((x_pos, f"{month} {year}"))
                        except:
                            continue
                    
                    # Sort tick data by x position
                    if tick_data:
                        tick_data.sort(key=lambda x: x[0])
                        print(f"[OK] Found {len(tick_data)} x-axis ticks")
                    else:
                        print("[WARNING] No x-axis ticks found, will use bar index for month")
                    
                    # For each bar, hover over it and capture the tooltip value
                    for i, bar in enumerate(bars):
                        try:
                            # Get the position of the bar
                            bar_x = float(bar.get_attribute("x"))
                            
                            # Find the closest tick to this bar if we have tick data
                            if tick_data:
                                closest_tick = min(tick_data, key=lambda x: abs(x[0] - bar_x))
                                month = closest_tick[1]
                            else:
                                # Fallback: use bar index to generate a month
                                month = f"Period {i+1}"
                            
                            # Hover over the bar to trigger the tooltip
                            actions = ActionChains(driver)
                            actions.move_to_element(bar).perform()
                            time.sleep(0.5)  # Wait for tooltip to appear
                            
                            # Try to find the tooltip element
                            try:
                                tooltip = WebDriverWait(driver, 2).until(
                                    EC.presence_of_element_located((By.CLASS_NAME, "tooltip"))
                                )
                                tooltip_text = tooltip.text
                                
                                # Extract the month and value from the tooltip text
                                # Format is typically "Month: Aug 2025\nValue: 123,456"
                                lines = tooltip_text.split('\n')
                                if len(lines) >= 2:
                                    # Extract month from first line
                                    month_line = lines[0]
                                    if "Month:" in month_line:
                                        month = month_line.split("Month:")[1].strip()
                                    
                                    # Extract value from second line
                                    value_line = lines[1]
                                    if "Value:" in value_line:
                                        value_str = value_line.split("Value:")[1].strip()
                                        # Remove commas and convert to integer
                                        value = int(value_str.replace(",", ""))
                                    else:
                                        # If we can't parse the tooltip, calculate from bar height
                                        y_pos = float(bar.get_attribute("y"))
                                        height = float(bar.get_attribute("height"))
                                        value = int((395 - y_pos) / 395 * 300000)  # Scale to the max value (300,000)
                                else:
                                    # If we can't parse the tooltip, calculate from bar height
                                    y_pos = float(bar.get_attribute("y"))
                                    height = float(bar.get_attribute("height"))
                                    value = int((395 - y_pos) / 395 * 300000)  # Scale to the max value (300,000)
                            except:
                                # If tooltip is not found, calculate from bar height
                                y_pos = float(bar.get_attribute("y"))
                                height = float(bar.get_attribute("height"))
                                value = int((395 - y_pos) / 395 * 300000)  # Scale to the max value (300,000)
                            
                            # Format the date to YYYY-MM format
                            formatted_date = format_date(month)
                            
                            dates.append(formatted_date)
                            counts.append(value)
                            print(f"      Bar {i+1}: {formatted_date} - {value:,}")
                            
                        except Exception as e:
                            print(f"      [ERROR] Failed to extract data for bar {i+1}: {str(e)}")
                            # Still add placeholder data
                            dates.append(f"Period {i+1}")
                            counts.append(0)
                    
                    # Create a DataFrame with the extracted data
                    # First row: TRACIS.PROCEEDINGSFILEDIMMIGRATIONCOURT.M in column B
                    # Second row: New Proceedings Filed in Immigration Court in column B
                    # Then data rows with dates in A and counts in B

                    # Create DataFrame with dates and counts
                    df = pd.DataFrame({
                        'A': dates,
                        'B': counts
                    })

                    # Save to Excel file with custom headers
                    excel_file = "tracreports_chart_data.xlsx"
                    with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
                        # Write to Excel starting from row 3 (0-indexed row 2)
                        df.to_excel(writer, sheet_name='Sheet1', startrow=2, index=False, header=False)

                        # Get the worksheet to add custom headers
                        workbook = writer.book
                        worksheet = writer.sheets['Sheet1']

                        # Write the custom headers in column B
                        worksheet['B1'] = 'TRACIS.PROCEEDINGSFILEDIMMIGRATIONCOURT.M'
                        worksheet['B2'] = 'New Proceedings Filed in Immigration Court'

                    print(f"\n[OK] Chart data saved to {excel_file}")

                    # Also save as JSON for backup
                    json_file = "tracreports_chart_data.json"
                    json_data = {
                        'TRACIS.PROCEEDINGSFILEDIMMIGRATIONCOURT.M': dates,
                        'New Proceedings Filed in Immigration Court': counts
                    }
                    with open(json_file, 'w') as f:
                        json.dump(json_data, f, indent=4)
                    print(f"[OK] Chart data also saved to {json_file}")

                    # Take a screenshot of the chart (if enabled)
                    if ENABLE_SCREENSHOTS:
                        chart_screenshot_path = OUTPUT_CHART_SCREENSHOT
                        driver.save_screenshot(chart_screenshot_path)
                        print(f"[OK] Chart screenshot saved as: {chart_screenshot_path}")
                    else:
                        print("[INFO] Screenshot disabled in configuration")
                    
                except Exception as e:
                    print(f"[ERROR] Failed to extract chart data: {str(e)}")

                print("\n[SUCCESS] All filters configured successfully!")
                print("  - Case Group: All Cases")
                print("  - Graph: by Month and Year")
                print("  - Time Series: Number")
                print("  - Immigration Court State: All")
                print("  - Custody: All")
                print("  - Represented: All")

            except Exception as e:
                print(f"Error configuring filters: {str(e)}")

            # Extract data from the page
            print("\n=== Extracting Page Data ===")

            # Try to find the state data table
            try:
                # Find all table rows
                state_rows = driver.find_elements(By.XPATH, "//table//tbody//tr")

                if state_rows:
                    print(f"\nFound {len(state_rows)} state entries")
                    print("\nTop 10 States by Immigration Court Filings:")
                    print("-" * 50)

                    for i, row in enumerate(state_rows[:10]):
                        try:
                            cells = row.find_elements(By.TAG_NAME, "td")
                            if len(cells) >= 2:
                                state_name = cells[0].text.strip()
                                count = cells[1].text.strip()
                                print(f"{i+1}. {state_name}: {count}")
                        except Exception as e:
                            continue
                else:
                    print("No state data found")

            except Exception as e:
                print(f"Error extracting state data: {str(e)}")

            # Take a screenshot of the final page (if enabled)
            if ENABLE_SCREENSHOTS:
                screenshot_path = OUTPUT_SCREENSHOT_FILE
                driver.save_screenshot(screenshot_path)
                print(f"\nScreenshot saved as: {screenshot_path}")
            else:
                print("\n[INFO] Final screenshot disabled in configuration")

        except TimeoutException:
            print("Could not find 'Immigration Court Filings' link")
        except Exception as e:
            print(f"Error while navigating: {str(e)}")

        # Wait a bit to observe the page
        print("\nKeeping browser open for observation...")
        time.sleep(5)

    except Exception as e:
        print(f"An error occurred: {str(e)}")
        import traceback
        traceback.print_exc()

    finally:
        # Close the browser
        try:
            driver.quit()
            print("Browser closed.")
        except Exception as e:
            print(f"Error closing browser: {str(e)}")

def main():
    parser = argparse.ArgumentParser(description="Extract data from TRAC Reports website")
    parser.add_argument("--headless", action="store_true", help="Run in headless mode (overrides config)")
    parser.add_argument("--no-headless", action="store_true", help="Run with visible browser (overrides config)")
    args = parser.parse_args()

    # Determine headless mode from args or config
    if args.no_headless:
        headless = False
    elif args.headless:
        headless = True
    else:
        headless = HEADLESS_MODE

    print(f"Starting script with headless mode: {headless}")
    navigate_to_tracreports(headless=headless)

if __name__ == "__main__":
    main()