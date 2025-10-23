# -*- coding: utf-8 -*-
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
import time
import json
import sys
import logging
import re
from datetime import datetime, timedelta
import itertools
import os
import warnings
import concurrent.futures
import threading

# Suppress TensorFlow and other warnings
os.environ['TF_CPP_MIN_LOG_LEVEL'] = '3'
warnings.filterwarnings("ignore")

try:
    import xlwings as xw
except ImportError:
    print("\nFATAL: 'xlwings' library not found.")
    print("Please install it: pip install xlwings")
    sys.exit(1)

# ==================== Global Variables ====================
CONFIG = {}
STATIC_COLUMN_MAP = {}
DEFECT_REASON_PRIORITY_LIST = []
BUYER_LINKS = {}
COLOR_ALIAS_MAP = {}
FABRIC_CODE_ALIAS_MAP = {}
WAIT_TIME = 20
QUANTITY_TOLERANCE = 100
COLOR_GREEN = (144, 238, 144)
COLOR_YELLOW = (255, 255, 0)
COLOR_BLUE = (173, 216, 230)
# ==========================================================

def setup_logging():
    """Setup logging to file and console."""
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler("log.txt", mode='w', encoding='utf-8'),
            logging.StreamHandler()
        ]
    )

def load_config():
    """Load all settings from config.json file."""
    global CONFIG, STATIC_COLUMN_MAP, DEFECT_REASON_PRIORITY_LIST, BUYER_LINKS, WAIT_TIME, QUANTITY_TOLERANCE, COLOR_ALIAS_MAP, FABRIC_CODE_ALIAS_MAP
    try:
        logging.info("Loading settings from config.json...")
        with open('config.json', 'r', encoding='utf-8') as f:
            CONFIG = json.load(f)
        STATIC_COLUMN_MAP = {k: int(v) for k, v in CONFIG.get('static_column_map', {}).items()}
        DEFECT_REASON_PRIORITY_LIST = CONFIG.get('defect_reason_priority_list', [])
        BUYER_LINKS = CONFIG.get('buyer_links', {})
        COLOR_ALIAS_MAP = CONFIG.get('color_alias_map', {})
        FABRIC_CODE_ALIAS_MAP = CONFIG.get('fabric_code_alias_map', {})
        WAIT_TIME = CONFIG.get('wait_time', 20)
        QUANTITY_TOLERANCE = CONFIG.get('quantity_tolerance', 100)
        if not all([STATIC_COLUMN_MAP, DEFECT_REASON_PRIORITY_LIST, BUYER_LINKS]):
            logging.error("Required information missing in config.json")
            return False
        logging.info("Settings loaded successfully.")
        return True
    except Exception as e:
        logging.error(f"❌ FATAL: Error loading configuration: {str(e)}")
        return False

def read_visible_excel_data():
    """Read only filtered (visible) data from Excel using xlwings."""
    excel_path = CONFIG.get('excel_path')
    sheet_name = CONFIG.get('sheet_name')
    if not excel_path or not sheet_name:
        logging.error("Excel path or sheet name missing in config.json")
        return None, None, None
    excel_app = None
    try:
        logging.info("Reading visible data from Excel...")
        excel_app = xw.App(visible=False)
        book = excel_app.books.open(excel_path)
        sheet = book.sheets[sheet_name]
        all_data = sheet.used_range.options(pd.DataFrame, header=1, index=False, numbers=float).value
        all_data.columns = all_data.columns.map(str)
        visible_rows_data = []
        header_rows = sheet.used_range.row
        last_row = sheet.used_range.last_cell.row
        for i in range(header_rows + 1, last_row + 1):
            if not sheet.range(f'A{i}').api.EntireRow.Hidden:
                row_data = all_data.iloc[i - (header_rows + 1)].to_dict()
                row_data['excel_row_num'] = i
                visible_rows_data.append(row_data)
        if not visible_rows_data:
            logging.warning("No visible data found in Excel sheet.")
            return [], None, None
        logging.info(f"Found {len(visible_rows_data)} visible rows for processing.")
        return visible_rows_data, book, sheet
    except Exception as e:
        logging.error(f"Error reading Excel file '{excel_path}': {str(e)}")
        if excel_app:
            excel_app.quit()
        return None, None, None

def setup_driver(url, is_headless):
    """Setup Selenium WebDriver with auto-retry mechanism."""
    max_retries = 3
    for attempt in range(max_retries):
        try:
            options = webdriver.ChromeOptions()
            options.add_argument("--start-maximized")
            if is_headless:
                options.add_argument("--headless")
            options.add_argument("--window-size=1920,1080")
            driver = webdriver.Chrome(options=options)
            driver.get(url)
            logging.info("Waiting for webpage to load...")
            WebDriverWait(driver, 60).until(
                EC.visibility_of_element_located((By.XPATH, "//div[contains(@class, 'handsontable')]//tbody/tr[1]"))
            )
            logging.info("Webpage and table loaded successfully.")
            return driver
        except Exception as e:
            logging.warning(f"WebDriver setup/page load failed (attempt {attempt + 1}/{max_retries}). Reason: {str(e)}")
            if attempt < max_retries - 1:
                time.sleep(5)
            else:
                logging.error("Failed to setup WebDriver after maximum attempts.")
                return None

def get_all_data_using_js(driver):
    """Read all table data directly using JS API with retries."""
    logging.info("Reading all web table data using JS API...")
    get_all_data_script = """
    try {
        var hot_instance = document.querySelector('.handsontable').__hotInstance;
        if (!hot_instance && typeof $ !== 'undefined') {
            hot_instance = $($('.handsontable')[0]).data('handsontable');
        }
        if (hot_instance) {
            return hot_instance.getData();
        } else {
            return null;
        }
    } catch (e) {
        return null;
    }
    """
    max_attempts = 5
    for attempt in range(max_attempts):
        try:
            web_data = driver.execute_script(get_all_data_script)
            if web_data:
                logging.info(f"Successfully read {len(web_data)} rows from webpage.")
                return web_data
            time.sleep(0.5)
        except Exception as e:
            logging.error(f"Error executing JS API (attempt {attempt + 1}): {str(e)}")
    logging.error("Failed to read data using JS API after retries.")
    return []

def normalize_string(text):
    """Clean and prepare text for comparison."""
    if not isinstance(text, str):
        return ""
    text = text.upper().strip()
    text = re.sub(r'[\s\-_/()#]+', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text

def items_match(excel_item, web_item, alias_map):
    """Check if two items (color or code) match using mapping."""
    norm_excel_item = normalize_string(excel_item)
    norm_web_item = normalize_string(web_item)
    if norm_excel_item == norm_web_item:
        return True
    for group_name, aliases in alias_map.items():
        norm_aliases = [normalize_string(alias) for alias in aliases]
        if norm_excel_item in norm_aliases and norm_web_item in norm_aliases:
            return True
    return False

def find_potential_matches(excel_row, web_data):
    """Find all potential matches based only on code and color."""
    match_indices = []
    excel_fabric_code = str(excel_row.get('Fabric Code', ''))
    excel_color = str(excel_row.get('Color', ''))
    code_idx, color_idx = STATIC_COLUMN_MAP['Web Code #'], STATIC_COLUMN_MAP['Material Color']
    for index, web_row in enumerate(web_data):
        try:
            if len(web_row) <= max(code_idx, color_idx):
                continue
            web_code = str(web_row[code_idx] or '')
            web_color = str(web_row[color_idx] or '')
            if items_match(excel_fabric_code, web_code, FABRIC_CODE_ALIAS_MAP) and \
               items_match(excel_color, web_color, COLOR_ALIAS_MAP):
                match_indices.append(index)
        except (IndexError, ValueError, TypeError):
            continue
    return match_indices

def find_sum_combination(slots, target_qty):
    """Find quantity sum matches from empty slots."""
    for r in range(1, len(slots) + 1):
        for combo in itertools.combinations(slots, r):
            current_sum = sum(item['qty'] for item in combo)
            if abs(current_sum - target_qty) <= QUANTITY_TOLERANCE:
                return [item['index'] for item in combo]
    return []

def set_data_with_js(driver, row_index, col_name, value):
    """Set data in Handsontable using JavaScript with retries."""
    col_index = STATIC_COLUMN_MAP.get(col_name)
    if col_index is None:
        return True
    if value is None or pd.isna(value) or (isinstance(value, str) and not value.strip()):
        return True
    if isinstance(value, bool):
        js_value = str(value).lower()
    elif isinstance(value, (int, float)):
        js_value = value
    else:
        js_value = json.dumps(str(value))
    js_script = f"""
    try {{
        var hot_instance = document.querySelector('.handsontable').__hotInstance;
        if (!hot_instance && typeof $ !== 'undefined') {{
            hot_instance = $($('.handsontable')[0]).data('handsontable');
        }}
        if (hot_instance) {{
            hot_instance.setDataAtCell({row_index}, {col_index}, {js_value});
            return {{'success': true}};
        }} else {{
            return {{'success': false, 'message': 'Handsontable instance not found.'}};
        }}
    }} catch (e) {{
        return {{'success': false, 'message': e.toString()}};
    }}
    """
    max_attempts = 5
    for attempt in range(max_attempts):
        try:
            result = driver.execute_script(js_script)
            if result and result.get('success'):
                return True
            error_message = result.get('message', 'Unknown error') if result else 'No result from script'
            logging.warning(f"JS set attempt {attempt + 1} failed for '{col_name}': {error_message}")
            time.sleep(0.5)
        except Exception as e:
            logging.warning(f"JS execution error (attempt {attempt + 1}) for '{col_name}': {str(e)}")
            time.sleep(0.5)
    logging.error(f" -> ERROR (JS): Failed to input data in column '{col_name}' after retries.")
    return False

def get_data_with_js(driver, row_index, col_name):
    """Read clean data from a Handsontable cell using JavaScript with retries."""
    col_index = STATIC_COLUMN_MAP.get(col_name)
    if col_index is None:
        return None
    js_script = f"""
    try {{
        var hot_instance = document.querySelector('.handsontable').__hotInstance;
        if (!hot_instance && typeof $ !== 'undefined') {{
            hot_instance = $($('.handsontable')[0]).data('handsontable');
        }}
        if (hot_instance) {{
            return hot_instance.getDataAtCell({row_index}, {col_index});
        }} else {{
            return null;
        }}
    }} catch (e) {{
        return null;
    }}
    """
    max_attempts = 5
    for attempt in range(max_attempts):
        try:
            value = driver.execute_script(js_script)
            if value is not None:
                return value
            time.sleep(0.5)
        except Exception as e:
            logging.warning(f"JS get attempt {attempt + 1} failed for '{col_name}': {str(e)}")
            time.sleep(0.5)
    logging.error(f" -> ERROR: Failed to read data from column '{col_name}' after retries.")
    return None

def highlight_excel_row(sheet, row_index, color):
    """Color an Excel row."""
    try:
        row_range = sheet.range(f'A{row_index}').expand('right')
        row_range.color = color
    except Exception as e:
        logging.warning(f"Error coloring Excel row {row_index}: {str(e)}")

def format_date_for_input(date_obj):
    """Convert date to YYYY-MM-DD format, excluding time."""
    if date_obj is None or pd.isna(date_obj):
        return None
    try:
        return pd.to_datetime(date_obj).strftime('%Y-%m-%d')
    except (ValueError, TypeError):
        return None

def set_defect_reason_from_comment(driver, row_index, comment_text):
    """Set the correct reason from dropdown based on comment."""
    if not isinstance(comment_text, str) or not comment_text:
        return
    logging.info("INFO: Setting 'Issue 1 Defect Reason'...")
    comment_upper = comment_text.upper()
    problems = [p.strip() for p in re.split('[,&]', comment_upper)]
    target_option_text = None
    for rule in DEFECT_REASON_PRIORITY_LIST:
        for problem in problems:
            keywords = rule.get("keywords", [])
            exclusions = rule.get("exclusions", [])
            keyword_found = any(keyword in problem for keyword in keywords)
            if keyword_found:
                exclusion_found = any(exclusion in problem for exclusion in exclusions)
                if not exclusion_found:
                    target_option_text = rule["reason"]
                    logging.info(f" -> INFO: Matched rule '{target_option_text}' (problem: '{problem.lower()}').")
                    break
        if target_option_text:
            break
    if not target_option_text:
        logging.warning(f" -> WARNING: No Defect Reason found for Excel row #{row_index} comment.")
        return
    set_data_with_js(driver, row_index, 'Issue 1 Defect Reason', target_option_text)

def process_matched_rows(driver, row_indices, excel_row):
    """Central function to input data in one or multiple rows."""
    all_successful = True
    for row_index in row_indices:
        try:
            set_data_with_js(driver, row_index, 'Has Defect', True)
            time.sleep(0.5)
            shipped_qty_str = get_data_with_js(driver, row_index, 'Shipped Quantity')
            shipped_qty = float(str(shipped_qty_str).replace(',', '')) if shipped_qty_str else 0
            inspected_yards = float(excel_row.get('Inspected Yards', 0))
            final_impacted_qty = min(inspected_yards, shipped_qty)
            comment_text = excel_row.get('REASON OF FAIL')
            set_data_with_js(driver, row_index, 'Issue 1 Impacted Qty T1', final_impacted_qty)
            set_data_with_js(driver, row_index, 'Issue 1 Comments', comment_text)
            set_defect_reason_from_comment(driver, row_index, comment_text)
            arrival_date_str = format_date_for_input(excel_row.get('Inventory date'))
            if arrival_date_str:
                arrival_dt = datetime.strptime(arrival_date_str, '%Y-%m-%d')
                inspection_dt = arrival_dt + timedelta(days=1)
                if inspection_dt.weekday() == 4:  # Friday
                    inspection_dt += timedelta(days=1)
                inspection_date_str = inspection_dt.strftime('%Y-%m-%d')
            else:
                inspection_date_str = None
            set_data_with_js(driver, row_index, 'Arrival Date', arrival_date_str)
            set_data_with_js(driver, row_index, 'Inspection Date', inspection_date_str)
            set_data_with_js(driver, row_index, 'FG Original CRD', arrival_date_str)
            material_po = get_data_with_js(driver, row_index, 'Material PO #')
            material_color = get_data_with_js(driver, row_index, 'Material Color')
            set_data_with_js(driver, row_index, 'FG Master PO', material_po)
            set_data_with_js(driver, row_index, 'FG Style Color', material_color)
        except Exception as e:
            logging.error(f"Unexpected error processing row #{row_index + 1}: {str(e)}")
            all_successful = False
    return all_successful

def process_buyer(buyer_name, buyer_df, is_headless):
    buyer_name_clean = buyer_name.strip()
    logging.info(f"\n==================== Processing: Buyer '{buyer_name_clean}' ====================")
    results = {
        'success': [],
        'skipped': [],
        'fail': []
    }
    output_lines = []
    processed_rows = set()
    open_drivers = []
    buyer_excel_rows = set(buyer_df['excel_row_num'])
    links_to_process = BUYER_LINKS.get(buyer_name_clean)
    if not links_to_process:
        logging.warning(f"No links found in config.json for '{buyer_name_clean}'.")
        results['fail'] = list(buyer_excel_rows)
        return results['success'], results['skipped'], results['fail'], output_lines, open_drivers
    for link in links_to_process:
        if buyer_excel_rows.issubset(processed_rows):
            logging.info(f"All data found for buyer '{buyer_name_clean}'. Skipping remaining links.")
            break
        logging.info(f"\nINFO: Opening link: ...{link.split('hash=')[1][:15]}")
        driver = setup_driver(link, is_headless)
        if not driver:
            logging.warning("Could not open this link.")
            continue
        web_data = get_all_data_using_js(driver)
        if not web_data:
            driver.quit()
            continue
        match_found_on_this_link = False
        for _, excel_row in buyer_df.iterrows():
            excel_row_num = excel_row['excel_row_num']
            if excel_row_num in processed_rows:
                continue
            potential_matches = find_potential_matches(excel_row, web_data)
            if not potential_matches:
                continue
            empty_slots = []
            for index in potential_matches:
                has_defect = get_data_with_js(driver, index, 'Has Defect')
                if has_defect is None:
                    continue  # Skip if unable to read
                if not has_defect:
                    web_qty_str = get_data_with_js(driver, index, 'Shipped Quantity')
                    web_qty = float(str(web_qty_str).replace(',', '')) if web_qty_str else 0
                    empty_slots.append({'index': index, 'qty': web_qty})
            if potential_matches and not empty_slots:
                # All potential matches already have Defect set, consider skipped
                logging.info(f"INFO: Excel row #{excel_row_num} already processed (Has Defect set). Skipping.")
                results['skipped'].append(excel_row_num)
                processed_rows.add(excel_row_num)
                output_lines.append(f"SKIPPED | Buyer: {buyer_name_clean} | Excel Row: {excel_row_num} | Web Link: {link} | Potential Web Rows: {', '.join([str(i + 1) for i in potential_matches])}")
                match_found_on_this_link = True
                continue
            if not empty_slots:
                continue
            excel_qty = float(excel_row.get('Received Qty', 0))
            matched_indices = find_sum_combination(empty_slots, excel_qty)
            if matched_indices:
                match_found_on_this_link = True
                logging.info(f"INFO: Matched Excel row #{excel_row_num} with web rows {', '.join([str(i + 1) for i in matched_indices])}.")
                if process_matched_rows(driver, matched_indices, excel_row):
                    results['success'].append(excel_row_num)
                    processed_rows.add(excel_row_num)
                    output_lines.append(f"SUCCESS | Buyer: {buyer_name_clean} | Excel Row: {excel_row_num} | Web Link: {link} | Web Rows: {', '.join([str(i + 1) for i in matched_indices])}")
                else:
                    results['fail'].append(excel_row_num)
        if match_found_on_this_link:
            open_drivers.append(driver)
        else:
            driver.quit()
    # Add remaining unprocessed to fail
    unprocessed_rows = [r for r in buyer_excel_rows if r not in processed_rows]
    results['fail'].extend(unprocessed_rows)
    return results['success'], results['skipped'], results['fail'], output_lines, open_drivers

def main():
    setup_logging()
    logging.info("--- Final Dynamic Data Input Script (v37.0 - Efficient Link) ---")
    if not load_config():
        input("\nPress Enter to exit...")
        return
    run_headless_choice = input("=> Run in headless mode (without showing browser)? (yes/no): ").lower()
    is_headless = run_headless_choice == 'yes'
    visible_jobs, book, sheet = read_visible_excel_data()
    if not visible_jobs:
        if book:
            book.close()
        return
    df = pd.DataFrame(visible_jobs)
    grouped_by_buyer = df.groupby('Buyer')
    results_summary = {}
    all_output_lines = []
    all_open_drivers = []
    with concurrent.futures.ThreadPoolExecutor(max_workers=os.cpu_count()) as executor:
        future_to_buyer = {executor.submit(process_buyer, buyer_name, buyer_df, is_headless): buyer_name for buyer_name, buyer_df in grouped_by_buyer}
        for future in concurrent.futures.as_completed(future_to_buyer):
            buyer_name = future_to_buyer[future]
            try:
                success, skipped, fail, output_lines, open_drivers = future.result()
                results_summary[buyer_name] = {'success': success, 'skipped': skipped, 'fail': fail}
                all_output_lines.extend(output_lines)
                all_open_drivers.extend(open_drivers)
            except Exception as e:
                logging.error(f"Error processing buyer {buyer_name}: {str(e)}")
    # Write output.txt
    try:
        with open('output.txt', 'w', encoding='utf-8') as f:
            f.write('\n'.join(sorted(all_output_lines)))
            f.write('\n')
        logging.info("Output summary saved to output.txt.")
    except Exception as e:
        logging.error(f"Error writing output.txt: {str(e)}")
    # Final results
    logging.info("\n\n======================== Final Results ========================")
    for buyer, result in results_summary.items():
        logging.info(f"\nBuyer: {buyer}")
        if result['success']:
            logging.info(f" - ✅ Successfully input (Excel rows): {sorted(result['success'])}")
        if result['skipped']:
            logging.info(f" - ⏭️ Skipped (already processed) (Excel rows): {sorted(result['skipped'])}")
        if result['fail']:
            logging.info(f" - ❌ Not found or error (Excel rows): {sorted(result['fail'])}")
    logging.info("============================================================")
    # Highlight Excel rows
    all_success = set()
    all_skipped = set()
    for res in results_summary.values():
        all_success.update(res['success'])
        all_skipped.update(res['skipped'])
    for excel_row in visible_jobs:
        excel_row_num = excel_row['excel_row_num']
        if excel_row_num in all_success:
            highlight_excel_row(sheet, excel_row_num, COLOR_GREEN)
        elif excel_row_num in all_skipped:
            highlight_excel_row(sheet, excel_row_num, COLOR_BLUE)
        else:
            highlight_excel_row(sheet, excel_row_num, COLOR_YELLOW)
    try:
        if book:
            logging.info("\nSaving Excel file...")
            book.save()
            book.close()
            logging.info("Results saved to Excel file.")
    except Exception as e:
        logging.error(f"Error saving Excel file: {str(e)}")
    finally:
        if all_open_drivers:
            input("\nSuccessfully processed webpages remain open. Press Enter to close browsers...")
            for driver in all_open_drivers:
                driver.quit()
        else:
            input("\nPress Enter to close this window...")

if __name__ == "__main__":
    main()