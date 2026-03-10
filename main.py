import requests
from bs4 import BeautifulSoup
import pandas as pd
import openpyxl
import os
from datetime import datetime
from dateutil.relativedelta import relativedelta
import time
from tqdm import tqdm

URL = "https://wuedata.water.ca.gov/awwa_plans"
FILE_NAME = "out.html"
FILE_URL_START = "https://wuedata.water.ca.gov"

CURRENT_DATE = datetime(2026, 1, 1)

MAX_RETRIES = 3
RETRY_DELAY = 0.5
LOG_FILE = "log.txt"

"""
For every sheet, if Unit Real Losses on Dashboard >= 16 and the date of the sheet is within last 3 years
Then record the sheet's contacts etc (name, phone, email etc), include the data
convert everything into an excel sheet
"""

def log(msg):
    """Write a message to the log file."""
    with open(LOG_FILE, 'a', encoding='utf-8') as f:
        f.write(msg + '\n')

def get_start_date(row):
    """Extract the third date column (index 5) from a row."""
    date_tds = row.find_all('td')
    if len(date_tds) < 7:
        return None
    
    date_str = date_tds[5].get_text(strip=True)  # 3rd date is index 6 (12/31/2022)
    try:
        return datetime.strptime(date_str, '%m/%d/%Y')
    except ValueError:
        return None

def get_end_date(row):
    """Extract the third date column (index 6) from a row."""
    date_tds = row.find_all('td')
    if len(date_tds) < 7:
        return None
    
    date_str = date_tds[6].get_text(strip=True)  # 3rd date is index 6 (12/31/2022)
    try:
        return datetime.strptime(date_str, '%m/%d/%Y')
    except ValueError:
        return None
    
def get_row_data(row):
    tds = row.find_all('td')
    if len(tds) < 7:
        return None
    
    pws_id = tds[1].get_text(strip=True)
    
    start_date_str = tds[5].get_text(strip=True)
    start_date = None
    try:
        start_date = datetime.strptime(start_date_str, '%m/%d/%Y')
    except ValueError:
        return None, None, None
    
    
    end_date_str = tds[6].get_text(strip=True)
    end_date = None
    try:
        end_date = datetime.strptime(end_date_str, '%m/%d/%Y')
    except ValueError:
        return None, None, None
    
    return pws_id, start_date, end_date
    


def is_within_3_years(row_date, given_date):
    """Check if row_date is within 3 years of given_date."""
    cutoff = given_date - relativedelta(years=3)
    return cutoff <= row_date <= given_date

def get_sheet_as_df(wb, sheet_name):
    """Read an openpyxl worksheet into a DataFrame using cached values."""
    ws = wb[sheet_name]
    data = list(ws.values)
    if not data:
        return pd.DataFrame()
    columns = data[0]
    return pd.DataFrame(data[1:], columns=columns)

def process_worksheet(file_path):
    """Return information found only in the excel sheet, including contact name, email, phone number, unit real loss"""
    # Use data_only=True to get cached cell values instead of formulas
    wb = openpyxl.load_workbook(file_path, data_only=True)
    try:
        ws_start = wb["Start Page"]
        ws_dash = wb["Dashboard"]

        # cell number is found manually, assuming all sheets share exact same format
        utility_name = str(ws_start['AB9'].value)
        contact_name = str(ws_start['AB10'].value)
        email = str(ws_start['AB11'].value)
        phone_number = str(ws_start['AB12'].value)
        unit_real_losses = float(ws_dash['AU29'].value)
        
        wb.close()

        return utility_name, contact_name, email, phone_number, unit_real_losses
    except:
        return None, None, None, None, None

def download_file(href, output_dir='./saved'):
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        'Accept-Language': 'en-US,en;q=0.5',
        'Referer': 'https://wuedata.water.ca.gov/awwa_plans',
    }
    time.sleep(0.1)
    response = requests.get(href, headers=headers, stream=True)
    
    # Get filename from Content-Disposition header or URL
    content_disp = response.headers.get('content-disposition', '')
    if 'filename=' in content_disp:
        filename = content_disp.split('filename=')[-1].strip('"')
    else:
        filename = href.split('/')[-1].split('?')[0]  # strip query params
    
    # Fallback: infer extension from Content-Type
    if '.' not in filename:
        ext_map = {
            'application/pdf': '.pdf',
            'application/vnd.openxmlformats-officedocument.wordprocessingml.document': '.docx',
            'application/msword': '.doc',
            'application/vnd.ms-excel': '.xls',
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': '.xlsx',
            'text/csv': '.csv',
            'application/zip': '.zip',
        }
        content_type = response.headers.get('content-type', '').split(';')[0]
        filename += ext_map.get(content_type, '.bin')

    os.makedirs(output_dir, exist_ok=True)

    filepath = f"{output_dir}/{filename}"
    
    with open(filepath, 'wb') as f:
        for chunk in response.iter_content(chunk_size=8192):
            f.write(chunk)
    
    log(f"Saved: {filepath}")
    return filepath

def main():
    # Clear log file at the start of each run
    open(LOG_FILE, 'w').close()

    html_content = None
    try:
        with open(FILE_NAME, 'r', encoding='utf-8') as file:
            html_content = file.read()

    except FileNotFoundError:
        try:
            log("Downloading from webpage")
            response = requests.get(URL)
            # Check if the request was successful
            response.raise_for_status() 
            
            html_content = response.text

        except requests.exceptions.RequestException as e:
            log(f"An error occurred: {e}")

    if html_content is None:
        log("Failed to retrieve webpage")
        return

    soup = BeautifulSoup(html_content, 'html.parser')

    result_df = pd.DataFrame({
        'utility_name':     pd.Series(dtype='str'),
        'PWS_ID':           pd.Series(dtype='str'),
        'contact_name':     pd.Series(dtype='str'),
        'email':            pd.Series(dtype='str'),
        'phone_number':     pd.Series(dtype='str'),
        'audit_start_date': pd.Series(dtype='object'),
        'audit_end_date':   pd.Series(dtype='object'),
        'unit_real_loss':   pd.Series(dtype='float'),
        'sheet_link':       pd.Series(dtype='str'),
    })

    rows = soup.find_all('tr')
    data_rows = rows[2:]

    collected_rows = []
    for row in tqdm(data_rows, desc="Processing rows", file=__import__('sys').stdout):
        # --- Date filter ---
        pws_id, start_date, end_date = get_row_data(row)
        if end_date is None:
            continue
        if not is_within_3_years(end_date, CURRENT_DATE):
            log(f"Skipping row — date {end_date.date()} not within 3 years of {CURRENT_DATE.date()}")
            continue

        # --- Get file ---
        spreadsheet_link = row.find('a', string='View Spreadsheet')
        if not spreadsheet_link:
            continue

        href = spreadsheet_link['href']
        downloaded_path = None

        for attempt in range(MAX_RETRIES):
            downloaded_path = download_file(f"{FILE_URL_START}{href}")
            
            if not downloaded_path.endswith(".bin"):
                break  # success
            
            log(f"Got .bin file, attempt {attempt + 1}/{MAX_RETRIES}, retrying in {RETRY_DELAY}s...")
            time.sleep(RETRY_DELAY)

        if downloaded_path is None or downloaded_path.endswith(".bin"):
            log(f"Failed to download after {MAX_RETRIES} attempts, skipping row.")
            continue  # skip to next row in the for loop

        # --- Process ---
        utility_name, contact_name, email, phone_number, unit_real_losses = process_worksheet(downloaded_path)

        if utility_name is None or contact_name is None or email is None or phone_number is None or unit_real_losses is None:
            log(f"Failed to process worksheet {spreadsheet_link}, skipping")
            continue

        log(f"Sheet data: {utility_name}, {contact_name}, {email}, {phone_number}, {unit_real_losses}")

        if unit_real_losses >= 16:
            collected_rows.append({
                'utility_name': utility_name,
                'PWS_ID': pws_id,
                'contact_name': contact_name,
                'email': email,
                'phone_number': phone_number,
                'audit_start_date': start_date.date(),
                'audit_end_date': end_date.date(),
                'unit_real_loss': unit_real_losses,
                'sheet_link': f"{FILE_URL_START}{href}"
            })

        # --- Clean up ---
        if os.path.exists(downloaded_path):
            os.remove(downloaded_path)
            log(f"Deleted: {downloaded_path}")
        else:
            log("File not found")
        
    # --- Put everything in result excel ---
    result_df = pd.concat([result_df, pd.DataFrame(collected_rows)], ignore_index=True)
    result_df.to_excel('matched.xlsx', sheet_name='Results', index=False)
    return


if __name__ == "__main__":
    main()