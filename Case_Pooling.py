import os
import time
from tkinter import Tk, filedialog
import pandas as pd
from openpyxl import load_workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
import xlwings as xw



def choose_excel_file():
    """Open a file dialog to select an Excel macro-enabled file."""
    root = Tk()
    root.withdraw()
    return filedialog.askopenfilename(title="Select an Excel File", filetypes=[("Excel files", "*.xlsx *.xls *.xlsm")])

def lexis_checking(raw_data, excel_file_path, options):
    CASE_NAME = []
    MNC = []
    BC_NUMBER = []

    MAX_RETRIES = 10

    driver = webdriver.Chrome(options=options)
    # driver = webdriver.Edge()
    driver.get("https://advance.lexis.com/")
    # driver.execute_script("document.body.style.zoom='65%'")
    driver.minimize_window()
    wait = WebDriverWait(driver, 20)
    dom_user = os.environ.get('LX_UserName')
    dom_user_pass = os.environ.get('LX_Password')
    MAX_RETRIES = 10

    for i in range(MAX_RETRIES):
            try:
                user_id = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#userid")))
                user_id.send_keys(dom_user, Keys.ENTER)
                break
            except Exception as e:
                if i == MAX_RETRIES - 1:
                    raise
                print(f"Stale element caught. Retrying (//*[@id='userid']) {i+1}/{MAX_RETRIES}...")
                print("-" * 64)
    for i in range(MAX_RETRIES):
        try:
            password = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="password"]')))
            password.send_keys(dom_user_pass, Keys.ENTER)
            break
        except Exception as e:
            if i == MAX_RETRIES - 1:
                raise
            print(f"Stale element caught. Retrying (//*[@id='password']) {i+1}/{MAX_RETRIES}...")
            print("-" * 64)

    search_val = raw_data['MNC'].iloc[0]
    print(search_val)
    for i in range(MAX_RETRIES):
        try:
            search_box = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="searchTerms"]')))
            search_box.send_keys(search_val, Keys.ENTER)
            time.sleep(2.75)
            break
        except Exception as e:
            if i == MAX_RETRIES - 1:
                raise
            print(f"Stale element caught. Retrying (//*[@id='searchTerms']) {i+1}/{MAX_RETRIES}...")
            print("-" * 64)

    for index, row in raw_data.iterrows():
        search_doc_item = row['MNC']
        print(f'Checking {search_doc_item}...')
        for i in range(MAX_RETRIES):
                try:
                    search_box = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="searchTerms"]')))
                    search_box.send_keys(Keys.CONTROL + "a", Keys.DELETE)
                    search_box.send_keys(search_doc_item, Keys.ENTER)
                    time.sleep(2.75)
                    break
                except Exception as e:
                    if i == MAX_RETRIES - 1:
                        raise
                    print(f"Stale element caught. Retrying (//*[@id='searchTerms']) {i+1}/{MAX_RETRIES}...")

        for i in range(MAX_RETRIES):
            try:
                case_title = driver.find_elements(By.XPATH, '//*[@id="SS_DocumentTitle"]')
                case_title_text = case_title[0].text if case_title else "N/A"
                case_title_text = case_title_text.split(" BC")[0] if " BC" in case_title_text else case_title_text
                case_bc_number = driver.find_elements(By.XPATH, '//*[@id="document"]/section/div/aside/span/a[2]')
                case_bc_number_text = case_bc_number[0].text if case_bc_number else "N/A"
                if case_bc_number_text == "N/A":
                    case_bc_number_element = driver.find_elements(By.XPATH, '//*[@id="SS_DocumentTitle"]/span')
                    if case_bc_number_element:
                        case_bc_number_text = case_bc_number_element[0].text
                        
                        if "BC" in case_bc_number_text:
                            case_bc_number_text = case_bc_number_text.split()[-1]  # Get the last word
                        else:
                            case_bc_number_text = "N/A" 

                print(f'Case Title: {case_title_text}\nMNC: {search_doc_item}\nBC Number: {case_bc_number_text}')
                print("-" * 64)
                title_link = driver.find_elements(By.XPATH, '//*[@id="document"]/section/div/aside/span/a[1]')
                if title_link and title_link[0]:
                    try:
                        title_link[0].click()
                        time.sleep(1.75)
                    except Exception as e:
                        print(f"Error clicking title link: {e}")

                btn_downloadcase = driver.find_elements(By.XPATH, '//*[@id="SS_DocumentButtons"]/button[2]')
                if btn_downloadcase and btn_downloadcase[0]:
                    try:
                        btn_downloadcase[0].click()
                        time.sleep(1.75)
                        break
                    except Exception as e:
                        print(f"Error clicking download button: {e}")

            except Exception as e:
                if i == MAX_RETRIES - 1:
                    raise
                print(f"Stale element caught. Retrying (//*[@id='searchTerms']) {i+1}/{MAX_RETRIES}...")
            
        CASE_NAME.append(case_title_text)
        MNC.append(search_doc_item)
        BC_NUMBER.append(case_bc_number_text)
    data_scrape = pd.DataFrame({
        'CASE_NAME': CASE_NAME,
        'MNC': MNC,
        'BC_NUMBER': BC_NUMBER
    })

    sheet_name_ = "Main"
    wb = xw.Book(excel_file_path)

    # Check if the sheet exists
    if sheet_name_ not in [sheet.name for sheet in wb.sheets]:
        print(f"❌ Sheet '{sheet_name_}' not found.")
        wb.close()
        exit()

    ws = wb.sheets[sheet_name_]
    start_row = 2
    start_col = 1

    # Write data to the sheet
    for i, row in enumerate(data_scrape.itertuples(index=False, name=None), start=start_row):
        for j, value in enumerate(row, start=start_col):
            ws.cells(i, j).value = value

    # Save and close the workbook
    wb.save()
    wb.close()
    driver.quit()
    
if __name__ == "__main__":
    #os.environ["SE_DRIVER_MIRROR_URL"] = "https://msedgedriver.microsoft.com"
    options = Options()
    options.add_argument("--force-device-scale-factor=0.65")
    options.add_argument("--start-maximized")

    excel_file_path = choose_excel_file()

    raw_data = pd.read_excel(excel_file_path, engine='openpyxl', sheet_name='Main', usecols='B')
    raw_data = raw_data.dropna()
    lexis_checking(raw_data, excel_file_path, options)
    print("-" * 64)
    print("All Done!")
    print("-" * 64)
