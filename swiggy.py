import time
import random
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

# ================= CONFIG =================
EXCEL_FILE = r"E:\SwiggyAutomation\JAN SWIGGY.xlsx"
PROFILE_PATH = r"E:\SwiggyAutomation\swiggy_profile"
WAIT_TIME = 25

def human_delay(a=1.5, b=2.5):
    time.sleep(random.uniform(a, b))

# ============== CHROME SETUP =================
options = Options()
options.add_argument("--start-maximized")
options.add_argument(f"--user-data-dir={PROFILE_PATH}")
options.add_argument("--profile-directory=Default")

driver = webdriver.Chrome(
    service=Service(ChromeDriverManager().install()),
    options=options
)

wait = WebDriverWait(driver, WAIT_TIME)
driver.get("https://partner.swiggy.com/food/pastorders")

print("🚀 Please navigate to 'Past Orders' manually.")
input(">>> Press Enter here once page is ready and logged in...")

# ============== LOAD DATA =================
df = pd.read_excel(EXCEL_FILE)

# ============== MAIN LOOP =================
for index, row in df.iterrows():
    # Reading from the first column (Index 0)
    outlet_id = str(row.iloc[0]).strip()
    if outlet_id.lower() == "nan" or not outlet_id:
        continue

    print(f"\n🏪 [{index + 1}/{len(df)}] Processing: {outlet_id}")

    try:
        # 1. CHANGE OUTLET
        change_btn_xpath = "//span[contains(text(), 'Change Outlet')] | //button[.//span[text()='Change Outlet']]"
        change_btn = wait.until(EC.element_to_be_clickable((By.XPATH, change_btn_xpath)))
        driver.execute_script("arguments[0].click();", change_btn)
        human_delay(2, 3)

        # 2. SEARCH & SELECT OUTLET
        search_icon = wait.until(EC.element_to_be_clickable((By.XPATH, "//h4[text()='All Outlets']/following-sibling::button")))
        driver.execute_script("arguments[0].click();", search_icon)
        
        search_input = wait.until(EC.visibility_of_element_located((By.XPATH, "//input[@placeholder='Search']")))
        search_input.click()
        driver.execute_script("arguments[0].value = '';", search_input) 
        search_input.send_keys(outlet_id)
        human_delay(2, 3)

        # Click the view button for the specific outlet ID
        view_button_xpath = f"//h4[text()='{outlet_id}']/ancestor::div[contains(@class,'pgIvYyQNFVtBCqbQ12FQ')]//button"
        view_button = wait.until(EC.element_to_be_clickable((By.XPATH, view_button_xpath)))
        driver.execute_script("arguments[0].click();", view_button)
        human_delay(5, 6)

        # 3. INTERACT WITH CALENDAR (January 2026)
        print("📅 Navigating Calendar to January...")
        from_box = wait.until(EC.element_to_be_clickable((By.XPATH, "//label[text()='FROM']/following-sibling::input")))
        from_box.click()
        human_delay(1, 1.5)

        # Click Previous Month if necessary to find January
        prev_month = wait.until(EC.element_to_be_clickable((By.CLASS_NAME, "DayPicker-NavButton--prev")))
        prev_month.click()
        human_delay(1, 1.5)

        # Use contains(@aria-label) to handle potential extra spaces in the label
        jan_1 = wait.until(EC.element_to_be_clickable((By.XPATH, "//div[contains(@aria-label, 'Jan 01 2026')]")))
        jan_1.click()
        human_delay(0.5, 1)

        jan_31 = wait.until(EC.element_to_be_clickable((By.XPATH, "//div[contains(@aria-label, 'Jan 31 2026')]")))
        jan_31.click()
        
        print("⏳ Waiting for data to refresh...")
        human_delay(5, 8) 

        # 4. VIEW MORE LOOP (Expand all orders)
        while True:
            try:
                view_more = driver.find_elements(By.XPATH, "//button[contains(text(),'View More')]")
                if not view_more or not view_more[0].is_displayed():
                    break
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", view_more[0])
                human_delay(1, 1.5)
                view_more[0].click()
                human_delay(2, 3)
            except:
                break

        # Scroll to top to ensure all elements are active in DOM
        driver.execute_script("window.scrollTo(0, 0);")
        human_delay(1, 2)

        # 5. COUNT STATUSES (Fixed with partial text matching for spans)
        # Using contains() is safer than text()='' for dynamic web content
        correct = len(driver.find_elements(By.XPATH, "//span[contains(text(), 'Food Ready Correct')]"))
        early = len(driver.find_elements(By.XPATH, "//span[contains(text(), 'Food Ready Pressed early')]"))
        not_pressed = len(driver.find_elements(By.XPATH, "//span[contains(text(), 'Food Ready Not pressed')]"))

        print(f"📊 {outlet_id} Results: Correct={correct}, Early={early}, Not Pressed={not_pressed}")

        # 6. SAVE TO EXCEL
        df.at[index, "Food Ready Correct"] = correct
        df.at[index, "Food Ready Pressed early"] = early
        df.at[index, "Food Ready Not Pressed"] = not_pressed
        
        # Save after every outlet to prevent data loss if script crashes
        df.to_excel(EXCEL_FILE, index=False)

        # 7. REFRESH & RESET
        driver.refresh()
        human_delay(4, 5)

    except Exception as e:
        print(f"⚠️ Error on {outlet_id}: {e}")
        driver.refresh()
        human_delay(5, 7)

print("\n🎉 ALL OUTLETS PROCESSED SUCCESSFULLY")
driver.quit()