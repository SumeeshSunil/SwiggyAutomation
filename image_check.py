import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

# ================= CONFIG =================
distributor_path = r"E:\SwiggyAutomation\distributor.xlsx"
url = "https://partner.swiggy.com/"
profile_path = r"E:\SwiggyAutomation\swiggy_profile"
WAIT_TIME = 25 
# ==========================================

options = Options()
options.add_argument("--start-maximized")
options.add_argument("--disable-notifications")
options.add_argument(f"--user-data-dir={profile_path}")
options.add_argument("--profile-directory=Default")

driver = webdriver.Chrome(
    service=Service(ChromeDriverManager().install()),
    options=options
)

wait = WebDriverWait(driver, WAIT_TIME)
driver.get(url)

print("🔐 Please login. Once you are on the main dashboard, press ENTER here.")
input("Press ENTER to start the automation...")

# ================= READ DISTRIBUTOR EXCEL =================
df_outlets = pd.read_excel(distributor_path)
outlet_ids = df_outlets.iloc[:, 0].dropna().astype(str).tolist()

all_results = []

# ================= OUTLET SELECT FUNCTION =================
def select_outlet(outlet_id):
    print(f"\n🔄 Switching to Outlet: {outlet_id}")
    
    change_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "//span[contains(text(),'Change Outlet')]")))
    driver.execute_script("arguments[0].click();", change_btn)

    search_icon_xpath = "//h4[text()='All Outlets']/following-sibling::button"
    search_icon = wait.until(EC.element_to_be_clickable((By.XPATH, search_icon_xpath)))
    driver.execute_script("arguments[0].click();", search_icon)

    search_input = wait.until(EC.visibility_of_element_located((By.XPATH, "//input[@placeholder='Search']")))
    search_input.send_keys(Keys.CONTROL + "a")
    search_input.send_keys(Keys.BACKSPACE)
    search_input.send_keys(outlet_id)
    time.sleep(2) 

    view_btn_xpath = f"//h4[text()='{outlet_id}']/ancestor::div[contains(@class,'pgIvYyQ')]//button"
    try:
        view_btn = wait.until(EC.element_to_be_clickable((By.XPATH, view_btn_xpath)))
        if "ACTIVE" in view_btn.text.upper():
            search_input.send_keys(Keys.ESCAPE)
        else:
            driver.execute_script("arguments[0].click();", view_btn)
    except:
        search_input.send_keys(Keys.ENTER)

    time.sleep(5)

# ================= IMAGE AUDIT FUNCTION =================
def audit_current_outlet(outlet_id):
    try:
        wait.until(EC.presence_of_element_located((By.XPATH, "//span[contains(@class,'ListItem__Name')]")))
        categories_els = driver.find_elements(By.XPATH, "//span[contains(@class,'ListItem__Name')]")
    except:
        print("❌ No categories found.")
        return

    total_categories = len(categories_els)
    print(f"📂 Total Categories Found: {total_categories}\n")

    for c in range(total_categories):
        # PROTECT INDEX: Re-fetch and check length
        current_cats = driver.find_elements(By.XPATH, "//span[contains(@class,'ListItem__Name')]")
        if c >= len(current_cats): break 

        category_name = current_cats[c].text.strip()
        print(f"\n📁 Category: {category_name}")

        driver.execute_script("arguments[0].click();", current_cats[c])
        time.sleep(2)

        # Get Items
        item_names_els = driver.find_elements(By.XPATH, "//span[contains(@class,'Items__Name')]")
        edit_buttons_els = driver.find_elements(By.XPATH, "//button[contains(@class,'Items__Edit')]")

        total_items = min(len(item_names_els), len(edit_buttons_els))
        
        if total_items == 0:
            print("   ⚠️ No items found. Skipping...")
            continue

        print(f"   ➜ Items Found: {total_items}")

        for i in range(total_items):
            # PROTECT INDEX: Re-fetch and check length
            names = driver.find_elements(By.XPATH, "//span[contains(@class,'Items__Name')]")
            btns = driver.find_elements(By.XPATH, "//button[contains(@class,'Items__Edit')]")
            
            if i >= len(names) or i >= len(btns):
                print(f"   ⚠️ Item index {i} disappeared. Moving to next.")
                break

            item_name = names[i].text.strip()
            print(f"      🔍 Checking: {item_name}")

            driver.execute_script("arguments[0].click();", btns[i])

            try:
                wait.until(EC.presence_of_element_located((By.XPATH, "//div[@role='dialog']")))
                time.sleep(1)

                upload_text = driver.find_elements(By.XPATH, "//p[contains(text(),'Upload from gallery')]")
                image_status = "No" if upload_text else "Yes"

                print(f"         ➜ Image Exists: {image_status}")

                all_results.append({
                    "Outlet ID": outlet_id, "Category": category_name,
                    "Item Name": item_name, "Image Exists": image_status
                })

                # Close Modal
                cancel_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[@data-testid='item-cancel-button']")))
                driver.execute_script("arguments[0].click();", cancel_btn)
                
                time.sleep(1)
                confirm_els = driver.find_elements(By.XPATH, "//div[text()='Confirm']")
                if confirm_els:
                    driver.execute_script("arguments[0].click();", confirm_els[0])
            except Exception as e:
                print(f"      ⚠️ Failed to check item: {item_name}")
            
            time.sleep(1.5)

# ================= MAIN LOOP =================
for outlet_id in outlet_ids:
    try:
        print(f"\n🚀 Processing: {outlet_id}")
        driver.refresh()
        time.sleep(5) 
        select_outlet(outlet_id)
        audit_current_outlet(outlet_id)
    except Exception as e:
        print(f"❌ Error with {outlet_id}: {e}")
        continue

df_final = pd.DataFrame(all_results)
df_final.to_excel("Swiggy_Image_Audit_Report.xlsx", index=False)
print("\n🎉 Done! Report saved.")
driver.quit()