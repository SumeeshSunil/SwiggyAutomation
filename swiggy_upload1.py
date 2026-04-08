import time
import os
import random
import pandas as pd
import pyautogui

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

# ================= CONFIG =================
excel_path = r"E:\SwiggyAutomation\items.xlsx"
url = "https://partner.swiggy.com/"
profile_path = r"E:\SwiggyAutomation\swiggy_profile"
image_folder = r"C:\Users\admin\Desktop\ZomatoSwiggy\Product images\JPEG"
WAIT_TIME = 30
# ==========================================


# ================= HUMAN BEHAVIOR =================
def human_delay(min_sec=0.5, max_sec=1.5):
    time.sleep(random.uniform(min_sec, max_sec))


def human_typing(element, text):
    element.clear()
    words = text.split(" ")

    for word in words:
        element.send_keys(word + " ")
        time.sleep(random.uniform(0.12, 0.30))
# ==================================================


# ================= HELPERS =================
def close_file_dialog_if_open():
    """
    Close native Windows file picker if it is open.
    This is useful when the file upload window remains open
    and blocks the Swiggy warning modal.
    """
    try:
        time.sleep(1.5)
        pyautogui.hotkey("alt", "f4")
        print("🪟 Tried closing file dialog with Alt+F4")
        time.sleep(2.5)
    except Exception as e:
        print(f"⚠ Could not close file dialog: {e}")


def click_ignore_and_submit_anyway(driver, timeout=10):
    """
    Wait for warning modal and click IGNORE & SUBMIT ANYWAY.
    """
    possible_xpaths = [
        "//*[contains(text(),'IGNORE & SUBMIT ANYWAY')]",
        "//*[contains(text(),'Ignore & Submit Anyway')]",
        "//*[contains(text(),'IGNORE & SUBMIT')]",
        "//*[contains(text(),'Ignore')]"
    ]

    for xpath in possible_xpaths:
        try:
            ignore_btn = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((By.XPATH, xpath))
            )
            human_delay(0.8, 1.5)
            driver.execute_script("arguments[0].click();", ignore_btn)
            print("⚠ Clicked IGNORE & SUBMIT ANYWAY")
            return True
        except Exception:
            continue

    print("ℹ No ignore warning modal appeared")
    return False


def wait_for_submit_modal_to_close(driver, timeout=10):
    """
    Wait until submit confirmation modal disappears.
    """
    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located((
                By.XPATH,
                "//*[contains(@class,'SubmitConfirmModal')]"
            ))
        )
    except Exception:
        pass


def safe_click(driver, element):
    """
    Click using JavaScript for better reliability.
    """
    driver.execute_script("arguments[0].click();", element)


def find_existing_item(driver, item_name):
    """
    Check whether item already exists in current category.
    """
    clean_item = item_name.lower().strip()

    existing_items = driver.find_elements(
        By.XPATH,
        f"//span[contains(@class,'Items__Name') and "
        f"contains(translate(normalize-space(.), "
        f"'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'), "
        f"'{clean_item}')]"
    )

    return len(existing_items) > 0
# ==========================================


# ===== LOAD EXCEL =====
df = pd.read_excel(excel_path)
df.iloc[:, 0] = df.iloc[:, 0].ffill()
df = df[[df.columns[0], df.columns[2], df.columns[3], df.columns[6]]]
df.columns = ["Category", "Item", "Description", "Price"]
df = df[df["Item"].notna()]

# ===== CHROME SETUP =====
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

print("🔐 Login manually & select outlet.")
input("Press ENTER to start automation...")

current_category = None
item_counter = 0

# ================= MAIN LOOP =================
for index, row in df.iterrows():
    try:
        category_name = str(row["Category"]).strip()
        item_name = str(row["Item"]).strip()
        description = str(row["Description"]).strip()
        price = str(row["Price"]).strip()

        print(f"📂 {category_name} ➜ {item_name}")

        # ===== CATEGORY SWITCH =====
        if category_name != current_category:
            category_element = wait.until(EC.element_to_be_clickable((
                By.XPATH,
                f"//span[contains(@class,'ListItem__Name') and "
                f"translate(normalize-space(text()), "
                f"'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz')="
                f"'{category_name.lower()}']"
            )))
            safe_click(driver, category_element)
            human_delay(1.5, 2.5)
            current_category = category_name

        # ===== DUPLICATE CHECK =====
        if find_existing_item(driver, item_name):
            print(f"⏩ Skipping existing: {item_name}")
            continue

        # ===== CLICK ADD NEW =====
        add_new = wait.until(EC.element_to_be_clickable((
            By.XPATH,
            "//div[contains(@class,'ITEM_LIST_COLUMN')]//button[contains(text(),'Add New')]"
        )))
        safe_click(driver, add_new)
        human_delay(1.5, 2.5)

        # ===== WAIT FOR SIDE PANEL =====
        wait.until(EC.presence_of_element_located((
            By.XPATH,
            "//div[@role='dialog' and @aria-modal='true']"
        )))

        # ===== ITEM NAME =====
        name_input = wait.until(EC.presence_of_element_located(
            (By.XPATH, "//input[@data-testid='item-name']")
        ))
        human_typing(name_input, item_name)
        human_delay()

        # ===== DESCRIPTION =====
        desc_input = wait.until(EC.presence_of_element_located(
            (By.XPATH, "//textarea[@data-testid='item-description']")
        ))
        desc_input.clear()
        desc_input.send_keys(description)
        human_delay()

        # ===== PRICE =====
        price_input = wait.until(EC.presence_of_element_located(
            (By.XPATH, "(//input[@name='itemPrice'])[1]")
        ))
        human_typing(price_input, price)
        human_delay()

        # ===== GST =====
        gst_dropdown = wait.until(EC.presence_of_element_located((By.NAME, "itemGST")))
        Select(gst_dropdown).select_by_value("5")
        human_delay()

        # ===== IMAGE UPLOAD =====
        image_upload_failed = False

        try:
            image_file_name = item_name.replace(" - ", "-") + ".jpg"
            image_path = os.path.join(image_folder, image_file_name)

            if os.path.exists(image_path):
                print(f"🖼 Uploading: {image_file_name}")

                image_input = wait.until(
                    EC.presence_of_element_located((By.ID, "food"))
                )
                image_input.send_keys(image_path)

                try:
                    popup_submit = WebDriverWait(driver, 5).until(
                        EC.element_to_be_clickable((
                            By.XPATH,
                            "//button[contains(@class,'pyxl-primary-btn')]"
                        ))
                    )
                    human_delay()
                    popup_submit.click()
                    human_delay(1.0, 2.0)
                    print("✅ Image upload popup submitted")
                except Exception:
                    print("⚠ Image crop/confirm popup not shown or not clickable")

            else:
                print(f"⚠ Image not found: {image_file_name}")
                image_upload_failed = True

        except Exception as e:
            print(f"⚠ Image upload failed: {e}")
            image_upload_failed = True

            # If native file window is stuck open, close it
            close_file_dialog_if_open()

        # ===== FINAL SUBMIT =====
        submit_btn = wait.until(EC.presence_of_element_located((
            By.CSS_SELECTOR,
            "button[data-testid='item-submit-button']"
        )))
        wait.until(lambda d: submit_btn.get_attribute("disabled") in [None, "false"])

        human_delay(1.0, 2.0)
        safe_click(driver, submit_btn)
        print("📤 Clicked final submit")

        # ===== HANDLE REJECTED / MISSING IMAGE WARNING =====
        try:
            # Close any native file dialog still blocking browser
            close_file_dialog_if_open()
        except Exception:
            pass

        # Wait for modal and click ignore if it appears
        click_ignore_and_submit_anyway(driver, timeout=10)

        # ===== WAIT FOR MODAL CLOSE =====
        wait_for_submit_modal_to_close(driver, timeout=10)

        # ===== HUMAN BREAK EVERY 5 ITEMS =====
        item_counter += 1
        if item_counter % 5 == 0:
            print("☕ Taking small human break...")
            human_delay(3, 6)

        human_delay()

    except Exception as e:
        print(f"❌ Error while processing item '{row.get('Item', 'Unknown')}': {e}")
        try:
            close_file_dialog_if_open()
        except Exception:
            pass
        continue

print("🎉 All items processed successfully!")