import re
import time
import random
import traceback
import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import (
    TimeoutException,
    StaleElementReferenceException,
    NoSuchElementException,
)
from webdriver_manager.chrome import ChromeDriverManager

# ================= CONFIG =================
excel_path = r"E:\SwiggyAutomation\items.xlsx"
url = "https://partner.swiggy.com/"
profile_path = r"E:\SwiggyAutomation\swiggy_profile"
WAIT_TIME = 30
MATCH_THRESHOLD = 0.75   # 75% minimum match
USE_HEADLESS = False
# ==========================================


# ================= HUMAN DELAY =================
def human_delay(min_sec=0.4, max_sec=1.1):
    time.sleep(random.uniform(min_sec, max_sec))


# ================= TEXT HELPERS =================
def safe_str(value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def normalize_spaces(text):
    return re.sub(r"\s+", " ", safe_str(text)).strip()


def clean_text(text):
    """
    lowercase + remove special chars + normalize spaces
    """
    text = safe_str(text).lower()
    text = re.sub(r"[₹,]", " ", text)
    text = re.sub(r"[\[\]\(\)\-_/]", " ", text)
    text = re.sub(r"[^a-z0-9\s]", " ", text)
    text = normalize_spaces(text)
    return text


def compact_text(text):
    """
    lowercase + remove all spaces/special chars
    """
    text = safe_str(text).lower()
    text = re.sub(r"[^a-z0-9]", "", text)
    return text


def extract_volume(text):
    """
    Extract quantity like:
    75ML, 125ML, 500ML, 1000ML, 1L, 4L, 4000 ML
    """
    text = safe_str(text).upper().replace(" ", "")
    match = re.search(r"(\d+(?:\.\d+)?)(ML|L)", text)
    if match:
        return f"{match.group(1)}{match.group(2)}"
    return ""


def get_meaningful_words(text):
    """
    Split to meaningful searchable words.
    """
    text = clean_text(text)

    stop_words = {
        "ice", "cream", "icecream",
        "flavour", "flavor",
        "the", "and", "with", "of",
        "lazza", "premium", "classic",
        "pack", "cups", "cup"
    }

    words = [w for w in text.split() if w not in stop_words and len(w) > 1]
    return words


def word_match_ratio(excel_name, swiggy_name):
    """
    Match Excel words against Swiggy words.
    Allows compact comparison for spacing/special-char differences.
    """
    excel_words = get_meaningful_words(excel_name)
    swiggy_words = get_meaningful_words(swiggy_name)

    if not excel_words or not swiggy_words:
        return 0

    matched = 0
    used_swiggy_indexes = set()
    swiggy_compact_full = compact_text(swiggy_name)

    for ew in excel_words:
        ew_compact = compact_text(ew)
        found = False

        for i, sw in enumerate(swiggy_words):
            if i in used_swiggy_indexes:
                continue

            sw_compact = compact_text(sw)

            if ew_compact == sw_compact:
                matched += 1
                used_swiggy_indexes.add(i)
                found = True
                break

            if ew_compact and sw_compact and (ew_compact in sw_compact or sw_compact in ew_compact):
                matched += 1
                used_swiggy_indexes.add(i)
                found = True
                break

        # fallback
        if not found and ew_compact and ew_compact in swiggy_compact_full:
            matched += 1

    return matched / max(1, len(excel_words))


def is_good_match(excel_name, swiggy_name):
    """
    Rules:
    1. If both have volume and differ => reject
    2. Need at least 75% meaningful match
    """
    excel_vol = extract_volume(excel_name)
    swiggy_vol = extract_volume(swiggy_name)

    if excel_vol and swiggy_vol and excel_vol != swiggy_vol:
        return False, 0

    ratio = word_match_ratio(excel_name, swiggy_name)
    return ratio >= MATCH_THRESHOLD, ratio


def clean_price_value(value):
    text = safe_str(value)
    text = re.sub(r"[^\d.]", "", text)
    if not text:
        return ""

    try:
        num = float(text)
        return f"{num:.2f}".rstrip("0").rstrip(".")
    except:
        return text


# ================= LOAD EXCEL =================
df = pd.read_excel(excel_path)

# Fill category downward
df.iloc[:, 0] = df.iloc[:, 0].ffill()

# Current mapping:
# 0 -> Category
# 2 -> Item
# 3 -> Description
# 6 -> Price
df = df[[df.columns[0], df.columns[2], df.columns[3], df.columns[6]]]
df.columns = ["Category", "Item", "Description", "Price"]

df = df[df["Item"].notna()].copy()

df["Category"] = df["Category"].apply(safe_str)
df["Item"] = df["Item"].apply(safe_str)
df["Description"] = df["Description"].apply(safe_str)
df["Price"] = df["Price"].apply(clean_price_value)

# Remove rows where item blank after cleanup
df = df[df["Item"] != ""].copy()


# ================= CHROME SETUP =================
options = Options()
options.add_argument("--start-maximized")
options.add_argument("--disable-notifications")
options.add_argument(f"--user-data-dir={profile_path}")
options.add_argument("--profile-directory=Default")

if USE_HEADLESS:
    options.add_argument("--headless=new")

driver = webdriver.Chrome(
    service=Service(ChromeDriverManager().install()),
    options=options
)

wait = WebDriverWait(driver, WAIT_TIME)
driver.get(url)

print("🔐 Login manually and open the outlet you want.")
input("Press ENTER to start automation...")


# ================= SELENIUM HELPERS =================
def wait_for_modal_open():
    wait.until(EC.presence_of_element_located((
        By.XPATH, "//div[@role='dialog' and @aria-modal='true']"
    )))
    human_delay(0.8, 1.5)


def wait_for_modal_close():
    try:
        wait.until(EC.invisibility_of_element_located((
            By.XPATH, "//div[@role='dialog' and @aria-modal='true']"
        )))
    except:
        pass


def click_category(category_name):
    print(f"\n🔄 Switching to category: {category_name}")

    category_xpath = (
        f"//span[contains(@class,'ListItem__Name') and "
        f"translate(normalize-space(text()), "
        f"'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz')="
        f"'{category_name.lower()}']"
    )

    category_el = wait.until(EC.presence_of_element_located((By.XPATH, category_xpath)))
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", category_el)
    human_delay(0.5, 1)

    wait.until(EC.element_to_be_clickable((By.XPATH, category_xpath)))
    driver.execute_script("arguments[0].click();", category_el)
    human_delay(1.5, 2.5)

    print(f"✅ Category opened: {category_name}")


def get_current_category_items():
    """
    Reads all visible items for current category.
    Best source for item name = parent data-testid
    Store row_xpath so exact row can be reopened later.
    """
    wait.until(EC.presence_of_all_elements_located(
        (By.XPATH, "//div[@data-testid='list-item']")
    ))
    human_delay(1, 1.8)

    wrappers = driver.find_elements(By.XPATH, "//div[@data-testid='list-item']")
    items = []

    for i, wrapper in enumerate(wrappers, start=1):
        try:
            parent = wrapper.find_element(By.XPATH, "./parent::*")
            data_testid = safe_str(parent.get_attribute("data-testid"))

            item_name = ""

            if data_testid and data_testid.lower() != "list-item":
                item_name = data_testid
            else:
                try:
                    name_el = wrapper.find_element(By.XPATH, ".//span[contains(@class,'Items__Name')]")
                    raw_text = safe_str(name_el.text)
                    item_name = re.sub(r",\s*₹?\s*[\d,]+(?:\.\d+)?\s*$", "", raw_text).strip()
                except:
                    item_name = ""

            if item_name:
                items.append({
                    "name": item_name,
                    "row_xpath": f"(//div[@data-testid='list-item'])[{i}]"
                })

        except StaleElementReferenceException:
            pass
        except Exception:
            pass

    return items


def open_item(item_obj, retries=3):
    """
    Open exact matched row, then click Edit button inside that row.
    This avoids global index mismatch problems.
    """
    row_xpath = item_obj["row_xpath"]

    for attempt in range(retries):
        try:
            row = wait.until(EC.presence_of_element_located((By.XPATH, row_xpath)))
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", row)
            human_delay(0.5, 1.0)

            edit_btn = row.find_element(By.XPATH, ".//button[contains(@class,'Items__Edit')]")
            wait.until(lambda d: edit_btn.is_displayed() and edit_btn.is_enabled())

            driver.execute_script("arguments[0].click();", edit_btn)
            wait_for_modal_open()
            return

        except StaleElementReferenceException:
            if attempt == retries - 1:
                raise
            human_delay(0.5, 1.0)

        except Exception:
            if attempt == retries - 1:
                raise
            human_delay(0.5, 1.0)


def get_current_price():
    price_input = wait.until(EC.presence_of_element_located(
        (By.XPATH, "(//input[@name='itemPrice'])[1]")
    ))
    value = price_input.get_attribute("value")
    return clean_price_value(value)


def get_current_gst():
    gst_dropdown = wait.until(EC.presence_of_element_located((By.NAME, "itemGST")))
    try:
        select = Select(gst_dropdown)
        selected = select.first_selected_option
        value = selected.get_attribute("value")
        return safe_str(value if value else selected.text)
    except:
        return safe_str(gst_dropdown.get_attribute("value"))


def update_price_and_gst(new_price):
    price_input = wait.until(EC.presence_of_element_located(
        (By.XPATH, "(//input[@name='itemPrice'])[1]")
    ))
    price_input.clear()
    human_delay(0.3, 0.7)
    price_input.send_keys(str(new_price))
    human_delay(0.3, 0.7)

    gst_dropdown = wait.until(EC.presence_of_element_located((By.NAME, "itemGST")))
    Select(gst_dropdown).select_by_value("5")
    human_delay(0.3, 0.7)


def cancel_item():
    """
    Cancel popup if no update is needed or if something fails.
    """
    try:
        cancel_btn = wait.until(EC.element_to_be_clickable(
            (By.XPATH, "//button[@data-testid='item-cancel-button']")
        ))
        driver.execute_script("arguments[0].click();", cancel_btn)
        human_delay(0.8, 1.3)

        confirm_btns = driver.find_elements(
            By.XPATH,
            "//div[text()='Confirm'] | //button[normalize-space()='Confirm']"
        )
        if confirm_btns:
            driver.execute_script("arguments[0].click();", confirm_btns[0])
            human_delay(0.8, 1.3)

        wait_for_modal_close()
    except:
        pass


def submit_item():
    submit_btn = wait.until(EC.presence_of_element_located((
        By.CSS_SELECTOR,
        "button[data-testid='item-submit-button']"
    )))

    wait.until(lambda d: submit_btn.get_attribute("disabled") in [None, "false"])
    driver.execute_script("arguments[0].click();", submit_btn)
    human_delay(1, 2)

    # If ignore warning appears
    try:
        ignore_btn = WebDriverWait(driver, 3).until(
            EC.element_to_be_clickable((By.XPATH, "//button[contains(text(),'Ignore')]"))
        )
        driver.execute_script("arguments[0].click();", ignore_btn)
        human_delay(1, 1.5)
    except:
        pass

    wait_for_modal_close()


def find_best_match(excel_item_name, swiggy_items, used_names):
    """
    Find best match among unused Swiggy items in same category.
    """
    best_item = None
    best_score = 0

    for item in swiggy_items:
        if item["name"] in used_names:
            continue

        ok, score = is_good_match(excel_item_name, item["name"])
        if ok and score > best_score:
            best_score = score
            best_item = item

    return best_item, best_score


# ================= MAIN CATEGORY-WISE PROCESS =================
updated_count = 0
skipped_same_count = 0
not_found_count = 0
error_count = 0

log_rows = []
not_found_rows = []

# Group Excel rows by category
grouped = df.groupby("Category", sort=False)

for category_name, group_df in grouped:
    used_swiggy_names = set()

    try:
        click_category(category_name)
    except Exception as e:
        print(f"❌ Could not open category: {category_name} | {e}")

        for _, row in group_df.iterrows():
            log_rows.append([
                category_name,
                row["Item"],
                "",
                row["Price"],
                "",
                "",
                "CATEGORY OPEN FAILED"
            ])
            not_found_rows.append([
                category_name,
                row["Item"],
                row["Price"],
                f"Category open failed: {e}"
            ])
            not_found_count += 1
        continue

    try:
        swiggy_items = get_current_category_items()
        print(f"📋 Swiggy items found in '{category_name}': {len(swiggy_items)}")
        for x in swiggy_items:
            print(f"   - {x['name']}")
    except Exception as e:
        print(f"❌ Could not fetch items for category: {category_name} | {e}")

        for _, row in group_df.iterrows():
            log_rows.append([
                category_name,
                row["Item"],
                "",
                row["Price"],
                "",
                "",
                "CATEGORY ITEMS READ FAILED"
            ])
            not_found_rows.append([
                category_name,
                row["Item"],
                row["Price"],
                f"Category items read failed: {e}"
            ])
            not_found_count += 1
        continue

    # Excel items under same category
    for _, row in group_df.iterrows():
        excel_item_name = safe_str(row["Item"])
        excel_price = clean_price_value(row["Price"])

        print(f"\n🧾 Excel Item: {excel_item_name}")
        print(f"💰 Excel Price: {excel_price}")

        try:
            # refresh visible row mapping every time
            swiggy_items = get_current_category_items()

            matched, score = find_best_match(excel_item_name, swiggy_items, used_swiggy_names)

            if not matched:
                print("❌ Item not found in Swiggy under this category")
                log_rows.append([
                    category_name,
                    excel_item_name,
                    "",
                    excel_price,
                    "",
                    "",
                    "NOT FOUND"
                ])
                not_found_rows.append([
                    category_name,
                    excel_item_name,
                    excel_price,
                    "Item not found in Swiggy category"
                ])
                not_found_count += 1
                continue

            print(f"✅ Matched with: {matched['name']} | Score: {round(score, 2)}")

            open_item(matched)

            current_price = get_current_price()
            current_gst = get_current_gst()

            print(f"   Current Swiggy Price: {current_price}")
            print(f"   Current GST: {current_gst}")

            # Skip if both same
            if current_price == excel_price and current_gst == "5":
                print("⏭ Same price and GST already 5 -> Cancel")
                cancel_item()

                log_rows.append([
                    category_name,
                    excel_item_name,
                    matched["name"],
                    excel_price,
                    current_price,
                    current_gst,
                    "SKIPPED SAME"
                ])

                used_swiggy_names.add(matched["name"])
                skipped_same_count += 1
                continue

            update_price_and_gst(excel_price)
            submit_item()

            print("✅ Updated successfully")

            log_rows.append([
                category_name,
                excel_item_name,
                matched["name"],
                excel_price,
                current_price,
                current_gst,
                "UPDATED"
            ])

            used_swiggy_names.add(matched["name"])
            updated_count += 1

            if updated_count % 5 == 0:
                print("☕ Small break...")
                human_delay(3, 5)

        except Exception as e:
            print(f"⚠ Error while processing item: {excel_item_name}")
            print(f"   Error: {e}")

            try:
                cancel_item()
            except:
                pass

            log_rows.append([
                category_name,
                excel_item_name,
                "",
                excel_price,
                "",
                "",
                f"ERROR: {e}"
            ])
            not_found_rows.append([
                category_name,
                excel_item_name,
                excel_price,
                f"Processing error: {e}"
            ])
            error_count += 1

            print(traceback.format_exc())
            continue


# ================= SAVE REPORTS =================
if log_rows:
    df_log = pd.DataFrame(log_rows, columns=[
        "Category",
        "Excel Item",
        "Matched Swiggy Item",
        "Excel Price",
        "Current Swiggy Price",
        "Current GST",
        "Status"
    ])
    df_log.to_excel("Swiggy_Price_Update_Log.xlsx", index=False)
    print("\n📄 Saved: Swiggy_Price_Update_Log.xlsx")

if not_found_rows:
    df_unmatched = pd.DataFrame(not_found_rows, columns=[
        "Category",
        "Excel Item",
        "Excel Price",
        "Reason"
    ])
    df_unmatched.to_excel("Swiggy_Price_Update_Unmatched.xlsx", index=False)
    print("📄 Saved: Swiggy_Price_Update_Unmatched.xlsx")

print("\n🎉 DONE")
print(f"✅ Updated: {updated_count}")
print(f"⏭ Skipped Same: {skipped_same_count}")
print(f"❌ Not Found: {not_found_count}")
print(f"⚠ Errors: {error_count}")

# driver.quit()