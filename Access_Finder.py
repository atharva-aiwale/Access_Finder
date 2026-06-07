from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from openpyxl import load_workbook
from tkinter import Tk, Button, Label
from tkinter import messagebox
import time

# ==================================
# SETTINGS
# ==================================
EXCEL_FILE = "Access_Finder.xlsx"
URL = "https://identitycentral.pg.com/groups"

# ==================================
# OPEN BROWSER
# ==================================
driver = webdriver.Chrome(
    service=Service(ChromeDriverManager().install())
)

driver.maximize_window()
wait = WebDriverWait(driver, 30)

driver.get(URL)

# ==================================
# START BUTTON WINDOW
# ==================================
start_clicked = False

def start_process():
    global start_clicked
    start_clicked = True
    root.destroy()

root = Tk()
root.title("Identity Central Login")

Label(
    root,
    text="Please login manually.\n\nAfter login click START.",
    padx=20,
    pady=20
).pack()

Button(
    root,
    text="START",
    command=start_process,
    width=20,
    height=2
).pack(pady=10)

root.mainloop()

if not start_clicked:
    driver.quit()
    exit()

# ==================================
# LOAD EXCEL
# ==================================
wb = load_workbook(EXCEL_FILE)
ws = wb.active

# ==================================
# PROCESS ROWS
# ==================================
for row in range(2, ws.max_row + 1):

    user_id = ws[f"A{row}"].value
    retailer = ws[f"B{row}"].value

    if not user_id:
        continue

    print(f"Processing: {user_id}")

    try:

        # ==========================
        # MEMBER INPUT
        # ==========================
        member_box = wait.until(
            EC.presence_of_element_located(
                (By.ID, "member")
            )
        )

        member_box.clear()
        member_box.send_keys(str(user_id))

        # ==========================
        # SEARCH BUTTON
        # ==========================
        search_button = wait.until(
            EC.element_to_be_clickable(
                (
                    By.XPATH,
                    "//button[contains(.,'Search')]"
                )
            )
        )

        search_button.click()

        # ==========================
        # WAIT SEARCH RESULTS LOAD
        # ==========================
        time.sleep(6)

        # ==========================
        # SCROLL DOWN
        # ==========================
        driver.execute_script(
            "window.scrollTo(0, document.body.scrollHeight);"
        )

        time.sleep(2)

        # ==========================
        # CLICK ALL BUTTON
        # ==========================
        try:

            all_button = wait.until(
                EC.element_to_be_clickable(
                    (
                        By.XPATH,
                        "//button[.//p[contains(text(),'All')]]"
                    )
                )
            )

            driver.execute_script(
                "arguments[0].scrollIntoView({block:'center'});",
                all_button
            )

            time.sleep(2)

            all_button.click()

            # ==========================
            # WAIT ALL DATA LOAD
            # ==========================
            time.sleep(10)

        except Exception as e:
            print("All button error:", e)

        # ==========================
        # CHECK RETAILER
        # ==========================
        retailer_found = False

        if retailer:

            page_text = driver.find_element(
                By.TAG_NAME,
                "body"
            ).text.lower()

            retailer_found = retailer.lower().strip() in page_text

        # ==========================
        # UPDATE STATUS
        # ==========================
        if retailer_found:
            ws[f"C{row}"] = "Already have access"
        else:
            ws[f"C{row}"] = "Do not have Access"

        # Save after each record
        wb.save(EXCEL_FILE)

        print(
            f"{user_id} -> "
            f"{ws[f'C{row}'].value}"
        )

        # ==========================
        # RETURN TO TOP
        # ==========================
        driver.execute_script(
            "window.scrollTo(0,0);"
        )

        time.sleep(2)

        # ==========================
        # CLEAR MEMBER FIELD
        # ==========================
        try:
            member_box = driver.find_element(
                By.ID,
                "member"
            )
            member_box.clear()
        except:
            pass

    except Exception as e:

        print(f"Error on row {row}: {e}")

        ws[f"C{row}"] = "Error"

        wb.save(EXCEL_FILE)

# ==================================
# SAVE FILE
# ==================================
wb.save(EXCEL_FILE)

# ==================================
# CLOSE BROWSER
# ==================================
driver.quit()

# ==================================
# SUCCESS MESSAGE
# ==================================
messagebox.showinfo(
    "Completed",
    "Work Done Successfully!"
)