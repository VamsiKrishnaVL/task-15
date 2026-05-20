    """
Task 15 

"""

import openpyxl
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


# ---------------------- CONFIGURATION ---------------------- #
URL = "https://opensource-demo.orangehrmlive.com/web/index.php/auth/login"
EXCEL_FILE = "login_test_data.xlsx"


# ---------------------- CREATE EXCEL FILE ---------------------- #
def create_excel_file():
    """
    Create an Excel file with test data.
    """

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "LoginData"

    headers = [
        "Test ID",
        "Username",
        "Password",
        "Date",
        "Time",
        "Tester Name",
        "Test Result"
    ]

    sheet.append(headers)

    # Sample login data (5 records)
    test_data = [
        ["TC_001", "Admin", "admin123", "", "", "Vamsi Krishna", ""],
        ["TC_002", "Admin", "admin12", "", "", "Vamsi Krishna", ""],
        ["TC_003", "admin", "admin123", "", "", "Vamsi Krishna", ""],
        ["TC_004", "Admin123", "admin123", "", "", "Vamsi Krishna", ""],
        ["TC_005", "Admin", "wrongpass", "", "", "Vamsi Krishna", ""]
    ]

    for row in test_data:
        sheet.append(row)

    workbook.save(EXCEL_FILE)
    print(f"Excel file '{EXCEL_FILE}' created successfully.")


# ---------------------- LOGIN FUNCTION ---------------------- #
def login_test():
    """
    Perform login test using data from Excel file.
    """

    workbook = openpyxl.load_workbook(EXCEL_FILE)
    sheet = workbook["LoginData"]

    driver = webdriver.Chrome()
    driver.maximize_window()

    wait = WebDriverWait(driver, 10)

    for row in range(2, sheet.max_row + 1):

        username = sheet.cell(row=row, column=2).value
        password = sheet.cell(row=row, column=3).value

        # Open URL
        driver.get(URL)

        # Enter Username
        username_field = wait.until(
            EC.presence_of_element_located((By.NAME, "username"))
        )
        username_field.clear()
        username_field.send_keys(username)

        # Enter Password
        password_field = driver.find_element(By.NAME, "password")
        password_field.clear()
        password_field.send_keys(password)

        # Click Login Button
        login_button = driver.find_element(By.XPATH, "//button[@type='submit']")
        login_button.click()

        # Capture Date & Time
        current_date = datetime.now().strftime("%d-%m-%Y")
        current_time = datetime.now().strftime("%H:%M:%S")

        sheet.cell(row=row, column=4).value = current_date
        sheet.cell(row=row, column=5).value = current_time

        try:
            # Validate successful login
            wait.until(
                EC.presence_of_element_located((By.XPATH, "//h6[text()='Dashboard']"))
            )

            result = "Test Passed"

            # Logout after successful login
            profile = wait.until(
                EC.element_to_be_clickable((By.CLASS_NAME, "oxd-userdropdown-tab"))
            )
            profile.click()

            logout = wait.until(
                EC.element_to_be_clickable((By.XPATH, "//a[text()='Logout']"))
            )
            logout.click()

        except:
            result = "Test Failed"

        # Write result into Excel
        sheet.cell(row=row, column=7).value = result

        print(f"{username} --> {result}")

    workbook.save(EXCEL_FILE)

    driver.quit()

    print("All test cases executed successfully.")


# ---------------------- MAIN FUNCTION ---------------------- #
if __name__ == "__main__":

    # Create Excel file
    create_excel_file()

    # Execute login tests
    login_test()
