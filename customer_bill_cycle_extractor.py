from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import openpyxl as excel
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font
# import csv
import time
import os
# -------------------------------------------------------------------------

# initialize the object
Robot = webdriver.Chrome()
Robot.maximize_window()
Robot.get("URL")
hold = WebDriverWait(Robot,45)


def spinner() :
    WebDriverWait(Robot, 20).until(EC.presence_of_element_located((By.CLASS_NAME, "loadingOff")))


# Account Passed Or Not
account_passed = True


catch_Bc = ""

# Extra Mile
def invisibility_overlay():
    """Wait till overlay disappear when navigate"""
    return hold.until(EC.invisibility_of_element_located((By.ID, "overLayDiv" )))


def scrolling():
    """Control Scroll for all"""
    Robot.execute_script("window.scrollTo(0,550);")


def login_page(username,password) :
    """Login FX"""
    # Check Point To Move.
    hold.until(EC.visibility_of_element_located((By.XPATH,"//div[@id='footer']//p")))

    # Enter UserName
    hold.until(EC.visibility_of_element_located((By.ID,"j_username"))).send_keys(username)
    # Enter Password
    hold.until(EC.visibility_of_element_located((By.ID, "j_password"))).send_keys(password)
    # Press Ok To log in
    hold.until(EC.element_to_be_clickable((By.CLASS_NAME, "ButtonStandard"))).click()
    # Press Customers Button
    hold.until(EC.element_to_be_clickable((By.LINK_TEXT, "Customers"))).click()




def full_cycle(account_num):
    global account_passed
    """Start From Source Page And Run Full Cycle"""
    try :
        def page_source(acc_num):
            """Enter account number to pass source page"""

            # Press Search to view source fields
            hold.until(EC.element_to_be_clickable((By.LINK_TEXT, "Search"))).click()

            # Check New Page Elements visibility
            hold.until(EC.visibility_of_element_located((By.XPATH, "//div[@id='footer']//p")))

            # select from Drop Menu
            drop_menu = hold.until(EC.element_to_be_clickable((By.CLASS_NAME, "SelectDdlM")))
            choice = Select(drop_menu)
            choice.select_by_index(0)

            # Enter The Account Number
            hold.until(EC.visibility_of_element_located((By.ID, "CS_CODE"))).send_keys(acc_num)

            # Press Search.
            hold.until(EC.element_to_be_clickable((By.ID, "form_formTag_Search_Button"))).click()

            # Get Customer City
            cst_city = hold.until(EC.visibility_of_all_elements_located((By.XPATH, "//table[@id='Customer_TableModel']//tbody//tr[@class='DATblRowA']//td")))[3].text

            # Pres to enter the account
            hold.until(EC.element_to_be_clickable((By.CLASS_NAME, "DATblTDALinkTxt"))).click()

        # Run Fx of source page
        page_source(account_num)
        invisibility_overlay()

        def home_page():
            """Fx Of Account Full Loop"""
            global  catch_Bc
            # Check Point To Move Using Footer
            hold.until(EC.visibility_of_element_located((By.XPATH, "//div[@id='footer']//p")))
            # Check Point To Move Using Promotions Section
            hold.until(EC.visibility_of_element_located((By.XPATH, "//div[@class='DATblDIV100']//div[@id='AssignedPromoPack']//span")))


            def re_fetch() :
                """Re-Fetching Home Page For Each Call"""
                # Check Point To Move / Validation For All Account Dials Before Go
                return hold.until(EC.visibility_of_all_elements_located((By.XPATH, "//table[@id='Contract_TableModel']//tbody//tr")))
            re_fetch()


            bc = hold.until(EC.visibility_of_element_located((By.XPATH, "//*[contains(text(),'Postpaid Bill Cycle')]"))).text[-1]

            catch_Bc = bc






        # FX Of Home Page
        home_page()


    except Exception as e:
        Robot.refresh()
        # Global Access
        account_passed = False

        Robot.save_screenshot(f"error_screenshot{account_num}.png")


        # In Case Of Error Occur

        print(f"Issued Account # {account_num}")
        print(f"Error : {e}")
        # Set Refresh for Page Here ?
        print(f"Failed : {account_num}")
        time.sleep(1.5)
        # invisibility_overlay()
        point_zero = hold.until(EC.element_to_be_clickable((By.LINK_TEXT, "Search")))
        point_zero.click()


    else:
        # if there is no error occur
        account_passed = True
        print(f"Account Number Succeeded : {account_num}")


    finally:
        # def re_fetch():
        #     """Re-Fetching Home Page For Each Call"""
        #     # Check Point To Move / Validation For All Account Dials Before Go
        #     return hold.until(
        #         EC.visibility_of_all_elements_located((By.XPATH, "//table[@id='Contract_TableModel']//tbody//tr")))
        #
        # re_fetch()
        # spinner()

        time.sleep(1)
        invisibility_overlay()
        # Perform regardless the try/except result
        point_zero = hold.until(EC.element_to_be_clickable((By.LINK_TEXT, "Search")))
        point_zero.click()

        # Check Point using footer
        hold.until(EC.visibility_of_element_located((By.XPATH, "//div[@id='footer']//p")))

        time.sleep(0.5)





# Start Engine Sequence
login_page("username","password")

# File Handling || Source Phase--1
source_file_path = r"path"
source_wb = excel.load_workbook(source_file_path)
source_sheet = source_wb["Sheet1"]

# File Handling || Destination Phase--2
destination_file_path = r"path"
destination_wb = excel.load_workbook(destination_file_path)
destination_sheet = destination_wb["Sheet1"]


# axis - 1

# Loop Over Source
for axis in range( 2 , source_sheet.max_row+1 ) :
    print(f"[{axis}] Account || in progress....")
    # Take from float and str format as the ( zero ) value maybe truncated if not str
    account_number = str(source_sheet.cell(axis, 2).value)

    full_cycle(account_number)


    source_sheet.cell(axis, 3).value = catch_Bc

    account_status = source_sheet.cell(axis, 4)

    if account_passed == True:
        account_status.value = "Done"

    elif account_passed == False:
        account_status.value = "Not Done"


    source_wb.save(source_file_path)




Robot.quit()



