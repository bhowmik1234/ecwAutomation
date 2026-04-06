import os
import time
import pandas as pd
from datetime import datetime, timedelta
from patchright.sync_api import sync_playwright

def get_next_day_date():
    return (datetime.now() + timedelta(days=1)).strftime("%m/%d/%Y")

def run_login(doctor_id_value: str, password_value: str):
    print("Setting up Patchright browser using the local automation profile...")

    project_dir = os.path.dirname(os.path.abspath(__file__))
    user_data = os.path.abspath(os.path.join(project_dir, "chrome_data"))
    download_dir = os.path.abspath(os.path.join(project_dir, "downloaded_files"))
    os.makedirs(download_dir, exist_ok=True)

    url = "https://meihifihijtekvivrcapp.ecwcloud.com/mobiledoc/jsp/webemr/login/newLogin.jsp"

    with sync_playwright() as p:
        try:
            context = p.chromium.launch_persistent_context(
                user_data_dir=user_data,
                channel="chrome",
                headless=False,
                accept_downloads=True,
                viewport=None,
                ignore_default_args=["--disable-extensions"],
                args=["--profile-directory=Default", "--start-minimized", "--no-sandbox", "--disable-dev-shm-usage", "--no-proxy-server"],
            )
        except Exception as e:
            print(f"LOG [ERROR]: Failed to initialize browser with local profile: {e}")
            return

        page = context.pages[0] if context.pages else context.new_page()

        try:
            # Navigate
            print(f"Navigating to URL: {url}")
            page.goto(url, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_load_state("networkidle", timeout=60000)

            # Step 1: Doctor ID
            print(f"Entering doctorID: {doctor_id_value}...")
            page.locator("#doctorID").wait_for(state="visible", timeout=30000)
            page.locator("#doctorID").fill(doctor_id_value)
            time.sleep(1)

            # Step 2: Click Next
            print("Clicking nextStep...")
            page.locator("#nextStep").click()
            page.wait_for_load_state("networkidle")
            time.sleep(3)

            # Step 3: Enter password
            print("Entering password...")
            page.locator("#passwordField").wait_for(state="visible", timeout=30000)
            page.locator("#passwordField").click()
            page.locator("#passwordField").fill(password_value)
            time.sleep(2)

            # Step 4: Handle Cloudflare Turnstile
            print("Checking for Cloudflare captcha...")
            turnstile_frame = page.frame_locator("iframe[src*='challenges.cloudflare.com']")
            try:
                checkbox = turnstile_frame.locator("input[type='checkbox'], .cb-lb")
                if checkbox.count() > 0:
                    checkbox.first.click()
                    print("Captcha clicked.")
                    time.sleep(3)
                else:
                    print("No captcha checkbox found — may have auto-passed.")
            except Exception as e:
                print(f"Captcha already passed or not found: {e}")

            time.sleep(3)

            # Step 5: Click Login
            print("Clicking Login button...")
            page.locator("#Login").click()
            time.sleep(15)

            print("Login flow complete.")

            # --- Popup Handling ---
            print("Checking for initial popups ('#deleteBtn')...")
            for _ in range(5):
                if page.is_closed(): break
                delete_btn = page.locator("#deleteBtn")
                if delete_btn.is_visible():
                    print("LOG [ACTION]: Found #deleteBtn popup, clicking to dismiss...")
                    delete_btn.click()
                    time.sleep(2)
                    break
                time.sleep(2)

            # --- Reports Navigation Logic ---
            print("Attempting to click Reports button...")
            try:
                reports_selector = "#EBO_REPORTS_REPORTS"
                page.locator(reports_selector).wait_for(state="visible", timeout=15000)

                with context.expect_page() as new_page_info:
                    page.locator(reports_selector).click()
                reports_page = new_page_info.value
                reports_page.wait_for_load_state("networkidle")
                print(f"LOG [SUCCESS]: Switched to Reports tab: {reports_page.url}")

                # Step 1: Click "eCWEBO"
                print("Navigating to eCWEBO reports...")
                ecwebo_xpath = "//table//tr[9]//td[5]//a[contains(text(), 'eCWEBO')]"
                reports_page.locator(ecwebo_xpath).wait_for(state="visible", timeout=30000)
                reports_page.locator(ecwebo_xpath).click()
                time.sleep(5)

                # Step 2: Click "4 - Administrative Reports"
                print("Navigating to Administrative Reports...")
                admin_reports_xpath = "//table//tr[4]//td[5]//*[contains(text(), '4 - Administrative Reports')]"
                reports_page.locator(admin_reports_xpath).wait_for(state="visible", timeout=20000)
                reports_page.locator(admin_reports_xpath).click()
                time.sleep(5)

                # Step 3: Click "4.14 - Next Day Appointments"
                print("Navigating to Next Day Appointments...")
                appointments_xpath = "//table//tr[14]//td[5]//*[contains(text(), '4.14 - Next Day Appointments')]"
                reports_page.locator(appointments_xpath).wait_for(state="visible", timeout=20000)
                reports_page.locator(appointments_xpath).click()
                time.sleep(5)

                # Enter report dates
                next_day_str = get_next_day_date()
                print(f"Entering report dates ({next_day_str})...")
                date_class = ".clsSelectDateEditBox"
                finish_button = "button[id^='finish']"

                date_inputs = reports_page.locator(date_class)
                count = date_inputs.count()
                for i in range(count):
                    date_inputs.nth(i).fill(next_day_str)
                    date_inputs.nth(i).evaluate("el => el.dispatchEvent(new Event('change', { bubbles: true }))")
                    date_inputs.nth(i).evaluate("el => el.dispatchEvent(new Event('blur', { bubbles: true }))")

                print("Clicking Finish button...")
                reports_page.locator(finish_button).click()

                print("Waiting 40 seconds for report generation...")
                time.sleep(40)

                print("Attempting to export report to Excel...")
                reports_page.locator("#_NS_runIn").click()
                time.sleep(2)
                reports_page.locator("#_NS_viewInExcel").click()
                time.sleep(2)

                # Handle download
                with reports_page.expect_download() as download_info:
                    reports_page.locator("#_NS_viewInspreadsheetMLData").click()
                download = download_info.value

                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                new_filename = f"appointment_report_{timestamp}.xlsx"
                latest_xlsx_path = os.path.join(download_dir, new_filename)
                download.save_as(latest_xlsx_path)
                print(f"LOG [SUCCESS]: Saved download to {new_filename}")

                reports_page.close()
                print("Closed report tab. Reset focus to original dashboard.")

            except Exception as e:
                print(f"Failed during Reports logic: {e}")

            # --- Patient Search Automation (Batch Enrichment) ---
            if 'latest_xlsx_path' in locals() and os.path.exists(latest_xlsx_path):
                xlsx_path = latest_xlsx_path
            else:
                xlsx_path = os.path.join(download_dir, "test1.xlsx")

            if os.path.exists(xlsx_path):
                print(f"Reading patient data from: {xlsx_path}")
                try:
                    df = pd.read_excel(xlsx_path)
                    if "Patient Acct No" not in df.columns:
                        print("LOG [ERROR]: 'Patient Acct No' column not found.")
                    else:
                        if "DOB" not in df.columns:
                            df["DOB"] = ""

                        print(f"Starting batch enrichment for {len(df)} patients...")
                        for index, row in df.iterrows():
                            if page.is_closed():
                                print("LOG [WARNING]: Page closed during batch enrichment.")
                                break
                            patient_acct = str(row["Patient Acct No"]).strip()
                            if not patient_acct or patient_acct == "nan":
                                continue

                            print(f"Processing ({index+1}/{len(df)}): Acct No {patient_acct}")
                            try:
                                jellybean_link = "#jellybean-panelLink65"
                                if not page.locator("#searchText").is_visible():
                                    page.locator(jellybean_link).click()
                                    time.sleep(2)

                                # Selection logic
                                page.locator('div.cursorpoint[title="Name"] span.caret.cursorpoint').click()
                                time.sleep(1)
                                page.locator('//ul//a[@title="Acct No (MRN)"]//span[text()="Acct No (MRN)"]').click()
                                time.sleep(1)

                                # Search
                                page.locator("#searchText").fill(patient_acct)
                                time.sleep(5)

                                patient_result = "#patientSearchTr0 #patientLName1"
                                if page.locator(patient_result).is_visible():
                                    page.locator(patient_result).click()
                                    time.sleep(8)

                                    dob_selector = 'span[ng-blind="PatientHubInfo.dateOfBirth"]'
                                    dob_text = "Not Found"
                                    try:
                                        page.locator(dob_selector).wait_for(state="visible", timeout=15000)
                                        dob_text = page.locator(dob_selector).inner_text()
                                    except:
                                        try:
                                            dob_text = page.locator('span[ng-bind="PatientHubInfo.dateOfBirth"]').inner_text()
                                        except:
                                            pass

                                    print(f"Captured DOB: {dob_text}")
                                    df.at[index, "DOB"] = dob_text
                                    page.locator("#patient-hubBtn1").click()
                                    time.sleep(2)
                                else:
                                    print(f"LOG [WARNING]: Patient {patient_acct} not found.")
                                    df.at[index, "DOB"] = "NOT_FOUND"
                            except Exception as pe:
                                print(f"Error processing patient {patient_acct}: {pe}")
                                try:
                                    if not page.is_closed():
                                        page.locator("#patient-hubBtn1").click()
                                        time.sleep(1)
                                except:
                                    pass

                        df.to_excel(xlsx_path, index=False)
                        print("LOG [SUCCESS]: Batch enrichment complete.")
                except Exception as e:
                    print(f"Failed during Batch Patient Search: {e}")
            else:
                print(f"LOG [WARNING]: Excel file not found at {xlsx_path}. Skipping enrichment.")

            print("Waiting 40 seconds for final review...")
            time.sleep(40)

        except Exception as e:
            print(f"LOG [ERROR]: Automation error: {e}")
            if not page.is_closed():
                try:
                    page.screenshot(path="error_screenshot.png")
                    print("Screenshot saved to error_screenshot.png")
                except Exception as screenshot_err:
                    print(f"Could not take screenshot: {screenshot_err}")

        finally:
            try:
                context.close()
            except:
                pass

if __name__ == "__main__":
    run_login(doctor_id_value="Vsubramaniam", password_value="E@gle@2026")
