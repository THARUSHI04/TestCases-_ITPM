from playwright.sync_api import sync_playwright, TimeoutError
import openpyxl
import argparse
import os

def run_test(excel_file, url):
    if not os.path.exists(excel_file):
        print("Excel file not found")
        return

    wb = openpyxl.load_workbook(excel_file)
    ws = wb.active

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=300)
        page = browser.new_page()

        for row in range(2, ws.max_row + 1):
            tc_id = ws.cell(row, 1).value
            input_text = ws.cell(row, 3).value
            expected_output = str(ws.cell(row, 4).value or "").strip()

            if not input_text:
                continue

            try:
                print(f"Running {tc_id}...")

                page.goto(url)
                page.wait_for_timeout(4000)

                input_box = page.locator("textarea").nth(0)
                output_box = page.locator("textarea").nth(1)
                button = page.get_by_role("button", name="Transliterate")

                input_box.fill("")
                input_box.fill(str(input_text))

                button.click()

                # 🔥 WAIT until "Transliterating..." disappears
                try:
                    page.wait_for_function(
                        "document.querySelector('button').innerText !== 'Transliterating...'",
                        timeout=15000
                    )
                except TimeoutError:
                    pass

                # Now read output
                actual_output = output_box.input_value().strip()

                if not actual_output:
                    actual_output = "NO_OUTPUT_GENERATED"

                ws.cell(row, 5).value = actual_output
                ws.cell(row, 6).value = "FAIL" if actual_output != expected_output else "PASS"

                wb.save(excel_file)

                print(f"{tc_id}: {ws.cell(row,6).value}")

            except Exception as e:
                ws.cell(row, 5).value = "ERROR"
                ws.cell(row, 6).value = "ERROR"
                wb.save(excel_file)

                print(f"{tc_id}: ERROR - {e}")

        browser.close()

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--excel", required=True)
    parser.add_argument("--url", required=True)

    args = parser.parse_args()
    run_test(args.excel, args.url)
    