from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
import openpyxl
import os
import time

URL = "https://www.pixelssuite.com/chat-translator"
EXCEL_FILE = "IT23725874.xlsx"

# Excel columns
INPUT_COL = 3       # C = Input
EXPECTED_COL = 4    # D = Expected output
ACTUAL_COL = 5      # E = Actual output
STATUS_COL = 6      # F = Status
START_ROW = 2


def read_output(output_box):
    """Read output from the Sinhala output box safely."""
    for method_name in ("input_value", "inner_text", "text_content"):
        try:
            value = getattr(output_box, method_name)()
            if value is not None:
                return str(value).strip()
        except Exception:
            pass
    return ""


def clear_input(page, input_box):
    input_box.click()
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")
    time.sleep(0.3)


def click_transliterate(page):
    """Try different ways to click the Transliterate button."""
    selectors = [
        lambda: page.get_by_role("button", name="Transliterate"),
        lambda: page.locator("button:has-text('Transliterate')"),
        lambda: page.locator("text=Transliterate"),
    ]

    for finder in selectors:
        try:
            button = finder()
            if button.count() > 0:
                button.first.click(timeout=5000)
                return True
        except Exception:
            pass

    return False


def main():
    if not os.path.exists(EXCEL_FILE):
        print(f"ERROR: Excel file not found: {EXCEL_FILE}")
        print(f"Please put this Python file and {EXCEL_FILE} in the same folder.")
        return

    output_file = "IT23725874_results.xlsx"

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    print("Opening website...")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=200)
        page = browser.new_page()

        try:
            page.goto(URL, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_selector("textarea", timeout=60000)
        except PlaywrightTimeoutError:
            print("ERROR: Website loading timeout.")
            browser.close()
            return

        textareas = page.locator("textarea")

        if textareas.count() < 2:
            print("ERROR: Could not find input and output text boxes.")
            browser.close()
            return

        input_box = textareas.nth(0)
        output_box = textareas.nth(1)

        for row in range(START_ROW, ws.max_row + 1):
            singlish_input = ws.cell(row=row, column=INPUT_COL).value
            expected_output = ws.cell(row=row, column=EXPECTED_COL).value

            if singlish_input is None or str(singlish_input).strip() == "":
                continue

            singlish_input = str(singlish_input).strip()
            expected_output = "" if expected_output is None else str(expected_output).strip()

            print(f"Row {row}: {singlish_input}")

            try:
                clear_input(page, input_box)
                input_box.type(singlish_input, delay=80)

                clicked = click_transliterate(page)
                if not clicked:
                    print("  WARNING: Transliterate button was not clicked. Waiting for auto output.")

                time.sleep(6)
                actual_output = read_output(output_box)

                page_text = ""
                try:
                    page_text = page.locator("body").inner_text(timeout=2000)
                except Exception:
                    pass

                if "Failed to fetch" in page_text and actual_output == "":
                    ws.cell(row=row, column=ACTUAL_COL).value = "Failed to fetch"
                    ws.cell(row=row, column=STATUS_COL).value = "UI Error"
                    print("  -> UI Error: Failed to fetch")
                else:
                    ws.cell(row=row, column=ACTUAL_COL).value = actual_output

                    if expected_output == "":
                        ws.cell(row=row, column=STATUS_COL).value = "COLLECTED"
                        print("  -> COLLECTED")
                    elif actual_output == expected_output:
                        ws.cell(row=row, column=STATUS_COL).value = "PASS"
                        print("  -> PASS")
                    else:
                        ws.cell(row=row, column=STATUS_COL).value = "FAIL"
                        print("  -> FAIL")

                wb.save(output_file)

            except Exception as e:
                ws.cell(row=row, column=ACTUAL_COL).value = str(e)[:200]
                ws.cell(row=row, column=STATUS_COL).value = "UI Error"
                wb.save(output_file)
                print(f"  -> UI Error: {e}")

        browser.close()

    wb.save(output_file)
    print("Done!")
    print(f"Results saved to: {output_file}")


if __name__ == "__main__":
    main()
