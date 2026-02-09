import os
import sys
import time
import random
import pandas as pd
from playwright.sync_api import sync_playwright

# Prevent Playwright from attempting browser downloads (EXE / offline safe)
os.environ['PLAYWRIGHT_SKIP_BROWSER_DOWNLOAD'] = '1'

# Federal Student Aid login URL
START_URL = 'https://studentaid.gov/fsa-id/sign-in/landing'


def get_base_dir():
    """
    Returns the base directory of the script.
    Works correctly for both normal execution and frozen EXE builds.
    """
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


BASE_DIR = get_base_dir()
os.chdir(BASE_DIR)


def find_input_excels():
    """
    Scans the working directory for valid input Excel files.
    Ignores temporary and output files.
    """
    files = []
    for f in os.listdir(BASE_DIR):
        lf = f.lower()
        if lf.startswith('~$') or lf.startswith(('matched_', 'not_matched_', 'skipped_')):
            continue
        if lf.endswith('.xlsx'):
            files.append(f)

    if not files:
        print('No valid input Excel files found.')
        sys.exit(0)

    return files


def normalize_columns(df):
    """
    Normalizes column names for reliable access.
    """
    df.columns = [c.strip().lower() for c in df.columns]
    return df


def safe_goto(page, url, retries=3):
    """
    Performs a safe page navigation with retries.
    Uses domcontentloaded to avoid heavy load waits.
    """
    for attempt in range(retries):
        try:
            page.goto(url, timeout=60000, wait_until="domcontentloaded")
            return True
        except:
            if attempt == retries - 1:
                return False
            time.sleep(4)


def check_value(page, value, max_attempts=4):
    """
    Determines whether the value is MATCH or NOT MATCH.
    After a MATCH, the page is immediately reset to the landing page
    so the next verification can proceed without delay.
    """
    for attempt in range(max_attempts):
        try:
            # Reset page if validation banner is visible
            if page.locator("text=Enter a username").is_visible(timeout=500):
                safe_goto(page, START_URL)
                time.sleep(1)

            username = page.locator('#fsa_Input_Username')
            continue_btn = page.get_by_role('button', name='Continue')

            username.wait_for(state='visible', timeout=12000)

            # Clear input field completely
            username.click()
            username.press('Control+A')
            username.press('Backspace')

            # Enter value and submit
            username.fill(value)
            continue_btn.click()

            # MATCH case
            try:
                page.wait_for_url('**/enter-password**', timeout=3000)

                # Immediately reset page for next verification
                safe_goto(page, START_URL)
                page.locator('#fsa_Input_Username').wait_for(
                    state='visible', timeout=12000
                )

                return 'MATCH'
            except:
                pass

            # NOT MATCH case
            if page.locator("text=We couldn't find an account").is_visible(timeout=3000):
                return 'NOT MATCH'

            # Uncertain response, retry
            time.sleep(1)

        except:
            # Network or DOM issue, reset and retry
            safe_goto(page, START_URL)
            time.sleep(2)

    # Returned only if all retries fail (real network / site failure)
    return 'SKIPPED'


def save_result(field, value, status):
    """
    Writes the result into the appropriate output Excel file.
    """
    out_file = (
        f'matched_{field}s.xlsx' if status == 'MATCH'
        else f'not_matched_{field}s.xlsx' if status == 'NOT MATCH'
        else f'skipped_{field}s.xlsx'
    )

    row = {field: value}

    if os.path.exists(out_file):
        existing = pd.read_excel(out_file)
        updated = pd.concat([existing, pd.DataFrame([row])], ignore_index=True)
    else:
        updated = pd.DataFrame([row])

    updated.to_excel(out_file, index=False)


def main():
    """
    Main execution flow.
    Initializes Playwright, runs verification, and writes results.
    """
    input_files = find_input_excels()
    print(f'Found {len(input_files)} Excel file(s).')

    with sync_playwright() as p:
        browser = p.chromium.launch(channel='chrome', headless=False)

        # Create two parallel browser contexts for controlled concurrency
        contexts = [browser.new_context(), browser.new_context()]
        pages = []

        for ctx in contexts:
            page = ctx.new_page()

            # Remove chat widget to avoid selector interference
            page.add_init_script("""
                const observer = new MutationObserver(() => {
                    const chat = document.querySelector('#fsa_Button_FetchChatHistory');
                    if (chat) chat.remove();
                });
                observer.observe(document.body, { childList: true, subtree: true });
            """)

            safe_goto(page, START_URL)
            time.sleep(3)
            pages.append(page)

        for input_file in input_files:
            print(f'\nProcessing file: {input_file}')
            df = normalize_columns(pd.read_excel(input_file))

            has_phone = 'phone' in df.columns
            has_email = 'email' in df.columns
            if not has_phone and not has_email:
                continue

            page_index = 0

            while not df.empty:
                row = df.iloc[0]
                df = df.iloc[1:]
                df.to_excel(input_file, index=False)

                page = pages[page_index % 2]
                page_index += 1

                value = None
                field = None

                if has_phone and pd.notna(row.get('phone')):
                    value = str(row['phone']).strip()
                    field = 'phone'
                elif has_email and pd.notna(row.get('email')):
                    value = str(row['email']).strip()
                    field = 'email'

                if not value:
                    continue

                result = check_value(page, value)
                print(f'{value} -> {result}')
                save_result(field, value, result)

                time.sleep(random.uniform(0.35, 0.6))


            print(f'Finished file: {input_file}')

        browser.close()

    print('All Excel files processed successfully.')


if __name__ == '__main__':
    main()
