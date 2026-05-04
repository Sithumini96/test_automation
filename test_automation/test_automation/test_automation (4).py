"""
Playwright automation for pixelssuite.com/chat-translator
Column layout: A=TC ID, B=Length, C=Input, D=Expected, E=Actual, F=Status
"""
import argparse, re, openpyxl
from playwright.sync_api import sync_playwright

PLACEHOLDER = "Transliterated Sinhala will appear here"

def react_set(page, selector, text):
    safe = text.replace("\\","\\\\").replace("'","\\'").replace("\n","\\n")
    page.evaluate(f"""(function(){{
        var el=document.querySelector('{selector}');
        if(!el)return;
        var s=Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype,'value').set;
        s.call(el,'{safe}');
        el.dispatchEvent(new Event('input',{{bubbles:true}}));
        el.dispatchEvent(new Event('change',{{bubbles:true}}));
    }})();""")

def get_val(page, selector):
    v = page.evaluate(f"(function(){{var e=document.querySelector('{selector}');return e?e.value:'';}})();")
    return (v or "").strip()

def clear_out(page):
    page.evaluate("""(function(){
        var e=document.querySelector('textarea[placeholder*="Sinhala"]');
        if(!e)return;
        var s=Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype,'value').set;
        s.call(e,'');
        e.dispatchEvent(new Event('input',{bubbles:true}));
    })();""")

def run(excel_path, url, wait_ms, save_every, timeout_ms, slow_mo):
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    # Find header row by looking for "Input" column
    header_row = 1
    col_input = 3    # C (1-based)
    col_expected = 4 # D
    col_actual = 5   # E
    col_status = 6   # F

    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=15, values_only=True), 1):
        for j, val in enumerate(row, 1):
            if str(val or "").strip().lower() == "input":
                header_row = i
                col_input = j
                col_expected = j + 1
                col_actual = j + 2
                col_status = j + 3
                break

    print(f"Header row: {header_row}, Input col: {col_input}")

    rows = []
    for row in ws.iter_rows(min_row=header_row + 1):
        val = row[col_input - 1].value
        if val and str(val).strip():
            rows.append(row)

    print(f"Starting test with {len(rows)} rows...")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=slow_mo)
        page = browser.new_page()

        print(f"Loading {url} ...")
        try:
            page.goto(url, timeout=timeout_ms, wait_until="domcontentloaded")
            page.wait_for_selector('textarea[placeholder*="English"]', timeout=timeout_ms)
            print("Page loaded OK.")
        except Exception as e:
            print(f"Load error: {e}")
            browser.close()
            return

        IN_SEL  = 'textarea[placeholder*="English"]'
        OUT_SEL = 'textarea[placeholder*="Sinhala"]'

        for idx, row in enumerate(rows, 1):
            inp      = str(row[col_input - 1].value).strip()
            expected = str(row[col_expected - 1].value or "").strip()
            tc_id    = row[0].value or ""
            erow     = row[0].row
            print(f"[{idx}/{len(rows)}] Row {erow}: {tc_id} | input: {inp[:30]}...")

            try:
                # dismiss overlays
                try: page.keyboard.press("Escape")
                except: pass
                page.wait_for_timeout(300)

                # clear output
                clear_out(page)
                page.wait_for_timeout(300)

                # clear input
                try:
                    page.click(IN_SEL, timeout=4000)
                    page.keyboard.press("Control+A")
                    page.keyboard.press("Delete")
                    page.wait_for_timeout(200)
                except: pass

                # set input via React
                react_set(page, IN_SEL, inp)
                page.wait_for_timeout(800)

                # verify input set - if not, try keyboard typing
                check = get_val(page, IN_SEL)
                if not check or len(check) < 2:
                    try:
                        page.click(IN_SEL, timeout=3000)
                        page.keyboard.press("Control+A")
                        page.keyboard.press("Delete")
                        for ch in inp:
                            page.keyboard.type(ch)
                            page.wait_for_timeout(30)
                        page.wait_for_timeout(300)
                    except: pass

                # click Transliterate button
                try:
                    btn = page.get_by_role("button", name=re.compile(r"Transliterate", re.IGNORECASE)).first
                    btn.click(timeout=5000)
                except Exception as e:
                    print(f"  btn error: {e}")

                # wait for result
                page.wait_for_timeout(wait_ms)

                # read output with retries
                actual = ""
                for _ in range(6):
                    v = get_val(page, OUT_SEL)
                    if v and PLACEHOLDER.lower() not in v.lower() and len(v) > 1:
                        actual = v
                        break
                    page.wait_for_timeout(1500)

                if not actual:
                    status = "UI Error"
                    print(f"  --> UI Error (no output)")
                elif actual.strip() == expected.strip():
                    status = "Pass"
                    print(f"  --> Pass")
                else:
                    status = "Fail"
                    print(f"  --> Fail | actual: {actual[:40]}")

                ws.cell(row=erow, column=col_actual).value = actual
                ws.cell(row=erow, column=col_status).value = status

            except Exception as e:
                print(f"  ERROR: {e}")
                ws.cell(row=erow, column=col_actual).value = ""
                ws.cell(row=erow, column=col_status).value = "Error"

            if save_every > 0 and idx % save_every == 0:
                try:
                    wb.save(excel_path)
                except Exception as e:
                    print(f"  save error: {e}")

        try:
            wb.save(excel_path)
            print(f"\nAll done! Saved: {excel_path}")
        except Exception as e:
            print(f"Final save error: {e}")

        print("Tests complete. Close browser to exit.")
        try: page.wait_for_timeout(999999)
        except: pass
        browser.close()

def main():
    p = argparse.ArgumentParser()
    p.add_argument("--excel",         required=True)
    p.add_argument("--url",           required=True)
    p.add_argument("--wait-ms",       type=int, default=7000)
    p.add_argument("--save-every",    type=int, default=1)
    p.add_argument("--timeout-ms",    type=int, default=120000)
    p.add_argument("--slow-mo-ms",    type=int, default=100)
    p.add_argument("--type-delay-ms", type=int, default=50)
    p.add_argument("--keep-open",     action="store_true")
    args = p.parse_args()
    run(args.excel, args.url, args.wait_ms, args.save_every, args.timeout_ms, args.slow_mo_ms)

if __name__ == "__main__":
    main()
