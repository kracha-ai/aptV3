import asyncio
import re
import json
import os
import platform
import subprocess
import threading
import warnings
from datetime import datetime
from pathlib import Path

import customtkinter as ctk
import pandas as pd
import tkinter as tk
from tkinter import messagebox, Toplevel
from tkinter.filedialog import askopenfilename, askdirectory
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from playwright.async_api import async_playwright
from playwright._impl._errors import TargetClosedError

warnings.filterwarnings('ignore')
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

URL = "https://app.indiapost.gov.in/treasury/accounting-details-all"
USER_DATA_DIR = "C:/temp/india_post_profile"
CHROME_PATH = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
CONFIG_FILE = "gl_mapping.json"
MAX_ROWS = 50
DATE_COL = "src_trans_date"
AMOUNT_COL = "tot_amount"
GL_COL = "gl_code"

GL_MASTER = {
    '1201000600': {'name': 'SP', 'types': ['Receipts', 'Payments'], 'category': 'SP'},
    '8001000100': {'name': 'SB_Dep', 'types': ['Receipts'], 'category': 'SB_Dep'},
    '8001000200': {'name': 'SB_Wdl', 'types': ['Payments'], 'category': 'SB_Wdl'},
    '8001000300': {'name': 'RD', 'types': ['Receipts'], 'category': 'RD'},
    '8001002700': {'name': 'SSA', 'types': ['Receipts'], 'category': 'SSA'},
    '8008005700': {'name': 'RD_Def', 'types': ['Receipts', 'Payments'], 'category': 'RD'},
    '8014000900': {'name': 'PLIEA_New', 'types': ['Receipts'], 'category': 'PLI'},
    '8014003800': {'name': 'RPLIEA_New', 'types': ['Receipts'], 'category': 'PLI'},
    '8014006600': {'name': 'PLIEA_Renew', 'types': ['Receipts'], 'category': 'PLI'},
    '8014007200': {'name': 'RPLIEA_Initial', 'types': ['Receipts'], 'category': 'PLI'},
    '8016006100': {'name': 'PENALTY 2', 'types': ['Receipts'], 'category': 'PLI'},
    '8016006500': {'name': 'PENALTY', 'types': ['Receipts'], 'category': 'PLI'},
    '8446015000': {'name': 'PLIEA_Initial', 'types': ['Receipts'], 'category': 'PLI'},
    '8446015200': {'name': 'RPLIEA_Renew', 'types': ['Receipts'], 'category': 'PLI'},
    '8446015800': {'name': 'NEW_ACC', 'types': ['Receipts', 'Payments'], 'category': 'NEW_ACC'},
    '8455000200': {'name': 'Ippb_Dep', 'types': ['Receipts'], 'category': 'Ippb_Dep'},
    '8455000300': {'name': 'Ippb_Wdl', 'types': ['Payments'], 'category': 'Ippb_Wdl'},
    '8661002500': {'name': 'PLIINT', 'types': ['Receipts'], 'category': 'PLI'},
    '8661008300': {'name': 'CGST_PLI', 'types': ['Receipts'], 'category': 'PLI'},
    '8661009100': {'name': 'CGST_RPLI', 'types': ['Receipts'], 'category': 'PLI'},
    '8671000200': {'name': 'Cash_Sent', 'types': ['Payments'], 'category': 'Cash_Sent'},
    '8671000300': {'name': 'Cash_Receipt', 'types': ['Receipts'], 'category': 'Cash_Receipt'},
    '8782003100': {'name': 'SP_COD', 'types': ['Receipts'], 'category': 'SP_COD'},
    '8782004000': {'name': 'COD', 'types': ['Receipts'], 'category': 'COD'},
}

stop_flag = False
current_download_folder = None
current_from_date = None
current_to_date = None
total_gl_count = 0
current_gl_index = 0
downloaded_count = 0
nodata_count = 0

def log(message):
    def _run():
        log_box.insert("end", f"{message}\n")
        log_box.see("end")
    app.after(0, _run)

def update_progress(gl_name, status, percent):
    def _run():
        progress_label.configure(text=f"{gl_name}... {status} ({percent:.0f}%)")
        progress_bar.set(percent / 100)
    app.after(0, _run)

def update_stats():
    def _run():
        mapping_status.configure(text=str(len(load_mapping())))
        downloaded_label.configure(text=str(downloaded_count))
        nodata_label.configure(text=str(nodata_count))
    app.after(0, _run)

def load_mapping():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except:
            pass
    return {}

def save_mapping(mapping):
    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        json.dump(mapping, f, indent=2)

def safe_read(path):
    ext = Path(path).suffix.lower()
    try:
        if ext in ['.xlsx', '.xlsm', '.xltx']:
            return pd.read_excel(path, engine='openpyxl')
        if ext == '.xls':
            try:
                return pd.read_excel(path, engine='xlrd')
            except:
                return pd.read_html(path, header=0)[0]
        return pd.read_excel(path)
    except Exception as e:
        raise ValueError(f"Error reading {path.name}: {e}")

def auto_merge_files(download_folder, from_date, to_date):
    log("=== STARTING MERGE ===")
    gl_map = load_mapping()
    if not gl_map:
        gl_map = {code: {"name": info["name"], "category": info["category"]} for code, info in GL_MASTER.items()}
        save_mapping(gl_map)
    files = list(Path(download_folder).glob("*.xls"))
    if not files:
        messagebox.showwarning("No Files", "No Excel files found")
        return None
    all_data = {}
    used_gls = []
    for f in files:
        try:
            df = safe_read(f)
            if not all(col in df.columns for col in [DATE_COL, AMOUNT_COL, GL_COL]):
                continue
            for code, group in df.groupby(GL_COL):
                if pd.isna(code):
                    continue
                code = str(code).strip()
                info = gl_map.get(code)
                if not info:
                    continue
                used_gls.append([code, info["name"], info["category"]])
                gl_name = str(info["name"]).strip().upper()
                category = str(info["category"]).strip().upper()
                temp = group[[DATE_COL, AMOUNT_COL]].copy()
                temp.columns = ["Date", "Amount"]
                temp["Date"] = pd.to_datetime(temp["Date"], dayfirst=True, errors='coerce')
                temp["Amount"] = pd.to_numeric(temp["Amount"], errors='coerce').fillna(0)
                temp = temp.dropna(subset=["Date"])
                temp = temp.groupby("Date", as_index=False)["Amount"].sum()
                if "CGST" in gl_name:
                    temp["Amount"] = temp["Amount"] * 2
                if category not in all_data:
                    all_data[category] = pd.DataFrame(columns=["Date", "Amount"])
                all_data[category] = pd.concat([all_data[category], temp], ignore_index=True)
        except Exception as e:
            log(f"Error {f.name}: {e}")
    for category in all_data:
        all_data[category] = all_data[category].groupby("Date", as_index=False)["Amount"].sum().sort_values("Date")
    if not all_data:
        messagebox.showwarning("No Data", "No matching data")
        return None
    output = Path(download_folder) / f"APT_Merged_{from_date}_to_{to_date}.xlsx"
    wb = Workbook()
    summary_ws = wb.create_sheet(title="GL Summary")
    summary_ws.append(["GL CODE", "GL NAME", "CATEGORY"])
    for cell in summary_ws[1]:
        cell.font = Font(bold=True)
    unique_gls = []
    seen = set()
    for row in used_gls:
        key = tuple(row)
        if key not in seen:
            seen.add(key)
            unique_gls.append(row)
    for row in sorted(unique_gls):
        summary_ws.append(row)
    summary_ws.column_dimensions["A"].width = 20
    summary_ws.column_dimensions["B"].width = 45
    summary_ws.column_dimensions["C"].width = 35
    ws = wb.active
    ws.title = "Merged"
    ws.freeze_panes = "A2"
    header_font = Font(bold=True)
    thin = Side(style='thin')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    colors = ["D9EAD3", "CFE2F3", "F4CCCC", "FFF2CC", "D9D2E9", "FCE5CD"]
    col_idx = 1
    for category, data in all_data.items():
        data = data.reset_index(drop=True)
        for i in range(0, len(data), MAX_ROWS):
            chunk = data.iloc[i:i+MAX_ROWS]
            fill_color = PatternFill(start_color=colors[(col_idx // 2) % len(colors)], end_color=colors[(col_idx // 2) % len(colors)], fill_type="solid")
            date_header = ws.cell(row=1, column=col_idx, value="DATE")
            amount_header = ws.cell(row=1, column=col_idx + 1, value=category)
            for cell in [date_header, amount_header]:
                cell.font = header_font
                cell.fill = fill_color
                cell.border = border
            for r, row in enumerate(chunk.itertuples(index=False), start=2):
                ws.cell(row=r, column=col_idx, value=row.Date.strftime("%d-%m-%Y")).border = border
                amt = ws.cell(row=r, column=col_idx + 1, value=float(row.Amount))
                amt.number_format = '#,##0.00'
                amt.border = border
            ws.column_dimensions[get_column_letter(col_idx)].width = 14
            ws.column_dimensions[get_column_letter(col_idx + 1)].width = 20
            col_idx += 2
    wb.save(output)
    log(f"Merge completed: {output.name}")
    return str(output)

def upload_excel():
    file_path = askopenfilename(title="Select GL Mapping Excel", filetypes=[("Excel files", "*.xlsx *.xls")])
    if not file_path:
        return
    try:
        df = pd.read_excel(file_path, dtype=str).fillna('')
        mapping = {}
        for _, row in df.iterrows():
            code = str(row.iloc[0]).strip()
            name = str(row.iloc[1]).strip() if len(row) > 1 else ""
            category = str(row.iloc[2]).strip() if len(row) > 2 else name
            if code:
                mapping[code] = {"name": name, "category": category}
        save_mapping(mapping)
        update_stats()
        messagebox.showinfo("Success", f"Loaded {len(mapping)} GL codes")
    except Exception as e:
        messagebox.showerror("Error", f"Failed: {e}")

def clear_mapping():
    if messagebox.askyesno("Clear Mapping", "Delete all mappings?"):
        if os.path.exists(CONFIG_FILE):
            os.remove(CONFIG_FILE)
        update_stats()

def edit_mapping():
    mapping = load_mapping()
    sort_mode = tk.StringVar(value="code")
    win = Toplevel()
    win.title("Manage Categories")
    win.geometry("900x600")
    import tkinter.ttk as ttk
    tree = ttk.Treeview(win, columns=('code', 'name', 'category'), show='headings')
    tree.heading('code', text='GL Code')
    tree.heading('name', text='GL Name')
    tree.heading('category', text='Category')
    tree.pack(fill='both', expand=True, padx=10, pady=10)
    def refresh_tree():
        tree.delete(*tree.get_children())
        items = list(mapping.items())
        if sort_mode.get() == "name":
            items = sorted(items, key=lambda x: x[1]["name"].lower())
        elif sort_mode.get() == "category":
            items = sorted(items, key=lambda x: x[1]["category"].lower())
        else:
            items = sorted(items, key=lambda x: x[0])
        for code, info in items:
            tree.insert('', 'end', values=(code, info["name"], info["category"]))
    sort_frame = ctk.CTkFrame(win)
    sort_frame.pack(pady=5)
    ctk.CTkLabel(sort_frame, text="Sort By:").pack(side="left", padx=5)
    ctk.CTkOptionMenu(sort_frame, values=["code", "name", "category"], variable=sort_mode, command=lambda x: refresh_tree()).pack(side="left", padx=5)
    entry_frame = ctk.CTkFrame(win)
    entry_frame.pack(pady=10)
    code_entry = ctk.CTkEntry(entry_frame, placeholder_text="GL Code", width=150)
    code_entry.grid(row=0, column=0, padx=5)
    name_entry = ctk.CTkEntry(entry_frame, placeholder_text="GL Name", width=250)
    name_entry.grid(row=0, column=1, padx=5)
    category_entry = ctk.CTkEntry(entry_frame, placeholder_text="Category", width=250)
    category_entry.grid(row=0, column=2, padx=5)
    def add_update():
        code = code_entry.get().strip()
        name = name_entry.get().strip()
        category = category_entry.get().strip() or name
        if code and name:
            mapping[code] = {"name": name, "category": category}
            save_mapping(mapping)
            refresh_tree()
            code_entry.delete(0, "end")
            name_entry.delete(0, "end")
            category_entry.delete(0, "end")
    def delete_selected():
        sel = tree.selection()
        if sel:
            code = tree.item(sel[0])['values'][0]
            if messagebox.askyesno("Delete", f"Delete {code}?"):
                mapping.pop(code, None)
                save_mapping(mapping)
                refresh_tree()
    def on_select(event):
        sel = tree.selection()
        if sel:
            vals = tree.item(sel[0])['values']
            code_entry.delete(0, "end")
            name_entry.delete(0, "end")
            category_entry.delete(0, "end")
            code_entry.insert(0, vals[0])
            name_entry.insert(0, vals[1])
            category_entry.insert(0, vals[2])
    tree.bind('<<TreeviewSelect>>', on_select)
    btn_frame = ctk.CTkFrame(win)
    btn_frame.pack(pady=10)
    ctk.CTkButton(btn_frame, text="Add / Update", command=add_update, width=150).grid(row=0, column=0, padx=10)
    ctk.CTkButton(btn_frame, text="Delete", command=delete_selected, fg_color="#b91c1c", hover_color="#991b1b", width=150).grid(row=0, column=1, padx=10)
    refresh_tree()

async def select_gl_from_dropdown(page, gl_code, gl_name):
    try:
        account_input = page.get_by_role("textbox", name="Account Code*")
        
        # Clear the field
        await account_input.click()
        await page.wait_for_timeout(300)
        await account_input.press("Control+A")
        await page.wait_for_timeout(200)
        await account_input.press("Delete")
        await page.wait_for_timeout(200)
        
        # Type the GL code
        await account_input.type(str(gl_code), delay=150)
        await page.wait_for_timeout(1000)
        
        # Look for dropdown options
        found = False
        selected_text = ""
        for attempt in range(10):
            await page.wait_for_timeout(500)
            options = page.locator('[role="option"]')
            count = await options.count()
            
            if count > 0:
                log(f" Found {count} dropdown options")
                
                # Get all option texts
                option_texts = []
                for i in range(min(count, 5)):
                    try:
                        text = await options.nth(i).text_content()
                        if text:
                            option_texts.append(text.strip())
                    except:
                        pass
                
                log(f" Options: {option_texts}")
                
                # Try to find option containing the GL code
                specific = None
                for i, text in enumerate(option_texts):
                    if str(gl_code) in text:
                        specific = options.nth(i)
                        selected_text = text
                        break
                
                if specific:
                    await specific.click()
                    found = True
                    log(f" Selected option: {selected_text}")
                    break
                else:
                    # If no match, click the first option
                    await options.first.click()
                    found = True
                    selected_text = option_texts[0] if option_texts else ""
                    log(" Selected first available option")
                    break
        
        if not found:
            log(" No dropdown options found, pressing Enter...")
            await account_input.press("Enter")
            await page.wait_for_timeout(1000)
        
        # CRITICAL: Wait for dropdown to close
        await page.wait_for_timeout(1500)
        
        # Press Escape multiple times to ensure dropdown is closed
        await page.keyboard.press("Escape")
        await page.wait_for_timeout(500)
        await page.keyboard.press("Escape")
        await page.wait_for_timeout(500)
        
        # Click on body to remove focus from any element
        await page.click('body')
        await page.wait_for_timeout(500)
        
        # Verify selection - check if field has any value
        final_value = await account_input.input_value()
        log(f" GL field value: '{final_value}'")
        
        # Check if selection was successful
        if final_value and len(final_value.strip()) > 0:
            log(f" GL selected successfully: {final_value}")
            return True
        else:
            log(f" GL selection failed - field is empty")
            return False
            
    except Exception as e:
        log(f" GL selection error: {e}")
        return False

async def debug_page_state(page):
    try:
        inputs = await page.evaluate("""
            () => {
                const inputs = document.querySelectorAll('input');
                return Array.from(inputs).map(el => ({
                    placeholder: el.placeholder,
                    type: el.type,
                    value: el.value,
                    id: el.id,
                    name: el.name,
                    disabled: el.disabled,
                    readOnly: el.readOnly,
                    className: el.className
                }));
            }
        """)
        log(f"DEBUG: Found {len(inputs)} input fields")
        for inp in inputs[:5]:
            log(f"  Input: {inp}")
    except Exception as e:
        log(f"DEBUG error: {e}")

async def process_gl(page, gl_code, gl_info, select_type, from_date, to_date, office_id, download_folder):
    global stop_flag, current_gl_index, total_gl_count, downloaded_count, nodata_count
    if stop_flag:
        return False
    try:
        gl_name = gl_info['name']
        current_gl_index += 1
        percent = (current_gl_index / total_gl_count) * 100
        update_progress(gl_name, "Downloading", percent)
        log(f"--- {gl_code} : {gl_name} [{select_type}] ---")
        
        # Step 1: Select transaction type - use first combobox only
        combobox = page.locator('select').first
        await combobox.select_option(select_type)
        log(f" Selected transaction type: {select_type}")
        await page.wait_for_timeout(1500)
        
        # Step 2: Select GL code
        log(f" Selecting GL: {gl_code}")
        if not await select_gl_from_dropdown(page, gl_code, gl_name):
            log(f" Failed to select GL: {gl_code}")
            update_progress(gl_name, "Failed", percent)
            nodata_count += 1
            update_stats()
            return False
        
        # CRITICAL: Wait for page to fully stabilize
        log(" Waiting for page to stabilize after GL selection...")
        try:
            await page.wait_for_load_state('networkidle', timeout=10000)
        except:
            pass
        await page.wait_for_timeout(3000)
        await page.click('body')
        await page.wait_for_timeout(500)
        await page.keyboard.press("Escape")
        await page.wait_for_timeout(500)
        
        # Convert dates to YYYY-MM-DD format
        from_parts = from_date.split('-')
        to_parts = to_date.split('-')
        from_date_yyyy = f"{from_parts[2]}-{from_parts[1]}-{from_parts[0]}"
        to_date_yyyy = f"{to_parts[2]}-{to_parts[1]}-{to_parts[0]}"
        
        # ===== FILL OFFICE ID FIRST =====
        log(f" Setting Office ID: {office_id}")
        office_input = page.locator('input[id="selectOffice"]')
        await office_input.wait_for(state="visible", timeout=10000)
        await office_input.scroll_into_view_if_needed()
        await page.wait_for_timeout(500)
        
        await office_input.click()
        await page.wait_for_timeout(300)
        await office_input.press("Control+A")
        await page.wait_for_timeout(200)
        await office_input.press("Delete")
        await page.wait_for_timeout(200)
        
        await office_input.fill(str(office_id))
        await page.wait_for_timeout(300)
        
        await office_input.evaluate("""
            el => {
                el.dispatchEvent(new Event('input', {bubbles:true}));
                el.dispatchEvent(new Event('change', {bubbles:true}));
            }
        """)
        await page.wait_for_timeout(500)
        
        office_value = await office_input.input_value()
        log(f" Office ID: {office_value}")
        
        # ===== FILL FROM DATE =====
        log(f" Setting From Date: {from_date_yyyy}")
        from_input = page.locator('input[id="fromdate"]')
        await from_input.wait_for(state="visible", timeout=10000)
        await from_input.scroll_into_view_if_needed()
        await page.wait_for_timeout(500)
        
        await from_input.click()
        await page.wait_for_timeout(500)
        await from_input.press("Control+A")
        await page.wait_for_timeout(300)
        await from_input.press("Delete")
        await page.wait_for_timeout(300)
        
        await page.evaluate(f"""
            (() => {{
                const input = document.querySelector('input[id="fromdate"]');
                if (input) {{
                    const nativeInputValueSetter = Object.getOwnPropertyDescriptor(
                        window.HTMLInputElement.prototype, "value"
                    ).set;
                    nativeInputValueSetter.call(input, '{from_date_yyyy}');
                    input.dispatchEvent(new Event('input', {{ bubbles: true }}));
                    input.dispatchEvent(new Event('change', {{ bubbles: true }}));
                    input.dispatchEvent(new Event('blur', {{ bubbles: true }}));
                }}
            }})()
        """)
        await page.wait_for_timeout(500)
        await page.click('body')
        await page.wait_for_timeout(500)
        
        from_value = await from_input.input_value()
        log(f" From Date value: '{from_value}'")
        
        # ===== FILL TO DATE =====
        log(f" Setting To Date: {to_date_yyyy}")
        to_input = page.locator('input[id="todate"]')
        await to_input.wait_for(state="visible", timeout=10000)
        await to_input.scroll_into_view_if_needed()
        await page.wait_for_timeout(500)
        
        await to_input.click()
        await page.wait_for_timeout(500)
        await to_input.press("Control+A")
        await page.wait_for_timeout(300)
        await to_input.press("Delete")
        await page.wait_for_timeout(300)
        
        await page.evaluate(f"""
            (() => {{
                const input = document.querySelector('input[id="todate"]');
                if (input) {{
                    const nativeInputValueSetter = Object.getOwnPropertyDescriptor(
                        window.HTMLInputElement.prototype, "value"
                    ).set;
                    nativeInputValueSetter.call(input, '{to_date_yyyy}');
                    input.dispatchEvent(new Event('input', {{ bubbles: true }}));
                    input.dispatchEvent(new Event('change', {{ bubbles: true }}));
                    input.dispatchEvent(new Event('blur', {{ bubbles: true }}));
                }}
            }})()
        """)
        await page.wait_for_timeout(500)
        await page.click('body')
        await page.wait_for_timeout(500)
        
        to_value = await to_input.input_value()
        log(f" To Date value: '{to_value}'")
        
        # ===== GENERATE REPORT =====
        update_progress(gl_name, "Generating", percent)
        log(" Clicking Generate button...")
        
        generate_btn = page.get_by_role("button", name="Generate")
        await generate_btn.scroll_into_view_if_needed()
        await page.wait_for_timeout(500)
        await generate_btn.click()
        
        log(" Waiting for results...")
        
        # Wait for Download Excel button
        try:
            await page.wait_for_selector('button:has-text("Download Excel")', timeout=30000)
            log(" Found Download Excel button")
        except:
            log(" Download Excel button not found")
            # Check for "No data found"
            no_data = page.locator('text="No data found"')
            if await no_data.count() > 0 and await no_data.is_visible():
                log(f" No data found for {gl_code}")
                update_progress(gl_name, "No data", percent)
                nodata_count += 1
                update_stats()
                return False
            else:
                log(" Unknown response after Generate")
                await page.screenshot(path=f"unknown_response_{gl_code}_{select_type}.png")
                nodata_count += 1
                update_stats()
                return False
        
        # Check for "No data found"
        no_data = page.locator('text="No data found"')
        if await no_data.count() > 0 and await no_data.is_visible():
            log(f" No data found for {gl_code}")
            update_progress(gl_name, "No data", percent)
            nodata_count += 1
            update_stats()
            return False
        
        # ===== CLICK DOWNLOAD BUTTON AND HANDLE DOWNLOAD =====
        log(" Clicking Download Excel button...")
        
        try:
            # Find the Download Excel button
            download_btn = page.locator('button:has-text("Download Excel")')
            await download_btn.scroll_into_view_if_needed()
            await page.wait_for_timeout(500)
            
            # Click and wait for download
            async with page.expect_download(timeout=60000) as download_info:
                await download_btn.click()
            
            # Get the download and save it
            download = await download_info.value
            
            # Create filename
            safe_name = gl_name.replace('/', '_').replace('\\', '_').replace(' ', '_')[:40]
            filename = f"{select_type}_{gl_code}_{safe_name}_{from_date}_to_{to_date}.xls"
            save_path = Path(download_folder) / filename
            
            # Save the file
            await download.save_as(save_path)
            
            log(f" File saved: {filename}")
            update_progress(gl_name, "Downloaded", percent)
            downloaded_count += 1
            update_stats()
            return True
            
        except Exception as e:
            log(f" Error during download: {e}")
            await page.screenshot(path=f"download_error_{gl_code}_{select_type}.png")
            nodata_count += 1
            update_stats()
            return False
            
    except TargetClosedError:
        return False
    except Exception as e:
        log(f" Error: {e}")
        import traceback
        log(traceback.format_exc())
        return False
    
async def download_all_reports_async(from_date, to_date, office_id, download_folder):
    global stop_flag, current_download_folder, current_from_date, current_to_date, total_gl_count, current_gl_index, downloaded_count, nodata_count
    stop_flag = False
    current_download_folder = download_folder
    current_from_date = from_date
    current_to_date = to_date
    current_gl_index = 0
    downloaded_count = 0
    nodata_count = 0
    total_gl_count = sum(len(info['types']) for info in GL_MASTER.values())
    log(f"=== STARTED: {from_date} to {to_date} Office:{office_id} ===")
    if platform.system() == "Windows":
        os.system('taskkill /F /IM chrome.exe /T >nul 2>&1')
    await asyncio.sleep(1)
    total_success = 0
    total_failed = 0
    try:
        async with async_playwright() as p:
            context = await p.chromium.launch_persistent_context(
                USER_DATA_DIR,
                executable_path=CHROME_PATH,
                headless=False,
                accept_downloads=True,
                args=['--start-maximized', '--disable-blink-features=AutomationControlled']
            )
            page = context.pages[0] if context.pages else await context.new_page()
            await page.goto(URL, wait_until='networkidle', timeout=60000)
            await page.wait_for_timeout(1500)
            if "login" in page.url.lower() or await page.get_by_text("Sign In").count() > 0:
                log(">>> Please log in - 90 sec wait...")
                await page.wait_for_timeout(90000)
                await page.goto(URL, wait_until='networkidle')
            for gl_code, gl_info in GL_MASTER.items():
                if stop_flag:
                    break
                for select_type in gl_info['types']:
                    if stop_flag:
                        break
                    result = await process_gl(page, gl_code, gl_info, select_type, from_date, to_date, office_id, download_folder)
                    if result:
                        total_success += 1
                    else:
                        total_failed += 1
                    await page.wait_for_timeout(400)
            log(f"=== DONE: Downloaded {total_success} Failed {total_failed} ===")
            await context.close()
    except TargetClosedError:
        log("Browser closed")
    except Exception as e:
        log(f"Fatal: {e}")
    return total_success, total_failed

def start_download_thread():
    global stop_flag
    stop_flag = False
    from_date = from_date_entry.get().strip()
    to_date = to_date_entry.get().strip()
    office_id = office_id_entry.get().strip()
    if not all([from_date, to_date, office_id]):
        messagebox.showwarning("Missing", "Fill From Date, To Date, Office ID")
        return
    try:
        datetime.strptime(from_date, "%d-%m-%Y")
        datetime.strptime(to_date, "%d-%m-%Y")
    except:
        messagebox.showerror("Invalid", "Date format DD-MM-YYYY")
        return
    download_folder = askdirectory(title="Select Download Folder")
    if not download_folder:
        return
    start_btn.configure(state="disabled")
    stop_btn.configure(state="normal")
    file_status_label.configure(text="Downloading...", text_color="#f59e0b")
    def run_async():
        loop = asyncio.new_event_loop()
        asyncio.set_event_loop(loop)
        success, failed = loop.run_until_complete(download_all_reports_async(from_date, to_date, office_id, download_folder))
        loop.close()
        def finish():
            start_btn.configure(state="normal")
            stop_btn.configure(state="disabled")
            if not stop_flag:
                merged_file = auto_merge_files(download_folder, from_date, to_date)
                if merged_file:
                    file_status_label.configure(text="Merged", text_color="#10b981")
                    if messagebox.askyesno("Done", f"Downloads: {success}\nMerged created!\nOpen?"):
                        try:
                            if platform.system() == "Windows":
                                os.startfile(merged_file)
                            else:
                                subprocess.call(("open", merged_file) if platform.system() == "Darwin" else ("xdg-open", merged_file))
                        except Exception as e:
                            messagebox.showerror("Error", str(e))
            else:
                file_status_label.configure(text="Stopped", text_color="#f59e0b")
        app.after(0, finish)
    threading.Thread(target=run_async, daemon=True).start()

def stop_and_merge():
    global stop_flag, current_download_folder, current_from_date, current_to_date
    stop_flag = True
    log(">>> Stopping and merging...")
    start_btn.configure(state="normal")
    stop_btn.configure(state="disabled")
    file_status_label.configure(text="Merging...", text_color="#6366F1")
    if current_download_folder:
        merged_file = auto_merge_files(current_download_folder, current_from_date, current_to_date)
        if merged_file:
            file_status_label.configure(text="Merged", text_color="#10b981")
            if messagebox.askyesno("Merged", "Open merged file?"):
                try:
                    if platform.system() == "Windows":
                        os.startfile(merged_file)
                    else:
                        subprocess.call(("open", merged_file) if platform.system() == "Darwin" else ("xdg-open", merged_file))
                except Exception as e:
                    messagebox.showerror("Error", str(e))

# ===== GUI SETUP =====

app = ctk.CTk()
app.title("APT Merger Tool V2 - Auto Downloader")
app.geometry("1200x900")
root_container = ctk.CTkFrame(app, fg_color="transparent")
root_container.pack(fill="both", expand=True)
sidebar = ctk.CTkFrame(root_container, width=240, corner_radius=0, fg_color="#1a1a1a")
sidebar.pack(side="left", fill="y")
sidebar.pack_propagate(False)
ctk.CTkLabel(sidebar, text="APT TOOLS", font=("Segoe UI", 22, "bold"), text_color="#6366F1").pack(pady=(30, 30), padx=20)
ctk.CTkButton(sidebar, text=" Upload Mapping", command=upload_excel, height=42, anchor="w", font=("Segoe UI", 14), fg_color="transparent", hover_color="#2a2a2a", text_color="white").pack(fill="x", padx=15, pady=5)
ctk.CTkButton(sidebar, text=" Manage Categories", command=edit_mapping, height=42, anchor="w", font=("Segoe UI", 14), fg_color="transparent", hover_color="#2a2a2a", text_color="white").pack(fill="x", padx=15, pady=5)
ctk.CTkButton(sidebar, text=" Clear Mapping", command=clear_mapping, height=42, anchor="w", font=("Segoe UI", 14), fg_color="transparent", hover_color="#3f1515", text_color="#f87171").pack(fill="x", padx=15, pady=5)
ctk.CTkLabel(sidebar, text="Developed by\nR. Kousik Reddy\nNellore Division", font=("Segoe UI", 11), text_color="gray", justify="left").pack(side="bottom", pady=20, padx=20, anchor="w")
main_frame = ctk.CTkFrame(root_container, fg_color="transparent")
main_frame.pack(side="right", fill="both", expand=True, padx=25, pady=25)
header_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
header_frame.pack(fill="x", pady=(0, 10))
ctk.CTkLabel(header_frame, text="APT Merger Tool V2", font=("Segoe UI", 28, "bold")).pack(side="left")
ctk.CTkLabel(header_frame, text="India Post GL Downloader + Auto Merger", font=("Segoe UI", 13), text_color="gray").pack(side="left", padx=(15, 0), pady=(8, 0))
stats_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
stats_frame.pack(fill="x", pady=15)
card1 = ctk.CTkFrame(stats_frame, corner_radius=12, fg_color="#212121")
card1.pack(side="left", fill="both", expand=True, padx=(0, 8))
mapping_status = ctk.CTkLabel(card1, text=str(len(load_mapping())), font=("Segoe UI", 32, "bold"), text_color="#6366F1")
mapping_status.pack(pady=(18, 2))
ctk.CTkLabel(card1, text="GL Codes Loaded", font=("Segoe UI", 12), text_color="gray").pack(pady=(0, 15))
card2 = ctk.CTkFrame(stats_frame, corner_radius=12, fg_color="#212121")
card2.pack(side="left", fill="both", expand=True, padx=8)
downloaded_label = ctk.CTkLabel(card2, text="0", font=("Segoe UI", 32, "bold"), text_color="#10b981")
downloaded_label.pack(pady=(18, 2))
ctk.CTkLabel(card2, text="Downloaded", font=("Segoe UI", 12), text_color="gray").pack(pady=(0, 15))
card3 = ctk.CTkFrame(stats_frame, corner_radius=12, fg_color="#212121")
card3.pack(side="left", fill="both", expand=True, padx=8)
nodata_label = ctk.CTkLabel(card3, text="0", font=("Segoe UI", 32, "bold"), text_color="#f59e0b")
nodata_label.pack(pady=(18, 2))
ctk.CTkLabel(card3, text="No Data / Skipped", font=("Segoe UI", 12), text_color="gray").pack(pady=(0, 15))
card4 = ctk.CTkFrame(stats_frame, corner_radius=12, fg_color="#212121")
card4.pack(side="left", fill="both", expand=True, padx=(8, 0))
file_status_label = ctk.CTkLabel(card4, text="Ready", font=("Segoe UI", 20, "bold"), text_color="#10b981")
file_status_label.pack(pady=(22, 5))
ctk.CTkLabel(card4, text="System Status", font=("Segoe UI", 12), text_color="gray").pack(pady=(0, 15))
input_card = ctk.CTkFrame(main_frame, corner_radius=12, fg_color="#212121")
input_card.pack(fill="x", pady=(5, 15))
ctk.CTkLabel(input_card, text="Download Parameters", font=("Segoe UI", 15, "bold")).pack(anchor="w", padx=20, pady=(18, 12))
input_grid = ctk.CTkFrame(input_card, fg_color="transparent")
input_grid.pack(fill="x", padx=20, pady=(0, 18))
ctk.CTkLabel(input_grid, text="From Date (DD-MM-YYYY)", font=("Segoe UI", 12), text_color="gray").grid(row=0, column=0, sticky="w", pady=(0, 5))
from_date_entry = ctk.CTkEntry(input_grid, placeholder_text="01-07-2026", width=200, height=42, font=("Segoe UI", 14), corner_radius=8, border_width=1)
from_date_entry.grid(row=1, column=0, padx=(0, 15))
from_date_entry.insert(0, "01-07-2026")
ctk.CTkLabel(input_grid, text="To Date (DD-MM-YYYY)", font=("Segoe UI", 12), text_color="gray").grid(row=0, column=1, sticky="w", pady=(0, 5))
to_date_entry = ctk.CTkEntry(input_grid, placeholder_text="17-07-2026", width=200, height=42, font=("Segoe UI", 14), corner_radius=8, border_width=1)
to_date_entry.grid(row=1, column=1, padx=(0, 15))
to_date_entry.insert(0, "17-07-2026")
ctk.CTkLabel(input_grid, text="Office ID", font=("Segoe UI", 12), text_color="gray").grid(row=0, column=2, sticky="w", pady=(0, 5))
office_id_entry = ctk.CTkEntry(input_grid, placeholder_text="11104861", width=200, height=42, font=("Segoe UI", 14), corner_radius=8, border_width=1)
office_id_entry.grid(row=1, column=2)
office_id_entry.insert(0, "11104861")
progress_card = ctk.CTkFrame(main_frame, corner_radius=12, fg_color="#212121")
progress_card.pack(fill="x", pady=(0, 15))
progress_label = ctk.CTkLabel(progress_card, text="Ready to start", font=("Segoe UI", 13, "bold"))
progress_label.pack(pady=(15, 8))
progress_bar = ctk.CTkProgressBar(progress_card, height=14, corner_radius=7, progress_color="#6366F1", fg_color="#2a2a2a")
progress_bar.pack(fill="x", padx=20, pady=(0, 18))
progress_bar.set(0)
action_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
action_frame.pack(fill="x", pady=(0, 15))
start_btn = ctk.CTkButton(action_frame, text="START DOWNLOAD", command=start_download_thread, height=52, font=("Segoe UI", 15, "bold"), corner_radius=10, fg_color="#6366F1", hover_color="#4f46e5")
start_btn.pack(side="left", fill="x", expand=True, padx=(0, 8))
stop_btn = ctk.CTkButton(action_frame, text="STOP & MERGE", command=stop_and_merge, height=52, font=("Segoe UI", 15, "bold"), corner_radius=10, fg_color="#dc2626", hover_color="#b91c1c", state="disabled")
stop_btn.pack(side="left", fill="x", expand=True, padx=(8, 0))
log_card = ctk.CTkFrame(main_frame, corner_radius=12, fg_color="#212121")
log_card.pack(fill="both", expand=True)
log_header = ctk.CTkFrame(log_card, fg_color="transparent")
log_header.pack(fill="x", padx=20, pady=(15, 8))
ctk.CTkLabel(log_header, text="Processing Logs", font=("Segoe UI", 14, "bold")).pack(side="left")
log_box = ctk.CTkTextbox(log_card, height=160, font=("Consolas", 12), corner_radius=8)
log_box.pack(fill="both", expand=True, padx=20, pady=(0, 15))
app.mainloop()