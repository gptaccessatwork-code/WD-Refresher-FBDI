import os, time, re, threading, sys

import xlwings as xw

import pyautogui

import win32gui, win32con

from pywinauto import Desktop

from pywinauto.keyboard import send_keys

from lxml import etree

from pathlib import Path

from zeep import Client, Settings, helpers

from zeep.transports import Transport

from requests import Session

from requests.auth import HTTPBasicAuth

from typing import List, Dict, Set, Optional

from openpyxl import load_workbook



SCRIPT_ROOT = next(

    (parent for parent in Path(__file__).resolve().parents if (parent / "script_credentials.py").exists()),

    Path(__file__).resolve().parent,

)

if str(SCRIPT_ROOT) not in sys.path:

    sys.path.insert(0, str(SCRIPT_ROOT))



from script_credentials import get_agile_credentials, get_okta_credentials



# --------------------------- CONFIG ---------------------------

USERNAME, PASSWORD = get_agile_credentials()

OKTA_USER, OKTA_PASS = get_okta_credentials()




AGILE_TABLE_WSDL = "http://pagapps1.ichorsystems.com:7001/CoreService/services/Table?wsdl"



ROOT_FOLDER = Path(os.path.abspath(os.path.dirname(__file__)))

JSON_HEADERS = {'Content-Type': 'application/json'}

BOM_INFO_URL = 'http://172.20.52.26/agile-graph-dev/get-bom-info'

input_file = ROOT_FOLDER / "Import_WD.xlsx"

template_file = ROOT_FOLDER / "Core" / "Update_Template.xlsx"

import_template_file = ROOT_FOLDER / "Core" / "WorkDefinitionTemplate.xlsm"



#Open Workbooks that are to be located

SRC_WB_NAME = "WDs to clean.xlsm"

SRC_WS_NAME = "Sheet1"

DEST_WB_NAME = "WorkDefinitions.xlsx"

DEST_WS_NAME = "Operation Items - Standard"



DEST_WD_CELL = "D8"      # where you type the WD before Search

READY_CELL    = "F23"    # cell that shows the searched WD



VERSION_COL  = "I"       # version column

CHILD_COL    = "R"       # child part column

SEQ_COL      = "Q"       # sequence column

QTY_COL      = "V"       # qty column

START_ROW    = 2





#AGILE SETUP

session = Session()

session.auth = HTTPBasicAuth(USERNAME, PASSWORD)



transport = Transport(session=session)

settings = Settings(strict=False, xml_huge_tree=True)



client = Client(AGILE_TABLE_WSDL, transport=transport, settings=settings)



RequestTableType = client.get_type(

    "{http://xmlns.oracle.com/AgileObjects/Core/Table/V1}RequestTableType"

)

LoadTableRequestType = client.get_type(

    "{http://xmlns.oracle.com/AgileObjects/Core/Table/V1}LoadTableRequestType"

)



#Helpers for adding into the FBDI

#---------------HELPER FUNCTIONS----------------

def update_import_wd_excel(input_file: Path, refresh_map: dict):

    """

    Clears Import_WD.xlsx columns A, B, C from row 2 onward,

    then writes:

      - WD number -> column A

      - Version   -> column C

    """



    wb = load_workbook(input_file)

    ws = wb.active



    # Find last used row in column A/B/C

    last_row = ws.max_row



    # Clear columns A, B, C from row 2 onward

    for row in range(2, last_row + 1):

        ws[f"A{row}"].value = None

        ws[f"B{row}"].value = None

        ws[f"C{row}"].value = None



    # Write refreshed WDs + versions

    write_row = 2

    for wd, payload in refresh_map.items():

        ws[f"A{write_row}"].value = wd

        ws[f"C{write_row}"].value = payload["version"]

        write_row += 1



    wb.save(input_file)

    wb.close()





def write_batch_to_import_file(ws_import_batches, batch_code: str):

    ws_import_batches["B6"] = batch_code

    ws_import_batches["C6"] = batch_code



def _safe_sequence(v):

    try:

        return float(v)

    except (TypeError, ValueError):

        return float("inf")  # push bad / None sequences to the end



    

def write_operation_items_standard(

    ws_output_items,

    wd_num: str,

    batch_code: str,

    start_row: int,

    oracle_map: dict,

    operation_seq: int = 10

):

    """

    Writes brand-new DELETE rows into Operation Items - Standard

    using the correct FBDI column layout (B–H).

    """



    write_row = start_row



    for child, data in sorted(

        oracle_map.items(),

        key=lambda x: _safe_sequence(x[1].get("sequence"))

    ):

        if data["sequence"] is None or data["sequence"] == "":

            continue



        # B: Batch Code

        ws_output_items.cell(row=write_row, column=2).value = batch_code



        # C: Header Number (Work Definition)

        ws_output_items.cell(row=write_row, column=3).value = wd_num



        # D: Action Code

        ws_output_items.cell(row=write_row, column=4).value = "DELETE"



        # E: Operation Sequence

        ws_output_items.cell(row=write_row, column=5).value = operation_seq



        # F: Material Sequence

        ws_output_items.cell(row=write_row, column=6).value = data["sequence"]



        # G: Item

        ws_output_items.cell(row=write_row, column=7).value = child



        # H: Find Number

        ws_output_items.cell(row=write_row, column=8).value = 1



        write_row += 1



    return write_row - start_row



def write_work_definition_headers(

    ws_headers,

    batch_code: str,

    refresh_map: dict,

    start_row: int,

):

    """

    Writes Work Definition Headers rows for WDs that need refresh.



    Columns written (per FBDI spec):

      B: Batch Code

      C: Header Number (WD)

      D: Action Code = UPDATE

    """



    write_row = start_row



    for wd, payload in refresh_map.items():

        version = payload["version"]



        ws_headers.cell(row=write_row, column=2).value = batch_code

        ws_headers.cell(row=write_row, column=3).value = wd

        ws_headers.cell(row=write_row, column=4).value = "UPDATE"



        # E: organization

        ws_headers.cell(row=write_row, column=5).value = "401SGP"



        # G: item

        ws_headers.cell(row=write_row, column=7).value = wd



        # J: internal name

        ws_headers.cell(row=write_row, column=10).value = "ORA_MAIN"



        # K: version  (⚠️ FIXED COLUMN — see Issue 3)

        ws_headers.cell(row=write_row, column=11).value = version



        write_row += 1





    return write_row - start_row





#Extract values from agile bom

def extract_cell_value(row: dict, names: tuple) -> Optional[str]:

    """

    Extracts a value from Agile table row _value_1 based on tag names.

    """

    for elem in row.get("_value_1", []):

        tag = etree.QName(elem.tag).localname.lower()

        if tag in names:

            return elem.text

    return None



#Returns payload of quantity and sequence

def load_bom(parent_part: str) -> List[Dict]:

    """

    Loads BOM children for a given parent part.

    """

    req = RequestTableType(

        classIdentifier="Part",

        objectNumber=parent_part,

        tableIdentifier="BOM"

    )



    try:

        data = helpers.serialize_object(

            client.service.loadTable(

                LoadTableRequestType(tableRequest=[req])

            )

        )

    except Exception as e:

        print(f"[ERROR] Failed to load BOM for {parent_part}: {e}")

        return []



    rows = data["tableContents"][0].get("row", [])

    results = []



    for r in rows:

        child_part = r["objectReferentId"]["objectName"]



        seq = extract_cell_value(r, ("findnum", "sequence"))

        qty = extract_cell_value(r,("quantity", "qty", "bomquantity", "quantityper"))



        results.append({

            "child": child_part,

            "sequence": seq,

            "quantity": qty

        })



    return results



# --------------------------- UPLOAD DIALOG (robust) ---------------------------

def _find_upload_dialog(title_regex=r".*Upload Options.*", backends=("uia", "win32")):

    """Return (dlg, backend) if found either as top-level or child of Excel."""

    for backend in backends:

        try:

            desk = Desktop(backend=backend)



            # Top-level

            try:

                dlg = desk.window(title_re=title_regex)

                if dlg.exists(timeout=0.2):

                    return dlg, backend

            except Exception:

                pass



            # Child of Excel

            try:

                excels = desk.windows(class_name_re=r"(XLMAIN|OpusApp|rctrl_renwnd32)")

                for ex in excels:

                    try:

                        dlg = ex.child_window(title_re=title_regex)

                        if dlg.exists(timeout=0.2):

                            return dlg, backend

                        for d in ex.descendants(title_re=title_regex):

                            return d, backend

                    except Exception:

                        continue

            except Exception:

                pass

        except Exception:

            continue

    return None, None



def _click_ok_then_wait_closed(dlg, wait_timeout=5) -> bool:

    """Click OK by several heuristics, then wait until dialog is gone."""

    def _try_btn(query_kwargs):

        try:

            btn = dlg.child_window(**query_kwargs)

            if not btn.exists(): return False

            btn.wait("enabled", timeout=2)

            try: btn.set_focus()

            except Exception: pass

            btn.click_input()

            return True

        except Exception:

            return False



    # Try by title

    for title in ("OK", "Ok", "&OK"):

        if _try_btn({"title": title, "control_type": "Button"}):

            break

    else:

        # Try common automation ids

        for aid in ("1", "okButton", "OKButton"):

            if _try_btn({"auto_id": aid, "control_type": "Button"}):

                break

        else:

            # Fallback: bottom-most button

            try:

                buttons = [b for b in dlg.descendants(control_type="Button")]

                if buttons:

                    btn = sorted(buttons, key=lambda b: (b.rectangle().bottom, b.rectangle().left))[-1]

                    btn.click_input()

                else:

                    raise RuntimeError("No buttons found")

            except Exception:

                try:

                    dlg.type_keys("{ENTER}")

                except Exception:

                    return False



    # Wait until dialog closes

    try:

        dlg.wait_not("visible", timeout=wait_timeout)

        return True

    except Exception:

        try:

            dlg.type_keys("{ENTER}")

            dlg.wait_not("visible", timeout=3)

            return True

        except Exception:

            return False



def handle_upload_options(timeout=25, title_regex=r".*Upload Options.*") -> bool:

    """Wait for the dialog and press OK. Returns True only if it actually closes."""

    end = time.time() + timeout

    while time.time() < end:

        dlg, _ = _find_upload_dialog(title_regex=title_regex)

        if not dlg:

            time.sleep(0.2)

            continue

        try:

            dlg.set_focus()

        except Exception:

            pass

        if _click_ok_then_wait_closed(dlg):

            print("[OK] Upload Options closed.")

            return True

        time.sleep(0.3)

    print(f"[WARN] Upload Options not closed within {timeout}s.")

    return False



# --------------------------- HELPERS ---------------------------

def get_open_wb_by_name(name: str) -> xw.Book:

    name = name.lower()

    for app in xw.apps:

        for wb in app.books:

            if wb.name.lower() == name:

                return wb

    raise FileNotFoundError(f"Open workbook '{name}' not found")



def _base_title(s: str) -> str:

    # "WorkDefinitions (1).xlsx" -> "workdefinitions (1)"

    return os.path.splitext(s)[0].lower()



def focus_excel_window(

    wb_name: str,

    keep_size: bool = True,        # keep current size/position

    allow_maximize: bool = False,  # ignored if keep_size=True

    aggressive: bool = True        # allow Alt+Tab fallback

) -> bool:

    """Focus the Excel window for `wb_name` without resizing unless minimized."""

    target = _base_title(wb_name)

    hwnd = None



    def enum_handler(h, _):

        nonlocal hwnd

        if win32gui.IsWindowVisible(h):

            title = win32gui.GetWindowText(h)

            # match workbook base title (e.g., "WorkDefinitions (1)")

            if target in title.lower():

                hwnd = h



    win32gui.EnumWindows(enum_handler, None)

    if not hwnd:

        return False



    # Restore only if minimized; otherwise leave size alone

    try:

        placement = win32gui.GetWindowPlacement(hwnd)  # (flags, showCmd, ...)

        show_cmd = placement[1]

        if show_cmd == win32con.SW_SHOWMINIMIZED:

            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)

            time.sleep(0.08)

        elif not keep_size and allow_maximize and show_cmd != win32con.SW_MAXIMIZE:

            win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)

            time.sleep(0.08)

    except Exception:

        pass



    # Try foreground

    try:

        win32gui.SetForegroundWindow(hwnd)

        time.sleep(0.05)

        return True

    except Exception:

        pass



    # pywinauto focus fallback

    try:

        Desktop(backend="uia").window(handle=hwnd).set_focus()

        time.sleep(0.05)

        return True

    except Exception:

        pass



    # Last resort: Alt+Tab nudge (enabled)

    if aggressive:

        try:

            pyautogui.keyDown('alt'); pyautogui.press('tab'); pyautogui.keyUp('alt')

            time.sleep(0.05)

            return True

        except Exception:

            pass



    return False



def _ribbon_worker(wb_name: str, action: str = "search"):

    """Send ribbon keys to Excel once focused (no resizing unless minimized)."""

    if not focus_excel_window(wb_name, keep_size=True, allow_maximize=False, aggressive=True):

        print(f"[ERROR] Could not focus Excel window for '{wb_name}'.")

        return



    time.sleep(0.50)

    # Alt → Y → 3 (Manage Work Definitions)

    pyautogui.hotkey('alt', 'y', '3', interval=0.5)

    time.sleep(0.15)



    # Then Y2 (Search) or Y1 (Upload)

    if action.lower() == "search":

        pyautogui.press(['y', '2'], interval=0.5)

        print("[INFO] Triggered: Search")

    elif action.lower() == "upload":

        pyautogui.press(['y', '1'], interval=0.5)

        print("[INFO] Triggered: Upload")

    else:

        print(f"[WARN] Unknown action '{action}'.")



def trigger_excel_ribbon(wb_name=DEST_WB_NAME, action="search"):

    t = threading.Thread(target=_ribbon_worker, args=(wb_name, action), daemon=True)

    t.start()

    print(f"[INFO] Ribbon trigger started for '{action}' in background.")



def wait_until_cell_contains(ws, cell: str, expected_substring: str,

                             timeout: int = 60, poll_interval: float = 0.5):

    end_time = time.time() + timeout

    needle = (expected_substring or "").strip().lower()

    while time.time() < end_time:

        try:

            val = str(ws[cell].value or "").strip()

            if needle in val.lower():

                print(f"✅ '{expected_substring}' found in {cell}: '{val}'")

                return True



        except Exception as e:

            print(f"[WARN] Reading {cell} failed: {e}")

        time.sleep(poll_interval)

    print(f"⏳ Timeout: '{expected_substring}' not found in {cell} after {timeout}s")

    return False



def _last_used_row_in_col(ws, col_letter: str) -> int:

    return ws.range(f"{col_letter}{ws.cells.last_cell.row}").end('up').row



def _read_col(ws, col, start, end):

    vals = ws.range(f"{col}{start}:{col}{end}").value

    return vals if isinstance(vals, list) else [vals]



def _extract_version(val):

    if val is None: return None

    if isinstance(val, (int, float)):

        try: return int(val)

        except Exception: return None

    m = re.search(r"\d+", str(val))

    return int(m.group(0)) if m else None



def find_rows_with_max_version(wsB, version_col=VERSION_COL, start_row=START_ROW):

    last_row = _last_used_row_in_col(wsB, version_col)

    if last_row < start_row:

        return [], None

    versions = _read_col(wsB, version_col, start_row, last_row)

    parsed = [_extract_version(v) for v in versions]

    valid = [v for v in parsed if v is not None]

    if not valid:

        return [], None

    max_version = max(valid)

    rows_with_max = [start_row + i for i, v in enumerate(parsed) if v == max_version]

    return rows_with_max, max_version



# --------------------------- MAIN ---------------------------

batch_code = input("Input your unique batch code. This will be used to import the delete file: ").strip()

wbA = get_open_wb_by_name(SRC_WB_NAME)

wbB = get_open_wb_by_name(DEST_WB_NAME)

wsA = wbA.sheets[SRC_WS_NAME]

wsB = wbB.sheets[DEST_WS_NAME]



wb_input = load_workbook(input_file) #User input

wb_template = load_workbook(template_file) #Template to draw from

wb_import = load_workbook(import_template_file, keep_vba=True) #The import file, keep vba is true to preserve the macro

ws_input = wb_input.active



#Collects all items from the wd to clean xcel

wbA.activate()

time.sleep(0.5)

wsA.activate()

time.sleep(0.5)

last_row_src = wsA.api.Cells(wsA.api.Rows.Count, 1).End(-4162).Row  # col A

wbB.activate()

time.sleep(0.5)

wsB.activate()

time.sleep(0.5)

refresh_list = set()

refresh_map = {}  # wd -> oracle_map

for row in range(2, last_row_src + 1):

    wd    = (wsA.cells(row, 1).value or "").strip()   # WD in Sheet2!A

    print(f"\n=== Checking WD '{wd}'")



    # Put WD into the search input and trigger Search

    wsB.range(DEST_WD_CELL).value = wd

    trigger_excel_ribbon(DEST_WB_NAME, action="search")



    # Wait until READY_CELL reflects the WD we just searched

    if not wait_until_cell_contains(wsB, READY_CELL, wd, timeout=180):

        print(f"[WARN] Skipping '{wd}' (search didn’t populate in time).")

        continue



    # 1) Collect rows at the max version, prints a list of all relevant rows

    rows_with_max, max_ver = find_rows_with_max_version(wsB, VERSION_COL, START_ROW)

    if not rows_with_max:

        print("  - No rows found for max version.")

        continue

    print(f"Max version: {max_ver}, total rows: {len(rows_with_max)}")



    # 2) Use Agile API to get child parts and qty/seq count, and then compare

    diff_qty = []

    missing_child = []

    needs_refresh = False

    agile_list = load_bom(wd)



    oracle_list = []

    for r in rows_with_max:

        oracle_list.append({

            "child": wsB.range(f"{CHILD_COL}{r}").value,

            "sequence": wsB.range(f"{SEQ_COL}{r}").value,

            "quantity": wsB.range(f"{QTY_COL}{r}").value

        })



    # Build lookup maps

    oracle_map = {

        d["child"]: {

            "quantity": d["quantity"],

            "sequence": d["sequence"]

        }

        for d in oracle_list

    }



    agile_map = {

        d["child"]: {

            "quantity": d["quantity"],

            "sequence": d["sequence"]

        }

        for d in agile_list

    }



    # Check for missing children

    for child in agile_map:

        if child not in oracle_map:

            missing_child.append(child)

            needs_refresh = True

            refresh_list.add(wd)

        else:

            # Check for quantity difference

            agile_qty = agile_map[child]["quantity"]

            oracle_qty = oracle_map[child]["quantity"]



            if float(agile_qty) != float(oracle_qty):

                diff_qty.append({"child": child,})

                needs_refresh = True

                refresh_list.add(wd)



    for child, data in oracle_map.items():

        if data.get("sequence") is None:

            missing_child.append(child)

            needs_refresh = True

            refresh_list.add(wd)



    if needs_refresh and missing_child:

        print(f"WD {wd} needs a refresh from missing children/not kitted in bom")

        refresh_map[wd] = {

        "oracle_map": dict(oracle_map),

        "version": max_ver

        }

        #print(missing_child)

    elif needs_refresh and diff_qty:

        print(f"WD {wd} needs a refresh from non-matching quantity")

        refresh_map[wd] = {

        "oracle_map": dict(oracle_map),

        "version": max_ver

        }

        #print(diff_qty)

    else:

        print("No issues with WD")



print(f"Final WD refresh list: {refresh_list}")

if refresh_list:

    print("Currently editing Import_WD excel")

    update_import_wd_excel(input_file, refresh_map)

    # Sheets

    ws_import_batches = wb_import["Import Batches"]

    ws_template_headers = wb_template["Work Definition Headers"]

    ws_output_headers = wb_import["Work Definition Headers"]



    # -----------------------------

    # Execute sheet-specific modules

    # -----------------------------

    write_batch_to_import_file(ws_import_batches, batch_code)



    # Write Work Definition Headers

    headers_start_row = 6

    write_work_definition_headers(

        ws_headers=ws_output_headers,

        batch_code=batch_code,

        refresh_map=refresh_map,

        start_row=headers_start_row

    )





    start_row = 6



    ws_output_items = wb_import["Operation Items - Standard"]



    for wd, payload in refresh_map.items():

        rows_written = write_operation_items_standard(

        ws_output_items=ws_output_items,

        wd_num=wd,

        batch_code=batch_code,

        start_row=start_row,

        oracle_map=payload["oracle_map"]

    )



        start_row += rows_written





# -----------------------------

# SAVE AS new batch file

# -----------------------------

output_path = ROOT_FOLDER / f"{batch_code}_to_delete.xlsm"

wb_import.save(output_path)



# -----------------------------

# CLOSE original template WITHOUT saving

# -----------------------------

wb_import.close()



print(f"\n✔ Successfully created: {output_path}")