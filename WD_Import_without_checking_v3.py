

import os, time, re, threading, pickle, sys

import xlwings as xw

import pyautogui

import win32gui, win32con

from pywinauto import Desktop

from lxml import etree

from pathlib import Path

from zeep import Client, Settings, helpers

from zeep.transports import Transport

from requests import Session

from requests.auth import HTTPBasicAuth

from typing import List, Dict, Optional

from openpyxl import load_workbook

from collections import Counter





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

CHECKPOINT_FILE = ROOT_FOLDER / "wd_refresh_checkpoint.pkl"

SRC_FILE = ROOT_FOLDER / "WDs to clean.xlsm"

JSON_HEADERS = {'Content-Type': 'application/json'}

BOM_INFO_URL = 'http://172.20.52.26/agile-graph-dev/get-bom-info'

input_file = ROOT_FOLDER / "Import_WD.xlsx"

template_file = ROOT_FOLDER / "Core" / "Update_Template.xlsx"

import_template_file = ROOT_FOLDER / "Core" / "WorkDefinitionTemplate_26B.xlsm"



# Open Workbooks that are to be located

SRC_WB_NAME = "WDs to clean.xlsm"

SRC_WS_NAME = "Sheet1"

DEST_WB_NAME = "WorkDefinitions.xlsx"

DEST_WS_NAME = "Operation Items - Standard"



DEST_WD_CELL = "D8"      # where you type the WD before Search

READY_CELL    = "F23"    # cell that shows the searched WD



NAME_COL     = "H"       # WD Name/Variant (Main, ALT_MFG, etc.)  <-- NEW

VERSION_COL  = "I"       # version column

CHILD_COL    = "R"       # child part column

SEQ_COL      = "Q"       # sequence column

QTY_COL      = "V"       # qty column

START_ROW    = 2





# --------------------------- AGILE SETUP ---------------------------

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





# --------------------------- HELPERS (Import_WD.xlsx) ---------------------------

def find_missing_sequences_dynamic(seq_list):

    """

    Detect missing sequence numbers without assuming start or step.

    Infers step from most common difference.

    Returns list of missing sequence values as strings.

    """



    # Clean & sort

    seqs = sorted(

        int(float(s)) for s in seq_list

        if s is not None and str(s).strip() != ""

    )



    if len(seqs) < 2:

        return []  # nothing to compare



    # Compute differences

    diffs = [

        b - a for a, b in zip(seqs, seqs[1:])

        if b - a > 0

    ]



    if not diffs:

        return []



    # Infer expected step (most common diff)

    step = Counter(diffs).most_common(1)[0][0]



    # Build expected full range

    expected = set(range(seqs[0], seqs[-1] + step, step))

    actual = set(seqs)



    missing = sorted(expected - actual)



    return [str(m) for m in missing]



def update_import_wd_excel_multi(input_file: Path, refresh_map_by_name: dict):

    """

    Clears Import_WD.xlsx columns A, B, C from row 2 onward,

    then writes:

      - WD number -> column A

      - Name      -> column B

      - Version   -> column C

    """

    wb = load_workbook(input_file)

    ws = wb.active



    last_row = ws.max_row



    for row in range(2, last_row + 1):

        ws[f"A{row}"].value = None

        ws[f"B{row}"].value = None

        ws[f"C{row}"].value = None

        ws[f"D{row}"].value = None



    write_row = 2

    for wd_name, wd_dict in refresh_map_by_name.items():

        for wd, payload in wd_dict.items():

            ws[f"A{write_row}"].value = wd

            ws[f"B{write_row}"].value = wd_name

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





def _norm_wd_name(name: Optional[str]) -> str:

    s = (name or "").strip()

    return s if s else "Main"





def _safe_fname(s: str) -> str:

    s = re.sub(r"[^A-Za-z0-9_\-]+", "_", (s or "").strip())

    return (s.lower() if s else "main")



def write_operation_items_standard(

    ws_output_items,

    wd_num: str,

    batch_code: str,

    start_row: int,

    oracle_map: dict,

):

    write_row = start_row

    material_sequences = []



    for child, data in sorted(

        oracle_map.items(),

        key=lambda x: _safe_sequence(x[1].get("sequence"))

    ):

        raw_seq = data.get("sequence")



        if raw_seq is None or str(raw_seq).strip() == "":

            continue



        # 🔥 Force clean integer sequence (fix 10.0 issue)

        try:

            seq = int(float(raw_seq))

        except Exception:

            continue



        material_sequences.append(seq)



        ws_output_items.cell(row=write_row, column=2).value = batch_code

        ws_output_items.cell(row=write_row, column=3).value = wd_num

        ws_output_items.cell(row=write_row, column=4).value = "DELETE"

        ws_output_items.cell(row=write_row, column=5).value = 10

        ws_output_items.cell(row=write_row, column=6).value = seq

        ws_output_items.cell(row=write_row, column=7).value = child

        ws_output_items.cell(row=write_row, column=8).value = 1



        write_row += 1



    missing_sequences = find_missing_sequences_dynamic(material_sequences)



    return (write_row - start_row), missing_sequences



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

      E: Organization

      G: Item

      J: Internal Name

      K: Version

    """

    write_row = start_row



    for wd, payload in refresh_map.items():

        version = payload["version"]

        wd_name = _norm_wd_name(payload.get("name"))



        ws_headers.cell(row=write_row, column=2).value = batch_code

        ws_headers.cell(row=write_row, column=3).value = wd

        ws_headers.cell(row=write_row, column=4).value = "UPDATE"



        # E: organization

        ws_headers.cell(row=write_row, column=5).value = "401SGP"



        # G: item

        ws_headers.cell(row=write_row, column=7).value = wd



        # J: internal name

        # Main -> ORA_MAIN, else use name directly (ALT_MFG, etc.)

        ws_headers.cell(row=write_row, column=10).value = (

            "ORA_MAIN" if wd_name.lower() == "main" else wd_name

        )



        # K: version

        ws_headers.cell(row=write_row, column=11).value = version



        write_row += 1



    return write_row - start_row





# --------------------------- AGILE BOM HELPERS ---------------------------

def extract_cell_value(row: dict, names: tuple) -> Optional[str]:

    """

    Extracts a value from Agile table row _value_1 based on tag names.

    """

    for elem in row.get("_value_1", []):

        tag = etree.QName(elem.tag).localname.lower()

        if tag in names:

            return elem.text

    return None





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

        qty = extract_cell_value(r, ("quantity", "qty", "bomquantity", "quantityper"))



        results.append({

            "child": child_part,

            "sequence": seq,

            "quantity": qty

        })



    return results





# --------------------------- UPLOAD DIALOG (left as-is) ---------------------------

def _find_upload_dialog(title_regex=r".*Upload Options.*", backends=("uia", "win32")):

    for backend in backends:

        try:

            desk = Desktop(backend=backend)

            try:

                dlg = desk.window(title_re=title_regex)

                if dlg.exists(timeout=0.2):

                    return dlg, backend

            except Exception:

                pass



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

    def _try_btn(query_kwargs):

        try:

            btn = dlg.child_window(**query_kwargs)

            if not btn.exists():

                return False

            btn.wait("enabled", timeout=2)

            try:

                btn.set_focus()

            except Exception:

                pass

            btn.click_input()

            return True

        except Exception:

            return False



    for title in ("OK", "Ok", "&OK"):

        if _try_btn({"title": title, "control_type": "Button"}):

            break

    else:

        for aid in ("1", "okButton", "OKButton"):

            if _try_btn({"auto_id": aid, "control_type": "Button"}):

                break

        else:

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





# --------------------------- EXCEL WINDOW + SEARCH HELPERS ---------------------------

def get_open_wb_by_name(name: str) -> xw.Book:

    name = name.lower()

    for app in xw.apps:

        for wb in app.books:

            if wb.name.lower() == name:

                return wb

    raise FileNotFoundError(f"Open workbook '{name}' not found")





def _base_title(s: str) -> str:

    return os.path.splitext(s)[0].lower()





def focus_excel_window(

    wb_name: str,

    keep_size: bool = True,

    allow_maximize: bool = False,

    aggressive: bool = True

) -> bool:

    target = _base_title(wb_name)

    hwnd = None



    def enum_handler(h, _):

        nonlocal hwnd

        if win32gui.IsWindowVisible(h):

            title = win32gui.GetWindowText(h)

            if target in title.lower():

                hwnd = h



    win32gui.EnumWindows(enum_handler, None)

    if not hwnd:

        return False



    try:

        placement = win32gui.GetWindowPlacement(hwnd)

        show_cmd = placement[1]

        if show_cmd == win32con.SW_SHOWMINIMIZED:

            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)

            time.sleep(0.08)

        elif not keep_size and allow_maximize and show_cmd != win32con.SW_MAXIMIZE:

            win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)

            time.sleep(0.08)

    except Exception:

        pass



    try:

        win32gui.SetForegroundWindow(hwnd)

        time.sleep(0.05)

        return True

    except Exception:

        pass



    try:

        Desktop(backend="uia").window(handle=hwnd).set_focus()

        time.sleep(0.05)

        return True

    except Exception:

        pass



    if aggressive:

        try:

            pyautogui.keyDown('alt'); pyautogui.press('tab'); pyautogui.keyUp('alt')

            time.sleep(0.05)

            return True

        except Exception:

            pass



    return False





def _ribbon_worker(wb_name: str, action: str = "search"):

    if not focus_excel_window(wb_name, keep_size=True, allow_maximize=False, aggressive=True):

        print(f"[ERROR] Could not focus Excel window for '{wb_name}'.")

        return



    time.sleep(0.50)

    pyautogui.hotkey('alt', 'y', '2', interval=0.5)

    time.sleep(0.15)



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

                             timeout: int = 120, poll_interval: float = 0.5):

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

    if val is None:

        return None

    if isinstance(val, (int, float)):

        try:

            return int(val)

        except Exception:

            return None

    m = re.search(r"\d+", str(val))

    return int(m.group(0)) if m else None





def find_rows_with_max_version_by_name(

    wsB,

    name_col=NAME_COL,

    version_col=VERSION_COL,

    start_row=START_ROW

):

    """

    Returns dict:

      wd_name -> {"rows": [...], "max_version": int}

    """

    last_row = _last_used_row_in_col(wsB, version_col)

    if last_row < start_row:

        return {}



    names = _read_col(wsB, name_col, start_row, last_row)

    versions = _read_col(wsB, version_col, start_row, last_row)



    grouped = {}  # name -> list[(row, parsed_ver)]

    for idx, (nm, ver) in enumerate(zip(names, versions)):

        row = start_row + idx

        wd_name = _norm_wd_name(nm)

        pv = _extract_version(ver)

        if pv is None:

            continue

        grouped.setdefault(wd_name, []).append((row, pv))



    result = {}

    for wd_name, rv in grouped.items():

        max_ver = max(v for _, v in rv)

        rows_with_max = [r for r, v in rv if v == max_ver]

        result[wd_name] = {"rows": rows_with_max, "max_version": max_ver}



    return result







# --------------------------- CHECKPOINT HELPERS ---------------------------

def count_checkpoint_wds(refresh_map_by_name: dict) -> int:

    return sum(len(wd_dict) for wd_dict in refresh_map_by_name.values())





def save_checkpoint(refresh_map_by_name: dict, batch_code: str, processed_wds: set, skipped_list: set):

    payload = {

        "batch_code": batch_code,

        "refresh_map_by_name": refresh_map_by_name,

        "processed_wds": processed_wds,

        "skipped_list": skipped_list,

        "saved_at": time.strftime("%Y-%m-%d %H:%M:%S"),

    }

    with open(CHECKPOINT_FILE, "wb") as f:

        pickle.dump(payload, f)



    print(

        f"[CHECKPOINT] Saved {count_checkpoint_wds(refresh_map_by_name)} collected WDs "

        f"at {payload['saved_at']} -> {CHECKPOINT_FILE}"

    )





def load_checkpoint() -> dict:

    with open(CHECKPOINT_FILE, "rb") as f:

        payload = pickle.load(f)



    # Backward compatibility if an older checkpoint only stored the raw dict

    if isinstance(payload, dict) and "refresh_map_by_name" not in payload:

        payload = {

            "batch_code": "RECOVERED",

            "refresh_map_by_name": payload,

            "processed_wds": set(),

            "skipped_list": set(),

            "saved_at": "unknown",

        }



    payload.setdefault("processed_wds", set())

    payload.setdefault("skipped_list", set())

    return payload





def read_wds_to_clean(src_file: Path) -> list:

    """

    Reads WDs to clean from column A of WDs to clean.xlsm using openpyxl.

    This means WDs to clean.xlsm no longer needs to be open in Excel.

    """

    if not src_file.exists():

        raise FileNotFoundError(f"Source workbook not found: {src_file}")



    wb = load_workbook(src_file, data_only=True, read_only=True, keep_vba=True)

    if SRC_WS_NAME not in wb.sheetnames:

        wb.close()

        raise RuntimeError(f"Sheet '{SRC_WS_NAME}' not found in {src_file}")



    ws = wb[SRC_WS_NAME]

    wds = []

    for row in range(2, ws.max_row + 1):

        val = ws.cell(row=row, column=1).value

        wd = "" if val is None else str(val).strip()

        if wd:

            wds.append(wd)



    wb.close()

    return wds





def generate_to_delete_files(refresh_map_by_name: dict, batch_code: str, skipped_list: set):

    """

    Generates Import_WD.xlsx and the *_to_delete.xlsm files purely from refresh_map_by_name.

    This can be called after a normal completed search OR directly from a checkpoint after a crash.

    """

    if not refresh_map_by_name:

        print("\nNo WDs require refresh (no import files created).")

        return



    print("\nCurrently editing Import_WD.xlsx")

    update_import_wd_excel_multi(input_file, refresh_map_by_name)



    wb_input = load_workbook(input_file)

    ws_input = wb_input.active



    # Create one import workbook per WD-name group (no mixing)

    for wd_name, wd_dict in refresh_map_by_name.items():

        name_token = _safe_fname(wd_name)

        batch_code_name = f"{batch_code}_{name_token}"

        wb_import = load_workbook(import_template_file, keep_vba=True)

        for ws in wb_import.worksheets:

            if len(ws._images):

                print(f"Removing {len(ws._images)} images from {ws.title}")

        ws._images = []

        ws_import_batches = wb_import["Import Batches"]

        ws_output_headers = wb_import["Work Definition Headers"]

        ws_output_items = wb_import["Operation Items - Standard"]



        # Batch code in template

        write_batch_to_import_file(ws_import_batches, batch_code_name)



        # Headers

        headers_start_row = 6

        write_work_definition_headers(

            ws_headers=ws_output_headers,

            batch_code=batch_code_name,

            refresh_map=wd_dict,

            start_row=headers_start_row,

        )



        # Operation items

        start_row = 6

        autosave_every = 50

        wd_write_count = 0



        output_path = ROOT_FOLDER / f"{batch_code_name}_to_delete.xlsm"



        # Create visible recovery file immediately.

        for ws in wb_import.worksheets:

                print(

                    ws.title,

                    len(getattr(ws, "_images", []))

                )

                ws._images = []

            

        wb_import.save(output_path)

        print(f"[INIT SAVE] {output_path}")



        for wd, payload in wd_dict.items():

            rows_written, missing = write_operation_items_standard(

                ws_output_items=ws_output_items,

                wd_num=wd,

                batch_code=batch_code_name,

                start_row=start_row,

                oracle_map=payload["oracle_map"],

            )



            # Write missing sequences immediately per WD

            if missing:

                for r in range(2, ws_input.max_row + 1):

                    if (

                        ws_input.cell(r, 1).value == wd and

                        ws_input.cell(r, 2).value == wd_name

                    ):

                        ws_input.cell(r, 4).value = ";".join(missing)



            start_row += rows_written

            wd_write_count += 1



            if wd_write_count % autosave_every == 0:

                wb_import.save(output_path)

                wb_input.save(input_file)

                print(f"[AUTOSAVE] Saved {wd_write_count} WDs to: {output_path}")



        wb_import.save(output_path)

        wb_import.close()

        print(f"\n✔ Successfully created: {output_path}")



    wb_input.save(input_file)

    wb_input.close()

    print(f"Skipped list = {','.join(sorted(skipped_list))}")





def collect_refresh_data(batch_code: str, existing_payload: Optional[dict] = None):

    """

    Search phase. Collects WD BOM structures into refresh_map_by_name.

    Checkpoints every 50 WDs so a crash can later generate *_to_delete.xlsm from the pickle.

    """

    if existing_payload:

        refresh_map_by_name = existing_payload.get("refresh_map_by_name", {})

        processed_wds = set(existing_payload.get("processed_wds", set()))

        skipped_list = set(existing_payload.get("skipped_list", set()))

        print(

            f"[RESUME] Loaded checkpoint with "

            f"{count_checkpoint_wds(refresh_map_by_name)} collected WDs."

        )

    else:

        refresh_map_by_name = {}

        processed_wds = set()

        skipped_list = set()



    # WDs to clean no longer needs to be open.

    wds_to_clean = read_wds_to_clean(SRC_FILE)

    print(f"[INFO] Loaded {len(wds_to_clean)} WDs from {SRC_FILE}")



    # WorkDefinitions.xlsx still needs to be open because this script drives its search UI.

    wbB = get_open_wb_by_name(DEST_WB_NAME)

    wsB = wbB.sheets[DEST_WS_NAME]



    wbB.activate(); time.sleep(0.5)

    wsB.activate(); time.sleep(0.5)



    searched_since_checkpoint = 0



    for wd in wds_to_clean:

        if wd in processed_wds:

            print(f"[SKIP] Already processed from checkpoint: {wd}")

            continue



        if len(wd) > 18:

            print(f"\nSkipped {wd} due to name length.")

            skipped_list.add(wd)

            processed_wds.add(wd)

            continue



        print(f"\n=== Checking WD '{wd}'")



        # Put WD into the search input and trigger Search

        wsB.range(DEST_WD_CELL).value = wd

        trigger_excel_ribbon(DEST_WB_NAME, action="search")



        # Wait until READY_CELL reflects the WD we just searched

        if not wait_until_cell_contains(wsB, READY_CELL, wd, timeout=180):

            print(f"[WARN] Skipping '{wd}' (search didn’t populate in time).")

            processed_wds.add(wd)

            continue



        # Find max-version rows grouped by WD name

        name_groups = find_rows_with_max_version_by_name(

            wsB,

            name_col=NAME_COL,

            version_col=VERSION_COL,

            start_row=START_ROW,

        )



        if not name_groups:

            print("  - No rows found for any name/version.")

            processed_wds.add(wd)

            continue



        # FULL REFRESH MODE:

        # Skip Agile entirely; always rebuild from Oracle side (Excel WorkDefinition)

        for wd_name, info in name_groups.items():

            rows_with_max = info["rows"]

            max_ver = info["max_version"]



            print(f"Name: {wd_name} | Max version: {max_ver} | Rows: {len(rows_with_max)}")



            oracle_list = []

            for r in rows_with_max:

                child = wsB.range(f"{CHILD_COL}{r}").value

                seq = wsB.range(f"{SEQ_COL}{r}").value

                qty = wsB.range(f"{QTY_COL}{r}").value



                if child:

                    oracle_list.append({

                        "child": child,

                        "sequence": seq,

                        "quantity": qty,

                    })



            # This is the BOM structure that is preserved in the checkpoint.

            oracle_map = {

                d["child"]: {

                    "quantity": d["quantity"],

                    "sequence": d["sequence"],

                }

                for d in oracle_list

            }



            refresh_map_by_name.setdefault(wd_name, {})[wd] = {

                "oracle_map": oracle_map,

                "version": max_ver,

                "name": wd_name,

            }



        processed_wds.add(wd)

        searched_since_checkpoint += 1



        if searched_since_checkpoint % 50 == 0:

            save_checkpoint(refresh_map_by_name, batch_code, processed_wds, skipped_list)

            # Also update Import_WD.xlsx from the checkpoint so it reflects current progress.

            update_import_wd_excel_multi(input_file, refresh_map_by_name)

            print(f"[CHECKPOINT] Import_WD.xlsx updated after {searched_since_checkpoint} new searches.")



    save_checkpoint(refresh_map_by_name, batch_code, processed_wds, skipped_list)

    update_import_wd_excel_multi(input_file, refresh_map_by_name)

    print("[CHECKPOINT] Final checkpoint and Import_WD.xlsx saved.")



    return refresh_map_by_name, skipped_list





# --------------------------- MAIN ---------------------------

def main():

    checkpoint_payload = None



    if CHECKPOINT_FILE.exists():

        try:

            checkpoint_payload = load_checkpoint()

            saved_at = checkpoint_payload.get("saved_at", "unknown")

            saved_batch = checkpoint_payload.get("batch_code", "")

            saved_count = count_checkpoint_wds(checkpoint_payload.get("refresh_map_by_name", {}))



            print("\n[RECOVERY] Existing checkpoint detected.")

            print(f"  Saved at     : {saved_at}")

            print(f"  Batch code   : {saved_batch}")

            print(f"  Collected WDs: {saved_count}")

            print("\nChoose one:")

            print("1 - Generate *_to_delete.xlsm from checkpoint now")

            print("2 - Resume WD search from checkpoint")

            print("3 - Start over and delete checkpoint")



            choice = input("Selection: ").strip()



            if choice == "1":

                batch_code = saved_batch or input("Input batch code: ").strip()

                generate_to_delete_files(

                    checkpoint_payload["refresh_map_by_name"],

                    batch_code,

                    set(checkpoint_payload.get("skipped_list", set())),

                )

                return



            if choice == "2":

                batch_code = saved_batch or input("Input batch code: ").strip()

                refresh_map_by_name, skipped_list = collect_refresh_data(

                    batch_code,

                    existing_payload=checkpoint_payload,

                )

                generate_to_delete_files(refresh_map_by_name, batch_code, skipped_list)

                if CHECKPOINT_FILE.exists():

                    CHECKPOINT_FILE.unlink()

                    print("[CHECKPOINT] Removed checkpoint after successful generation.")

                return



            if choice == "3":

                CHECKPOINT_FILE.unlink()

                print("[CHECKPOINT] Deleted old checkpoint.")

                checkpoint_payload = None

            else:

                print("Invalid selection. Exiting without changes.")

                return



        except Exception as e:

            import traceback



            print("\n[RECOVERY ERROR]")

            traceback.print_exc()

            print(f"[WARN] Could not load checkpoint: {e}")

            print("Starting fresh.")

            checkpoint_payload = None



    batch_code = input("Input your unique batch code. This will be used to import the delete file: ").strip()

    refresh_map_by_name, skipped_list = collect_refresh_data(batch_code)



    print(f"\nFinal collected WD count: {count_checkpoint_wds(refresh_map_by_name)}")

    generate_to_delete_files(refresh_map_by_name, batch_code, skipped_list)



    if CHECKPOINT_FILE.exists():

        CHECKPOINT_FILE.unlink()

        print("[CHECKPOINT] Removed checkpoint after successful generation.")





if __name__ == "__main__":

    main()

