import os

import threading

import sys

from concurrent.futures import ThreadPoolExecutor, as_completed

from pathlib import Path

from openpyxl import load_workbook

from zeep import Client, Settings, helpers

from zeep.transports import Transport

from requests import Session

from requests.auth import HTTPBasicAuth

from lxml import etree



#----------------------------------------------------

# Configuration

#----------------------------------------------------

SCRIPT_ROOT = next(

    (parent for parent in Path(__file__).resolve().parents if (parent / "script_credentials.py").exists()),

    Path(__file__).resolve().parent,

)

if str(SCRIPT_ROOT) not in sys.path:

    sys.path.insert(0, str(SCRIPT_ROOT))



from script_credentials import get_agile_credentials



ROOT_FOLDER = Path(os.path.abspath(os.path.dirname(__file__)))

JSON_HEADERS = {'Content-Type': 'application/json'}

BOM_INFO_URL = 'http://172.20.52.26/agile-graph-dev/get-bom-info'

input_file = ROOT_FOLDER / "Import_WD.xlsx"

template_file = ROOT_FOLDER / "Core" / "Update_Template.xlsx"

import_template_file = ROOT_FOLDER / "Core" / "WorkDefinitionTemplate_26B.xlsm"

AGILE_WSDL = "http://pagapps1.ichorsystems.com:7001/CoreService/services/Table?wsdl"

AGILE_USER, AGILE_PASS = get_agile_credentials()



MAX_WORKERS = 8  # tune to how many parallel connections Agile tolerates



#----------------------------------------------------

# Per-thread zeep client

# zeep Client objects are not thread-safe, so each

# worker thread gets its own via threading.local().

#----------------------------------------------------

_thread_local = threading.local()



def get_client():

    """Return a zeep Client and its bound types for the current thread."""

    if not hasattr(_thread_local, "client"):

        session = Session()

        session.auth = HTTPBasicAuth(AGILE_USER, AGILE_PASS)

        transport = Transport(session=session)

        settings  = Settings(strict=False, xml_huge_tree=True)

        c = Client(AGILE_WSDL, transport=transport, settings=settings)

        _thread_local.client               = c

        _thread_local.RequestTableType    = c.get_type(

            "{http://xmlns.oracle.com/AgileObjects/Core/Table/V1}RequestTableType"

        )

        _thread_local.LoadTableRequestType = c.get_type(

            "{http://xmlns.oracle.com/AgileObjects/Core/Table/V1}LoadTableRequestType"

        )

    return (

        _thread_local.client,

        _thread_local.RequestTableType,

        _thread_local.LoadTableRequestType,

    )



# Static SOAP client for non-threaded functions (unchanged)

_session = Session()

_session.auth = HTTPBasicAuth(AGILE_USER, AGILE_PASS)

_transport = Transport(session=_session)

_settings = Settings(strict=False, xml_huge_tree=True)



_agile_client = Client(AGILE_WSDL, transport=_transport, settings=_settings)



RequestTableType = _agile_client.get_type(

    "{http://xmlns.oracle.com/AgileObjects/Core/Table/V1}RequestTableType"

)

LoadTableRequestType = _agile_client.get_type(

    "{http://xmlns.oracle.com/AgileObjects/Core/Table/V1}LoadTableRequestType"

)





#---------------HELPER FUNCTIONS----------------

FBDI_HEADER_ROW = 5


def _normalize_fbdi_header(value):
    """Normalize an Oracle interface-column name from row 5."""
    if value is None:
        return None
    return " ".join(str(value).split())


def _build_fbdi_column_map(ws_template, ws_output):
    """Map source columns to output columns using Oracle's row-5 names."""
    output_columns = {}
    for column in range(2, ws_output.max_column + 1):
        header = _normalize_fbdi_header(
            ws_output.cell(row=FBDI_HEADER_ROW, column=column).value
        )
        if header:
            if header in output_columns:
                raise ValueError(
                    f"Duplicate row-5 header '{header}' in sheet '{ws_output.title}'"
                )
            output_columns[header] = column

    column_map = {}
    for column in range(2, ws_template.max_column + 1):
        header = _normalize_fbdi_header(
            ws_template.cell(row=FBDI_HEADER_ROW, column=column).value
        )
        if header in output_columns:
            column_map[column] = output_columns[header]

    if not column_map:
        raise ValueError(
            f"No matching row-5 headers found for sheet '{ws_output.title}'"
        )

    return column_map



def write_batch_to_import_file(ws_import_batches, batch_code: str):

    ws_import_batches["B6"] = batch_code

    ws_import_batches["C6"] = batch_code



def write_work_definition_headers(ws_input, ws_template_headers, ws_output_headers, batch_code: str):



    wd_list = []

    row = 2

    while True:

        wd_num = ws_input[f"A{row}"].value

        tmpl = ws_input[f"B{row}"].value

        version = ws_input[f"C{row}"].value



        if wd_num is None:

            break



        wd_list.append(

            (str(wd_num).strip(), str(tmpl).strip(), str(version).strip())

        )

        row += 1



    if not wd_list:

        raise ValueError("No WDs found in Import_WD.xlsx")



    max_cols = ws_template_headers.max_column
    column_map = _build_fbdi_column_map(ws_template_headers, ws_output_headers)

    write_row = 6



    for wd_num, tmpl, version in wd_list:



        for r in ws_template_headers.iter_rows(min_row=2, max_col=max_cols, values_only=True):

            template_name = r[0]



            if template_name != tmpl:

                continue



            row_data = list(r[1:])



            for i, cell in enumerate(row_data):

                if isinstance(cell, str):

                    cell = cell.replace("__BATCH__", batch_code)

                    cell = cell.replace("__WD__", wd_num)

                    cell = cell.replace("__VERSION__", str(version))

                    row_data[i] = cell



            for source_column, output_column in column_map.items():
                value = row_data[source_column - 2]

                ws_output_headers.cell(row=write_row, column=output_column, value=value)



            write_row += 1



def write_work_definition_operations(

    ws_input,

    ws_template_ops,

    ws_output_ops,

    batch_code: str,

    start_row: int

):

    wd_list = []

    row = 2

    while True:

        wd_num = ws_input[f"A{row}"].value

        tmpl = ws_input[f"B{row}"].value

        if wd_num is None:

            break

        wd_list.append((str(wd_num).strip(), str(tmpl).strip()))

        row += 1



    if not wd_list:

        raise ValueError("No WDs found in Import_WD.xlsx")



    max_cols = ws_template_ops.max_column
    column_map = _build_fbdi_column_map(ws_template_ops, ws_output_ops)

    write_row = start_row



    for wd_num, tmpl in wd_list:



        for r in ws_template_ops.iter_rows(min_row=2, max_col=max_cols, values_only=True):

            template_name = r[0]



            if template_name != tmpl:

                continue



            row_data = list(r[1:])



            for i, cell in enumerate(row_data):

                if isinstance(cell, str):

                    cell = cell.replace("__BATCH__", batch_code)

                    cell = cell.replace("__WD__", wd_num)

                    row_data[i] = cell



            for source_column, output_column in column_map.items():
                value = row_data[source_column - 2]

                ws_output_ops.cell(row=write_row, column=output_column, value=value)



            write_row += 1



def write_operation_resources(

    ws_input,

    ws_template_res,

    ws_output_res,

    batch_code: str,

    start_row: int

):

    wd_list = []

    row = 2

    while True:

        wd_num = ws_input[f"A{row}"].value

        tmpl = ws_input[f"B{row}"].value

        if wd_num is None:

            break

        wd_list.append((str(wd_num).strip(), str(tmpl).strip()))

        row += 1



    if not wd_list:

        raise ValueError("No WDs found in Import_WD.xlsx")



    max_cols = ws_template_res.max_column
    column_map = _build_fbdi_column_map(ws_template_res, ws_output_res)

    write_row = start_row



    for wd_num, tmpl in wd_list:



        for r in ws_template_res.iter_rows(min_row=2, max_col=max_cols, values_only=True):

            template_name = r[0]



            if template_name != tmpl:

                continue



            row_data = list(r[1:])



            for i, cell in enumerate(row_data):

                if isinstance(cell, str):

                    cell = cell.replace("__BATCH__", batch_code)

                    cell = cell.replace("__WD__", wd_num)

                    row_data[i] = cell



            for source_column, output_column in column_map.items():
                value = row_data[source_column - 2]

                ws_output_res.cell(row=write_row, column=output_column, value=value)



            write_row += 1



def _extract_text(elem):

    """Return text content from XML element."""

    if elem is None:

        return ""

    return "".join(elem.itertext()).strip()





def _fetch_bom_children(wd_num: str):

    """

    Worker function — runs in a thread.

    Each thread uses its own zeep client via get_client().

    Returns (wd_num, [(child_pn, qty), ...])

    """

    client, RequestTableType, LoadTableRequestType = get_client()



    table_request = RequestTableType(

        classIdentifier="Part",

        objectNumber=wd_num,

        tableIdentifier="BOM"

    )

    load_request = LoadTableRequestType(tableRequest=[table_request])



    try:

        response = client.service.loadTable(load_request)

        data = helpers.serialize_object(response)

    except Exception as e:

        print(f"[ERROR] SOAP BOM load failed for {wd_num}: {e}")

        return wd_num, []



    try:

        rows = data["tableContents"][0]["row"]

    except Exception:

        print(f"[WARN] No BOM table returned for {wd_num}")

        return wd_num, []



    results = []

    for row in rows:

        info  = row.get("additionalRowInfo", {})

        level = info.get("level", None)

        if level != 1:

            continue



        child = row["objectReferentId"]["objectName"]

        qty   = ""

        for elem in row.get("_value_1", []):

            tag = etree.QName(elem.tag).localname

            if tag == "qty":

                qty = _extract_text(elem)

                break



        results.append((child, qty))



    return wd_num, results





def parse_missing_sequences(cell_value):

    """

    Parses a cell like:

      "90;110;130"

    into a set of ints: {90, 110, 130}

    """

    if not cell_value:

        return set()



    result = set()

    for part in str(cell_value).split(";"):

        part = part.strip()

        if part.isdigit():

            result.add(int(part))

    return result



def write_operation_items_standard(

    ws_input,

    ws_template_items,

    ws_output_items,

    batch_code: str,

    start_row: int

):

    """

    Fills the 'Operation Items - Standard' sheet.

    BOM fetches for all WDs run in parallel via a thread pool.

    Excel writes happen on the main thread after all fetches complete.

    Skips sequence numbers listed in Import_WD.xlsx column D.

    """



    # ------------------------

    # Read WD list (incl. missing sequences)

    # ------------------------

    wd_list = []

    row = 2

    while True:

        wd_num      = ws_input[f"A{row}"].value

        tmpl        = ws_input[f"B{row}"].value

        missing_raw = ws_input[f"D{row}"].value

        if wd_num is None:

            break



        missing_set = parse_missing_sequences(missing_raw)

        wd_list.append((str(wd_num).strip(), str(tmpl).strip(), missing_set))

        row += 1



    if not wd_list:

        raise ValueError("No WDs found in Import_WD.xlsx")



    max_cols = ws_template_items.max_column
    column_map = _build_fbdi_column_map(ws_template_items, ws_output_items)



    # ── Fetch all BOMs in parallel ───────────────────────────────────────────

    print(f"Fetching BOM for {len(wd_list)} WDs with {MAX_WORKERS} workers...")

    bom_results = {}  # wd_num → [(child_pn, qty), ...]



    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:

        futures = {

            executor.submit(_fetch_bom_children, wd_num): wd_num

            for wd_num, _, _ in wd_list

        }

        for future in as_completed(futures):

            wd_num, children = future.result()

            bom_results[wd_num] = children

            print(f"  ✔ BOM fetched for {wd_num} ({len(children)} children)")



    # ── Write to Excel on main thread (openpyxl is not thread-safe) ─────────

    write_row = start_row



    for wd_num, tmpl, missing_sequences in wd_list:  # preserve original row order



        # Find template row

        template_row = None

        for r in ws_template_items.iter_rows(min_row=2, max_col=max_cols, values_only=True):

            if r[0] == tmpl:

                template_row = r

                break



        if template_row is None:

            print(f"[WARN] No Operation Items template for '{tmpl}' — skipping WD {wd_num}")

            continue



        base_row_data = list(template_row[1:])



        children = bom_results.get(wd_num, [])

        if not children:

            print(f"[WARN] No BOM returned for {wd_num}")

            continue



        # ------------------------

        # Sequence generation with skipping (unchanged logic)

        # ------------------------

        sequence = 10



        for (child_pn, child_qty) in children:



            # Skip missing sequences

            while sequence in missing_sequences:

                sequence += 10



            row_data = []

            for cell in base_row_data:

                if isinstance(cell, str):

                    cell = cell.replace("__BATCH__", batch_code)

                    cell = cell.replace("__WD__", wd_num)

                    cell = cell.replace("__ITEM__", child_pn)

                    cell = cell.replace("__QTY__", str(child_qty))

                    cell = cell.replace("__SEQUENCE__", str(sequence))

                row_data.append(cell)



            for source_column, output_column in column_map.items():
                value = row_data[source_column - 2]

                ws_output_items.cell(row=write_row, column=output_column, value=value)



            write_row += 1

            sequence += 10





#----------------------------------------------------

# MAIN

#----------------------------------------------------

if __name__ == "__main__":

    batch_code = input("Input your unique batch code. This will be used to identify the file in oracle: ").strip()



    wb_input    = load_workbook(input_file)

    wb_template = load_workbook(template_file)

    wb_import   = load_workbook(import_template_file, keep_vba=True)



    ws_input = wb_input.active



    ws_import_batches   = wb_import["Import Batches"]

    ws_template_headers = wb_template["Work Definition Headers"]

    ws_output_headers   = wb_import["Work Definition Headers"]



    write_batch_to_import_file(ws_import_batches, batch_code)



    write_work_definition_headers(

        ws_input,

        ws_template_headers,

        ws_output_headers,

        batch_code,

    )



    ws_template_ops = wb_template["Work Definition Operations"]

    ws_output_ops   = wb_import["Work Definition Operations"]



    ws_template_items = wb_template["Operation Items - Standard"]

    ws_output_items   = wb_import["Operation Items - Standard"]



    write_operation_items_standard(

        ws_input=ws_input,

        ws_template_items=ws_template_items,

        ws_output_items=ws_output_items,

        batch_code=batch_code,

        start_row=6

    )



    output_path = ROOT_FOLDER / f"{batch_code}_to_import.xlsm"

    wb_import.save(output_path)

    wb_import.close()



    print(f"\n✔ Successfully created: {output_path}")
