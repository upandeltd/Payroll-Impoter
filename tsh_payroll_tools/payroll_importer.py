"""
TSH Payroll Importer — server-side logic.

Reads the monthly payroll report exactly as Paymaster exports it and updates
the pay fields on each Employee through a standard Data Import.

Whitelisted API surface:
  analyze_payroll_file(file_url)                         → summary, no writes
  run_payroll_import(file_url, zero_missing_staff=0)     → creates + starts a Data Import

How a file is read:
  File         Excel only (.xlsx, .xlsm). Other formats get a "save as .xlsx" message.
  Headings     The first row, within the first HEADER_SCAN_ROWS rows, that has a
               "Payroll No." cell. Title rows above it are ignored. The first sheet
               with such a row is used; other sheets are named in the summary.
  Rows         Blank rows, total rows ("Grand Total (160)") and section rows
               (no digit in the ID cell, e.g. "Department: Kitchen") are skipped.
  Employee     "Payroll No." is the only identifier and must equal the Employee
               ID; case and extra spaces are ignored. The name column is only
               compared, never required.
  Columns      Matched by COLUMN_MAP, or by the Employee field's own label (e.g.
               "Basic Pay"); case and extra spaces are ignored. An optional sheet
               with a "Payroll column" heading in row 1 overrides the map.
  Values       Blank, "-" and spaces mean 0, so last month's amount is cleared.
               Any other text stops the import.
  Not in file  RESET_IF_MISSING fields are set to 0. Other usual columns that are
               missing are reported: those fields keep their current values.
               Active staff on the same salary structure as the file's staff, but
               missing from it, are listed and can have every imported field set to 0.
  Draft slips  Listed: they recalculate from the new values if saved afterwards.
"""

import os
import re
import zipfile
from io import BytesIO

import frappe
from frappe import _
from frappe.utils import cint, flt, today
import openpyxl


HEADER_SCAN_ROWS = 15
ID_COLUMN = "Payroll No."
NAME_COLUMN = "Employee Name"
MAPPING_SHEET_HEADER = "Payroll column"
EXCEL_EXTENSIONS = (".xlsx", ".xlsm")
NUMBER_FIELDTYPES = ("Currency", "Float", "Int")

# ── Built-in mapping: payroll report column → Employee fieldname ──────────────
# The TSH Paymaster report. Several columns may point to one field (aliases);
# a file may only contain one of them. Each field's Employee label is accepted too.
COLUMN_MAP = {
    # Earnings
    "Basic Salary":                     "basic_pay",
    "HRA":                              "custom_house_allowance",
    "Housing Allowance":                "custom_house_allowance",
    "ABSENT AMOUNT":                    "custom_absent_amount",
    "ACTING ALLOWANCE":                 "custom_acting_allowance",
    "BONUS":                            "custom_employee_bonus",
    "COMMISSIONS":                      "custom_commission",
    "INCENTIVE AMOUNT":                 "custom_incentive_amount",
    "LEAVE TRAVEL ALLOWANCE":           "custom_leave_travel_allowance",
    "NIGHT SHIFT ALLOWANCE":            "custom_night_shift_allowance",
    "TRAVEL ALLOWANCE":                 "custom_travel_allowance",
    "SERVICE CHARGE":                   "custom_service_charge",
    # Final dues
    "FINAL DUES LEAVE PAY":             "custom_final_dues_leave_pay",
    "FINAL DUES PH":                    "custom_final_dues_ph",
    "DAYS IN LIEU OF NOTICE PAY":       "custom_days_in_lieu_of_notice_pay",
    # Deductions
    "Pension Employee":                 "custom_pension",
    "HELB":                             "custom_helb",
    "SALARY ADVANCE":                   "custom_salary_advance",
    "STAFF LOAN":                       "custom_staff_loan",
    "CARITAS BANK LOANS":               "custom_caritas_bank_loans",
    "DUKA PURCHASES":                   "custom_duka_purchases",
    "GARNISH":                          "custom_garnish",
    "KENTOURS SACCO":                   "custom_kentours_sacco",
    "CAR DEDUCTION":                    "custom_car_deductions",
    "UNPAID LEAVE":                     "custom_unpaid_leave",
    "LOAN CHECK OFF":                   "custom_loan_check_off",
    "MADISON INSUARANCE":               "custom_madison_insuarance",
    "MEDICAL COVER":                    "custom_medical_cover",
    "RENT RECOVERY":                    "custom_rent_recovery",
    "STAFF BILLS":                      "custom_staff_bills",
    "STAFF DEBTORS - MERU":             "custom_staff_debtors_meru",
    "STAFF DEBTORS - NAIROBI":          "custom_staff_debtors_nairobi",
    "ABSA":                             "custom_absa",
    "POWER FINANCIALS":                 "custom_power_financials",
    "STAFF WELFARE ASSISTANCE FUND":    "custom_staff_welfare_assistance_fund",
}

# Calculated by the salary structure: never imported, never reported.
CALCULATED = {
    "Gross Salary", "NSSF Employee", "NHIF", "NHDF Levy Employee", "Tax Amount",
    "Total Deductions", "Net Pay",
}

# Row-number columns: ignored silently.
ROW_NUMBER = {"#", "No", "No.", "S/N", "S/No", "S/No.", "Serial No"}

# Known columns with no Employee field. Not imported; amounts in them are reported.
NO_FIELD = {
    "LEAVE ENCASHMENT", "OT1-AMOUNT", "OT2-AMOUNT", "SERVICE CHARGE - MERU",
    "JULY LEVY ARREAS", "MALDIVES FINAL DUES", "OTHER DEDUCTIONS",
    "APRIL SALARY ARREAS", "VACCINATION BILL",
}

# Pay fields the report has no column for. Set to 0 on every import so an
# amount entered for one month is not paid again the next.
RESET_IF_MISSING = ("custom_salary_arrears", "custom_performance_bonus")

# Mapping-sheet fieldnames that mean "do not import this column"
SKIP_FIELDNAMES = {"No matching field", "Payroll / Leave Encashment", "employee_name", "employee"}

BLANK_TEXT = {"", "-", "–", "—"}

# Column kinds
IMPORT, CALC, NOFIELD = "import", "calculated", "no_field"


# ── Small helpers ─────────────────────────────────────────────────────────────

def _key(value):
    """Match key for headings and IDs: case and repeated spaces ignored."""
    return " ".join(str(value).split()).upper() if value is not None else ""


def _get_file_path(file_url):
    """Return the absolute filesystem path for a Frappe file_url."""
    file_name = frappe.db.get_value("File", {"file_url": file_url})
    if not file_name:
        frappe.throw(_("File not found: {0}").format(file_url))
    file_doc = frappe.get_doc("File", file_name)
    file_doc.check_permission("read")
    return file_doc.get_full_path()


def _check_import_permissions():
    frappe.has_permission("Data Import", "create", throw=True)
    frappe.has_permission("Employee", "import", throw=True)
    frappe.has_permission("Employee", "write", throw=True)


def _employee_id(value):
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split()) if value is not None else ""


def _is_employee_id(emp_id):
    """False for total rows ("Grand Total (160)") and section rows ("Department: Kitchen")."""
    return bool(emp_id) and "TOTAL" not in emp_id.upper() and len(emp_id) <= 20 and bool(re.search(r"\d", emp_id))


def _to_number(value):
    """(number, ok). Blank, '-' and spaces are 0."""
    if value is None:
        return 0, True
    if isinstance(value, bool):
        return 0, False
    if isinstance(value, (int, float)):
        return value, True
    text = str(value).strip().replace(",", "")
    if text in BLANK_TEXT:
        return 0, True
    try:
        return float(text), True
    except ValueError:
        return 0, False


def _is_blank(value):
    return value is None or (isinstance(value, str) and value.strip() in BLANK_TEXT)


# ── Reading the workbook ──────────────────────────────────────────────────────

def _open_workbook(file_path, data_only=True):
    if os.path.splitext(file_path)[1].lower() not in EXCEL_EXTENSIONS:
        frappe.throw(
            _("Upload an Excel workbook (.xlsx). In Excel use File → Save As → Excel Workbook (.xlsx)."),
            title=_("Not an Excel file"),
        )
    try:
        return openpyxl.load_workbook(file_path, data_only=data_only)
    except (zipfile.BadZipFile, KeyError, OSError, ValueError):
        frappe.throw(
            _("This file cannot be opened. It may be password-protected or damaged: "
              "open it in Excel, remove any password and save it again as .xlsx."),
            title=_("Cannot open file"),
        )


def _is_mapping_sheet(ws):
    first = next(ws.iter_rows(max_row=1, values_only=True), ())
    return _key(MAPPING_SHEET_HEADER) in {_key(c) for c in first}


def _find_headers(wb):
    """[(sheet, 1-based header row)] for every sheet with a Payroll No. heading."""
    found = []
    for ws in wb.worksheets:
        if _is_mapping_sheet(ws):
            continue
        for row_no, row in enumerate(ws.iter_rows(max_row=HEADER_SCAN_ROWS, values_only=True), 1):
            if _key(ID_COLUMN) in {_key(c) for c in row}:
                found.append((ws, row_no))
                break
    return found


def _column_map(wb, meta):
    """{heading key: (kind, fieldname)} from the built-in map, Employee labels and
    an optional mapping sheet. Returns (map, mapping sheet name or None)."""
    mapping = {}
    for fieldname in set(COLUMN_MAP.values()) | set(RESET_IF_MISSING):
        if meta.has_field(fieldname):
            mapping[_key(meta.get_label(fieldname))] = (IMPORT, fieldname)
    mapping.update({_key(col): (IMPORT, fn) for col, fn in COLUMN_MAP.items()})
    mapping.update({_key(col): (CALC, None) for col in CALCULATED | ROW_NUMBER})
    mapping.update({_key(col): (NOFIELD, None) for col in NO_FIELD})

    sheet = next((ws for ws in wb.worksheets if _is_mapping_sheet(ws)), None)
    if sheet:
        for row in sheet.iter_rows(min_row=2, values_only=True):
            col, fieldname = (tuple(row) + (None, None))[:2]
            if not col or not fieldname:
                continue
            fieldname = str(fieldname).strip()
            mapping[_key(col)] = (NOFIELD, None) if fieldname in SKIP_FIELDNAMES else (IMPORT, fieldname)
    return mapping, sheet.title if sheet else None


def _read_file(file_path):
    """Parse the payroll file. Reads the workbook and Employee meta only."""
    wb = _open_workbook(file_path)
    headers = _find_headers(wb)
    if not headers:
        frappe.throw(
            _("No '{0}' heading found in the first {1} rows of any sheet. "
              "Is this the payroll report?").format(ID_COLUMN, HEADER_SCAN_ROWS),
            title=_("Not a payroll report"),
        )
    ws, header_row = headers[0]
    other_sheets = [s.title for s, _r in headers[1:]]

    meta = frappe.get_meta("Employee")
    mapping, mapping_sheet = _column_map(wb, meta)

    rows = list(ws.iter_rows(min_row=header_row, values_only=True))
    headings = [" ".join(str(c).split()) if c is not None else "" for c in rows[0]]
    keys = [_key(h) for h in headings]
    id_idx = keys.index(_key(ID_COLUMN))
    name_idx = keys.index(_key(NAME_COLUMN)) if _key(NAME_COLUMN) in keys else None

    columns, unknown_cols, no_field_cols, errors = [], [], [], []
    field_source = {}
    for idx, (heading, key) in enumerate(zip(headings, keys)):
        if not key or idx in (id_idx, name_idx):
            continue
        kind, fieldname = mapping.get(key, (None, None))
        if kind is None:
            unknown_cols.append((idx, heading))
        elif kind == NOFIELD:
            no_field_cols.append((idx, heading))
        elif kind == IMPORT:
            df = meta.get_field(fieldname)
            if not df or df.fieldtype not in NUMBER_FIELDTYPES:
                errors.append(_("Column '{0}' is mapped to '{1}', which is not a number field on Employee.").format(heading, fieldname))
            elif fieldname in field_source:
                errors.append(_("Columns '{0}' and '{1}' both fill '{2}'. Keep only one.").format(
                    field_source[fieldname], heading, df.label))
            else:
                field_source[fieldname] = heading
                columns.append((idx, heading, fieldname))

    reset_fields = [fn for fn in RESET_IF_MISSING if fn not in field_source and meta.has_field(fn)]
    expected_missing = sorted(
        {fn for fn in COLUMN_MAP.values() if fn not in field_source and fn not in reset_fields and meta.has_field(fn)},
        key=lambda fn: meta.get_label(fn),
    )

    # Formula cells without a saved value read as empty: catch them instead of importing 0
    formula_rows = list(_open_workbook(file_path, data_only=False)[ws.title].iter_rows(min_row=header_row, values_only=True))

    employees, order, ignored_rows, invalid = {}, [], [], []
    seen, duplicates = {}, set()
    not_imported_totals = {}
    blanks_as_zero = 0
    for offset, row in enumerate(rows[1:], 1):
        excel_row = header_row + offset
        emp_id = _employee_id(row[id_idx] if id_idx < len(row) else None)
        if not emp_id:
            continue
        if not _is_employee_id(emp_id):
            ignored_rows.append(emp_id)
            continue
        if _key(emp_id) in seen:
            duplicates.add(seen[_key(emp_id)])
            continue
        seen[_key(emp_id)] = emp_id

        values = {}
        for idx, heading, fieldname in columns:
            raw = row[idx] if idx < len(row) else None
            if raw is None:
                f_row = formula_rows[offset] if offset < len(formula_rows) else ()
                f_raw = f_row[idx] if idx < len(f_row) else None
                if isinstance(f_raw, str) and f_raw.startswith("="):
                    invalid.append(_("Row {0} ({1}), {2}: formula with no saved value").format(excel_row, emp_id, heading))
                    continue
            number, ok = _to_number(raw)
            if not ok:
                invalid.append(_("Row {0} ({1}), {2}: '{3}' is not a number").format(excel_row, emp_id, heading, raw))
                continue
            blanks_as_zero += _is_blank(raw)
            values[fieldname] = number
        for fieldname in reset_fields:
            values[fieldname] = 0

        for idx, heading in no_field_cols + unknown_cols:
            number, ok = _to_number(row[idx] if idx < len(row) else None)
            if ok and number:
                not_imported_totals[heading] = not_imported_totals.get(heading, 0) + number

        name = row[name_idx] if name_idx is not None and name_idx < len(row) else None
        employees[emp_id] = {"name": " ".join(str(name).split()) if name else "", "values": values, "row": excel_row}
        order.append(emp_id)

    if not order:
        errors.append(_("No employee rows found under the headings on sheet '{0}'.").format(ws.title))
    if duplicates:
        errors.append(_("Payroll No. appears more than once: {0}").format(", ".join(sorted(duplicates))))
    if invalid:
        errors.append(_("{0} cell(s) are not numbers. Fix them in the file and upload it again.").format(len(invalid)))

    return {
        "sheet": ws.title,
        "other_sheets": other_sheets,
        "header_row": header_row,
        "mapping_sheet": mapping_sheet,
        "columns": columns,
        "fields": [fn for _i, _h, fn in columns] + reset_fields,
        "reset_fields": reset_fields,
        "expected_missing": expected_missing,
        "unknown_cols": [h for _i, h in unknown_cols],
        "no_field_cols": [h for _i, h in no_field_cols],
        "not_imported_totals": not_imported_totals,
        "employees": employees,
        "order": order,
        "ignored_rows": ignored_rows,
        "invalid": invalid,
        "blanks_as_zero": blanks_as_zero,
        "errors": errors,
    }


# ── Checks against ERPNext ────────────────────────────────────────────────────

def _resolve_ids(file_ids):
    """{file id: Employee ID}, matching case- and space-insensitively."""
    lookup = {_key(name): name for name in frappe.get_all("Employee", pluck="name")}
    return {i: lookup[_key(i)] for i in file_ids if _key(i) in lookup}


def _name_check(file_name, erp_name):
    """'' when the names agree (any order or case), 'partly' when they share a
    word, 'different' when they share none (a likely wrong Payroll No.)."""
    a, b = set(_key(file_name).split()), set(_key(erp_name).split())
    if not a or not b or a == b:
        return ""
    return "partly" if a & b else "different"


def _current_structures(employee_ids):
    """{employee: salary structure of the latest submitted assignment up to today}."""
    out = {}
    if not employee_ids:
        return out
    for row in frappe.get_all(
        "Salary Structure Assignment",
        filters={"docstatus": 1, "employee": ["in", list(employee_ids)], "from_date": ["<=", today()]},
        fields=["employee", "salary_structure"],
        order_by="from_date desc, creation desc",
    ):
        out.setdefault(row.employee, row.salary_structure)
    return out


def _draft_slips(companies):
    if not companies:
        return []
    from frappe.query_builder.functions import Count

    slip = frappe.qb.DocType("Salary Slip")
    rows = (
        frappe.qb.from_(slip)
        .select(slip.payroll_entry, slip.start_date, slip.end_date, Count("*").as_("count"))
        .where((slip.docstatus == 0) & (slip.company.isin(list(companies))))
        .groupby(slip.payroll_entry, slip.start_date, slip.end_date)
        .orderby(slip.start_date)
        .run(as_dict=True)
    )
    return [
        {
            "payroll_entry": r.payroll_entry or _("(no Payroll Entry)"),
            "start_date": str(r.start_date),
            "end_date": str(r.end_date),
            "count": cint(r["count"]),
        }
        for r in rows
    ]


def _changed(current, new_values):
    return any(abs(flt(current.get(fn)) - flt(v)) > 0.005 for fn, v in new_values.items())


def _analyse(file_path):
    parsed = _read_file(file_path)
    meta = frappe.get_meta("Employee")
    fields = parsed["fields"]
    file_ids = parsed["order"]
    resolved = _resolve_ids(file_ids)
    found = [resolved[i] for i in file_ids if i in resolved]
    values_by_emp = {resolved[i]: parsed["employees"][i]["values"] for i in file_ids if i in resolved}
    read_fields = list(dict.fromkeys(fields + parsed["expected_missing"]))

    current = {
        e.name: e
        for e in frappe.get_all(
            "Employee",
            filters={"name": ["in", found or [""]]},
            fields=["name", "employee_name", "status", "company"] + read_fields,
        )
    }
    not_found = [[i, parsed["employees"][i]["name"]] for i in file_ids if i not in resolved]
    inactive = [[e, current[e].employee_name, current[e].status] for e in found if current[e].status != "Active"]
    to_update = [e for e in found if _changed(current[e], values_by_emp[e])]

    name_mismatches = []
    for i in file_ids:
        if i in resolved and parsed["employees"][i]["name"]:
            level = _name_check(parsed["employees"][i]["name"], current[resolved[i]].employee_name)
            if level:
                name_mismatches.append([resolved[i], parsed["employees"][i]["name"], current[resolved[i]].employee_name, level])

    expected_missing = [
        [meta.get_label(fn), sum(1 for e in found if flt(current[e].get(fn)))]
        for fn in parsed["expected_missing"]
    ]

    # Staff on the same salary structure(s) as the file's staff but missing from it
    companies = {current[e].company for e in found}
    structures = set(_current_structures(found).values())
    missing_staff = []
    if structures:
        others = frappe.get_all(
            "Employee",
            filters={"status": "Active", "company": ["in", list(companies)], "name": ["not in", found]},
            fields=["name", "employee_name"] + fields,
            order_by="name",
        )
        others_structure = _current_structures([e.name for e in others])
        for e in others:
            if others_structure.get(e.name) in structures:
                nonzero = sum(1 for fn in fields if flt(e.get(fn)))
                missing_staff.append([e.name, e.employee_name, others_structure[e.name], nonzero])

    return parsed, {
        "to_update": [(e, values_by_emp[e]) for e in to_update],
        "missing_zero_values": [(m[0], {fn: 0 for fn in fields}) for m in missing_staff if m[3]],
        "summary": {
            "data_sheet": parsed["sheet"],
            "other_sheets": parsed["other_sheets"],
            "header_row": parsed["header_row"],
            "mapping": (
                _("Built-in TSH Paymaster mapping + sheet '{0}'").format(parsed["mapping_sheet"])
                if parsed["mapping_sheet"]
                else _("Built-in TSH Paymaster mapping")
            ),
            "total_rows": len(file_ids),
            "field_count": len(fields),
            "imported_cols": [[h, meta.get_label(fn)] for _i, h, fn in parsed["columns"]],
            "reset_fields": [meta.get_label(fn) for fn in parsed["reset_fields"]],
            "expected_missing": expected_missing,
            "unknown_cols": parsed["unknown_cols"],
            "no_field_cols": parsed["no_field_cols"],
            "not_imported_amounts": [[h, round(t, 2)] for h, t in parsed["not_imported_totals"].items()],
            "ignored_rows": parsed["ignored_rows"],
            "blanks_as_zero": parsed["blanks_as_zero"],
            "update_count": len(to_update),
            "unchanged_count": len(found) - len(to_update),
            "new_employees": not_found,
            "inactive": inactive,
            "name_mismatches": name_mismatches,
            "missing_staff": missing_staff,
            "structures": sorted(structures),
            "draft_slips": _draft_slips(companies),
            "invalid_values": parsed["invalid"][:50],
            "invalid_count": len(parsed["invalid"]),
            "errors": parsed["errors"],
        },
    }


def _build_excel_bytes(headers, rows):
    """Serialise headers + rows into an in-memory .xlsx and return bytes."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Employee"
    ws.append(headers)
    for row in rows:
        ws.append(row)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── Public API ────────────────────────────────────────────────────────────────

@frappe.whitelist()
def analyze_payroll_file(file_url):
    """Read and analyse the uploaded Excel file. No data is written to ERPNext."""
    _check_import_permissions()
    _parsed, result = _analyse(_get_file_path(file_url))
    return result["summary"]


@frappe.whitelist(methods=["POST"])
def run_payroll_import(file_url, zero_missing_staff=0):
    """Start a background Data Import that updates the Employees whose values change.
    Returns {import_name, rows}."""
    _check_import_permissions()
    parsed, result = _analyse(_get_file_path(file_url))
    if result["summary"]["errors"]:
        frappe.throw("<br>".join(result["summary"]["errors"]), title=_("Fix the file first"))

    fields = parsed["fields"]
    updates = list(result["to_update"])
    if cint(zero_missing_staff):
        updates += result["missing_zero_values"]
    if not updates:
        frappe.throw(_("Nothing to update: every employee already has these values."))

    meta = frappe.get_meta("Employee")
    # "Label (fieldname)" is matched to exactly one field, even if two fields share a label
    headers = ["ID"] + [f"{meta.get_label(fn)} ({fn})" for fn in fields]
    rows = [[emp] + [values.get(fn, 0) for fn in fields] for emp, values in updates]

    timestamp = frappe.utils.now_datetime().strftime("%Y%m%d_%H%M%S")
    _file = frappe.get_doc({
        "doctype": "File",
        "file_name": f"TSH_Payroll_Import_{timestamp}.xlsx",
        "is_private": 1,
        "content": _build_excel_bytes(headers, rows),
        "decode": False,
    })
    _file.save(ignore_permissions=True)

    data_import = frappe.get_doc({
        "doctype": "Data Import",
        "reference_doctype": "Employee",
        "import_type": "Update Existing Records",
        "import_file": _file.file_url,
        "mute_emails": 1,
        "submit_after_import": 0,
    })
    data_import.insert()
    frappe.db.commit()
    data_import.start_import()

    return {"import_name": data_import.name, "rows": len(rows)}
