"""
TSH Payroll Importer — server-side logic.

Whitelisted API surface:
  analyze_payroll_file(file_url)  → analysis summary (no writes)
  run_payroll_import(file_url)    → creates + starts a Data Import

Adding a new custom field:
  Add its fieldname → ERPNext import-template label to FIELDNAME_TO_LABEL below.
  The label must exactly match what appears in the Data Import template for Employee.
"""

import os
from io import BytesIO

import frappe
from frappe import _
import openpyxl


# ── Fieldname → import-template column header ─────────────────────────────────
# Sourced from the Field Map sheet in TSH_Employee_Pay_Import_October_2026.xlsx.
# The label must EXACTLY match the heading in ERPNext's Employee Data Import template.
FIELDNAME_TO_LABEL = {
    "basic_pay":                            "Basic Pay",
    "custom_acting_allowance":              "Acting Allowance",
    "custom_house_allowance":               "House Allowance",
    "custom_leave_travel_allowance":        "Leave Travel Allowance",
    "custom_travel_allowance":              "Travel Allowance",
    "custom_night_shift_allowance":         "Night Shift Allowance",
    "custom_salary_arrears":                "Salary Arrears",
    "custom_salary_arrears ":               "Salary Arrears",    # trailing-space typo variant
    "custom_commission":                    "Commissions",
    "custom_days_in_lieu_of_notice_pay":    "Days In Lieu Of Notice Pay",
    "custom_final_dues_leave_pay":          "Final Dues Leave Pay",
    "custom_final_dues_ph":                 "Final Dues Ph",
    "custom_service_charge":                "Service Charge",
    "custom_employee_bonus":                "Employee Bonus",
    "custom_employee_bonuS":                "Employee Bonus",    # capitalisation typo variant
    "custom_incentive_amount":              "Incentive Amount",
    "custom_car_deductions":                "Car Deductions",
    "custom_caritas_bank_loans":            "Caritas Bank Loans",
    "custom_garnish":                       "Garnish",
    "custom_kentours_sacco":                "Kentours Sacco",
    "custom_helb":                          "HELB",
    "custom_madison_insuarance":            "Madison Insurance",
    "custom_pension":                       "Pension",
    "custom_staff_welfare_assistance_fund": "Staff Welfare Assistance Fund",
    "custom_medical_cover":                 "Medical Cover",
    "custom_duka_purchases":                "Duka Purchases",
    "custom_loan_check_off":                "Loan Check Off",
    "custom_rent_recovery":                 "Rent Recovery",
    "custom_staff_debtors_nairobi":         "Staff Debtors - Nairobi",
    "custom_staff_debtors_meru":            "Staff Debtors - Meru",
    "custom_staff_loan":                    "Staff Loan",
    "custom_power_financials":              "Power Financials",
    "custom_absa":                          "ABSA",
    "custom_staff_bills":                   "Staff Bills",
    "custom_unpaid_leave":                  "Unpaid Leave",
    "custom_absent_amount":                 "Absent Amount",
    "custom_salary_advance":                "Salary Advance",
}

# Mapping-sheet fieldnames that intentionally have no import target
SKIP_FIELDNAMES = {
    "No matching field",
    "Payroll / Leave Encashment",   # processed via payroll runs, not Data Import
    "employee_name",                # read-only, auto-filled from the employee link
    "employee",                     # becomes the ID column, handled separately
}


# ── Internal helpers ──────────────────────────────────────────────────────────

def _get_file_path(file_url):
    """Return the absolute filesystem path for a Frappe file_url."""
    file_name = frappe.db.get_value("File", {"file_url": file_url})
    if not file_name:
        frappe.throw(_("File not found: {0}").format(file_url))
    return frappe.get_doc("File", file_name).get_full_path()


def _detect_sheets(wb):
    """
    Auto-detect the payroll data sheet (has "Payroll No." header)
    and the mapping sheet (has "Payroll column" header).
    Returns (data_sheet_name, mapping_sheet_name) or raises.
    """
    data_sheet = mapping_sheet = None
    for name in wb.sheetnames:
        ws = wb[name]
        first_row = {c.value for c in ws[1] if c.value}
        if "Payroll No." in first_row:
            data_sheet = name
        if "Payroll column" in first_row:
            mapping_sheet = name
    return data_sheet, mapping_sheet


def _read_mapping(ws):
    """
    Read payroll-column-name → ERPNext-fieldname pairs from the mapping sheet.
    Skips the header row and entries with no valid import target.
    Returns {payroll_col: fieldname}.
    """
    mapping = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        payroll_col, fieldname = row[0], row[1]
        if not payroll_col or not fieldname:
            continue
        payroll_col = str(payroll_col).strip()
        fieldname = str(fieldname).strip()
        if fieldname in SKIP_FIELDNAMES:
            continue
        mapping[payroll_col] = fieldname
    return mapping


def _transform(ws_data, col_mapping):
    """
    Convert payroll rows into import-ready (headers, rows, skipped_cols, name_lookup).

    col_mapping  : {payroll_col: fieldname}

    Returns:
        headers      — list[str]  (ID first, then mapped labels)
        rows         — list[list]  (None → 0, summary rows filtered out)
        skipped_cols — list[str]  (human-readable reasons)
        name_lookup  — {employee_id: "Full Name"}
    """
    all_rows = list(ws_data.iter_rows(values_only=True))
    payroll_header = [str(c).strip() if c else "" for c in all_rows[0]]

    output_cols = []    # (source_index, label)
    skipped_cols = []

    if "Payroll No." not in payroll_header:
        frappe.throw(_("'Payroll No.' column not found in the data sheet."))

    output_cols.append((payroll_header.index("Payroll No."), "ID"))

    name_col_idx = (
        payroll_header.index("Employee Name")
        if "Employee Name" in payroll_header
        else None
    )

    for payroll_col, fieldname in col_mapping.items():
        if payroll_col == "Payroll No.":
            continue
        if payroll_col not in payroll_header:
            skipped_cols.append(f"'{payroll_col}' — not found in sheet")
            continue
        label = FIELDNAME_TO_LABEL.get(fieldname) or FIELDNAME_TO_LABEL.get(fieldname.rstrip())
        if not label:
            skipped_cols.append(
                f"'{payroll_col}' → '{fieldname}' — not in FIELDNAME_TO_LABEL; add it to the app"
            )
            continue
        output_cols.append((payroll_header.index(payroll_col), label))

    headers = [lbl for _, lbl in output_cols]
    out_rows = []
    name_lookup = {}

    for row in all_rows[1:]:
        emp_id = row[0]
        if not emp_id:
            continue
        emp_id = str(emp_id).strip()
        # Skip total/summary rows (they contain spaces or are unusually long)
        if " " in emp_id or len(emp_id) > 20:
            continue
        if name_col_idx is not None and name_col_idx < len(row) and row[name_col_idx]:
            name_lookup[emp_id] = str(row[name_col_idx]).strip()
        out_row = [
            (row[idx] if idx < len(row) and row[idx] is not None else 0)
            for idx, _ in output_cols
        ]
        out_rows.append(out_row)

    return headers, out_rows, skipped_cols, name_lookup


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


def _get_existing_employee_ids():
    return set(frappe.get_all("Employee", pluck="name"))


# ── Public API ────────────────────────────────────────────────────────────────

@frappe.whitelist()
def analyze_payroll_file(file_url):
    """
    Read and analyse the uploaded Excel file. Returns a summary dict.
    No data is written to ERPNext.
    """
    file_path = _get_file_path(file_url)
    wb = openpyxl.load_workbook(file_path)

    data_sheet_name, mapping_sheet_name = _detect_sheets(wb)
    if not data_sheet_name:
        frappe.throw(_("No sheet with a 'Payroll No.' column found."))
    if not mapping_sheet_name:
        frappe.throw(_("No mapping sheet with a 'Payroll column' column found."))

    col_mapping = _read_mapping(wb[mapping_sheet_name])
    headers, rows, skipped_cols, name_lookup = _transform(wb[data_sheet_name], col_mapping)

    existing_ids = _get_existing_employee_ids()
    id_idx = headers.index("ID")
    new_employees = [
        [str(row[id_idx]), name_lookup.get(str(row[id_idx]), "")]
        for row in rows
        if str(row[id_idx]) not in existing_ids
    ]
    update_count = len(rows) - len(new_employees)

    return {
        "data_sheet":     data_sheet_name,
        "mapping_sheet":  mapping_sheet_name,
        "total_rows":     len(rows),
        "update_count":   update_count,
        "field_count":    len(headers) - 1,
        "skipped_cols":   skipped_cols,
        "new_employees":  new_employees,   # [[id, name], ...]
    }


@frappe.whitelist()
def run_payroll_import(file_url):
    """
    Transform the payroll file and start a background Data Import for Employee.
    Returns {import_name, rows}.
    """
    file_path = _get_file_path(file_url)
    wb = openpyxl.load_workbook(file_path)

    data_sheet_name, mapping_sheet_name = _detect_sheets(wb)
    if not data_sheet_name or not mapping_sheet_name:
        frappe.throw(_("Could not detect required sheets in the uploaded file."))

    col_mapping = _read_mapping(wb[mapping_sheet_name])
    headers, rows, _skipped, _names = _transform(wb[data_sheet_name], col_mapping)

    # Only update employees that already exist
    existing_ids = _get_existing_employee_ids()
    id_idx = headers.index("ID")
    rows = [r for r in rows if str(r[id_idx]) in existing_ids]

    if not rows:
        frappe.throw(_("No matching employees found. Create them in ERPNext first."))

    # Build import-ready Excel
    file_bytes = _build_excel_bytes(headers, rows)
    timestamp = frappe.utils.now_datetime().strftime("%Y%m%d_%H%M%S")
    filename = f"TSH_Payroll_Import_{timestamp}.xlsx"

    # Save file to Frappe private storage
    _file = frappe.get_doc({
        "doctype": "File",
        "file_name": filename,
        "is_private": 1,
        "content": file_bytes,
        "decode": False,
    })
    _file.save(ignore_permissions=True)

    # Create Data Import record
    data_import = frappe.get_doc({
        "doctype": "Data Import",
        "reference_doctype": "Employee",
        "import_type": "Update Existing Records",
        "import_file": _file.file_url,
        "mute_emails": 1,
        "submit_after_import": 0,
    })
    data_import.insert(ignore_permissions=True)
    frappe.db.commit()

    # Start the background import job
    data_import.start_import()

    return {
        "import_name": data_import.name,
        "rows": len(rows),
    }
