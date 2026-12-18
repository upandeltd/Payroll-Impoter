# TSH Payroll Tools

Monthly payroll data importer for The Social House ERPNext instance.

## Payroll Details Importer

**Employee list → Payroll Details Importer.** Upload the Paymaster payroll report exactly as exported (.xlsx), click **Analyze File**, then **Start Import**. The import runs as a standard Data Import (Update Existing Records) on Employee.

- **Layout:** the headings row is found anywhere in the first 15 rows (title rows are skipped); cover sheets are skipped; blank, total, subtotal and "Department: …" rows are ignored.
- **Employees:** matched by **Payroll No.** = Employee ID (case and extra spaces ignored). The name is only compared, as a warning.
- **Columns:** mapped by `COLUMN_MAP` in `payroll_importer.py`, or by the Employee field's own label (e.g. *Basic Pay*). *HRA* and *Housing Allowance* both fill House Allowance; *BONUS* fills Employee Bonus.
- **Values:** blank, `-` and spaces set the field to 0, so last month's amount is cleared. *Salary Arrears* and *Performance Bonus* are reset to 0 because the report has no column for them. Text in a number cell stops the import.
- **Checks shown before importing:** draft salary slips, staff on the same salary structure missing from the file (optionally set their pay fields to 0), usual columns missing, amounts in columns that are not imported, Payroll No. not found, name mismatches.
- Only employees whose values change are imported. **Analyze writes nothing.**

## Workbook Method payroll

Reproduces the Paymaster monthly payroll report in HRMS (see `tsh_payroll_tools/workbook_method.py` for the rules).

- **On migrate:** creates the Employee fields *Non-Resident for Tax*, *Housed by Employer*, *House Rental Actual Value* and *Insurance Relief (Monthly)*, and the earnings *Absence Adjustment* and *Gross Rounding*, if they are missing.
- **Salary Structure list → TSH Workbook Method:** creates and submits the structure "TSH Full Time - Workbook Method", then assigns it to the company's active employees from a chosen date.
- Employee values (pay fields, non-resident, housing, insurance relief) stay data: enter them on the Employee or with the importer.
