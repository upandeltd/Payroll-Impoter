# TSH Payroll Tools

Monthly payroll data importer for The Social House ERPNext instance.

Adds a **Payroll Details Importer** button to the Employee form that transforms and imports a payroll Excel file into ERPNext via Data Import.

## Workbook Method payroll

Reproduces the Paymaster monthly payroll report in HRMS (see `tsh_payroll_tools/workbook_method.py` for the rules).

- **On migrate:** creates the Employee fields *Non-Resident for Tax*, *Housed by Employer*, *House Rental Actual Value* and *Insurance Relief (Monthly)*, and the earnings *Absence Adjustment* and *Gross Rounding*, if they are missing.
- **Salary Structure list → TSH Workbook Method:** creates and submits the structure "TSH Full Time - Workbook Method", then assigns it to the company's active employees from a chosen date.
- Employee values (pay fields, non-resident, housing, insurance relief) stay data: enter them on the Employee or with the importer.
