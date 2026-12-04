app_name = "tsh_payroll_tools"
app_title = "TSH Payroll Tools"
app_publisher = "Upande"
app_description = "Monthly payroll data importer for The Social House"
app_email = "wycliffe@upande.com"
app_license = "mit"

doctype_list_js = {
    "Employee": "public/js/employee_payroll_importer.js",
    "Salary Structure": "public/js/workbook_method.js",
}

# Workbook Method payroll: Employee fields and salary components, created if missing.
after_migrate = "tsh_payroll_tools.workbook_method.after_migrate"
after_install = "tsh_payroll_tools.workbook_method.after_migrate"
