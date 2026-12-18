"""
TSH Workbook Method payroll.

Reproduces the Paymaster monthly payroll report for The Social House inside
HRMS. Every row of the salary structure is a formula, so upande_payroll's own
Kenya statutory calculator leaves these slips alone (it only fills rows that
have no formula).

Paymaster rules encoded here:
  Gross        earnings less Absent Amount, rounded half-up to the shilling.
  NSSF         6% of gross up to 108,000 (tier 1 to 9,000, tier 2 above).
  SHIF         2.75% of gross rounded up to the shilling, minimum 300.
  Housing Levy 1.5% of Basic + House Allowance only, to the cent.
  Taxable pay  gross + housing benefit - SHIF - Levy - NSSF - pension,
               rounded half-up. Non-residents do not deduct NSSF or pension.
  Housing      for staff housed by the employer, the higher of 15% of gross
  benefit      and the house's actual rental value ("Quarters").
  PAYE         monthly bands less 2,400 personal relief (none for
               non-residents) less the employee's fixed insurance relief,
               rounded half-up. Secondary employment: flat 30%, no relief.
  No pay       a month with zero gross (e.g. absent all month) carries no
               SHIF, Housing Levy or Staff Welfare, so nothing is deducted,
               remitted or carried forward (Paymaster, November 2026).

Setup (Employee fields, salary components) runs on every migrate and only
creates what is missing. The structure and its assignments are created on
request, from the Salary Structure list or with bench execute.
"""

import json

import frappe
from frappe import _
from frappe.custom.doctype.custom_field.custom_field import create_custom_fields
from frappe.utils import cint, getdate


STRUCTURE_NAME = "TSH Full Time - Workbook Method"
MANAGER_ROLES = ("System Manager", "HR Manager")

# Placed in the Salary tab's Appraisal section, in a column of their own.
CUSTOM_FIELDS = {
	"Employee": [
		{
			"fieldname": "custom_column_break_gawhk",
			"fieldtype": "Column Break",
			"insert_after": "custom_appraisal_section",
		},
		{
			"fieldname": "custom_non_resident",
			"label": "Non-Resident for Tax",
			"fieldtype": "Check",
			"insert_after": "custom_column_break_gawhk",
			"description": "No personal relief, and NSSF / pension are not deducted from "
			"taxable pay (Paymaster: expatriate staff).",
		},
		{
			"fieldname": "custom_free_house_by_company",
			"label": "Housed by Employer",
			"fieldtype": "Check",
			"insert_after": "custom_non_resident",
			"description": "Free house provided by the company. Adds a housing benefit "
			"(Quarters) to taxable pay.",
		},
		{
			"fieldname": "custom_house_rental_value",
			"label": "House Rental Actual Value",
			"fieldtype": "Currency",
			"insert_after": "custom_free_house_by_company",
			"description": "Housing benefit is the higher of 15% of gross pay and this rental value.",
		},
		{
			"fieldname": "custom_insurance_relief",
			"label": "Insurance Relief (Monthly)",
			"fieldtype": "Currency",
			"insert_after": "custom_house_rental_value",
			"description": "Insurance relief taken off PAYE each month.",
		},
	]
}

# Components this method adds. Booked to the same accounts as Basic Pay.
NEW_COMPONENTS = (
	("Absence Adjustment", "ABSADJ"),
	("Gross Rounding", "GRND"),
)

# (component, abbreviation, Employee field the amount is read from)
EARNINGS_FROM_EMPLOYEE = (
	("Basic Pay", "b_pay", "basic_pay"),
	("House Allowance", "HseAlw", "custom_house_allowance"),
	("Acting Allowance", "ActAlw", "custom_acting_allowance"),
	("Bonus", "BON", "custom_employee_bonus"),
	("Performance Bonus", "PERB", "custom_performance_bonus"),
	("Commissions", "COM", "custom_commission"),
	("Incentive Amount", "INC", "custom_incentive_amount"),
	("Leave Travel Allowance", "LTA", "custom_leave_travel_allowance"),
	("Night Shift Allowance", "NSA", "custom_night_shift_allowance"),
	("Travel Allowance", "TAlw", "custom_travel_allowance"),
	("Service Charge", "SC", "custom_service_charge"),
	("Salary Arrears", "SAr", "custom_salary_arrears"),
	("Final Dues Leave Pay", "FDLP", "custom_final_dues_leave_pay"),
	("Final Dues Ph", "FDPH", "custom_final_dues_ph"),
	("Days In Lieu Of Notice Pay", "NOTP", "custom_days_in_lieu_of_notice_pay"),
)

OTHER_DEDUCTIONS_FROM_EMPLOYEE = (
	("HELB", "HELB", "custom_helb"),
	("Unpaid Leave", "UL", "custom_unpaid_leave"),
	("Staff Loan", "SL", "custom_staff_loan"),
	("Salary Advance", "SAdv", "custom_salary_advance"),
	("Garnish", "GARN", "custom_garnish"),
	("Staff Welfare Assistance Fund", "SWAF", "custom_staff_welfare_assistance_fund"),
	("Staff Debtors - Nairobi", "SDNrb", "custom_staff_debtors_nairobi"),
	("Staff Debtors - Meru", "SDMeru", "custom_staff_debtors_meru"),
	("Car Deduction", "CD", "custom_car_deductions"),
	("Rent Recovery", "RENT", "custom_rent_recovery"),
	("Madison Insuarance", "INSP", "custom_madison_insuarance"),
	("Loan Check Off", "LCO", "custom_loan_check_off"),
	("Kentours Sacco", "KS", "custom_kentours_sacco"),
	("Duka Purchases", "DukaP", "custom_duka_purchases"),
	("Medical Cover", "MC", "custom_medical_cover"),
	("Caritas Bank Loans", "CBL", "custom_caritas_bank_loans"),
	("ABSA", "ABSA", "custom_absa"),
	("Power Financials", "PwrF", "custom_power_financials"),
	("Staff Bills", "S_bill", "custom_staff_bills"),
)

# Monthly PAYE bands: (upper limit of the band, rate). None = no upper limit.
PAYE_BANDS = (
	(24000, "0.10"),
	(32333, "0.25"),
	(500000, "0.30"),
	(800000, "0.325"),
	(None, "0.35"),
)
PERSONAL_RELIEF = 2400
SECONDARY_RATE = "0.30"
HOUSING_BENEFIT_RATE = "0.15"

# Rows that are skipped in a month with no pay. Gross is rounded first: earnings
# that cancel out (salary less a full month's absence) leave a float residue.
HAS_PAY = "round(gross_pay, 2) > 0"
SKIPPED_WITHOUT_PAY = ("SHIF", "AHLE", "SWAF")


# ── Formulas ──────────────────────────────────────────────────────────────────
# HRMS formulas are single expressions with no local variables, so taxable pay
# is spelled out wherever it is used.

def _gross_rounding_formula():
	abbrs = [abbr for _c, abbr, _f in EARNINGS_FROM_EMPLOYEE] + ["ABSADJ"]
	total = "round((" + " + ".join(abbrs) + "), 2)"
	return f"floor({total} + 0.5) - {total}"


def _taxable_pay():
	housing_benefit = (
		f"(max(gross_pay * {HOUSING_BENEFIT_RATE}, (custom_house_rental_value or 0)) "
		"if custom_free_house_by_company else 0)"
	)
	retirement = "(0 if custom_non_resident else (NSSFTIER1_1 + NSSFTIER2_1 + PEN))"
	return (
		f"max(floor(round(gross_pay + {housing_benefit} - SHIF - AHLE - {retirement}, 4) + 0.5), 0)"
	)


def _paye_formula():
	t = _taxable_pay()
	parts, lower = [], 0
	for upper, rate in PAYE_BANDS:
		if lower == 0:
			parts.append(f"min({t}, {upper}) * {rate}")
		elif upper is None:
			parts.append(f"max({t} - {lower}, 0) * {rate}")
		else:
			parts.append(f"max(min({t}, {upper}) - {lower}, 0) * {rate}")
		lower = upper
	bands = "(" + " + ".join(parts) + ")"
	secondary = f"floor({t} * {SECONDARY_RATE} + 0.5)"
	primary = (
		f"max(floor({bands} - (0 if custom_non_resident else {PERSONAL_RELIEF}) "
		"- (custom_insurance_relief or 0) + 0.5), 0)"
	)
	return f"{secondary} if custom_is_secondary_employment else {primary}"


def structure_rows():
	"""(earnings, deductions) rows for the Workbook Method structure."""
	earnings = [
		{"salary_component": c, "abbr": a, "formula": f"({f} or 0)"}
		for c, a, f in EARNINGS_FROM_EMPLOYEE
	]
	earnings += [
		{"salary_component": "Absence Adjustment", "abbr": "ABSADJ",
		 "formula": "-(custom_absent_amount or 0)"},
		{"salary_component": "Gross Rounding", "abbr": "GRND",
		 "formula": _gross_rounding_formula()},
	]
	for row in earnings:
		row["is_tax_applicable"] = 1

	deductions = [
		{"salary_component": "Employee NSSF Tier 1", "abbr": "NSSFTIER1_1",
		 "formula": "round(min(max(gross_pay, 0), 9000) * 0.06, 2)"},
		{"salary_component": "Employee NSSF Tier 2", "abbr": "NSSFTIER2_1",
		 "formula": "round(max(min(gross_pay, 108000) - 9000, 0) * 0.06, 2)"},
		{"salary_component": "Social Health Insurance Fund", "abbr": "SHIF",
		 "formula": "max(ceil(round(gross_pay * 0.0275, 6)), 300)", "exempted_from_income_tax": 1},
		{"salary_component": "Housing Levy", "abbr": "AHLE",
		 "formula": "0 if custom_opt_out_of_housing_levy else round((b_pay + HseAlw) * 0.015, 2)"},
		{"salary_component": "Pension Deduction", "abbr": "PEN", "formula": "(custom_pension or 0)"},
		{"salary_component": "Pay As You Earn", "abbr": "PAYE_1", "formula": _paye_formula()},
	]
	deductions += [
		{"salary_component": c, "abbr": a, "formula": f"({f} or 0)"}
		for c, a, f in OTHER_DEDUCTIONS_FROM_EMPLOYEE
	]
	# Employer contributions: shown on the slip, never taken from net pay.
	deductions += [
		{"salary_component": c, "abbr": a, "formula": src, "do_not_include_in_total": 1}
		for c, a, src in (
			("Employer NSSF Tier 1", "NSSFTIER1E", "NSSFTIER1_1"),
			("Employer NSSF Tier 2", "ENSSFTIER2", "NSSFTIER2_1"),
			("Employer Housing Levy", "ERHL", "AHLE"),
			("Employer Pension Contribution", "EPC", "PEN"),
		)
	]
	for row in earnings + deductions:
		row["amount_based_on_formula"] = 1
	for row in deductions:
		if row["abbr"] in SKIPPED_WITHOUT_PAY:
			row["condition"] = HAS_PAY
	return earnings, deductions


# ── Setup: fields and components ─────────────────────────────────────────────

def after_migrate():
	ensure_setup()


def ensure_setup():
	"""Create the Employee fields and salary components if they are missing.
	Never changes ones that already exist."""
	missing = [
		f for f in CUSTOM_FIELDS["Employee"]
		if not frappe.db.exists("Custom Field", {"dt": "Employee", "fieldname": f["fieldname"]})
	]
	if missing:
		create_custom_fields({"Employee": missing}, ignore_validate=True)

	for name, abbr in NEW_COMPONENTS:
		_ensure_component(name, abbr)


def _ensure_component(name, abbr):
	if frappe.db.exists("Salary Component", name):
		return
	component = frappe.new_doc("Salary Component")
	component.update({
		"salary_component": name,
		"salary_component_abbr": abbr,
		"type": "Earning",
		"is_tax_applicable": 1,
		"remove_if_zero_valued": 1,
	})
	for row in frappe.get_all(
		"Salary Component Account",
		filters={"parent": "Basic Pay", "parenttype": "Salary Component"},
		fields=["company", "account"],
	):
		component.append("accounts", row)
	component.insert(ignore_permissions=True)


# ── Structure and assignments ────────────────────────────────────────────────

@frappe.whitelist(methods=["POST"])
def create_structure(company, structure_name=STRUCTURE_NAME):
	"""Create and submit the Workbook Method salary structure for a company."""
	frappe.only_for(MANAGER_ROLES)
	if frappe.db.exists("Salary Structure", structure_name):
		frappe.throw(_("Salary Structure {0} already exists.").format(structure_name))

	ensure_setup()
	earnings, deductions = structure_rows()
	needed = {r["salary_component"] for r in earnings + deductions}
	have = set(frappe.get_all("Salary Component", filters={"name": ["in", list(needed)]}, pluck="name"))
	if needed - have:
		frappe.throw(_("Missing salary components: {0}").format(", ".join(sorted(needed - have))))

	structure = frappe.new_doc("Salary Structure")
	structure.update({
		"company": company,
		"payroll_frequency": "Monthly",
		"currency": frappe.get_cached_value("Company", company, "default_currency"),
		"is_active": "Yes",
	})
	for row in earnings:
		structure.append("earnings", row)
	for row in deductions:
		structure.append("deductions", row)
	structure.insert(set_name=structure_name)
	structure.submit()
	return structure.name


@frappe.whitelist(methods=["POST"])
def assign_structure(company, from_date, structure_name=STRUCTURE_NAME, employees=None):
	"""Assign the structure to the company's active employees from from_date
	(or their joining date, if later). Employees already on it are skipped, and
	an employee with a different assignment on the same date is reported, not
	changed."""
	frappe.only_for(MANAGER_ROLES)
	if not frappe.db.get_value("Salary Structure", structure_name, "docstatus") == 1:
		frappe.throw(_("Salary Structure {0} is not submitted.").format(structure_name))

	if isinstance(employees, str):
		employees = json.loads(employees) if employees.strip().startswith("[") else [employees]
	filters = {"company": company, "status": "Active"}
	if employees:
		filters["name"] = ["in", employees]

	start = getdate(from_date)
	result = {"created": [], "already_assigned": [], "conflicts": [], "errors": []}
	for emp in frappe.get_all("Employee", filters=filters, fields=["name", "date_of_joining"], order_by="name"):
		emp_from = max(start, getdate(emp.date_of_joining)) if emp.date_of_joining else start
		current = frappe.get_all(
			"Salary Structure Assignment",
			filters={"employee": emp.name, "docstatus": 1, "from_date": ["<=", emp_from]},
			fields=["name", "salary_structure", "from_date"],
			order_by="from_date desc",
			limit=1,
		)
		if current and current[0].salary_structure == structure_name:
			result["already_assigned"].append(emp.name)
			continue
		if current and getdate(current[0].from_date) == emp_from:
			result["conflicts"].append(f"{emp.name}: {current[0].name} ({current[0].salary_structure})")
			continue
		try:
			frappe.db.savepoint("tsh_ssa")
			ssa = frappe.new_doc("Salary Structure Assignment")
			ssa.update({
				"employee": emp.name,
				"salary_structure": structure_name,
				"company": company,
				"from_date": emp_from,
				"base": 0,
			})
			ssa.insert()
			ssa.submit()
			result["created"].append(emp.name)
		except Exception as e:
			frappe.db.rollback(save_point="tsh_ssa")
			frappe.clear_messages()
			result["errors"].append(f"{emp.name}: {e}")

	result["summary"] = {k: len(v) for k, v in result.items() if isinstance(v, list)}
	return result


@frappe.whitelist()
def get_status(company=None):
	"""What is in place, for the setup dialog."""
	frappe.only_for(MANAGER_ROLES)
	fields = [f["fieldname"] for f in CUSTOM_FIELDS["Employee"] if f["fieldtype"] != "Column Break"]
	structure = frappe.db.get_value(
		"Salary Structure", STRUCTURE_NAME, ["docstatus", "is_active", "company"], as_dict=True
	)
	assigned = 0
	if structure:
		assigned = frappe.db.count(
			"Salary Structure Assignment", {"salary_structure": STRUCTURE_NAME, "docstatus": 1}
		)
	return {
		"structure_name": STRUCTURE_NAME,
		"fields_present": [
			f for f in fields if frappe.db.exists("Custom Field", {"dt": "Employee", "fieldname": f})
		],
		"fields_expected": fields,
		"components_present": [n for n, _a in NEW_COMPONENTS if frappe.db.exists("Salary Component", n)],
		"structure": structure,
		"assignments": cint(assigned),
	}
