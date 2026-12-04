/**
 * TSH Workbook Method — Salary Structure list button.
 *
 * Creates the "TSH Full Time - Workbook Method" structure and assigns it to
 * the company's active employees. See workbook_method.py for the rules.
 */

const salaryStructureListSettings = frappe.listview_settings["Salary Structure"] || {};
frappe.listview_settings["Salary Structure"] = {
	...salaryStructureListSettings,
	onload(listview) {
		salaryStructureListSettings.onload?.call(this, listview);
		if (!frappe.user.has_role(["System Manager", "HR Manager"])) return;
		listview.page.add_inner_button(__("TSH Workbook Method"), () => _open_workbook_dialog(listview));
	},
};

const WM = "tsh_payroll_tools.workbook_method";

function _open_workbook_dialog(listview) {
	frappe.call(`${WM}.get_status`).then(({ message: s }) => {
		const missing = s.fields_expected.filter((f) => !s.fields_present.includes(f));
		const lines = [
			`${__("Employee fields")}: ${missing.length ? __("missing") + " " + missing.join(", ") : __("in place")}`,
			`${__("Components")}: ${s.components_present.join(", ") || __("missing")}`,
			`${__("Structure")}: ${s.structure ? (s.structure.docstatus === 1 ? __("submitted") : __("draft")) : __("not created")}`,
			`${__("Submitted assignments")}: ${s.assignments}`,
		];

		const d = new frappe.ui.Dialog({
			title: __("TSH Workbook Method"),
			fields: [
				{ fieldtype: "HTML", options: `<p><b>${frappe.utils.escape_html(s.structure_name)}</b></p><p>${lines.map(frappe.utils.escape_html).join("<br>")}</p>` },
				{ fieldname: "company", label: __("Company"), fieldtype: "Link", options: "Company", reqd: 1,
				  default: s.structure?.company || frappe.defaults.get_user_default("Company") },
				{ fieldname: "from_date", label: __("Assign From"), fieldtype: "Date",
				  description: __("Active employees get the structure from this date, or their joining date if later.") },
			],
			primary_action_label: s.structure ? __("Assign to Active Employees") : __("Create Structure"),
			primary_action(values) {
				if (!s.structure) {
					frappe.call({ method: `${WM}.create_structure`, args: { company: values.company }, freeze: true })
						.then(() => { d.hide(); listview.refresh(); _open_workbook_dialog(listview); });
					return;
				}
				if (!values.from_date) {
					frappe.msgprint(__("Set Assign From first."));
					return;
				}
				frappe.call({
					method: `${WM}.assign_structure`,
					args: { company: values.company, from_date: values.from_date },
					freeze: true,
					freeze_message: __("Assigning..."),
				}).then(({ message: r }) => {
					d.hide();
					const list = (items) => items.length ? `<br>${items.map(frappe.utils.escape_html).join("<br>")}` : "";
					frappe.msgprint({
						title: __("Assignments"),
						message: `${__("Created")}: ${r.summary.created}<br>`
							+ `${__("Already on this structure")}: ${r.summary.already_assigned}<br>`
							+ `${__("Not changed, another assignment on the same date")}: ${r.summary.conflicts}${list(r.conflicts)}<br>`
							+ `${__("Errors")}: ${r.summary.errors}${list(r.errors)}`,
					});
				});
			},
		});
		d.show();
	});
}
