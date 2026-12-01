/**
 * TSH Payroll Details Importer
 * Adds a "Payroll Details Importer" button to the Employee list view.
 * The button opens a two-step dialog: analyse the uploaded file,
 * show a summary + warnings, then confirm to start the Data Import.
 */

frappe.listview_settings["Employee"] = {
	onload(listview) {
		listview.page.add_inner_button(__("Payroll Details Importer"), () => {
			_open_importer_dialog();
		});
	},
};

// ── Dialog ────────────────────────────────────────────────────────────────────

function _open_importer_dialog() {
	const d = new frappe.ui.Dialog({
		title: __("Payroll Details Importer"),
		fields: [
			{
				label: __("Payroll Excel File"),
				fieldname: "payroll_file",
				fieldtype: "Attach",
				reqd: 1,
				description: __(
					"Upload the monthly payroll .xlsx file. " +
					"It must contain a data sheet with a <b>Payroll No.</b> column " +
					"and a mapping sheet with a <b>Payroll column</b> column."
				),
			},
			{
				fieldtype: "Section Break",
				fieldname: "result_section",
				hidden: 1,
			},
			{
				fieldname: "result_html",
				fieldtype: "HTML",
				options: "",
			},
		],
		primary_action_label: __("Analyze File"),
		primary_action(values) {
			_do_analyze(d, values.payroll_file);
		},
	});

	// State flags stored on the dialog object
	d._analyzed = false;
	d._file_url = null;

	d.show();
}

// ── Step 1: Analyze ───────────────────────────────────────────────────────────

function _do_analyze(d, file_url) {
	if (!file_url) {
		frappe.msgprint(__("Please attach a payroll Excel file first."));
		return;
	}

	// Prevent double-clicks
	d.disable_primary_action();
	const btn = d.get_primary_btn();
	btn.text(__("Analyzing…"));

	frappe.call({
		method: "tsh_payroll_tools.payroll_importer.analyze_payroll_file",
		args: { file_url },
		freeze: false,
		callback(r) {
			if (!r.message) return;
			const summary = r.message;

			// Render summary HTML into the result section
			d.fields_dict.result_html.$wrapper.html(_build_summary_html(summary));
			d.set_df_property("result_section", "hidden", 0);
			d.refresh();

			// Switch to confirm state
			d._analyzed = true;
			d._file_url = file_url;
			d._summary = summary;

			d.set_primary_action(__("Start Import"), () => _do_import(d));
			d.enable_primary_action();
		},
		error() {
			// Restore analyze button on error
			d.set_primary_action(__("Analyze File"), () => _do_analyze(d, file_url));
			d.enable_primary_action();
		},
	});
}

// ── Step 2: Import ────────────────────────────────────────────────────────────

function _do_import(d) {
	d.disable_primary_action();
	d.get_primary_btn().text(__("Starting…"));

	frappe.call({
		method: "tsh_payroll_tools.payroll_importer.run_payroll_import",
		args: { file_url: d._file_url },
		freeze: false,
		callback(r) {
			d.hide();
			if (!r.message) return;

			const { import_name, rows } = r.message;

			frappe.show_alert(
				{
					message: __("{0} employees queued for update.", [rows]),
					indicator: "green",
				},
				8
			);

			// Navigate to the Data Import record so the user can track progress
			setTimeout(() => {
				frappe.set_route("Form", "Data Import", import_name);
			}, 800);
		},
		error() {
			d.set_primary_action(__("Start Import"), () => _do_import(d));
			d.enable_primary_action();
		},
	});
}

// ── Summary HTML ──────────────────────────────────────────────────────────────

function _build_summary_html(s) {
	let html = `<div style="font-size:13px;line-height:1.9;padding:4px 0;">`;

	// File / counts
	html += `
		<div style="margin-bottom:14px;">
			<div style="font-weight:600;margin-bottom:4px;">File analysis</div>
			<table style="width:100%;border-collapse:collapse;">
				<tr>
					<td style="color:var(--gray-600);width:140px;">Data sheet</td>
					<td><code>${frappe.utils.escape_html(s.data_sheet)}</code></td>
				</tr>
				<tr>
					<td style="color:var(--gray-600);">Mapping sheet</td>
					<td><code>${frappe.utils.escape_html(s.mapping_sheet)}</code></td>
				</tr>
				<tr>
					<td style="color:var(--gray-600);">Employees ready</td>
					<td style="color:var(--green-600);font-weight:600;">
						${s.update_count} employees &times; ${s.field_count} fields
					</td>
				</tr>
			</table>
		</div>`;

	// Skipped columns warning
	if (s.skipped_cols && s.skipped_cols.length) {
		html += `
		<div style="margin-bottom:12px;padding:8px 12px;
		            background:var(--yellow-50,#fffbeb);
		            border-left:3px solid var(--yellow-400,#f59e0b);border-radius:3px;">
			<div style="font-weight:600;margin-bottom:4px;">
				&#9888; ${s.skipped_cols.length} column(s) skipped
			</div>
			<ul style="margin:0;padding-left:18px;color:var(--gray-700);">`;
		s.skipped_cols.forEach((c) => {
			html += `<li>${frappe.utils.escape_html(c)}</li>`;
		});
		html += `</ul>
			<small style="color:var(--gray-600);">
				Fix the mapping sheet or update FIELDNAME_TO_LABEL in the app.
			</small>
		</div>`;
	}

	// New employees error
	if (s.new_employees && s.new_employees.length) {
		html += `
		<div style="margin-bottom:12px;padding:8px 12px;
		            background:var(--red-50,#fef2f2);
		            border-left:3px solid var(--red-400,#f87171);border-radius:3px;">
			<div style="font-weight:600;margin-bottom:4px;">
				&#10007; ${s.new_employees.length} employee(s) not in ERPNext — will be skipped
			</div>
			<ul style="margin:0;padding-left:18px;color:var(--gray-700);">`;
		s.new_employees.forEach(([id, name]) => {
			const href = `/app/employee/new-employee-1`;
			html += `<li>
				<a href="${href}" target="_blank">${frappe.utils.escape_html(id)}</a>
				${name ? "— " + frappe.utils.escape_html(name) : ""}
			</li>`;
		});
		html += `</ul>
			<small style="color:var(--gray-600);">
				Create these employees in ERPNext first, then run the importer again.
			</small>
		</div>`;
	}

	// All good note
	if (!s.skipped_cols?.length && !s.new_employees?.length) {
		html += `
		<div style="padding:8px 12px;
		            background:var(--green-50,#f0fdf4);
		            border-left:3px solid var(--green-500,#22c55e);border-radius:3px;">
			&#10003; All checks passed. Click <b>Start Import</b> to proceed.
		</div>`;
	}

	html += `</div>`;
	return html;
}
