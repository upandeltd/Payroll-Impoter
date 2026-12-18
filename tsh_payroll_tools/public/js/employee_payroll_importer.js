/**
 * TSH Payroll Details Importer
 * Adds a "Payroll Details Importer" button to the Employee list view.
 * The button opens a two-step dialog: analyse the uploaded file,
 * show a summary + warnings, then confirm to start the Data Import.
 */

const employeeListSettings = frappe.listview_settings["Employee"] || {};
frappe.listview_settings["Employee"] = {
	...employeeListSettings,
	onload(listview) {
		employeeListSettings.onload?.call(this, listview);
		listview.page.add_inner_button(__("Payroll Details Importer"), () => {
			_open_importer_dialog();
		});
	},
};

const PI = "tsh_payroll_tools.payroll_importer";
const esc = (v) => frappe.utils.escape_html(v == null ? "" : String(v));

// ── Dialog ────────────────────────────────────────────────────────────────────

function _open_importer_dialog() {
	const d = new frappe.ui.Dialog({
		title: __("Payroll Details Importer"),
		size: "large",
		fields: [
			{
				label: __("Payroll Excel File"),
				fieldname: "payroll_file",
				fieldtype: "Attach",
				reqd: 1,
				description: __(
					"The payroll report as exported (.xlsx). Staff are matched by <b>Payroll No.</b>; " +
					"blank cells set the field to 0."
				),
				onchange() {
					// A new file needs a new analysis
					if (d._file_url && d.get_value("payroll_file") !== d._file_url) _reset(d);
				},
			},
			{ fieldtype: "Section Break", fieldname: "result_section", hidden: 1 },
			{ fieldname: "result_html", fieldtype: "HTML" },
			{
				fieldname: "zero_missing_staff",
				fieldtype: "Check",
				hidden: 1,
				label: __("Set imported pay fields to 0 for the staff missing from this file"),
			},
		],
		primary_action_label: __("Analyze File"),
		primary_action(values) {
			_do_analyze(d, values.payroll_file);
		},
	});
	d._file_url = null;
	d.show();
}

function _reset(d) {
	d._file_url = null;
	d._summary = null;
	d.fields_dict.result_html.$wrapper.empty();
	d.set_df_property("result_section", "hidden", 1);
	d.set_df_property("zero_missing_staff", "hidden", 1);
	d.set_value("zero_missing_staff", 0);
	d.set_primary_action(__("Analyze File"), (v) => _do_analyze(d, v.payroll_file));
}

// ── Step 1: Analyze ───────────────────────────────────────────────────────────

function _do_analyze(d, file_url) {
	if (!file_url) {
		frappe.msgprint(__("Please attach a payroll Excel file first."));
		return;
	}
	d.disable_primary_action();
	d.get_primary_btn().text(__("Analyzing…"));

	frappe.call({
		method: `${PI}.analyze_payroll_file`,
		args: { file_url },
		callback(r) {
			if (!r.message) return;
			const s = r.message;
			d._file_url = file_url;
			d._summary = s;

			d.fields_dict.result_html.$wrapper.html(_build_summary_html(s));
			d.set_df_property("result_section", "hidden", 0);
			const can_zero = s.missing_staff.some((m) => m[3] > 0);
			d.set_df_property("zero_missing_staff", "hidden", can_zero ? 0 : 1);

			if (s.errors.length || (!s.update_count && !can_zero)) {
				d.set_primary_action(__("Analyze Again"), (v) => _do_analyze(d, v.payroll_file));
			} else {
				d.set_primary_action(__("Start Import"), () => _confirm_import(d));
			}
			d.enable_primary_action();
		},
		error() {
			d.set_primary_action(__("Analyze File"), (v) => _do_analyze(d, v.payroll_file));
			d.enable_primary_action();
		},
	});
}

// ── Step 2: Import ────────────────────────────────────────────────────────────

function _confirm_import(d) {
	const s = d._summary;
	const zero = d.get_value("zero_missing_staff") ? 1 : 0;
	const zeroed = zero ? s.missing_staff.filter((m) => m[3] > 0).length : 0;
	let msg = __("Update {0} employee(s)", [s.update_count]);
	if (zeroed) msg += __(" and set pay fields to 0 for {0} missing staff", [zeroed]);
	msg += "?";
	if (s.draft_slips.length) {
		const n = s.draft_slips.reduce((a, b) => a + b.count, 0);
		msg += `<br><br><b style="color:var(--red-600)">${__(
			"{0} draft salary slip(s) will recalculate with these new values if they are saved or submitted afterwards.",
			[n]
		)}</b>`;
	}
	frappe.confirm(msg, () => _do_import(d, zero));
}

function _do_import(d, zero_missing_staff) {
	d.disable_primary_action();
	d.get_primary_btn().text(__("Starting…"));

	frappe.call({
		method: `${PI}.run_payroll_import`,
		args: { file_url: d._file_url, zero_missing_staff },
		callback(r) {
			d.hide();
			if (!r.message) return;
			const { import_name, rows } = r.message;
			frappe.show_alert({ message: __("{0} employees queued for update.", [rows]), indicator: "green" }, 8);
			setTimeout(() => frappe.set_route("Form", "Data Import", import_name), 800);
		},
		error() {
			d.set_primary_action(__("Start Import"), () => _confirm_import(d));
			d.enable_primary_action();
		},
	});
}

// ── Summary HTML ──────────────────────────────────────────────────────────────
// One status line and one line of figures stay visible; every concern is a
// collapsed row (colour = severity) that opens to show the detail.

const TONE = { red: "red", orange: "orange", yellow: "yellow", blue: "blue", gray: "gray" };

function _list(items, fmt, max = 25) {
	if (!items.length) return "";
	const shown = items.slice(0, max).map((x) => `<li>${fmt(x)}</li>`).join("");
	const more = items.length > max ? `<li>${__("…and {0} more", [items.length - max])}</li>` : "";
	return `<ul style="margin:4px 0;padding-left:18px;">${shown}${more}</ul>`;
}

function _row(tone, title, count, body, note) {
	const c = TONE[tone];
	return `
	<details style="margin:0 0 6px;border-left:3px solid var(--${c}-500);background:var(--${c}-50);border-radius:4px;">
		<summary style="cursor:pointer;padding:6px 10px;display:flex;justify-content:space-between;gap:8px;">
			<span>${title}</span>
			${count !== null ? `<span style="font-weight:600;color:var(--${c}-700);">${count}</span>` : ""}
		</summary>
		<div style="padding:0 12px 8px;color:var(--gray-700);">
			${body || ""}
			${note ? `<div style="font-size:12px;color:var(--gray-600);">${note}</div>` : ""}
		</div>
	</details>`;
}

function _status(s, concerns) {
	if (s.errors.length)
		return ["red", `&#10007; ${__("Fix {0} problem(s) in the file before importing", [s.errors.length])}`];
	if (!s.update_count)
		return ["gray", `&#10003; ${__("Nothing to update — every employee already has these values")}`];
	if (concerns)
		return ["orange", `&#9888; ${__("{0} employees will be updated — check {1} item(s) below", [s.update_count, concerns])}`];
	return ["green", `&#10003; ${__("Ready — {0} employees will be updated", [s.update_count])}`];
}

function _build_summary_html(s) {
	const rows = [];
	let attention = 0; // red and orange rows only
	const add = (tone, ...args) => {
		if (tone === "red" || tone === "orange") attention++;
		rows.push(_row(tone, ...args));
	};
	const wrong_names = s.name_mismatches.filter((m) => m[3] === "different");
	const same_people = s.name_mismatches.filter((m) => m[3] === "partly");
	const slips = s.draft_slips.reduce((a, b) => a + b.count, 0);
	const with_pay = s.missing_staff.filter((m) => m[3] > 0);
	const held = s.expected_missing.filter((m) => m[1] > 0);

	// Must fix
	if (s.errors.length)
		add("red", __("Problems in the file"), s.errors.length,
			_list(s.errors, esc) + _list(s.invalid_values, esc, 15), __("Fix the file and upload it again."));
	if (s.draft_slips.length)
		add("red", __("Draft salary slips"), slips,
			_list(s.draft_slips, (x) => `${esc(x.payroll_entry)} (${esc(x.start_date)} – ${esc(x.end_date)}): ${x.count}`),
			__("Submit last month's slips first: a draft saved after the import recalculates with the new values."));
	if (s.new_employees.length)
		add("red", __("Payroll No. not in ERPNext — skipped"), s.new_employees.length,
			_list(s.new_employees, ([id, name]) => `${esc(id)}${name ? " — " + esc(name) : ""}`),
			__("Create the employee (ID = Payroll No.), then analyze again."));

	// Check
	if (s.missing_staff.length)
		add(with_pay.length ? "orange" : "gray", __("Active staff not in this file"), s.missing_staff.length,
			_list(s.missing_staff, (m) => `${esc(m[0])} — ${esc(m[1])}${m[3] ? ` <b>(${__("{0} amount(s) still set", [m[3]])})</b>` : ""}`),
			with_pay.length ? __("They keep last month's amounts unless you tick the box below.") : __("No amounts set: nothing carries over."));
	if (s.expected_missing.length)
		add(held.length ? "orange" : "yellow", __("Usual columns missing from the file"), s.expected_missing.length,
			_list(s.expected_missing, ([label, n]) => `${esc(label)}${n ? ` <b>(${__("{0} keep their current amount", [n])})</b>` : ""}`),
			__("These fields are not changed."));
	if (s.not_imported_amounts.length)
		add("orange", __("Amounts in columns that are not imported"), s.not_imported_amounts.length,
			_list(s.not_imported_amounts, ([col, total]) => `${esc(col)}: <b>${format_currency(total)}</b>`),
			__("These amounts will not reach payroll."));
	if (wrong_names.length)
		add("orange", __("Name does not match the Payroll No."), wrong_names.length,
			_list(wrong_names, ([id, f, e]) => `${esc(id)}: “${esc(f)}” — ERPNext “${esc(e)}”`),
			__("The Payroll No. may point to the wrong employee."));

	// For information
	if (s.unknown_cols.length)
		add("yellow", __("Columns not recognised — not imported"), s.unknown_cols.length, _list(s.unknown_cols, esc));
	if (s.inactive.length)
		add("yellow", __("Not Active, still updated"), s.inactive.length,
			_list(s.inactive, ([id, name, status]) => `${esc(id)} — ${esc(name)} (${esc(status)})`));
	if (s.reset_fields.length)
		add("blue", __("Not in the file, set to 0"), s.reset_fields.length, _list(s.reset_fields, esc));

	const [tone, text] = _status(s, s.errors.length ? 0 : attention);
	const n_cols = s.imported_cols.length;

	return `
	<div style="font-size:13px;line-height:1.6;">
		<div style="padding:8px 12px;margin-bottom:6px;border-radius:4px;font-weight:600;
		            background:var(--${tone}-50);color:var(--${tone}-700);">${text}</div>
		<div style="display:grid;grid-template-columns:max-content 1fr max-content 1fr;gap:2px 14px;
		            padding:6px 2px 12px;font-size:13px;">
			${[
				[__("Sheet"), `${esc(s.data_sheet)} <span style="color:var(--gray-600);font-weight:400">(${__("headings on row {0}", [s.header_row])})</span>`],
				[__("Staff in file"), s.total_rows],
				[__("To update"), `<span style="color:var(--${s.update_count ? "green" : "gray"}-700)">${s.update_count}</span>`],
				[__("Already up to date"), s.unchanged_count],
				[__("Columns imported"), `${n_cols}${s.reset_fields.length ? ` <span style="color:var(--gray-600);font-weight:400">+ ${s.reset_fields.length} ${__("reset to 0")}</span>` : ""}`],
				[__("Blank cells → 0"), s.blanks_as_zero.toLocaleString()],
				...(s.other_sheets.length ? [[__("Other sheets (not used)"), s.other_sheets.map(esc).join(", ")]] : []),
			].map(([k, v]) => `<div style="color:var(--gray-600);">${k}</div><div style="font-weight:600;">${v}</div>`).join("")}
		</div>
		${rows.join("")}
		${_row("gray", __("Column details"), null, `
			<b>${__("Imported")}</b>${_list(s.imported_cols, ([col, label]) => `${esc(col)} → ${esc(label)}`, 100)}
			${s.no_field_cols.length ? `<b>${__("Known, no Employee field")}</b>${_list(s.no_field_cols, esc, 100)}` : ""}
			${same_people.length ? `<b>${__("Names spelt differently (same person)")}</b>${_list(same_people, ([id, f, e]) => `${esc(id)}: “${esc(f)}” — “${esc(e)}”`, 100)}` : ""}
			${s.ignored_rows.length ? `<b>${__("Rows ignored")}</b>${_list(s.ignored_rows, esc)}` : ""}`)}
	</div>`;
}
