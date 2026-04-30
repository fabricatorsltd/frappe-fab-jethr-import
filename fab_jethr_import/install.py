from __future__ import annotations

import frappe
from frappe.custom.doctype.property_setter.property_setter import make_property_setter


def after_install():
	sync_after_install()


def after_migrate():
	sync_after_install()


def sync_after_install():
	sync_employee_cost_entry_source_options()
	if "fab" in frappe.get_installed_apps():
		frappe.get_attr("fab.install.sync_fab_desktop_group")()


def sync_employee_cost_entry_source_options():
	make_property_setter(
		"Employee Cost Entry",
		"source_type",
		"options",
		"\nManual\nJet HR",
		"Text",
		validate_fields_for_doctype=False,
	)
