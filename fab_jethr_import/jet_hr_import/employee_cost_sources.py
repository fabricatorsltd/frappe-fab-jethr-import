from __future__ import annotations

import frappe
from frappe import _


def get_jethr_employee_cost_sources() -> list[dict[str, object]]:
	return [
		{
			"value": "Jet HR",
			"label": _("Jet HR"),
			"entry_mode": "file",
			"upload_label": _("Upload Jet HR Workbook"),
			"upload_method": "fab_jethr_import.jet_hr_import.importer.upload_jet_hr_workbook",
			"allowed_file_types": [".xlsx"],
		}
	]
