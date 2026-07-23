from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Any
from unicodedata import normalize

import frappe
from frappe import _
from frappe.utils import cint, flt, get_first_day, getdate
from frappe.utils.file_manager import get_file_path
from openpyxl import load_workbook

JET_HR_COST_HEADERS = [
	"Periodo",
	"Nome",
	"Cognome",
	"Codice Fiscale",
	"Sede di lavoro",
	"Data assunzione",
	"Data fine rapporto",
	"Tipo contratto",
	"Mansione",
	"Compenso lordo pattuito",
	"Frequenza",
	"Netto mensile",
	"Voci variabili lorde",
	"Totale lordo mensile",
	"Contributi lato azienda",
	"INAIL",
	"Costi diretti",
	"Accantonamento TFR",
	"Ratei 13esima e contributi",
	"Ratei 14esima e contributi",
	"Ratei altre mensilita e contributi",
	"Ratei ferie e permessi e contributi",
	"Costi indiretti maturati nel mese",
	"Costi indiretti erogati nel mese",
	# matched by prefix: Jet HR renames it whenever its own column letters
	# shift, e.g. "Costo azienda totale (col Q + col W - col X)"
	"Costo azienda totale",
]


@frappe.whitelist()
def upload_jet_hr_workbook() -> dict[str, Any]:
	file_name, workbook_path = get_uploaded_workbook_path()
	result = import_jet_hr_workbook(workbook_path)
	result["file_name"] = file_name
	result["message"] = _(
		"Jet HR import completed for {0}. Imported: {1}, created: {2}, updated: {3}."
	).format(file_name, result["imported"], result["created"], result["updated"])
	result["route"] = "/app/employee-cost-entry"
	return result


def get_uploaded_workbook_path() -> tuple[str, str]:
	file_name = frappe.local.uploaded_filename or frappe.local.uploaded_file_url
	if frappe.local.uploaded_file_url:
		return file_name, get_file_path(frappe.local.uploaded_file_url)

	if frappe.local.uploaded_file:
		temp_path = Path(frappe.get_site_path("private", "files", file_name or "jet_hr_upload.xlsx"))
		temp_path.write_bytes(frappe.local.uploaded_file)
		return file_name or temp_path.name, str(temp_path)

	frappe.throw(_("Upload a Jet HR workbook first."))


def import_jet_hr_workbook(workbook_path: str) -> dict[str, int]:
	rows = parse_jet_hr_company_cost_workbook(workbook_path, get_default_import_company())
	if not rows:
		frappe.throw(_("The uploaded Jet HR workbook does not contain importable rows."))

	created = 0
	updated = 0

	for row in rows:
		result = upsert_employee_cost_entry(row)
		if result == "created":
			created += 1
		elif result == "updated":
			updated += 1

	frappe.db.commit()
	return {"imported": len(rows), "created": created, "updated": updated}


def parse_jet_hr_company_cost_workbook(workbook_path: str, default_company: str) -> list[dict[str, Any]]:
	workbook = load_workbook(workbook_path, data_only=True, read_only=True)
	worksheet = workbook.active
	rows = list(worksheet.iter_rows(values_only=True))
	if not rows:
		return []

	headers = [normalize_header(value) for value in rows[0]]
	head = headers[: len(JET_HR_COST_HEADERS)]
	if len(head) < len(JET_HR_COST_HEADERS) or head[:-1] != JET_HR_COST_HEADERS[:-1] or not head[-1].startswith(JET_HR_COST_HEADERS[-1]):
		frappe.throw(
			_(
				"Only the Jet HR company-cost workbook is supported for now. Upload the 'costo aziendale' export."
			)
		)

	parsed_rows = []
	for raw_row in rows[1:]:
		if not raw_row or not any(raw_row):
			continue
		row = dict(zip(headers, raw_row, strict=False))
		parsed_rows.append(map_company_cost_row(row, default_company=default_company))

	return parsed_rows


def map_company_cost_row(row: dict[str, Any], default_company: str) -> dict[str, Any]:
	first_name = normalize_text(row.get("Nome"))
	last_name = normalize_text(row.get("Cognome"))
	full_name = " ".join(part for part in (first_name, last_name) if part)
	employee = find_matching_employee(full_name)

	return {
		"company": default_company,
		"cost_month": parse_period_month(row.get("Periodo")),
		"employee": employee,
		"employee_name": full_name,
		"employee_identifier": normalize_text(row.get("Codice Fiscale")) or full_name,
		"source_type": "Jet HR",
		"source_reference": "Jet HR company cost",
		"workplace": normalize_text(row.get("Sede di lavoro")),
		"job_title": normalize_text(row.get("Mansione")),
		"contract_type": normalize_text(row.get("Tipo contratto")),
		"compensation_frequency": normalize_text(row.get("Frequenza")),
		"contract_start_date": normalize_date(row.get("Data assunzione")),
		"contract_end_date": normalize_date(row.get("Data fine rapporto")),
		"gross_agreed_amount": normalize_amount(row.get("Compenso lordo pattuito")),
		"net_monthly_amount": normalize_amount(row.get("Netto mensile")),
		"variable_gross_amount": normalize_amount(row.get("Voci variabili lorde")),
		"gross_monthly_amount": normalize_amount(row.get("Totale lordo mensile")),
		"employer_contribution_amount": normalize_amount(row.get("Contributi lato azienda")),
		"inail_amount": normalize_amount(row.get("INAIL")),
		"direct_cost_amount": normalize_amount(row.get("Costi diretti")),
		"tfr_accrual_amount": normalize_amount(row.get("Accantonamento TFR")),
		"thirteenth_accrual_amount": normalize_amount(row.get("Ratei 13esima e contributi")),
		"fourteenth_accrual_amount": normalize_amount(row.get("Ratei 14esima e contributi")),
		"other_months_accrual_amount": normalize_amount(row.get("Ratei altre mensilita e contributi")),
		"leave_accrual_amount": normalize_amount(row.get("Ratei ferie e permessi e contributi")),
		"indirect_cost_accrued_amount": normalize_amount(row.get("Costi indiretti maturati nel mese")),
		"indirect_cost_paid_amount": normalize_amount(row.get("Costi indiretti erogati nel mese")),
		"total_company_cost": normalize_amount(
			next((value for key, value in row.items() if str(key).startswith("Costo azienda totale")), None)
		),
	}


def upsert_employee_cost_entry(values: dict[str, Any]) -> str:
	existing_name = frappe.db.exists(
		"Employee Cost Entry",
		{
			"company": values["company"],
			"employee_identifier": values["employee_identifier"],
			"cost_month": values["cost_month"],
		},
	)

	if existing_name:
		doc = frappe.get_doc("Employee Cost Entry", existing_name)
		doc.update(values)
		doc.save(ignore_permissions=True)
		return "updated"

	doc = frappe.get_doc({"doctype": "Employee Cost Entry", **values})
	doc.insert(ignore_permissions=True)
	return "created"


def find_matching_employee(full_name: str | None) -> str | None:
	if not full_name:
		return None

	normalized_name = normalize_person_name(full_name)
	if not normalized_name:
		return None

	candidates = frappe.get_all("Employee", fields=["name", "employee_name"], filters={"status": "Active"})
	matches = [
		candidate["name"]
		for candidate in candidates
		if normalize_person_name(candidate.get("employee_name")) in {normalized_name, normalize_person_name(first_token(full_name))}
	]
	if len(matches) == 1:
		return matches[0]

	return None


def get_default_import_company() -> str:
	default_company = frappe.defaults.get_user_default("Company") or frappe.defaults.get_user_default("company")
	if default_company:
		return default_company

	companies = frappe.get_all("Company", pluck="name")
	if len(companies) == 1:
		return companies[0]

	frappe.throw(
		_("Set a default Company before importing Jet HR workbooks when multiple companies exist.")
	)


def parse_period_month(value: Any) -> date:
	text = normalize_text(value)
	if not text or "-" not in text:
		frappe.throw(_("Jet HR period {0} is not valid.").format(value))

	month_text, year_text = text.split("-", maxsplit=1)
	return get_first_day(getdate(f"{cint(year_text):04d}-{cint(month_text):02d}-01"))


def normalize_header(value: Any) -> str:
	text = normalize_text(value) or ""
	return "".join(character for character in normalize("NFKD", text) if ord(character) < 128)


def normalize_text(value: Any) -> str | None:
	if value is None:
		return None
	text = " ".join(str(value).replace("\xa0", " ").split()).strip()
	return text or None


def normalize_date(value: Any) -> date | None:
	if not value:
		return None
	return getdate(value)


def normalize_amount(value: Any) -> float:
	if value in (None, ""):
		return 0.0
	return flt(value)


def normalize_person_name(value: str | None) -> str | None:
	text = normalize_text(value)
	return text.casefold() if text else None


def first_token(value: str | None) -> str | None:
	text = normalize_text(value)
	if not text:
		return None
	return text.split()[0]
