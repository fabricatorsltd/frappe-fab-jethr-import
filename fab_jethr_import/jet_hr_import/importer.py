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


def workbook_headers(workbook_path: str) -> list[str]:
	workbook = load_workbook(workbook_path, data_only=True, read_only=True)
	worksheet = workbook.active
	first = next(worksheet.iter_rows(values_only=True), None) or ()
	headers = [str(value).strip() if value is not None else "" for value in first]
	workbook.close()
	return headers


LEAVE_BALANCE_HEADERS = {
	"Residuo ferie (giorni da 8h)": "leave_balance_days",
	"Residuo permessi (giorni da 8h)": "permit_balance_days",
	"Totale residui (giorni da 8h)": "total_balance_days",
	"Valore residui": "residual_value_amount",
}
TFR_BALANCE_HEADER = "Accantonamento TFR"
COST_MARKER_HEADER = "Totale lordo mensile"


def import_jet_hr_workbook(workbook_path: str) -> dict[str, int]:
	# route by report: the balance exports (residui, tfr) update existing entries,
	# the company-cost export creates them
	headers = workbook_headers(workbook_path)
	if "Valore residui" in headers or (TFR_BALANCE_HEADER in headers and COST_MARKER_HEADER not in headers):
		return import_jet_hr_balance_workbook(workbook_path)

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


def import_jet_hr_balance_workbook(workbook_path: str) -> dict[str, int]:
	"""Update leave/permit/value residuals or the TFR balance on existing entries.

	These Jet HR exports are per-employee snapshots for a period; each row is matched
	to its Employee Cost Entry by codice fiscale and month and only fills the balance
	fields, leaving the cost figures from the company-cost import untouched.
	"""
	workbook = load_workbook(workbook_path, data_only=True, read_only=True)
	worksheet = workbook.active
	rows = list(worksheet.iter_rows(values_only=True))
	workbook.close()
	if len(rows) < 2:
		frappe.throw(_("The uploaded Jet HR workbook does not contain importable rows."))

	headers = [str(value).strip() if value is not None else "" for value in rows[0]]
	is_leave = "Valore residui" in headers
	updated = 0
	unmatched = 0
	for raw_row in rows[1:]:
		if not raw_row or not any(raw_row):
			continue
		row = dict(zip(headers, raw_row, strict=False))
		codice_fiscale = normalize_text(row.get("Codice Fiscale"))
		cost_month = parse_period_month(row.get("Periodo"))
		if not codice_fiscale or not cost_month:
			continue
		entry = frappe.db.exists(
			"Employee Cost Entry", {"employee_identifier": codice_fiscale, "cost_month": cost_month}
		)
		if not entry:
			unmatched += 1
			continue
		if is_leave:
			values = {field: normalize_amount(row.get(header)) for header, field in LEAVE_BALANCE_HEADERS.items()}
		else:
			values = {"tfr_balance_amount": normalize_amount(row.get(TFR_BALANCE_HEADER))}
		for field, value in values.items():
			frappe.db.set_value("Employee Cost Entry", entry, field, value, update_modified=False)
		updated += 1

	frappe.db.commit()
	return {"kind": "leave" if is_leave else "tfr", "updated": updated, "unmatched": unmatched}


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
	employee = ensure_employee(
		full_name=full_name,
		codice_fiscale=normalize_text(row.get("Codice Fiscale")),
		company=default_company,
		date_of_joining=normalize_date(row.get("Data assunzione")),
	)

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


CF_MONTH_CODES = {
	"A": 1, "B": 2, "C": 3, "D": 4, "E": 5, "H": 6,
	"L": 7, "M": 8, "P": 9, "R": 10, "S": 11, "T": 12,
}


def parse_codice_fiscale(codice_fiscale: str | None) -> tuple[Any, str | None]:
	"""Derive date of birth and gender from an Italian codice fiscale.

	Positions 7-11 hold year, a month letter and the day; a day above 40 marks a
	female. The two-digit year is read as 19xx when it is past the current year,
	otherwise 20xx.
	"""
	from datetime import date

	from frappe.utils import getdate, today

	cf = (codice_fiscale or "").strip().upper()
	if len(cf) < 11:
		return None, None
	try:
		year_two = int(cf[6:8])
		day = int(cf[9:11])
	except ValueError:
		return None, None
	month = CF_MONTH_CODES.get(cf[8])
	if not month:
		return None, None
	gender = "Female" if day > 40 else "Male"
	if day > 40:
		day -= 40
	current_two = getdate(today()).year % 100
	year = 2000 + year_two if year_two <= current_two else 1900 + year_two
	try:
		return date(year, month, day), gender
	except ValueError:
		return None, gender


def ensure_employee(
	full_name: str | None,
	codice_fiscale: str | None,
	company: str,
	date_of_joining: Any = None,
) -> str | None:
	"""Return the Employee for this person, creating it when missing.

	Matched first by codice fiscale (stored on employee_number), then by name;
	a new Employee derives birth date and gender from the codice fiscale so the
	standard per-employee filters and reports work on the imported cost entries.
	"""
	from frappe.utils import today

	cf = normalize_text(codice_fiscale)
	full_name = normalize_text(full_name)

	if cf:
		existing = frappe.db.get_value("Employee", {"employee_number": cf}, "name")
		if existing:
			return existing

	matched = find_matching_employee(full_name)
	if matched:
		if cf and not frappe.db.get_value("Employee", matched, "employee_number"):
			frappe.db.set_value("Employee", matched, "employee_number", cf)
		return matched

	if not full_name:
		return None

	parts = full_name.split()
	first_name = parts[0]
	last_name = " ".join(parts[1:]) or parts[0]
	date_of_birth, gender = parse_codice_fiscale(cf)
	employee = frappe.get_doc(
		{
			"doctype": "Employee",
			"first_name": first_name,
			"last_name": last_name,
			"employee_name": full_name,
			"gender": gender or "Prefer not to say",
			"date_of_birth": date_of_birth or "1970-01-01",
			"date_of_joining": date_of_joining or today(),
			"company": company,
			"status": "Active",
			"employee_number": cf or "",
		}
	)
	employee.flags.ignore_permissions = True
	employee.insert()
	return employee.name


def link_cost_entries_to_employees(company: str | None = None) -> dict[str, int]:
	"""Backfill: create and link Employees for cost entries missing the link."""
	result = {"linked": 0, "employees_created_or_matched": 0}
	seen: set[str] = set()
	filters: dict[str, Any] = {"employee": ["in", ["", None]]}
	if company:
		filters["company"] = company
	entries = frappe.get_all(
		"Employee Cost Entry",
		filters=filters,
		fields=["name", "company", "employee_name", "employee_identifier", "contract_start_date"],
	)
	for entry in entries:
		employee = ensure_employee(
			full_name=entry.employee_name,
			codice_fiscale=entry.employee_identifier,
			company=entry.company,
			date_of_joining=entry.contract_start_date,
		)
		if not employee:
			continue
		seen.add(employee)
		frappe.db.set_value("Employee Cost Entry", entry.name, "employee", employee, update_modified=False)
		result["linked"] += 1
	result["employees_created_or_matched"] = len(seen)
	frappe.db.commit()
	return result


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
