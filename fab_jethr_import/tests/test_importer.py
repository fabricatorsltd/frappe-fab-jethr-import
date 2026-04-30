from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from fab_jethr_import.jet_hr_import.importer import (
	JET_HR_COST_HEADERS,
	map_company_cost_row,
	parse_jet_hr_company_cost_workbook,
	parse_period_month,
)


class TestJetHrImporter(unittest.TestCase):
	def test_parse_period_month_normalizes_to_first_day(self):
		self.assertEqual(str(parse_period_month("11-2025")), "2025-11-01")

	def test_map_company_cost_row_maps_primary_cost_fields(self):
		row = map_company_cost_row(
			{
				"Periodo": "12-2025",
				"Nome": "Pietro",
				"Cognome": "Di Caprio",
				"Codice Fiscale": "DCPPTR95B10I234H",
				"Sede di lavoro": "Brescia",
				"Data assunzione": "2025-12-11",
				"Data fine rapporto": "",
				"Tipo contratto": "COLLABORATOR",
				"Mansione": "Amministratore",
				"Compenso lordo pattuito": 0,
				"Frequenza": "MONTHLY",
				"Netto mensile": 748,
				"Voci variabili lorde": 1160,
				"Totale lordo mensile": 3042.2,
				"Contributi lato azienda": 710.35,
				"INAIL": 8.2,
				"Costi diretti": 3760.75,
				"Accantonamento TFR": 0,
				"Ratei 13esima e contributi": 0,
				"Ratei 14esima e contributi": 0,
				"Ratei altre mensilita e contributi": 0,
				"Ratei ferie e permessi e contributi": 0,
				"Costi indiretti maturati nel mese": 0,
				"Costi indiretti erogati nel mese": 0,
				"Costo azienda totale (col P + col V - col W)": 3760.75,
			},
			default_company="fabricators",
		)

		self.assertEqual(str(row["cost_month"]), "2025-12-01")
		self.assertEqual(row["employee_name"], "Pietro Di Caprio")
		self.assertEqual(row["employee_identifier"], "DCPPTR95B10I234H")
		self.assertEqual(row["source_type"], "Jet HR")
		self.assertEqual(row["gross_monthly_amount"], 3042.2)
		self.assertEqual(row["total_company_cost"], 3760.75)

	def test_parse_jet_hr_company_cost_workbook_reads_rows(self):
		with tempfile.TemporaryDirectory() as tmpdir:
			path = Path(tmpdir) / "costo-aziendale.xlsx"
			workbook = Workbook()
			worksheet = workbook.active
			worksheet.append(JET_HR_COST_HEADERS)
			worksheet.append(
				[
					"11-2025",
					"Aleksander",
					"Bibe",
					"BBILSN71S03Z100P",
					"Brescia",
					"2025-11-03",
					"2026-11-02",
					"EMPLOYEE",
					"Assistenza Tecnica",
					23335,
					"YEARLY",
					1172,
					0,
					1677.48,
					511.4,
					6.78,
					2014.01,
					135.65,
					181.65,
					181.65,
					0,
					216.25,
					715.2,
					181.65,
					2729.21,
				]
			)
			workbook.save(path)

			rows = parse_jet_hr_company_cost_workbook(str(path), "fabricators")

		self.assertEqual(len(rows), 1)
		self.assertEqual(rows[0]["employee_name"], "Aleksander Bibe")
		self.assertEqual(rows[0]["employee_identifier"], "BBILSN71S03Z100P")
