import sys
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "development"))

import build_workbook  # noqa: E402

NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


class WorkbookArtifactTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        build_workbook.main()
        cls.path = build_workbook.OUTPUT

    def test_xlsx_package_and_xml_parts_are_well_formed(self):
        with ZipFile(self.path) as archive:
            bad = archive.testzip()
            self.assertIsNone(bad)
            for name in archive.namelist():
                if name.endswith(".xml") or name.endswith(".rels"):
                    ET.fromstring(archive.read(name))

    def test_required_sheets_and_tables_exist(self):
        with ZipFile(self.path) as archive:
            workbook = ET.fromstring(archive.read("xl/workbook.xml"))
            sheets = {sheet.attrib["name"] for sheet in workbook.findall("x:sheets/x:sheet", NS)}
            self.assertTrue({
                "Buyers", "Leads", "Products", "LeadProductInterests", "Activities",
                "CurrencyRules",
                "QuotationSeries", "QuotationVersions", "QuotationVersionLines",
                "AllocationPools", "AcceptanceHistory", "Orders", "OrderLines",
                "Allocations", "CancellationEvents", "CancellationLineReversals",
                "Forecast", "Dashboard", "QuotationStatus", "DataDictionary",
            }.issubset(sheets))
            self.assertGreaterEqual(len([name for name in archive.namelist() if name.startswith("xl/tables/table")]), 20)

    def test_core_formulas_and_validation_are_embedded(self):
        with ZipFile(self.path) as archive:
            workbook = ET.fromstring(archive.read("xl/workbook.xml"))
            self.assertIsNotNone(workbook.find("x:definedNames/x:definedName[@name='BuyerIDs']", NS))
            sheet_names = [sheet.attrib["name"] for sheet in workbook.findall("x:sheets/x:sheet", NS)]
            by_name = {name: index + 1 for index, name in enumerate(sheet_names)}
            leads = ET.fromstring(archive.read(f"xl/worksheets/sheet{by_name['Leads']}.xml"))
            formulas = [node.text for node in leads.findall(".//x:f", NS)]
            self.assertTrue(any("Lead Estimate" in formula and "Open Quotation" in formula for formula in formulas))
            self.assertGreater(len(leads.findall("x:dataValidations/x:dataValidation", NS)), 0)
            buyers = ET.fromstring(archive.read(f"xl/worksheets/sheet{by_name['Buyers']}.xml"))
            self.assertIsNotNone(buyers.find("x:sheetProtection", NS))
            self.assertTrue(any(
                node.attrib.get("type") == "custom"
                for node in buyers.findall("x:dataValidations/x:dataValidation", NS)
            ))
            acceptances = ET.fromstring(archive.read(f"xl/worksheets/sheet{by_name['AcceptanceHistory']}.xml"))
            acceptance_formulas = [node.text for node in acceptances.findall(".//x:f", NS)]
            self.assertTrue(any("MAXIFS" in formula for formula in acceptance_formulas))
            self.assertTrue(any("VERSION POOL CHECK" in formula for formula in acceptance_formulas))
            self.assertIsNotNone(acceptances.find("x:sheetProtection", NS))
            charge_shares = ET.fromstring(archive.read(f"xl/worksheets/sheet{by_name['QuoteLineChargeShares']}.xml"))
            charge_formulas = [node.text for node in charge_shares.findall(".//x:f", NS)]
            self.assertTrue(any("ROUNDDOWN" in formula for formula in charge_formulas))
            self.assertTrue(any("AllocationPools" in formula for formula in charge_formulas))
            version_lines = ET.fromstring(archive.read(f"xl/worksheets/sheet{by_name['QuotationVersionLines']}.xml"))
            version_line_formulas = [node.text for node in version_lines.findall(".//x:f", NS)]
            self.assertTrue(any("BLOCK: SCOPE/PRICE/CAPACITY" in formula for formula in version_line_formulas))
            styles = ET.fromstring(archive.read("xl/styles.xml"))
            self.assertEqual(len(styles.findall("x:cellXfs/x:xf", NS)), 13)
            dashboard = ET.fromstring(archive.read(f"xl/worksheets/sheet{by_name['Dashboard']}.xml"))
            dashboard_formulas = [node.text for node in dashboard.findall(".//x:f", NS)]
            self.assertTrue(any("Accepted-unbooked" not in formula and "AllocationPools" in formula for formula in dashboard_formulas))


if __name__ == "__main__":
    unittest.main()
