import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "development"))

import build_workbook  # noqa: E402

NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
LIBREOFFICE = shutil.which("libreoffice") or shutil.which("soffice")
FORMULA_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A"}


class WorkbookArtifactTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        build_workbook.build_release_artifacts()
        cls.path = build_workbook.BLANK_OUTPUT
        cls.sample_path = build_workbook.SAMPLE_OUTPUT

    @staticmethod
    def workbook_sheets(archive):
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        names = [sheet.attrib["name"] for sheet in workbook.findall("x:sheets/x:sheet", NS)]
        return {name: index + 1 for index, name in enumerate(names)}

    @staticmethod
    def cell_value(cell):
        if cell.attrib.get("t") == "inlineStr":
            return "".join(node.text or "" for node in cell.findall("x:is//x:t", NS))
        value = cell.findtext("x:v", namespaces=NS)
        return value or ""

    @classmethod
    def read_records(cls, archive, sheet_name):
        sheet_numbers = cls.workbook_sheets(archive)
        root = ET.fromstring(archive.read(f"xl/worksheets/sheet{sheet_numbers[sheet_name]}.xml"))
        rows = root.findall("x:sheetData/x:row", NS)
        headers = [cls.cell_value(cell) for cell in rows[0].findall("x:c", NS)]
        records = []
        for row in rows[1:]:
            cells = [cls.cell_value(cell) for cell in row.findall("x:c", NS)]
            record = dict(zip(headers, cells))
            if any(record.values()):
                records.append(record)
        return records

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
            self.assertEqual(len(sheets), 34)
            self.assertTrue({
                "Buyers", "Leads", "Products", "LeadProductInterests", "Activities",
                "CurrencyRules",
                "QuotationSeries", "QuotationVersions", "QuotationVersionLines",
                "AllocationPools", "AcceptanceHistory", "Orders", "OrderLines",
                "Allocations", "CancellationEvents", "CancellationLineReversals",
                "Forecast", "Dashboard", "QuotationStatus", "DataDictionary",
                "SampleTracker", "FollowUpManager", "Templates",
                "CountryAnalysis", "ProductAnalysis",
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
            self.assertEqual(len(styles.findall("x:cellXfs/x:xf", NS)), 16)
            dashboard = ET.fromstring(archive.read(f"xl/worksheets/sheet{by_name['Dashboard']}.xml"))
            dashboard_formulas = [node.text for node in dashboard.findall(".//x:f", NS)]
            self.assertTrue(any("Accepted-unbooked" not in formula and "AllocationPools" in formula for formula in dashboard_formulas))
            for address in ("A3", "D3", "G3", "J3", "A6", "D6", "G6", "J6"):
                self.assertIsNotNone(dashboard.find(f".//x:c[@r='{address}']/x:f", NS))
            self.assertEqual(dashboard.find(".//x:c[@r='A3']", NS).attrib["s"], "13")
            self.assertEqual(dashboard.find(".//x:c[@r='A6']", NS).attrib["s"], "14")
            dashboard_text = " ".join(node.text or "" for node in dashboard.iter())
            self.assertIn("Status guidance", dashboard_text)
            self.assertIn("BLOCK / capacity exception", dashboard_text)

    def test_sample_tracker_templates_and_country_validations(self):
        with ZipFile(self.path) as archive:
            workbook = ET.fromstring(archive.read("xl/workbook.xml"))
            sheet_names = [sheet.attrib["name"] for sheet in workbook.findall("x:sheets/x:sheet", NS)]
            by_name = {name: index + 1 for index, name in enumerate(sheet_names)}

            def read_sheet(name):
                return ET.fromstring(archive.read(f"xl/worksheets/sheet{by_name[name]}.xml"))

            expected_table_refs = {
                "SampleTracker": "A1:S201",
                "Templates": "A1:H201",
                "CountryAnalysis": "A1:J201",
                "ProductAnalysis": "A1:J201",
            }
            for name, expected_ref in expected_table_refs.items():
                table = next(
                    ET.fromstring(archive.read(path))
                    for path in archive.namelist()
                    if path.startswith("xl/tables/") and path.endswith(".xml")
                    and ET.fromstring(archive.read(path)).attrib.get("displayName") == name
                )
                self.assertEqual(table.attrib["ref"], expected_ref)

            sample = read_sheet("SampleTracker")
            headers = [
                cell.find("x:is/x:t", NS).text
                for cell in sample.findall("x:sheetData/x:row[@r='1']/x:c", NS)
            ]
            self.assertEqual(headers, [
                "SampleID", "BuyerID", "LeadID", "ProductID", "SampleType", "Quantity",
                "Unit", "RequestDate", "DispatchDate", "Courier", "TrackingNumber",
                "SampleCostTransaction", "TransactionCurrency", "Status", "FeedbackDate",
                "BuyerFeedback", "ConvertedToOrderID", "OwnerID", "Notes",
            ])
            validations = {
                (node.attrib.get("sqref"), node.attrib.get("type"), node.attrib.get("operator")):
                node.findtext("x:formula1", namespaces=NS)
                for node in sample.findall("x:dataValidations/x:dataValidation", NS)
            }
            self.assertIn(("A2:A201", "custom", None), validations)
            self.assertIn(("B2:B201", "list", None), validations)
            self.assertEqual(validations[("B2:B201", "list", None)], "=BuyerIDs")
            self.assertEqual(validations[("C2:C201", "list", None)], "=LeadIDs")
            self.assertEqual(validations[("D2:D201", "list", None)], "=ProductIDs")
            self.assertEqual(validations[("Q2:Q201", "list", None)], "=OrderIDs")
            self.assertIn("Requested,Preparing,Dispatched,Delivered,Feedback Received,Approved,Rejected,Converted",
                          validations[("N2:N201", "list", None)])
            self.assertIn(("F2:F201", "decimal", "greaterThanOrEqual"), validations)
            self.assertIn(("L2:L201", "decimal", "greaterThanOrEqual"), validations)

            templates = read_sheet("Templates")
            template_rows = templates.findall("x:sheetData/x:row", NS)
            template_ids = []
            for row in template_rows:
                if not 2 <= int(row.attrib["r"]) <= 201:
                    continue
                first_cell = row.find("x:c", NS)
                text = first_cell.findtext("x:is/x:t", namespaces=NS) if first_cell is not None else None
                if text and text.startswith("TPL-"):
                    template_ids.append(text)
            self.assertEqual(len(template_ids), 16)
            template_channel = next(
                node.findtext("x:formula1", namespaces=NS)
                for node in templates.findall("x:dataValidations/x:dataValidation", NS)
                if node.attrib.get("sqref") == "C2:C201"
            )
            self.assertIn("Email,WhatsApp", template_channel)
            template_categories = set()
            template_channels = set()
            email_body = None
            for row in template_rows:
                row_number = int(row.attrib["r"])
                if not 2 <= row_number <= 17:
                    continue
                cells = {cell.attrib["r"][:-len(str(row_number))]: cell for cell in row.findall("x:c", NS)}
                template_categories.add(cells["B"].findtext("x:is/x:t", namespaces=NS))
                template_channels.add(cells["C"].findtext("x:is/x:t", namespaces=NS))
                if row_number == 2:
                    email_body = cells["F"].findtext("x:is/x:t", namespaces=NS)
            self.assertEqual(template_categories, {
                "Initial Outreach", "Catalog Follow-Up", "Quotation Sent", "Quotation Reminder",
                "Sample Dispatch", "Sample Feedback", "Order Confirmation", "Reactivation",
            })
            self.assertEqual(template_channels, {"Email", "WhatsApp"})
            self.assertIn("\n\n", email_body)

            names = archive.read("xl/workbook.xml").decode()
            self.assertIn('name="SampleIDs"', names)
            country = read_sheet("CountryAnalysis")
            self.assertTrue(any(
                node.attrib.get("sqref") == "A2:A201"
                and "US,GB,CA,AU,CN,IN,DE,FR,AE,JP" in node.findtext("x:formula1", namespaces=NS)
                for node in country.findall("x:dataValidations/x:dataValidation", NS)
            ))

    def test_follow_up_analysis_navigation_and_dictionary_formulas(self):
        with ZipFile(self.path) as archive:
            workbook = ET.fromstring(archive.read("xl/workbook.xml"))
            sheet_names = [sheet.attrib["name"] for sheet in workbook.findall("x:sheets/x:sheet", NS)]
            by_name = {name: index + 1 for index, name in enumerate(sheet_names)}

            def read_sheet(name):
                return ET.fromstring(archive.read(f"xl/worksheets/sheet{by_name[name]}.xml"))

            followups = read_sheet("FollowUpManager")
            followup_formulas = {
                cell.attrib["r"]: cell.findtext("x:f", namespaces=NS)
                for cell in followups.findall(".//x:c[x:f]", NS)
            }
            for cell in ("A3", "C3", "E3", "G3", "I3"):
                self.assertIn("COUNTIF", followup_formulas[cell])
            self.assertIn("Leads!", followup_formulas["A6"])
            self.assertIn("Activities!", followup_formulas["A206"])
            self.assertIn("TODAY()", followup_formulas["I6"])
            table = next(
                ET.fromstring(archive.read(name))
                for name in archive.namelist()
                if name.startswith("xl/tables/") and name.endswith(".xml")
                and ET.fromstring(archive.read(name)).attrib.get("displayName") == "FollowUpManager"
            )
            self.assertEqual(table.attrib["ref"], "A5:I405")

            country = read_sheet("CountryAnalysis")
            country_formulas = {
                cell.attrib["r"]: cell.findtext("x:f", namespaces=NS)
                for cell in country.findall(".//x:c[x:f]", NS)
            }
            self.assertIn("COUNTIFS(Buyers!", country_formulas["B2"])
            self.assertIn("Leads!", country_formulas["D2"])
            self.assertIn("QuotationVersions!", country_formulas["E2"])
            self.assertIn("SampleTracker!", country_formulas["F2"])
            self.assertIn("SampleTracker!$B$2:$B$201<>", country_formulas["F2"])
            self.assertIn("Orders!", country_formulas["G2"])
            self.assertIn("Orders!", country_formulas["H2"])
            self.assertIn('"Won"', country_formulas["I2"])

            products = read_sheet("ProductAnalysis")
            product_formulas = {
                cell.attrib["r"]: cell.findtext("x:f", namespaces=NS)
                for cell in products.findall(".//x:c[x:f]", NS)
            }
            self.assertIn("Products!", product_formulas["A2"])
            self.assertIn("LeadProductInterests!", product_formulas["D2"])
            self.assertIn("QuotationVersionLines!", product_formulas["E2"])
            self.assertIn("SampleTracker!", product_formulas["F2"])
            self.assertIn("OrderLines!", product_formulas["G2"])
            self.assertIn("OrderLines!", product_formulas["H2"])
            self.assertIn("COUNTIFS", product_formulas["H2"])
            self.assertIn(">1", product_formulas["H2"])
            self.assertIn("SUMIFS", product_formulas["H2"])
            order_lines = read_sheet("OrderLines")
            order_line_formulas = {
                cell.attrib["r"]: cell.findtext("x:f", namespaces=NS)
                for cell in order_lines.findall(".//x:c[x:f]", NS)
            }
            self.assertIn("CancellationLineReversals!", order_line_formulas["N2"])
            self.assertIn("CancellationLineReversals!", order_line_formulas["O2"])
            self.assertIn("Orders!", order_line_formulas["P2"])

            forbidden = ("XLOOKUP(", "FILTER(", "UNIQUE(", "LET(", "LAMBDA(")
            formulas = []
            for name in archive.namelist():
                if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                    root = ET.fromstring(archive.read(name))
                    formulas.extend(node.text or "" for node in root.findall(".//x:f", NS))
            for formula in formulas:
                self.assertFalse(any(token in formula.upper() for token in forbidden), formula)

            start_here = read_sheet("StartHere")
            guide_text = " ".join(node.text or "" for node in start_here.findall(".//x:is/x:t", NS))
            for group in ("Daily CRM Workspace", "Analysis & Dashboards", "Advanced / Governance Controls"):
                self.assertIn(group, guide_text)
            for sheet_name in sheet_names:
                if sheet_name != "StartHere":
                    self.assertIn(sheet_name, guide_text)

            dictionary = read_sheet("DataDictionary")
            dictionary_values = {
                (row.find("x:c[@r]", NS).find("x:is/x:t", NS).text,
                 row.findall("x:c", NS)[1].find("x:is/x:t", NS).text)
                for row in dictionary.findall("x:sheetData/x:row", NS)[1:]
                if len(row.findall("x:c", NS)) >= 2
                and row.findall("x:c", NS)[0].find("x:is/x:t", NS) is not None
                and row.findall("x:c", NS)[1].find("x:is/x:t", NS) is not None
            }
            for pair in (
                ("SampleTracker", "SampleID"),
                ("FollowUpManager", "StatusBucket"),
                ("Templates", "BodyTemplate"),
                ("CountryAnalysis", "ConfirmedOrderBase"),
                ("ProductAnalysis", "OrderedQtyBase"),
            ):
                self.assertIn(pair, dictionary_values)

    def test_sample_workbook_populates_key_sheets_and_cross_references(self):
        with ZipFile(self.path) as archive:
            self.assertEqual(len(self.workbook_sheets(archive)), 34)
            for sheet in ("Buyers", "Contacts", "Products", "Leads", "SampleTracker", "Orders", "Activities"):
                self.assertEqual(self.read_records(archive, sheet), [], sheet)

        with ZipFile(self.sample_path) as archive:
            self.assertEqual(len(self.workbook_sheets(archive)), 34)
            expectations = {
                "Buyers": 8,
                "Contacts": 12,
                "Products": 6,
                "Leads": 10,
                "LeadProductInterests": 12,
                "Activities": 12,
                "SampleTracker": 6,
                "QuotationSeries": 6,
                "QuotationVersions": 6,
                "QuotationVersionLines": 6,
                "AllocationPools": 6,
                "AcceptanceHistory": 3,
                "ExchangeRateSnapshots": 6,
                "UnitConversionSnapshots": 6,
                "QuoteCharges": 6,
                "QuoteLineChargeShares": 6,
                "Orders": 4,
                "OrderLines": 4,
                "Allocations": 4,
                "OrderCharges": 4,
            }
            records = {name: self.read_records(archive, name) for name in expectations}
            for name, count in expectations.items():
                self.assertEqual(len(records[name]), count, name)

            references = [
                ("Contacts", "BuyerID", "Buyers"),
                ("Leads", "BuyerID", "Buyers"),
                ("LeadProductInterests", "LeadID", "Leads"),
                ("LeadProductInterests", "ProductID", "Products"),
                ("Activities", "BuyerID", "Buyers"),
                ("Activities", "ContactID", "Contacts"),
                ("Activities", "LeadID", "Leads"),
                ("Activities", "QuotationSeriesID", "QuotationSeries"),
                ("Activities", "OrderID", "Orders"),
                ("SampleTracker", "BuyerID", "Buyers"),
                ("SampleTracker", "LeadID", "Leads"),
                ("SampleTracker", "ProductID", "Products"),
                ("SampleTracker", "ConvertedToOrderID", "Orders"),
                ("QuotationSeries", "BuyerID", "Buyers"),
                ("QuotationSeries", "LeadID", "Leads"),
                ("QuotationSeries", "ContactID", "Contacts"),
                ("QuotationVersions", "QuotationSeriesID", "QuotationSeries"),
                ("QuotationVersions", "ExchangeRateSnapshotID", "ExchangeRateSnapshots"),
                ("QuotationVersionLines", "QuotationVersionID", "QuotationVersions"),
                ("QuotationVersionLines", "QuotationSeriesLineID", "AllocationPools"),
                ("QuotationVersionLines", "ProductID", "Products"),
                ("UnitConversionSnapshots", "ProductID", "Products"),
                ("AllocationPools", "QuotationSeriesID", "QuotationSeries"),
                ("AllocationPools", "ProductID", "Products"),
                ("AllocationPools", "CreatedFromVersionID", "QuotationVersions"),
                ("AcceptanceHistory", "QuotationSeriesID", "QuotationSeries"),
                ("AcceptanceHistory", "QuotationVersionID", "QuotationVersions"),
                ("QuoteCharges", "QuotationVersionID", "QuotationVersions"),
                ("QuoteLineChargeShares", "QuoteChargeID", "QuoteCharges"),
                ("QuoteLineChargeShares", "QuotationVersionID", "QuotationVersions"),
                ("QuoteLineChargeShares", "QuotationVersionLineID", "QuotationVersionLines"),
                ("QuoteLineChargeShares", "QuotationSeriesLineID", "AllocationPools"),
                ("Orders", "BuyerID", "Buyers"),
                ("Orders", "QuotationSeriesID", "QuotationSeries"),
                ("Orders", "QuotationVersionID", "QuotationVersions"),
                ("Orders", "QuotationAcceptanceEventID", "AcceptanceHistory"),
                ("Orders", "DraftSourceQuotationVersionID", "QuotationVersions"),
                ("Orders", "ExchangeRateSnapshotID", "ExchangeRateSnapshots"),
                ("OrderLines", "OrderID", "Orders"),
                ("OrderLines", "ProductID", "Products"),
                ("Allocations", "OrderID", "Orders"),
                ("Allocations", "OrderLineID", "OrderLines"),
                ("Allocations", "QuotationSeriesID", "QuotationSeries"),
                ("Allocations", "QuotationVersionID", "QuotationVersions"),
                ("Allocations", "QuotationVersionLineID", "QuotationVersionLines"),
                ("Allocations", "QuotationSeriesLineID", "AllocationPools"),
                ("OrderCharges", "OrderID", "Orders"),
            ]
            primary_keys = {
                "Buyers": "BuyerID",
                "Contacts": "ContactID",
                "Leads": "LeadID",
                "Products": "ProductID",
                "QuotationSeries": "QuotationSeriesID",
                "QuotationVersions": "QuotationVersionID",
                "QuotationVersionLines": "QuotationVersionLineID",
                "AllocationPools": "QuotationSeriesLineID",
                "AcceptanceHistory": "AcceptanceEventID",
                "ExchangeRateSnapshots": "ExchangeRateSnapshotID",
                "UnitConversionSnapshots": "UnitConversionSnapshotID",
                "QuoteCharges": "QuoteChargeID",
                "QuoteLineChargeShares": "QuoteLineChargeShareID",
                "Orders": "OrderID",
                "OrderLines": "OrderLineID",
            }
            for source, field, target in references:
                target_key_field = primary_keys[target]
                valid_targets = {
                    row[target_key_field] for row in records[target] if row.get(target_key_field)
                }
                for row in records[source]:
                    if row.get(field):
                        self.assertIn(row[field], valid_targets, f"{source}.{field}={row[field]}")

            sample_statuses = {row["Status"] for row in records["SampleTracker"]}
            self.assertTrue({"Requested", "Dispatched", "Delivered", "Approved", "Converted"}.issubset(sample_statuses))
            self.assertEqual(
                {row["CountryCode"] for row in records["Buyers"]},
                {"US", "GB", "AE", "DE", "AU", "CA", "FR", "JP"},
            )
            self.assertEqual(
                {row["LeadStage"] for row in records["Leads"]},
                {"Won", "Quoted", "Negotiation", "New", "Qualified", "Sample", "On Hold"},
            )
            self.assertEqual(sum(row["QuotationSeriesID"] == "QTS-000001" for row in records["Orders"]), 2)
            self.assertEqual(sum(row["QuotationSeriesLineID"] == "QSL-000001" for row in records["Allocations"]), 2)
            self.assertEqual(
                sum(float(row["AllocatedQuantityBase"]) for row in records["Allocations"] if row["QuotationSeriesLineID"] == "QSL-000001"),
                650,
            )
            followup_index = self.workbook_sheets(archive)["FollowUpManager"]
            followup = ET.fromstring(archive.read(f"xl/worksheets/sheet{followup_index}.xml"))
            self.assertIn("Overdue", " ".join(node.text or "" for node in followup.iter()))
            activities_index = self.workbook_sheets(archive)["Activities"]
            activities = ET.fromstring(archive.read(f"xl/worksheets/sheet{activities_index}.xml"))
            due_date = activities.find(".//x:c[@r='D2']", NS)
            self.assertIsNotNone(due_date.find("x:v", NS))
            self.assertNotEqual(due_date.attrib.get("t"), "inlineStr")

            forbidden = ("XLOOKUP(", "FILTER(", "UNIQUE(", "LET(", "LAMBDA(")
            for name in archive.namelist():
                if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                    root = ET.fromstring(archive.read(name))
                    for cell in root.findall(".//x:c", NS):
                        text = " ".join(
                            [self.cell_value(cell), cell.findtext("x:f", namespaces=NS) or ""]
                        )
                        self.assertFalse(any(error in text for error in FORMULA_ERRORS), text)
                        self.assertFalse(any(token in text.upper() for token in forbidden), text)

    @unittest.skipUnless(LIBREOFFICE, "LibreOffice is not installed; recalculation check unavailable.")
    def test_sample_recalculation_has_no_formula_errors(self):
        with tempfile.TemporaryDirectory() as output_dir:
            subprocess.run(
                [LIBREOFFICE, "--headless", "--convert-to", "xlsx", "--outdir", output_dir, str(self.sample_path)],
                check=True, capture_output=True, text=True, timeout=180,
            )
            recalculated = Path(output_dir) / self.sample_path.name
            self.assertTrue(recalculated.exists(), "LibreOffice did not produce the recalculated workbook.")
            errors = []
            with ZipFile(recalculated) as archive:
                sheet_numbers = self.workbook_sheets(archive)
                for name in archive.namelist():
                    if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                        root = ET.fromstring(archive.read(name))
                        for cell in root.findall(".//x:c[@t='e']", NS):
                            errors.append((name, cell.attrib.get("r"), self.cell_value(cell)))
                self.assertEqual(errors, [])
                followup = ET.fromstring(archive.read(
                    f"xl/worksheets/sheet{sheet_numbers['FollowUpManager']}.xml"
                ))
                buckets = {
                    self.cell_value(cell)
                    for cell in followup.findall(".//x:c", NS)
                    if cell.attrib.get("r", "").startswith("I")
                }
                self.assertTrue({"Overdue", "Due Today", "Upcoming"}.issubset(buckets))


if __name__ == "__main__":
    unittest.main()
