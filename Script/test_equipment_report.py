import os
import tempfile
import unittest
from openpyxl import load_workbook
from equipment_report import (read_equipment, validate_equipment, sort_equipment, count_by_type, count_by_room,
                              calculate_power, create_summary, generate_excel, generate_error_report)


def make_record(equipment_id="CL01", equipment_type="CEILING_LIGHT", room="BEDROOM", power="15", voltage="230"):
    """Return one equipment record. Change only the field a test needs."""
    return {"EQUIPMENT_ID": equipment_id, "TYPE": equipment_type, "ROOM": room,
            "POWER_W": power, "VOLTAGE_V": voltage}


def write_csv(folder, text):
    """Save text as test.csv inside folder and return the file path."""
    csv_path = os.path.join(folder, "test.csv")
    with open(csv_path, "w", newline="") as file:
        file.write(text)
    return csv_path


class TestEquipmentReport(unittest.TestCase):
    def test_valid_equipment(self):
        records = [make_record()]
        errors = validate_equipment(records)
        self.assertEqual(errors, [])

    def test_duplicate_ids(self):
        records = [make_record(),
                   make_record(room="KITCHEN")]
        errors = validate_equipment(records)
        self.assertEqual(errors, ["Duplicate equipment_id: CL01"])

    # ---------- CSV reading tests (use a temporary folder) ----------

    def test_read_valid_csv(self):
        csv_text = """EQUIPMENT_ID,TYPE,ROOM,POWER_W,VOLTAGE_V
CL01,CEILING_LIGHT,BEDROOM, 15 ,230
DS01,DOUBLE_SOCKET,KITCHEN,N/A,230
"""
        with tempfile.TemporaryDirectory() as temp_folder:
            csv_path = write_csv(temp_folder, csv_text)
            records = read_equipment(csv_path)

        expected = [make_record(equipment_id="CL01", power="15"),  # " 15 " is stripped to "15"
                    make_record(equipment_id="DS01", equipment_type="DOUBLE_SOCKET", room="KITCHEN", power="N/A")]
        self.assertEqual(records, expected)

    def test_read_csv_missing_column(self):
        csv_text = """EQUIPMENT_ID,TYPE,ROOM,POWER_W
CL01,CEILING_LIGHT,BEDROOM,15
"""
        with tempfile.TemporaryDirectory() as temp_folder:
            csv_path = write_csv(temp_folder, csv_text)
            with self.assertRaises(ValueError) as context:
                read_equipment(csv_path)

        self.assertEqual(str(context.exception), "Missing CSV column: VOLTAGE_V")

    def test_read_empty_csv(self):
        with tempfile.TemporaryDirectory() as temp_folder:
            csv_path = write_csv(temp_folder, "")
            with self.assertRaises(ValueError) as context:
                read_equipment(csv_path)

        self.assertEqual(str(context.exception), "CSV header is empty")

    # ---------- Validation tests ----------

    def test_missing_equipment_id(self):
        records = [make_record(equipment_id="")]
        errors = validate_equipment(records)
        self.assertEqual(errors, ["EQUIPMENT_ID is missing: CEILING_LIGHT BEDROOM"])

    def test_invalid_equipment_type(self):
        records = [make_record(equipment_type="LAMP")]
        errors = validate_equipment(records)
        self.assertEqual(errors, ["Invalid equipment_type: CL01 LAMP"])

    def test_invalid_room(self):
        records = [make_record(room="GARAGE")]
        errors = validate_equipment(records)
        self.assertEqual(errors, ["Invalid room: CL01 GARAGE"])

    def test_invalid_power(self):
        records = [make_record(equipment_id="CL01", power="abc"),   # not a number
                   make_record(equipment_id="CL02", power="-5")]    # number but not positive
        errors = validate_equipment(records)
        self.assertEqual(errors, ["Invalid power value: CL01 abc",
                                  "Invalid power rating: CL02 -5"])

    def test_invalid_voltage(self):
        records = [make_record(equipment_id="CL01", voltage="abc"),  # not a number
                   make_record(equipment_id="CL02", voltage="110")]  # number but not 230
        errors = validate_equipment(records)
        self.assertEqual(errors, ["Invalid voltage value: CL01 abc",
                                  "Unexpected Voltage: CL02"])

    # ---------- Data processing tests ----------

    def test_sort_equipment(self):
        records = [make_record(equipment_id="WL01"),
                   make_record(equipment_id="CL02"),
                   make_record(equipment_id="DS01")]
        sorted_records = sort_equipment(records)
        sorted_ids = [record["EQUIPMENT_ID"] for record in sorted_records]
        self.assertEqual(sorted_ids, ["CL02", "DS01", "WL01"])

    def test_count_by_type(self):
        records = [make_record(equipment_id="CL01", equipment_type="CEILING_LIGHT"),
                   make_record(equipment_id="CL02", equipment_type="CEILING_LIGHT"),
                   make_record(equipment_id="DS01", equipment_type="DOUBLE_SOCKET", power="N/A")]
        counts = count_by_type(records)
        self.assertEqual(counts, {"CEILING_LIGHT": 2, "DOUBLE_SOCKET": 1})

    def test_count_by_room(self):
        records = [make_record(equipment_id="CL01", room="KITCHEN"),
                   make_record(equipment_id="CL02", room="KITCHEN"),
                   make_record(equipment_id="CL03", room="BEDROOM")]
        counts = count_by_room(records)
        self.assertEqual(counts, {"KITCHEN": 2, "BEDROOM": 1})

    def test_calculate_power(self):
        records = [make_record(equipment_id="CL01", power="15"),
                   make_record(equipment_id="EF01", equipment_type="EXHAUST_FAN", power="25"),
                   make_record(equipment_id="DS01", equipment_type="DOUBLE_SOCKET", power="N/A")]
        total_power = calculate_power(records)
        self.assertEqual(total_power, 40)  # N/A is skipped

    # ---------- Excel report tests (use a temporary folder) ----------

    def test_generate_excel_report(self):
        records = [make_record(equipment_id="CL01", room="KITCHEN", power="15"),
                   make_record(equipment_id="DS01", equipment_type="DOUBLE_SOCKET", room="BEDROOM", power="N/A")]
        summary = create_summary(records)

        with tempfile.TemporaryDirectory() as temp_folder:
            report_path = os.path.join(temp_folder, "test_report.xlsx")
            generate_excel(records, summary, [], report_path)

            self.assertTrue(os.path.exists(report_path))

            wb = load_workbook(report_path)
            self.assertEqual(wb.sheetnames, ["Summary", "Equipment Schedule", "Quantity by Type",
                                             "Quantity by Room", "Validation Report"])

            ws_summary = wb["Summary"]
            self.assertEqual(ws_summary["B2"].value, 2)   # Total Equipment
            self.assertEqual(ws_summary["B3"].value, 2)   # Equipment Types
            self.assertEqual(ws_summary["B4"].value, 2)   # Room Categories
            self.assertEqual(ws_summary["B5"].value, 15)  # Total Specified Power(W)

            ws_schedule = wb["Equipment Schedule"]
            self.assertEqual(ws_schedule["A2"].value, "CL01")
            self.assertEqual(ws_schedule["D3"].value, "N/A")

            ws_validation = wb["Validation Report"]
            self.assertEqual(ws_validation["B2"].value, "PASSED")
            self.assertEqual(ws_validation["B3"].value, 0)
            wb.close()

    def test_generate_error_report(self):
        errors = ["Invalid room: CL01 GARAGE", "Unexpected Voltage: CL02"]

        with tempfile.TemporaryDirectory() as temp_folder:
            report_path = os.path.join(temp_folder, "test_errors.xlsx")
            generate_error_report(errors, report_path)

            self.assertTrue(os.path.exists(report_path))

            wb = load_workbook(report_path)
            self.assertEqual(wb.sheetnames, ["Validation Report"])

            ws = wb["Validation Report"]
            self.assertEqual(ws["B2"].value, "FAILED")
            self.assertEqual(ws["B3"].value, 2)
            self.assertEqual(ws["B4"].value, "Invalid room: CL01 GARAGE")
            self.assertEqual(ws["B5"].value, "Unexpected Voltage: CL02")
            wb.close()


if __name__ == "__main__":
    unittest.main()
