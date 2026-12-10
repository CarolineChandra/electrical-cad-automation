# Automated Electrical Equipment Extraction and Reporting

A personal CAD automation project combining my background in CAD drafting and electronics engineering with practical AutoLISP and Python development.

The project demonstrates how structured electrical equipment data can be extracted from an AutoCAD drawing, validated and converted into Excel reports, reducing the need for manual quantity takeoff and data entry.

## Demonstration Drawing

A residential floor plan with 25 electrical equipment blocks across eight equipment types and five room categories.

![Electrical floor plan](Screenshots/electrical_plan.png)

## Workflow

```text
AutoCAD drawing → AutoLISP → CSV → Python → Excel report
```

- **AutoCAD:** Create electrical blocks with standardised equipment attributes.
- **AutoLISP:** Count blocks, extract attributes by layer and export CSV data with export counts, CSV escaping and backup recovery.
- **Python:** Validate required fields, unique IDs, equipment types, rooms, power and voltage; sort records and calculate quantities and specified power.
- **openpyxl:** Generate formatted Excel worksheets for the equipment schedule, quantities by type and room, summary and validation results.

### Equipment Attributes

| Attribute | Example |
|---|---|
| `EQUIPMENT_ID` | CL01 |
| `TYPE` | CEILING_LIGHT |
| `ROOM` | LIVING_ROOM |
| `POWER_W` | 15 |
| `VOLTAGE_V` | 230 |

`N/A` is permitted for power ratings of specified equipment types, such as sockets and switches.

![Equipment attributes](Screenshots/block_attributes.png)

## Results

| Metric | Result |
|---|---:|
| Blocks exported | 25 of 25 |
| Blocks skipped | 0 |
| Equipment types | 8 |
| Room categories | 5 |
| Total specified power | 150 W |
| Excel worksheets | 5 |
| Python automated tests passed | 16/16 |

![Excel summary](Screenshots/excel_summary.png)

[View equipment schedule](Screenshots/equipment_schedule.png) · [View AutoCAD export output](Screenshots/autocad_export.png)

## Repository Structure

| Path | Contents |
|---|---|
| `Drawing/` | Electrical demonstration drawing |
| `Script/count-equipment.lsp` | AutoLISP extraction and export commands |
| `Script/equipment_report.py` | Python validation and reporting |
| `Script/test_equipment_report.py` | Automated tests |
| `Script/equipment.csv` | Sample equipment data |
| `Screenshots/` | Drawing, output and testing screenshots |
| `Report/` | Sample generated Excel report |
| `requirements.txt` | Python dependency |
| `.gitignore` | Rules for excluding temporary and local files |

## Running the Project

### Python Reporting Using Sample Data

Python 3 and the `openpyxl` dependency are required. The commands below use the Windows Python launcher (`py`). AutoCAD is not needed for this option.

From the main project directory, run the following PowerShell commands:

```powershell
py -m pip install -r requirements.txt
cd Script
py equipment_report.py
```

The program reads the sample `equipment.csv` in the Script directory and generates `Electrical_Equipment_Report.xlsx` in the same folder if validation passes.

If validation fails, it generates a separate validation error workbook instead of updating the successful report. Always check the latest validation result.

Excel or a compatible spreadsheet application can be used to view the output.

### Exporting from AutoCAD

1. Open and save the demonstration drawing in AutoCAD with AutoLISP support.
2. Use `APPLOAD` to load `Script/count-equipment.lsp`.
3. Run `EXPORTCSV` and check the exported and skipped counts.
4. Copy the generated `equipment.csv` from the drawing folder into Script.
5. Run the Python reporting command above from Script.

Close any open CSV and Excel report before running the relevant export or reporting command.

### AutoLISP Commands

| Command | Purpose |
|---|---|
| `COUNTALL` | Count equipment by layer |
| `SHOWATTR` | Display selected block attributes |
| `SHOWALL` | Display electrical equipment attributes |
| `EXPORTCSV` | Export equipment data to CSV |

## Testing

The 16 Python tests cover CSV reading, validation, sorting, quantity and power calculations, and Excel report generation.

Run from the Script directory:

```powershell
py -m unittest test_equipment_report -v
```

**Result:** All 16 tests passed.

[View passing test results](Screenshots/unit_tests.png)

Manual AutoCAD tests covered attribute extraction, comma and quotation mark escaping, CSV creation and replacement, existing backup protection, locked files, interruption during row writing and skipped-block counts.

The complete reporting workflow was also tested with the demonstration drawing.

## AI-Assisted Development

Claude Code was used for code review, unit test generation and targeted improvements to CSV escaping, export recovery and error handling.

I reviewed the proposed changes before applying them and tested the implemented workflow in AutoCAD and Python.

AI is not required to run the project.

## Scope and Limitations

- Validation rules are specific to the demonstration drawing; equipment ID naming formats are not enforced.
- The 150 W result is the sum of specified power ratings, not a building electrical load calculation.
- The drawing is not intended for installation or compliance assessment.
- File replacement is not atomic; rare failures during replacement or restoration were reviewed but not runtime-tested and may require manual recovery from a backup.
- A previous successful report remains on disk after failed validation.