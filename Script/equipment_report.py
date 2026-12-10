import csv
import math
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

def read_equipment(filename):
    equipment_list=[]
    required_keys = {"EQUIPMENT_ID","TYPE","ROOM","POWER_W","VOLTAGE_V"}
    with open(filename,"r",newline="",encoding="utf-8-sig") as file:
        reader = csv.DictReader(file)
        if not reader.fieldnames:
            raise ValueError( "CSV header is empty")
        for key in required_keys:
            if key not in reader.fieldnames:
                raise ValueError(f"Missing CSV column: {key}") 
        for row in reader:
            for key in required_keys:
                row[key]=(row[key] or "").strip()
            equipment_list.append(row)
    if not equipment_list:
        raise ValueError("CSV contains no equipment records")
    return equipment_list

def validate_equipment(data):
    errors=[]
    seen_ids=set()
    valid_types={"CEILING_LIGHT","WALL_LIGHT","SINGLE_SOCKET","DOUBLE_SOCKET","LIGHT_SWITCH","TWO_WAY_SWITCH","EXHAUST_FAN","DISTRIBUTION_BOARD"}
    valid_rooms={"LIVING_ROOM","BEDROOM","KITCHEN","BATHROOM","ENTRANCE"}
    na_valid_types={"SINGLE_SOCKET","DOUBLE_SOCKET","LIGHT_SWITCH","TWO_WAY_SWITCH","DISTRIBUTION_BOARD"}
    for item in data:
        equipment_id=item["EQUIPMENT_ID"]
        equipment_type=item["TYPE"]
        room=item["ROOM"]
        power=item["POWER_W"]
        voltage=item["VOLTAGE_V"]
        if not equipment_id:
            errors.append(f"EQUIPMENT_ID is missing: {equipment_type} {room}")
        elif equipment_id in seen_ids:
            errors.append(f"Duplicate equipment_id: {equipment_id}")
        else:
            seen_ids.add(equipment_id)
        if equipment_type not in valid_types:
            errors.append(f"Invalid equipment_type: {equipment_id} {equipment_type}") 
        if room not in valid_rooms:
            errors.append(f"Invalid room: {equipment_id} {room}")
        if power == "N/A":
            if equipment_type not in na_valid_types:
                errors.append(f"Power rating is required: {equipment_id}")
        else:
            try:
                power_value=float(power)
                if not math.isfinite(power_value) or power_value<=0:
                    errors.append(f"Invalid power rating: {equipment_id} {power}")
            except (ValueError, TypeError):
                errors.append(f"Invalid power value: {equipment_id} {power}")
        try:
            voltage_value=float(voltage)
            if voltage_value!=230:
                errors.append(f"Unexpected Voltage: {equipment_id}")
        except (ValueError,TypeError):
            errors.append(f"Invalid voltage value: {equipment_id} {voltage}")
    return errors

def sort_equipment(records):
    sorted_data=sorted(records,key=lambda equipment:equipment["EQUIPMENT_ID"])
    return sorted_data 

def count_by_type(records):
    counts={}
    for equipment in records:
        equipment_type=equipment["TYPE"]
        if equipment_type in counts:
            counts[equipment_type]=counts[equipment_type] + 1
        else:
            counts[equipment_type]=1
    return counts

def count_by_room(records):
    room_counts={}
    for equipment in records:
        room=equipment["ROOM"]
        if room in room_counts:
            room_counts[room]=room_counts[room] + 1
        else:
            room_counts[room]=1
    return room_counts

def calculate_power(records):
    total_power=0
    for equipment in records:
        power=equipment["POWER_W"]
        if power != "N/A":
            total_power=total_power+float(power)
    return total_power

def create_summary(records):
    summary={"TOTAL_EQUIPMENT": len(records),
            "TYPE_COUNTS":count_by_type(records),
            "ROOM_COUNTS":count_by_room(records),
            "TOTAL_POWER_W":calculate_power(records)} 
    return summary

def format_worksheet(ws):
    ws.sheet_view.showGridLines=False
    ws.freeze_panes="A2"
    if ws.title in ["Equipment Schedule","Quantity by Type","Quantity by Room"]:
        ws.auto_filter.ref=ws.dimensions
    for cell in ws[1]:
        cell.font=Font(bold=True,color="FFFFFF")
        cell.fill=PatternFill(fill_type="solid",fgColor="1F4E78")
        cell.alignment=Alignment(horizontal="center")
    for column in ws.columns:
        max_length=0
        column_letter=column[0].column_letter
        for cell in column:
            if cell.value is not None:
                length=len(str(cell.value))
                if length>max_length:
                    max_length=length
        ws.column_dimensions[column_letter].width=max_length+8
    thin_side=Side(style="thin", color="808080")
    cell_border=Border(left=thin_side,right=thin_side,top=thin_side,bottom=thin_side)
    for row in ws.iter_rows():
        for cell in row:
            cell.border=cell_border
            cell.alignment=Alignment(horizontal="center",vertical="center")

def add_validation_sheet(wb,errors):
    ws_validation = wb.create_sheet(title="Validation Report")
    ws_validation.append(["DESCRIPTION","RESULT"])
    if not errors:
        ws_validation.append(["Validation Status","PASSED"])
        ws_validation.append(["Total Errors",0])
    else:
        ws_validation.append(["Validation Status","FAILED"])
        ws_validation.append(["Total Errors",len(errors)])
        for error in errors:
            ws_validation.append(["Errors",error])

def generate_excel(records,summary,errors,filename):
    wb=Workbook()
    ws=wb.active
    ws.title="Equipment Schedule"
    ws.append(["EQUIPMENT_ID","TYPE","ROOM","POWER_W","VOLTAGE_V"])
    for equipment in records:
        power=equipment["POWER_W"]
        if power !="N/A":
            power=float(power)
        ws.append([equipment["EQUIPMENT_ID"],equipment["TYPE"],equipment["ROOM"],power,float(equipment["VOLTAGE_V"])])
    ws_type = wb.create_sheet(title="Quantity by Type")
    ws_type.append(["EQUIPMENT_TYPE","QUANTITY"])
    type_counts=summary["TYPE_COUNTS"]
    for equipment_type,quantity in type_counts.items():
        ws_type.append([equipment_type,quantity])
    ws_room = wb.create_sheet(title="Quantity by Room")
    ws_room.append(["ROOM","QUANTITY"])
    room_counts=summary["ROOM_COUNTS"]
    for room,quantity in room_counts.items():
        ws_room.append([room,quantity])
    ws_summary = wb.create_sheet(title="Summary",index=0)
    ws_summary.append(["DESCRIPTION","VALUE"])
    ws_summary.append(["Total Equipment",summary["TOTAL_EQUIPMENT"]])
    ws_summary.append(["Equipment Types",len(summary["TYPE_COUNTS"])])
    ws_summary.append(["Room Categories",len(summary["ROOM_COUNTS"])])
    ws_summary.append(["Total Specified Power(W)",summary["TOTAL_POWER_W"]])
    add_validation_sheet(wb,errors)
    for worksheet in wb.worksheets:
        format_worksheet(worksheet)
    wb.save(filename)

def generate_error_report(errors,filename):
    wb=Workbook()
    wb.remove(wb.active)
    add_validation_sheet(wb,errors)
    for worksheet in wb.worksheets:
        format_worksheet(worksheet)
    wb.save(filename)                           

def main():
    try:
        data = read_equipment("equipment.csv")
        validation_errors = validate_equipment(data)
        if not validation_errors:
            print("All equipment records are valid")
            sorted_data=sort_equipment(data)
            report_summary=create_summary(sorted_data)
            generate_excel(sorted_data,report_summary,validation_errors,"Electrical_Equipment_Report.xlsx")
            print("Excel report generated successfully")
        else:
            generate_error_report(validation_errors,"Electrical Validation Errors.xlsx")
            print("Validation error report generated successfully")
    except FileNotFoundError as e:
        print(f"File not found: {e}")
    except PermissionError as e:
        print(f"File access denied: {e}")
        print("Check whether the file is open in Excel.")
    except ValueError as e:
        print(f"Data error: {e}")
if __name__ == "__main__":
    main()    
        