# generate_excel.py
import os
import random
from datetime import datetime, timedelta

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl is not installed. Installing it now...")
    import subprocess
    subprocess.check_call(["pip", "install", "openpyxl"])
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

def generate_dashboard():
    wb = openpyxl.Workbook()
    
    # ----------------------------------------------------
    # Sheet 1: Raw_Data
    # ----------------------------------------------------
    ws_data = wb.active
    ws_data.title = "Raw_Data"
    ws_data.views.sheetView[0].showGridLines = True
    
    headers = [
        "Delivery_ID", "Date", "City_Hub", "Courier_ID", 
        "Vehicle_Type", "Distance_km", "Delivery_Time_mins", 
        "SLA_Met", "Cost_INR", "Customer_Rating"
    ]
    
    ws_data.append(headers)
    
    hubs = ["Delhi", "Mumbai", "Bangalore", "Hyderabad"]
    vehicles = ["Two-Wheeler", "Three-Wheeler", "EV"]
    
    # Generate 1000 rows of mock data
    start_date = datetime(2026, 7, 1)
    random.seed(42)  # For reproducible mock data
    
    for i in range(1, 1001):
        del_id = f"DEL-{1000 + i}"
        date_str = (start_date + timedelta(days=random.randint(0, 14), hours=random.randint(8, 22))).strftime("%Y-%m-%d %H:%M")
        hub = random.choice(hubs)
        courier = f"C-{random.randint(100, 250)}"
        vehicle = random.choice(vehicles)
        distance = round(random.uniform(1.2, 11.5), 2)
        
        # Delivery time depends slightly on distance and vehicle type
        base_time = 12 + int(distance * 4)
        if vehicle == "EV":
            base_time -= 2
        elif vehicle == "Three-Wheeler":
            base_time += 5
        time_mins = max(10, base_time + random.randint(-5, 12))
        
        # Cost depends on distance
        cost = round(80.0 + (distance * 12.5) + random.uniform(-10, 15), 2)
        rating = random.choices([5, 4, 3, 2, 1], weights=[60, 25, 10, 3, 2])[0]
        
        # Row index in Excel will be i + 1
        row_idx = i + 1
        
        # SLA formula: If delivery time <= 35 minutes, then 1 (SLA Met), else 0
        sla_formula = f'=IF(G{row_idx}<=35, 1, 0)'
        
        ws_data.append([
            del_id, date_str, hub, courier, vehicle, 
            distance, time_mins, sla_formula, cost, rating
        ])
        
    # Style Raw Data Headers
    header_fill = PatternFill(start_color="333333", end_color="333333", fill_type="solid")
    header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    for col in range(1, 11):
        cell = ws_data.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        
    # Auto-adjust raw data column widths
    for col in ws_data.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_data.column_dimensions[col_letter].width = max(max_len + 3, 12)
        
    # ----------------------------------------------------
    # Sheet 2: KPI_Dashboard
    # ----------------------------------------------------
    ws_dash = wb.create_sheet(title="KPI_Dashboard", index=0)
    ws_dash.views.sheetView[0].showGridLines = True
    
    # Global fonts and colors (Classic Sleek Navy Theme)
    font_title = Font(name="Segoe UI", size=18, bold=True, color="1B365D")
    font_section = Font(name="Segoe UI", size=13, bold=True, color="1B365D")
    font_header = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    font_body = Font(name="Segoe UI", size=11, color="333333")
    font_body_bold = Font(name="Segoe UI", size=11, bold=True, color="333333")
    font_card_val = Font(name="Segoe UI", size=20, bold=True, color="1B365D")
    font_card_lbl = Font(name="Segoe UI", size=9, bold=True, color="555555")
    
    fill_navy = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    fill_light_navy = PatternFill(start_color="F2F4F7", end_color="F2F4F7", fill_type="solid")
    fill_card = PatternFill(start_color="E6EDF5", end_color="E6EDF5", fill_type="solid")
    
    thin_border = Border(
        left=Side(style='thin', color='D3D3D3'),
        right=Side(style='thin', color='D3D3D3'),
        top=Side(style='thin', color='D3D3D3'),
        bottom=Side(style='thin', color='D3D3D3')
    )
    
    # Title Block
    ws_dash['A1'] = "Operations & SLA Performance Dashboard"
    ws_dash['A1'].font = font_title
    ws_dash.row_dimensions[1].height = 30
    
    # Subtitle
    ws_dash['A2'] = "Automated Executive Reporting • Data Source: Raw_Data (1,000 Deliveries)"
    ws_dash['A2'].font = Font(name="Segoe UI", size=10, italic=True, color="555555")
    
    # --- SECTION 1: KEY PERFORMANCE INDICATORS (KPI CARDS) ---
    ws_dash['A4'] = "KEY PERFORMANCE METRICS"
    ws_dash['A4'].font = font_section
    
    # KPI Card 1: Total Volume
    ws_dash.merge_cells("A5:B5")
    ws_dash.merge_cells("A6:B6")
    ws_dash['A5'] = "=COUNTA(Raw_Data!A2:A1001)"
    ws_dash['A6'] = "TOTAL DELIVERIES"
    
    # KPI Card 2: SLA Success
    ws_dash.merge_cells("C5:D5")
    ws_dash.merge_cells("C6:D6")
    ws_dash['C5'] = "=AVERAGE(Raw_Data!H2:H1001)"
    ws_dash['C6'] = "SLA COMPLIANCE RATE"
    
    # KPI Card 3: Avg Time
    ws_dash.merge_cells("E5:F5")
    ws_dash.merge_cells("E6:F6")
    ws_dash['E5'] = "=AVERAGE(Raw_Data!G2:G1001)"
    ws_dash['E6'] = "AVG DELIVERY TIME (MIN)"
    
    # KPI Card 4: Avg Rating
    ws_dash.merge_cells("G5:H5")
    ws_dash.merge_cells("G6:H6")
    ws_dash['G5'] = "=AVERAGE(Raw_Data!J2:J1001)"
    ws_dash['G6'] = "AVG CUSTOMER RATING"
    
    # Style KPI Cards
    card_cols = [("A", "B"), ("C", "D"), ("E", "F"), ("G", "H")]
    for cols in card_cols:
        col_start, col_end = cols
        for row in [5, 6]:
            for c in range(ord(col_start) - ord('A') + 1, ord(col_end) - ord('A') + 2):
                cell = ws_dash.cell(row=row, column=c)
                cell.fill = fill_card
                cell.border = thin_border
                
        val_cell = ws_dash[f"{col_start}5"]
        val_cell.font = font_card_val
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        
        lbl_cell = ws_dash[f"{col_start}6"]
        lbl_cell.font = font_card_lbl
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")
        
    ws_dash['A5'].number_format = '#,##0'
    ws_dash['C5'].number_format = '0.0%'
    ws_dash['E5'].number_format = '0.0'
    ws_dash['G5'].number_format = '0.00'
    
    ws_dash.row_dimensions[5].height = 28
    ws_dash.row_dimensions[6].height = 18
    
    # --- SECTION 2: REGIONAL HUB BREAKDOWN ---
    ws_dash['A9'] = "REGIONAL PERFORMANCE ANALYSIS"
    ws_dash['A9'].font = font_section
    
    tbl_headers = ["City Hub", "Total Bookings", "Avg Distance (km)", "Avg Delivery Time", "SLA Compliance", "Avg Rating"]
    for col_idx, h_text in enumerate(tbl_headers, start=1):
        cell = ws_dash.cell(row=10, column=col_idx)
        cell.value = h_text
        cell.font = font_header
        cell.fill = fill_navy
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
        
    ws_dash.row_dimensions[10].height = 24
    
    # Hub rows
    hub_list = ["Delhi", "Mumbai", "Bangalore", "Hyderabad"]
    for idx, hub in enumerate(hub_list):
        row_num = 11 + idx
        ws_dash.cell(row=row_num, column=1, value=hub).font = font_body_bold
        ws_dash.cell(row=row_num, column=1).border = thin_border
        
        # Formulas referencing raw data
        ws_dash.cell(row=row_num, column=2, value=f'=COUNTIF(Raw_Data!C$2:C$1001, A{row_num})') # COUNTIF
        ws_dash.cell(row=row_num, column=3, value=f'=AVERAGEIF(Raw_Data!C$2:C$1001, A{row_num}, Raw_Data!F$2:F$1001)') # AVERAGEIF
        ws_dash.cell(row=row_num, column=4, value=f'=AVERAGEIF(Raw_Data!C$2:C$1001, A{row_num}, Raw_Data!G$2:G$1001)') # AVERAGEIF
        ws_dash.cell(row=row_num, column=5, value=f'=AVERAGEIF(Raw_Data!C$2:C$1001, A{row_num}, Raw_Data!H$2:H$1001)') # AVERAGEIF
        ws_dash.cell(row=row_num, column=6, value=f'=AVERAGEIF(Raw_Data!C$2:C$1001, A{row_num}, Raw_Data!J$2:J$1001)') # AVERAGEIF
        
        # Alignments & Number Formats
        for col_idx in range(2, 7):
            c_cell = ws_dash.cell(row=row_num, column=col_idx)
            c_cell.font = font_body
            c_cell.border = thin_border
            c_cell.alignment = Alignment(horizontal="right" if col_idx < 6 else "center")
            
        ws_dash.cell(row=row_num, column=2).number_format = '#,##0'
        ws_dash.cell(row=row_num, column=3).number_format = '0.00'
        ws_dash.cell(row=row_num, column=4).number_format = '0.0'
        ws_dash.cell(row=row_num, column=5).number_format = '0.0%'
        ws_dash.cell(row=row_num, column=6).number_format = '0.00'
        
        ws_dash.row_dimensions[row_num].height = 20
        
    # Grand Total Row
    total_row = 15
    ws_dash.cell(row=total_row, column=1, value="Grand Total").font = font_body_bold
    ws_dash.cell(row=total_row, column=1).fill = fill_light_navy
    ws_dash.cell(row=total_row, column=1).border = thin_border
    
    ws_dash.cell(row=total_row, column=2, value="=SUM(B11:B14)") # SUM
    ws_dash.cell(row=total_row, column=3, value="=AVERAGE(C11:C14)")
    ws_dash.cell(row=total_row, column=4, value="=AVERAGE(D11:D14)")
    ws_dash.cell(row=total_row, column=5, value="=AVERAGE(E11:E14)")
    ws_dash.cell(row=total_row, column=6, value="=AVERAGE(F11:F14)")
    
    for col_idx in range(2, 7):
        t_cell = ws_dash.cell(row=total_row, column=col_idx)
        t_cell.font = font_body_bold
        t_cell.fill = fill_light_navy
        t_cell.border = thin_border
        t_cell.alignment = Alignment(horizontal="right" if col_idx < 6 else "center")
        
    ws_dash.cell(row=total_row, column=2).number_format = '#,##0'
    ws_dash.cell(row=total_row, column=3).number_format = '0.00'
    ws_dash.cell(row=total_row, column=4).number_format = '0.0'
    ws_dash.cell(row=total_row, column=5).number_format = '0.0%'
    ws_dash.cell(row=total_row, column=6).number_format = '0.00'
    
    ws_dash.row_dimensions[total_row].height = 22
    
    # Adjust widths of dashboard sheets
    for col in ws_dash.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_dash.column_dimensions[col_letter].width = max(max_len + 3, 16)
        
    output_file = os.path.join(os.path.dirname(__file__), "operations_dashboard.xlsx")
    wb.save(output_file)
    print(f"Excel Dashboard created successfully at: {output_file}")

if __name__ == "__main__":
    generate_dashboard()
