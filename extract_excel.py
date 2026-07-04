import openpyxl
import sys
import io

# Force UTF-8 output
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

wb = openpyxl.load_workbook(r'c:\Users\mdval\Downloads\purlin\Z-Purlin_Excel.xlsx', data_only=False)

output = []

output.append(f"Sheet names: {wb.sheetnames}")
output.append(f"Number of sheets: {len(wb.sheetnames)}")
output.append("")

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    output.append(f"=== SHEET: '{sheet_name}' ===")
    output.append(f"  Dimensions: {ws.dimensions}")
    output.append(f"  Max row: {ws.max_row}, Max col: {ws.max_column}")
    
    if ws.merged_cells.ranges:
        output.append(f"  Merged cells: {[str(r) for r in ws.merged_cells.ranges]}")
    
    output.append("")
    
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            if cell.value is not None:
                cell_info = f"  {cell.coordinate}: "
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    cell_info += f"FORMULA: {cell.value}"
                else:
                    cell_info += f"VALUE: {repr(cell.value)}"
                
                font = cell.font
                fill = cell.fill
                if font.bold:
                    cell_info += " [BOLD]"
                try:
                    if fill.start_color and fill.start_color.rgb and str(fill.start_color.rgb) not in ('00000000', '0'):
                        cell_info += f" [FILL:{fill.start_color.rgb}]"
                except:
                    pass
                if cell.number_format and cell.number_format != 'General':
                    cell_info += f" [FMT:{cell.number_format}]"
                
                output.append(cell_info)

wb.close()

with open(r'c:\Users\mdval\Downloads\purlin\excel_dump.txt', 'w', encoding='utf-8') as f:
    f.write('\n'.join(output))

print(f"Done. Wrote {len(output)} lines.")
