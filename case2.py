from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font, Alignment

import tkinter as tk
from tkinter import messagebox,filedialog

def table_to_dict(ws):
    cont = {}
    ws1 = wb['Valores_orientadores']

    for row in ws1.iter_rows(min_row=2, values_only=True):
        cont[row[0]] = []

    for row in ws.iter_rows(min_row=8, values_only=True):
        while True:
            for i in range(len(row)):
                if row[i] in('C', 'NC'):
                    if row[i - 1] is not None:
                        controle = row[i - 2]
                        controle2 = row[i - 1]
                        cont[row[i - 2]] = {row[i - 1] : [row[i + 1], row[i + 2]]} # row[i], -> I removed this because I think it'll not be necessary
                    elif row[i - 1] is None:
                        cont[controle][controle2].extend([row[i + 1], row[i + 2]]) # row[i], -> I removed this because I think it'll not be necessary
            break

    return cont

def generating_excel_table(table, path):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Avaliação de Risco'

    columns = ['CAS', 'Substâncias Químicas de Interesse', 'Efeito', 'Concentração de solubilidade',
               None, 'VOR', 'Ambientes Abertos (mg/L)', None, 'Ambientes Fechados (mg/L)']
    file_name = 'Teste.xlsx'

    # Header
    for i in range(1, len(columns) + 1):
        ws[f"{get_column_letter(i)}1"] = columns[i - 1]

    cas_table = list(table.keys())

    # Columns A - D
    for i in range(1, len(columns) + 1):
        control = columns[i - 1]
        row = 2

        if control == 'CAS':
            for j in range(1, len(table.keys()) + 1):
                ws[f"{get_column_letter(i)}{row}"] = cas_table[j-1]
                row += 2
            # control == cas_table[i]

        elif control == 'Substâncias Químicas de Interesse':
            row = 2
            for sub_dict in table.values():
                for nome in sub_dict.keys():
                    for j in range(1, len(table.keys())):
                        ws[f"{get_column_letter(i)}{row}"] = nome
                        row  += 2
                        break

        elif control == 'Efeito':
            for value in range(2, (len(table.keys()) * 2) + 2):
                if value % 2 == 0:
                    ws[f"C{value}"] = 'C'
                else:
                    ws[f"C{value}"] = 'NC'

        elif control == 'Concentração de solubilidade':
            number = 2
            for value in range(1, len(table.keys()) + 1):
                ws[f"D{number}"] = 500
                number+=2

        control == cas_table[i]

    # Column E - F.
    wb1 = load_workbook(path)
    ws1 = wb1['Valores_orientadores']

    i = 2
    for row in ws1.iter_rows(min_row=2, values_only=True):
        ws[f"F{i}"] = row[2]
        i += 2

    # I need to add this AT THE END [IMPORTANT!] -> E1
    i = 2
    for row in ws1.iter_rows(min_row=2, values_only=True):
        ws[f"E{i}"] = row[3]
        i+=2

    # Columns G - J

    # Columns G and I
    row = 2
    gray_fill = PatternFill(start_color='D9D9D9', fill_type='solid')
    for row_key in table.values():
        for value in row_key.values():
            # Values for open areas
            value_C_A = value[0]
            value_NC_A = value[1]

            # Values for closed areas
            value_C_F = value[2]
            value_NC_F = value[3]

            # Adding the values inside the respective columns
            ws[f"G{row}"] = value[0]
            ws[f"G{row+1}"] = value[1]
            ws[f"I{row}"] = value[2]
            ws[f"I{row + 1}"] = value[3]

            # Verifying which one is bigger and addin inside the respective columns
            if value_C_A < value_NC_A:
                ws[f"H{row}"] = value_C_A

            else:
                ws[f"H{row}"] = value_NC_A

            if value_C_F < value_NC_F:
                ws[f"J{row}"] = value_C_F

            else:
                ws[f"J{row}"] = value_NC_F


            # Filling the background color to gray if the value is bigger than the 'Concentração de Solubilidade' value (500).
            if ws[f"H{row}"].value == '-':
                pass

            else:
                if ws[f"H{row}"].value > ws[f"D{row}"].value:
                    ws[f"H{row}"].fill = gray_fill

            if ws[f"J{row}"].value == '-':
                pass

            else:
                if ws[f"J{row}"].value > ws[f"D{row}"].value:
                    ws[f"J{row}"].fill = gray_fill

        row+=2

    # Columns H - J
    row = 2
    red_value_color = Font(color="E26B0A")
    for i in range(len(table.keys())):
        ws[f"E{row}"].font = red_value_color

        # Coloring the font and adding VOR to the value to be considered if the value is lower than VOR
        if ws[f"H{row}"].value == '-':
            pass

        else:
            if ws[f"E{row}"].value > ws[f"H{row}"].value:
                ws[f"H{row}"] = ws[f"E{row}"].value
                ws[f"H{row}"].font = red_value_color

        if ws[f"J{row}"].value == '-':
            pass

        else:
            if ws[f"E{row}"].value > ws[f"J{row}"].value:
                ws[f"J{row}"] = ws[f"E{row}"].value
                ws[f"J{row}"].font = red_value_color

        row+=2


    wb.save(file_name)

    return wb, ws, columns

def formating_table(dict, tuple):
    wb = tuple[0]
    ws = tuple[1]
    column_size = len(tuple[2])
    file_name = 'Teste.xlsx'

    # Moving the table 5 rows bellow
    full_table_range = ws.dimensions
    ws.move_range(full_table_range, rows=4)

    # Moving first half of the headers back to the first line
    first_half_headers = 'A5:F5'
    ws.move_range(first_half_headers, rows=-4)

    # Adding the rest of the header's info and initial merges
    ws['G1'] = 'ÁGUA SUBTERRANEA - TRABALHADOR COMERCIAL E INDUSTRIAL'
    ws['G2'] = 'UE-01a_Raso'
    ws['G3'] = 'Vias de exposição:'
    ws['G4'] = 'Inalação'

    # Columns G - J
    current_column = 7
    for i in range(1, 5):
        ws.merge_cells(f"{get_column_letter(current_column)}{i}:{get_column_letter(current_column + 3)}{i}")

    # Merging A - F
    current_column = 1
    for i in range(1, 6):
        if i == 5:
            ws.move_range('F1:F1', cols=-1)
            ws.merge_cells(f"{get_column_letter(current_column)}1:{get_column_letter(current_column+1)}5")

        else:
            ws.merge_cells(f"{get_column_letter(current_column)}1:{get_column_letter(current_column)}5")
            current_column+=1

    # Aligning the content (center-center)
    center_alignment = Alignment(horizontal='center', vertical='center')

    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = center_alignment


    # Merging cells
    row = 6
    for i in range(1, column_size + 2):
        if get_column_letter(i) in ('C', 'G', 'I'):
            pass
        else:
            for j in range(len(dict.keys())):
                ws.merge_cells(f"{get_column_letter(i)}{row}:{get_column_letter(i)}{row+1}")
                row+=2

            row = 6

    # Adjusting the width of the columns
    dims = {}
    for row in ws.rows:
        for cell in row:
            if cell.value:
                dims[cell.column] = max((dims.get(cell.column, 0), len(str(cell.value))))
    for col, value in dims.items():
        if col == 5:
            ws.column_dimensions[get_column_letter(col)].width = value + 3

        else:
            ws.column_dimensions[get_column_letter(col)].width = value

    # Removing the grid lines
    ws.sheet_view.showGridLines = False

    # Adding the Yellow background to G3
    yellow = PatternFill(start_color='FFEE8C', fill_type='solid')
    ws['G3'].fill = yellow

    wb.save(file_name)

def select_excel_file():
    root = tk.Tk()
    root.withdraw()

    file_path = filedialog.askopenfilename(
        title="Select your Excel file",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )

    if file_path:
        return file_path
    else:
        print("No file selected.")
        return None


if __name__ == '__main__':
    path = select_excel_file()

    wb = load_workbook(path)
    ws = wb['Avaliacao_Risco_Case']

    table_to_dict = table_to_dict(ws)
    generating_excel_table = generating_excel_table(table_to_dict, path)
    formating_table(table_to_dict, generating_excel_table)
