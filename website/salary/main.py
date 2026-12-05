from flask import Flask, render_template, request, send_file, make_response
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Alignment, PatternFill, Border, Side, Font
from string import ascii_uppercase
import os
import xlsxwriter

def prog(app):
    # taking master file input
    input_master_file = request.files["attendanceSheet"]
    
    # getting sheet names
    sheet_names = pd.ExcelFile(input_master_file).sheet_names

    # master sheet name
    master_sheet_name = sheet_names[0]

    # rest of the sheets name
    salary_sheets_name = sheet_names[1:]

    # epf sheet name
    epf_sheet_name = sheet_names[-1]

    # reading master sheet data
    master_data = pd.read_excel(input_master_file, sheet_name=master_sheet_name,converters={'BANK ACCOUNT NO':str})

    # droping serial no. column
    master_data.drop(columns=['SL NO'],inplace=True)

    # extracting month name and year
    data_date = pd.read_excel(input_master_file ,sheet_name=salary_sheets_name[1])['Unnamed: 0'][0]
    data_date = pd.to_datetime(data_date)

    month_name = data_date.month_name()
    year = data_date.year

    # reading other sheets data and combining all data
    main_data = pd.DataFrame()

    for sheet in range(len(salary_sheets_name)):
        sheet_data = pd.read_excel(input_master_file,sheet_name=salary_sheets_name[sheet] ,skiprows=3)

       # taking required data only
        sheet_data = sheet_data.loc[:,[4,'Unnamed: 36','Unnamed: 37','Unnamed: 38','Unnamed: 39','Unnamed: 40']]

        # renaming column names
        sheet_data.rename(
            columns={
                4:'EMP ID',
                'Unnamed: 36': 'DAYS IN MONTH',
                'Unnamed: 37': 'PRESENT DAYS',
                'Unnamed: 38': 'ABSENT /LEAVES',
                'Unnamed: 39': 'SUNDAY/ EXTRA LEAVES',
                'Unnamed: 40': 'DAYS FOR SALARY'
                },inplace=True)

        # taking only those rows where EMP ID is available 
        sheet_data = sheet_data[~sheet_data['EMP ID'].isna()]

        # merging master and other sheet data
        sheet_data = pd.merge(sheet_data,master_data, on='EMP ID', how='left')
        # calculating salary column
        sheet_data['SALARY TO PAID'] = (sheet_data['SALARY ']/sheet_data['DAYS IN MONTH'])*sheet_data['DAYS FOR SALARY']

        # changing index numbers
        sheet_data.index+=1

        # adding the column from where this data came from and EPF label
        # sheet_data.loc[sheet_data['SALARY '] <= 15000, 'SHEET NAME'] = epf_sheet_name
        # sheet_data['SHEET NAME'] = salary_sheets_name[sheet]
        # First, set the default value for the 'SHEET NAME' column
        sheet_data['SHEET NAME'] = salary_sheets_name[sheet]

        # Then, use boolean indexing to set 'SHEET NAME' to epf_sheet_name where the conditions are met
        condition = (sheet_data['SALARY '] <= 15000) & (sheet_data['EPF (Y/N)'].str.lower() == 'y')
        sheet_data.loc[condition, 'SHEET NAME'] = epf_sheet_name
        
        # combining all data into single dataframe
        main_data = pd.concat([main_data, sheet_data], ignore_index=False)

    export_data = pd.DataFrame()

    export_data['Department'] = main_data['SHEET NAME']
    # sl_no= main_data.index.tolist() # getting list of serial numbers
    export_data['Group S.No.'] = np.nan

    # main_data = main_data.reset_index(drop=False)

    export_data['NAME'] = main_data['EMPLOYEE NAME']
    export_data['EMP.ID'] = main_data['EMP ID']
    export_data['DESIG'] = main_data['DESIGNATION']
    export_data['SALARY'] = main_data['SALARY ']
    export_data['DAYS IN MONTH'] = main_data['DAYS IN MONTH']
    export_data['ABSENT/LEAVES'] = main_data['ABSENT /LEAVES']
    export_data['SUNDAY/EXTRA LEAVES'] = main_data['SUNDAY/ EXTRA LEAVES']
    export_data['DAYS FOR SALARY'] = np.nan
    export_data['TOTAL'] = np.nan
    export_data['BASIC 80%'] = np.nan
    export_data['HRA 20%'] = np.nan
    export_data['TOTAL SALARY'] = np.nan
    export_data['LESS PROF. TAX'] = np.nan

    # export_data = export_data.reset_index(drop=True)

    export_data['LESS TDS'] = main_data['TDS']
    salary_payable_for = 'SALARY PAYABLE FOR ' + str(month_name).upper() + " " + str(year)
    export_data[salary_payable_for] = np.nan
    export_data['DEDUCT EMP EPF'] = np.nan
    export_data['LESS ADVANCE'] = 0
    export_data['NET SALARY PAYABLE'] = np.nan
    export_data['EPF EMPLOYER CONTR.'] = np.nan
    export_data['ADM. CHARGES'] = np.nan
    export_data['TOTAL EPF PAYABLE'] = np.nan
    export_data['SALARY PAID'] = np.nan
    export_data['PAY STATUS'] = np.nan
    export_data['BALANCE SALARY'] = np.nan
    export_data['BANK A/C NUMBER'] = main_data['BANK ACCOUNT NO']
    export_data['AMOUNT'] = np.nan
    export_data['BENEFICIARY '] = export_data['NAME'] + " - " + main_data['SITE']

    export_data['IFSC CODE'] = main_data['IFSC CODE']
    export_data['BANK'] = main_data['BANK ']
    export_data['SHEET NO.'] = np.nan

    # Reseting Group S.No.
    unique_sheet_names = export_data['Department'].unique().tolist()

    for sheet in range(len(unique_sheet_names)):
        # total number of rows
        export_data.loc[(export_data['Department'] == unique_sheet_names[sheet]), 'Group S.No.'] = pd.RangeIndex(start=1, stop=export_data[export_data['Department'] == unique_sheet_names[sheet]].shape[0]+1, step=1)

    # Create an Excel workbook
    wb = Workbook()

    # Function to convert column index to Excel-style column letter (A, B, C, ..., AA, AB, AC, ...)
    def get_column_letter(index):
        quotient = index
        result = ''
        while quotient > 0:
            quotient, remainder = divmod(quotient - 1, 26)
            result = ascii_uppercase[remainder] + result
        return result

    # Function to write DataFrame to a sheet with auto-sum for numeric columns and formulas
    def write_to_sheet(wb, sheet_name, sheet_data, sheet_number):
        ws = wb.create_sheet(title=sheet_name)
        
        sheet_data['SHEET NO.'] = sheet_number  # Add sheet number to the DataFrame


        for r_idx, row in enumerate(dataframe_to_rows(sheet_data, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws.cell(row=r_idx, column=c_idx, value=value)
                cell.alignment = Alignment(wrap_text=True)
                # Make column headers bold
                if r_idx == 1:
                    cell.font = Font(bold=True)
                    cell.alignment = Alignment(horizontal='center')
                
        # Add formulas to the worksheet
        for row in range(2, len(sheet_data) + 2):
            ws[f'J{row}'] = f'=G{row}+I{row}-H{row}'  # days for salary
            ws[f'K{row}'] = f'=ROUND(J{row}*F{row}/G{row},0)'  # total
            ws[f'L{row}'] = f'=ROUND(K{row}*80%,0)'  # basic 80%
            ws[f'M{row}'] = f'=ROUND(K{row}*20%,0)'  # hra 20%
            ws[f'N{row}'] = f'=L{row}+M{row}'  # total salary
            ws[f'O{row}'] = f'=IF(N{row}>0,IF(F{row}>20000,200,0),0)'  # prof tax
            ws[f'Q{row}'] = f'=IF(N{row}>0,N{row}-P{row}-O{row},0)'  # salary payable
            ws[f'R{row}'] = f'=IF(F{row}<=15000,(ROUND(L{row}*12%,0)),0)'  # EPF DED FROM EMPLOYEE
            ws[f'T{row}'] = f'=Q{row}-R{row}-S{row}'  # net salary payable
            ws[f'U{row}'] = f'=R{row}'  # EPF EMPLOYER CONTRIBUTION
            ws[f'V{row}'] = f'=ROUND(U{row}*1/12,0)'  # ADM. CHARGES
            ws[f'W{row}'] = f'=R{row}+U{row}+V{row}'  # TOTAL EPE PAYABLE
            ws[f'Y{row}'] = f'=IF(T{row}>0,"PAY","")'  # Pay status
            ws[f'Z{row}'] = f'=IF(Y{row}="PAY",ROUND(T{row}-X{row},0),0)'  # balance salary
            ws[f'AB{row}'] = f'=Z{row}'  # balance salary

        # # Remove the last column ('Sheet No') for the sum row
        # sheet_data = sheet_data.drop(columns=['Sheet No'])

        # Calculate sum row for numeric columns
        sum_row = [''] * sheet_data.shape[1]  # Initialize with empty strings
        for col_idx, col in enumerate(sheet_data.columns):
            if pd.api.types.is_numeric_dtype(sheet_data[col]):
                col_letter = get_column_letter(col_idx + 1)  # Convert index to Excel column letter
                sum_formula = f'=SUM({col_letter}2:{col_letter}{len(sheet_data) + 1})'  # Sum formula for column
                sum_row[col_idx] = sum_formula

        ws.append([''])  # Append an empty row for separation
        ws.append(sum_row)  # Append sum row to the sheet

        # Highlight the last sum row
        last_row = len(sheet_data) + 3  # Get the last row index after the empty row
        for col_idx in range(1, sheet_data.shape[1] + 1):
            cell = ws.cell(row=last_row, column=col_idx)
            cell_first = ws.cell(row=1, column=col_idx)
            cell.fill = PatternFill(start_color="B8CCE4", end_color="B8CCE4", fill_type="solid")
            cell_first.fill = PatternFill(start_color="B8CCE4", end_color="B8CCE4", fill_type="solid")
            cell.font = Font(bold=True)

        # Apply border to all cells
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = thin_border

        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter  # Get the column name
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            adjusted_width = (max_length + 2)
            ws.column_dimensions[column].width = adjusted_width

        ws.auto_filter.ref = ws.dimensions

    # Write export_data to the first sheet
    export_data.drop(columns={'SHEET NO.'},inplace=True)
    write_to_sheet(wb, 'DMR Salary Sheet', export_data, 1)

    # Write each filtered DataFrame to a separate sheet
    for i, dept in enumerate(salary_sheets_name):
        sheet_data = export_data[export_data['Department'] == dept].copy()
        sheet_data['Department'] = sheet_data['SHEET NO.']
        sheet_data.drop(columns={'SHEET NO.'}, inplace=True)
        sheet_data.rename(columns={'Department': 'SHEET NO.'}, inplace=True)
        write_to_sheet(wb, dept, sheet_data, i + 1)

    # Remove the default sheet created by openpyxl
    del wb['Sheet']

    file_name = f"DMR Salary for {month_name} {year}.xlsx"

    # Create the output Excel file
    output_dir = os.path.join(app.root_path, "output")
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, file_name)

    # Save the workbook to a file
    wb.save(output_path)


    # Set the response headers
    response = make_response(
        send_file(
            output_path,
            as_attachment=True,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    )

    # Set the filename for the downloaded file
    response.headers[
        "Content-Disposition"
    ] = "attachment; filename=" + os.path.basename(output_path)

    return response
