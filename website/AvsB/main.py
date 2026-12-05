from flask import Flask, render_template, request, send_file, make_response
import pandas as pd
import os
import xlsxwriter

def main(app):
    a2_path = request.files["2afile"]
    b2_path = request.files["2bfile"]

    lastMonth = request.files.get("lastMonthFileName")

    if request.form.get("lastMonth") and lastMonth:
        lastMonth = request.files.get("lastMonthFileName")

    # loading purchase books file
    a2 = pd.read_excel(a2_path,sheet_name='b2b')

    # loading 2A CDNR sheet
    a2_cdnr = pd.read_excel(a2_path, sheet_name='cdnr')


    # loading B2B file
    b2 = pd.read_excel(b2_path, sheet_name='B2B', skiprows=4)
    b2.drop(0,inplace=True)

    # Loading NOTE sheet
    b2_cdnr = pd.read_excel(b2_path, sheet_name='B2B-CDNR', skiprows=4)
    b2_cdnr.drop(0,inplace=True)

    if request.form.get("lastMonth") and lastMonth:
        # Loading LAST MONTH PENDING and EXTRA sheet
        pending_last_month = pd.read_excel(lastMonth, sheet_name='PENDING')
        extra_last_month = pd.read_excel(lastMonth, sheet_name='EXTRA')

    # getting current month of file
    current_monn_file = pd.read_excel(b2_path, sheet_name='Read me', skiprows=3).iloc[:,2][0]
    if current_monn_file not in ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November','December']:
        current_monn_file = 'March'
    current_month_name = current_monn_file

    # getting file gst number
    file_gst_no = pd.read_excel(b2_path, sheet_name='Read me', skiprows=3).iloc[:,2][1]

    # Adding Last Month 'DATA FROM' column
    if request.form.get("lastMonth") and lastMonth:
        pending_last_month['Data From'] = 'Last Month Pending Claim'
        extra_last_month['Data From'] = 'Last Month Extra Claim'

    # Changing LAST MONTH RECO file Voucher Date to Date 
    if request.form.get("lastMonth") and lastMonth:
        pending_last_month.rename(columns={'Voucher Date':'Date'},inplace=True)
        extra_last_month.rename(columns={'Voucher Date':'Date'},inplace=True)

    b2.rename(columns={
        'Invoice Details' : 'Invoice number',
        'Unnamed: 3' : 'Invoice type',
        'Unnamed: 4' : 'Invoice Date',
        'Unnamed: 5' : 'Invoice Value(₹)',
        'Tax Amount' : 'Integrated Tax(₹)',
        'Unnamed: 11' : 'Central Tax(₹)',
        'Unnamed: 12' : 'State/UT Tax(₹)',
        'Unnamed: 13' : 'Cess(₹)'
    },inplace=True)
    b2.reset_index(drop=True,inplace=True)

    b2_cdnr.rename(columns={
        'Credit note/Debit note details' : 'Invoice number',
        'Unnamed: 3' : 'Invoice type',
        'Unnamed: 4' : 'Note Supply type',
        'Unnamed: 5' : 'Invoice Date',
        'Unnamed: 6' : 'Invoice Value(₹)',
        'Tax Amount' : 'Integrated Tax(₹)',
        'Unnamed: 12' : 'Central Tax(₹)',
        'Unnamed: 13' : 'State/UT Tax(₹)',
        'Unnamed: 14' : 'Cess(₹)'
    },inplace=True)
    b2_cdnr.reset_index(drop=True,inplace=True)

    if request.form.get("lastMonth") and lastMonth:
        # Renaming LAST MONTH DATA SUPPLIER NAME
        pending_last_month.rename(columns={'SUPPLIER NAME':'Trade Name'},inplace=True)
        extra_last_month.rename(columns={'SUPPLIER NAME':'Trade Name'},inplace=True)

    # Dropping 'Regular' column from b2b_cdnr
    b2_cdnr.drop(columns={'Note Supply type'},inplace=True)

    # converting to negative values of 'Credit Note'
    for i in range(b2_cdnr.shape[0]):
        if (b2_cdnr.loc[i, 'Invoice type'].lower() == 'credit note') or (b2_cdnr.loc[i, 'Invoice type'].lower() == 'c'):
            b2_cdnr.loc[i, 'Invoice Value(₹)'] = 0 - b2_cdnr['Invoice Value(₹)'][i]
            b2_cdnr.loc[i, 'Taxable Value (₹)'] = 0 - b2_cdnr['Taxable Value (₹)'][i]
            b2_cdnr.loc[i, 'Integrated Tax(₹)'] = 0 - b2_cdnr['Integrated Tax(₹)'][i]
            b2_cdnr.loc[i, 'Central Tax(₹)'] = 0 - b2_cdnr['Central Tax(₹)'][i]
            b2_cdnr.loc[i, 'State/UT Tax(₹)'] = 0 - b2_cdnr['State/UT Tax(₹)'][i]

    # Concatinating b2_cdnr data and B2B to B2B
    b2 = pd.concat([b2,b2_cdnr],ignore_index=True)

    # Taking only those rows with 'No' values
    b2 = b2[(b2['Supply Attract Reverse Charge'].str.lower()=='n') | (b2['Supply Attract Reverse Charge'].str.lower()=='no')]

    a2 = a2[(a2['Reverse Charge'].str.lower() == 'n') | (a2['Reverse Charge'].str.lower() == 'no')] 
    a2 = a2[["Invoice Type","GSTIN/UIN" , "Party Name", "Invoice No.", "Invoice Date", "Place Of Supply","Total Invoice Value", "Taxable Value", "Rate", "IGST Amount", "CGST Amount", "SGST Amount", "CESS Amount"]]

    # converting to negative values of 'Credit Note'
    for i in range(a2_cdnr.shape[0]):
        if (a2_cdnr.loc[i, 'Note Type'].lower() == 'credit note') or (a2_cdnr.loc[i, 'Note Type'].lower() == 'c'):
            a2_cdnr.loc[i, 'Note/Refund Value'] = 0 - a2_cdnr['Note/Refund Value'][i]
            a2_cdnr.loc[i, 'Taxable Value'] = 0 - a2_cdnr['Taxable Value'][i]
            a2_cdnr.loc[i, 'IGST'] = 0 - a2_cdnr['IGST'][i]
            a2_cdnr.loc[i, 'CGST'] = 0 - a2_cdnr['CGST'][i]
            a2_cdnr.loc[i, 'SGST'] = 0 - a2_cdnr['SGST'][i]
            a2_cdnr.loc[i, 'Cess Amount'] = 0 - a2_cdnr['Cess Amount'][i]

    a2_cdnr.rename(columns={
        "Note Type" : 'Invoice Type',
        "Note/Refund Number" : "Invoice No.",
        "Note/Refund date" : "Invoice Date",
        "Note/Refund Value" : "Total Invoice Value",
        "IGST" : "IGST Amount",
        "CGST" : "CGST Amount",
        "SGST" : "SGST Amount",
        "Cess Amount" : "CESS Amount"
    },inplace=True)
    a2_cdnr.reset_index(drop=True,inplace=True)

    a2_cdnr= a2_cdnr[["Invoice Type","GSTIN/UIN", "Party Name" , 'Invoice No.' ,'Invoice Date', "Place Of Supply", 'Total Invoice Value', 'Taxable Value', 'Rate', 'IGST Amount', "CGST Amount", "SGST Amount", "CESS Amount"]]

    a2 = pd.concat([a2,a2_cdnr],ignore_index=True)

    b2 = b2.iloc[:,:14]
    b2.rename(columns={
        "GSTIN of supplier" : "GSTIN/UIN",
        "Trade/Legal name" : "Party Name",
        "Invoice number" : 'Invoice No.',
        "Invoice Value(₹)" : "Total Invoice Value",
        "Rate(%)": "Rate",
        "Taxable Value (₹)" :"Taxable Value",
        "Integrated Tax(₹)" : "IGST Amount",
        "Central Tax(₹)" : "CGST Amount",
        "State/UT Tax(₹)" : "SGST Amount",
        "Cess(₹)" : "CESS Amount"
    },inplace=True)
    b2_cdnr.reset_index(drop=True,inplace=True)

    # Changing 2A columns data type
    a2[['Total Invoice Value','Taxable Value','IGST Amount','CGST Amount','SGST Amount','CESS Amount']] = a2[['Total Invoice Value','Taxable Value','IGST Amount','CGST Amount','SGST Amount','CESS Amount']].astype('float64')
    a2['Invoice Date'] = pd.to_datetime(a2['Invoice Date'])

    # Changing b2 columns data type
    b2[['Total Invoice Value','Taxable Value','IGST Amount','CGST Amount','SGST Amount','CESS Amount']] = b2[['Total Invoice Value','Taxable Value','IGST Amount','CGST Amount','SGST Amount','CESS Amount']].astype('float64')
    b2['Invoice Date'] = pd.to_datetime(b2['Invoice Date'],dayfirst=True)

    # Creating Dummy Dataframe for concatinating
    b2_df = pd.DataFrame()
    a2_df = pd.DataFrame()

    b2_df["Invoice Date"] = b2['Invoice Date']
    b2_df["GSTIN/UIN"] = b2['GSTIN/UIN']
    b2_df["Party Name"] = b2['Party Name']
    b2_df["Remarks"] = 'AS PER 2B'
    b2_df["Invoice Type"] = b2['Invoice type']
    b2_df["Invoice No."] = b2['Invoice No.']
    b2_df["Total Invoice Value"] = ''
    b2_df["Taxable Value"] = b2['Taxable Value']
    b2_df["CGST Amount"] = b2['CGST Amount']
    b2_df["SGST Amount"] = b2['SGST Amount']
    b2_df["IGST Amount"] = b2['IGST Amount']
    b2_df["CESS Amount"] = b2['CESS Amount']
    b2_df["Status"] = ''

    a2_df["Invoice Date"] = a2['Invoice Date']
    a2_df["GSTIN/UIN"] = a2['GSTIN/UIN']
    a2_df["Party Name"] = a2['Party Name']
    a2_df["Remarks"] = 'AS PER 2A'
    a2_df["Invoice Type"] = a2['Invoice Type']
    a2_df["Invoice No."] = a2['Invoice No.']
    a2_df["Total Invoice Value"] = ''
    a2_df["Taxable Value"] = a2['Taxable Value']
    a2_df["CGST Amount"] = a2['CGST Amount']
    a2_df["SGST Amount"] = a2['SGST Amount']
    a2_df["IGST Amount"] = a2['IGST Amount']
    a2_df["CESS Amount"] = a2['CESS Amount']
    a2_df["Status"] = ''


    if request.form.get("lastMonth") and lastMonth:
        # Adding 2B data below 2A
        main_data = pd.concat([a2_df,b2_df,pending_last_month,extra_last_month],ignore_index=True)
    else:
        main_data = pd.concat([a2_df,b2_df],ignore_index=True)

    # Setting GST NO column
    main_data['GSTIN/UIN'] = main_data['GSTIN/UIN'].str.replace('_x000D_\n','')
    main_data['GSTIN/UIN'] = main_data['GSTIN/UIN'].str.replace('\n','')

    # Calculating GROSS column
    main_data['Total Invoice Value'] = main_data['Taxable Value'] + main_data['CGST Amount'] + main_data['SGST Amount'] + main_data['IGST Amount']

    # Creating SUMMARY AGAIN on NAME and GSTN

    # Separating 'AS PER BOOKS' and 'AS PER 2B'
    asp2a = main_data[main_data['Remarks'] == 'AS PER 2A'].reset_index(drop=True)
    asp2b = main_data[main_data['Remarks'] == 'AS PER 2B'].reset_index(drop=True)

    # Creating Pivot for both
    asp2a_pivot = asp2a.groupby(['Party Name','GSTIN/UIN'],dropna=False).agg({'Taxable Value' :'sum', 'CGST Amount' : 'sum', 'SGST Amount' : 'sum' , 'IGST Amount' :'sum'}).reset_index()
    asp2b_pivot = asp2b.groupby(['Party Name','GSTIN/UIN'],dropna=False).agg({'Taxable Value' :'sum', 'CGST Amount' : 'sum', 'SGST Amount' : 'sum' , 'IGST Amount' :'sum'}).reset_index()

    # Merging Both Pivot Table
    summary_df = pd.merge(asp2b_pivot,asp2a_pivot,how='outer',on=['Party Name','GSTIN/UIN'])

    # Renaming Columns Name
    summary_df.rename(columns={'Taxable Value_x':'2B BASIC', 'CGST Amount_x':'2B CGST','SGST Amount_x':'2B SGST', 'IGST Amount_x':'2B IGST', 'Taxable Value_y':'2A BASIC', 'CGST Amount_y':'2A CGST', 'SGST Amount_y':'2A SGST','IGST Amount_y':'2A IGST'},inplace=True)

    # Filling 'NaN' values with '0'
    summary_df['2B BASIC'] = summary_df['2B BASIC'].fillna(0)
    summary_df['2B CGST'] = summary_df['2B CGST'].fillna(0)
    summary_df['2B SGST'] = summary_df['2B SGST'].fillna(0)
    summary_df['2B IGST'] = summary_df['2B IGST'].fillna(0)
    summary_df['2A BASIC'] = summary_df['2A BASIC'].fillna(0)
    summary_df['2A CGST'] = summary_df['2A CGST'].fillna(0)
    summary_df['2A SGST'] = summary_df['2A SGST'].fillna(0)
    summary_df['2A IGST'] = summary_df['2A IGST'].fillna(0)

    # Calculating Difference
    summary_df['2B_VS_2A_BASIC_diff'] = summary_df['2B BASIC'] - summary_df['2A BASIC']
    summary_df['2B_VS_2A_CGST_diff'] = summary_df['2B CGST'] - summary_df['2A CGST']
    summary_df['2B_VS_2A_SGST_diff'] = summary_df['2B SGST'] - summary_df['2A SGST']
    summary_df['2B_VS_2A_IGST_diff'] = summary_df['2B IGST'] - summary_df['2A IGST']

    # Addition of All GST's Diff
    summary_df['Total_GST_diff'] = summary_df['2B_VS_2A_CGST_diff'] + summary_df['2B_VS_2A_SGST_diff'] + summary_df['2B_VS_2A_IGST_diff']


    # Rearrancing Columns
    summary_df =  summary_df[['Party Name', 'GSTIN/UIN', '2B BASIC', '2B CGST', '2B SGST', '2B IGST', '2A BASIC', '2A CGST','2A SGST', '2A IGST', '2B_VS_2A_BASIC_diff', '2B_VS_2A_CGST_diff', '2B_VS_2A_SGST_diff', '2B_VS_2A_IGST_diff','Total_GST_diff']]

    # Creating Status column
    summary_df.loc[:, 'Status'] = ''

    # Filling Status column with 'OK', 'PENDING' and 'EXTRA'
    for i in range(summary_df.shape[0]):
        if summary_df.loc[i, 'Total_GST_diff'] > 9:
            summary_df.loc[i,'Status'] = 'Extra Claim'
        elif summary_df.loc[i, 'Total_GST_diff'] < -9:
            summary_df.loc[i,'Status'] = 'Pending Claim'
        else:
            summary_df.loc[i,'Status'] = 'OK'

    for i in range(summary_df.shape[0]):
        if ((summary_df.loc[i,'2B_VS_2A_CGST_diff'] < -1) or (summary_df.loc[i,'2B_VS_2A_CGST_diff'] > 1)) and ((summary_df.loc[i,'2B_VS_2A_SGST_diff'] < -1) or (summary_df.loc[i,'2B_VS_2A_SGST_diff'] > 1)) and ((summary_df.loc[i,'2B_VS_2A_IGST_diff'] < -1) or (summary_df.loc[i,'2B_VS_2A_IGST_diff'] > 1)):
            summary_df.loc[i,'Status'] = 'Mismatch GST'

    # Adding total row in summary_df
    total_sum_summary = pd.DataFrame(summary_df.select_dtypes(include='number').sum()).T
    summary_df = pd.concat([summary_df,total_sum_summary])

    # Joining Data for Status column
    main_data_df = pd.merge(main_data,summary_df[['Party Name','GSTIN/UIN', 'Status']],how='outer',on=['Party Name','GSTIN/UIN'])

    # Dropping Status_x column
    main_data_df.drop(columns={'Status_x'},inplace=True)

    # Renaming 'Status_y' column to 'Status'
    main_data_df.rename(columns={'Status_y':'Status'},inplace=True)

    # /******************************  LAST MONTH ********************************/
    current_month = pd.Timestamp.now().month
    current_yr = pd.Timestamp.now().year

    # creating LAST CLAIM MONTH column
    main_data_df['LAST CLAIM MONTH'] = ''

    month = pd.to_datetime(main_data_df['Invoice Date']).dt.month
    year = pd.to_datetime(main_data_df['Invoice Date']).dt.year

    data_month = pd.to_datetime(main_data_df['Invoice Date']).dt.month_name()
    data_year = pd.to_datetime(main_data_df['Invoice Date']).dt.year

    # converting current file month to number
    current_monn_file = pd.to_datetime(current_month_name, format='%B').month

    for i in range(main_data_df.shape[0]):
        if (month[i] < current_monn_file) or (year[i] < current_yr):
            main_data_df.loc[i, 'LAST CLAIM MONTH'] = f"{data_month[i]} {data_year[i]} CLAIM"

    pending_data = main_data_df[main_data_df['Status'] == 'Pending Claim']
    extra_data = main_data_df[main_data_df['Status'] == 'Extra Claim']
    ok_data = main_data_df[main_data_df['Status'] == 'OK']
    mismatch_gst_data = main_data_df[main_data_df['Status'] == 'Mismatch GST']
    # Empty GST Number
    empty_gdt_data = main_data_df[main_data_df['GSTIN/UIN'].isnull()].reset_index(drop=True)

    pending_asp2a = pending_data[pending_data['Remarks'] == "AS PER 2A"]
    pending_asp2b = pending_data[pending_data['Remarks'] == 'AS PER 2B']

    extra_asp2a = extra_data[extra_data['Remarks'] == 'AS PER 2A']
    extra_asp2b = extra_data[extra_data['Remarks'] == 'AS PER 2B']

    # Creating Pivot for pending both
    pending_asp2a_pivot = pending_asp2a.groupby(['Party Name','GSTIN/UIN','Invoice No.'],dropna=False).agg({'Taxable Value' :'sum', 'CGST Amount' : 'sum', 'SGST Amount' : 'sum' , 'IGST Amount' :'sum'}).reset_index()
    pending_asp2b_pivot = pending_asp2b.groupby(['Party Name','GSTIN/UIN','Invoice No.'],dropna=False).agg({'Taxable Value' :'sum', 'CGST Amount' : 'sum', 'SGST Amount' : 'sum' , 'IGST Amount' :'sum'}).reset_index()
    # Creating Pivot for pending both
    extra_asp2a_pivot = extra_asp2a.groupby(['Party Name','GSTIN/UIN','Invoice No.'],dropna=False).agg({'Taxable Value' :'sum', 'CGST Amount' : 'sum', 'SGST Amount' : 'sum' , 'IGST Amount' :'sum'}).reset_index()
    extra_asp2b_pivot = extra_asp2b.groupby(['Party Name','GSTIN/UIN','Invoice No.'],dropna=False).agg({'Taxable Value' :'sum', 'CGST Amount' : 'sum', 'SGST Amount' : 'sum' , 'IGST Amount' :'sum'}).reset_index()

    # Merging Both Pivot Table 'Pending
    pending_df = pd.merge(pending_asp2b_pivot,pending_asp2a_pivot,how='outer',on=['Party Name','GSTIN/UIN','Invoice No.'])

    # Renaming Columns Name of 'Pending_df'
    pending_df.rename(columns={'Taxable Value_x':'2B BASIC','CGST Amount_x':'2B CGST','SGST Amount_x':'2B SGST', 'IGST Amount_x':'2B IGST', 'Taxable Value_y':'2A BASIC', 'CGST Amount_y':'2A CGST', 'SGST Amount_y':'2A SGST','IGST Amount_y':'2A IGST'},inplace=True)

    # Merging Both Pivot Table 'Extra'
    extra_df = pd.merge(extra_asp2b_pivot,extra_asp2a_pivot,how='outer',on=['Party Name','GSTIN/UIN','Invoice No.'])

    # Renaming Columns Name of 'extra_df'
    extra_df.rename(columns={'Taxable Value_x':'2B BASIC','CGST Amount_x':'2B CGST','SGST Amount_x':'2B SGST', 'IGST Amount_x':'2B IGST', 'Taxable Value_y':'2A BASIC', 'CGST Amount_y':'2A CGST', 'SGST Amount_y':'2A SGST','IGST Amount_y':'2A IGST'},inplace=True)

    # Calculating Difference
    pending_df['BASIC_diff'] = pending_df['2B BASIC'] - pending_df['2A BASIC']
    pending_df['CGST_diff'] = pending_df['2B CGST'] - pending_df['2A CGST']
    pending_df['SGST_diff'] = pending_df['2B SGST'] - pending_df['2A SGST']
    pending_df['IGST_diff'] = pending_df['2B IGST'] - pending_df['2A IGST']

    # Addition of All GST's Diff
    pending_df['GST_diff_total'] = pending_df['CGST_diff'] + pending_df['SGST_diff'] + pending_df['IGST_diff']


    # Rearrancing Columns
    pending_df =  pending_df[['Party Name', 'GSTIN/UIN', 'Invoice No.', '2B BASIC','2A BASIC', '2B CGST', '2A CGST','2B SGST','2A SGST', '2B IGST', '2A IGST', 'BASIC_diff', 'CGST_diff', 'SGST_diff', 'IGST_diff','GST_diff_total']]

    # Calculating Difference
    extra_df['BASIC_diff'] = extra_df['2B BASIC'] - extra_df['2A BASIC']
    extra_df['CGST_diff'] = extra_df['2B CGST'] - extra_df['2A CGST']
    extra_df['SGST_diff'] = extra_df['2B SGST'] - extra_df['2A SGST']
    extra_df['IGST_diff'] = extra_df['2B IGST'] - extra_df['2A IGST']

    # Addition of All GST's Diff
    extra_df['GST_diff_total'] = extra_df['CGST_diff'] + extra_df['SGST_diff'] + extra_df['IGST_diff']


    # Rearrancing Columns
    extra_df =  extra_df[['Party Name', 'GSTIN/UIN', 'Invoice No.', '2B BASIC','2A BASIC', '2B CGST', '2A CGST','2B SGST','2A SGST', '2B IGST', '2A IGST', 'BASIC_diff', 'CGST_diff', 'SGST_diff', 'IGST_diff','GST_diff_total']]

    # Set 'STATUS' to 'OK' where 'GST_diff_total' is zero
    pending_df.loc[pending_df['GST_diff_total'] == 0, 'Status'] = 'OK'

    # Set 'Status' to 'Pending Claim' where 'GST_diff_total' is not zero
    pending_df.loc[pending_df['GST_diff_total'] != 0, 'Status'] = 'Pending Claim'

    # Set 'STATUS' to 'OK' where 'GST_diff_total' is zero
    extra_df.loc[extra_df['GST_diff_total'] == 0, 'Status'] = 'OK'

    # Set 'Status' to 'Pending Claim' where 'GST_diff_total' is not zero
    extra_df.loc[extra_df['GST_diff_total'] != 0, 'Status'] = 'Extra Claim'


    # Joining Data for Status column
    pending_data = pd.merge(pending_data,pending_df[['Party Name','GSTIN/UIN','Invoice No.','Status']],how='outer',on=['Party Name','GSTIN/UIN','Invoice No.'])

    # Dropping Status_x column
    pending_data.drop(columns={'Status_x'},inplace=True)

    # Renaming 'Status_y' column to 'Status'
    pending_data.rename(columns={'Status_y':'Status'},inplace=True)


    # Joining Data for Status column
    extra_data = pd.merge(extra_data,extra_df[['Party Name','GSTIN/UIN','Invoice No.','Status']],how='outer',on=['Party Name','GSTIN/UIN','Invoice No.'])

    # Dropping Status_x column
    extra_data.drop(columns={'Status_x'},inplace=True)

    # Renaming 'Status_y' column to 'Status'
    extra_data.rename(columns={'Status_y':'Status'},inplace=True)


    # Set 'Status' to 'Extra Claim' where 'Remarks' is 'AS PER 2B'
    pending_data.loc[pending_data['Remarks'] == 'AS PER 2B', 'Status'] = 'Extra Claim'

    # Set 'Status' to 'Pending Claim' where 'Remarks' is 'AS PER 2A'
    extra_data.loc[extra_data['Remarks'] == 'AS PER 2A', 'Status'] = 'Pending Claim'

    # Separating Review/Pending rows
    pending_ok = pending_data[pending_data['Status'] == 'OK']
    pending_extra = pending_data[pending_data['Status'] == 'Extra Claim']
    pending_data = pending_data[pending_data['Status'] == 'Pending Claim']

    # Separating Review/Extra rows
    extra_ok = extra_data[extra_data['Status'] == 'OK']
    extra_pending = extra_data[extra_data['Status'] == 'Pending Claim']
    extra_data = extra_data[extra_data['Status'] == 'Extra Claim']

    # Creating main_data_df
    main_data_df = pd.concat([pending_data,extra_pending,extra_data,pending_extra,pending_ok,extra_ok,ok_data,mismatch_gst_data],ignore_index=True)

    pending_data = main_data_df[main_data_df['Status'] == 'Pending Claim']
    extra_data = main_data_df[main_data_df['Status'] == 'Extra Claim']
    ok_data = main_data_df[main_data_df['Status'] == 'OK']
    mismatch_gst_data = main_data_df[main_data_df['Status'] == 'Mismatch GST']
    # Empty GST Number
    empty_gdt_data = main_data_df[main_data_df['GSTIN/UIN'].isnull()].reset_index(drop=True)

    # Getting state name using GST number
    states = {
        '01': 'Jammu',
        '02': 'Himachal Pradesh',
        '03': 'Punjab',
        '04': 'Chandigarh',
        '05': 'Uttarakhand',
        '06': 'Haryana',
        '07': 'Delhi',
        '08': 'Rajasthan',
        '09': 'Uttar Pradesh',
        '10': 'Bihar',
        '11': 'Sikkim',
        '12': 'Arunachal Pradesh',
        '13': 'Nagaland',
        '14': 'Manipur',
        '15': 'Mizoram',
        '16': 'Tripura',
        '17': 'Meghalaya',
        '18': 'Assam',
        '19': 'West Bengal',
        '20': 'Jharkhand',
        '21': 'Odisha',
        '22': 'Chhattisgarh',
        '23': 'Madhya Pradesh',
        '24': 'Gujarat',
        '26': 'DHDD',
        '27': 'Maharashtra',
        '29': 'Karnataka',
        '30': 'Goa'
    }

    state_name = states[file_gst_no[:2]]

    # Applying colors
    def highlight_rows(row):
        if (row['CGST Amount'] < 0) or (row['SGST Amount'] < 0) or (row['IGST Amount'] < 0):
            return ['color: blue'] * len(row)
        # if (row['ITC Availability'] == 'N'):
        #     return ['color: red'] * len(row)
        else:
            return [''] * len(row)  # empty style for other rows

        
    b2 = b2.style.apply(highlight_rows,axis=1)
    a2 = a2.style.apply(highlight_rows,axis=1)
    main_data_df = main_data_df.style.apply(highlight_rows,axis=1)
    pending_data = pending_data.style.apply(highlight_rows,axis=1)
    extra_data = extra_data.style.apply(highlight_rows,axis=1)
    mismatch_gst_data = mismatch_gst_data.style.apply(highlight_rows,axis=1)
    empty_gdt_data = empty_gdt_data.style.apply(highlight_rows,axis=1)

    # Exporting Data To Another sheet

    file_name = f'ITC Reco. 2B VS 2A {file_gst_no} {state_name} {current_month_name}.xlsx'

    # Create the output Excel file
    output_dir = os.path.join(app.root_path, "output")
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, file_name)

    with pd.ExcelWriter(output_path, mode='w',datetime_format='dd-mm-yyyy') as writer:
        b2.to_excel(writer,sheet_name='2B',index=False)
        a2.to_excel(writer,sheet_name='2A',index=False)
        summary_df.to_excel(writer,sheet_name='SUMMARY',index=False)
        # merged_df.to_excel(writer, sheet_name='SUMMARY', index=False)
        main_data_df.to_excel(writer,sheet_name='ITC 2B VS 2A',index=False)
        pending_data.to_excel(writer,sheet_name='PENDING',index=False)
        extra_data.to_excel(writer,sheet_name='EXTRA',index=False)
        # review_data.to_excel(writer,sheet_name='REVIEW',index=False)
        mismatch_gst_data.to_excel(writer,sheet_name='MISMATCH GST',index=False)
        empty_gdt_data.to_excel(writer,sheet_name='MISSING GSTIN',index=False)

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

