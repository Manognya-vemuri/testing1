##Download ZIPFile from sharepoint before starting to run this code from below link#####
##https://pmgoperations.sharepoint.com/sites/OilandGasRAGlobalAnalystTeam-UpstreamNYLONTeam/Shared%20Documents/Forms/AllItems.aspx?ga=1&isAscending=false&id=%2Fsites%2FOilandGasRAGlobalAnalystTeam%2DUpstreamNYLONTeam%2FShared%20Documents%2FUpstream%20NYLON%20Team%2FDATABASE%20EXTRACT&sortField=Modified&viewid=e037c365%2D550a%2D4cac%2Db897%2Db769b7b77f13%27


import numpy as np
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from zipfile import ZipFile
import os
import time
from datetime import datetime, date
from glob import glob
import shutil
import tkinter as tk
from tkinter import messagebox
import sys

class Colors:
    RED = '\033[91m'
    GREEN = '\033[92m'
    YELLOW = '\033[93m'
    BLUE = '\033[94m'
    RESET = '\033[0m'


print(Colors.RED + "Download zipfolder from sharepoint before running the code"+Colors.RESET)
root = tk.Tk()


def main_code():
    dir = os.path.expanduser('~') + '\\Downloads'
    folder_path = os.path.expanduser('~') + '\\OneDrive - GlobalData PLC\\Desktop\\Norway_Reserves'
    if not os.path.exists(folder_path):
        os.makedirs(folder_path)
    ###To download file from ministry:
    chrome_options = webdriver.ChromeOptions()
    prefs = {"download.default_directory": dir}
    chrome_options.add_experimental_option("prefs", prefs)
    chrome_options.add_argument('--headless')
    driver = webdriver.Chrome(options=chrome_options)
    try:
        driver.get('https://factpages.sodir.no/en/field/TableView/Resources')
        print("Opened ministry page")
        time.sleep(5)
    except:
        print("Unable to access ministry page")
    try:
        driver.find_element(By.XPATH, '//*[@id="title-and-controls"]/div/a[1]').click()
        time.sleep(30)
    except:
        print("Ministry page format must have changed, please check")

    ministry_file = max([os.path.join(root, f) for root, dirs, files in os.walk(dir) for f in files if f.lower().endswith('.xlsx')], key=os.path.getctime)
    driver.quit()
    df = pd.read_excel(ministry_file)
    print("Field engine data successfully downloaded from ministry site")

    with ZipFile(max([os.path.join(root, f) for root, dirs, files in os.walk(dir) for f in files if f.lower().endswith(".zip")], key=os.path.getctime), 'r') as zObject:
        zObject.extractall(path= dir)
    try:
        ref_folder = ("\\".join(max([os.path.join(root, d) for root, dirs, files in os.walk(dir) for d in dirs], key=os.path.getctime).split("\\")))
        gd_assets = glob(os.path.join(ref_folder, '*'))[0]
        reserve_extract = glob(os.path.join(ref_folder, '*'))[-2]
        df2 = pd.read_csv(gd_assets, encoding='latin-1')
        df2 = df2[df2['Country_Name']=='Norway']
        case2_col = pd.Series()
        case3_col = pd.Series()
        case5_col = pd.Series()
        case6_col = pd.Series()
        updated_upload = pd.DataFrame()
        for i in ["Crude Oil", "NGL", "Natural Gas", "Condensate"]:
            print(f"Making calculation for commodity: {i}")
            df3_orig = pd.read_csv(reserve_extract, encoding='latin-1')
            df3 = df3_orig[(df3_orig['Country_Name'] == 'Norway') & (df3_orig['Commodity'] == i)]
            result_df = pd.merge(df['Field name'], df2[['AssetName', 'AssetID']],
                                 left_on=df['Field name'].str.lower(), right_on= df2['AssetName'].str.lower(), how='left')
            result_df.drop(columns=['key_0','AssetName'],axis=1, inplace=True)
            case1 = result_df.loc[pd.isna(result_df['AssetID']), 'Field name']
            case1.dropna(inplace = True)
            case1 = case1.rename('Case1: Field Not in Database')
            if i == 'Crude Oil':
                status_case = pd.merge(df[['Field name','Remaining oil \n[mill Sm3]']],df2[['AssetName','Status']],
                                       left_on=df['Field name'].str.lower(), right_on=df2['AssetName'].str.lower(),
                                       how='left')
                case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Remaining oil \n[mill Sm3]'] != 0)]
                case3 = status_case[(status_case['Status'] == 'Discovered') & (status_case['Remaining oil \n[mill Sm3]'] != 0)]
                crude_oil = pd.merge(df[['Field name', 'Remaining oil \n[mill Sm3]']],
                                     result_df['Field name'],
                                     left_on=df['Field name'].str.lower(),
                                     right_on=result_df['Field name'].str.lower(),
                                     how='left')
                result_df[f'Reserves_from_ministry_{datetime.now().year - 1}'] = crude_oil.iloc[:, 2]

            elif i == 'Natural Gas':
                status_case = pd.merge(df[['Field name', 'Remaining gas \n[bill Sm3]']], df2[['AssetName', 'Status']],
                                       left_on=df['Field name'].str.lower(), right_on=df2['AssetName'].str.lower(),
                                       how='left')
                case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Remaining gas \n[bill Sm3]'] != 0)]
                case3 = status_case[(status_case['Status'] == 'Discovered') & (status_case['Remaining gas \n[bill Sm3]'] != 0)]
                crude_oil = pd.merge(df[['Field name', 'Remaining gas \n[bill Sm3]']],
                                     result_df['Field name'],
                                     left_on=df['Field name'].str.lower(),
                                     right_on=result_df['Field name'].str.lower(),
                                     how='left')
                result_df[f'Reserves_from_ministry_{datetime.now().year - 1}'] = crude_oil.iloc[:, 2]

            elif i == 'NGL':
                status_case = pd.merge(df[['Field name', 'Remaining NGL \n[mill tonn]']], df2[['AssetName', 'Status']],
                                       left_on=df['Field name'].str.lower(), right_on=df2['AssetName'].str.lower(),
                                       how='left')
                case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Remaining NGL \n[mill tonn]'] != 0)]
                case3 = status_case[(status_case['Status'] == 'Discovered') & (status_case['Remaining NGL \n[mill tonn]'] != 0)]
                crude_oil = pd.merge(df[['Field name', 'Remaining NGL \n[mill tonn]']],
                                     result_df['Field name'],
                                     left_on=df['Field name'].str.lower(),
                                     right_on=result_df['Field name'].str.lower(),
                                     how='left')
                result_df[f'Reserves_from_ministry_{datetime.now().year - 1}'] = crude_oil.iloc[:, 2]

            elif i == 'Condensate':
                status_case = pd.merge(df[['Field name', 'Remaining cond. \n[mill Sm3]']], df2[['AssetName', 'Status']],
                                       left_on=df['Field name'].str.lower(), right_on=df2['AssetName'].str.lower(),
                                       how='left')
                case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Remaining cond. \n[mill Sm3]'] != 0)]
                case3 = status_case[(status_case['Status'] == 'Discovered') & (status_case['Remaining cond. \n[mill Sm3]'] != 0)]
                crude_oil = pd.merge(df[['Field name', 'Remaining cond. \n[mill Sm3]']],
                                     result_df['Field name'],
                                     left_on=df['Field name'].str.lower(),
                                     right_on=result_df['Field name'].str.lower(),
                                     how='left')
                result_df[f'Reserves_from_ministry_{datetime.now().year - 1}'] = crude_oil.iloc[:, 2]
            result_df.drop_duplicates(inplace=True)
            case5 = result_df[result_df[f'Reserves_from_ministry_{datetime.now().year-1}']<0]['Field name']
            case6 = result_df[(result_df[f'Reserves_from_ministry_{datetime.now().year - 1}'] == 0)]['Field name']
            case6 = case6.apply(lambda x: x+" "+i)
            result_df = result_df[~result_df['Field name'].isin(
                pd.concat([case1, case2['Field name'],case3['Field name'],case6, case5]))]
            col2 = case2.iloc[:, 1].reset_index(drop=True)
            col2.dropna(inplace = True)
            case2_col = case2_col._append(col2, ignore_index=True)
            case2_col = case2_col.rename('Case2: Asset is Abandoned in database but having reserve volume')
            case2_col.drop_duplicates(inplace=True)
            case2_col.dropna(inplace=True)
            col3 = case3.iloc[:, 1].reset_index(drop=True)
            col3.dropna(inplace=True)
            case3_col = case3_col._append(col3, ignore_index=True)
            case3_col = case3_col.rename('Case3: Asset is Discovered in database but having reserve volume')
            case3_col.drop_duplicates(inplace=True)
            case5_col = case5_col._append(case5, ignore_index=True)
            case5_col = case5_col.rename('Case4: Reserve volume less than zero')
            case5_col.drop_duplicates(inplace=True)
            case6_col = case6_col._append(case6, ignore_index=True)
            case6_col = case6_col.rename('Case5: Reserve volume is zero')
            case6_col.drop_duplicates(inplace=True)
            new_df = pd.concat([case1, case2_col, case5_col, case6_col], axis=1)
            new_df = new_df.reset_index(drop=True)

            ###Creation of uploadable sheet
            upload_df = pd.DataFrame(
                columns=['Assetid', 'Field Name', 'Region', 'Country', 'Constituent Entity', 'Basin', 'Basin Source', 'County',
                         'Field Terrain', 'Field Terrain Source', 'Field Status', 'Resources Type', 'Field Alias 1',
                         'Field Alias 2',
                         'Field Alias 3', 'Field Sources', 'Primary Trap Type', 'Primary Trap Type Sources',
                         'Associated Block ',
                         'Associated Block Country', 'Associated Block Constituent Entity', 'Associated Block Region',
                         'Associated Block  Sources ', 'Field Datum', 'Field Latitude', 'Field Longitude', 'Participant',
                         'Participation %', 'Participation % (Production)', 'Participation % (Costs)',
                         'Participant Effective Date',
                         'Participation Sources', 'Participation Notes', 'Operator ', 'Operator Effective Date',
                         'Operator Sources',
                         'Operator Notes', 'CaseType', 'Remaining NPV US$ MM', 'IRR (%)', 'Payback (years)', 'NPV (US$)',
                         'Capital Expenditure Per boe (US$/boe)', 'Operating Expenditure Per boe  (US$/boe)',
                         'Remaining break-even oil price (US$/bbl)',
                         'Remaining break-even gas price (US$/mcf)', 'Full-cycle break-even oil price (US$/bbl)',
                         'Full-cycle break-even gas price (US$/mcf)',
                         'Reserve Status', 'Reserve Type', 'Reserves Case Type', 'Reserves Commodity', 'Reserve Volume',
                         'Reserves Unit',
                         'Reserve Published Date', 'Reserve Source', 'Reserve Notes', 'Gravity', 'Gravity Sources',
                         'Sulphur Content',
                         'Sulphur Content Sources', 'Hydrogen Sulfide Content', 'Hydrogen Sulfide Content Sources',
                         'Calorific Value',
                         'Calorific Value Sources', 'Production Phase', 'Production Phase Source', 'Tertiary Status',
                         'Tertiary Start year ',
                         'EOR Type', 'Cash flow Case Type', 'Cash flow Case Period', 'Total Capital Expenditure US$ MM ',
                         'Total Operating Expenditure US$ MM ',
                         'Total Pre Tax Cash Flow US$ MM ', 'Total Post Tax Cash Flow US$ MM ', 'State Net Cash Flow (US$ MM)',
                         'Production Case Type',
                         'Production Commodity', 'Production', 'Production Unit', 'Production Period', 'Production Sources',
                         'Production Notes',
                         'Entitlement (%)', 'Associated Parent', 'Associated Field Region', 'Associated Field Country',
                         'Associated Field Constituent Entity',
                         'Associated License', 'Associated License Sources ', 'AssetRelationship', 'FacilityType',
                         'Facility Type Source', 'Data Source', 'CO2',
                         'CO2 Source', 'Asset Record Approved On', 'Alert Date', 'Asset Record Created Date',
                         'Asset Record Modified Date', 'Notes',
                         'Analyst Name'])
            asset_data = pd.merge(result_df[['Field name', 'AssetID']],
                                  df2[['AssetName', 'Country_Name', 'Region', 'Constituent Entity']],
                                  left_on=result_df['Field name'].str.lower(), right_on=df2['AssetName'].str.lower(),
                                  how='left')
            if i == 'Crude Oil':
                prod_data = pd.merge(result_df[['Field name']],
                                     df[['Field name', 'Remaining oil \n[mill Sm3]','Updated date']],
                                     left_on=result_df['Field name'].str.lower(),
                                     right_on=df['Field name'].str.lower(), how='left')
                prod_data = prod_data.rename(columns={'Remaining oil \n[mill Sm3]': 'Reserve Volume'})
            elif i == 'Natural Gas':
                prod_data = pd.merge(result_df[['Field name']],
                                     df[['Field name', 'Remaining gas \n[bill Sm3]','Updated date']],
                                     left_on=result_df['Field name'].str.lower(),
                                     right_on=df['Field name'].str.lower(), how='left')
                prod_data = prod_data.rename(columns={'Remaining gas \n[bill Sm3]': 'Reserve Volume'})
            elif i == 'NGL':
                prod_data = pd.merge(result_df[['Field name']],
                                     df[['Field name', 'Remaining NGL \n[mill tonn]','Updated date']],
                                     left_on=result_df['Field name'].str.lower(),
                                     right_on=df['Field name'].str.lower(), how='left')
                prod_data = prod_data.rename(columns={'Remaining NGL \n[mill tonn]': 'Reserve Volume'})
            elif i == 'Condensate':
                prod_data = pd.merge(result_df[['Field name']],
                                     df[['Field name', 'Remaining cond. \n[mill Sm3]','Updated date']],
                                     left_on=result_df['Field name'].str.lower(),
                                     right_on=df['Field name'].str.lower(), how='left')
                prod_data = prod_data.rename(columns={'Remaining cond. \n[mill Sm3]': 'Reserve Volume'})

            asset_data.drop(['key_0'], axis=1, inplace=True)
            prod_data.drop(['key_0'], axis=1, inplace=True)
            final_data = pd.merge(asset_data, prod_data, left_on=asset_data['AssetName'].str.lower(),
                                  right_on=prod_data['Field name_x'].str.lower(), how='left')
            upload_df['Assetid'] = final_data['AssetID'].astype('int')
            upload_df['Field Name'] = final_data['Field name']
            upload_df['Region'] = final_data['Region']
            upload_df['Country'] = final_data['Country_Name']
            upload_df['Constituent Entity'] = final_data['Constituent Entity']
            upload_df['Reserves Case Type'] = 'Base Case'
            upload_df['Reserve Type'] = '2p'
            upload_df['Reserves Commodity'] = i
            upload_df['Reserve Status'] = 'Commercial'


            if i == 'Natural Gas':
                upload_df['Reserve Volume'] = final_data[final_data['Reserve Volume']>=0]['Reserve Volume']
                upload_df['Reserves Unit'] = 'bill Sm3'
            elif i == 'NGL':
                upload_df['Reserve Volume'] = final_data[final_data['Reserve Volume'] >= 0]['Reserve Volume']
                upload_df['Reserve Volume'] = upload_df.apply(
                    lambda row: (
                        row['Reserve Volume'] * 1.9),axis=1)
                upload_df['Reserves Unit'] = 'mill Sm3'
                upload_df['Reserve Notes'] = 'Converted mill tonn to mill Sm3 by multiplying with 1.9 '
            else:
                upload_df['Reserve Volume'] = final_data[final_data['Reserve Volume']>=0]['Reserve Volume']
                upload_df['Reserves Unit'] = 'mill Sm3'
            upload_df['Reserve Published Date'] = final_data['Updated date'].dt.date
            upload_df[
                'Reserve Source'] = r'\\Nas1\DMV\Projects\Energy\GENEW\2014 fields Database\Sources\Norway\2020 Sustain\Reserves\Npd_Field Reserves 2019.xlsx'
            upload_df.dropna(subset=['Reserve Volume'], inplace=True)
            upload_df = upload_df[upload_df['Reserve Volume'] != 0]
            updated_upload = pd.concat([upload_df, updated_upload], ignore_index=True)

        asset_names = updated_upload['Field Name'].unique().tolist()
        row_count = 0
        for i in updated_upload['Field Name']:
            if asset_names != None:
                if i in asset_names:
                        updated_upload.iloc[row_count,-6] = date.today()
                        asset_names.remove(i)
            row_count +=1
        error_cases_path = os.path.join(folder_path, f'error_cases_{date.today()}.xlsx')
        new_df.to_excel(error_cases_path, index=False)
        print("Error file generated")
        updated_upload['Reserves Commodity'] = pd.Categorical(updated_upload['Reserves Commodity'], categories=['Crude Oil','Natural Gas','NGL','Condensate'], ordered=True)
        updated_upload.sort_values(by=['Field Name','Reserves Commodity'], inplace=True)
        upload_file_path = os.path.join(folder_path,f'uploadable_sheet_{date.today()}.xlsx')
        updated_upload.to_excel(upload_file_path, index=False)
        print("Uploadable file exported")
        shutil.rmtree(ref_folder)
        print(Colors.GREEN + "Program executed successfully. Please find all output files in 'Norway_Reserves' folder on your Desktop"+Colors.RESET)
        root.destroy()

    except Exception as e:
        print(f"Error occurred: {e}")
        shutil.rmtree(ref_folder)
        root.destroy()

def show_yes_message():
    messagebox.showinfo("Message!!!", "Click Ok to proceed to next process")
    main_code()

def show_no_message():
    messagebox.showinfo("Message!!!", "Download the zipfile before proceeding. After Downloading the zipfile Please PRESS YES in Dialouge Box")


root.title("Prompt to check status of zipfile")

label = tk.Label(root, text="Did you download the latest zipfile from sharepoint?")
label.pack(pady=10)

# Button for Yes
yes_button = tk.Button(root, text="Yes", command=show_yes_message)
yes_button.pack(side=tk.LEFT, padx=10)

# Button for No
no_button = tk.Button(root, text="No", command=show_no_message)
no_button.pack(side=tk.RIGHT, padx=10)

root.mainloop()
