####Download ZIPFile from sharepoint before starting to run this code from below link#####
##https://pmgoperations.sharepoint.com/sites/OilandGasRAGlobalAnalystTeam-UpstreamNYLONTeam/Shared%20Documents/Forms/AllItems.aspx?ga=1&isAscending=false&id=%2Fsites%2FOilandGasRAGlobalAnalystTeam%2DUpstreamNYLONTeam%2FShared%20Documents%2FUpstream%20NYLON%20Team%2FDATABASE%20EXTRACT&sortField=Modified&viewid=e037c365%2D550a%2D4cac%2Db897%2Db769b7b77f13%27

import numpy as np
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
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
    folder_path = os.path.expanduser('~') + '\\OneDrive - GlobalData PLC\\Desktop\\Norway_Production_Yearly'
    if not os.path.exists(folder_path):
        os.makedirs(folder_path)
    ##To download file from ministry:
    chrome_options = webdriver.ChromeOptions()
    prefs = {"download.default_directory": dir}
    chrome_options.add_experimental_option("prefs", prefs)
    chrome_options.add_argument('--headless')
    driver = webdriver.Chrome(options=chrome_options)

    try:
        driver.get('https://factpages.sodir.no/en/field/TableView/Production/Saleable/Yearly')
        time.sleep(5)
    except:
        print("Error with the ministry site")
    try:
        driver.find_element(By.XPATH, '//*[@id="title-and-controls"]/div/a[1]').click()
    except:
        print("Ministry page format must have changed, please check")
    time.sleep(30)
    ministry_file = max([os.path.join(root, f) for root, dirs, files in os.walk(dir) for f in files if f.lower().endswith('.xlsx')], key=os.path.getctime)
    driver.quit()
    df = pd.read_excel(ministry_file)
    years_in_ministry_file = df['Year'].unique().tolist()
    while True:
        try:
            current_year = int(input(
                "\033[1m\033[3m\033[43m\033[30mEnter your choice of year for filtration in ministry file: ===> \033[0m"))
            print(100 * "\033[1m*\033[0m")  # Simulate larger text with more asterisks
            if current_year in years_in_ministry_file:
                df = df[df['Year'] == current_year]
                print(f"\033[1m\033[92mData filtered to {current_year} year in ministry file\033[0m")
                break  # Break out of the loop if a valid year is entered
            else:
                print(
                    "\033[1m\033[91mThis year doesn't exist in the current production data. Enter a valid year !!!.\033[0m")
                print(
                    "\033[3m\033[1m\033[94mNOTE: Data Available for the following years only.So pick one among them...\033[0m")
                print('\033[3m\033[1m{}\033[0m'.format(years_in_ministry_file))
        except ValueError:
            print("\033[1m\033[91mPlease enter a valid integer for the year.\033[0m")
    df = df[df['Year'] == current_year]
    print("Field engine data successfully downloaded from ministry site")

    with ZipFile(max([os.path.join(root, f) for root, dirs, files in os.walk(dir) for f in files if f.lower().endswith(".zip")], key=os.path.getctime), 'r') as zObject:
        zObject.extractall(path= dir)
    try:
        ref_folder = ("\\".join(max([os.path.join(root, d) for root, dirs, files in os.walk(dir) for d in dirs], key=os.path.getctime).split("\\")))
        gd_assets = glob(os.path.join(ref_folder, '*'))[0]
        prod_extract = glob(os.path.join(ref_folder, '*'))[6]
        df2 = pd.read_csv(gd_assets, encoding='latin-1')
        df2 = df2[df2['Country_Name']=='Norway']
        case4 = df[(df.iloc[:, 2:6] == 0).all(axis=1)]['Field (Discovery)']
        case4 = case4.rename('Case4: Asset is Producing in database but not giving the production')
        case2_col = pd.Series()
        case3_col = pd.Series()
        case5_col = pd.Series()
        case6_col = pd.Series()
        updated_upload = pd.DataFrame()
        for i in ["Crude Oil", "NGL", "Natural Gas", "Condensate"]:
            print(f"Making calculation for commodity: {i}")
            df3_orig = pd.read_csv(prod_extract, encoding='latin-1')
            df3 = df3_orig[(df3_orig['Country_Name'] == 'Norway') & (df3_orig['Period_Yr'] == (current_year-1)) & (df3_orig['Commodity'] == i)]
            result_df = pd.merge(df['Field (Discovery)'], df2[['AssetName', 'AssetID']],
                                 left_on=df['Field (Discovery)'].str.lower(), right_on= df2['AssetName'].str.lower(), how='left')
            result_df.drop(columns=['key_0','AssetName'],axis=1, inplace=True)
            case1 = result_df.loc[pd.isna(result_df['AssetID']), 'Field (Discovery)']
            case1.dropna(inplace = True)
            case1 = case1.rename('Case1: Field Not in Database')
            if i == 'Crude Oil':
                status_case = pd.merge(df[['Field (Discovery)','Net - oil \n[mill Sm3]']],df2[['AssetName','Status']],
                                       left_on=df['Field (Discovery)'].str.lower(), right_on=df2['AssetName'].str.lower(),
                                       how='left')
                case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Net - oil \n[mill Sm3]'] != 0)]
                case3 = status_case[(status_case['Status'] == 'Discovered') | (status_case['Status'] == 'Announced') | (
                        status_case['Status'] == 'Stalled') | (status_case['Status'] == 'Planned') & (status_case['Net - oil \n[mill Sm3]'] != 0)]
                crude_oil = pd.merge(df[['Field (Discovery)', 'Net - oil \n[mill Sm3]']],
                                     result_df['Field (Discovery)'],
                                     left_on=df['Field (Discovery)'].str.lower(),
                                     right_on=result_df['Field (Discovery)'].str.lower(),
                                     how='left')
                result_df[f'Production_from_ministry_{current_year}'] = crude_oil.iloc[:, 2]

            elif i == 'Natural Gas':
                status_case = pd.merge(df[['Field (Discovery)', 'Net - gas \n[bill Sm3]']], df2[['AssetName', 'Status']],
                                       left_on=df['Field (Discovery)'].str.lower(), right_on=df2['AssetName'].str.lower(),
                                       how='left')
                case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Net - gas \n[bill Sm3]'] != 0)]
                case3 = status_case[(status_case['Status'] == 'Discovered') | (status_case['Status'] == 'Announced') | (
                        status_case['Status'] == 'Stalled') | (status_case['Status'] == 'Planned') & (status_case['Net - gas \n[bill Sm3]'] != 0)]
                crude_oil = pd.merge(df[['Field (Discovery)', 'Net - gas \n[bill Sm3]']],
                                     result_df['Field (Discovery)'],
                                     left_on=df['Field (Discovery)'].str.lower(),
                                     right_on=result_df['Field (Discovery)'].str.lower(),
                                     how='left')
                result_df[f'Production_from_ministry_{current_year}'] = crude_oil.iloc[:, 2]

            elif i == 'NGL':
                status_case = pd.merge(df[['Field (Discovery)', 'Net - NGL \n[mill Sm3]']], df2[['AssetName', 'Status']],
                                       left_on=df['Field (Discovery)'].str.lower(), right_on=df2['AssetName'].str.lower(),
                                       how='left')
                case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Net - NGL \n[mill Sm3]'] != 0)]
                case3 = status_case[(status_case['Status'] == 'Discovered') | (status_case['Status'] == 'Announced') | (
                        status_case['Status'] == 'Stalled') | (status_case['Status'] == 'Planned') & (status_case['Net - NGL \n[mill Sm3]'] != 0)]
                crude_oil = pd.merge(df[['Field (Discovery)', 'Net - NGL \n[mill Sm3]']],
                                     result_df['Field (Discovery)'],
                                     left_on=df['Field (Discovery)'].str.lower(),
                                     right_on=result_df['Field (Discovery)'].str.lower(),
                                     how='left')
                result_df[f'Production_from_ministry_{current_year}'] = crude_oil.iloc[:, 2]

            elif i == 'Condensate':
                status_case = pd.merge(df[['Field (Discovery)', 'Net - condensate \n[mill Sm3]']], df2[['AssetName', 'Status']],
                                       left_on=df['Field (Discovery)'].str.lower(), right_on=df2['AssetName'].str.lower(),
                                       how='left')
                case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Net - condensate \n[mill Sm3]'] != 0)]
                case3 = status_case[(status_case['Status'] == 'Discovered') | (status_case['Status'] == 'Announced') | (
                        status_case['Status'] == 'Stalled') | (status_case['Status'] == 'Planned') & (status_case['Net - condensate \n[mill Sm3]'] != 0)]
                crude_oil = pd.merge(df[['Field (Discovery)', 'Net - condensate \n[mill Sm3]']],
                                     result_df['Field (Discovery)'],
                                     left_on=df['Field (Discovery)'].str.lower(),
                                     right_on=result_df['Field (Discovery)'].str.lower(),
                                     how='left')
                result_df[f'Production_from_ministry_{current_year}'] = crude_oil.iloc[:, 2]

            prod_crude = pd.merge(df3[['AssetName', 'Production', 'Unit', 'Sources']],
                                  result_df[['Field (Discovery)']],
                                  left_on=df3['AssetName'].str.lower(), right_on=result_df['Field (Discovery)'].str.lower(),
                                  how='left')
            result_df = pd.merge(result_df[['Field (Discovery)', 'AssetID', f'Production_from_ministry_{current_year}']],
                                 prod_crude[['AssetName', 'Production', 'Unit', 'Sources']],
                                 left_on=result_df['Field (Discovery)'].str.lower(),
                                 right_on=prod_crude['AssetName'].str.lower(),
                                 how='left')
            result_df.drop(['key_0', 'AssetName'], axis=1, inplace=True)
            result_df.drop_duplicates(inplace=True)
            result_df.rename(columns={'Production':f'Production_from_database_{current_year-1}'}, inplace=True)


            if i == 'Natural Gas':
                result_df['Previous_year_prod_[billSM3]'] = result_df.apply(
                    lambda row: (
                        row[f'Production_from_database_{current_year-1}'] * 166667 * 1.699 * 10 ** (-7) if row['Unit'] == 'Bcf' else
                        row[f'Production_from_database_{current_year-1}'] * 5.886 * 1.699 * 10 ** (-7) if row['Unit'] == 'KSM3' else
                        row[f'Production_from_database_{current_year-1}'] * 0.167 * 1.699 * 10 ** (-7) if row['Unit'] == 'Mcf' else
                        row[f'Production_from_database_{current_year-1}'] * 166.67 * 1.699 * 10 ** (-7) if row['Unit'] == 'MMcf' else
                        row[f'Production_from_database_{current_year-1}'] * 1.699 * 10 ** (-7) if row['Unit'] == 'Boe' else
                        row[f'Production_from_database_{current_year-1}'] * 60873.66667 * 1.699 * 10 ** (-7) if row['Unit'] == 'mmcfd' else
                        row[f'Production_from_database_{current_year-1}']
                    ),
                    axis=1
                )
                result_df['Percentage_Difference'] = result_df.apply(
                    lambda row: (
                        str(round(((row[f'Production_from_ministry_{current_year}'] - row[
                            'Previous_year_prod_[billSM3]']) /
                                   row['Previous_year_prod_[billSM3]']) * 100,
                                  2)) + "%"
                        if row['Previous_year_prod_[billSM3]'] != 0 else str(
                            row[f'Production_from_ministry_{current_year}'] * 100) + "%"),
                    axis=1
                )
            else:
                result_df['Previous_year_prod_[mill Sm3]'] = result_df.apply(
                    lambda row: (
                        row[f'Production_from_database_{current_year-1}'] * 1.5898 * 10 ** (-7) if row['Unit'] == 'Barrels' else
                        row[f'Production_from_database_{current_year-1}'] * 1.5898 * 10 ** (-7) * 365.242 if row['Unit'] == 'bd' else
                        row[f'Production_from_database_{current_year-1}'] * 1.5898 * 10 ** (-7) if row['Unit'] == 'Boe' else
                        row[f'Production_from_database_{current_year-1}']
                    ),
                    axis=1
                )
                result_df['Percentage_Difference'] = result_df.apply(
                    lambda row: (
                        f"{round(((row[f'Production_from_ministry_{current_year}'] - row['Previous_year_prod_[mill Sm3]']) / row['Previous_year_prod_[mill Sm3]']) * 100, 2)}%"
                        if row['Previous_year_prod_[mill Sm3]'] != 0
                        else f"{row[f'Production_from_ministry_{current_year}'] * 100}%"
                    ),
                    axis=1
                )
            case5 = result_df[result_df[f'Production_from_ministry_{current_year}']<0]['Field (Discovery)']
            if i == 'Natural Gas':
                case6 = result_df[(result_df[f'Production_from_ministry_{current_year}'] == 0) &
                                  ((result_df['Previous_year_prod_[billSM3]'] == 0) | (
                                      result_df['Previous_year_prod_[billSM3]'].isnull()))]['Field (Discovery)']
                case6 = case6.apply(lambda x: x+" "+i)

            else:
                case6 = result_df[(result_df[f'Production_from_ministry_{current_year}'] == 0) &
                                  ((result_df['Previous_year_prod_[mill Sm3]'] == 0) | (
                                      result_df['Previous_year_prod_[mill Sm3]'].isnull()))]['Field (Discovery)']
                case6 = case6.apply(lambda x: x+" "+i)
            result_df = result_df[~result_df['Field (Discovery)'].isin(
                pd.concat([case1, case2['Field (Discovery)'], case3['Field (Discovery)'], case4, case5, case6]))]
            print("Validation File created")
            col2 = case2.iloc[:, 1].reset_index(drop=True)
            col2.dropna(inplace = True)
            case2_col = case2_col._append(col2, ignore_index=True)
            case2_col = case2_col.rename('Case2: Asset is Abandoned in database but giving the production')
            case2_col.drop_duplicates(inplace=True)
            case2_col.dropna(inplace=True)
            col3 = case3.iloc[:, 1].reset_index(drop=True)
            col3.dropna(inplace=True)
            case3_col = case3_col._append(col3, ignore_index=True)
            case3_col = case3_col.rename('Case3: Asset is Stalled, Discovered, Announced in database but giving the production')
            case3_col.drop_duplicates(inplace=True)
            case5_col = case5_col._append(case5, ignore_index=True)
            case5_col = case5_col.rename('Case5: Production value less than 0')
            case5_col.drop_duplicates(inplace=True)
            case6_col = case6_col._append(case6, ignore_index=True)
            case6_col = case6_col.rename('Case6: Production of last 2 years is zero')
            case6_col.drop_duplicates(inplace=True)
            new_df = pd.concat([case1, case2_col, case3_col, case4, case5_col, case6_col], axis=1)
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
            asset_data = pd.merge(result_df[['Field (Discovery)', 'AssetID']],
                                  df2[['AssetName', 'Country_Name', 'Region', 'Constituent Entity']],
                                  left_on=result_df['Field (Discovery)'].str.lower(), right_on=df2['AssetName'].str.lower(),
                                  how='left')
            if i == 'Crude Oil':
                prod_data = pd.merge(result_df[['Field (Discovery)']],
                                     df[['Field (Discovery)', 'Net - oil \n[mill Sm3]']],
                                     left_on=result_df['Field (Discovery)'].str.lower(),
                                     right_on=df['Field (Discovery)'].str.lower(), how='left')
                prod_data = prod_data.rename(columns={'Net - oil \n[mill Sm3]': 'Production'})
            elif i == 'Natural Gas':
                prod_data = pd.merge(result_df[['Field (Discovery)']],
                                     df[['Field (Discovery)', 'Net - gas \n[bill Sm3]']],
                                     left_on=result_df['Field (Discovery)'].str.lower(),
                                     right_on=df['Field (Discovery)'].str.lower(), how='left')
                prod_data = prod_data.rename(columns={'Net - gas \n[bill Sm3]': 'Production'})
            elif i == 'NGL':
                prod_data = pd.merge(result_df[['Field (Discovery)']],
                                     df[['Field (Discovery)', 'Net - NGL \n[mill Sm3]']],
                                     left_on=result_df['Field (Discovery)'].str.lower(),
                                     right_on=df['Field (Discovery)'].str.lower(), how='left')
                prod_data = prod_data.rename(columns={'Net - NGL \n[mill Sm3]': 'Production'})
            elif i == 'Condensate':
                prod_data = pd.merge(result_df[['Field (Discovery)']],
                                     df[['Field (Discovery)', 'Net - condensate \n[mill Sm3]']],
                                     left_on=result_df['Field (Discovery)'].str.lower(),
                                     right_on=df['Field (Discovery)'].str.lower(), how='left')
                prod_data = prod_data.rename(columns={'Net - condensate \n[mill Sm3]': 'Production'})

            asset_data.drop(['key_0'], axis=1, inplace=True)
            prod_data.drop(['key_0'], axis=1, inplace=True)
            final_data = pd.merge(asset_data, prod_data, left_on=asset_data['AssetName'].str.lower(),
                                  right_on=prod_data['Field (Discovery)_x'].str.lower(), how='left')
            upload_df['Assetid'] = final_data['AssetID'].astype('int')
            upload_df['Field Name'] = final_data['Field (Discovery)']
            upload_df['Region'] = final_data['Region']
            upload_df['Country'] = final_data['Country_Name']
            upload_df['Constituent Entity'] = final_data['Constituent Entity']
            upload_df['Production Case Type'] = 'Base Case'
            upload_df['Production Commodity'] = i

            if i == 'Natural Gas':
                upload_df['Production'] = final_data[final_data['Production']>=0]['Production']
                upload_df['Production Unit'] = 'bill Sm3'
            else:
                upload_df['Production'] = final_data[final_data['Production']>=0]['Production']
                upload_df['Production Unit'] = 'mill Sm3'
            upload_df['Production Period'] = datetime.now().year - 1
            upload_df[
                'Production Sources'] = 'https://pmgoperations.sharepoint.com/sites/OilandGasRATeam/Shared%20Documents/Fields%20Database/Field%20Sources/EUOC/Norway/Sustain%202023/Production/Norway_field_production_yearly.xlsx'
            upload_df.dropna(subset=['Production'], inplace=True)
            output_file_path = os.path.join(folder_path,f'output_{i}_{date.today()}.xlsx')
            updated_upload = pd.concat([upload_df, updated_upload], ignore_index=True)
            result_df.to_excel(output_file_path, index=False)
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
        updated_upload['Production Commodity'] = pd.Categorical(updated_upload['Production Commodity'], categories=['Crude Oil','Natural Gas','NGL','Condensate'], ordered=True)
        updated_upload.sort_values(by=['Field Name','Production Commodity'], inplace=True)
        upload_file_path = os.path.join(folder_path,f'uploadable_sheet_{date.today()}.xlsx')
        updated_upload.to_excel(upload_file_path, index=False)
        print("Output file exported")
        shutil.rmtree(ref_folder)
        print(Colors.GREEN + "Program executed successfully. Please find all files in 'Norway_Production_Yearly' folder on your Desktop"+Colors.RESET)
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





