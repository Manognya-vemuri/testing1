##Download ZIPFile from sharepoint before starting to run this code from below link#####
##https://pmgoperations.sharepoint.com/sites/OilandGasRAGlobalAnalystTeam-UpstreamNYLONTeam/Shared%20Documents/Forms/AllItems.aspx?ga=1&isAscending=false&id=%2Fsites%2FOilandGasRAGlobalAnalystTeam%2DUpstreamNYLONTeam%2FShared%20Documents%2FUpstream%20NYLON%20Team%2FDATABASE%20EXTRACT&sortField=Modified&viewid=e037c365%2D550a%2D4cac%2Db897%2Db769b7b77f13%27


import numpy as np
import pandas as pd
import xlrd
from selenium import webdriver
from selenium.webdriver.common.by import By
from zipfile import ZipFile
from selenium.webdriver.chrome.service import Service
import os
import time
from datetime import datetime, date
from glob import glob
import shutil
import tkinter as tk
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
import time
from selenium.webdriver.chrome.options import Options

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
    folder_path = os.path.expanduser('~') + '\\OneDrive - GlobalData PLC\\Desktop\\Norway_Equity'
    if not os.path.exists(folder_path):
        os.makedirs(folder_path)
    ##To download file from ministry:
    chrome_options = webdriver.ChromeOptions()
    prefs = {"download.default_directory": dir}
    chrome_options.add_experimental_option("prefs", prefs)
    chrome_options.add_argument('--headless')
    driver = webdriver.Chrome(options=chrome_options)
    #Operator page
    try:
        driver.get('https://factpages.sodir.no/en/field/TableView/Operators')
        print("Opened Operators page")
        time.sleep(5)
    except:
        print("Unable to access ministry page")

    try:
        driver.find_element(By.XPATH, '//*[@id="title-and-controls"]/div/a[1]').click()
        time.sleep(30)
    except:
        print("Ministry page format must have changed, please check")
    #Licensees Page
    try:
        driver.get('https://factpages.sodir.no/en/field/TableView/Licensees')
        print("Opened Licensees page")
        time.sleep(5)
    except:
        print("Unable to access ministry page")

    try:
        driver.find_element(By.XPATH, '//*[@id="title-and-controls"]/div/a[1]').click()
        time.sleep(30)

    except:
        print("Ministry page format must have changed, please check")
        print("git_test1")
    ministry_file = sorted([os.path.join(root, f) for root, dirs, files in os.walk(dir) for f in files if f.lower().endswith('.xlsx')], key=os.path.getctime, reverse=True)[:2]
    driver.quit()
    lic = pd.read_excel(ministry_file[0])
    lic = lic[lic['Date licensee to'].isnull()]
    op = pd.read_excel(ministry_file[1])
    print("Field engine data successfully downloaded from ministry site")
    op_ = op[['Field name', 'Company name','Operatorship from']].sort_values('Operatorship from').groupby(['Field name']).tail(1).reset_index(drop=True)
    op_now = pd.DataFrame(op_).reset_index(drop=True)
    op_now.columns = ['Field name','Operator name', 'Operatorship from']
    zip_folder = input("\033[1m\033[3m\033[43m\033[30mEnter extracted folder name here: \033[0m")
    ref_folder = dir +'\\'+zip_folder+'\\'+zip_folder.split(" ")[0]
    gd_assets = glob(os.path.join(ref_folder, '*'))[0]
    equity_extract = glob(os.path.join(ref_folder, '*'))[1]
    df3 = pd.read_csv(gd_assets, encoding='latin-1')
    df3 = df3[df3['Country_Name']=='Norway']
    df4 = pd.read_csv(equity_extract, encoding = 'latin-1')
    df4 = df4[df4['Country_Name']=='Norway']
    df4.drop('AssetID',axis=1, inplace=True)
    try:
        df4['Eq_Date'] = pd.to_datetime(df4['Eq_Date'],format='%d/%m/%Y')
    except:
        df4['Eq_Date'] = pd.to_datetime(df4['Eq_Date'], format='%d-%m-%Y')
    df4['Eq_Date_updated'] = df4['Eq_Date'].dt.strftime('%d/%m/%Y')
    equity_ = df4[['AssetName','Equity','Eq_Percentage','Eq_Date']].sort_values('Eq_Date').groupby(['AssetName']).tail().reset_index(drop=True)
    equity = pd.DataFrame(equity_).reset_index(drop=True)
    equity.columns = ['AssetName','Equity','Eq_Percentage','Eq_Date']
    equity['Equity'] = equity['Equity'].apply(lambda x: x.replace('"',''))
    equity.sort_values('AssetName', inplace=True)
    result_df = pd.merge(lic['Field name'], df3[['AssetName', 'AssetID']],
                left_on=lic['Field name'].str.lower(), right_on= df3['AssetName'].str.lower(), how='left')
    result_df.drop(columns=['key_0','AssetName'],axis=1, inplace=True)
    case1 = result_df.loc[pd.isna(result_df['AssetID']), 'Field name']
    case1.dropna(inplace = True)
    case1 = case1.rename('Field Not in Database')
    # ###Creation of uploadable sheet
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
                          df3[['AssetName', 'Country_Name', 'Region', 'Constituent Entity']],
                          left_on=result_df['Field name'].str.lower(), right_on=df3['AssetName'].str.lower(),
                          how='left')

    prod_data = pd.merge(result_df[['Field name']],
                             lic[['Field name', 'Company name','Company share [%]','Date licensee to']],
                             left_on=result_df['Field name'].str.lower(),
                             right_on=lic['Field name'].str.lower(), how='left')
    asset_data.drop(['key_0'], axis=1, inplace=True)
    prod_data = prod_data[prod_data['Date licensee to'].isnull()]
    prod_data.drop(['key_0','Date licensee to','Field name_y'], axis=1, inplace=True)
    prod_data.rename({'Field name_x':'Field name'}, axis=1, inplace=True)
    merged_data = pd.merge(asset_data, prod_data, left_on=asset_data['AssetName'].str.lower(),
                          right_on=prod_data['Field name'].str.lower(), how='left')
    merged_data.drop(['key_0','Field name_x'], axis=1, inplace=True)
    merged_data.rename({'Field name_y':'Field name'}, axis=1, inplace=True)
    final_data = pd.merge(merged_data, op_now[['Field name','Operator name']], left_on=merged_data['AssetName'].str.lower(),
                          right_on=op_now['Field name'].str.lower(), how='left')
    final_data.drop(['key_0','Field name_x'], axis=1, inplace=True)
    final_data.rename({'Field name_y':'Field name'}, axis=1, inplace=True)
    final_data.dropna(inplace=True)
    upload_df['Assetid'] = final_data['AssetID'].astype('int')
    upload_df['Field Name'] = final_data['Field name']
    upload_df['Region'] = final_data['Region']
    upload_df['Country'] = final_data['Country_Name']
    upload_df['Constituent Entity'] = final_data['Constituent Entity']
    upload_df['Participation Notes'] ='Equity reviewed on ' + str(date.today())
    upload_df['Participation Notes'] = 'https://pmgoperations.sharepoint.com/sites/OilandGasRATeam/Shared%20Documents/Fields%20Database/Field%20Sources/EUOC/Norway/Sustain%202023/Equity/field_licensee_hst%20(1).xlsx'
    upload_df['Operator Notes'] = upload_df['Participation Notes']
    upload_df['Operator '] = final_data['Operator name']
    upload_df['Operator Notes'] = 'Equity reviewed on ' + str(date.today())
    asset_names = upload_df['Field Name'].unique().tolist()
    row_count = 0
    upload_df['Participant dupe'] = final_data['Company name']
    for i in upload_df['Field Name']:
        if asset_names != None:
            if i in asset_names:
                participants = upload_df[upload_df['Field Name']==i]['Participant dupe'].unique().tolist()
                equity_participants = equity[equity['AssetName']==i]['Equity'].unique().tolist()
                upload_df.iloc[row_count, -6] = date.today()
                if upload_df.iloc[row_count,33] in participants:
                    upload_df.iloc[row_count, 26] = upload_df.iloc[row_count, 33]
                    participants.remove(upload_df.iloc[row_count,33])
                    for j in range(len(participants)):
                        upload_df.iloc[row_count+j+1, 26] = participants[j]
                        upload_df.iloc[row_count + j + 1, 33] = None
                else:
                    for j in range(len(participants)):
                        upload_df.iloc[row_count+j, 26] = participants[j]
                        upload_df.iloc[row_count + j + 1, 33] = None
                participants.clear()
                asset_names.remove(i)
        row_count += 1
    upload_df.drop('Participant dupe', axis=1, inplace=True)
    upload_df = pd.merge(upload_df,lic[['Field name','Date licensee from','Company name','Company share [%]']],
                            left_on= ['Field Name','Participant'], right_on=['Field name','Company name'])
    upload_df['Participation %'] = upload_df['Company share [%]']
    upload_df['Participation % (Production)'] = upload_df['Company share [%]']
    upload_df['Participation % (Costs)'] = upload_df['Company share [%]']
    upload_df.dropna(subset=['Participant'],inplace=True)
    upload_df.drop_duplicates(inplace=True)
    asset_names = upload_df['Field Name'].unique().tolist()
    updated_assets = []
    row_count=0
    for i in upload_df['Field Name']:
        if asset_names != None:
            if i in asset_names:
                participants = upload_df[upload_df['Field Name']==i]['Participant'].unique().tolist()
                equity_participants = equity[equity['AssetName'].str.upper()==i]['Equity'].unique().tolist()
                partcipant_percent = [round(i,1) for i in upload_df[upload_df['Field Name']==i]['Participation %'].unique().tolist()]
                equity_percent = [round(i,1) for i in equity[equity['AssetName'].str.upper()==i]['Eq_Percentage'].unique().tolist()]
                if (participants==equity_participants) and (partcipant_percent==equity_percent):
                    try:
                        chrome_options = webdriver.ChromeOptions()
                        prefs = {"download.default_directory": dir}
                        chrome_options.add_experimental_option("prefs", prefs)
                        chrome_options.add_argument('--headless')
                        driver = webdriver.Chrome(options=chrome_options)
                        driver.get("https://factpages.sodir.no/en/field/PageView/All")
                        driver.maximize_window()
                        time.sleep(3)
                        driver.find_element(By.XPATH, '//*[@id="search-button"]').click()
                        element = driver.find_element(By.XPATH, '//*[@id="search_field"]')
                        element.send_keys(i)
                        driver.find_element(By.XPATH, '//*[@id="search_field"]').send_keys(Keys.ENTER);
                        time.sleep(5)
                        eff_date =driver.find_element(By.XPATH,'//*[@id="description"]/div/div[2]/table/tbody/tr[5]/td[3]').text
                        for j in range(len(participants)):
                            upload_df.iloc[row_count+j,30] = eff_date
                        driver.quit()
                    except:
                        driver.quit()
                        print("\nScrapper stopped, launching again in 4 seconds...")
                        time.sleep(4)
                        driver = webdriver.Chrome()
                        time.sleep(3)
                        driver.get("https://factpages.sodir.no/en/field/PageView/All")
                        driver.maximize_window()
                        time.sleep(3)
                        driver.find_element(By.XPATH, '//*[@id="search-button"]').click()
                        element = driver.find_element(By.XPATH, '//*[@id="search_field"]')
                        element.send_keys(i)
                        driver.find_element(By.XPATH, '//*[@id="search_field"]').send_keys(Keys.ENTER);
                        time.sleep(5)
                        eff_date = driver.find_element(By.XPATH,
                                                       '//*[@id="description"]/div/div[2]/table/tbody/tr[5]/td[3]').text
                        for j in range(len(participants)):
                            upload_df.iloc[row_count + j, 30] = eff_date
                        driver.quit()
                else:
                    for j in range(len(participants)):
                        upload_df.iloc[row_count+j,30] =str(upload_df.iloc[row_count+j,-3]).split(" ")[0]
                    updated_assets.append(i)
                row_count+=len(participants)
                asset_names.remove(i)
    upload_df['Operator Effective Date']=upload_df['Participant Effective Date']
    assests = pd.Series(updated_assets).reset_index(drop=True)
    assests_to_update = pd.concat([assests,case1],axis=1)
    assests_to_update.columns = ['Asset Name','Filed name not in Database']
    assests_to_update.drop_duplicates(inplace=True)
    upload_df.drop(['Field name','Date licensee from','Company name','Company share [%]'],axis=1, inplace=True)
    assests_to_update_file_path = os.path.join(folder_path,f'assests_to_update_sheet_{date.today()}.xlsx')
    assests_to_update.to_excel(assests_to_update_file_path, index=False)
    upload_file_path = os.path.join(folder_path,f'uploadable_sheet_{date.today()}.xlsx')
    upload_df.to_excel(upload_file_path, index=False)
    print("Uploadable file exported")
    print(Colors.GREEN + "Program executed successfully."+Colors.RESET)
    root.destroy()

def show_yes_message():
    messagebox.showinfo("Message!!!", "Click Ok to proceed to next process")
    main_code()
    # root.destroy()
    sys.exit()

def show_no_message():
    messagebox.showinfo("Message!!!", "Download the zipfile before proceeding. After Downloading the zipfile, change format of Eq_Date to Short_date and Please PRESS YES in Dialouge Box")

# Create the main window

root.title("Prompt to check status of zipfile")

# Create and pack widgets
label = tk.Label(root, text="Did you download the latest zipfile from sharepoint and change format of Eq_Date in GD_Equity_Daily to Short_date?")
label.pack(pady=10)

# Button for Yes
yes_button = tk.Button(root, text="Yes", command=show_yes_message)
yes_button.pack(side=tk.LEFT, padx=10)

# Button for No
no_button = tk.Button(root, text="No", command=show_no_message)
no_button.pack(side=tk.RIGHT, padx=10)

root.mainloop()
