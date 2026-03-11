import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from zipfile import ZipFile
import os
import time
from datetime import datetime, date
from glob import glob
import tkinter as tk
from tkinter import messagebox
import shutil


root = tk.Tk()
#--------------------------------------------------------------------------------------------------------------
def main_code():
    dir = os.path.expanduser('~') + '\\Downloads'
    min_dir = os.path.expanduser('~')+r'\OneDrive - GlobalData PLC\Desktop\Ministry_Downloads'
    if not os.path.exists(min_dir):
        os.makedirs(min_dir)
        print("\033[3m\033[1m\033[94m New Folder Created on Desktop to save ministry file...\033[0m")
    ###To download file from ministry:
    chrome_options = webdriver.ChromeOptions()
    prefs = {"download.default_directory": dir}
    chrome_options.add_experimental_option("prefs", prefs)
    chrome_options.add_argument('--headless')
    driver = webdriver.Chrome(options=chrome_options)

    try:
        driver.get('https://factpages.sodir.no/en/field/TableView/Investment/YearlyByField')
        time.sleep(3)
        print("Opened Investments table in the Webpage.....")
    except:
        print("Error with the ministry site !")
    if driver.find_element(By.XPATH, '//*[@id="title-and-controls"]/div/a[1]'):
        driver.find_element(By.XPATH, '//*[@id="title-and-controls"]/div/a[1]').click()
        print("clicked on Investments data Dump File from ministry site....")
        time.sleep(30)
        print("Ministry File downloaded")
    else:
        print("Error with the ministry site")
    ministry_file = max([os.path.join(root, f) for root, dirs, files in os.walk(dir) for f in files if f.lower().endswith('.xlsx')],
        key=os.path.getctime)
    driver.quit()
    print(f"\033[1m\033Investments Data successfully downloaded from ministry site and the file location is : {ministry_file}\033[0m")
    investments_df = pd.read_excel(ministry_file)
    print("Reading Investments file as a Dataframe")
    currency='NOK'
    unit='Million'
    Expenditure_Type='Dev Capex'
    years_in_ministry_file = investments_df['Year'].unique().tolist()
    #----------------------------------------------------------------------------------------------------
    while True:
        try:
            current_year = int(input("\033[1m\033[3m\033[43m\033[30mType your choice of year for filtration in ministry file and press Enter key: ===> \033[0m"))
            print(100 * "\033[1m*\033[0m")  # Simulate larger text with more asterisks
            if current_year in years_in_ministry_file:
                investments_df = investments_df[investments_df['Year'] == current_year]
                print(f"\033[1m\033[92mData filtered to {current_year} year in ministry file\033[0m")
                break
            else:
                print("\033[1m\033[91mThis year doesn't exist in the current production data. Enter a valid year !!!.\033[0m")
                print("\033[3m\033[1m\033[94mNOTE: Data Available for the following years only.So pick one among them...\033[0m")
                print('\033[3m\033[1m{}\033[0m'.format(years_in_ministry_file))
        except ValueError:
            print("\033[1m\033[91mPlease enter a valid integer for the year.\033[0m")

    with ZipFile(
            max([os.path.join(root, f) for root, dirs, files in os.walk(dir) for f in files if f.lower().endswith(".zip")],
                key=os.path.getctime), 'r') as zObject:
        zObject.extractall(path=dir)
    print("Database Extract(zip file) is fetched...")
    print("----"*50)
    #--------------------------------------------------------------------------------------------------------------------------------------
    #negative capex assets
    negative_capex_rows = investments_df[(investments_df['Investments [mill NOK nominal values]']<0 )& (investments_df['Year']==current_year)]
    negative_capex_assets=negative_capex_rows[['Field']]
    negative_capex_assets = set(negative_capex_assets['Field'])
    negative_capex_assets=pd.DataFrame(negative_capex_assets)
    #--------------------------------------------------------------------------------------------------------------------------------------
    #--------------------------------------------------------------------------------------------------------------------------------------
    #zero capex assets
    zero_capex_rows = investments_df[(investments_df['Investments [mill NOK nominal values]']==0 )& (investments_df['Year']==current_year)]
    zero_capex_assets=zero_capex_rows[['Field']]
    zero_capex_assets = set(zero_capex_assets['Field'])
    zero_capex_assets=pd.DataFrame(zero_capex_assets)
    # -----------------------------------------------------------------------------------------------------------------------------------------
    ref_folder = ("\\".join(max([os.path.join(root, d) for root, dirs, files in os.walk(dir) for d in dirs], key=os.path.getctime).split("\\")))
    gd_assets = glob(os.path.join(ref_folder, '*'))[0]
    gd_assets_df = pd.read_csv(gd_assets,encoding='latin-1')
    prod_extract = glob(os.path.join(ref_folder, '*'))[6]
    prod_extract_df = pd.read_csv(prod_extract,encoding='latin-1')
    prod_extract_Norway_df = prod_extract_df[(prod_extract_df['Country_Name']=='Norway')]
    invest_df_asset_set = set( investments_df['Field'].str.lower().str.strip())
    prod_df_norway_set= set(prod_extract_Norway_df['AssetName'].str.lower().str.strip())
    new_assets = invest_df_asset_set - prod_df_norway_set
    new_assets=pd.DataFrame(new_assets)
    # --------------------------------------------------------------------------------------------------------------------------------------------
    gd_assets_norway = gd_assets_df[gd_assets_df['Country_Name']=='Norway']
    status_df = pd.merge(investments_df,gd_assets_norway,
                         left_on =investments_df['Field'].str.lower(),
                         right_on = gd_assets_norway['AssetName'].str.lower(),how='left',indicator=True)
    asset_id_df = status_df.filter(['AssetID', 'AssetName','Investments [mill NOK nominal values]'])
    status_df.drop(columns=['key_0'],inplace=True)
    status_1='Abandoned'
    result_values_abon = status_df.loc[status_df['Status'] == status_1, 'AssetName']
    result_values_abon=pd.DataFrame(set(result_values_abon))
    status_2='Discovered'
    result_values_disc = status_df.loc[status_df['Status'] == status_2, 'AssetName']
    result_values_disc=pd.DataFrame(set(result_values_disc))
    exception_file=min_dir+f'/Exceptions_sheet_{date.today()}.xlsx'
    with pd.ExcelWriter(path=exception_file,engine='xlsxwriter') as writer:
        if not new_assets.empty:
            new_assets.to_excel(writer,sheet_name='New Assets',index=False,header=['Assets_absent_in_Database or New_Assets'])
        else:
            "Note: No new assets were detected in Ministry file..."
        if not result_values_abon.empty:
            result_values_abon.to_excel(writer,sheet_name='Abandoned Assets',index=False,header=['Assets with Status Abandoned'])
        else:
            print("Note: No Abondoned statused assets exists.So such assets won't reflect in exceptions sheet...")
        if not result_values_disc.empty:
            result_values_disc.to_excel(writer,sheet_name='Discovered Assets',index=False,header=['Assets with status Discovered'])
        else:
            print("Note: No Discovered statused asset exists.So such assets won't reflect in exceptions sheet...")
        if not negative_capex_rows.empty:
            negative_capex_assets.to_excel(writer,sheet_name='Negative CAPEX Assets',index=False,header=['Assets with Negative CAPEX'])
        else:
            print("Note: No Asset with Negative CAPEX exists in ministry file.So such assets won't reflect in exceptions sheet...")
        if not zero_capex_assets.empty:
            zero_capex_assets.to_excel(writer,sheet_name='Zero CAPEX Assets',index=False,header=['Assets with Zero CAPEX'])
        else:
            print("Note: No Asset with Zero CAPEX exists in ministry file.So such assets won't reflect in exceptions sheet...")
    print(f"\033[1m\033[92mException File Generated in Ministry_Downloads on Desktop\033[0m")

    ###Creation of uploadable sheet
    upload_sheet_df = pd.DataFrame(
        columns=['AssetID','AssetName','Country','Expenditure Type','Year','Expenditure Period','Currency','Value','Unit','Source','Notes'])
    # # asset_id_df = status_df.filter(['AssetID', 'AssetName','Country_Name','Investments [mill NOK nominal values]'])

    uploadable_file=min_dir+f'/Uploadable_sheet_{date.today()}.xlsx'
    status_df = status_df[(status_df['Status']!='Abandoned') & (status_df['Country_Name']=='Norway') & (status_df['Investments [mill NOK nominal values]']>0)]
    upload_sheet_df['AssetID']=status_df['AssetID']
    upload_sheet_df['AssetName']=status_df['AssetName']
    upload_sheet_df['Country']=status_df['Country_Name']
    upload_sheet_df['Value']=status_df['Investments [mill NOK nominal values]']
    upload_sheet_df['Year']=status_df['Year']
    upload_sheet_df['Expenditure Type']=Expenditure_Type
    upload_sheet_df['Currency']=currency
    upload_sheet_df['Unit']=unit

    with pd.ExcelWriter(path=uploadable_file,engine='xlsxwriter') as writer:
        upload_sheet_df.to_excel(writer, sheet_name='Uploadable_sheet', index=False)
    print(f"\033[1m\033[92mUploadable Sheet Generated in Ministry_Downloads on Desktop\033[0m")
    shutil.rmtree(ref_folder)
    root.destroy()

def show_yes_message():
    messagebox.showinfo("Message!!!", "Click Ok to proceed to next process")
    main_code()

def show_no_message():
    messagebox.showinfo("Message!!!", "Download the zipfile before proceeding. After Downloading the zipfile Please PRESS YES in Dialouge Box")
    main_code()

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

