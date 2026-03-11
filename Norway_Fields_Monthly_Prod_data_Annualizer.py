import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from zipfile import ZipFile
import os
import time
from datetime import datetime, date
from glob import glob
import shutil
#--------------------------------------------------------------------------------------------------------------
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
# Add the '--headless' option to run Chrome in headless mode (without GUI)

try:
    driver.get('https://factpages.sodir.no/en/field/TableView/Production/Saleable/Monthly')
    time.sleep(3)
    print("Opened Webpage.....")
except:
    print("Error with the ministry site !")
time.sleep(3)
# download_button = driver.find_element(By.XPATH, '//*[@id="title-and-controls"]/div/a[1]')
if driver.find_element(By.XPATH, '//*[@id="title-and-controls"]/div/a[1]'):
    driver.find_element(By.XPATH, '//*[@id="title-and-controls"]/div/a[1]').click()
    print("clicked on monthly Production data Dump File from ministry site....")
else:
    print("Error with the ministry site")
time.sleep(3)
ministry_file = max([os.path.join(root, f) for root, dirs, files in os.walk(dir) for f in files if f.lower().endswith('.xlsx')],
    key=os.path.getctime)
# print(f"Ministry_file location is : {ministry_file}")
driver.quit()
print(f"\033[1m\033Field Data successfully downloaded from ministry site and the file location is : {ministry_file}\033[0m")
filtered_data = pd.read_excel(ministry_file)
print("Reading the ministry file as Dataframe")
print(filtered_data.head(9))
years_in_ministry_file = filtered_data['Year'].unique().tolist()
#----------------------------------------------------------------------------------------------------
while True:
    try:
        current_year = int(input("\033[1m\033[3m\033[43m\033[30mEnter your choice of year for filtration in ministry file: ===> \033[0m"))
        print(100 * "\033[1m*\033[0m")  # Simulate larger text with more asterisks
        if current_year in years_in_ministry_file:
            filtered_data = filtered_data[filtered_data['Year'] == current_year]
            print(f"\033[1m\033[92mData filtered to {current_year} year in ministry file\033[0m")
            break  # Break out of the loop if a valid year is entered
        else:
            print("\033[1m\033[91mThis year doesn't exist in the current production data. Enter a valid year !!!.\033[0m")
            print("\033[3m\033[1m\033[94mNOTE: Data Available for the following years only.So pick one among them...\033[0m")
            print('\033[3m\033[1m{}\033[0m'.format(years_in_ministry_file))
    except ValueError:
        print("\033[1m\033[91mPlease enter a valid integer for the year.\033[0m")
# annualized_data = annualized_data.groupby('Field (Discovery)')[
#     ['Net - oil \n[mill Sm3]', 'Net - gas \n[bill Sm3]', 'Net - NGL \n[mill Sm3]',
#      'Net - condensate \n[mill Sm3]']].mean() * 12
grouped_data = filtered_data.groupby('Field (Discovery)')[     ['Net - oil \n[mill Sm3]', 'Net - gas \n[bill Sm3]', 'Net - NGL \n[mill Sm3]',      'Net - condensate \n[mill Sm3]']].mean() * 12
annualized_data = pd.DataFrame(grouped_data).reset_index()

annualized_data.columns =['Field (Discovery)',
                    'Net - oil \n[mill Sm3]', 'Net - gas \n[bill Sm3]', 'Net - NGL \n[mill Sm3]',
                     'Net - condensate \n[mill Sm3]']
#========================================================
annualized_data.to_excel(min_dir+ f'\\Annualized_Production_Data_{date.today()}.xlsx')
print("Annualized Production File Generated...")
print("\033[1m\033[94mAnnualization of Production Data Completed in the ministry file .Now Processing further steps.....\033[0m")
with ZipFile(
        max([os.path.join(root, f) for root, dirs, files in os.walk(dir) for f in files if f.lower().endswith(".zip")],
            key=os.path.getctime), 'r') as zObject:
    zObject.extractall(path=dir)
print("Zip File (Downloaded from sharepoint) is fetched ...")
print("===="*50)
ref_folder = ("\\".join(max([os.path.join(root, d) for root, dirs, files in os.walk(dir) for d in dirs], key=os.path.getctime).split("\\")))
print(ref_folder)
gd_assets = glob(os.path.join(ref_folder, '*'))[0]
prod_extract = glob(os.path.join(ref_folder, '*'))[6]
df2 = pd.read_csv(gd_assets, encoding='latin-1')
df2 = df2[df2['Country_Name']=='Norway']
# print(annualized_data.head(8),type(annualized_data))
case4 = annualized_data[(annualized_data.iloc[:, 2:6] == 0).all(axis=1)]['Field (Discovery)']
case4 = case4.rename('Case4: Asset is Producing in database but not giving the production')
case2_col = pd.Series()
case3_col = pd.Series()
updated_upload = pd.DataFrame()
for i in ["Crude Oil", "NGL", "Natural Gas", "Condensate"]:
    print(f"\033[3m\033[1m\033[94mDeriving Error cases for commodity: {i}\033[0m")
    df3_orig = pd.read_csv(prod_extract, encoding='latin-1')
    # if i in ["Crude Oil", "NGL", "Natural Gas", "Condensate"] and i != 'Crude Oil & Natural Gas':
    df3 = df3_orig[(df3_orig['Country_Name'] == 'Norway') & (df3_orig['Period_Yr'] == datetime.now().year-2) & (df3_orig['Commodity'] == i)]
    result_df = pd.merge(annualized_data['Field (Discovery)'], df2[['AssetName', 'AssetID']],
                         left_on=annualized_data['Field (Discovery)'].str.lower(), right_on= df2['AssetName'].str.lower(), how='left')
    result_df.drop(columns=['key_0','AssetName'],axis=1, inplace=True)
    case1 = result_df.loc[pd.isna(result_df['AssetID']), 'Field (Discovery)']
    case1.dropna(inplace = True)
    case1 = case1.rename('Case1: Field Not in Database')
    if i == 'Crude Oil':
        status_case = pd.merge(annualized_data[['Field (Discovery)','Net - oil \n[mill Sm3]']],df2[['AssetName','Status']],
                               left_on=annualized_data['Field (Discovery)'].str.lower(), right_on=df2['AssetName'].str.lower(),
                               how='left')
        case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Net - oil \n[mill Sm3]'] != 0)]
        case3 = status_case[(status_case['Status'] == 'Discovered') | (status_case['Status'] == 'Announced') | (
                status_case['Status'] == 'Stalled') | (status_case['Status'] == 'Planned') & (status_case['Net - oil \n[mill Sm3]'] != 0)]
        crude_oil = pd.merge(annualized_data[['Field (Discovery)', 'Net - oil \n[mill Sm3]']],
                             result_df['Field (Discovery)'],
                             left_on=annualized_data['Field (Discovery)'].str.lower(),
                             right_on=result_df['Field (Discovery)'].str.lower(),
                             how='left')
        result_df[f'Production_from_ministry_{current_year}'] = crude_oil.iloc[:, 2]

    elif i == 'Natural Gas':
        status_case = pd.merge(annualized_data[['Field (Discovery)', 'Net - gas \n[bill Sm3]']], df2[['AssetName', 'Status']],
                               left_on=annualized_data['Field (Discovery)'].str.lower(), right_on=df2['AssetName'].str.lower(),
                               how='left')
        case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Net - gas \n[bill Sm3]'] != 0)]
        case3 = status_case[(status_case['Status'] == 'Discovered') | (status_case['Status'] == 'Announced') | (
                status_case['Status'] == 'Stalled') & (status_case['Net - gas \n[bill Sm3]'] != 0)]
        crude_oil = pd.merge(annualized_data[['Field (Discovery)', 'Net - gas \n[bill Sm3]']],
                             result_df['Field (Discovery)'],
                             left_on=annualized_data['Field (Discovery)'].str.lower(),
                             right_on=result_df['Field (Discovery)'].str.lower(),
                             how='left')
        result_df[f'Production_from_ministry_{current_year}'] = crude_oil.iloc[:, 2]

    elif i == 'NGL':
        status_case = pd.merge(annualized_data[['Field (Discovery)', 'Net - NGL \n[mill Sm3]']], df2[['AssetName', 'Status']],
                               left_on=annualized_data['Field (Discovery)'].str.lower(), right_on=df2['AssetName'].str.lower(),
                               how='left')
        case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Net - NGL \n[mill Sm3]'] != 0)]
        case3 = status_case[(status_case['Status'] == 'Discovered') | (status_case['Status'] == 'Announced') | (
                status_case['Status'] == 'Stalled') & (status_case['Net - NGL \n[mill Sm3]'] != 0)]
        crude_oil = pd.merge(annualized_data[['Field (Discovery)', 'Net - NGL \n[mill Sm3]']],
                             result_df['Field (Discovery)'],
                             left_on=annualized_data['Field (Discovery)'].str.lower(),
                             right_on=result_df['Field (Discovery)'].str.lower(),
                             how='left')
        result_df[f'Production_from_ministry_{current_year}'] = crude_oil.iloc[:, 2]

    elif i == 'Condensate':
        status_case = pd.merge(annualized_data[['Field (Discovery)', 'Net - condensate \n[mill Sm3]']], df2[['AssetName', 'Status']],
                               left_on=annualized_data['Field (Discovery)'].str.lower(), right_on=df2['AssetName'].str.lower(),
                               how='left')
        case2 = status_case[(status_case['Status'] == 'Abandoned') & (status_case['Net - condensate \n[mill Sm3]'] != 0)]
        case3 = status_case[(status_case['Status'] == 'Discovered') | (status_case['Status'] == 'Announced') | (
                status_case['Status'] == 'Stalled') | (status_case['Status'] == 'Planned') & (status_case['Net - condensate \n[mill Sm3]'] != 0)]
        crude_oil = pd.merge(annualized_data[['Field (Discovery)', 'Net - condensate \n[mill Sm3]']],
                             result_df['Field (Discovery)'],
                             left_on=annualized_data['Field (Discovery)'].str.lower(),
                             right_on=result_df['Field (Discovery)'].str.lower(),
                             how='left')
        result_df[f'Production_from_ministry_{current_year}'] = crude_oil.iloc[:, 2]

    prod_crude = pd.merge(df3[['AssetName', 'Production', 'Unit', 'Sources']],
                          result_df[['Field (Discovery)']],
                          left_on=df3['AssetName'].str.lower(), right_on=result_df['Field (Discovery)'].str.lower(),
                          how='left')
    result_df = pd.merge(result_df[['Field (Discovery)', 'AssetID', f'Production_from_ministry_{datetime.now().year-1}']],
                         prod_crude[['AssetName', 'Production', 'Unit', 'Sources']],
                         left_on=result_df['Field (Discovery)'].str.lower(),
                         right_on=prod_crude['AssetName'].str.lower(),
                         how='left')
    result_df.drop(['key_0', 'AssetName'], axis=1, inplace=True)
    result_df.drop_duplicates(inplace=True)
    result_df.rename(columns={'Production':f'Production_from_database_{datetime.now().year-2}'}, inplace=True)


    if i == 'Natural Gas':
        result_df['Previous_year_prod_[billSM3]'] = result_df.apply(
            lambda row: (
                row[f'Production_from_database_{datetime.now().year-2}'] * 166667 * 1.699 * 10 ** (-7) if row['Unit'] == 'Bcf' else
                row[f'Production_from_database_{datetime.now().year-2}'] * 5.886 * 1.699 * 10 ** (-7) if row['Unit'] == 'KSM3' else
                row[f'Production_from_database_{datetime.now().year-2}'] * 0.167 * 1.699 * 10 ** (-7) if row['Unit'] == 'Mcf' else
                row[f'Production_from_database_{datetime.now().year-2}'] * 166.67 * 1.699 * 10 ** (-7) if row['Unit'] == 'MMcf' else
                row[f'Production_from_database_{datetime.now().year-2}'] * 1.699 * 10 ** (-7) if row['Unit'] == 'Boe' else
                row[f'Production_from_database_{datetime.now().year-2}'] * 60873.66667 * 1.699 * 10 ** (-7) if row['Unit'] == 'mmcfd' else
                row[f'Production_from_database_{datetime.now().year-2}']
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
                row[f'Production_from_database_{datetime.now().year-2}'] * 1.5898 * 10 ** (-7) if row['Unit'] == 'Barrels' else
                row[f'Production_from_database_{datetime.now().year-2}'] * 1.5898 * 10 ** (-7) * 365.242 if row['Unit'] == 'bd' else
                row[f'Production_from_database_{datetime.now().year-2}'] * 1.5898 * 10 ** (-7) if row['Unit'] == 'Boe' else
                row[f'Production_from_database_{datetime.now().year-2}']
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
    case5 = case5.rename('Case5: Production value less than 0')
    if i == 'Natural Gas':
        case6 = result_df[(result_df[f'Production_from_ministry_{current_year}'] == 0) &
                          ((result_df['Previous_year_prod_[billSM3]'] == 0) | (
                              result_df['Previous_year_prod_[billSM3]'].isnull()))]['Field (Discovery)']
        case6 = case6.rename('Case6: Production of last 2 years is zero')
    else:
        case6 = result_df[(result_df[f'Production_from_ministry_{current_year}'] == 0) &
                          ((result_df['Previous_year_prod_[mill Sm3]'] == 0) | (
                              result_df['Previous_year_prod_[mill Sm3]'].isnull()))]['Field (Discovery)']
        case6 = case6.rename('Case6: Production of last 2 years is zero')
    result_df = result_df[~result_df['Field (Discovery)'].isin(
        pd.concat([case1, case2['Field (Discovery)'], case3['Field (Discovery)'], case4, case5, case6]))]
    print("----"*50)
    col2 = case2.iloc[:, 1].reset_index(drop=True)
    col2.dropna(inplace = True)
    case2_col = case2_col._append(col2, ignore_index=True)
    case2_col = case2_col.rename('Case2: Asset is Abandoned in database but giving the production')
    col3 = case3.iloc[:, 1].reset_index(drop=True)
    col3.dropna(inplace=True)
    case3_col = case3_col._append(col3, ignore_index=True)
    case3_col = case3_col.rename('Case3: Asset is Stalled, Discovered, Announced in database but giving the production')

    new_df = pd.concat([case1, case2_col, case3_col, case4, case5, case6], axis=1)
    new_df = new_df.reset_index(drop=True)
    new_df.drop_duplicates(inplace=True)
    new_df = new_df.reset_index(drop=True)

error_cases_path =min_dir +f'\\Error_cases_Annualized_{date.today()}.xlsx'
new_df.to_excel(error_cases_path)
print("\033[1m\033[91m...Error file generated in Ministry_Downloads folder on desktop...\033[0m")
shutil.rmtree(ref_folder)
print("\033[1m\033[92mProgram executed successfully ...\033[0m")




