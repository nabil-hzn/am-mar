import functions_framework
from google.cloud import storage
import json
from google.oauth2 import service_account
import io
from googleapiclient.discovery import build
import googleapiclient.http
from google.cloud import bigquery
import os
import datetime
from dateutil.relativedelta import relativedelta
import pandas as pd
import re
import numpy as np

@functions_framework.http
def hello_http(request):
    date =(datetime.date.today()+relativedelta(months=-1))
    py_date =(datetime.date.today()+relativedelta(months=-1)+relativedelta(years=-1))
    year = date.year
    date2 = datetime.date.today()+relativedelta(months=-0)
    year2 = date2.year
    month_PL = date2.strftime("%m. %b %Y")
    month = date.strftime("%m")

    client = storage.Client()
    bucket_name = 'mpl_asset_management'
    key_file = 'mplgcp-81d3f19882cb.json'
    DRIVE_SCOPES = ['https://www.googleapis.com/auth/drive.readonly']

    bucket = client.bucket(bucket_name)
    key = bucket.blob(key_file)
    credentials_json = key.download_as_bytes()
    credentials_info = json.loads(credentials_json)
    creds =  service_account.Credentials.from_service_account_info(credentials_info, scopes=DRIVE_SCOPES)
    drive_service = build("drive", "v3", credentials=creds)

    folder_id = '1bUqmBCe1o9zrOyCKB3KYMMayPJins32g'
    folder_name = f'Monthly_Asset_Review/Input/P&L/{year}/{month}/'

    a = 0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == str(year2):
                folder_id = file['id']
                print(file_name)
            if file_name == month_PL:
                folder_id = file['id']
                print(file_name)
            elif file_name == "Finance":
                folder_id = file['id']
                print(file_name)
            elif file_name == "Property P&L to send out":
                folder_id = file['id']
                print(file_name)
        a = a + 1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if "MPPL" not in file_name and "Property P&L" in file_name and "folder" not in file_type:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    df_final = pd.DataFrame()

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        print(file_name)
        if "Property" in file_name and "budget" not in file_name and "MPPL" not in file_name and ").xlsx" not in file_name and "R1.xlsx" not in file_name and "R2.xlsx" not in file_name and "R3.xlsx" not in file_name and "R4.xlsx" not in file_name and "R5.xlsx" not in file_name and "R6.xlsx" not in file_name:
            property = re.search(r"(.*)\s-\s(.*)\.xlsx", file_name).group(2)
            file_content = file.download_as_bytes()
            df = pd.read_excel(io.BytesIO(file_content), skiprows=2, header = 1)
            df = df.iloc[[3, 21], :]
            df = df.iloc[:, [1, 2, 5, 8, 9, 12 , 15]]
            df = df.rename(columns={df.columns[0]: "Parameter",
                            df.columns[1]: "PY Actual",
                            df.columns[2]: "CY Budget",
                            df.columns[3]: "CY Actual",
                            df.columns[4]: "PY Actual",
                            df.columns[5]: "CY Budget",
                            df.columns[6]: "CY Actual"})
            df_ytd =df.iloc[:,[0,4,5,6]]
            df_ytd['Parameter'] = df_ytd['Parameter'].replace({'Grand Total': 'Revenue - YTD',
                                                            'Net Operating Income': 'Net Property Income - YTD'})
            df = pd.concat([df.iloc[:,[0,1,2,3]], df_ytd], ignore_index=True)
            df['Property'] = property.strip()
            df['Property'] = df['Property'].replace({"VDR 16 units": "VDR",
                                                    "VDR 16 Units": "VDR",
                                                        "Hana" : "HANA",
                                                        "Ardmore" : "AR"})
            df['Parameter'] = df['Parameter'].replace('Grand Total', 'Revenue')
            df['Period'] = datetime.datetime(year,date.month,1)
            df_final = pd.concat([df_final, df], ignore_index=True)

    df_final["Parameter"] = df_final["Parameter"].str.replace("Operating", "Property")
    df_final = df_final[df_final['CY Actual']!= 0]
    df_final = df_final[df_final['CY Actual'].notnull()]

    print("P&L Property")

    folder_id = '1bUqmBCe1o9zrOyCKB3KYMMayPJins32g'
    folder_name = f'Monthly_Asset_Review/Input/P&L/{year}/{month}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == str(year2):
                folder_id = file['id']
                print(file_name)
            if file_name == month_PL:
                folder_id = file['id']
                print(file_name)
            elif file_name == "Finance":
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if "Property P&L" in file_name  and "folder" not in file_type:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/P&L/{year}/{month}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    prefixes = ['R6.xlsx', 'R5.xlsx','R4.xlsx', 'R3.xlsx', 'R2.xlsx', 'R1.xlsx', ").xlsx"]
    found_file = None

    for pre in prefixes:
        if found_file:
            break

        files = bucket.list_blobs(prefix=folder_name)
        for file in files:
            file_name = file.name[file.name.rfind('/') + 1:]
            if pre in file_name:
                print(file_name)
                file_content = file.download_as_bytes()
                found_file = True
                break

    df_raw = pd.read_excel(io.BytesIO(file_content), 'Summary - Consolidated')
    start_resi = df_raw.columns.get_loc('All Residentials')
    df_resi = df_raw.iloc[:, start_resi:start_resi+16]
    df_resi.columns = df_resi.iloc[2]
    df_resi= df_resi.iloc[[6,24],:]
    df_resi =df_resi.reset_index()
    df_resi = df_resi.rename(columns = {df_resi.columns[2] : "Parameter",
                                        df_resi.columns[3] :'PY Actual',
                                        df_resi.columns[6] : 'CY Budget',
                                        df_resi.columns[9] : 'CY Actual',
                                        df_resi.columns[10] :'PY Actual',
                                        df_resi.columns[13] : 'CY Budget',
                                        df_resi.columns[16] : 'CY Actual'
                                        })

    df_resiytd =df_resi.iloc[:,[2,10,13,16]]
    df_resiytd['Parameter'] = df_resiytd['Parameter'].replace({'Grand Total': 'Revenue - YTD',
                                                        'Net Operating Income': 'Net Property Income - YTD'})
    df_resi = pd.concat([df_resi.iloc[:,[2,3,6,9]], df_resiytd], ignore_index=True)
    df_resi['Period'] = datetime.datetime(year,date.month,1)
    df_resi['Property'] = 'Residential'
    df_resi['Parameter'] = df_resi['Parameter'].replace('Grand Total', 'Revenue')
    df_resi['Parameter'] = df_resi['Parameter'].replace('Net Operating Income', 'Net Property Income')

    start_office = df_raw.columns.get_loc('Millenia Singapore (MT, CT)')
    df_office = df_raw.iloc[:, start_office:start_office+16]
    df_office.columns = df_office.iloc[2]
    df_office = df_office.iloc[[6,24],:]
    df_office = df_office.reset_index()
    df_office = df_office.rename(columns = {df_office.columns[2] : "Parameter",
                                        df_office.columns[3] :'PY Actual',
                                        df_office.columns[6] : 'CY Budget',
                                        df_office.columns[9] : 'CY Actual',
                                        df_office.columns[10] :'PY Actual',
                                        df_office.columns[13] : 'CY Budget',
                                        df_office.columns[16] : 'CY Actual'})
    df_officeytd =df_office.iloc[:,[2,10,13,16]]
    df_officeytd['Parameter'] = df_officeytd['Parameter'].replace({'Grand Total': 'Revenue - YTD',
                                                        'Net Operating Income': 'Net Property Income - YTD'})
    df_office = pd.concat([df_office.iloc[:,[2,3,6,9]], df_officeytd], ignore_index=True)
    df_office['Period'] = datetime.datetime(year,date.month,1)
    df_office['Property'] = 'Office'
    df_office['Parameter'] = df_office['Parameter'].replace('Grand Total', 'Revenue')
    df_office['Parameter'] = df_office['Parameter'].replace('Net Operating Income', 'Net Property Income')

    df_resifinal = df_resi[['Parameter', 'PY Actual', 'CY Budget', 'CY Actual']]
    df_resifinal = df_resifinal.drop(columns = ['Parameter'])
    df_resi_0 = df_resifinal.loc[1] / df_resifinal.loc[0]
    df_resi_0 = df_resi_0.to_frame().T
    df_resi_0['Parameter'] = 'NPI Margin - MTD'
    df_resi_1 = df_resifinal.loc[3] / df_resifinal.loc[2]
    df_resi_1 = df_resi_1.to_frame().T
    df_resi_1['Parameter'] = 'NPI Margin - YTD'
    df_resi_2 = df_resifinal.loc[0] - df_resifinal.loc[1]
    df_resi_2 = df_resi_2.to_frame().T
    df_resi_2['Parameter'] = 'Expenses - MTD'
    df_resi_3 = df_resifinal.loc[2] - df_resifinal.loc[3]
    df_resi_3 = df_resi_3.to_frame().T
    df_resi_3['Parameter'] = 'Expenses - YTD'
    df_resifinal = pd.concat([df_resi_0,df_resi_1])
    df_resifinal[['PY Actual', 'CY Actual', 'CY Budget']] = df_resifinal[['PY Actual', 'CY Actual', 'CY Budget']]*100
    df_resifinal = pd.concat([df_resifinal,df_resi_2, df_resi_3])
    df_resifinal['Period'] = datetime.datetime(year,date.month,1)
    df_resifinal['Property'] = 'Residential'
    df_pr = df_resi[(df_resi['Property']=='Residential') & (df_resi['Parameter']=='Revenue')]
    df_pr['Parameter'] = df_pr['Parameter'].replace('Revenue', 'Portfolio Revenue - MTD')
    df_resifinal = pd.concat([df_resifinal,df_pr, df_resi])

    df_officefinal = df_office[['Parameter', 'PY Actual', 'CY Budget', 'CY Actual']]
    df_officefinal = df_officefinal.drop(columns = ['Parameter'])
    df_office_0 = df_officefinal.loc[1] / df_officefinal.loc[0]
    df_office_0 = df_office_0.to_frame().T
    df_office_0['Parameter'] = 'NPI Margin - MTD'
    df_office_1 = df_officefinal.loc[3] / df_officefinal.loc[2]
    df_office_1 = df_office_1.to_frame().T
    df_office_1['Parameter'] = 'NPI Margin - YTD'
    df_office_2 = df_officefinal.loc[0] - df_officefinal.loc[1]
    df_office_2 = df_office_2.to_frame().T
    df_office_2['Parameter'] = 'Expenses - MTD'
    df_office_3 = df_officefinal.loc[2] - df_officefinal.loc[3]
    df_office_3 = df_office_3.to_frame().T
    df_office_3['Parameter'] = 'Expenses - YTD'
    df_officefinal = pd.concat([df_office_0,df_office_1])
    df_officefinal[['PY Actual', 'CY Actual', 'CY Budget']] = df_officefinal[['PY Actual', 'CY Actual', 'CY Budget']]*100
    df_officefinal = pd.concat([df_officefinal, df_office_2, df_office_3])
    df_officefinal['Period'] = datetime.datetime(year,date.month,1)
    df_officefinal['Property'] = 'Office'
    df_officefinal = pd.concat([df_officefinal, df_office])
    
    print("P&L total")

    folder_id = '1bUqmBCe1o9zrOyCKB3KYMMayPJins32g'
    folder_name = f'Monthly_Asset_Review/Input/P&L/{year2}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == str(year2):
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if "Forecast" in file_name and "folder" not in file_type:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/P&L/{year2}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "Forecast" in file_name and str(year2) in file_name:
            file_content = file.download_as_bytes()
            df_fct = pd.read_excel(io.BytesIO(file_content),  'Forecast')
            df_fct['FORECAST'] = df_fct['FORECAST'].ffill()
            df_fct.loc[df_fct['Unnamed: 1'] == 'MTD Jan Forecast', 'Property'] = df_fct['FORECAST']
            df_fct['Property'] = df_fct['Property'].ffill()
            df_fct.columns = df_fct.iloc[2]
            df_fct = df_fct.loc[3:]
            df_fct = df_fct[df_fct['MTD Jan Forecast'].notnull()]
            df_fct = df_fct[df_fct['MTD Jan Forecast']!= 'MTD Jan Forecast']
            cols = df_fct.columns.tolist()
            cols[0] = "Parameter"
            cols[13] = "Property"
            df_fct.columns = cols
            # df_fct.columns.values[0] = "Parameter"
            # df_fct.columns.values[13] = "Property"
            df_fct = pd.melt(df_fct, id_vars=['Parameter', 'Property'], var_name='Period', value_name='CY Actual')
            df_fct = df_fct[df_fct['CY Actual'].notnull()]
            df_fct['Period'] = df_fct['Period'].str[4:7]
            df_fct['Period'] = pd.to_datetime(df_fct['Period'], format="%b")
            df_fct['Period'] = df_fct['Period'].apply(lambda x: x.replace(year=year2))
            df_fct.loc[df_fct['Parameter'].str.contains("MM") , 'CY Actual'] *= 1000000
            df_fct.loc[df_fct['Parameter'].str.contains("000") , 'CY Actual'] *= 1000
            df_fct['Parameter'] = df_fct['Parameter'].replace({'Rental Revenue ($ MM)':'Rental Revenue - MTD',
                                                        "Rental Revenue ($'000)":'Rental Revenue - MTD',
                                                        "Portfolio Revenue ($'000)":'Portfolio Revenue - MTD',
                                                        'Rental w/o % rent ($ psf pm)':'Rental w/o % rent - MTD',
                                                        'Rental ($ psf pm)':'Rental - MTD',
                                                        'Occupancy (%)':'OCC - MTD'})
            df_fct['Property'] = df_fct['Property'].replace({'Millenia Tower':'MT',
                                                    'Centennial Tower':'CT',
                                                    'Villa Delle Rose':'VDR',
                                                    'Millenia Walk':'MW',
                                                    'Camden Medical':'CM',
                                                    'Ardmore Residence':'AR',
                                                    'The Colonnade':'TC',
                                                    'Residential Portfolio':'Residential'})
            df_fct = df_fct[df_fct['Period'].astype(str).str.contains(date2.strftime("%Y-%m")) ]
            df_fct.loc[df_fct['Parameter'].apply(lambda x: "OCC" in x), ['CY Actual']] /= 100

            df_bgt = pd.read_excel(io.BytesIO(file_content), 'Budget')
            df_bgt['BUDGET'] = df_bgt['BUDGET'].ffill()
            df_bgt.loc[df_bgt['Unnamed: 1'] == 'MTD Jan Budget', 'Property'] = df_bgt['BUDGET']
            df_bgt['Property'] = df_bgt['Property'].ffill()
            df_bgt.columns = df_bgt.iloc[2]
            df_bgt = df_bgt.loc[3:]
            df_bgt = df_bgt[df_bgt['MTD Jan Budget'].notnull()]
            df_bgt = df_bgt[df_bgt['MTD Jan Budget']!= 'MTD Jan Budget']
            cols = df_bgt.columns.tolist()
            cols[0] = "Parameter"
            cols[13] = "Property"
            df_bgt.columns = cols
            # df_bgt.columns.values[0] = "Parameter"
            # df_bgt.columns.values[13] = "Property"
            df_bgt = pd.melt(df_bgt, id_vars=['Parameter', 'Property'], var_name='Period', value_name='CY Budget')
            df_bgt = df_bgt[df_bgt['CY Budget'].notnull()]
            df_bgt['Period'] = df_bgt['Period'].str[4:7]
            df_bgt['Period'] = pd.to_datetime(df_bgt['Period'], format="%b")
            df_bgt['Period'] = df_bgt['Period'].apply(lambda x: x.replace(year=year2))
            df_bgt.loc[df_bgt['Parameter'].str.contains("000") , 'CY Budget'] *= 1000
            df_bgt['Parameter'] = df_bgt['Parameter'].replace("Portfolio Revenue ($'000)",'Portfolio Revenue - MTD')
            df_bgt['Property'] = df_bgt['Property'].replace('Residential Portfolio', 'Residential')
            df_bgt = df_bgt[df_bgt['Period'].astype(str).str.contains(date2.strftime("%Y-%m")) ]
            df_bgt = df_bgt.merge(df_fct[df_fct['Property']=='Residential'], how='left', on=['Parameter', 'Period', 'Property'])


    folder_id = '1kilf-K20fXm60JzsEf0o5XrCgtebrikV'
    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == str(year):
                folder_id = file['id']
                print(file_name)
            elif file_name == "Rental Schedule":
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        print(file_name)
        request = drive_service.files().get_media(fileId=file_id)
        downloaded_data = io.BytesIO()
        downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
        done = False
        while done is False:
            status, done = downloader.next_chunk()
            print(f"Download progress: {status.progress()}")
        downloaded_data.seek(0)

        creds =  service_account.Credentials.from_service_account_info(credentials_info)
        storage_client = storage.Client(credentials=creds)
        bucket = storage_client.bucket(bucket_name)
        blob = bucket.blob(folder_name + file_name)
        blob.upload_from_file(downloaded_data)

    print("Budget")

    folder_id = '1PATCfA76ydAL_SsqfvCmv8QIKj5dEjfP'
    folder_name = f'Monthly_Asset_Review/Input/MT/{year}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == "Rental Schedule - MT Year " + str(year):
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if "(FINAL)" in file_name and "folder" not in file_type and f"_{month}-" in file_name:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_id = '1PATCfA76ydAL_SsqfvCmv8QIKj5dEjfP'
    folder_name = f'Monthly_Asset_Review/Input/MT/{year-1}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == "Rental Schedule - MT Year " + str(year-1):
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if f"_12-{year-1}" in file_name and "folder" not in file_type:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/MT/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"_{month}-" in file_name:
            file_content = file.download_as_bytes()
            df_MT = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=6)
            df_MT = df_MT.iloc[[4,5,8,9,13, 14, 36, 50, 56], :]
            df_MT.loc[df_MT['Unnamed: 0'].str.contains('Total lettable area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_MT.loc[df_MT['Unnamed: 0'].str.contains('Cumulative lettable area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_MT.loc[df_MT['Unnamed: 0'].str.contains('Total leased area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_MT.loc[df_MT['Unnamed: 0'].str.contains('Cumulative leased area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_MT = df_MT.drop(columns=['(Sq  ft)', 'Total'])
            df_MT = df_MT.rename(columns={'Unnamed: 0' : "Parameter"})
            df_MT.loc[36, 'Parameter'] = "Rental Revenue - MTD"
            df_MT.loc[50, 'Parameter'] = "Rental - MTD"
            df_MT.loc[56, 'Parameter'] = "Rental - YTD"
            df_MT = pd.melt(df_MT, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_MT = df_MT[df_MT['Period'].astype(str).str.contains(date.strftime("%Y-%m")) ]
            df_MT['Property'] = "MT"
            df_MT = pd.concat([df_MT, df_fct[df_fct['Property']=='MT']])

    folder_name = f'Monthly_Asset_Review/Input/MT/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"_12-{year-1}" in file_name:
            file_content = file.download_as_bytes()
            df_MT_1 = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=6)
            df_MT_1 = df_MT_1.iloc[[4,5,7,8,12, 13, 49, 55], :]
            df_MT_1.loc[df_MT_1['Unnamed: 0'].str.contains('Total lettable area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_MT_1.loc[df_MT_1['Unnamed: 0'].str.contains('Total leased area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_MT_1.loc[df_MT_1['Unnamed: 0'].str.contains('Cumulative lettable area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_MT_1.loc[df_MT_1['Unnamed: 0'].str.contains('Cumulative leased area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_MT_1 = df_MT_1.drop(columns=['(Sq  ft)', 'Total'])
            df_MT_1 = df_MT_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_MT_1.loc[49, 'Parameter'] = "Rental - MTD"
            df_MT_1.loc[55, 'Parameter'] = "Rental - YTD"
            df_MT_1 = pd.melt(df_MT_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            df_MT_1 = df_MT_1[df_MT_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_MT_1['Period'] = df_MT_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "- MT" in file_name:
            file_content = file.download_as_bytes()
            df_MT_bgt = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=6)
            df_MT_bgt = df_MT_bgt.iloc[[4,5,8,9,13, 14, 36, 50, 56], :]
            df_MT_bgt.loc[df_MT_bgt['Unnamed: 0'].str.contains('Total lettable area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_MT_bgt.loc[df_MT_bgt['Unnamed: 0'].str.contains('Total leased area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_MT_bgt.loc[df_MT_bgt['Unnamed: 0'].str.contains('Cumulative lettable area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_MT_bgt.loc[df_MT_bgt['Unnamed: 0'].str.contains('Cumulative leased area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_MT_bgt = df_MT_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_MT_bgt = df_MT_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_MT_bgt.loc[36, 'Parameter'] = "Rental Revenue - MTD"
            df_MT_bgt.loc[50, 'Parameter'] = "Rental - MTD"
            df_MT_bgt.loc[56, 'Parameter'] = "Rental - YTD"
            df_MT_bgt = pd.melt(df_MT_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_MT_bgt = df_MT_bgt[df_MT_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_MT_bgt['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]
            df_MT_bgt['Property'] = "MT"

    df_MT_final = df_MT.merge(df_MT_1, how='left', on=['Parameter', 'Period'])
    df_MT_final = df_MT_bgt.merge(df_MT_final, how='left', on=['Parameter', 'Period', 'Property'])

    print("MT")

    folder_id = '1PBBYU6rHkXECcQmxEDzKw3w1iDlm7gkZ'
    folder_name = f'Monthly_Asset_Review/Input/CT/{year}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == "Rental Schedule - CT Year " + str(year):
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if "(FINAL)" in file_name and "folder" not in file_type and f"_{month}-" in file_name:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)
        
    folder_id = '1PBBYU6rHkXECcQmxEDzKw3w1iDlm7gkZ'
    folder_name = f'Monthly_Asset_Review/Input/CT/{year-1}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == "Rental Schedule - CT Year " + str(year-1):
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if f"_12-{year-1}" in file_name and "folder" not in file_type:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/CT/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"_{month}-" in file_name:
            file_content = file.download_as_bytes()
            df_CT = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=6)
            df_CT = df_CT.iloc[[2,3,5,6,8, 9, 27, 38, 43], :]
            df_CT.loc[df_CT['Unnamed: 0'].str.contains('Total lettable area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_CT.loc[df_CT['Unnamed: 0'].str.contains('Total leased area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_CT.loc[df_CT['Unnamed: 0'].str.contains('Cumulative Lettable area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_CT.loc[df_CT['Unnamed: 0'].str.contains('Cumulative leased area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_CT = df_CT.drop(columns=['(Sq  ft)', 'Total'])
            df_CT = df_CT.rename(columns={'Unnamed: 0' : "Parameter"})
            df_CT.loc[27, 'Parameter'] = "Rental Revenue - MTD"
            df_CT.loc[38, 'Parameter'] = "Rental - MTD"
            df_CT.loc[43, 'Parameter'] = "Rental - YTD"
            df_CT = pd.melt(df_CT, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_CT = df_CT[df_CT['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]
            df_CT['Property'] = "CT"
            df_CT = pd.concat([df_CT, df_fct[df_fct['Property']=='CT']])

    folder_name = f'Monthly_Asset_Review/Input/CT/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"_12-{year-1}" in file_name:
            file_content = file.download_as_bytes()
            df_CT_1 = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=6)
            df_CT_1 = df_CT_1.iloc[[2,3,5,6,8, 9, 38, 43], :]
            df_CT_1.loc[df_CT_1['Unnamed: 0'].str.contains('Total lettable area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_CT_1.loc[df_CT_1['Unnamed: 0'].str.contains('Total leased area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_CT_1.loc[df_CT_1['Unnamed: 0'].str.contains('Cumulative Lettable area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_CT_1.loc[df_CT_1['Unnamed: 0'].str.contains('Cumulative leased area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_CT_1 = df_CT_1.drop(columns=['(Sq  ft)', 'Total'])
            df_CT_1 = df_CT_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_CT_1.loc[38, 'Parameter'] = "Rental - MTD"
            df_CT_1.loc[43, 'Parameter'] = "Rental - YTD"
            df_CT_1 = pd.melt(df_CT_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            df_CT_1 = df_CT_1[df_CT_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_CT_1['Period'] = df_CT_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "- CT" in file_name:
            file_content = file.download_as_bytes()
            df_CT_bgt = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=6)
            df_CT_bgt = df_CT_bgt.iloc[[2,3, 5,6, 8, 9, 27, 38, 43], :]
            df_CT_bgt.loc[df_CT_bgt['Unnamed: 0'].str.contains('Total lettable area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_CT_bgt.loc[df_CT_bgt['Unnamed: 0'].str.contains('Total leased area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_CT_bgt.loc[df_CT_bgt['Unnamed: 0'].str.contains('Cumulative Lettable area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_CT_bgt.loc[df_CT_bgt['Unnamed: 0'].str.contains('Cumulative leased area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_CT_bgt = df_CT_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_CT_bgt = df_CT_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_CT_bgt.loc[27, 'Parameter'] = "Rental Revenue - MTD"
            df_CT_bgt.loc[38, 'Parameter'] = "Rental - MTD"
            df_CT_bgt.loc[43, 'Parameter'] = "Rental - YTD"
            df_CT_bgt = pd.melt(df_CT_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_CT_bgt = df_CT_bgt[df_CT_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_CT_bgt['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]
            df_CT_bgt['Property'] = "CT"

    df_CT_final = df_CT.merge(df_CT_1, how='left', on=['Parameter', 'Period'])
    df_CT_final = df_CT_bgt.merge(df_CT_final, how='left', on=['Parameter', 'Period', 'Property'])

    print("CT")

    folder_id = '1O1whQe9ouwZqTSUwSXw7ehWedMFzelBM'
    folder_name = f'Monthly_Asset_Review/Input/MW/{year}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == "Rental Schedule - MW FY" + str(year):
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if "(FINAL)" in file_name and "folder" not in file_type and f"_{month}-" in file_name:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/MW/{year-1}/'
    folder_id = '1O1whQe9ouwZqTSUwSXw7ehWedMFzelBM'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == "Rental Schedule - MW FY" + str(year-1):
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if f"_12-{year-1}" in file_name and "folder" not in file_type:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/MW/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    count = 0
    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"_{month}-" in file_name and "ACT % RENT" in file_name:
            file_content = file.download_as_bytes()
            df_MW = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=5)
            df_MW = df_MW.iloc[[4,8, 9, 22, 23, 31, 32], :]
            df_MW = df_MW.drop(columns=['(Sq ft)', 'Total', 'Unnamed: 1', '(Sq ft).1'])
            df_MW = df_MW.rename(columns={'Unnamed: 0' : "Parameter"})
            df_MW.loc[4, 'Parameter'] = "Rental Revenue - MTD"
            df_MW.loc[22, 'Parameter'] = "Rental w/o % rent - MTD"
            df_MW.loc[23, 'Parameter'] = "Rental w/o % rent - YTD"
            df_MW.loc[31, 'Parameter'] = "Rental with % rent - MTD"
            df_MW.loc[32, 'Parameter'] = "Rental with % rent - YTD"
            df_MW = pd.melt(df_MW, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_MW = df_MW[df_MW['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]
            df_MW['Property'] = "MW"
            df_MW = pd.concat([df_MW, df_fct[df_fct['Property']=='MW']])

    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"_{month}-" in file_name and "(FINAL)" in file_name and count==0:
            file_content = file.download_as_bytes()
            df_MW = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=5)
            df_MW = df_MW.iloc[[4, 8, 9, 22, 23, 31, 32], :]
            df_MW = df_MW.drop(columns=['(Sq ft)', 'Total', 'Unnamed: 1', '(Sq ft).1'])
            df_MW = df_MW.rename(columns={'Unnamed: 0' : "Parameter"})
            df_MW.loc[4, 'Parameter'] = "Rental Revenue - MTD"
            df_MW.loc[22, 'Parameter'] = "Rental w/o % rent - MTD"
            df_MW.loc[23, 'Parameter'] = "Rental w/o % rent - YTD"
            df_MW.loc[31, 'Parameter'] = "Rental with % rent - MTD"
            df_MW.loc[32, 'Parameter'] = "Rental with % rent - YTD"
            df_MW = pd.melt(df_MW, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_MW = df_MW[df_MW['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]
            df_MW['Property'] = "MW"
            df_MW = pd.concat([df_MW, df_fct[df_fct['Property']=='MW']])

    folder_name = f'Monthly_Asset_Review/Input/MW/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"_12-{year-1}" in file_name and "ACT % RENT" in file_name:
            file_content = file.download_as_bytes()
            df_MW_1 = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=5)
            df_MW_1 = df_MW_1.iloc[[4,8, 9, 22, 23, 31, 32], :]
            df_MW_1 = df_MW_1.drop(columns=['(Sq ft)', 'Total', 'Unnamed: 1', '(Sq ft).1'])
            df_MW_1 = df_MW_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_MW_1.loc[4, 'Parameter'] = "Rental Revenue - MTD"
            df_MW_1.loc[22, 'Parameter'] = "Rental w/o % rent - MTD"
            df_MW_1.loc[23, 'Parameter'] = "Rental w/o % rent - YTD"
            df_MW_1.loc[31, 'Parameter'] = "Rental with % rent - MTD"
            df_MW_1.loc[32, 'Parameter'] = "Rental with % rent - YTD"
            df_MW_1 = pd.melt(df_MW_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            df_MW_1 = df_MW_1[df_MW_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_MW_1['Period'] = df_MW_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "MW" in file_name:
            file_content = file.download_as_bytes()
            df_MW_bgt = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=5)
            df_MW_bgt = df_MW_bgt.iloc[[4,8, 9, 22, 23, 31, 32], :]
            df_MW_bgt = df_MW_bgt.drop(columns=['(Sq ft)', 'Total', 'Unnamed: 1', '(Sq ft).1'])
            df_MW_bgt = df_MW_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_MW_bgt.loc[4, 'Parameter'] = "Rental Revenue - MTD"
            df_MW_bgt.loc[22, 'Parameter'] = "Rental w/o % rent - MTD"
            df_MW_bgt.loc[23, 'Parameter'] = "Rental w/o % rent - YTD"
            df_MW_bgt.loc[31, 'Parameter'] = "Rental with % rent - MTD"
            df_MW_bgt.loc[32, 'Parameter'] = "Rental with % rent - YTD"
            df_MW_bgt = pd.melt(df_MW_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_MW_bgt = df_MW_bgt[df_MW_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_MW_bgt['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]
            df_MW_bgt['Property'] = "MW"

    df_MW_final = df_MW.merge(df_MW_1, how='left', on=['Parameter', 'Period'])
    df_MW_final = df_MW_bgt.merge(df_MW_final, how='left', on=['Parameter', 'Period', 'Property'])

    print("MW")

    folder_id = '12sUf1LJUKFEeObS-Jnz7tIEBmSHe_dj5'
    folder_name = f'Monthly_Asset_Review/Input/AR/{year}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == str(year):
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if "(ACT)" in file_name and "folder" not in file_type and f"{month}{year}" in file_name:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/AR/{year-1}/'
    folder_id = '12sUf1LJUKFEeObS-Jnz7tIEBmSHe_dj5'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == str(year-1):
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if f"12{year-1}" in file_name and "folder" not in file_type:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/AR/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    count = 0
    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"{month}{year}" in file_name :
            file_content = file.download_as_bytes()
            df_AR = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            # if month == '01':
            df_AR = df_AR.iloc[[20,21,23, 24, 29, 30], :]
            df_row = df_AR[df_AR['Unnamed: 0'].str.contains("Total Leased")]
            df_row_1 = df_AR[df_AR['Unnamed: 0'].str.contains("Total Leased")]
            for col in df_AR.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = pd.to_datetime(col)     
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Total Leased')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Total Leased'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_row_1.loc[(df_row_1['Unnamed: 0'].str.contains('Total Leased')), [col_change]] = df_row_1['(Sq  ft)']
            df_row_1.loc[df_row_1['Unnamed: 0'].str.contains('Total Leased'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_AR = pd.concat([df_AR,df_row,df_row_1])
            df_AR.loc[df_AR['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_AR['Unnamed: 0'] =df_AR['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors's Units)", 'Total Leased Area')
            # else:
            #     df_AR = df_AR.iloc[[20,21,22, 24, 25, 30, 31], :]
            #     df_row = df_AR[df_AR['Unnamed: 0'].isnull()]
            #     for col in df_AR.columns:
            #         if date.strftime("%Y-%m") in str(col):
            #             col_change = col
            #     df_AR.loc[(df_AR['Unnamed: 0'].isnull()), [col_change]] = df_AR['(Sq  ft)']
            #     df_AR['Unnamed: 0'] =df_AR['Unnamed: 0'].replace(np.nan, 'Total Lettable Area')
            #     df_AR['Unnamed: 0'] =df_AR['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors's Units)", 'Total Leased Area')
            #     df_row.loc[(df_row['Unnamed: 0'].isnull()), [col_change]] = col_change.month * df_row['(Sq  ft)']
            #     df_AR = pd.concat([df_AR,df_row])
            #     df_AR.loc[df_AR['Unnamed: 0'].isnull(), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            #     df_AR.loc[df_AR['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            #     df_AR['Unnamed: 0'] =df_AR['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors's Units)", 'Total Leased Area')

            df_AR = df_AR.drop(columns=['(Sq  ft)', 'Total'])
            df_AR = df_AR.rename(columns={'Unnamed: 0' : "Parameter"})
            # if month == '01':
            df_AR.loc[23, 'Parameter'] = "OCC - MTD"
            df_AR.loc[24, 'Parameter'] = "OCC - YTD"
            # else:
            #     df_AR.loc[24, 'Parameter'] = "OCC - MTD"
            #     df_AR.loc[25, 'Parameter'] = "OCC - YTD"
            df_AR.loc[29, 'Parameter'] = "Rental - MTD"
            df_AR.loc[30, 'Parameter'] = "Rental - YTD"
            df_AR = pd.melt(df_AR, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_AR = df_AR[df_AR['Period'].astype(str).str.contains(date.strftime("%Y-%m")) ]
            df_AR['Property'] = "AR"
            df_AR = pd.concat([df_AR, df_fct[df_fct['Property']=='AR']])

            df_AR_inc = pd.read_excel(io.BytesIO(file_content), header = 1, skiprows=6)
            df_AR_inc = df_AR_inc[df_AR_inc['Tenant']== 'Monthly Income']
            df_AR_inc = df_AR_inc.drop(columns=[col for col in df_AR_inc.columns.astype(str) if 'Unnamed' in col])
            df_AR_inc = df_AR_inc[[col for col in df_AR_inc.columns if "Tenant" in str(col) or (str(year) in str(col) and ".3" in str(col))]]
            df_AR_inc = df_AR_inc.rename(columns={'Tenant': 'Parameter'})
            df_AR_inc = pd.melt(df_AR_inc, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_AR_inc['Period'] = df_AR_inc['Period'].str.replace(r'\.\d$', '', regex=True)
            df_AR_inc['Period'] = pd.to_datetime(df_AR_inc['Period'])
            df_AR_inc = df_AR_inc[df_AR_inc['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]
            df_AR_inc['Parameter'] = df_AR_inc['Parameter'].str.replace("Monthly Income","Rental Revenue - MTD")
            df_AR_inc['Property'] = "AR"
            df_AR = pd.concat([df_AR, df_AR_inc])

    folder_name = f'Monthly_Asset_Review/Input/AR/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"12{year-1}" in file_name :
            file_content = file.download_as_bytes()
            df_AR_1 = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_AR_1 = df_AR_1.iloc[[20, 21, 24, 25, 30, 31], :]
            df_row = df_AR_1[df_AR_1['Unnamed: 0'].str.contains("Cumulative Leased Area")]
            df_row_1 = df_AR_1[df_AR_1['Unnamed: 0'].str.contains("Cumulative Leased Area")]
            for col in df_AR_1.columns:
                if py_date.strftime("%Y-%m") in str(col):
                    col_change = pd.to_datetime(col)
            df_AR_1.loc[df_AR_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_AR_1['Unnamed: 0'] =df_AR_1['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors's Units)", 'Total Leased Area')
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Cumulative Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_row_1.loc[(df_row_1['Unnamed: 0'].str.contains('Cumulative Leased Area')), [col_change]] = df_row_1['(Sq  ft)']
            df_row_1.loc[df_row_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_AR_1 = pd.concat([df_AR_1,df_row,df_row_1])

            df_AR_1 = df_AR_1.drop(columns=['(Sq  ft)', 'Total'])
            df_AR_1 = df_AR_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_AR_1.loc[24, 'Parameter'] = "OCC - MTD"
            df_AR_1.loc[25, 'Parameter'] = "OCC - YTD"
            df_AR_1.loc[30, 'Parameter'] = "Rental - MTD"
            df_AR_1.loc[31, 'Parameter'] = "Rental - YTD"
            df_AR_1 = pd.melt(df_AR_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            df_AR_1 = df_AR_1[df_AR_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_AR_1['Period'] = df_AR_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "Ardmore" in file_name:
            file_content = file.download_as_bytes()
            df_AR_bgt = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_AR_bgt = df_AR_bgt.iloc[[20,21, 23, 24, 29, 30], :]
            df_row = df_AR_bgt[df_AR_bgt['Unnamed: 0'].str.contains("Cumulative Leased Area")]
            df_row_1 = df_AR_bgt[df_AR_bgt['Unnamed: 0'].str.contains("Cumulative Leased Area")]
            for col in df_AR_bgt.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = pd.to_datetime(col)
            df_AR_bgt.loc[df_AR_bgt['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_AR_bgt['Unnamed: 0'] =df_AR_bgt['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors's Units)", 'Total Leased Area')
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Cumulative Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_row_1.loc[(df_row_1['Unnamed: 0'].str.contains('Cumulative Leased Area')), [col_change]] = df_row_1['(Sq  ft)']
            df_row_1.loc[df_row_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_AR_bgt = pd.concat([df_AR_bgt,df_row,df_row_1])

            df_AR_bgt = df_AR_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_AR_bgt = df_AR_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_AR_bgt.loc[23, 'Parameter'] = "OCC - MTD"
            df_AR_bgt.loc[24, 'Parameter'] = "OCC - YTD"
            df_AR_bgt.loc[29, 'Parameter'] = "Rental - MTD"
            df_AR_bgt.loc[30, 'Parameter'] = "Rental - YTD"
            df_AR_bgt = pd.melt(df_AR_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_AR_bgt = df_AR_bgt[df_AR_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_AR_bgt['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]

            df_AR_bgt_inc = pd.read_excel(io.BytesIO(file_content), header = 1, skiprows=6)
            df_AR_bgt_inc = df_AR_bgt_inc[df_AR_bgt_inc['Tenant']== 'Monthly Income']
            df_AR_bgt_inc = df_AR_bgt_inc.drop(columns=[col for col in df_AR_bgt_inc.columns.astype(str) if 'Unnamed' in col])
            df_AR_bgt_inc = df_AR_bgt_inc[[col for col in df_AR_bgt_inc.columns if "Tenant" in str(col) or (str(year) in str(col) and ".3" in str(col))]]
            df_AR_bgt_inc = df_AR_bgt_inc.rename(columns={'Tenant': 'Parameter'})
            df_AR_bgt_inc = pd.melt(df_AR_bgt_inc, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_AR_bgt_inc['Period'] = df_AR_bgt_inc['Period'].str.replace(r'\.\d$', '', regex=True)
            df_AR_bgt_inc['Period'] = pd.to_datetime(df_AR_bgt_inc['Period'])
            df_AR_bgt_inc = df_AR_bgt_inc[df_AR_bgt_inc['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_AR_bgt_inc['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]
            df_AR_bgt_inc['Parameter'] = df_AR_bgt_inc['Parameter'].str.replace("Monthly Income","Rental Revenue - MTD")

            df_AR_bgt = pd.concat([df_AR_bgt, df_AR_bgt_inc])
            df_AR_bgt['Property'] = "AR"

    df_AR_final = df_AR.merge(df_AR_1, how='left', on=['Parameter', 'Period'])
    df_AR_final = df_AR_bgt.merge(df_AR_final, how='left', on=['Parameter', 'Period', 'Property'])

    print("AR")

    folder_id = '1QMHqLUs6FG_GIzqloUFZC9pNbDSzc_3I'
    folder_name = f'Monthly_Asset_Review/Input/HANA/{year}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == f'Rental Schedule FY{year} - HANA':
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if "(ACT)" in file_name and "folder" not in file_type and f"{month}{year}" in file_name:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/HANA/{year-1}/'
    folder_id = '1QMHqLUs6FG_GIzqloUFZC9pNbDSzc_3I'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == f'Rental Schedule FY{year-1} - HANA':
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if f"12{year-1}" in file_name and "folder" not in file_type:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/HANA/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    count = 0
    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"{month}{year}" in file_name :
            file_content = file.download_as_bytes()
            df_HANA = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_HANA = df_HANA.iloc[[22, 23, 29, 25, 26, 32, 33], :]
            df_row = df_HANA[df_HANA['Unnamed: 0'].str.contains("Lettable area")]
            for col in df_HANA.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_HANA.loc[(df_HANA['Unnamed: 0'].str.contains('Lettable area')), [col_change]] = df_HANA['(Sq  ft)']
            df_HANA.loc[df_HANA['Unnamed: 0'].str.contains('Lettable area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_HANA['Unnamed: 0'] =df_HANA['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors)", 'Total Leased Area')
            df_HANA.loc[df_HANA['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[df_row['Unnamed: 0'].str.contains('Lettable area'), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Lettable area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_HANA = pd.concat([df_HANA,df_row])

            df_HANA = df_HANA.drop(columns=['(Sq  ft)', 'Total'])
            df_HANA = df_HANA.rename(columns={'Unnamed: 0' : "Parameter"})
            df_HANA = df_HANA.drop(columns=[col for col in df_HANA.columns.astype(str) if 'Unnamed' in col])
            df_HANA.loc[25, 'Parameter'] = "OCC - MTD"
            df_HANA.loc[26, 'Parameter'] = "OCC - YTD"
            df_HANA.loc[32, 'Parameter'] = "Rental - MTD"
            df_HANA.loc[33, 'Parameter'] = "Rental - YTD"
            df_HANA = pd.melt(df_HANA, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_HANA = df_HANA[df_HANA['Period'].astype(str).str.contains(date.strftime("%Y-%m")) ]
            df_HANA['Property'] = "HANA"
            df_HANA = pd.concat([df_HANA, df_fct[df_fct['Property']=='HANA']])

            df_HANA_inc = pd.read_excel(io.BytesIO(file_content), header = 1, skiprows=6)
            df_HANA_inc = df_HANA_inc[df_HANA_inc['Tenant']== 'Monthly Income (Total)']
            df_HANA_inc = df_HANA_inc.drop(columns=[col for col in df_HANA_inc.columns.astype(str) if 'Unnamed' in col])
            df_HANA_inc = df_HANA_inc[[col for col in df_HANA_inc.columns if "Tenant" in str(col) or (str(year) in str(col) and ".3" in str(col))]]
            df_HANA_inc = df_HANA_inc.rename(columns={'Tenant': 'Parameter'})
            df_HANA_inc = pd.melt(df_HANA_inc, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_HANA_inc['Period'] = df_HANA_inc['Period'].str.replace(r'\.\d$', '', regex=True)
            df_HANA_inc['Period'] = pd.to_datetime(df_HANA_inc['Period'])
            df_HANA_inc = df_HANA_inc[df_HANA_inc['Period'].astype(str).str.contains(date.strftime("%Y-%m")) ]
            df_HANA_inc['Parameter'] = df_HANA_inc['Parameter'].str.replace("Monthly Income (Total)","Rental Revenue - MTD")
            df_HANA_inc['Property'] = "HANA"
            df_HANA = pd.concat([df_HANA, df_HANA_inc])

    folder_name = f'Monthly_Asset_Review/Input/HANA/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"12{year-1}" in file_name :
            file_content = file.download_as_bytes()
            df_HANA_1 = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_HANA_1 = df_HANA_1.iloc[[22,23,29,25, 26, 32, 33], :]
            df_row = df_HANA_1[df_HANA_1['Unnamed: 0'].str.contains("Lettable area")]
            for col in df_HANA_1.columns:
                if py_date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_HANA_1.loc[(df_HANA_1['Unnamed: 0'].str.contains('Lettable area')), [col_change]] = df_HANA_1['(Sq  ft)']
            df_HANA_1.loc[df_HANA_1['Unnamed: 0'].str.contains('Lettable area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_HANA_1['Unnamed: 0'] =df_HANA_1['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors)", 'Total Leased Area')
            df_HANA_1.loc[df_HANA_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[df_row['Unnamed: 0'].str.contains('Lettable area'), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Lettable area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_HANA_1 = pd.concat([df_HANA_1,df_row])

            df_HANA_1 = df_HANA_1.drop(columns=['(Sq  ft)', 'Total'])
            df_HANA_1 = df_HANA_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_HANA_1 = df_HANA_1.drop(columns=[col for col in df_HANA_1.columns.astype(str) if 'Unnamed' in col])
            df_HANA_1.loc[25, 'Parameter'] = "OCC - MTD"
            df_HANA_1.loc[26, 'Parameter'] = "OCC - YTD"
            df_HANA_1.loc[32, 'Parameter'] = "Rental - MTD"
            df_HANA_1.loc[33, 'Parameter'] = "Rental - YTD"
            df_HANA_1 = df_HANA_1[['Parameter'] + [c for c in df_HANA_1.columns if py_date.strftime("%Y-%m") in str(c)]]
            df_HANA_1 = pd.melt(df_HANA_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            # df_HANA_1 = df_HANA_1[df_HANA_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_HANA_1['Period'] = df_HANA_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "HANA" in file_name:
            file_content = file.download_as_bytes()
            df_HANA_bgt = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_HANA_bgt = df_HANA_bgt.iloc[[22,23,29,25, 26, 32, 33], :]
            df_row = df_HANA_bgt[df_HANA_bgt['Unnamed: 0'].str.contains("Lettable area")]
            for col in df_HANA_bgt.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_HANA_bgt.loc[(df_HANA_bgt['Unnamed: 0'].str.contains('Lettable area')), [col_change]] = df_HANA_bgt['(Sq  ft)']
            df_HANA_bgt.loc[df_HANA_bgt['Unnamed: 0'].str.contains('Lettable area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_HANA_bgt['Unnamed: 0'] =df_HANA_bgt['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors)", 'Total Leased Area')
            df_HANA_bgt.loc[df_HANA_bgt['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[df_row['Unnamed: 0'].str.contains('Lettable area'), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Lettable area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_HANA_bgt = pd.concat([df_HANA_bgt,df_row])

            df_HANA_bgt = df_HANA_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_HANA_bgt = df_HANA_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_HANA_bgt = df_HANA_bgt.drop(columns=[col for col in df_HANA_bgt.columns.astype(str) if 'Unnamed' in col])
            df_HANA_bgt.loc[25, 'Parameter'] = "OCC - MTD"
            df_HANA_bgt.loc[26, 'Parameter'] = "OCC - YTD"
            df_HANA_bgt.loc[32, 'Parameter'] = "Rental - MTD"
            df_HANA_bgt.loc[33, 'Parameter'] = "Rental - YTD"
            df_HANA_bgt = pd.melt(df_HANA_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_HANA_bgt = df_HANA_bgt[df_HANA_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_HANA_bgt['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]

            df_HANA_bgt_inc = pd.read_excel(io.BytesIO(file_content), header = 1, skiprows=6)
            df_HANA_bgt_inc = df_HANA_bgt_inc[df_HANA_bgt_inc['Tenant']== 'Monthly Income (Total)']
            df_HANA_bgt_inc = df_HANA_bgt_inc.drop(columns=[col for col in df_HANA_bgt_inc.columns.astype(str) if 'Unnamed' in col])
            df_HANA_bgt_inc = df_HANA_bgt_inc[[col for col in df_HANA_bgt_inc.columns if "Tenant" in str(col) or (str(year) in str(col) and ".3" in str(col))]]
            df_HANA_bgt_inc = df_HANA_bgt_inc.rename(columns={'Tenant': 'Parameter'})
            df_HANA_bgt_inc = pd.melt(df_HANA_bgt_inc, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_HANA_bgt_inc['Period'] = df_HANA_bgt_inc['Period'].str.replace(r'\.\d$', '', regex=True)
            df_HANA_bgt_inc['Period'] = pd.to_datetime(df_HANA_bgt_inc['Period'])
            df_HANA_bgt_inc = df_HANA_bgt_inc[df_HANA_bgt_inc['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_HANA_bgt_inc['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]
            df_HANA_bgt_inc['Parameter'] = df_HANA_bgt_inc['Parameter'].str.replace("Monthly Income (Total)","Rental Revenue - MTD")

            df_HANA_bgt = pd.concat([df_HANA_bgt, df_HANA_bgt_inc])
            df_HANA_bgt['Property'] = "HANA"

    df_HANA_final = df_HANA.merge(df_HANA_1, how='left', on=['Parameter', 'Period'])
    df_HANA_final = df_HANA_bgt.merge(df_HANA_final, how='left', on=['Parameter', 'Period', 'Property'])

    print("HANA")

    folder_id = '1iD0jvVvEVDFvP7110M2ZxB_oKywZISPF'
    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year}/'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == f'Rental Schedule {year}':
                folder_id = file['id']
                print(file_name)
            elif file_name == f'{year}-{month} (ACT)':
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if "folder" not in file_type:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year-1}/'
    folder_id = '1iD0jvVvEVDFvP7110M2ZxB_oKywZISPF'

    a=0
    while a < 8:
        query = f"'{folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        results = (
                    drive_service.files()
                    .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                    .execute()
                )
        files = results.get('files', [])

        for file in files:
            file_name = file["name"]
            if file_name == f'Rental Schedule {year-1}':
                folder_id = file['id']
                print(file_name)
            elif file_name == f'{year-1}-12 (ACT)':
                folder_id = file['id']
                print(file_name)
        a = a+1

    query = f"'{folder_id}' in parents"
    results = (
                drive_service.files()
                .list(q=query, fields="nextPageToken, files(id, name, mimeType)")
                .execute()
            )
    files = results.get('files', [])

    for file in files:
        file_id = file['id']
        file_name = file["name"]
        file_type = file["mimeType"]
        if "folder" not in file_type:
            print(file_name)
            request = drive_service.files().get_media(fileId=file_id)
            downloaded_data = io.BytesIO()
            downloader = googleapiclient.http.MediaIoBaseDownload(downloaded_data, request)
            done = False
            while done is False:
                status, done = downloader.next_chunk()
                print(f"Download progress: {status.progress()}")
            downloaded_data.seek(0)

            creds =  service_account.Credentials.from_service_account_info(credentials_info)
            storage_client = storage.Client(credentials=creds)
            bucket = storage_client.bucket(bucket_name)
            blob = bucket.blob(folder_name + file_name)
            blob.upload_from_file(downloaded_data)

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    count = 0
    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"{month}{year}" in file_name and "TC" in file_name :
            file_content = file.download_as_bytes()
            df_TC = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_TC = df_TC.iloc[[22,23,25, 26, 32, 33], :]
            df_row = df_TC[df_TC['Unnamed: 0'].str.contains("Cumulative Leased Area")]
            df_row_1 = df_TC[df_TC['Unnamed: 0'].str.contains("Cumulative Leased Area")]
            for col in df_TC.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_TC.loc[df_TC['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_TC['Unnamed: 0'] =df_TC['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors)", 'Total Leased Area')
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Cumulative Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_row_1.loc[(df_row_1['Unnamed: 0'].str.contains('Cumulative Leased Area')), [col_change]] = df_row_1['(Sq  ft)']
            df_row_1.loc[df_row_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_TC = pd.concat([df_TC,df_row,df_row_1])

            df_TC = df_TC.drop(columns=['(Sq  ft)', 'Total'])
            df_TC = df_TC.rename(columns={'Unnamed: 0' : "Parameter"})
            df_TC.loc[25, 'Parameter'] = "OCC - MTD"
            df_TC.loc[26, 'Parameter'] = "OCC - YTD"
            df_TC.loc[32, 'Parameter'] = "Rental - MTD"
            df_TC.loc[33, 'Parameter'] = "Rental - YTD"
            df_TC = pd.melt(df_TC, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_TC = df_TC[df_TC['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]
            df_TC['Property'] = "TC"
            df_TC = pd.concat([df_TC, df_fct[df_fct['Property']=='TC']])

            df_TC_inc = pd.read_excel(io.BytesIO(file_content), header = 1, skiprows=7)
            df_TC_inc = df_TC_inc[df_TC_inc['Tenant']== 'Monthly Income']
            df_TC_inc = df_TC_inc.drop(columns=[col for col in df_TC_inc.columns.astype(str) if 'Unnamed' in col])
            df_TC_inc = df_TC_inc[[col for col in df_TC_inc.columns if "Tenant" in str(col) or (str(year) in str(col) and ".3" in str(col))]]
            df_TC_inc = df_TC_inc.rename(columns={'Tenant': 'Parameter'})
            df_TC_inc = pd.melt(df_TC_inc, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_TC_inc['Period'] = df_TC_inc['Period'].str.replace(r'\.\d$', '', regex=True)
            df_TC_inc['Period'] = pd.to_datetime(df_TC_inc['Period'])
            df_TC_inc = df_TC_inc[df_TC_inc['Period'].astype(str).str.contains(date.strftime("%Y-%m")) ]
            df_TC_inc['Parameter'] = df_TC_inc['Parameter'].str.replace("Monthly Income","Rental Revenue - MTD")
            df_TC_inc['Property'] = "TC"

            df_TC = pd.concat([df_TC, df_TC_inc])

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"12{year-1}" in file_name and "TC" in file_name:
            file_content = file.download_as_bytes()
            df_TC_1 = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_TC_1 = df_TC_1.iloc[[22,23,25, 26, 32, 33], :]
            df_row = df_TC_1[df_TC_1['Unnamed: 0'].str.contains("Cumulative Leased Area")]
            df_row_1 = df_TC_1[df_TC_1['Unnamed: 0'].str.contains("Cumulative Leased Area")]
            for col in df_TC_1.columns:
                if py_date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_TC_1.loc[df_TC_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_TC_1['Unnamed: 0'] =df_TC_1['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors)", 'Total Leased Area')
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Cumulative Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_row_1.loc[(df_row_1['Unnamed: 0'].str.contains('Cumulative Leased Area')), [col_change]] = df_row_1['(Sq  ft)']
            df_row_1.loc[df_row_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_TC_1 = pd.concat([df_TC_1,df_row,df_row_1])

            df_TC_1 = df_TC_1.drop(columns=['(Sq  ft)', 'Total'])
            df_TC_1 = df_TC_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_TC_1.loc[25, 'Parameter'] = "OCC - MTD"
            df_TC_1.loc[26, 'Parameter'] = "OCC - YTD"
            df_TC_1.loc[32, 'Parameter'] = "Rental - MTD"
            df_TC_1.loc[33, 'Parameter'] = "Rental - YTD"
            df_TC_1 = pd.melt(df_TC_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            df_TC_1 = df_TC_1[df_TC_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_TC_1['Period'] = df_TC_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if " TC" in file_name:
            file_content = file.download_as_bytes()
            df_TC_bgt = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_TC_bgt = df_TC_bgt.iloc[[22,23,25, 26, 32, 33], :]
            df_row = df_TC_bgt[df_TC_bgt['Unnamed: 0'].str.contains("Cumulative Leased Area")]
            df_row_1 = df_TC_bgt[df_TC_bgt['Unnamed: 0'].str.contains("Cumulative Leased Area")]
            for col in df_TC_bgt.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_TC_bgt.loc[df_TC_bgt['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_TC_bgt['Unnamed: 0'] =df_TC_bgt['Unnamed: 0'].replace("Total Leased Area (sf) (Exclude Directors)", 'Total Leased Area')
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Cumulative Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_row_1.loc[(df_row_1['Unnamed: 0'].str.contains('Cumulative Leased Area')), [col_change]] = df_row_1['(Sq  ft)']
            df_row_1.loc[df_row_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area'
            df_TC_bgt = pd.concat([df_TC_bgt,df_row,df_row_1])

            df_TC_bgt = df_TC_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_TC_bgt = df_TC_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_TC_bgt.loc[25, 'Parameter'] = "OCC - MTD"
            df_TC_bgt.loc[26, 'Parameter'] = "OCC - YTD"
            df_TC_bgt.loc[32, 'Parameter'] = "Rental - MTD"
            df_TC_bgt.loc[33, 'Parameter'] = "Rental - YTD"
            df_TC_bgt = pd.melt(df_TC_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_TC_bgt = df_TC_bgt[df_TC_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_TC_bgt['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]

            df_TC_bgt_inc = pd.read_excel(io.BytesIO(file_content), header = 1, skiprows=7)
            df_TC_bgt_inc = df_TC_bgt_inc[df_TC_bgt_inc['Tenant']== 'Monthly Income']
            df_TC_bgt_inc = df_TC_bgt_inc.drop(columns=[col for col in df_TC_bgt_inc.columns.astype(str) if 'Unnamed' in col])
            df_TC_bgt_inc = df_TC_bgt_inc[[col for col in df_TC_bgt_inc.columns if "Tenant" in str(col) or (str(year) in str(col) and ".3" in str(col))]]
            df_TC_bgt_inc = df_TC_bgt_inc.rename(columns={'Tenant': 'Parameter'})
            df_TC_bgt_inc = pd.melt(df_TC_bgt_inc, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_TC_bgt_inc['Period'] = df_TC_bgt_inc['Period'].str.replace(r'\.\d$', '', regex=True)
            df_TC_bgt_inc['Period'] = pd.to_datetime(df_TC_bgt_inc['Period'])
            df_TC_bgt_inc = df_TC_bgt_inc[df_TC_bgt_inc['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_TC_bgt_inc['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]
            df_TC_bgt_inc['Parameter'] = df_TC_bgt_inc['Parameter'].str.replace("Monthly Income","Rental Revenue - MTD")

            df_TC_bgt = pd.concat([df_TC_bgt, df_TC_bgt_inc])
            df_TC_bgt['Property'] = "TC"

    df_TC_final = df_TC.merge(df_TC_1, how='left', on=['Parameter', 'Period'])
    df_TC_final = df_TC_bgt.merge(df_TC_final, how='left', on=['Parameter', 'Period', 'Property'])

    print("TC")

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    count = 0
    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"{month}{year}" in file_name and "VDR + VDR86" in file_name :
            file_content = file.download_as_bytes()
            df_VDR = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_VDR = df_VDR.iloc[[1,6,7,9, 10, 13, 14], :]
            df_row = df_VDR[df_VDR['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_VDR.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_VDR.loc[(df_VDR['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_VDR['(Sq  ft)']
            df_VDR.loc[df_VDR['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_VDR.loc[df_VDR['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_VDR.loc[df_VDR['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_VDR = pd.concat([df_VDR,df_row])

            df_VDR = df_VDR.drop(columns=['(Sq  ft)', 'Total'])
            df_VDR = df_VDR.rename(columns={'Unnamed: 0' : "Parameter"})
            df_VDR.loc[9, 'Parameter'] = "OCC - MTD"
            df_VDR.loc[10, 'Parameter'] = "OCC - YTD"
            df_VDR.loc[13, 'Parameter'] = "Rental - MTD"
            df_VDR.loc[14, 'Parameter'] = "Rental - YTD"
            df_VDR = pd.melt(df_VDR, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_VDR = df_VDR[df_VDR['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]
            df_VDR['Property'] = "VDR"
            df_VDR = pd.concat([df_VDR, df_fct[df_fct['Property']=='VDR']])

            df_VDR_inc = pd.read_excel(io.BytesIO(file_content), header = 1, skiprows=7)
            df_VDR_inc = df_VDR_inc[df_VDR_inc['Tenant']== 'Monthly Income']
            df_VDR_inc = df_VDR_inc.drop(columns=[col for col in df_VDR_inc.columns.astype(str) if 'Unnamed' in col])
            df_VDR_inc = df_VDR_inc[[col for col in df_VDR_inc.columns if "Tenant" in str(col) or (str(year) in str(col) and ".3" in str(col))]]
            df_VDR_inc = df_VDR_inc.rename(columns={'Tenant': 'Parameter'})
            df_VDR_inc = pd.melt(df_VDR_inc, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_VDR_inc['Period'] = df_VDR_inc['Period'].str.replace(r'\.\d$', '', regex=True)
            df_VDR_inc['Period'] = pd.to_datetime(df_VDR_inc['Period'])
            df_VDR_inc = df_VDR_inc[df_VDR_inc['Period'].astype(str).str.contains(date.strftime("%Y-%m")) ]
            df_VDR_inc['Parameter'] = df_VDR_inc['Parameter'].str.replace("Monthly Income","Rental Revenue - MTD")
            df_VDR_inc['Property'] = "VDR"

            df_VDR = pd.concat([df_VDR, df_VDR_inc])

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"12{year-1}" in file_name and "VDR + VDR86" in file_name:
            file_content = file.download_as_bytes()
            df_VDR_1 = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_VDR_1 = df_VDR_1.iloc[[1,6,7,9, 10, 13, 14], :]
            df_row = df_VDR_1[df_VDR_1['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_VDR_1.columns:
                if py_date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_VDR_1.loc[(df_VDR_1['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_VDR_1['(Sq  ft)']
            df_VDR_1.loc[df_VDR_1['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_VDR_1.loc[df_VDR_1['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_VDR_1.loc[df_VDR_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_VDR_1 = pd.concat([df_VDR_1,df_row])

            df_VDR_1 = df_VDR_1.drop(columns=['(Sq  ft)', 'Total'])
            df_VDR_1 = df_VDR_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_VDR_1.loc[9, 'Parameter'] = "OCC - MTD"
            df_VDR_1.loc[10, 'Parameter'] = "OCC - YTD"
            df_VDR_1.loc[13, 'Parameter'] = "Rental - MTD"
            df_VDR_1.loc[14, 'Parameter'] = "Rental - YTD"
            df_VDR_1 = pd.melt(df_VDR_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            df_VDR_1 = df_VDR_1[df_VDR_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_VDR_1['Period'] = df_VDR_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "VDR & VDR#86" in file_name:
            file_content = file.download_as_bytes()
            df_VDR_bgt = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_VDR_bgt = df_VDR_bgt.iloc[[1,6,7,9, 10, 13, 14], :]
            df_row = df_VDR_bgt[df_VDR_bgt['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_VDR_bgt.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_VDR_bgt.loc[(df_VDR_bgt['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_VDR_bgt['(Sq  ft)']
            df_VDR_bgt.loc[df_VDR_bgt['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_VDR_bgt.loc[df_VDR_bgt['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_VDR_bgt.loc[df_VDR_bgt['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_VDR_bgt = pd.concat([df_VDR_bgt,df_row])

            df_VDR_bgt = df_VDR_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_VDR_bgt = df_VDR_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_VDR_bgt.loc[9, 'Parameter'] = "OCC - MTD"
            df_VDR_bgt.loc[10, 'Parameter'] = "OCC - YTD"
            df_VDR_bgt.loc[13, 'Parameter'] = "Rental - MTD"
            df_VDR_bgt.loc[14, 'Parameter'] = "Rental - YTD"
            df_VDR_bgt = pd.melt(df_VDR_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_VDR_bgt = df_VDR_bgt[df_VDR_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_VDR_bgt['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]

            df_VDR_bgt_inc = pd.read_excel(io.BytesIO(file_content), header = 1, skiprows=7)
            df_VDR_bgt_inc = df_VDR_bgt_inc[df_VDR_bgt_inc['Tenant']== 'Monthly Income']
            df_VDR_bgt_inc = df_VDR_bgt_inc.drop(columns=[col for col in df_VDR_bgt_inc.columns.astype(str) if 'Unnamed' in col])
            df_VDR_bgt_inc = df_VDR_bgt_inc[[col for col in df_VDR_bgt_inc.columns if "Tenant" in str(col) or (str(year) in str(col) and ".3" in str(col))]]
            df_VDR_bgt_inc = df_VDR_bgt_inc.rename(columns={'Tenant': 'Parameter'})
            df_VDR_bgt_inc = pd.melt(df_VDR_bgt_inc, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_VDR_bgt_inc['Period'] = df_VDR_bgt_inc['Period'].str.replace(r'\.\d$', '', regex=True)
            df_VDR_bgt_inc['Period'] = pd.to_datetime(df_VDR_bgt_inc['Period'])
            df_VDR_bgt_inc = df_VDR_bgt_inc[df_VDR_bgt_inc['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_VDR_bgt_inc['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]
            df_VDR_bgt_inc['Parameter'] = df_VDR_bgt_inc['Parameter'].str.replace("Monthly Income","Rental Revenue - MTD")

            df_VDR_bgt = pd.concat([df_VDR_bgt, df_VDR_bgt_inc])
            df_VDR_bgt['Property'] = "VDR"

    df_VDR_final = df_VDR.merge(df_VDR_1, how='left', on=['Parameter', 'Period'])
    df_VDR_final = df_VDR_bgt.merge(df_VDR_final, how='left', on=['Parameter', 'Period', 'Property'])

    print("VDR")

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    count = 0
    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"{month}{year}" in file_name and "CMC" in file_name :
            file_content = file.download_as_bytes()
            df_CMC = pd.read_excel(io.BytesIO(file_content), "Statistic", header = 1, skiprows=4)
            df_CMC = df_CMC.iloc[[10, 11, 16, 17], :]
            df_CMC = df_CMC.drop(columns=['(Sq  ft)', 'Total'])
            df_CMC = df_CMC.rename(columns={'Unnamed: 0' : "Parameter"})
            df_CMC.loc[10, 'Parameter'] = "OCC - MTD"
            df_CMC.loc[11, 'Parameter'] = "OCC - YTD"
            df_CMC.loc[16, 'Parameter'] = "Rental - MTD"
            df_CMC.loc[17, 'Parameter'] = "Rental - YTD"
            df_CMC = pd.melt(df_CMC, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_CMC = df_CMC[df_CMC['Period'].astype(str).str.contains(date.strftime("%Y-%m")) ]
            df_CMC['Property'] = "CM"
            df_CMC = pd.concat([df_CMC, df_fct[df_fct['Property']=='CM']])


            df_CMC_inc = pd.read_excel(io.BytesIO(file_content), header = 1, skiprows=6)
            df_CMC_inc = df_CMC_inc[df_CMC_inc['Tenant']== 'Monthly income']
            df_CMC_inc = df_CMC_inc.drop(columns=[col for col in df_CMC_inc.columns.astype(str) if 'Unnamed' in col])
            df_CMC_inc = df_CMC_inc[[col for col in df_CMC_inc.columns if "Tenant" in str(col) or (str(year) in str(col) and ".2" in str(col))]]
            df_CMC_inc = df_CMC_inc.rename(columns={'Tenant': 'Parameter'})
            df_CMC_inc = pd.melt(df_CMC_inc, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_CMC_inc['Period'] = df_CMC_inc['Period'].str.replace(r'\.\d$', '', regex=True)
            df_CMC_inc['Period'] = pd.to_datetime(df_CMC_inc['Period'])
            df_CMC_inc = df_CMC_inc[df_CMC_inc['Period'].astype(str).str.contains(date.strftime("%Y-%m")) ]
            df_CMC_inc['Parameter'] = df_CMC_inc['Parameter'].str.replace("Monthly income","Rental Revenue - MTD")
            df_CMC_inc['Property'] = "CM"

            df_CMC = pd.concat([df_CMC, df_CMC_inc])

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"12{year-1}" in file_name and "CMC" in file_name:
            file_content = file.download_as_bytes()
            df_CMC_1 = pd.read_excel(io.BytesIO(file_content), "Statistic", header = 1, skiprows=4)
            df_CMC_1 = df_CMC_1.iloc[[12, 13, 20, 21], :]
            df_CMC_1 = df_CMC_1.drop(columns=['(Sq  ft)', 'Total'])
            df_CMC_1 = df_CMC_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_CMC_1.loc[12, 'Parameter'] = "OCC - MTD"
            df_CMC_1.loc[13, 'Parameter'] = "OCC - YTD"
            df_CMC_1.loc[20, 'Parameter'] = "Rental - MTD"
            df_CMC_1.loc[21, 'Parameter'] = "Rental - YTD"
            df_CMC_1 = pd.melt(df_CMC_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            df_CMC_1 = df_CMC_1[df_CMC_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_CMC_1['Period'] = df_CMC_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "CMC" in file_name:
            file_content = file.download_as_bytes()
            df_CMC_bgt = pd.read_excel(io.BytesIO(file_content), "Statistic", header = 1, skiprows=4)
            df_CMC_bgt = df_CMC_bgt.iloc[[8, 9, 12, 13], :]
            df_CMC_bgt = df_CMC_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_CMC_bgt = df_CMC_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_CMC_bgt.loc[8, 'Parameter'] = "OCC - MTD"
            df_CMC_bgt.loc[9, 'Parameter'] = "OCC - YTD"
            df_CMC_bgt.loc[12, 'Parameter'] = "Rental - MTD"
            df_CMC_bgt.loc[13, 'Parameter'] = "Rental - YTD"
            df_CMC_bgt = pd.melt(df_CMC_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_CMC_bgt = df_CMC_bgt[df_CMC_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_CMC_bgt['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]

            df_CMC_bgt_inc = pd.read_excel(io.BytesIO(file_content), header = 1, skiprows=6)
            df_CMC_bgt_inc = df_CMC_bgt_inc[df_CMC_bgt_inc['Tenant']== 'Monthly income']
            df_CMC_bgt_inc = df_CMC_bgt_inc.drop(columns=[col for col in df_CMC_bgt_inc.columns.astype(str) if 'Unnamed' in col])
            df_CMC_bgt_inc = df_CMC_bgt_inc[[col for col in df_CMC_bgt_inc.columns if "Tenant" in str(col) or (str(year) in str(col) and ".2" in str(col))]]
            df_CMC_bgt_inc = df_CMC_bgt_inc.rename(columns={'Tenant': 'Parameter'})
            df_CMC_bgt_inc = pd.melt(df_CMC_bgt_inc, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_CMC_bgt_inc['Period'] = df_CMC_bgt_inc['Period'].str.replace(r'\.\d$', '', regex=True)
            df_CMC_bgt_inc['Period'] = pd.to_datetime(df_CMC_bgt_inc['Period'])
            df_CMC_bgt_inc = df_CMC_bgt_inc[df_CMC_bgt_inc['Period'].astype(str).str.contains(date.strftime("%Y-%m")) | df_CMC_bgt_inc['Period'].astype(str).str.contains(date2.strftime("%Y-%m"))]
            df_CMC_bgt_inc['Parameter'] = df_CMC_bgt_inc['Parameter'].str.replace("Monthly income","Rental Revenue - MTD")

            df_CMC_bgt = pd.concat([df_CMC_bgt, df_CMC_bgt_inc])
            df_CMC_bgt['Property'] = "CM"

    df_CMC_final = df_CMC.merge(df_CMC_1, how='left', on=['Parameter', 'Period'])
    df_CMC_final = df_CMC_bgt.merge(df_CMC_final, how='left', on=['Parameter', 'Period', 'Property'])

    print("CMC")

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    count = 0
    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"{month}{year}" in file_name and "VM" in file_name :
            file_content = file.download_as_bytes()
            df_VM = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_VM = df_VM.iloc[[1, 6,7], :]
            df_row = df_VM[df_VM['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_VM.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_VM.loc[(df_VM['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_VM['(Sq  ft)']
            df_VM.loc[df_VM['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_VM.loc[df_VM['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_VM.loc[df_VM['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_VM = pd.concat([df_VM,df_row])

            df_VM = df_VM.drop(columns=['(Sq  ft)', 'Total'])
            df_VM = df_VM.rename(columns={'Unnamed: 0' : "Parameter"})
            df_VM = pd.melt(df_VM, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_VM = df_VM[df_VM['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"12{year-1}" in file_name and "VM" in file_name:
            file_content = file.download_as_bytes()
            df_VM_1 = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_VM_1 = df_VM_1.iloc[[1,6,7], :]
            df_row = df_VM_1[df_VM_1['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_VM_1.columns:
                if py_date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_VM_1.loc[(df_VM_1['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_VM_1['(Sq  ft)']
            df_VM_1.loc[df_VM_1['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_VM_1.loc[df_VM_1['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_VM_1.loc[df_VM_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_VM_1 = pd.concat([df_VM_1,df_row])

            df_VM_1 = df_VM_1.drop(columns=['(Sq  ft)', 'Total'])
            df_VM_1 = df_VM_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_VM_1 = pd.melt(df_VM_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            df_VM_1 = df_VM_1[df_VM_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_VM_1['Period'] = df_VM_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "VM" in file_name:
            file_content = file.download_as_bytes()
            df_VM_bgt = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_VM_bgt = df_VM_bgt.iloc[[1,6,7], :]
            df_row = df_VM_bgt[df_VM_bgt['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_VM_bgt.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_VM_bgt.loc[(df_VM_bgt['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_VM_bgt['(Sq  ft)']
            df_VM_bgt.loc[df_VM_bgt['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_VM_bgt.loc[df_VM_bgt['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_VM_bgt.loc[df_VM_bgt['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_VM_bgt = pd.concat([df_VM_bgt,df_row])

            df_VM_bgt = df_VM_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_VM_bgt = df_VM_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_VM_bgt = pd.melt(df_VM_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_VM_bgt = df_VM_bgt[df_VM_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]

    df_VM_final = df_VM.merge(df_VM_1, how='left', on=['Parameter', 'Period'])
    df_VM_final = df_VM_final.merge(df_VM_bgt, how='right', on=['Parameter', 'Period'])
    df_VM_final['Property'] = "VM"

    print("VM")

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    count = 0
    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"{month}{year}" in file_name and "BV" in file_name :
            file_content = file.download_as_bytes()
            df_BV = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_BV = df_BV.iloc[[1, 6,7], :]
            df_row = df_BV[df_BV['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_BV.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_BV.loc[(df_BV['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_BV['(Sq  ft)']
            df_BV.loc[df_BV['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_BV.loc[df_BV['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_BV.loc[df_BV['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_BV = pd.concat([df_BV,df_row])

            df_BV = df_BV.drop(columns=['(Sq  ft)', 'Total'])
            df_BV = df_BV.rename(columns={'Unnamed: 0' : "Parameter"})
            df_BV = df_BV[['Parameter'] + [c for c in df_BV.columns if date.strftime("%Y-%m") in str(c)]]
            df_BV = pd.melt(df_BV, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            # df_BV = df_BV[df_BV['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"12{year-1}" in file_name and "BV" in file_name:
            file_content = file.download_as_bytes()
            df_BV_1 = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_BV_1 = df_BV_1.iloc[[1,6,7], :]
            df_row = df_BV_1[df_BV_1['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_BV_1.columns:
                if py_date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_BV_1.loc[(df_BV_1['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_BV_1['(Sq  ft)']
            df_BV_1.loc[df_BV_1['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_BV_1.loc[df_BV_1['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_BV_1.loc[df_BV_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_BV_1 = pd.concat([df_BV_1,df_row])

            df_BV_1 = df_BV_1.drop(columns=['(Sq  ft)', 'Total'])
            df_BV_1 = df_BV_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_BV_1 = pd.melt(df_BV_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            df_BV_1 = df_BV_1[df_BV_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_BV_1['Period'] = df_BV_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "BV" in file_name:
            file_content = file.download_as_bytes()
            df_BV_bgt = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_BV_bgt = df_BV_bgt.iloc[[1,6,7], :]
            df_row = df_BV_bgt[df_BV_bgt['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_BV_bgt.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_BV_bgt.loc[(df_BV_bgt['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_BV_bgt['(Sq  ft)']
            df_BV_bgt.loc[df_BV_bgt['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_BV_bgt.loc[df_BV_bgt['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_BV_bgt.loc[df_BV_bgt['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_BV_bgt = pd.concat([df_BV_bgt,df_row])

            df_BV_bgt = df_BV_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_BV_bgt = df_BV_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_BV_bgt = pd.melt(df_BV_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_BV_bgt = df_BV_bgt[df_BV_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]

    df_BV_final = df_BV.merge(df_BV_1, how='left', on=['Parameter', 'Period'])
    df_BV_final = df_BV_final.merge(df_BV_bgt, how='right', on=['Parameter', 'Period'])
    df_BV_final['Property'] = "BV"

    print("BV")

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    count = 0
    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"{month}{year}" in file_name and "BR" in file_name :
            file_content = file.download_as_bytes()
            df_BR = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_BR = df_BR.iloc[[1, 6, 7], :]
            df_row = df_BR[df_BR['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_BR.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_BR.loc[(df_BR['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_BR['(Sq  ft)']
            df_BR.loc[df_BR['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_BR.loc[df_BR['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_BR.loc[df_BR['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_BR = pd.concat([df_BR,df_row])


            df_BR = df_BR.drop(columns=['(Sq  ft)', 'Total'])
            df_BR = df_BR.rename(columns={'Unnamed: 0' : "Parameter"})
            df_BR = df_BR[['Parameter'] + [c for c in df_BR.columns if date.strftime("%Y-%m") in str(c)]]
            df_BR = pd.melt(df_BR, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            # df_BR = df_BR[df_BR['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"12{year-1}" in file_name and "BR" in file_name:
            file_content = file.download_as_bytes()
            df_BR_1 = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_BR_1 = df_BR_1.iloc[[1,6,7], :]
            df_row = df_BR_1[df_BR_1['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_BR_1.columns:
                if py_date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_BR_1.loc[(df_BR_1['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_BR_1['(Sq  ft)']
            df_BR_1.loc[df_BR_1['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_BR_1.loc[df_BR_1['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_BR_1.loc[df_BR_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_BR_1 = pd.concat([df_BR_1,df_row])

            df_BR_1 = df_BR_1.drop(columns=['(Sq  ft)', 'Total'])
            df_BR_1 = df_BR_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_BR_1 = df_BR_1[['Parameter'] + [c for c in df_BR_1.columns if py_date.strftime("%Y-%m") in str(c)]]
            df_BR_1 = pd.melt(df_BR_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            # df_BR_1 = df_BR_1[df_BR_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_BR_1['Period'] = df_BR_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "BR" in file_name:
            file_content = file.download_as_bytes()
            df_BR_bgt = pd.read_excel(io.BytesIO(file_content), "Statistics", header = 1, skiprows=4)
            df_BR_bgt = df_BR_bgt.iloc[[1,6,7], :]
            df_row = df_BR_bgt[df_BR_bgt['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_BR_bgt.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_BR_bgt.loc[(df_BR_bgt['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_BR_bgt['(Sq  ft)']
            df_BR_bgt.loc[df_BR_bgt['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_BR_bgt.loc[df_BR_bgt['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_BR_bgt.loc[df_BR_bgt['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_BR_bgt = pd.concat([df_BR_bgt,df_row])

            df_BR_bgt = df_BR_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_BR_bgt = df_BR_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_BR_bgt = df_BR_bgt[['Parameter'] + [c for c in df_BR_bgt.columns if date.strftime("%Y-%m") in str(c)]]
            df_BR_bgt = pd.melt(df_BR_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            # df_BR_bgt = df_BR_bgt[df_BR_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]

    df_BR_final = df_BR.merge(df_BR_1, how='left', on=['Parameter', 'Period'])
    df_BR_final = df_BR_final.merge(df_BR_bgt, how='right', on=['Parameter', 'Period'])
    df_BR_final['Property'] = "BR"
    
    print("BR")

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year}/'

    client = storage.Client()
    bucket = client.bucket(bucket_name)
    files = bucket.list_blobs(prefix=folder_name)

    count = 0
    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"{month}{year}" in file_name and "BGV" in file_name :
            file_content = file.download_as_bytes()
            df_BGV = pd.read_excel(io.BytesIO(file_content), "Statistic", header = 1, skiprows=4)
            df_BGV = df_BGV.iloc[[1, 6, 7], :]
            df_row = df_BGV[df_BGV['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_BGV.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_BGV.loc[(df_BGV['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_BGV['(Sq  ft)']
            df_BGV.loc[df_BGV['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_BGV.loc[df_BGV['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_BGV.loc[df_BGV['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_BGV = pd.concat([df_BGV,df_row])

            df_BGV = df_BGV.drop(columns=['(Sq  ft)', 'Total'])
            df_BGV = df_BGV.rename(columns={'Unnamed: 0' : "Parameter"})
            df_BGV = pd.melt(df_BGV, id_vars=['Parameter'], var_name='Period', value_name='CY Actual')
            df_BGV = df_BGV[df_BGV['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]

    folder_name = f'Monthly_Asset_Review/Input/small_prop/{year-1}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if f"12{year-1}" in file_name and "BGV" in file_name:
            file_content = file.download_as_bytes()
            df_BGV_1 = pd.read_excel(io.BytesIO(file_content), "Statistic", header = 1, skiprows=4)
            df_BGV_1 = df_BGV_1.iloc[[1,6,7], :]
            df_row = df_BGV_1[df_BGV_1['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_BGV_1.columns:
                if py_date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_BGV_1.loc[(df_BGV_1['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_BGV_1['(Sq  ft)']
            df_BGV_1.loc[df_BGV_1['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_BGV_1.loc[df_BGV_1['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_BGV_1.loc[df_BGV_1['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_BGV_1 = pd.concat([df_BGV_1,df_row])

            df_BGV_1 = df_BGV_1.drop(columns=['(Sq  ft)', 'Total'])
            df_BGV_1 = df_BGV_1.rename(columns={'Unnamed: 0' : "Parameter"})
            df_BGV_1 = pd.melt(df_BGV_1, id_vars=['Parameter'], var_name='Period', value_name='PY Actual')
            df_BGV_1 = df_BGV_1[df_BGV_1['Period'].astype(str).str.contains(py_date.strftime("%Y-%m"))]
            df_BGV_1['Period'] = df_BGV_1['Period'] + pd.DateOffset(years= 1)

    folder_name = f'Monthly_Asset_Review/Input/Budget/{year}/'
    files = bucket.list_blobs(prefix=folder_name)

    for file in files:
        file_name = file.name[file.name.rfind('/') + 1:]
        if "BGV" in file_name:
            file_content = file.download_as_bytes()
            df_BGV_bgt = pd.read_excel(io.BytesIO(file_content), "Statistic", header = 1, skiprows=4)
            df_BGV_bgt = df_BGV_bgt.iloc[[1,6,7], :]
            df_row = df_BGV_bgt[df_BGV_bgt['Unnamed: 0'] == "Leased Area (sf)"]
            for col in df_BGV_bgt.columns:
                if date.strftime("%Y-%m") in str(col):
                    col_change = col
            df_BGV_bgt.loc[(df_BGV_bgt['Unnamed: 0']== 'Leased Area (sf)'), [col_change]] = df_BGV_bgt['(Sq  ft)']
            df_BGV_bgt.loc[df_BGV_bgt['Unnamed: 0']== 'Leased Area (sf)', 'Unnamed: 0'] = 'Total Lettable Area'
            df_BGV_bgt.loc[df_BGV_bgt['Unnamed: 0'].str.contains('Total Leased Area'), 'Unnamed: 0'] = 'Total Leased Area'
            df_BGV_bgt.loc[df_BGV_bgt['Unnamed: 0'].str.contains('Cumulative Leased Area'), 'Unnamed: 0'] = 'Total Leased Area - YTD'
            df_row.loc[(df_row['Unnamed: 0'].str.contains('Leased Area')), [col_change]] = col_change.month * df_row['(Sq  ft)']
            df_row.loc[df_row['Unnamed: 0'].str.contains('Leased Area'), 'Unnamed: 0'] = 'Total Lettable Area - YTD'
            df_BGV_bgt = pd.concat([df_BGV_bgt,df_row])

            df_BGV_bgt = df_BGV_bgt.drop(columns=['(Sq  ft)', 'Total'])
            df_BGV_bgt = df_BGV_bgt.rename(columns={'Unnamed: 0' : "Parameter"})
            df_BGV_bgt = pd.melt(df_BGV_bgt, id_vars=['Parameter'], var_name='Period', value_name='CY Budget')
            df_BGV_bgt = df_BGV_bgt[df_BGV_bgt['Period'].astype(str).str.contains(date.strftime("%Y-%m"))]

    df_BGV_final = df_BGV.merge(df_BGV_1, how='left', on=['Parameter', 'Period'])
    df_BGV_final = df_BGV_final.merge(df_BGV_bgt, how='right', on=['Parameter', 'Period'])
    df_BGV_final['Property'] = "BGV"

    print("BGV")

    df_resiocc = pd.concat([df_AR_final[(df_AR_final['Parameter'].isin(['Total Lettable Area', 'Total Leased Area', 'Total Leased Area - YTD', 'Total Lettable Area - YTD'])) & (df_AR_final['Period'].astype(str).str.contains(date.strftime("%Y-%m")))],
                       df_HANA_final[(df_HANA_final['Parameter'].isin(['Total Lettable Area', 'Total Leased Area', 'Total Leased Area - YTD', 'Total Lettable Area - YTD'])) & (df_HANA_final['Period'].astype(str).str.contains(date.strftime("%Y-%m")))],
                       df_TC_final[(df_TC_final['Parameter'].isin(['Total Lettable Area', 'Total Leased Area', 'Total Leased Area - YTD', 'Total Lettable Area - YTD'])) & (df_TC_final['Period'].astype(str).str.contains(date.strftime("%Y-%m")))],
                       df_VDR_final[(df_VDR_final['Parameter'].isin(['Total Lettable Area', 'Total Leased Area', 'Total Leased Area - YTD', 'Total Lettable Area - YTD'])) & (df_VDR_final['Period'].astype(str).str.contains(date.strftime("%Y-%m")))],
                       df_BGV_final, df_BR_final, df_BV_final, df_VM_final])
    df_resiocc = df_resiocc.groupby(['Parameter', 'Period'])[['PY Actual', 'CY Budget', 'CY Actual']].sum()
    df_resiocc = df_resiocc.reset_index()
    df_resiocc = df_resiocc.drop(columns={'Parameter', 'Period'})
    df_resiocc_0 = df_resiocc.loc[0]/df_resiocc.loc[2]
    df_resiocc_0 = df_resiocc_0.to_frame().T
    df_resiocc_0['Parameter'] = 'Occupancy - MTD'
    df_resiocc_1 = df_resiocc.loc[1]/df_resiocc.loc[3]
    df_resiocc_1 = df_resiocc_1.to_frame().T
    df_resiocc_1['Parameter'] = 'Occupancy - YTD'
    df_resiocc = pd.concat([df_resiocc_0, df_resiocc_1])
    df_resiocc['Period'] = datetime.datetime(year,date.month,1)
    df_resiocc['Property'] = "Residential"

    df_offocc = pd.concat([df_MT_final[(df_MT_final['Parameter'].isin(['Total Lettable Area', 'Total Leased Area', 'Total Leased Area - YTD', 'Total Lettable Area - YTD'])) & (df_MT_final['Period'].astype(str).str.contains(date.strftime("%Y-%m")))],
                        df_CT_final[(df_CT_final['Parameter'].isin(['Total Lettable Area', 'Total Leased Area', 'Total Leased Area - YTD', 'Total Lettable Area - YTD'])) & (df_CT_final['Period'].astype(str).str.contains(date.strftime("%Y-%m")))]])
    df_offocc = df_offocc.groupby(['Parameter', 'Period'])[['PY Actual', 'CY Budget', 'CY Actual']].sum()
    df_offocc = df_offocc.reset_index()
    df_offocc = df_offocc.drop(columns={'Parameter', 'Period'})
    df_offocc_0 = df_offocc.loc[0]/df_offocc.loc[2]
    df_offocc_0 = df_offocc_0.to_frame().T
    df_offocc_0['Parameter'] = 'Occupancy - MTD'
    df_offocc_1 = df_offocc.loc[1]/df_offocc.loc[3]
    df_offocc_1 = df_offocc_1.to_frame().T
    df_offocc_1['Parameter'] = 'Occupancy - YTD'
    df_offocc = pd.concat([df_offocc_0, df_offocc_1])
    df_offocc['Period'] = datetime.datetime(year,date.month,1)
    df_offocc['Property'] = "Office"

    df_allproperty = pd.concat([df_MT_final, df_CT_final, df_AR_final, df_HANA_final,df_TC_final, df_VDR_final, df_CMC_final, df_MW_final, df_final, df_resifinal, df_officefinal, df_bgt, df_offocc, df_resiocc], ignore_index=True)

    df_allproperty['% YoY'] = (df_allproperty['CY Actual']/df_allproperty['PY Actual']-1).astype(float)
    df_allproperty['vs Bgt'] = (df_allproperty['CY Actual']/df_allproperty['CY Budget']-1).astype(float)
    df_allproperty['% YoY sign'] = df_allproperty['% YoY']
    df_allproperty['vs Bgt sign'] = df_allproperty['vs Bgt']

    df_allproperty['Parameter'] = df_allproperty['Parameter'].str.replace("OCC", "Occupancy")
    df_allproperty.loc[df_allproperty['Parameter'].apply(lambda x: "Occupancy" in x), ['CY Actual', 'PY Actual', 'CY Budget']] *= 100
    df_allproperty.loc[df_allproperty['Parameter'].str.contains("Occupancy|NPI Margin"), ['CY Actual', 'PY Actual', 'CY Budget']] = df_allproperty.loc[df_allproperty['Parameter'].str.contains("Occupancy|NPI Margin"), ['CY Actual', 'PY Actual', 'CY Budget']].astype(float).round(1)
    df_allproperty.loc[df_allproperty['Parameter'].str.contains("Rental - MTD|Rental - YTD|% rent"), ['CY Actual', 'PY Actual', 'CY Budget']] = df_allproperty.loc[df_allproperty['Parameter'].str.contains("Rental - MTD|Rental - YTD|% rent"), ['CY Actual', 'PY Actual', 'CY Budget']].astype(float).round(2)

    df_allproperty.loc[(df_allproperty['Property'].isin(["MT","CT", "Office", "Residential", "MW"])) & (~df_allproperty['Parameter'].str.contains("Occupancy|Rental - MTD|Rental - YTD|NPI Margin - MTD|NPI Margin - YTD|Portfolio Revenue|% rent")) , ['CY Actual', 'PY Actual', 'CY Budget']] /= 1000000
    df_allproperty.loc[(df_allproperty['Property'].isin(["MT","CT", "Office", "Residential", "MW"])) & (~df_allproperty['Parameter'].str.contains("Occupancy|Rental - MTD|Rental - YTD|NPI Margin - MTD|NPI Margin - YTD|Portfolio Revenue|% rent")) , ['CY Actual', 'PY Actual', 'CY Budget']] = df_allproperty.loc[(df_allproperty['Property'].isin(["MT","CT", "Office", "Residential", "MW"])) & (~df_allproperty['Parameter'].str.contains("Occupancy|Rental - MTD|Rental - YTD|NPI Margin - MTD|NPI Margin - YTD|Portfolio Revenue|% rent")) , ['CY Actual', 'PY Actual', 'CY Budget']].astype(float).round(1)

    df_allproperty.loc[(df_allproperty['Property'].isin(["AR","HANA", "TC", "VDR", "CM"])) & (~df_allproperty['Parameter'].str.contains("Occupancy|Rental - MTD|Rental - YTD|NPI Margin - MTD|NPI Margin - YTD|Revenue - YTD|Net Property Income - YTD")) , ['CY Actual', 'PY Actual', 'CY Budget']] /= 1000
    df_allproperty.loc[(df_allproperty['Property'].isin(["AR","HANA", "TC", "VDR", "CM"])) & (~df_allproperty['Parameter'].str.contains("Occupancy|Rental - MTD|Rental - YTD|NPI Margin - MTD|NPI Margin - YTD|Revenue - YTD|Net Property Income - YTD")) , ['CY Actual', 'PY Actual', 'CY Budget']] = df_allproperty.loc[(df_allproperty['Property'].isin(["AR","HANA", "TC", "VDR", "CM"])) & (~df_allproperty['Parameter'].str.contains("Occupancy|Rental - MTD|Rental - YTD|NPI Margin - MTD|NPI Margin - YTD|Revenue - YTD|Net Property Income - YTD")) , ['CY Actual', 'PY Actual', 'CY Budget']].fillna(0).round(0).astype(int)

    df_allproperty.loc[(df_allproperty['Property'].isin(["AR","HANA", "TC", "VDR", "CM"])) & (df_allproperty['Parameter'].str.contains("Revenue - YTD|Net Property Income - YTD")) , ['CY Actual', 'PY Actual', 'CY Budget']] /= 1000000
    df_allproperty.loc[(df_allproperty['Property'].isin(["AR","HANA", "TC", "VDR", "CM"])) & (df_allproperty['Parameter'].str.contains("Revenue - YTD|Net Property Income - YTD")) , ['CY Actual', 'PY Actual', 'CY Budget']] = df_allproperty.loc[(df_allproperty['Property'].isin(["AR","HANA", "TC", "VDR", "CM"])) & (df_allproperty['Parameter'].str.contains("Revenue - YTD|Net Property Income - YTD")) , ['CY Actual', 'PY Actual', 'CY Budget']].astype(float).round(1)

    df_allproperty.loc[(df_allproperty['Property'].isin(["Residential"])) & (df_allproperty['Parameter'].str.contains("Portfolio Revenue")) , ['CY Actual', 'PY Actual', 'CY Budget']] /= 1000
    df_allproperty.loc[(df_allproperty['Property'].isin(["Residential"])) & (df_allproperty['Parameter'].str.contains("Portfolio Revenue")) , ['CY Actual', 'PY Actual', 'CY Budget']] = df_allproperty.loc[(df_allproperty['Property'].isin(["Residential"])) & (df_allproperty['Parameter'].str.contains("Portfolio Revenue")) , ['CY Actual', 'PY Actual', 'CY Budget']].fillna(0).round(0).astype(int)

    df_allproperty.loc[df_allproperty['Period'].astype(str).str.contains(date.strftime("%Y-%m")), 'Status'] = 'Actual'
    df_allproperty.loc[df_allproperty['Period'].astype(str).str.contains(date2.strftime("%Y-%m")), 'Status'] = 'Forecast'

    df_allproperty = df_allproperty[~df_allproperty['Parameter'].str.contains("Total Leased Area|Total Lettable Area")]
    df_allproperty['% YoY'] = (df_allproperty['% YoY']*100).round(1)
    df_allproperty['vs Bgt'] = (df_allproperty['vs Bgt']*100).round(1)
    # df_allproperty[['% YoY', 'vs Bgt', 'CY Actual', 'PY Actual']] = df_allproperty[['% YoY', 'vs Bgt', 'CY Actual', 'PY Actual']].fillna("")

    df_allproperty['% YoY'] = df_allproperty['% YoY'].astype(str)
    df_allproperty.loc[df_allproperty['% YoY']!= "", '% YoY'] = df_allproperty.loc[df_allproperty['% YoY'].notnull(), '% YoY'].astype(str) + "%"
    df_allproperty['vs Bgt'] = df_allproperty['vs Bgt'].astype(str)
    df_allproperty.loc[df_allproperty['vs Bgt']!= "", 'vs Bgt'] = df_allproperty.loc[df_allproperty['vs Bgt'].notnull(), 'vs Bgt'].astype(str) + "%"

    columns_to_format = ['CY Budget', 'CY Actual', 'PY Actual']

    for col in columns_to_format:
        df_allproperty[col] = df_allproperty[col].astype(str).apply(
            lambda value: f"{str(value)[:-3]},{str(value)[-3:]}" if len(str(value)) > 3 and '.' not in str(value) else str(value))
        df_allproperty[col] = df_allproperty.apply(
            lambda row: f"{str(row[col])}0" if ('.' in str(row[col]) and len(str(row[col]).split('.')[-1]) < 2) and ('Rental -' in row['Parameter'] or 'Rental w' in row['Parameter']) else str(row[col]),
            axis=1
        )

    df_allproperty= df_allproperty.rename(columns={"CY Budget":"CY_Budget",
                                    "CY Actual":"CY_Actual",
                                    "PY Actual":"PY_Actual",
                                    "% YoY":"YoY",
                                    "vs Bgt":"vs_Bgt",
                                    "% YoY sign":"YoY_Sign",
                                    "vs Bgt sign": "vs_Bgt_Sign"})
    df_allproperty['Period']= pd.to_datetime(df_allproperty['Period']).dt.date
    df_allproperty['YoY_Sign']= pd.to_numeric(df_allproperty['YoY_Sign'])
    df_allproperty['vs_Bgt_Sign']= pd.to_numeric(df_allproperty['vs_Bgt_Sign'])

    df_unpivot = pd.concat([df_resifinal, df_officefinal, df_offocc, df_resiocc], ignore_index=True)
    df_unpivot = df_unpivot[(df_unpivot['Property'].isin(['Office', "Residential"])) & (df_unpivot['Parameter'].str.contains("Revenue|Net Property Income|Expenses|Occupancy"))  & (df_unpivot['Period'].astype(str).str.contains(date.strftime("%Y-%m")))]
    df_unpivot = pd.melt(df_unpivot, id_vars=['Parameter', 'Period', 'Property'], var_name='Type', value_name='Value')
    df_unpivot['Period']= pd.to_datetime(df_unpivot['Period']).dt.date
    df_unpivot['Value']= pd.to_numeric(df_unpivot['Value'])

    print("final")

    client = bigquery.Client()
    delete_query = f"""
    DELETE FROM `mplgcp.Asset_Management.MAR_Final`
    WHERE (EXTRACT(MONTH FROM Period) = EXTRACT(MONTH FROM DATE_SUB(CURRENT_DATE(), INTERVAL 1 MONTH)) AND EXTRACT(YEAR FROM Period) = EXTRACT(YEAR FROM DATE_SUB(CURRENT_DATE(), INTERVAL 1 MONTH)) AND status="Actual") or (EXTRACT(MONTH FROM Period) = EXTRACT(MONTH FROM DATE_SUB(CURRENT_DATE(), INTERVAL 0 MONTH)) AND EXTRACT(YEAR FROM Period) = EXTRACT(YEAR FROM DATE_SUB(CURRENT_DATE(), INTERVAL 0 MONTH)) AND status="Forecast")
    """
    query_job = client.query(delete_query)
    query_job.result()

    client = bigquery.Client()
    delete_query = f"""
    DELETE FROM `mplgcp.Asset_Management.MAR_Breakdown`
    WHERE (EXTRACT(MONTH FROM Period) = EXTRACT(MONTH FROM DATE_SUB(CURRENT_DATE(), INTERVAL 1 MONTH)) AND EXTRACT(YEAR FROM Period) = EXTRACT(YEAR FROM DATE_SUB(CURRENT_DATE(), INTERVAL 1 MONTH))) 
    """
    query_job = client.query(delete_query)
    query_job.result()


    client = bigquery.Client(project='mplgcp')
    table_id = "mplgcp.Asset_Management.MAR_Final"

    job_config = bigquery.LoadJobConfig(
        write_disposition=bigquery.WriteDisposition.WRITE_APPEND,
    )
    job = client.load_table_from_dataframe(df_allproperty, table_id, job_config=job_config)
    job.result()

    client = bigquery.Client(project='mplgcp')
    table_id = "mplgcp.Asset_Management.MAR_Breakdown"

    job_config = bigquery.LoadJobConfig(
        write_disposition=bigquery.WriteDisposition.WRITE_APPEND,
    )
    job = client.load_table_from_dataframe(df_unpivot, table_id, job_config=job_config)
    job.result()

    # WALE calculation (merged in from the former am-wale-calculation function).
    # Runs last, reading the rental schedules copied to GCS above.
    try:
        wale_run()
    except Exception:
        wale_log.exception("WALE calculation failed")

    return 'Successfully Running'


# ---------------------------------------------------------------------------
# WALE (weighted average lease expiry) per property.
# Formerly the separate am-wale-calculation Cloud Function (port of the
# BigQuery notebook "WALE calculation"). Reads last month's rental schedules
# from gs://mpl_asset_management/Monthly_Asset_Review/Input/... and writes one
# row per property to mplgcp.Asset_Management.WALE_final.
#   - Date is stored as the 1st of last month.
#   - Each run replaces that month's rows for the properties it computed.
#   - A property whose file isn't found is skipped and logged.
# ---------------------------------------------------------------------------
import logging
from pandas.tseries.offsets import MonthEnd

logging.basicConfig(level=logging.INFO)
wale_log = logging.getLogger("wale")

WALE_BUCKET = "mpl_asset_management"
WALE_TABLE = "mplgcp.Asset_Management.WALE_final"


def _wale_read(blob, sheet, skiprows):
    return pd.read_excel(io.BytesIO(blob.download_as_bytes()), sheet, header=1, skiprows=skiprows)


def _wale(df, EoM, new_marker, new_mode):
    """new_mode 'eq' drops Tenant == marker, 'contains' drops Tenant containing marker."""
    df = df.copy()
    df["Start"] = pd.to_datetime(df["Start"])
    df["End"] = pd.to_datetime(df["End"])
    df["Tenant"] = df["Tenant"].str.strip()
    if new_mode == "eq":
        keep = df["Tenant"] != new_marker
    else:
        keep = ~df["Tenant"].str.contains(new_marker, na=False)
    df = df[keep & (df["End"] > EoM)]
    df = df.sort_values("End").groupby(["Unit"], as_index=False).last()
    df["Balance_Tenure"] = ((df["End"] - EoM).dt.days + 1) / 365.25
    df["Annual_Rental_Revenue"] = df["Leased_Area"].astype(float) * df["Gross_psf"].astype(float) * 12
    by_rent = (df["Balance_Tenure"] * df["Annual_Rental_Revenue"]).sum() / df["Annual_Rental_Revenue"].sum()
    by_area = (df["Balance_Tenure"] * df["Leased_Area"]).sum() / df["Leased_Area"].sum()
    return float(by_rent), float(by_area)


def _wale_cut(df, col, text):
    return df.loc[: df[df[col].str.contains(text, na=False)].index[0] - 1]


def _wale_blobs(bucket, prefix):
    return [(b, b.name[b.name.rfind("/") + 1 :]) for b in bucket.list_blobs(prefix=prefix)]


def wale_compute(today=None):
    today = today or datetime.date.today()
    date = today + relativedelta(months=-1)
    year = date.year
    month = date.strftime("%m")
    EoM = pd.Timestamp(date) + MonthEnd(0)
    bucket = storage.Client().bucket(WALE_BUCKET)
    base = "Monthly_Asset_Review/Input"
    results = {}

    # CT / MT: "<prop>/<year>/..._<MM>-..." sheet = prop
    for prop in ("CT", "MT"):
        val = None
        for blob, name in _wale_blobs(bucket, f"{base}/{prop}/{year}/"):
            if f"_{month}-" in name:
                df = _wale_read(blob, prop, 5)
                df = _wale_cut(df, "Unit", "Monthly Income")
                df = df[df["Tenant"].notnull()]
                df = df[["Unit", "Tenant", "Start", "End", "Area.1", "(psf).2"]]
                df = df.rename(columns={"Area.1": "Leased_Area", "(psf).2": "Gross_psf"})
                val = _wale(df, EoM, "New Tenant", "eq")
                wale_log.info("WALE %s from %s", prop, name)
        if val:
            results[prop] = val

    # MW: prefer "ACT % RENT" file, else "(FINAL)." file
    def mw(blob):
        df = _wale_read(blob, "MW-Rent " + str(year), 5)
        df = _wale_cut(df, "Tenant", "Level 3 Total")
        df = df[df["Tenant"].notnull()]
        df = df[df["Unit No."].notnull()]
        df = df[["Unit No.", "Tenant", "Lease.1", "Lease.2", "Leased", "Gross Rent"]]
        df = df.rename(columns={"Unit No.": "Unit", "Lease.1": "Start", "Lease.2": "End",
                                "Leased": "Leased_Area", "Gross Rent": "Gross_psf"})
        return _wale(df, EoM, "New Tenant", "eq")

    mw_files = _wale_blobs(bucket, f"{base}/MW/{year}/")
    for tag in ("ACT % RENT", "(FINAL)."):
        for blob, name in mw_files:
            if f"_{month}-" in name and tag in name:
                results["MW"] = mw(blob)
                wale_log.info("WALE MW from %s", name)
        if "MW" in results:
            break

    # AR
    for blob, name in _wale_blobs(bucket, f"{base}/AR/{year}/"):
        if f"{month}{year}" in name:
            df = _wale_read(blob, "Cashflow revenue", 6)
            df = _wale_cut(df, "Tenant", "Monthly Income")
            df = df[df["Tenant"].notnull()]
            df = df[["No.", "Tenant", "Start", "End", "Area", "(psf)"]]
            df = df.rename(columns={"No.": "Unit", "Area": "Leased_Area", "(psf)": "Gross_psf"})
            results["AR"] = _wale(df, EoM, "New Lease", "contains")
            wale_log.info("WALE AR from %s", name)

    # HANA
    for blob, name in _wale_blobs(bucket, f"{base}/HANA/{year}/"):
        if f"{month}{year}" in name:
            df = _wale_read(blob, "Rental schedule " + str(year), 6)
            df = _wale_cut(df, "Tenant", "Monthly Income")
            df = df[df["Tenant"].notnull()]
            df = df[["Unnamed: 0", "Tenant", "Start", "End", "Area.1", "(psf)"]]
            df = df.rename(columns={"Unnamed: 0": "Unit", "Area.1": "Leased_Area", "(psf)": "Gross_psf"})
            results["HANA"] = _wale(df, EoM, "New Lease", "contains")
            wale_log.info("WALE HANA from %s", name)

    # small_prop: TC, VDR, CMC (stored as CM)
    small = _wale_blobs(bucket, f"{base}/small_prop/{year}/")
    specs = [
        ("TC", "TC", 7, "Monthly Income", "Unnamed: 2"),
        ("VDR", "VDR + VDR86", 7, "Monthly Income", "No."),
        ("CM", "CMC", 6, "Total lettable area", "Unit"),
    ]
    for prop, tag, skip, end_text, unit_col in specs:
        for blob, name in small:
            if f"{month}{year}" in name and tag in name:
                df = _wale_read(blob, "Rental schedule " + str(year), skip)
                df = _wale_cut(df, "Tenant", end_text)
                df = df[df["Tenant"].notnull()]
                df = df[[unit_col, "Tenant", "Start", "End", "Area.1", "(psf)"]]
                df = df.rename(columns={unit_col: "Unit", "Area.1": "Leased_Area", "(psf)": "Gross_psf"})
                results[prop] = _wale(df, EoM, "New Lease", "contains")
                wale_log.info("WALE %s from %s", prop, name)

    period = date.replace(day=1)
    order = ["CT", "MT", "MW", "AR", "HANA", "TC", "VDR", "CM"]
    rows = [
        {"Date": period, "Property": p, "WALE_GrossRent": results[p][0], "WALE_Area": results[p][1]}
        for p in order if p in results
    ]
    missing = [p for p in order if p not in results]
    return period, rows, missing


def wale_write(period, rows):
    client = bigquery.Client(project="mplgcp")
    props = [r["Property"] for r in rows]
    client.query(
        f"DELETE FROM `{WALE_TABLE}` WHERE Date = @d AND Property IN UNNEST(@p)",
        job_config=bigquery.QueryJobConfig(query_parameters=[
            bigquery.ScalarQueryParameter("d", "DATE", period),
            bigquery.ArrayQueryParameter("p", "STRING", props),
        ]),
    ).result()
    job = client.load_table_from_dataframe(
        pd.DataFrame(rows), WALE_TABLE,
        job_config=bigquery.LoadJobConfig(
            write_disposition="WRITE_APPEND",
            schema=[
                bigquery.SchemaField("Date", "DATE"),
                bigquery.SchemaField("Property", "STRING"),
                bigquery.SchemaField("WALE_GrossRent", "FLOAT"),
                bigquery.SchemaField("WALE_Area", "FLOAT"),
            ],
        ),
    )
    job.result()


def wale_run():
    period, rows, missing = wale_compute()
    if missing:
        wale_log.warning("WALE %s: no input file found for %s", period, ", ".join(missing))
    if not rows:
        wale_log.error("WALE %s: nothing computed, nothing written", period)
        return
    wale_write(period, rows)
    wale_log.info("WALE %s: wrote %d rows", period, len(rows))
