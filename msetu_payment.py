import requests
from flask import jsonify
from openpyxl import Workbook, load_workbook
import os
from io import BytesIO
import time
import re
import boto3

# API endpoints
API1_URL = "https://msetu-uat.m-devsecops.com/MSetu/api/Login/Login"
API2_URL = "https://msetu-uat.m-devsecops.com/MSetu/api/BigQueryAPI/BQPayment"
EXCEL_FILE = "D:\\Digital Crown\\Report\\"
ACCOUNT_ID = "773c1247f8bd85b849c2ce558debea50"
ACCESS_KEY = "733ed15ab134bdcd6ecc283baa3e535e"
SECRET_KEY = "c82866b1374347e1031e28bbddf3b15873ed0104e92788c85f40056e753d00d6"
BUCKET = "dcchatgpt"

def get_auth_token():
    # Body for API 1
    payload = {
        "TokenId": "mahindraext\\DM181-K",
        "PassWord": "Password1",
        "Timestamp": "2025-08-11 15:41:21"
    }

    response = requests.post(API1_URL, json=payload)
    response.raise_for_status()  # raise error if request failed

    data = response.json()
    # Extract token from response
    token = data["ResponseData"][0]["JWTAuthToken"]
    return token

def msetu_payment(data):
    global start_date, end_date
    token = get_auth_token()
    dates = re.findall(r"\d{4}-\d{2}-\d{2}", data)
    if len(dates) == 2:
        start_date, end_date = dates
    # Body for API 2
    otherCondition = f"CLEAR_DATE >= '{start_date}' and CLEAR_DATE <= '{end_date}'"
    payload = {
        "PageNo": 1,
        "PageSize": 10,
        "otherConditions": otherCondition,
        "SR_GR_NO": "",
        "VendorCodes": ""
    }
    headers = {
        "Authorization": f"Bearer {token}",  # pass JWT token here
        "Content-Type": "application/json"
    }

    response = requests.post(API2_URL, json=payload, headers=headers)
    try:
        response.raise_for_status()
    except requests.exceptions.HTTPError as e:
        print(f"HTTP Error: {e}")
        print(f"Response content: {response.text}")
    # Convert response to Python dict
    data = response.json()
    print(data)
    # Extract rows
    rows = data["ResponseData"]["data"]["rows"]
    if not rows:
        return None
    else :
        headers = list(rows[0].keys())  # column names from dict keys
        wb = Workbook()
        ws = wb.active
        ws.title = "M-Setu Payment Report"
        ws.append(headers)
        file_name = 'msetu-payment-report-' + str(round(time.time() * 1000)) + ".xlsx"
        for row in rows:
            ws.append(list(row.values()))  # write row data
        # save into file for testing
        # wb.save(EXCEL_FILE + file_name)
        # convert to byte
        stream = BytesIO()
        wb.save(stream)
        stream.seek(0)  # reset pointer
        save_file(stream.getvalue() , file_name)  # return as byte array
        return file_name

def save_file(byte_data,file_name):
    s3 = boto3.client(
        "s3",
        endpoint_url=f"https://{ACCOUNT_ID}.r2.cloudflarestorage.com",
        aws_access_key_id=ACCESS_KEY,
        aws_secret_access_key=SECRET_KEY,
    )
    file_path = "uploads/" + file_name
    # s3.upload_file(byte_data, BUCKET, file_path)
    s3.put_object(Bucket=BUCKET, Key=file_path, Body=bytes(byte_data))