import requests
from flask import jsonify
from openpyxl import Workbook, load_workbook
import os
from io import BytesIO
import time
import boto3

# API endpoints
API1_URL = "https://mahindra.test.apimanagement.in30.hana.ondemand.com/v2/OAuthService/GenerateToken"
API2_URL = "https://mahindra.test.apimanagement.in30.hana.ondemand.com/SRMASNCreateQA/ES_HEADERX"
EXCEL_FILE = "D:\\Digital Crown\\Report\\"
ACCOUNT_ID = "773c1247f8bd85b849c2ce558debea50"
ACCESS_KEY = "733ed15ab134bdcd6ecc283baa3e535e"
SECRET_KEY = "c82866b1374347e1031e28bbddf3b15873ed0104e92788c85f40056e753d00d6"
BUCKET = "dcchatgpt"

def get_auth_token():
    # Body for API 1
    payload = {
        "client_id": "GpIAJg2vhT3sKVIdmOY4WzTM42160nj7",
        "client_secret": "OTC9FFpdP2CYmrD2",
        "grant_type": "client_credentials"
    }
    # Headers
    headers = {
        "Content-Type": "application/x-www-form-urlencoded"
    }
    response = requests.post(API1_URL, data=payload, headers=headers)
    response.raise_for_status()  # raise error if request failed

    data = response.json()
    # Extract token from response and return
    return data["access_token"]

def po_details(input_param):
    token = get_auth_token()
    input_param = input_param.replace("Purchase Order Report DATA vendor Number ", "")
    # Body for API 2
    payload = {
        "LIFNR": f"{input_param}",
        "NAV_ITEMSX": []
    }
    headers = {
        "Authorization": f"Bearer {token}",  # pass JWT token here
        "Content-Type": "application/json",
        "X-Requested-With": "X",
        #"Cookie": "MYSAPSSO2=AjQxMDMBABg1ADAAMAAwADEAMgA0ADUAIAAgACAAIAACAAYxADAAMAADABBTAFEAMgAgACAAIAAgACAABAAYMgAwADIANQAxADAAMAAxADAANgA1ADIABQAEAAAACAYAAlgACQACRQD%2fARAwggEMBgkqhkiG9w0BBwKggf4wgfsCAQExCzAJBgUrDgMCGgUAMAsGCSqGSIb3DQEHATGB2zCB2AIBATAsMCExETAPBgNVBAoTCE1haGluZHJhMQwwCgYDVQQDEwNTUDICByAQAyAAFFQwCQYFKw4DAhoFAKBdMBgGCSqGSIb3DQEJAzELBgkqhkiG9w0BBwEwHAYJKoZIhvcNAQkFMQ8XDTI1MTAwMTA2NTIxNFowIwYJKoZIhvcNAQkEMRYEFNTWPj28O9rXsAldw%2fdVdEWUtWm9MAkGByqGSM44BAMEMDAuAhUAv6MtYTdEzD4p4CxiDdC2kYQhzJ8CFQCYxgWdKQqdGOmjaNLdHbpGdtuOkA%3d%3d; SAP_SESSIONID_SQ2_100=4yOCVabeWypEcyKaFxTVCI2vezuepBHwosYHCTH40-k%3d; sap-usercontext=sap-client=100",
        "Accept": "application/json"
    }

    response = requests.post(API2_URL, json=payload, headers=headers)
    if response.status_code == 400:
        return None
    else :
        try:
            response.raise_for_status()
        except requests.exceptions.HTTPError as e:
            print(f"HTTP Error: {e}")
            print(f"Response content: {response.text}")
            data = None
        # Convert response to Python dict
        data = response.json()
        # Create workbook
        wb = Workbook()

        # 1 NAV_ITEMSX sheet
        ws2 = wb.active
        ws2.title = "NAV_ITEMSX"

        items = data["d"]["NAV_ITEMSX"]["results"]
        if not items:
            return None
        else:
            if items:
                headers = [k for k in items[0].keys() if k != "__metadata"]
                ws2.append(headers)
                for row in items:
                    ws2.append([row.get(h, "") for h in headers])

            # save into file for testing
            file_name = 'po-details-report-' + str(round(time.time() * 1000)) + ".xlsx"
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