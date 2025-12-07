import requests
from flask import jsonify
from openpyxl import Workbook, load_workbook
import os
from io import BytesIO

# API endpoints
API1_URL = "https://mahindra.test.apimanagement.in30.hana.ondemand.com/v2/OAuthService/GenerateToken"
API2_URL = "https://mahindra.test.apimanagement.in30.hana.ondemand.com/SRMASNCreateQA/ES_HEADER"
EXCEL_FILE = "D:\\Digital Crown\\asn-creation-report.xlsx"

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

def asn_creation(payload):
    token = get_auth_token()
    print(token)
    print(payload)
    # Body for API 2

    headers = {
        "Authorization": f"Bearer {token}",  # pass JWT token here
        "Content-Type": "application/json",
        "X-Requested-With": "X",
        #"Cookie": "MYSAPSSO2=AjQxMDMBABg1ADAAMAAwADEAMgA0ADUAIAAgACAAIAACAAYxADAAMAADABBTAFEAMgAgACAAIAAgACAABAAYMgAwADIANQAxADAAMAAxADAANgA1ADIABQAEAAAACAYAAlgACQACRQD%2fARAwggEMBgkqhkiG9w0BBwKggf4wgfsCAQExCzAJBgUrDgMCGgUAMAsGCSqGSIb3DQEHATGB2zCB2AIBATAsMCExETAPBgNVBAoTCE1haGluZHJhMQwwCgYDVQQDEwNTUDICByAQAyAAFFQwCQYFKw4DAhoFAKBdMBgGCSqGSIb3DQEJAzELBgkqhkiG9w0BBwEwHAYJKoZIhvcNAQkFMQ8XDTI1MTAwMTA2NTIxNFowIwYJKoZIhvcNAQkEMRYEFNTWPj28O9rXsAldw%2fdVdEWUtWm9MAkGByqGSM44BAMEMDAuAhUAv6MtYTdEzD4p4CxiDdC2kYQhzJ8CFQCYxgWdKQqdGOmjaNLdHbpGdtuOkA%3d%3d; SAP_SESSIONID_SQ2_100=4yOCVabeWypEcyKaFxTVCI2vezuepBHwosYHCTH40-k%3d; sap-usercontext=sap-client=100",
        "Accept": "application/json"
    }

    response = requests.post(API2_URL, json=payload, headers=headers)
    response.raise_for_status()
    # Convert response to Python dict
    data = response.json()
    return extract_errors_from_payload(data)

def extract_errors_from_payload(payload: dict):
    """
    Extract ERROR1 and ERROR2 from NAV_RETURN.results and return as array with <br>.
    """
    errors = []
    try:
        nav_return = payload.get("d", {}).get("NAV_RETURN", {}).get("results", [])
        for item in nav_return:
            err1 = item.get("ERROR1", "")
            err2 = item.get("ERROR2", "")
            asn = item.get("ASNNO", "")

            if err1:
                errors.append(err1 + "</br>")
            if err2:
                errors.append(err2 + "</br>")
            if errors == ["~</br>"]:
                errors.clear()
                errors.append("ASN No " + asn + " created successfully</br>")
    except Exception as e:
        errors.append(f"Error parsing NAV_RETURN: {str(e)}</br>")
    return errors

if __name__ == "__main__":
    try:
        token = get_auth_token()
        message = asn_creation(token)
        print("Final Response Message:", message)
    except Exception as e:
        print("Error:", str(e))
