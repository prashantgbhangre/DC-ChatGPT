import pandas as pd
from io import BytesIO
import os
import io

from flask import jsonify
from openpyxl.styles import PatternFill
import boto3
import time
from asn_creation import asn_creation
import requests

# -----------------------------
# S3 Configuration
# -----------------------------
ACCOUNT_ID = "773c1247f8bd85b849c2ce558debea50"
ACCESS_KEY = "733ed15ab134bdcd6ecc283baa3e535e"
SECRET_KEY = "c82866b1374347e1031e28bbddf3b15873ed0104e92788c85f40056e753d00d6"
BUCKET = "dcchatgpt"


EXPECTED_HEADERS = ['PO/SA Number','Item Sr No','Part No','ASN Quantity','Invoice No','Invoice Date (dd.mm.yyyy)','Invoice Amount Inclusive of TCS','Excise Amount','LR No','LR Date (dd.mm.yyyy)','Veh No','Material Base Price','IRN Number','Vendor GST','Mahindra GST']

# -----------------------------
# Excel Validation
# -----------------------------
def validate_asn_excel(file):
    contents = file.read()
    ext = os.path.splitext(file.filename)[1].lower()
    # Check extension
    try:
        if ext == ".xlsx":
            df = pd.read_excel(BytesIO(contents), engine="openpyxl")
        elif ext == ".xls":
            df = pd.read_excel(BytesIO(contents), engine="xlrd")
        elif ext == ".csv":
            df = pd.read_csv(BytesIO(contents))
        else:
            return jsonify({"answer": "Invalid file for create asn.", "is_html": False})
    except Exception as e:
        return jsonify({"answer": "File is not readable format. #2", "is_html": False})

    try:
        found_headers = list(df.columns.astype(str))
        if found_headers == EXPECTED_HEADERS:
            logs = []

            # Color fills
            red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
            green_fill = PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid")

            # Add _fill columns
            for col in df.columns:
                df[col + "_fill"] = None

            # Validation logic
            for i, row in df.iterrows():
                for col in df.columns:
                    if col.endswith("_fill"):
                        continue
                    val = str(row[col]) if pd.notna(row[col]) else ""

                    if val.strip() == "" or val.lower() == "nan":
                        if "Excise Amount" in col:
                            logs.append(f"Excise Amount: row {i+1} not available → enter 0.")
                            df.at[i, col] = 0
                            df.at[i, col + "_fill"] = "green"
                        elif "LR No" in col or "Veh No" in col:
                            logs.append(f"{col}: row {i+1} not available → enter *.")
                            df.at[i, col] = "*"
                            df.at[i, col + "_fill"] = "green"
                        else:
                            logs.append(f"Column '{col}' at row {i+1} is empty or null.")
                            df.at[i, col + "_fill"] = "red"
                    elif col == "PO/SA Number" and len(val) != 10:
                        logs.append(f"PO/SA Number at row {i+1} should be 10 digits.")
                        df.at[i, col + "_fill"] = "red"
                    elif "IRN Number" in col and len(val) != 64:
                        logs.append(f"IRN Number at row {i+1} should be 64 chars → replaced with blank.")
                        df.at[i, col] = ""
                        df.at[i, col + "_fill"] = "green"
                    elif "Invoice Date" in col:
                        new_val, msg = normalize_date(val, i+1, "Invoice Date")
                        df.at[i, col] = new_val
                        if msg: logs.append(msg)
                    elif "LR Date" in col:
                        new_val, msg = normalize_date(val, i+1, "LR Date")
                        df.at[i, col] = new_val
                        if msg: logs.append(msg)

            # Convert DataFrame to Excel in memory
            output = BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                df.drop(columns=[c for c in df.columns if c.endswith("_fill")]).to_excel(writer, index=False, sheet_name="Validated")
                ws = writer.sheets["Validated"]
                for i, row in df.iterrows():
                    for j, col in enumerate(df.columns):
                        if col.endswith("_fill"):
                            continue
                        fill_color = df.at[i, col + "_fill"]
                        if fill_color == "red":
                            ws.cell(row=i+2, column=j+1).fill = red_fill
                        elif fill_color == "green":
                            ws.cell(row=i+2, column=j+1).fill = green_fill

            output.seek(0)
            excel_bytes = output.read()

            # Upload to S3
            s3_filename = str(round(time.time() * 1000)) + f"_validated_{file.filename}"
            file_url = "https://r2.trialdemo.uk/" + save_file(excel_bytes, s3_filename)
            logs_str = "</br>".join([f"{i + 1}. {log}" for i, log in enumerate(logs)]) + "</br></br>"
            file_url = file_url.strip('"').strip("'")
            print(logs_str)
            if logs:
                logs_str += f'<a href="{file_url}" id="uniqueId">Click here to download excel</a>'
                print(logs_str)
                return {
                    "answer": logs_str,
                    "is_html": True,
                    "s3_url": file_url
                }
            else:
                logs_str += f'Asn Validate successfully, If you want to create asn click <button id="createAsn" class="btn-call">Here</button> </br></br> <a href="{file_url}">Click here to download excel</a>'
                return {
                    "answer": logs_str,
                    "is_html": True,
                    "s3_url": ""
                }
        else:
            return jsonify({"answer": "Invalid file for create asn.", "is_html": False})
    except Exception as e:
        return jsonify({"answer": "File is not readable format. #1", "is_html": False})

def create_asn_excel(url):
    resp = requests.get(url, timeout=25)
    resp.raise_for_status()
    df = pd.read_excel(io.BytesIO(resp.content))
    json_data = map_excel_to_json(df)
    answer = asn_creation(json_data)
    logs_str = "</br>".join(answer)
    return logs_str

def normalize_date(date_str, row_index, label):
    try:
        date_str = date_str.replace("-", ".").replace("/", ".")
        parts = date_str.split(".")
        if len(parts) != 3:
            return "", f"{label} at row {row_index} should be in dd.mm.yyyy format."
        if len(parts[0]) == 4:
            return f"{parts[2]}.{parts[1]}.{parts[0]}", None
        elif len(parts[2]) == 4:
            return f"{parts[0]}.{parts[1]}.{parts[2]}", None
        else:
            return date_str, None
    except Exception:
        return "", f"{label} at row {row_index} invalid."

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
    return file_path

def map_excel_to_json(df):
    """
    Map Excel columns to the required JSON structure.
    If a column is missing, leave it blank.
    """
    # Reset headers to Excel-like A, B, C...
    df = df.reset_index(drop=True)  # reset row index
    df.columns = [chr(65 + i) for i in range(len(df.columns))]  # 65 = 'A'

    def safe_get(row, col):
        return str(row[col]) if col in df.columns and pd.notna(row[col]) else ""

    # Take first row for header level values
    first_row = df.iloc[0] if not df.empty else {}

    mapped_json = {
        "PONUM": safe_get(first_row, "A"),
        "LIFNR": "DA001", #safe_get(first_row, "NA"),
        "MATNUM": "1701AU300151N", #safe_get(first_row, "NA"),
        "ERROR": "",
        "NAV_ITEMS": [],
        "NAV_RETURN": [
            {
                "PONUM": "",
                "ITEMNO": "",
                "PARTNO": "",
                "INVOICENO": "",
                "QUANTITY": "",
                "ASNNO": "",
                "ERROR1": "",
                "ERROR2": ""
            }
        ]
    }

    # Loop rows for NAV_ITEMS
    for _, row in df.iterrows():
        mapped_json["NAV_ITEMS"].append({
            "PONUM": safe_get(row, "A"),
            "ITEMNO": safe_get(row, "B"),
            "PARTNO": safe_get(row, "C"),
            "QUANTITY": safe_get(row, "D"),
            "ZZINVOICENO": safe_get(row, "E"),
            "ZZINVOICEDATE": safe_get(row, "F"),
            "ZZINVOICEAMT": safe_get(row, "G"),
            "ZZEXCISEAMT": safe_get(row, "H"),
            "ZZLRNO": safe_get(row, "I"),
            "ZZLRDATE": safe_get(row, "J"),
            "ZZVEHICLENO": safe_get(row, "K"),
            "BASE_PRC": safe_get(row, "L"),
            "ZZIRNNO": safe_get(row, "NA"),
            "ZZVENDOR_GST": safe_get(row, "N"),
            "ZZMAHINDRA_GST": safe_get(row, "O"),
            "ZPCKG_MAT1": safe_get(row, "NA"),
            "ZPCKG_MAT1_QNTY": safe_get(row, "NA"),
            "ZPCKG_MAT2": safe_get(row, "NA"),
            "ZPCKG_MAT2_QNTY": safe_get(row, "NA"),
            "ZPCKG_MAT3": safe_get(row, "NA"),
            "ZPCKG_MAT3_QNTY": safe_get(row, "NA")
        })

    return mapped_json
