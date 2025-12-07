from fastapi import FastAPI, UploadFile, File
import pandas as pd
from io import BytesIO

app = FastAPI()

@app.post("/validate-excel/")
async def validate_excel(file: UploadFile = File(...)):
    # Read Excel file into DataFrame
    contents = await file.read()
    df = pd.read_excel(BytesIO(contents), engine="openpyxl")

    logs = []

    # Iterate rows
    for i, row in df.iterrows():
        for col in df.columns:
            val = str(row[col]) if pd.notna(row[col]) else ""

            if val.strip() == "" or val.lower() == "nan":
                if "Excise Amount" in col:
                    logs.append(f"Excise Amount : row {i+1} not available → enter 0.")
                    df.at[i, col] = 0

                elif "LR No" in col:
                    logs.append(f"LR number : row {i+1} not available → enter *.")
                    df.at[i, col] = "*"

                elif "Veh No" in col:
                    logs.append(f"Vehicle number : row {i+1} not available → enter *.")
                    df.at[i, col] = "*"

                else:
                    logs.append(f"Column '{col}' at row {i+1} is empty or null.")

            elif col == "PO/SA Number" and len(val) != 10:
                logs.append(f"PO/SA Number at row {i+1} should be 10 digits.")

            elif "IRN Number" in col and len(val) != 64:
                logs.append(f"IRN Number at row {i+1} should be 64 chars → replaced with blank.")
                df.at[i, col] = ""

            elif "Invoice Date" in col:
                new_val, msg = normalize_date(val, i+1, "Invoice Date")
                df.at[i, col] = new_val
                if msg: logs.append(msg)

            elif "LR Date" in col:
                new_val, msg = normalize_date(val, i+1, "LR Date")
                df.at[i, col] = new_val
                if msg: logs.append(msg)

    # Return both logs and cleaned data (first 5 rows preview)
    return {
        "logs": logs,
        "preview": df.head(5).to_dict(orient="records")
    }


def normalize_date(date_str, row_index, label):
    """Try to normalize date to dd.mm.yyyy format."""
    try:
        date_str = date_str.replace("-", ".").replace("/", ".")
        parts = date_str.split(".")

        if len(parts) != 3:
            return "", f"{label} at row {row_index} should be in dd.mm.yyyy format."

        # yyyy.mm.dd
        if len(parts[0]) == 4:
            return f"{parts[2]}.{parts[1]}.{parts[0]}", None
        # dd.mm.yyyy
        elif len(parts[2]) == 4:
            return f"{parts[0]}.{parts[1]}.{parts[2]}", None
        # fallback
        else:
            return date_str, None
    except Exception:
        return "", f"{label} at row {row_index} invalid."
