from operator import truediv

from flask import Flask, request, jsonify, render_template
import pandas as pd
import numpy as np
from openai import OpenAI
from get_po_details import po_details
from msetu_payment import msetu_payment
from asn_logic import validate_asn_excel
from asn_logic import create_asn_excel
import re
from flask_cors import CORS, cross_origin
import dateparser

# 🔑 OpenAI API key
client = OpenAI(api_key="api-key-here")

# Load Excel file
file_path = "training-file.xlsx"
df = pd.read_excel(file_path)
questions = df["Questions"].astype(str).tolist()
answers = df["Answers"].astype(str).tolist()

# Generate embeddings
print("Generating embeddings... (this may take a minute)")
embeddings = [
    client.embeddings.create(
        model="text-embedding-3-small",
        input=q
    ).data[0].embedding
    for q in questions
]
print("Embeddings generated ✅")

# Helper functions
def cosine_similarity(a, b):
    return np.dot(a, b) / (np.linalg.norm(a) * np.linalg.norm(b))

def find_best_match(query):
    query_embedding = client.embeddings.create(
        model="text-embedding-3-small",
        input=query
    ).data[0].embedding
    similarities = [cosine_similarity(query_embedding, e) for e in embeddings]
    best_idx = int(np.argmax(similarities))
    return questions[best_idx], answers[best_idx]

def extract_dates(text: str):
    # match various date formats including ordinals, slashes, and hyphens
    date_patterns = re.findall(
        r"\b(\d{1,2}(?:st|nd|rd|th)?\s*[A-Za-z]{3,9}\s*\d{4}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}|[A-Za-z]{3,9}\s*\d{1,2},?\s*\d{4})\b",
        text,
        flags=re.IGNORECASE
    )

    parsed_dates = []
    for d in date_patterns:
        parsed = dateparser.parse(d)
        if parsed:
            parsed_dates.append(parsed.date().isoformat())

    return parsed_dates

def answer_question(query):
    best_q, best_a = find_best_match(query)
    context = f"Question: {best_q}\nAnswer: {best_a}"
    response = client.responses.create(
        model="gpt-4.1-mini",
        input=f"Use the following context to answer:\n{context}\n\nUser question: {query}"
    )
    print(response.output[0].content[0].text)
    if "PAYMENT_REPORT_GENERATE_PROMPT" in response.output[0].content[0].text:
        dates = extract_dates(query)
        if len(dates) >= 2:
            response.output[0].content[0].text = "PAYMENT_REPORT_GENERATED"
            query = "Payment Report with Clear date "+dates[0]+" to "+dates[1]
        print(response.output[0].content[0].text)
        print(query)
    if "ASN_CREATE" in query:
        try:
            url = query.split("-", 1)
            return create_asn_excel(url[1])
        except Exception as e:
            print("Unexpected error:", e)
            return "Due to some technical issue unable to get response , For more detail's call Live Agent <button id='callAgent' class='btn-call'>Call Agent</button>"
    if "PO_REPORT_GENERATED" in response.output[0].content[0].text:
        try:
            report_name = po_details(query)
            if report_name is None:
                return "Vendor code not found. Please enter the correct vendor code and try again."
            else :
                # Python HTML template with placeholders
                html_template = '''<div>
                <p>Your PO Record Generated successfully. </br>Please click on report name to download:</p>
                <a href="{{REPORT_URL}}" target="_blank">
                  <button>
                    📄 {{REPORT_NAME}}
                  </button>
                </a>
                </div>'''
                remote_base_url = "https://r2.trialdemo.uk/uploads"  # remote folder
                report_url = f"{remote_base_url}/{report_name}"  # full URL
                # Replace placeholders in template
                html_content = html_template.replace("{{REPORT_NAME}}", report_name).replace("{{REPORT_URL}}", report_url)
                return html_content
        except Exception as e:
            print("Unexpected error:", e)
            return "Due to some technical issue unable to get response , For more detail's call Live Agent <button id='callAgent' class='btn-call'>Call Agent</button>"
    if "PAYMENT_REPORT_GENERATED" in response.output[0].content[0].text:
        try:
            report_name = msetu_payment(query)
            print(report_name)
            if report_name is None:
                return "For the selected dates there is no payment record available"
            else :
                # Python HTML template with placeholders
                html_template = '''<div>
                <p>Your Payment Record Generated successfully. </br>Please click on report name to download:</p>
                <a href="{{REPORT_URL}}" target="_blank">
                  <button>
                    📄 {{REPORT_NAME}}
                  </button>
                </a>
                </div>'''
                remote_base_url = "https://r2.trialdemo.uk/uploads"  # remote folder
                report_url = f"{remote_base_url}/{report_name}"  # full URL
                # Replace placeholders in template
                html_content = html_template.replace("{{REPORT_NAME}}", report_name).replace("{{REPORT_URL}}", report_url)
                return html_content
        except Exception as e:
            print("Unexpected error:", e)
            return "Due to some technical issue unable to get response , For more detail's call Live Agent <button id='callAgent' class='btn-call'>Call Agent</button>"
    else:
        return response.output[0].content[0].text

# Flask App
app = Flask(__name__)
CORS(app, support_credentials=True)

allowed_origins = [
    "https://example.com",
    "https://another-site.com",'*'
]

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/ask', methods=['POST'])
@cross_origin(origin=allowed_origins)
def ask():
    if 'file' in request.files and request.files['file'].filename:
        f = request.files['file']
        print("its a file")
        return validate_asn_excel(f)
    user_query = request.form.get('question')
    if user_query:
        if not user_query:
            return jsonify({"answer": "Please provide a question.","is_html": False})
        answer = answer_question(user_query)
        print(answer)
        return jsonify({"answer": str(answer), "is_html": is_html(answer)})
    return jsonify({"answer": "invalid type", "is_html": False})


def is_html(text: str) -> bool:
    try:
        return bool(re.search(r'<[^>]+>', text))
    except Exception:
        return False

if __name__ == "__main__":
    app.run(debug=True)
