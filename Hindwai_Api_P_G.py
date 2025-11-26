import time
import json
import requests
import openpyxl
import datetime
import mysql.connector

# --- Initialize HTML Table ---
html_rows = []
html_rows.append("<html><body><h2>API Results</h2><table border='1'>")
html_rows.append("<tr><th>JID</th><th>AID</th><th>Stage</th><th>Customer Status</th>"
                 "<th>POST URL</th><th>GET URL</th><th>GET Status</th><th>DB Status</th></tr>")

# --- Load Input Excel ---
input_file = "/home/sathish/PythonProject/API_Automation/Inputdata/Hindwai.xlsx"
wb = openpyxl.load_workbook(input_file)
sheet = wb.active

# --- MySQL Connection Function ---
def get_connection():
    return mysql.connector.connect(
        host="vsitestdb.tnq.co.in",
        user="elsevier_printer",
        password="Nh7Yd5TGfdRW",
        database="elsevier_printer_dev"
    )

# --- Function to Verify Record in DB ---
def record_exists(JID: str, AID: str):
    connection = get_connection()
    try:
        cursor = connection.cursor(dictionary=True)
        query = "SELECT jid, aid, status FROM initiated_articles WHERE JID = %s AND AID = %s"
        cursor.execute(query, (JID, AID))
        result = cursor.fetchall()
        if result:
            return True, result[-1]['status']
        else:
            return False, None
    except Exception as e:
        print(f"DB error: {e}")
        return False, None
    finally:
        cursor.close()
        connection.close()

# --- Iterate Over Excel Rows ---
for row in sheet.iter_rows(min_row=2, values_only=True):
    post_url = row[0]
    raw_payload = row[1]

    if not post_url or not raw_payload:
        continue

    # --- Parse JSON Payload ---
    try:
        payload = json.loads(raw_payload)
    except json.JSONDecodeError as e:
        print(f"Invalid JSON in Excel row: {e}")
        continue

    print(f"Processing POST → {post_url}")
    print(f"Payload: {payload}")

    # --- POST Request ---
    try:
        post_response = requests.post(post_url, json=payload)
        print(f"POST Status: {post_response.status_code}")
    except Exception as e:
        print(f"POST failed: {e}")
        continue



    # --- Extract IDs for GET API ---
    param_id = payload.get("journalCode")
    param_type = payload.get("manuscriptID")

    if not param_id or not param_type:
        print("Missing journalCode or manuscriptID in payload.")
        continue

    # --- Wait before GET ---
    time.sleep(14)

    # --- GET Request ---
    get_url = f"http://10.0.5.211/NimbleReports-HINDAWI?type=articlemetadata&journal={param_id}&articleid={param_type}&format=json"
    try:
        get_response = requests.get(get_url)
        status_code = get_response.status_code
        response_json = get_response.json()
    except Exception as e:
        print(f"GET failed: {e}")
        continue

    if "data" not in response_json or not response_json["data"]:
        print("No data found in GET response")
        continue

    # --- Extract Response Fields ---
    record = response_json["data"][-1]
    JID = record.get("jid", "")
    AID = record.get("articleid", "")
    stage = record.get("jobflowname", "")
    customer_status = record.get("customerstatus", "")
    print(f"JID: {JID}, AID: {AID}, Stage: {stage}, Status: {customer_status}")

    # --- DB Verification ---
    record_found, DB_Status = record_exists(JID, AID)
    if not record_found:
        DB_Status = "Not Found"

    # --- Write Row to HTML ---
    html_rows.append(
        f"<tr>"
        f"<td>{JID}</td><td>{AID}</td><td>{stage}</td><td>{customer_status}</td>"
        f"<td>{post_url}</td><td>{get_url}</td><td>{status_code}</td><td>{DB_Status}</td>"
        f"</tr>"
    )

# --- Finalize HTML ---
html_rows.append("</table></body></html>")

# --- Save Report ---
timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
output_html_path = f"/home/sathish/PythonProject/API_Automation/results/Results_{timestamp}.html"

with open(output_html_path, "w") as f:
    f.write("\n".join(html_rows))

print(f"✅ HTML Report saved to: {output_html_path}")
