import json
from multiprocessing.dummy import current_process

import openpyxl
import requests
from orca.orca_platform import revision

from Hindwai_Api_P_G import stage

input_file="/home/sathish/PythonProject/API_Automation/Inputdata/Hindwai.xlsx"
wb=openpyxl.load_workbook(input_file)
wb.move_sheet("Sheet3", offset=-1)
sheet = wb["Sheet3"]
wb.save(input_file)
for row in sheet.iter_rows(min_row=2, values_only=True):
    post_url = row[0]
    raw_payload = row[1]
    print("Input_json:", raw_payload)

    if not post_url or not raw_payload:
        continue
    try:
        payload = json.loads(raw_payload)
        JID = payload.get("journalCode")
        AID = payload.get("manuscriptID")

        #print(param_id, param_type)
        metadata = f"http://10.0.5.211/NimbleReports-HINDAWI?type=processIdentification&jid={JID}&articleid={AID}&format=json"
        get_response = requests.get(metadata)
        status_code = get_response.status_code
        response_json = get_response.json()
        record = response_json.get("data", [])[0]
        Stage=record.get("stage", " ")
        current_process=record.get("currentStageProcess", " ")
        print(Stage)
        print(current_process)
    except Exception as e:
        print("Data Not found")
        continue

    if Stage == "proof" &  current_process == "AWAITING4PROOFREADY":
