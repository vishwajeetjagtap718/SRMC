import os
import base64
import requests

from dotenv import load_dotenv

load_dotenv()


def _get_base64_headers():
    """Build Base64.ai request headers from env (BASE64_API_KEY, BASE64_FLOW_ID)."""
    api_key = os.getenv("BASE64_API_KEY", "").strip()
    flow_id = os.getenv("BASE64_FLOW_ID", "").strip()
    headers = {
        "Content-Type": "application/json",
        "Authorization": api_key or "ApiKey ",
        "base64ai-flow-id": flow_id,
    }
    return headers


def upload_pdf_to_base64(file_path):
    url = "https://base64.ai/api/scan"
    headers = _get_base64_headers()
    with open(file_path, "rb") as f:
        file_base64 = base64.b64encode(f.read()).decode("utf-8")
        print(file_path)
        print(os.path.basename(file_path))
        File_name = os.path.basename(file_path)

    payload = {
        "originalFileName": File_name,
        "document": f"data:application/pdf;base64,{file_base64}"
    }

    resp = requests.post(url, headers=headers, json=payload)
    print(resp.json())
    return resp.status_code, resp.json() if resp.content else None


def upload_pdf_bytes_to_base64(pdf_bytes, filename):
    """
    Upload PDF bytes directly to Base64.ai without saving to file
    
    Args:
        pdf_bytes: PDF data as bytes
        filename: Original filename for the PDF
    
    Returns:
        tuple: (status_code, response_data)
    """
    url = "https://base64.ai/api/scan"
    headers = _get_base64_headers()
    
    # Encode PDF bytes to base64
    file_base64 = base64.b64encode(pdf_bytes).decode("utf-8")
    print(f"Uploading {filename} ({len(pdf_bytes)} bytes)")

    payload = {
        "originalFileName": filename,
        "document": f"data:application/pdf;base64,{file_base64}"
    }

    resp = requests.post(url, headers=headers, json=payload)
    # print(resp.json())
    return resp.status_code, resp.json() if resp.content else None


import requests

def get_base64ai_result(job_id, api_key):
    """
    Fetches the result from base64.ai API for a given job_id and extracts field data.

    Returns:
        tuple: (patient_details, status)
            - (dict, str) when approved and all required fields present
            - (None, str) when status is available but required fields are missing
            - (None, None) when API fails or no result available
    """
    REQUIRED_FIELDS = {
        'patientAccountNumber',
        'medicalRecordNumber', 
        'admissionDateTime',
        'dischargeDateTime'
    }
    
    url = f"https://base64.ai/api/result/{job_id}"
    auth = (api_key or "").strip()
    if auth.startswith("ApiKey "):
        authorization = auth
    else:
        authorization = f"ApiKey {auth}" if auth else "ApiKey "
    headers = {"Authorization": authorization}
    response = requests.get(url, headers=headers)
    
    if not response.ok:
        return None, None
    
    try:
        full_result = response.json()
        
        if 'result' in full_result and len(full_result['result']) > 0:
            fields = full_result['result'][0].get('fields', {})
            status = full_result['result'][0].get('status', '')
            
            available_fields = set(fields.keys())
            missing_fields = REQUIRED_FIELDS - available_fields
            
            if missing_fields:
                return None, status
            
            fields_data = {}
            for key in REQUIRED_FIELDS:
                value = fields[key]
                field_value = value.get('value', '')
                confidence = value.get('confidence', 0.0)
                fields_data[key] = {
                    'value': field_value,
                    'confidence': confidence
                }
            
            return fields_data, status
        else:
            return None, None
            
    except Exception:
        return None, None


if __name__ == "__main__":
    upload_pdf_to_base64("doc_1.pdf")
