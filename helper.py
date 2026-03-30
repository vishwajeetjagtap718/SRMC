#!/usr/bin/env python3
"""
Helper Functions for SRMC Hospital Bot
======================================

Utility functions used across the document processing pipeline.
"""

def normalize_status_for_save(status):
    """
    Normalize status for saving to SharePoint: first letter uppercase, rest lowercase.
    Examples: "needsReview" -> "Needsreview", "APPROVED" -> "Approved"
    
    Args:
        status: Status string (can be None)
    
    Returns:
        Normalized status string or None
    """
    if not status:
        return None
    if not isinstance(status, str):
        return str(status).capitalize()
    # First letter uppercase, rest lowercase
    return status[0].upper() + status[1:].lower() if len(status) > 1 else status.upper()


def normalize_status_for_compare(status):
    """
    Normalize status for use in conditions (comparisons). Returns stripped, lowercased string.
    Safe for None/non-string: returns "" for None or non-string (converted to str first).
    Use this whenever comparing status/approved_status in if/elif conditions.
    """
    if status is None:
        return ""
    if not isinstance(status, str):
        return str(status).strip().lower()
    return status.strip().lower()


import os
import re
import io
import logging
from typing import Dict, Any, Tuple, Optional, List
from PyPDF2 import PdfReader, PdfWriter


def handle_invalid(
    existing_files: Dict[str, int],
    source_pdf_name: str,
    reason: str = "Unknown reason"
) -> Tuple[str, bool, str]:
    """
    Handle invalid document naming with duplicate tracking.

    Args:
        existing_files: Dictionary tracking existing filenames and their duplicate counts
        source_pdf_name: Source PDF file name
        reason: Reason why the document is invalid

    Returns:
        Tuple of (filename, is_duplicate, invalidity_reason)

    Notes:
        - The key is derived from the source PDF name.
        - Uses _duplicate_N naming convention similar to valid documents.
    """
    if source_pdf_name:
        base_name = os.path.splitext(os.path.basename(source_pdf_name))[0]
        base_name = re.sub(r'[^\w\-]', '_', base_name)
    else:
        base_name = "UNKNOWN_PDF"

    # Base invalid filename: INVALID_DOC_<source>.pdf
    base_filename = f"INVALID_DOC_{base_name}.pdf"

    # Track duplicates similar to valid docs:
    # existing_files[base_filename] == 0 => base exists
    # existing_files[base_filename] == N => highest _duplicate_N exists
    current_max = existing_files.get(base_filename, -1)

    if current_max == -1:
        existing_files[base_filename] = 0
        return base_filename, False, reason

    next_num = current_max + 1
    existing_files[base_filename] = next_num
    duplicate_filename = base_filename.replace(".pdf", f"_duplicate_{next_num}.pdf")
    return duplicate_filename, True, reason


def format_date_for_filename(date_str: str) -> str:
    """
    Format date string for filename (YYYYMMDD format).

    Args:
        date_str: Date string in various formats

    Returns:
        Formatted date string in YYYYMMDD format, or 'UNKNOWN' if parsing fails

    Supported formats:
        - YYYYMMDD (already in correct format)
        - MMDDYYYY
        - MMDDYY (assumes 2000s)
        - MM/DD/YYYY or MM/DD/YY
        - ISO format (YYYY-MM-DD or YYYY-MM-DDTHH:MM:SS)
    """
    if not date_str or str(date_str).strip().lower() == 'unknown':
        return 'UNKNOWN'
    
    try:
        s = str(date_str).strip()
        # Remove time part
        if ' ' in s:
            s = s.split(' ')[0]
        if 'T' in s:
            s = s.split('T')[0]
        
        # Remove common dividers
        ns = re.sub(r'[-/.]', '', s)
        
        # Match YYYYMMDD (already good)
        m = re.fullmatch(r'(\d{4})(\d{2})(\d{2})', ns)
        if m:
            return f"{m.group(1)}{m.group(2)}{m.group(3)}"
        
        # Match MMDDYYYY
        m = re.fullmatch(r'(\d{2})(\d{2})(\d{4})', ns)
        if m:
            return f"{m.group(3)}{m.group(1)}{m.group(2)}"
        
        # Match MMDDYY
        m = re.fullmatch(r'(\d{2})(\d{2})(\d{2})', ns)
        if m:
            yy = int(m.group(3))
            yyyy = 2000 + yy
            return f"{yyyy:04d}{m.group(1)}{m.group(2)}"
        
        # Match MM/DD/YYYY or MM/DD/YY
        m = re.fullmatch(r'(\d{2})/(\d{2})/(\d{2,4})', s)
        if m:
            mm, dd, y = m.groups()
            if len(y) == 4:
                yyyy = y
            else:
                yyyy = f"20{y.zfill(2)}"
            return f"{yyyy}{mm}{dd}"
        
        return 'UNKNOWN'
    except Exception:
        return 'UNKNOWN'


def convert_patient_data(base64ai_data: Dict[str, Any]) -> Dict[str, Any]:
    """
    Convert Base64.ai patient data format to document processor format.
    
    Args:
        base64ai_data: Patient data from Base64.ai API response
    
    Returns:
        Converted patient data dictionary in document processor format
    
    Base64.ai format:
        {
            'patientAccountNumber': {'value': 'E00018662981', 'confidence': 0.99},
            'medicalRecordNumber': {'value': 'H000513762', 'confidence': 0.99},
            'admissionDateTime': {'value': '2025-06-11', 'confidence': 0.99},
            'dischargeDateTime': {'value': 'N/A', 'confidence': 0.99}
        }
    
    Document processor format:
        {
            'medical_record_number': 'H000513762',
            'date_of_service': '2025-06-11',
            'discharge_date': 'N/A',
            'patient_account_number': 'E00018662981',
            'confidence_scores': {
                'medical_record_number': 0.99,
                'date_of_service': 0.99,
                'discharge_date': 0.99,
                'patient_account_number': 0.99
            }
        }
    """
    if not base64ai_data:
        return {}
    
    converted = {
        'medical_record_number': base64ai_data.get('medicalRecordNumber', {}).get('value', ''),
        'date_of_service': base64ai_data.get('admissionDateTime', {}).get('value', ''),
        'discharge_date': base64ai_data.get('dischargeDateTime', {}).get('value', ''),
        'patient_account_number': base64ai_data.get('patientAccountNumber', {}).get('value', ''),
        'confidence_scores': {
            'medical_record_number': base64ai_data.get('medicalRecordNumber', {}).get('confidence', 0.0),
            'date_of_service': base64ai_data.get('admissionDateTime', {}).get('confidence', 0.0),
            'discharge_date': base64ai_data.get('dischargeDateTime', {}).get('confidence', 0.0),
            'patient_account_number': base64ai_data.get('patientAccountNumber', {}).get('confidence', 0.0)
        }
    }
    
    return converted


def clean_mrn(mrn: str) -> str:
    """
    Clean MRN (Medical Record Number) string for use in filenames.
    
    Args:
        mrn: Medical Record Number string
    
    Returns:
        Cleaned MRN string with only alphanumeric characters and hyphens
    """
    try:
        return re.sub(r'[^\w\-]', '', str(mrn))
    except (TypeError, AttributeError):
        return str(mrn) if mrn else ''


def get_pdf_page_count(pdf_bytes: bytes) -> int:
    """
    Get page count from PDF bytes.
    
    Args:
        pdf_bytes: PDF file content as bytes
    
    Returns:
        Number of pages in the PDF
    """
    reader = PdfReader(io.BytesIO(pdf_bytes))
    return len(reader.pages)


def extract_page_number(filename: str) -> Optional[int]:
    """
    Extract page number from filename (e.g., "doc_32_1.pdf" -> 1).
    
    Args:
        filename: PDF filename
    
    Returns:
        Page number if found, None otherwise
    """
    try:
        name_without_ext = os.path.splitext(filename)[0]
        return int(name_without_ext.split('_')[-1])
    except (ValueError, IndexError):
        return None


def read_first_page(pdf_bytes: bytes, filename: str) -> Tuple[str, bytes]:
    """
    Extract the first page of PDF for Base64.ai upload.
    One page per document only.
    
    Args:
        pdf_bytes: Full PDF file content as bytes
        filename: Original PDF filename
    
    Returns:
        Tuple of (page_filename, page_pdf_bytes)
    """
    reader = PdfReader(io.BytesIO(pdf_bytes))
    base = os.path.splitext(filename)[0]
    page_filename = f"{base}.pdf"

    writer = PdfWriter()
    writer.add_page(reader.pages[0])
    page_buffer = io.BytesIO()
    writer.write(page_buffer)
    page_pdf_bytes = page_buffer.getvalue()
    page_buffer.close()

    return (page_filename, page_pdf_bytes)


def process_base64_response(
    filename: str,
    status_code: int,
    response_data: Any,
    doc_id: Optional[str] = None,
    page_filename: Optional[str] = None
) -> Tuple[Optional[str], Optional[str], str, Optional[str]]:
    """
    Extract uuid, model name, and determine status from Base64.ai response.
    
    Args:
        filename: Original filename
        status_code: HTTP status code from Base64.ai API
        response_data: Response data from Base64.ai API
        doc_id: Optional document ID for logging
        page_filename: Optional page filename for logging
    
    Returns:
        Tuple of (uuid, model_name, status, error_message)
        - uuid: UUID from Base64.ai response, None if error
        - model_name: Model name from response, None if error
        - status: Status string ("Failed", "Rejected", "needsReview", "Approved", etc.)
        - error_message: Error message if any, None otherwise
    """
    error_message = None
    
    # Handle HTTP status codes according to Base64.ai API documentation
    if 200 <= status_code < 400:
        # Success range (200-399): Operation completed successfully
        pass  # Continue processing response data
    elif status_code == 400:
        error_message = f"Bad request (400): {response_data.get('message', 'Check request parameters and fix any errors') if response_data else 'Invalid request parameters'}"
        return None, None, "Failed", error_message
    elif status_code == 401:
        error_message = "Invalid authentication (401): Provide or correct the authentication"
        return None, None, "Failed", error_message
    elif status_code == 402:
        error_message = "Lack of payment (402): Complete payment"
        return None, None, "Failed", error_message
    elif status_code == 403:
        error_message = "Account disabled (403): Contact support"
        return None, None, "Failed", error_message
    elif status_code == 404:
        error_message = f"Object not found (404): {response_data.get('message', 'Provide or correct the URL or parameters') if response_data else 'Resource not found'}"
        return None, None, "Failed", error_message
    elif status_code == 429:
        error_message = "Rate-limited request (429): Wait before retrying or reduce request rate"
        return None, None, "Failed", error_message
    elif status_code >= 500:
        error_message = f"Internal server error ({status_code}): Try again later or contact support"
        return None, None, "Failed", error_message
    else:
        # Other status codes not in success range
        error_message = f"HTTP {status_code}: {response_data.get('message', 'Unknown error') if response_data else 'No response data'}"
        return None, None, "Failed", error_message
    
    if not response_data:
        error_message = "No response data from Base64.ai"
        return None, None, "Failed", error_message
    
    # Check for error messages in response (like page limit reached)
    if isinstance(response_data, dict) and "message" in response_data and "code" in response_data:
        error_message = f"{response_data.get('message', '')} (Code: {response_data.get('code', '')})"
        return None, None, "Failed", error_message
    
    try:
        # Base64.ai response structure: response_data is a list directly
        if not isinstance(response_data, list) or len(response_data) == 0:
            error_message = "No results in Base64.ai response or incorrect format"
            return None, None, "Rejected", error_message
        
        # Get first result from the list
        first_result = response_data[0]
        
        # Extract model info
        model_info = first_result.get("model", {})
        model_name = model_info.get("name", "")
        
        # Extract uuid and status from Base64.ai
        uuid = first_result.get("uuid", "")
        base64_status = first_result.get("status", "")  # e.g. "needsReview", "completed"
        
        return uuid, model_name, base64_status, None
    except Exception as e:
        error_message = f"Error processing Base64.ai response: {str(e)}"
        return None, None, "Failed", error_message


def populate_existing_files(
    client: Any,
    output_folder_path: str,
    date_folder_path: Optional[str] = None,
    invalid_folder_path: Optional[str] = None
) -> Dict[str, int]:
    """
    Scan the output folder and invalid folder to populate existing_files dict with base filenames and their duplicate counts.
    
    Args:
        client: SharePointClient instance
        output_folder_path: Base output folder path
        date_folder_path: Optional date-based subfolder path (e.g., "11/02/2026")
        invalid_folder_path: Invalid folder path to scan for INVALID_DOC files
    
    Returns:
        Dictionary where:
        - Key: base filename pattern (e.g., "H000513762_20250611_medicalreport.pdf" or "INVALID_DOC_extracted_page_20.pdf")
        - Value: highest duplicate number found (0 if only base exists, N if highest duplicate is _duplicate_N)
    
    Example:
        - If "H000513762_20250611_medicalreport.pdf" exists -> {"H000513762_20250611_medicalreport.pdf": 0}
        - If "H000513762_20250611_medicalreport_duplicate_1.pdf" exists -> {"H000513762_20250611_medicalreport.pdf": 1}
        - If both exist -> {"H000513762_20250611_medicalreport.pdf": 1} (highest)
        - If base + _duplicate_1 + _duplicate_2 exist -> {"H000513762_20250611_medicalreport.pdf": 2}
    """
    existing_files = {}
    logger = __import__('logging').getLogger(__name__)
    
    try:
        # Scan date-based folder for valid files
        folder_to_scan = f"{output_folder_path}/{date_folder_path}" if date_folder_path else output_folder_path
        folder_to_scan = folder_to_scan.strip("/")
        
        # List all PDFs in the date-based folder
        pdf_files = client.list_pdfs(folder_to_scan)
        logger.info(f"Found {len(pdf_files)} existing PDF files in folder: {folder_to_scan}")
        
        # Valid pattern:
        #   MRN_DATE_medicalreport.pdf
        #   MRN_DATE_medicalreport_duplicate_N.pdf
        # Group 1: MRN_DATE part, Group 2: duplicate number (if present)
        valid_pattern = re.compile(r'^(.+?)_medicalreport(?:\.pdf|_duplicate_(\d+)\.pdf)$')
        
        for pdf_file in pdf_files:
            filename = pdf_file.get('name', '')
            if not filename:
                continue
                
            # Only process valid files in date-based folder
            match = valid_pattern.match(filename)
            if match:
                base_name = f"{match.group(1)}_medicalreport.pdf"
                duplicate_num = match.group(2)

                if duplicate_num:
                    dup_num = int(duplicate_num)
                    if base_name in existing_files:
                        existing_files[base_name] = max(existing_files[base_name], dup_num)
                    else:
                        existing_files[base_name] = dup_num
                else:
                    if base_name not in existing_files:
                        existing_files[base_name] = 0
        
        # Scan invalid folder for INVALID_DOC files
        if invalid_folder_path:
            invalid_folder_to_scan = invalid_folder_path.strip("/")
            invalid_pdf_files = client.list_pdfs(invalid_folder_to_scan)
            logger.info(f"Found {len(invalid_pdf_files)} existing PDF files in invalid folder: {invalid_folder_to_scan}")
            
            # Invalid pattern:
            #   INVALID_DOC_<source>.pdf
            #   INVALID_DOC_<source>_duplicate_N.pdf
            # Group 1: source part, Group 2: duplicate number (if present)
            invalid_pattern = re.compile(r'^INVALID_DOC_(.+?)(?:\.pdf|_duplicate_(\d+)\.pdf)$')
            
            for pdf_file in invalid_pdf_files:
                filename = pdf_file.get('name', '')
                if not filename:
                    continue
                
                match = invalid_pattern.match(filename)
                if match:
                    base_name = f"INVALID_DOC_{match.group(1)}.pdf"
                    duplicate_num = match.group(2)
                    
                    if duplicate_num:
                        dup_num = int(duplicate_num)
                        if base_name in existing_files:
                            existing_files[base_name] = max(existing_files[base_name], dup_num)
                        else:
                            existing_files[base_name] = dup_num
                    else:
                        if base_name not in existing_files:
                            existing_files[base_name] = 0
        
        logger.info(f"Populated existing_files with {len(existing_files)} base filename patterns")
        return existing_files
        
    except Exception as e:
        logger.error(f"Error populating existing files: {e}")
        return {}


def generate_document_filename(
    patient_data: Dict[str, Any], 
    page_number: int,
    existing_files: Dict[str, int],
    source_pdf_name: str = None,
    doc_id: str = None
) -> Tuple[str, bool, str]:
    """
    Generate filename for separated document with duplicate detection.
    
    Format: MRN_DOS_medicalreport.pdf
    Duplicate check: if both MRN and DOS are the same across documents, mark as duplicate.
    If discharge date is not present, admission date will be used instead.
    If we couldn't process the file - "INVALID_DOC"
    
    Args:
        patient_data: Patient data dictionary
        page_number: Facesheet page number
        existing_files: Dictionary to track existing filenames
        source_pdf_name: Source PDF file name
        doc_id: Optional document ID for logging
    
    Returns:
        Tuple of (filename, is_duplicate, invalidity_reason)
    """
    try:
        if not patient_data:
            reason = "No patient data extracted"
            return handle_invalid(existing_files, source_pdf_name, reason)
        
        MIN_CONFIDENCE = float(0.8)  # Default confidence threshold
        # Extract key information with safe access
        mrn = patient_data.get('medical_record_number', 'Unknown')
        dos = patient_data.get('date_of_service', 'Unknown')
        discharge_date = patient_data.get('discharge_date', 'Unknown')
        
        confidence_scores = patient_data.get('confidence_scores', {})
        mrn_confidence = confidence_scores.get('medical_record_number', 0.0)
        dos_confidence = confidence_scores.get('date_of_service', 0.0)
        discharge_date_confidence = confidence_scores.get('discharge_date', 0.0)
        
        # Rule 1: MRN mandatory and must meet confidence threshold
        mrn_exists = mrn and mrn.lower() not in ['unknown', 'null', 'none', '', 'n/a']
        mrn_valid = mrn_exists and mrn_confidence >= MIN_CONFIDENCE

        if not mrn_exists:
            reason = "MRN not found" if not mrn else "Extracted MRN none/unknown"
            return handle_invalid(existing_files, source_pdf_name, reason)

        if not mrn_valid:
            reason = f"MRN low confidence ({mrn_confidence:.2%} < {MIN_CONFIDENCE:.0%})"
            return handle_invalid(existing_files, source_pdf_name, reason)

        # Rule 2: Date validation (discharge date prioritized, DOS as fallback)
        discharge_exists = discharge_date and discharge_date.lower() not in ['unknown', 'null', 'none', 'n/a', '']
        dos_exists = dos and dos.lower() not in ['unknown', 'null', 'none', 'n/a', '']

        if not discharge_exists and not dos_exists:
            reason = "No valid date found (neither date of service nor discharge date)"
            return handle_invalid(existing_files, source_pdf_name, reason)

        # At least one date must meet confidence threshold
        discharge_valid = discharge_exists and discharge_date_confidence >= MIN_CONFIDENCE
        dos_valid = dos_exists and dos_confidence >= MIN_CONFIDENCE

        if not discharge_valid and not dos_valid:
            if discharge_exists and dos_exists:
                reason = f"Both dates have low confidence (Discharge: {discharge_date_confidence:.2%}, DOS: {dos_confidence:.2%})"
            elif discharge_exists:
                reason = f"Only discharge date available with low confidence ({discharge_date_confidence:.2%})"
            else:
                reason = f"Only DOS available with low confidence ({dos_confidence:.2%})"
            return handle_invalid(existing_files, source_pdf_name, reason)
        
        # Clean MRN with exception handling
        try:
            mrn_clean = clean_mrn(mrn)
            if not mrn_clean:
                reason = "Error cleaning MRN - empty result"
                return handle_invalid(existing_files, source_pdf_name, reason)
        except Exception as e:
            reason = "Error cleaning MRN"
            return handle_invalid(existing_files, source_pdf_name, reason)
        
        # Use discharge date if present, otherwise use date of service (admission date)
        date_to_use = discharge_date if discharge_exists else dos
        
        # Format date as YYYYMMDD with exception handling
        try:
            date_clean = format_date_for_filename(date_to_use)
        except (ValueError, TypeError, AttributeError) as e:
            reason = "Error formatting date"
            return handle_invalid(existing_files, source_pdf_name, reason)
        
        # Create base filename: MRN_DOS_medicalreport.pdf
        try:
            base_filename = f"{mrn_clean}_{date_clean}_medicalreport.pdf"
        except (TypeError, ValueError) as e:
            reason = "Error creating base filename"
            return handle_invalid(existing_files, source_pdf_name, reason)
        
        # Check for duplicates based on base filename (MRN + DOS)
        # existing_files dict keys are base filenames, values are highest duplicate number found
        try:
            key = base_filename  # e.g., "H000513762_20250611_medicalreport.pdf"
            current_max = existing_files.get(key, -1)
            
            if current_max == -1:
                # No existing base or duplicates -> this is the first time
                existing_files[key] = 0
                return base_filename, False, ""
            else:
                # Base and/or duplicates already exist; assign next duplicate number
                next_num = current_max + 1
                duplicate_filename = base_filename.replace(".pdf", f"_duplicate_{next_num}.pdf")
                existing_files[key] = next_num
                return duplicate_filename, True, ""
        except (KeyError, TypeError, ValueError) as e:
            return handle_invalid(existing_files, source_pdf_name, "Error handling duplicates")
            
    except Exception as e:
        logger = logging.getLogger(__name__)
        logger.error(f"Unexpected error in filename generation: {type(e).__name__}: {str(e)}", exc_info=True)
        return handle_invalid(existing_files, source_pdf_name, f"Unexpected error in filename generation: {type(e).__name__}: {str(e)}")

