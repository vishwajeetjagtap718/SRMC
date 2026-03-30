import os

from dotenv import load_dotenv

load_dotenv()

from sharepoint_utils import (
    SharePointClient,
    create_xml_entry,
)
from archive_list_utils import get_or_create_active_completed_list
from uploadBase_64 import get_base64ai_result
from config.config import get_config
from config.logging_config import setup_logging, get_logger
from helper import convert_patient_data, populate_existing_files, generate_document_filename, normalize_status_for_compare
import logging
import re
import traceback
from typing import Dict, Any, Optional
from datetime import datetime
from mailer import send_error_email

BASE64_API_KEY = (os.getenv("BASE64_API_KEY") or "").strip()


class PostProcessor:
    """
    Post-processor for approved documents.
    
    Handles downloading, renaming, and uploading documents to date-based folders
    in SharePoint based on patient data extracted from Base64.ai.
    """
    
    def __init__(self, client: Optional[SharePointClient] = None, config: Optional[Dict[str, Any]] = None):
        """
        Initialize PostProcessor.
        
        Args:
            client: Optional SharePointClient instance. If None, creates one from config.
            config: Optional config dict. If None, loads from get_config().
        """
        self.logger = get_logger('postprocess')
        
        if config is None:
            cfg = get_config()
            self.sharepoint_config = cfg["sharepoint"]
        else:
            self.sharepoint_config = config.get("sharepoint") if isinstance(config, dict) else config
        
        if client is None:
            completed_list_id = get_or_create_active_completed_list() or ""
            self.client = SharePointClient(
                tenant_id=self.sharepoint_config.tenant_id,
                client_id=self.sharepoint_config.client_id,
                client_secret=self.sharepoint_config.client_secret,
                site_id=self.sharepoint_config.site_id,
                list_id=self.sharepoint_config.list_id,
                completed_list_id=completed_list_id,
                retry_count=self.sharepoint_config.retry_count,
                retry_delay=self.sharepoint_config.retry_delay,
            )
        else:
            self.client = client
        
        # Instance variables for processing state
        self.drive_id: Optional[str] = None
        self.folder_id: Optional[str] = None  # Date-based folder for valid files
        self.invalid_folder_id: Optional[str] = None  # Invalid folder for invalid files
        self.exception_folder_id: Optional[str] = None  # Exception folder for error files
        self.date_folder: Optional[str] = None
        self.date_based_folder_path: Optional[str] = None
        self.invalid_folder_path: Optional[str] = None
        self.exception_folder_path: Optional[str] = None
        self.existing_files: Dict[str, int] = {}
        
        # Cache for optimization - avoid repeated API calls
        self._cached_date_folder: Optional[str] = None  # Track last date folder used
        self._cached_invalid_folder_id: Optional[str] = None  # Cache invalid folder ID (date-based)
        self._cached_invalid_date_folder: Optional[str] = None  # Track last date folder used for invalid folder
        self._last_existing_files_refresh: Optional[datetime] = None  # Track when existing_files was last refreshed
    
    def _copy_to_exception_folder(self, doc_id: str, filename: str) -> Optional[str]:
        """
        Copy file to exception folder with date-based subfolder.
        
        Args:
            doc_id: Document ID (file ID)
            filename: Original filename
            
        Returns:
            The actual exception folder path used (e.g. "exceptions/2026-02-13") on success,
            None on failure.
        """
        try:
            if not self.drive_id:
                self.logger.warning("Cannot copy to exception folder: drive_id not initialized")
                return None
            
            date_folder = datetime.now().strftime("%Y-%m-%d")
            exception_base_path = getattr(self.sharepoint_config, 'exception_folder_path', 'exceptions')
            exception_folder_path = f"{exception_base_path}/{date_folder}"
            
            self.client.ensure_folder(exception_folder_path)
            
            exception_folder_id = self.client.get_folder_id(self.drive_id, exception_folder_path)
            
            copy_success = self.client.copy_file(
                drive_id=self.drive_id,
                source_file_id=doc_id,
                destination_folder_id=exception_folder_id,
                new_name=filename,
                wait_for_completion=False
            )
            
            if copy_success:
                self.logger.info(f"Copied {filename} to exception folder: {exception_folder_path}")
                return exception_folder_path
            else:
                self.logger.warning(f"Failed to copy {filename} to exception folder")
                return None
        except Exception as e:
            self.logger.warning(f"Failed to copy {filename} to exception folder: {e}")
            return None
    
    def _process_document(self, doc: Dict[str, Any]) -> bool:
        """
        Process a single document: check approval status, fetch patient data, rename, and upload.
        Only processes if Base64.ai status is 'Approved'.
        
        Args:
            doc: Document dictionary with 'id', 'filename', 'base64_guid', etc.
        
        Returns:
            True if processing succeeded, False otherwise
        """
        doc_id = doc['id']
        filename = doc['filename']
        
        try:
            self.logger.info(f"Processing document: {filename} (ID: {doc_id})")

            # Step 1: Get GUID by doc_id (already in doc dict from get_list_items_by_status)
            base64_guid = doc.get('base64_guid', '')
            if not base64_guid:
                # Try to fetch from SharePoint if not in doc dict
                list_item = self.client.find_list_item_by_fileid(doc_id)
                if list_item:
                    fields = list_item.get('fields', {})
                    base64_guid = fields.get('base64guid', '')
                
                if not base64_guid:
                    self.logger.error(f"No GUID found for {filename}")
                    actual_exception_path = self._copy_to_exception_folder(doc_id, filename)
                    error_xml = create_xml_entry(
                        action="PostProcessNoGuid",
                        message=f"No base64_guid found for {filename}",
                        details={"doc_id": doc_id, "filename": filename, "reason": "base64_guid not found in document record"}
                    )
                    self.client.upsert_list_item(
                        doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml,
                        errormessage="No tracking ID found for this document. Cannot retrieve processing results.",
                        outputfolderpath=actual_exception_path,
                    )
                    send_error_email(
                        error_type="PostProcessNoGuid",
                        error_message=f"No base64_guid found for {filename}",
                        error_details={
                            "function_name": "_process_document",
                            "doc_id": doc_id,
                            "filename": filename,
                            "reason": "base64_guid not found in document record",
                        },
                        filename=filename,
                        doc_id=doc_id,
                    )
                    return False

            # Step 2: Fetch patient data and check approval status from Base64.ai
            # fetch_xml = create_xml_entry(
            #     action="PostProcessFetchPatientData",
            #     message=f"Fetching patient data and checking approval status for {filename}",
            #     details={"doc_id": doc_id, "uuid": base64_guid}
            # )
            # #TBD
            # self.client.upsert_list_item(doc_id=doc_id, filename=filename, xml=fetch_xml)

            try:
                patient_details, approved_status = get_base64ai_result(base64_guid, BASE64_API_KEY)
            except Exception as e:
                self.logger.error(f"Error fetching patient data for {filename}: {e}")
                actual_exception_path = self._copy_to_exception_folder(doc_id, filename)
                error_xml = create_xml_entry(
                    action="PostProcessFetchError",
                    message=f"Error fetching patient data for {filename}",
                    details={"doc_id": doc_id, "uuid": base64_guid, "error": str(e), "error_type": type(e).__name__}
                )
                self.client.upsert_list_item(
                    doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml,
                    errormessage="Failed to retrieve document processing results from the extraction service.",
                    outputfolderpath=actual_exception_path,
                )
                send_error_email(
                    error_type="PostProcessFetchError",
                    error_message=f"Error fetching patient data for {filename}",
                    error_details={
                        "function_name": "_process_document",
                        "doc_id": doc_id,
                        "filename": filename,
                        "uuid": base64_guid,
                        "error": str(e),
                        "error_type": type(e).__name__,
                    },
                    filename=filename,
                    doc_id=doc_id,
                    traceback_str=traceback.format_exc(),
                )
                return False

            # Step 3: Check approval status FIRST (priority over patient data)
            approved_normalized = normalize_status_for_compare(approved_status) if approved_status else ''
            if approved_normalized != 'approved':
                self.logger.info(f"Document {filename} status is '{approved_status}', not 'Approved'. Skipping.")
                return False

            self.logger.info(f"Document {filename} is approved. Proceeding with processing.")

            # Step 4: Document IS approved — now check patient data
            if patient_details is None:
                self.logger.warning(f"Approved but no patient data for {filename}")
                actual_exception_path = self._copy_to_exception_folder(doc_id, filename)
                error_xml = create_xml_entry(
                    action="PostProcessNoPatientData",
                    message=f"Document is approved but required patient fields are missing for {filename}",
                    details={"doc_id": doc_id, "filename": filename, "uuid": base64_guid, "status": approved_status, "reason": "Approved but missing required fields"}
                )
                self.client.upsert_list_item(
                    doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml,
                    errormessage="Document is approved but required patient information (Account Number, MRN, Admission Date, Discharge Date) could not be extracted.",
                    outputfolderpath=actual_exception_path,
                )
                send_error_email(
                    error_type="PostProcessNoPatientData",
                    error_message=f"Document is approved but required patient fields are missing for {filename}",
                    error_details={
                        "function_name": "_process_document",
                        "doc_id": doc_id,
                        "filename": filename,
                        "uuid": base64_guid,
                        "status": approved_status,
                        "reason": "Approved but missing required fields",
                    },
                    filename=filename,
                    doc_id=doc_id,
                )
                return False

            converted_patient_data = convert_patient_data(patient_details)

            if not converted_patient_data:
                self.logger.warning(f"No patient data found for {filename}")
                actual_exception_path = self._copy_to_exception_folder(doc_id, filename)
                error_xml = create_xml_entry(
                    action="PostProcessNoPatientData",
                    message=f"No patient data returned from Base64.ai for {filename}",
                    details={"doc_id": doc_id, "filename": filename, "uuid": base64_guid, "reason": "convert_patient_data returned empty"}
                )
                self.client.upsert_list_item(
                    doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml,
                    errormessage="Document is approved but patient data could not be processed. Required fields may have low confidence scores or invalid format.",
                    outputfolderpath=actual_exception_path,
                )
                send_error_email(
                    error_type="PostProcessNoPatientData",
                    error_message=f"No patient data returned from Base64.ai for {filename}",
                    error_details={
                        "function_name": "_process_document",
                        "doc_id": doc_id,
                        "filename": filename,
                        "uuid": base64_guid,
                        "reason": "convert_patient_data returned empty",
                    },
                    filename=filename,
                    doc_id=doc_id,
                )
                return False

            # Step 5: Generate renamed filename (uses document_processor rules)
            self.logger.debug(f"Generating filename for {filename} with patient data: {converted_patient_data}")
            new_filename, is_duplicate, invalidity_reason = generate_document_filename(
                converted_patient_data, page_number=1, existing_files=self.existing_files,
                source_pdf_name=filename, doc_id=doc_id
            )
            self.logger.info(f"Generated filename: {new_filename} (duplicate: {is_duplicate}, invalid: {bool(invalidity_reason)})")

            if invalidity_reason:
                invalid_xml = create_xml_entry(
                    action="PostProcessInvalidDocument",
                    message=f"Document marked as invalid: {invalidity_reason}",
                    details={
                        "doc_id": doc_id,
                        "filename": new_filename,
                        "invalidity_reason": invalidity_reason,
                        "source_pdf": filename,
                        "mrn": converted_patient_data.get('medical_record_number', 'N/A'),
                        "dos": converted_patient_data.get('date_of_service', 'N/A'),
                        "discharge_date": converted_patient_data.get('discharge_date', 'N/A'),
                    }
                )
                self.client.upsert_list_item(
                    doc_id=doc_id, filename=filename, xml=invalid_xml,
                    errormessage=f"File renamed as invalid: {invalidity_reason}",
                    outputfolderpath=self.invalid_folder_path,
                )
                self.logger.warning(f"Invalid document {filename}: {invalidity_reason} -> {new_filename}")

            rename_xml = create_xml_entry(
                action="PostProcessFileRenamed",
                message=f"Renamed {filename} to {new_filename}" + (f" (invalid: {invalidity_reason})" if invalidity_reason else ""),
                details={"doc_id": doc_id, "original_filename": filename, "new_filename": new_filename, "invalidity_reason": invalidity_reason or "None"}
            )
            self.client.upsert_list_item(doc_id=doc_id, filename=filename, xml=rename_xml)

            # Step 6: Upload original PDF with new filename
            # Use invalid folder if document is invalid, otherwise use date-based folder
            if invalidity_reason:
                destination_folder_id = self.invalid_folder_id
                destination_path = self.invalid_folder_path
                upload_message = f"Uploading {new_filename} to invalid folder: {self.invalid_folder_path}"
            else:
                destination_folder_id = self.folder_id
                destination_path = self.date_based_folder_path
                upload_message = f"Uploading {new_filename} to date-based folder: {self.date_folder}"
            
            upload_xml = create_xml_entry(
                action="PostProcessUploadStarted",
                message=upload_message,
                details={"doc_id": doc_id, "filename": new_filename, "destination_folder": destination_path, "date_folder": self.date_folder if not invalidity_reason else None}
            )
            self.client.upsert_list_item(
                doc_id=doc_id, filename=filename, processing_status="Processing", xml=upload_xml,
                outputfolderpath=destination_path,
            )

            try:
                self.logger.info(f"Copying file {filename} to {destination_path} as {new_filename}")
                upload_success = self.client.copy_file(
                    drive_id=self.drive_id,
                    source_file_id=doc_id,
                    destination_folder_id=destination_folder_id,
                    new_name=new_filename
                )
            except Exception as e:
                self.logger.error(f"Upload error for {new_filename}: {e}")
                actual_exception_path = self._copy_to_exception_folder(doc_id, filename)
                error_xml = create_xml_entry(
                    action="PostProcessUploadError",
                    message=f"Exception during upload of {new_filename}",
                    details={"doc_id": doc_id, "filename": new_filename, "error": str(e), "error_type": type(e).__name__}
                )
                self.client.upsert_list_item(
                    doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml,
                    errormessage="Failed to upload document to destination folder. System encountered an error during file transfer.",
                    outputfolderpath=actual_exception_path,
                )
                send_error_email(
                    error_type="PostProcessUploadError",
                    error_message=f"Exception during upload of {new_filename}",
                    error_details={
                        "function_name": "_process_document",
                        "doc_id": doc_id,
                        "filename": filename,
                        "new_filename": new_filename,
                        "destination_folder": destination_path,
                        "error": str(e),
                        "error_type": type(e).__name__,
                    },
                    filename=filename,
                    doc_id=doc_id,
                    traceback_str=traceback.format_exc(),
                )
                return False

            if upload_success:
                if invalidity_reason:
                    success_message = f"Successfully uploaded {new_filename} to invalid folder: {self.invalid_folder_path}"
                    success_details = {
                        "doc_id": doc_id,
                        "filename": new_filename,
                        "invalid_folder": self.invalid_folder_path,
                        "invalidity_reason": invalidity_reason,
                    }
                    final_output_path = self.invalid_folder_path
                    final_error_msg = f"File renamed as invalid: {invalidity_reason}"
                else:
                    success_message = f"Successfully uploaded {new_filename} to date-based folder: {self.date_folder}"
                    success_details = {
                        "doc_id": doc_id,
                        "filename": new_filename,
                        "output_folder": self.date_based_folder_path,
                        "date_folder": self.date_folder,
                        "invalidity_reason": "None",
                    }
                    final_output_path = self.date_based_folder_path
                    final_error_msg = None
                
                success_xml = create_xml_entry(
                    action="DocumentCompleted",
                    message=success_message,
                    details=success_details
                )
                try:
                    success = self.client.save_record_to_completed_list(
                        fileid=doc_id,
                        processing_status="Completed",
                        approved_status="Approved",
                        outputfilename=new_filename,
                        xml=success_xml,
                        outputfolderpath=final_output_path,
                        errormessage=final_error_msg,
                    )
                    if success:
                        self.client.delete_record_from_list(fileid=doc_id)
                        
                except Exception as save_error:
                    self.logger.warning(f"Failed to save record {doc_id} to completed list: {save_error}")
                
                self.logger.info(f"Successfully processed {filename} -> {new_filename}. Status: Completed.")
                return True
            else:
                error_xml = create_xml_entry(
                    action="PostProcessUploadFailed",
                    message=f"Upload failed for {new_filename} - upload_file returned False",
                    details={"doc_id": doc_id, "filename": new_filename}
                )
                self.client.upsert_list_item(
                    doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml,
                    errormessage="Document upload failed. The file could not be saved to the output folder.",
                    outputfolderpath=destination_path,
                )
                self.logger.error(f"Upload failed for {new_filename}")
                send_error_email(
                    error_type="PostProcessUploadFailed",
                    error_message=f"Upload failed for {new_filename} - copy_file returned False",
                    error_details={
                        "function_name": "_process_document",
                        "doc_id": doc_id,
                        "filename": filename,
                        "new_filename": new_filename,
                        "destination_folder": destination_path,
                    },
                    filename=filename,
                    doc_id=doc_id,
                )
                return False

        except Exception as e:
                self.logger.error(f"Error processing document {filename}: {e}")
                actual_exception_path = self._copy_to_exception_folder(doc_id, filename)
                error_xml = create_xml_entry(
                    action="PostProcessingError",
                    message=f"Error during post-processing: {str(e)}",
                    details={"doc_id": doc_id, "filename": filename, "error": str(e), "error_type": type(e).__name__}
                )
                try:
                    self.client.upsert_list_item(
                        doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml,
                        errormessage="An unexpected error occurred during post-processing of this document.",
                        outputfolderpath=actual_exception_path,
                    )
                except Exception:
                    pass
                send_error_email(
                    error_type="PostProcessingError",
                    error_message=f"Unhandled error during post-processing for {filename}",
                    error_details={
                        "function_name": "_process_document",
                        "doc_id": doc_id,
                        "filename": filename,
                        "error": str(e),
                        "error_type": type(e).__name__,
                    },
                    filename=filename,
                    doc_id=doc_id,
                    traceback_str=traceback.format_exc(),
                )
                return False
    
    def process_approved_documents(self,retry=False):
        """
        Process approved documents: get GUID, fetch patient data, rename (with rules), upload.
        No splitting - renames original PDF and uploads. Invalid docs get INVALID_DOC_xxx.pdf with reason captured.
        
        Optimized to cache folder IDs and existing files to avoid repeated API calls.
        """
        # Step 1: Get drive_id (cache it - doesn't change)
        if not self.drive_id:
            self.drive_id = self.client.get_drive_id()
            self.logger.debug("Fetched drive_id (cached for future use)")
        
        # Step 2: Check if date changed - only refresh date folder if needed
        current_date = datetime.now()
        current_date_folder = current_date.strftime("%Y-%m-%d")  # e.g., "2026-02-11" (flat, non-hierarchical)
        
        date_changed = (self._cached_date_folder != current_date_folder)
        
        if date_changed or not self.folder_id:
            # Date changed or folder not initialized - refresh date-based folder
            self.date_folder = current_date_folder
            self.date_based_folder_path = f"{self.sharepoint_config.output_folder_path}/{self.date_folder}"
            self.date_based_folder_path = self.date_based_folder_path.strip("/")
            
            # Ensure the date-based folder exists (only if date changed)
            if date_changed:
                self.logger.info(f"Date changed, ensuring date-based folder exists: {self.date_based_folder_path}")
                self.client.ensure_folder(self.date_based_folder_path)
            
            # Get folder ID for the date-based folder
            self.folder_id = self.client.get_folder_id(self.drive_id, self.date_based_folder_path)
            self.logger.info(f"Using date-based folder: {self.date_based_folder_path}")
            
            # Update cache
            self._cached_date_folder = current_date_folder
        else:
            # Date hasn't changed - reuse existing folder_id
            self.logger.debug(f"Reusing cached date-based folder: {self.date_based_folder_path}")

        # Step 3: Set up invalid folder with date-based subfolder (flat structure: YYYY-MM-DD)
        invalid_date_changed = (self._cached_invalid_date_folder != current_date_folder)
        
        if invalid_date_changed or not self._cached_invalid_folder_id:
            # Date changed or invalid folder not initialized - refresh invalid folder with date
            invalid_base_path = self.sharepoint_config.invalid_folder_path.strip("/")
            self.invalid_folder_path = f"{invalid_base_path}/{current_date_folder}"  # e.g., "invalid/2026-02-11"
            self.invalid_folder_path = self.invalid_folder_path.strip("/")
            
            # Ensure the date-based invalid folder exists (only if date changed)
            if invalid_date_changed:
                self.logger.info(f"Date changed, ensuring date-based invalid folder exists: {self.invalid_folder_path}")
                self.client.ensure_folder(self.invalid_folder_path)
            
            # Get folder ID for the date-based invalid folder
            self.invalid_folder_id = self.client.get_folder_id(self.drive_id, self.invalid_folder_path)
            self._cached_invalid_folder_id = self.invalid_folder_id
            self._cached_invalid_date_folder = current_date_folder
            self.logger.info(f"Using date-based invalid folder: {self.invalid_folder_path}")
        else:
            # Date hasn't changed - reuse cached invalid folder ID
            self.invalid_folder_id = self._cached_invalid_folder_id
            if not self.invalid_folder_path:
                invalid_base_path = self.sharepoint_config.invalid_folder_path.strip("/")
                self.invalid_folder_path = f"{invalid_base_path}/{current_date_folder}"
                self.invalid_folder_path = self.invalid_folder_path.strip("/")
            self.logger.debug(f"Reusing cached date-based invalid folder: {self.invalid_folder_path}")

        # Step 4: Populate existing_files (refresh only if date changed or first time)
        # Note: This could be further optimized to incrementally update, but for now we refresh on date change
        # Pass the date-based invalid folder path (e.g., "invalid/2026-02-11")
        if date_changed or self._last_existing_files_refresh is None:
            self.existing_files = populate_existing_files(
                self.client,
                self.sharepoint_config.output_folder_path, 
                self.date_folder,  # Date folder for output (e.g., "2026-02-11")
                self.invalid_folder_path  # Date-based invalid folder (e.g., "invalid/2026-02-11")
            )
            self._last_existing_files_refresh = datetime.now()
            self.logger.info(f"Populated existing_files with {len(self.existing_files)} base filename patterns from date folder and invalid folder")
        else:
            self.logger.debug(f"Reusing cached existing_files ({len(self.existing_files)} patterns)")

        # Get all documents in "Processing" status - we'll check Base64.ai approval status in _process_document
        # Note: We don't filter by approved_status here because we check Base64.ai directly
        if retry:
            documents = self.client.get_list_items_by_status(
                list_id=self.sharepoint_config.list_id, 
                approved_status=None,  # Don't filter by approved_status - check Base64.ai instead
                processing_status='Failed'  # Only get documents that are still being processed
            )
            for doc in documents:
                self._process_document(doc)
        else:
            documents = self.client.get_list_items_by_status(
                list_id=self.sharepoint_config.list_id, 
                approved_status=None,  # Don't filter by approved_status - check Base64.ai instead
                processing_status='Processing'  # Only get documents that are still being processed
            )
            self.logger.info(f"Found {len(documents)} documents in Processing status to check for Base64.ai approval")

            for doc in documents:
                self._process_document(doc)




# Backward compatibility function wrapper
def process_approved_documents():
    """
    Backward compatibility wrapper function.
    Creates a PostProcessor instance and processes documents.
    """
    processor = PostProcessor()
    processor.process_approved_documents()


if __name__ == '__main__':
    # Setup centralized logging
    try:
        cfg = get_config()
        logging_config = cfg.get('logging')
        if logging_config:
            log_level = getattr(logging_config, 'level', 'INFO')
            file_path = getattr(logging_config, 'file_path', 'srmc_ocr_bot.log')
            log_dir = os.path.dirname(file_path) or 'logs'
            log_filename = os.path.basename(file_path) or 'srmc_ocr_bot.log'
            max_file_size_mb = getattr(logging_config, 'max_file_size_mb', 50)
            backup_count = getattr(logging_config, 'backup_count', 5)
            setup_logging(
                log_level=log_level,
                log_dir=log_dir,
                log_filename=log_filename,
                max_file_size=max_file_size_mb * 1024 * 1024,
                backup_count=backup_count
            )
        else:
            log_filename = os.getenv('LOG_FILE', 'srmc_ocr_bot.log') or 'srmc_ocr_bot.log'
            setup_logging(log_filename=log_filename)
    except Exception as e:
        logging.warning(f"Failed to load logging config, using defaults: {e}")
        log_filename = os.getenv('LOG_FILE', 'srmc_ocr_bot.log') or 'srmc_ocr_bot.log'
        setup_logging(log_filename=log_filename)
    
    logger = get_logger('postprocess')
    logger.info("Starting post-processing of approved documents...")
    
    try:
        processor = PostProcessor()
        processor.process_approved_documents(retry=True)
        logger.info("Post-processing completed successfully")
    except Exception as e:
        logger.error(f"Post-processing failed: {e}", exc_info=True)