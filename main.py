from config.config import get_config
from sharepoint_utils import (
    SharePointClient,
    load_delta_state,
    save_delta_state,
    create_xml_entry,
)
from uploadBase_64 import upload_pdf_bytes_to_base64
from helper import (
    get_pdf_page_count,
    extract_page_number,
    read_first_page,
    process_base64_response,
    normalize_status_for_save,
    normalize_status_for_compare,
)
from postprocess import PostProcessor
from config.logging_config import setup_logging, get_logger

import io
import os
import sys
import json
import socket
import time
import traceback
import logging
from datetime import datetime
from mailer import send_error_email, send_processing_summary_email
from archive_list_utils import list_srmc_bot_completed_lists, get_or_create_active_completed_list

# -----------------------------
# Internet connectivity helpers
# -----------------------------
def is_internet_available(timeout: float = 5.0) -> bool:
    """Return True if internet connectivity is available (TCP to a reliable host)."""
    try:
        socket.create_connection(("8.8.8.8", 53), timeout=timeout)
        return True
    except Exception:
        return False


def wait_for_internet(check_interval: int = 10, logger: logging.Logger = None) -> None:
    """Block until internet is available. Logs and retries every check_interval seconds."""
    log = logger or logging.getLogger(__name__)
    while not is_internet_available():
        log.warning("No internet connection. Waiting %s seconds before rechecking...", check_interval)
        time.sleep(check_interval)
    log.info("Internet connection is active. Resuming execution.")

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

# -----------------------------
# PDF Processor Class
# -----------------------------
class PDFProcessor:
    """Handles PDF processing workflow with SharePoint integration."""
    
    def __init__(self):
        """Initialize SharePoint client and configuration."""
        self.logger = get_logger('main')
        cfg = get_config()
        self.sharepoint_config = cfg["sharepoint"]

        # Resolve active completed list at runtime (create if none exists)
        completed_list_id = get_or_create_active_completed_list()
        if not completed_list_id:
            raise ValueError(
                "Could not get or create SRMC BOT Completed list. "
                "Check SharePoint connection and permissions."
            )
        self.logger.info("Using active completed list: %s", completed_list_id)

        self.sp_client = SharePointClient(
            tenant_id=self.sharepoint_config.tenant_id,
            client_id=self.sharepoint_config.client_id,
            client_secret=self.sharepoint_config.client_secret,
            site_id=self.sharepoint_config.site_id,
            list_id=self.sharepoint_config.list_id,
            completed_list_id=completed_list_id,
        )
        
        # Validate all configurations and required components
        self._validate_configs()
    
    def _validate_configs(self):
        """
        Runtime startup validation: checks that external services and resources are reachable.
        Static config field validation is handled once by config.py on first get_config() call.
        """
        self.logger.info("Starting startup validation...")
        validation_errors = []
        validation_warnings = []

        # 1. Validate mailer setup
        self.logger.info("Validating mailer configuration...")
        try:
            from mailer import EMAIL_RECIPIENTS_FILE, load_email_recipients_from_excel

            # Check email recipients file
            if not os.path.exists(EMAIL_RECIPIENTS_FILE):
                validation_warnings.append(f"Email recipients file not found: {EMAIL_RECIPIENTS_FILE}. Using default recipients.")
            else:
                # Try to load recipients to validate file format
                try:
                    recipients = load_email_recipients_from_excel()
                    if not recipients.get("developers"):
                        validation_warnings.append("No developer email recipients found in Excel file")
                except Exception as e:
                    validation_warnings.append(f"Error reading email recipients file: {e}")
        except ImportError as e:
            validation_warnings.append(f"Mailer module import error: {e}")
        
        # 3. Test SharePoint connection and verify list exists
        self.logger.info("Validating SharePoint connection and list...")
        try:
            # Test connection by getting drive_id
            drive_id = self.sp_client.get_drive_id()
            self.logger.info("SharePoint connection successful")
            
            # Verify list exists (do NOT create it)
            if not self.sharepoint_config.list_id:
                validation_errors.append("SHAREPOINT_LIST_ID is missing")
            else:
                if self.sp_client.list_exists(self.sharepoint_config.list_id):
                    self.logger.info(f"SharePoint list exists: {self.sharepoint_config.list_id}")
                else:
                    validation_errors.append(f"SharePoint list '{self.sharepoint_config.list_id}' does not exist. Please create it manually.")
            
            # 4. Ensure required folders exist
            self.logger.info("Ensuring required SharePoint folders exist...")
            try:
                # Ensure input folder
                self.sp_client.ensure_folder(self.sharepoint_config.input_folder_path)
                self.logger.info(f"Input folder ensured: {self.sharepoint_config.input_folder_path}")
                
                # Ensure output folder
                self.sp_client.ensure_folder(self.sharepoint_config.output_folder_path)
                self.logger.info(f"Output folder ensured: {self.sharepoint_config.output_folder_path}")
                
                # Ensure invalid folder
                self.sp_client.ensure_folder(self.sharepoint_config.invalid_folder_path)
                self.logger.info(f"Invalid folder ensured: {self.sharepoint_config.invalid_folder_path}")
                
                # Ensure exception folder (if configured)
                exception_folder_path = getattr(self.sharepoint_config, 'exception_folder_path', 'exceptions')
                if exception_folder_path:
                    self.sp_client.ensure_folder(exception_folder_path)
                    self.logger.info(f"Exception folder ensured: {exception_folder_path}")
            except Exception as folder_error:
                validation_warnings.append(f"Error ensuring folders: {folder_error}")
                
        except Exception as sp_error:
            validation_errors.append(f"SharePoint connection failed: {sp_error}")
        
        # Report validation results
        if validation_errors:
            error_msg = "\n".join([f"  - {err}" for err in validation_errors])
            self.logger.error(f"Startup validation FAILED with errors:\n{error_msg}")
            raise ValueError(f"Startup validation failed:\n{error_msg}")
        
        if validation_warnings:
            warning_msg = "\n".join([f"  - {warn}" for warn in validation_warnings])
            self.logger.warning(f"Startup validation completed with warnings:\n{warning_msg}")
        else:
            self.logger.info("Startup validation completed successfully - all configurations validated")
    
    def download_and_analyze_pdf(self, filename, doc_id=None):
        """Download PDF from SharePoint and analyze it."""
        try:
            # XML Entry 1: File discovered/read started
            xml_entry_1 = create_xml_entry(
                action="FileRead",
                message=f"File discovered in SharePoint: {filename}",
                details={"source": "SharePoint", "folder": self.sharepoint_config.input_folder_path, "file_id": doc_id}
            )
            
            # Download file
            pdf_bytes = self.sp_client.download_file(doc_id)
            
            if not pdf_bytes:
                error_xml = create_xml_entry(
                    action="FileDownloadError",
                    message=f"Failed to download file {filename} from SharePoint",
                    details={"filename": filename, "doc_id": doc_id, "error": "No data returned from download"}
                )
                # Update SharePoint (email will be sent by outer handler)
                if doc_id:
                    try:
                        self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml)
                    except Exception as sp_ex:
                        self.logger.warning(f"Failed to update SharePoint status for {filename}: {sp_ex}")
                # send_error_email(
                #     error_type="FileDownloadError",
                #     error_message=f"Failed to download file {filename} from SharePoint - No data returned",
                #     error_details={"function_name": "download_and_analyze_pdf", "filename": filename, "doc_id": doc_id, "error": "No data returned from download"},
                #     filename=filename,
                #     doc_id=doc_id
                # )
                raise Exception("Failed to download PDF - no data returned")
            
            # XML Entry 2: File downloaded
            file_size_kb = len(pdf_bytes) / 1024
            xml_entry_2 = create_xml_entry(
                action="FileDownloaded",
                message=f"File downloaded from SharePoint",
                details={"size_kb": f"{file_size_kb:.2f}",  "doc_id": doc_id, "filename": filename}
            )
            
            # Convert bytes to BytesIO and get page count
            try:
                total_pages = get_pdf_page_count(pdf_bytes)
            except Exception as e:
                error_xml = create_xml_entry(
                    action="PDFAnalysisError",
                    message=f"Error analyzing PDF {filename}",
                    details={"filename": filename, "doc_id": doc_id, "error": str(e), "error_type": type(e).__name__}
                )
                if doc_id:
                    try:
                        self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml)
                    except Exception:
                        pass
                # Email will be sent by outer handler
                # send_error_email(
                #     error_type="PDFAnalysisError",
                #     error_message=f"Error analyzing PDF {filename}",
                #     error_details={"function_name": "download_and_analyze_pdf", "filename": filename, "doc_id": doc_id, "error": str(e), "error_type": type(e).__name__},
                #     filename=filename,
                #     doc_id=doc_id,
                #     traceback_str=traceback.format_exc()
                # )
                raise
        
            # XML Entry 3: PDF analyzed
            xml_entry_3 = create_xml_entry(
                action="PDFAnalyzed",
                message=f"PDF analyzed and page count determined",
                details={"total_pages": total_pages, "doc_id": doc_id, "filename": filename, "file_size_kb": f"{file_size_kb:.2f}"}
            )
            
            # Combine initial XML entries
            initial_xml = xml_entry_1 + "\n" + xml_entry_2 + "\n" + xml_entry_3
            
            return pdf_bytes, initial_xml, total_pages
        except Exception as e:
            error_xml = create_xml_entry(
                action="DownloadAndAnalyzeError",
                message=f"Error in download_and_analyze_pdf for {filename}",
                details={"filename": filename, "doc_id": doc_id, "error": str(e), "error_type": type(e).__name__}
            )
            if doc_id:
                try:
                    self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml)
                except Exception:
                    pass
            # Email will be sent by outer handler
            # send_error_email(
            #     error_type="DownloadAndAnalyzeError",
            #     error_message=f"Error in download_and_analyze_pdf for {filename}",
            #     error_details={"function_name": "download_and_analyze_pdf", "filename": filename, "doc_id": doc_id, "error": str(e), "error_type": type(e).__name__},
            #     filename=filename,
            #     doc_id=doc_id,
            #     traceback_str=traceback.format_exc()
            # )
            raise
    
    
    
    def extract_first_page_in_memory(self, pdf_bytes, filename, doc_id=None):
        """
        Extract the single (first) page of PDF for Base64.ai upload.
        One page per document only. Returns: (page_filename, page_pdf_bytes)
        """
        try:
            page_filename, page_pdf_bytes = read_first_page(pdf_bytes, filename)

            if doc_id:
                filename_xml = create_xml_entry(
                    action="PageFilenameGenerated",
                    message=f"Extracted page for Base64.ai upload",
                    details={"doc_id": doc_id, "original_filename": filename, "page_filename": page_filename}
                )
                self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, xml=filename_xml)

            self.logger.info(f"Extracted page: {page_filename} ({len(page_pdf_bytes)} bytes)")
            return (page_filename, page_pdf_bytes)
        except Exception as e:
            if doc_id:
                error_xml = create_xml_entry(
                    action="PDFSplitError",
                    message=f"Error extracting first page from {filename}",
                    details={"doc_id": doc_id, "filename": filename, "error": str(e), "error_type": type(e).__name__}
                )
                try:
                    self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml)
                except:
                    pass
            # Email will be sent by outer handler
            # send_error_email(
            #     error_type="PDFSplitError",
            #     error_message=f"Error extracting first page from {filename}",
            #     error_details={"function_name": "extract_first_page_in_memory", "doc_id": doc_id, "filename": filename, "error": str(e), "error_type": type(e).__name__},
            #     filename=filename,
            #     doc_id=doc_id,
            #     traceback_str=traceback.format_exc()
            # )
            raise
    
    def upload_page_to_base64(self, doc_id, filename, pdf_bytes):
        """
        Extract single page from document, send to Base64.ai.
        One page per document only.
        Returns: "Failed" or "Processing"
        """
        try:
            split_start_xml = create_xml_entry(
                action="PDFSplitStarted",
                message=f"Extracting page of {filename} for Base64.ai",
                details={"doc_id": doc_id, "filename": filename, "file_size_bytes": len(pdf_bytes)}
            )
            self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename,  xml=split_start_xml)

            page_filename, page_pdf_bytes = self.extract_first_page_in_memory(pdf_bytes, filename, doc_id)

            xml_entry = create_xml_entry(
                action="PDFSplitInMemory",
                message=f"Page extracted, uploading to Base64.ai",
                details={"page_filename": page_filename},
            )
            self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename,  xml=xml_entry)

            upload_start_xml = create_xml_entry(
                action="Base64UploadStarted",
                message=f"Uploading page {page_filename} to Base64.ai",
                details={"doc_id": doc_id, "page_filename": page_filename, "file_size_bytes": len(page_pdf_bytes)}
            )
            self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename,  xml=upload_start_xml)

            self.logger.info(f"Uploading {page_filename} to Base64.ai...")
            try:
                status_code, response_data = upload_pdf_bytes_to_base64(page_pdf_bytes, page_filename)
            except Exception as e:
                error_xml = create_xml_entry(
                    action="Base64UploadException",
                    message=f"Exception during upload of {page_filename} to Base64.ai",
                    details={"doc_id": doc_id, "page_filename": page_filename, "error": str(e), "error_type": type(e).__name__}
                )
                try:
                    self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml)
                except:
                    pass
                send_error_email(
                    error_type="Base64UploadException",
                    error_message=f"Exception during upload of {page_filename} to Base64.ai",
                    error_details={"function_name": "upload_page_to_base64", "doc_id": doc_id, "page_filename": page_filename, "filename": filename, "error": str(e), "error_type": type(e).__name__},
                    filename=page_filename,
                    doc_id=doc_id,
                    traceback_str=traceback.format_exc(),
                    send_to_business=True
                )
                return "Failed"

            uuid, model_name, status, error_message = process_base64_response(filename, status_code, response_data, doc_id, page_filename)
            status_normalized = normalize_status_for_compare(status)
            self.logger.info(f"Base64.ai result for {page_filename}: model={model_name}, status={status}, uuid={uuid}")

            if status_normalized == "failed":
                failure_xml = create_xml_entry(
                    action="Base64UploadFailed",
                    message=f"Failed to upload {page_filename} to Base64.ai",
                    details={"filename": page_filename, "error": error_message or "Unknown error", "status_code": status_code},
                )
                try:
                    self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, processing_status="Failed", xml=failure_xml)
                except:
                    pass
                send_error_email(
                    error_type="Base64UploadFailed",
                    error_message=f"Failed to upload {page_filename} to Base64.ai",
                    error_details={"function_name": "upload_page_to_base64", "filename": page_filename, "error": error_message or "Unknown error", "status_code": status_code},
                    filename=page_filename,
                    doc_id=doc_id,
                    send_to_business=False
                )
                has_failures = True
                
            elif status_normalized == "needsreview":
                success_xml = create_xml_entry(
                    action="Base64UploadSuccess",
                    message=f"Page uploaded waiting for review",
                    details={"doc_id": doc_id, "page_filename": page_filename, "status": status, "model": model_name, "uuid": uuid}
                )
                # Normalize status for saving: "Needsreview"
                normalized_status = normalize_status_for_save(status)
                self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, approved_status=normalized_status, base64_guid=uuid, xml=success_xml)
                has_failures = False

            elif status_normalized == "approved":
                success_xml = create_xml_entry(
                    action="Base64UploadSuccess",
                    message=f"Page uploaded and approved",
                    details={"doc_id": doc_id, "page_filename": page_filename, "status": status, "model": model_name, "uuid": uuid}
                )
                # Normalize status for saving: "Approved"
                normalized_status = normalize_status_for_save(status)
                self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, approved_status=normalized_status, base64_guid=uuid, xml=success_xml)
                has_failures = False
            else:
                rejected_xml = create_xml_entry(
                    action="Base64PageRejected",
                    message=f"Page rejected - not a facesheet",
                    details={"doc_id": doc_id, "page_filename": page_filename, "status": status, "model": model_name, "uuid": uuid}
                )
                self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, xml=rejected_xml)
                has_failures = False

            complete_xml = create_xml_entry(
                action="Base64UploadComplete",
                message=f"Page uploaded to Base64.ai. Status: {status}",
                details={"page_filename": page_filename, "status": status, "uuid": uuid},
            )

            proc_status = "Failed" if has_failures else "Processing"
            # Normalize status for saving: first letter uppercase, rest lowercase
            approved = normalize_status_for_save(status) if status_normalized and status_normalized != "failed" else None
            self.sp_client.upsert_list_item(
                doc_id=doc_id,
                filename=filename,
                base64_guid=uuid,
                approved_status=approved,
                processing_status=proc_status,
                xml=complete_xml,
            )

            return "Failed" if has_failures else "Processing"
        except Exception as e:
            error_xml = create_xml_entry(
                action="SplitAndUploadError",
                message=f"Error uploading page of {filename} to Base64.ai",
                details={"doc_id": doc_id, "filename": filename, "error": str(e), "error_type": type(e).__name__}
            )
            try:
                self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml)
            except:
                pass
            # Email will be sent by outer handler
            # send_error_email(
            #     error_type="SplitAndUploadError",
            #     error_message=f"Error uploading page of {filename} to Base64.ai",
            #     error_details={"function_name": "upload_page_to_base64", "doc_id": doc_id, "filename": filename, "error": str(e), "error_type": type(e).__name__},
            #     filename=filename,
            #     doc_id=doc_id,
            #     traceback_str=traceback.format_exc()
            # )
            raise
    
    def process_pdf_file(self, file):
        """
        Process a PDF file: download, extract single page, upload to Base64.ai.
        One page per document only.
        """
        filename = file.get("name")
        id = file.get("id")
        doc_id = id
        
        if not filename:
            error_xml = create_xml_entry(
                action="ProcessFileError",
                message=f"File has no name",
                details={"file_id": id, "error": "Filename is None or empty"}
            )
            try:
                self.sp_client.upsert_list_item(doc_id=doc_id, processing_status="Failed", xml=error_xml)
            except Exception as e:
                self.logger.error(f"Failed to set SharePoint status: {e}")
            send_error_email(
                error_type="ProcessFileError",
                error_message="File has no name",
                error_details={"function_name": "process_pdf_file", "file_id": id, "error": "Filename is None or empty"},
                doc_id=doc_id
            )
            return

        try:
            # XML Entry: Processing started
            process_start_xml = create_xml_entry(
                action="ProcessingStarted",
                message=f"Starting processing for file: {filename}",
                details={"filename": filename, "file_id": id}
            )

            # Step 1: Download PDF
            pdf_bytes, initial_xml, _ = self.download_and_analyze_pdf(filename, doc_id)

            combined_initial_xml = process_start_xml + "\n" + initial_xml

            self.sp_client.upsert_list_item(
                doc_id=doc_id,
                filename=filename,
                xml=combined_initial_xml,
            )

            # Step 2: Upload single page to Base64.ai
            final_status = self.upload_page_to_base64(doc_id, filename, pdf_bytes)

            process_complete_xml = create_xml_entry(
                action="Processing status",
                message=f"Processing status for {filename}",
                details={"doc_id": doc_id, "filename": filename, "final_status": final_status}
            )
            self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, processing_status=final_status, xml=process_complete_xml)

            self.logger.info(f"Successfully processed {filename} with status: {final_status}")
        except Exception as e:
            error_xml = create_xml_entry(
                action="ProcessFileError",
                message=f"Error processing file {filename}",
                details={"doc_id": doc_id, "filename": filename, "error": str(e), "error_type": type(e).__name__}
            )
            try:
                self.sp_client.upsert_list_item(doc_id=doc_id, filename=filename, processing_status="Failed", xml=error_xml)
            except:
                pass
            send_error_email(
                error_type="ProcessFileError",
                error_message=f"Error processing file {filename}",
                error_details={"function_name": "process_pdf_file", "doc_id": doc_id, "filename": filename, "error": str(e), "error_type": type(e).__name__},
                filename=filename,
                doc_id=doc_id,
                traceback_str=traceback.format_exc(),
                send_to_business=True
            )
            self.logger.error(f"Error processing {filename}: {e}")
            raise
    
    def run(self):
        """
        Main processing loop.
        
        Flow:
        1. Process approved documents (postprocessing)
        2. Watch for new files in SharePoint
        3. Process new files (upload to Base64.ai)
        4. Repeat
        """
        connection_retry_count = 0
        max_connection_retries = 3
        postprocessor = PostProcessor(client=self.sp_client, config={'sharepoint': self.sharepoint_config})
        
        while True:
            try:
                # Ensure internet is available before starting this iteration
                wait_for_internet(check_interval=10, logger=self.logger)

                # # Step 1: Process any approved documents first
                self.logger.info("Checking for approved documents to post-process...")
                try:
                    postprocessor.process_approved_documents()
                except Exception as postprocess_error:
                    self.logger.error(f"Error in postprocessing: {postprocess_error}")
                    # Continue to file watching even if postprocessing fails
                
                # # Step 2: Watch for new files in SharePoint
                self.logger.info(f"Watching SharePoint folder: {self.sharepoint_config.input_folder_path}...")

                
                # All SharePoint connection operations - catch connection errors in one place
                try:
                    drive_id = self.sp_client.get_drive_id()
                    folder_id = self.sp_client.get_folder_id(drive_id, self.sharepoint_config.input_folder_path)
                    delta_link = load_delta_state()
                    response = self.sp_client.get_delta(drive_id, folder_id, delta_link)
                    
                    # Reset retry counter on successful connection
                    connection_retry_count = 0
                    
                except Exception as e:
                    connection_retry_count += 1
                    self.logger.warning(f"SharePoint connection failed (attempt {connection_retry_count}/{max_connection_retries}): {e}")
                    # Wait for internet to come back before retrying (in case connection was lost)
                    wait_for_internet(check_interval=10, logger=self.logger)
                    # Only send email after all retries are exhausted
                    if connection_retry_count >= max_connection_retries:
                        self.logger.error(f"SharePoint connection failed after {max_connection_retries} attempts. Exiting...")
                        send_error_email(
                            error_type="SharePointConnectionError",
                            error_message=f"Failed to connect to SharePoint after {max_connection_retries} attempts: {str(e)}",
                            error_details={
                                "function_name": "run", 
                                "error": str(e), 
                                "error_type": type(e).__name__,
                                "retry_count": connection_retry_count
                            },
                            traceback_str=traceback.format_exc()
                        )
                        break  # Exit the loop after max retries
                    else:
                        # Wait before retrying (only if not the last attempt)
                        self.logger.info(f"Waiting 60 seconds before retry {connection_retry_count + 1}/{max_connection_retries}...")
                        time.sleep(60)
                        continue
                # Preproess
                completed_lists = list_srmc_bot_completed_lists()
                for item in response.get("value", []):
                    if "file" not in item or "deleted" in item:
                        continue
                    file_id = item["id"]
                    filename = item["name"]
                    if not filename.lower().endswith(".pdf"):
                        continue
                    
                    # Skip if file exists in current list or in completed list
                    record = self.sp_client.find_list_item_by_fileid(file_id, self.sp_client.list_id)
                    if record:
                        self.logger.info(f"File {filename} already exists in current list - skipping")
                        continue

                    found_in_completed = False
                    for list_entry in completed_lists:
                        record_completed = self.sp_client.find_list_item_by_fileid(file_id, list_entry["list_id"])
                        if record_completed:
                            self.logger.info(f"File {filename} already exists in completed list {list_entry.get('list_name', '')} - skipping")
                            found_in_completed = True
                            break
                    if found_in_completed:
                        continue

                    # if self.sp_client.completed_list_id:
                    #     record_completed = self.sp_client.find_list_item_by_fileid(file_id, self.sp_client.completed_list_id)
                    #     if record_completed:
                    #         self.logger.info(f"File {filename} already exists in completed list - skipping")
                    #         continue

                    # Extract actual input folder path from the delta item's parentReference
                    parent_path = item.get("parentReference", {}).get("path", "")
                    # parentReference.path is like "/drive/root:/test" or "/drive/root:/test/subfolder"
                    if ":" in parent_path:
                        input_path = parent_path.split(":", 1)[1].strip("/")
                    else:
                        input_path = self.sharepoint_config.input_folder_path

                    detected_file_xml = create_xml_entry(
                        action="DetectedFile",
                        message=f"Detected file: {filename}",
                        details={"filename": filename, "file_id": file_id}
                    )
                    
                    self.sp_client.upsert_list_item(
                        doc_id=file_id, filename=filename,
                        processing_status="New", xml=detected_file_xml,
                        inputfolderpath=input_path,
                    )

                    # Process same item from Delta (download + send to Base64)
                    try:
                        self.process_pdf_file(item)
                    except Exception as e:
                        # Copy file to exception folder with date-based subfolder
                        try:
                            # Create date-based exception folder path (e.g., "exceptions/2026-02-13")
                            date_folder = datetime.now().strftime("%Y-%m-%d")
                            exception_base_path = getattr(self.sharepoint_config, 'exception_folder_path', 'exceptions')
                            exception_folder_path = f"{exception_base_path}/{date_folder}"
                            
                            # Ensure the exception folder exists
                            self.sp_client.ensure_folder(exception_folder_path)
                            
                            # Get destination folder ID
                            exception_folder_id = self.sp_client.get_folder_id(drive_id, exception_folder_path)
                            
                            # Copy file to exception folder (async operation)
                            copy_success = self.sp_client.copy_file(
                                drive_id=drive_id,
                                source_file_id=file_id,
                                destination_folder_id=exception_folder_id,
                                new_name=filename,  # Keep original filename
                                wait_for_completion=False  # Async copy, don't wait
                            )
                            
                            if copy_success:
                                self.logger.info(f"Copied {filename} to exception folder: {exception_folder_path}")
                            else:
                                self.logger.warning(f"Failed to copy {filename} to exception folder")
                        except Exception as copy_ex:
                            self.logger.warning(f"Failed to copy {filename} to exception folder: {copy_ex}")
                        
                        self.logger.error(f"Error processing {filename}: {e}")

                if "@odata.deltaLink" in response:
                    save_delta_state(response["@odata.deltaLink"])

                if "--once" in sys.argv:
                    self.logger.info("--once flag detected: exiting after single run")
                    return

                time.sleep(30)
            except Exception as e:
                # Catch any other unexpected errors in the main loop (e.g. network loss mid-execution)
                self.logger.error(f"Unexpected error in main processing loop: {e}")
                wait_for_internet(check_interval=10, logger=self.logger)
                send_error_email(
                    error_type="MainLoopError",
                    error_message=f"Unexpected error in main processing loop: {str(e)}",
                    error_details={"function_name": "run", "error": str(e), "error_type": type(e).__name__},
                    traceback_str=traceback.format_exc()                
                    )
                self.logger.info("Waiting 60 seconds before retrying...")
                time.sleep(60)


# -----------------------------
# Main entry point
# -----------------------------
def main():
    """Main entry point. The run() method handles all error recovery internally."""
    logger = get_logger('main')
    # Wait for internet before any network use (config validation, SharePoint, etc.)
    wait_for_internet(check_interval=10, logger=logger)
    processor = PDFProcessor()
    processor.run()  # This will run indefinitely with error recovery

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
                # Catch any other unexpected errors in the main loop
        logger = get_logger('main')
        logger.error(f"Unexpected error in main processing loop: {e}")
        send_error_email(
                    error_type="MainLoopError",
                    error_message=f"Unexpected error in main processing loop: {str(e)}",
                    error_details={"function_name": "run", "error": str(e), "error_type": type(e).__name__},
                    traceback_str=traceback.format_exc()                
                    )