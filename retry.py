import logging
import os
import traceback
from sharepoint_utils import SharePointClient, create_xml_entry
from config.config import get_config
from config.logging_config import setup_logging, get_logger
from mailer import send_error_email
from main import PDFProcessor
from archive_list_utils import get_or_create_active_completed_list

# Only fetch error records with retry count <= this
MAX_RETRY_COUNT_IN_LIST = 3
# Status value in SharePoint for failed/error items
ERROR_PROCESSING_STATUS = "Failed"


def _move_exhausted_to_completed(
    sp_client: SharePointClient,
    record: dict,
    logger: logging.Logger,
) -> None:
    """
    Move a record that has exhausted all retries to the active completed list.
    Saves to completed list with processingstatus=Failed then deletes from main list.
    """
    doc_id = record.get("id", "")
    filename = record.get("filename", "")
    retry_count = record.get("retrycount", MAX_RETRY_COUNT_IN_LIST)
    if not doc_id:
        logger.warning("Cannot move exhausted record - missing id: %s", record)
        return

    exhausted_xml = create_xml_entry(
        action="RetryExhausted",
        message=f"Max retries ({MAX_RETRY_COUNT_IN_LIST}) exhausted for {filename}. Moving to completed list as Failed.",
        details={
            "filename": filename,
            "file_id": doc_id,
            "retry_count": retry_count,
        },
    )
    try:
        saved = sp_client.save_record_to_completed_list(
            fileid=doc_id,
            processing_status="Failed",
            xml=exhausted_xml,
            errormessage=f"Permanently failed after {MAX_RETRY_COUNT_IN_LIST} retry attempts.",
        )
        if saved:
            sp_client.delete_record_from_list(fileid=doc_id)
            logger.info(
                "Moved exhausted record %s (%s) to completed list and removed from main list",
                filename, doc_id,
            )
        else:
            logger.error("Failed to save exhausted record %s to completed list", filename)
    except Exception as e:
        logger.error("Error moving exhausted record %s to completed list: %s", filename, e)


def main():
    """
    Retry failed records (retrycount <= MAX_RETRY_COUNT_IN_LIST).
    After each attempt increments retrycount.
    When retrycount exceeds MAX_RETRY_COUNT_IN_LIST, moves the record to the
    active completed list as permanently Failed and removes it from the main list.
    """
    try:
        cfg = get_config()
        logging_config = cfg.get("logging")
        if logging_config:
            log_level = getattr(logging_config, "level", "INFO")
            log_file = getattr(logging_config, "file_path", "sharepoint_ocr_pipeline.log")
            log_dir = os.path.dirname(log_file) if os.path.dirname(log_file) else "logs"
            max_file_size_mb = getattr(logging_config, "max_file_size_mb", 50)
            backup_count = getattr(logging_config, "backup_count", 5)
            setup_logging(
                log_level=log_level,
                log_dir=log_dir,
                max_file_size=max_file_size_mb * 1024 * 1024,
                backup_count=backup_count,
            )
        else:
            setup_logging()
    except Exception as e:
        logging.warning("Failed to load logging config, using defaults: %s", e)
        setup_logging()

    logger = get_logger("retry")
    logger.info(
        "Starting error retry run (status=%s, max_retry_count<=%s)",
        ERROR_PROCESSING_STATUS, MAX_RETRY_COUNT_IN_LIST,
    )

    try:
        pdfprocessor = PDFProcessor()
        cfg = get_config()
        sharepoint_config = cfg["sharepoint"]

        # Resolve active completed list at runtime (same as main.py and postprocess.py)
        active_completed_list_id = get_or_create_active_completed_list() or ""

        sp_client = SharePointClient(
            tenant_id=sharepoint_config.tenant_id,
            client_id=sharepoint_config.client_id,
            client_secret=sharepoint_config.client_secret,
            site_id=sharepoint_config.site_id,
            list_id=sharepoint_config.list_id,
            completed_list_id=active_completed_list_id,
        )

        # Step 1: Fetch records still within retry budget
        error_records = sp_client.get_error_records(
            list_id=sp_client.list_id,
            max_retry_count=MAX_RETRY_COUNT_IN_LIST,
            processing_status=ERROR_PROCESSING_STATUS,
        )
        logger.info(
            "Found %s error record(s) with retry count <= %s",
            len(error_records), MAX_RETRY_COUNT_IN_LIST,
        )

        for record in error_records:
            rec = {
                "name": record.get("filename"),
                "id": record.get("id"),
            }
            if not rec["name"] or not rec["id"]:
                logger.warning("Skipping record with missing name/id: %s", record)
                continue

            current_retry_count = record.get("retrycount")
            try:
                current_retry_count = int(current_retry_count) if current_retry_count is not None else 0
            except (TypeError, ValueError):
                current_retry_count = 0

            new_retry_count = current_retry_count + 1

            # Attempt reprocessing
            try:
                pdfprocessor.process_pdf_file(file=rec)
                logger.info("Retry attempt completed for: %s", rec["name"])
            except Exception as e:
                logger.warning(
                    "Processing failed for %s: %s (retry count will still be updated)",
                    rec["name"], e,
                )
                try:
                    send_error_email(
                        error_type="ErrorRetryProcessFailed",
                        error_message=f"Retry processing failed for {rec['name']}: {e}",
                        error_details={
                            "function_name": "retry.main",
                            "filename": rec["name"],
                            "file_id": rec["id"],
                            "error": str(e),
                            "error_type": type(e).__name__,
                            "retry_count": current_retry_count,
                        },
                        filename=rec["name"],
                        doc_id=rec["id"],
                        traceback_str=traceback.format_exc(),
                    )
                except Exception as mail_err:
                    logger.warning("Failed to send error email: %s", mail_err)

            # After attempt: check if retries are exhausted
            if new_retry_count > MAX_RETRY_COUNT_IN_LIST:
                logger.info(
                    "Retry count %s > %s for %s — moving to completed list as permanently Failed",
                    new_retry_count, MAX_RETRY_COUNT_IN_LIST, rec["name"],
                )
                _move_exhausted_to_completed(sp_client, record, logger)
                continue

            # Still within budget: update retrycount in main list
            try:
                retry_xml = create_xml_entry(
                    action="RetryAttempt",
                    message=f"Retry attempt for {rec['name']}; retry count updated to {new_retry_count}",
                    details={
                        "filename": rec["name"],
                        "file_id": rec["id"],
                        "previous_retry_count": current_retry_count,
                        "new_retry_count": new_retry_count,
                    },
                )
                sp_client.upsert_list_item(
                    doc_id=rec["id"],
                    filename=rec["name"],
                    retrycount=new_retry_count,
                    xml=retry_xml,
                )
                logger.info("Updated retry count to %s for %s", new_retry_count, rec["name"])
            except Exception as e:
                logger.error("Failed to update list item for %s: %s", rec["name"], e, exc_info=True)
                try:
                    send_error_email(
                        error_type="ErrorRetryUpdateFailed",
                        error_message=f"Failed to update retry count for {rec['name']}: {e}",
                        error_details={
                            "function_name": "retry.main",
                            "filename": rec["name"],
                            "file_id": rec["id"],
                            "error": str(e),
                            "error_type": type(e).__name__,
                        },
                        filename=rec["name"],
                        doc_id=rec["id"],
                        traceback_str=traceback.format_exc(),
                    )
                except Exception as mail_err:
                    logger.warning("Failed to send error email: %s", mail_err)

        logger.info("Error retry run finished")

    except Exception as e:
        logger.exception("Error retry run failed: %s", e)
        try:
            send_error_email(
                error_type="ErrorRetryRunFailed",
                error_message=f"Error retry run failed: {e}",
                error_details={
                    "function_name": "retry.main",
                    "error": str(e),
                    "error_type": type(e).__name__,
                },
                traceback_str=traceback.format_exc(),
            )
        except Exception as mail_err:
            logger.warning("Failed to send error email: %s", mail_err)
        raise


if __name__ == "__main__":
    main()