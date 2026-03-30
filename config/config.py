#!/usr/bin/env python3
"""
Configuration Management for Azure Hospital Bot Pipeline
=======================================================

Centralized configuration management with validation and defaults.
"""

import os
from typing import Dict, Any, Optional
from dataclasses import dataclass
import logging
from dotenv import load_dotenv
_config: Optional[Dict[str, Any]] = None

@dataclass
class SharePointConfig:
    """SharePoint configuration using Microsoft Graph API"""
    tenant_id: str
    client_id: str
    client_secret: str
    site_id: str
    input_folder_path: str
    invalid_folder_path: str
    output_folder_path: str
    list_id: str = ""
    completed_list_id: str = ""
    site_url: str = ""
    retry_count: int = 3
    retry_delay: int = 2
    archive_threshold: int = 4000  # Create new archive list when completed list exceeds this 

@dataclass
class LoggingConfig:
    """Logging configuration"""
    level: str = "INFO"
    file_path: str = "srmc_ocr_bot.log"
    max_file_size_mb: int = 50
    backup_count: int = 5


def load_env_config() -> Dict[str, Any]:
    """Load configuration from environment variables"""
    
    # Load environment file if it exists (look in project root)
    project_root = os.path.dirname(os.path.dirname(__file__))
    env_file = os.path.join(project_root, '.env')
    if os.path.exists(env_file):
        
        load_dotenv(env_file)
    
    config = {
        # SharePoint Configuration
        'sharepoint': SharePointConfig(
            tenant_id=os.getenv('SHAREPOINT_TENANT_ID', ''),
            client_id=os.getenv('SHAREPOINT_CLIENT_ID', ''),
            client_secret=os.getenv('SHAREPOINT_CLIENT_SECRET', ''),
            site_id=os.getenv('SHAREPOINT_SITE_ID', ''),
            completed_list_id=os.getenv('SHAREPOINT_COMPLETED_LIST_ID', ''),
            input_folder_path=os.getenv('SHAREPOINT_INPUT_FOLDER', '/input'),
            invalid_folder_path=os.getenv('SHAREPOINT_INVALID_FOLDER', '/invalid'),
            output_folder_path=os.getenv('SHAREPOINT_OUTPUT_FOLDER', '/output'),
            site_url=os.getenv('SHAREPOINT_SITE_URL', ''),
            list_id=os.getenv('SHAREPOINT_LIST_ID', ''),
            retry_count=int(os.getenv('SHAREPOINT_RETRY_COUNT', '3')),
            retry_delay=int(os.getenv('SHAREPOINT_RETRY_DELAY', '2')),
            archive_threshold=int(os.getenv('ARCHIVE_THRESHOLD', '4000')),
        ),
        
        # Logging Configuration
        'logging': LoggingConfig(
            level=os.getenv('LOG_LEVEL', 'INFO'),
            file_path=os.getenv('LOG_FILE', 'srmc_ocr_bot.log'),
            max_file_size_mb=int(os.getenv('LOG_MAX_SIZE_MB', '50')),
            backup_count=int(os.getenv('LOG_BACKUP_COUNT', '5')),
        ),
        # Time of day (HH:MM, 24h) to run error retry (e.g. "18:00" for 6 PM). Empty = disabled.
        'error_retry_time': (os.getenv('ERROR_RETRY_TIME', '18:00') or '').strip(),
    }
    
    return config


def validate_config(config: Dict[str, Any]) -> tuple[bool, list[str]]:
    """
    Validate configuration and return (is_valid, error_list)
    
    Returns:
        tuple: (True, []) if valid, (False, [error_messages]) if invalid
    """
    
    errors = []
    warnings = []
    
    # Validate SharePoint configuration
    sharepoint_config = config['sharepoint']
    if not sharepoint_config.tenant_id:
        errors.append("SHAREPOINT_TENANT_ID is required")
    if not sharepoint_config.client_id:
        errors.append("SHAREPOINT_CLIENT_ID is required")
    if not sharepoint_config.client_secret:
        errors.append("SHAREPOINT_CLIENT_SECRET is required")
    if not sharepoint_config.site_id:
        errors.append("SHAREPOINT_SITE_ID is required")
    if not (sharepoint_config.input_folder_path or "").strip():
        errors.append("SHAREPOINT_INPUT_FOLDER is required")
    if not (sharepoint_config.output_folder_path or "").strip():
        errors.append("SHAREPOINT_OUTPUT_FOLDER is required")
    if not (sharepoint_config.invalid_folder_path or "").strip():
        errors.append("SHAREPOINT_INVALID_FOLDER is required")
    if not (sharepoint_config.list_id or "").strip():
        errors.append("SHAREPOINT_LIST_ID is required")

    # SHAREPOINT_COMPLETED_LIST_ID is optional - resolved at runtime via get_or_create_active_completed_list()

    # Validate numeric SharePoint settings
    if not isinstance(sharepoint_config.retry_count, int) or sharepoint_config.retry_count < 1:
        errors.append("SHAREPOINT_RETRY_COUNT must be a positive integer (>= 1)")
    elif sharepoint_config.retry_count > 20:
        warnings.append("SHAREPOINT_RETRY_COUNT exceeds 20; consider reducing for faster failure detection")

    if not isinstance(sharepoint_config.retry_delay, int) or sharepoint_config.retry_delay < 0:
        errors.append("SHAREPOINT_RETRY_DELAY must be a non-negative integer (seconds)")
    elif sharepoint_config.retry_delay > 60:
        warnings.append("SHAREPOINT_RETRY_DELAY exceeds 60 seconds; retries may be slow")

    archive_threshold = sharepoint_config.archive_threshold
    if not isinstance(archive_threshold, int) or archive_threshold <= 0:
        errors.append("ARCHIVE_THRESHOLD must be a positive integer")
    elif archive_threshold > 5000:
        warnings.append("ARCHIVE_THRESHOLD exceeds 5000; SharePoint list view threshold may cause issues")

    # Validate numeric Logging settings
    logging_config = config['logging']
    if not isinstance(logging_config.max_file_size_mb, int) or logging_config.max_file_size_mb < 1:
        errors.append("LOG_MAX_SIZE_MB must be a positive integer (>= 1)")
    elif logging_config.max_file_size_mb > 1000:
        warnings.append("LOG_MAX_SIZE_MB exceeds 1000; consider a smaller value for log rotation")

    if not isinstance(logging_config.backup_count, int) or logging_config.backup_count < 0:
        errors.append("LOG_BACKUP_COUNT must be a non-negative integer")

    # Print all messages
    if errors:
        for error in errors:
            logging.error(f"Configuration error: {error}")
    
    if warnings:
        for warning in warnings:
            logging.warning(f"Configuration warning: {warning}")
    
    return (len(errors) == 0, errors)




def get_config() -> Dict[str, Any]:
    """
    Get validated configuration. Loads from .env and validates once on first call.
    All subsequent calls return the same config without re-validating.
    """
    global _config
    if _config is None:
        config = load_env_config()
        is_valid, errors = validate_config(config)
        if not is_valid:
            error_msg = "\n".join(errors)
            raise ValueError(f"Configuration validation failed:\n{error_msg}")
        _config = config
    return _config


# Configuration constants for easy access
def get_sharepoint_config() -> SharePointConfig:
    """Get SharePoint configuration"""
    return get_config()['sharepoint']


def get_logging_config() -> LoggingConfig:
    """Get logging configuration"""
    return get_config()['logging']


if __name__ == "__main__":
    config = get_config()
    print(config['base64'].api_key)