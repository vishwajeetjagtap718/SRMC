# logging_config.py
import logging
import os
from logging.handlers import RotatingFileHandler
from typing import Optional

def setup_logging(log_level: str = 'INFO',
                 log_dir: str = 'logs',
                 log_filename: str = 'srmc_ocr_bot.log',
                 max_file_size: int = 100*1024*1024,  # 100MB
                 backup_count: int = 10) -> logging.Logger:
    """
    Setup centralized logging configuration - Single file with rotation.

    Args:
        log_level: Logging level (DEBUG, INFO, WARNING, ERROR, CRITICAL)
        log_dir: Directory to store log files
        log_filename: Log file name (e.g. from config LOG_FILE)
        max_file_size: Maximum size per log file in bytes
        backup_count: Number of backup files to keep

    Returns:
        Configured logger instance
    """
    os.makedirs(log_dir, exist_ok=True)
    log_file_path = os.path.join(log_dir, log_filename or 'srmc_ocr_bot.log')

    app_logger = logging.getLogger('SRMC_OCR_Bot')
    app_logger.setLevel(getattr(logging, log_level.upper()))
    app_logger.handlers.clear()

    file_handler = RotatingFileHandler(
        log_file_path,
        maxBytes=max_file_size,
        backupCount=backup_count
    )
    
    # Console handler (for development)
    console_handler = logging.StreamHandler()
    
    # Create formatter
    formatter = logging.Formatter(
        '%(asctime)s - %(name)s - %(levelname)s - %(funcName)s:%(lineno)d - %(message)s'
    )
    
    # Apply formatter to both handlers
    file_handler.setFormatter(formatter)
    console_handler.setFormatter(formatter)
    
    # Add handlers to logger
    app_logger.addHandler(file_handler)
    app_logger.addHandler(console_handler)
    
    # Suppress noisy third-party loggers
    logging.getLogger("httpx").setLevel(logging.WARNING)
    logging.getLogger("httpcore").setLevel(logging.WARNING)
    # logging.getLogger("llama_cloud_services").setLevel(logging.WARNING)
    logging.getLogger("fitz").setLevel(logging.ERROR)
    logging.getLogger("PIL").setLevel(logging.WARNING)
    
    return app_logger

def get_logger(name: str) -> logging.Logger:
    """Get a child logger for specific modules"""
    return logging.getLogger(f'SRMC_OCR_Bot.{name}')
