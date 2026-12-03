"""應用程式檔案記錄器。"""
import logging
from contextlib import contextmanager
from datetime import datetime
from threading import RLock
from config_manager import get_app_dir

_lock = RLock()


def get_logger() -> logging.Logger:
    """建立每日 UTF-8 log，避免重複掛載 handler。"""
    logger = logging.getLogger("ExcelTransformTool")
    with _lock:
        if not logger.handlers:
            folder = get_app_dir() / "logs"
            folder.mkdir(parents=True, exist_ok=True)
            handler = logging.FileHandler(folder / f"{datetime.now():%Y%m%d}.log", encoding="utf-8")
            handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
            logger.addHandler(handler)
            logger.setLevel(logging.INFO)
    return logger


@contextmanager
def self_check_logging():
    """釋放本次檢查開啟的日誌，保留應用程式已掛載的 handler。"""
    with _lock:
        logger = logging.getLogger("ExcelTransformTool")
        initialized = bool(logger.handlers)
        get_logger()
        owned_handler = None if initialized else logger.handlers[0]
        try:
            yield logger
        finally:
            if owned_handler is not None:
                logger.removeHandler(owned_handler)
                try:
                    owned_handler.flush()
                finally:
                    owned_handler.close()
