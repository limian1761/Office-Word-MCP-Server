"""
Low-level COM management for Word Document MCP Server.
Handles Word application lifecycle, cache clearing, and instance validation.
"""

import logging
import os
import shutil
import traceback
import time
from typing import Optional

import pythoncom
from win32com.client.dynamic import CDispatch

# Configure logger
logger = logging.getLogger(__name__)

class COMManager:
    """
    Handles low-level COM operations to offload responsibility from AppContext.
    """
    
    @staticmethod
    def clear_com_cache() -> bool:
        """Clear win32com cache to resolve CLSIDToPackageMap errors"""
        try:
            import win32com
            gen_path = os.path.join(win32com.__gen_path__, "win32com", "gen_py")
            logger.info(f"Checking win32com cache at: {gen_path}")

            if os.path.exists(gen_path):
                logger.info(f"Clearing win32com cache at: {gen_path}")
                shutil.rmtree(gen_path)
                logger.info("Cleared win32com cache successfully")
                return True
            else:
                logger.warning(f"win32com cache directory not found: {gen_path}")
                temp_gen_path = os.path.join(os.environ.get("TEMP", "C:\\temp"), "gen_py")
                if os.path.exists(temp_gen_path):
                    logger.info(f"Clearing win32com cache at temp location: {temp_gen_path}")
                    shutil.rmtree(temp_gen_path)
                    logger.info("Cleared win32com cache from temp location successfully")
                    return True
                return False
        except Exception as e:
            logger.error(f"Failed to clear win32com cache: {e}")
            return False

    @staticmethod
    def validate_word_app(word_app: CDispatch) -> bool:
        """Validate that the Word application instance is still functional."""
        if not word_app:
            return False
        try:
            app_version = word_app.Version
            logger.debug(f"Word application validation successful, version: {app_version}")
            return True
        except Exception as e:
            logger.warning(f"Word application validation failed: {e}")
            return False

    @classmethod
    def get_word_app(cls, create_if_needed: bool = True) -> Optional[CDispatch]:
        """
        Get the Word application instance, optionally creating it if needed.
        """
        # Note: AppContext should handle caching of the word_app instance.
        # This manager focus on the creation logic.
        
        for attempt in range(3):
            try:
                logger.info(f"Attempt {attempt+1}/3 to create Word Application instance...")
                
                # Try standard Dispatch
                word_app = cls._create_with_dispatch()
                if word_app: return word_app
                
                # Retry after cache clear
                if attempt == 0:
                    cls.clear_com_cache()
                    word_app = cls._create_with_dispatch(reload_module=True)
                    if word_app: return word_app
                
                # Try DispatchEx
                word_app = cls._create_with_dispatchex()
                if word_app: return word_app
                
                # Try early binding
                word_app = cls._create_with_early_binding()
                if word_app: return word_app
                
                if attempt < 2:
                    time.sleep(1.5 ** attempt)
            except Exception as e:
                logger.error(f"Unexpected error during attempt {attempt+1}: {e}")
                
        return None

    @staticmethod
    def _create_with_dispatch(reload_module: bool = False) -> Optional[CDispatch]:
        try:
            import win32com.client
            if reload_module:
                import importlib
                importlib.reload(win32com.client)
            return win32com.client.Dispatch("Word.Application")
        except Exception:
            return None

    @staticmethod
    def _create_with_dispatchex() -> Optional[CDispatch]:
        try:
            import win32com.client
            return win32com.client.DispatchEx("Word.Application")
        except Exception:
            return None

    @staticmethod
    def _create_with_early_binding() -> Optional[CDispatch]:
        try:
            import win32com.client.gencache
            win32com.client.gencache.EnsureModule('{00020905-0000-0000-C000-000000000046}', 0, 8, 7)
            return win32com.client.gencache.Dispatch("Word.Application")
        except Exception:
            return None

