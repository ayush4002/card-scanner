"""
Settings manager using platformdirs to store preferences in standard OS locations.
Ensures Excel files default to the user's Documents folder.
"""

import os
import json
from pathlib import Path
import platformdirs
from .config import APP_NAME, DEFAULT_EXCEL_FILENAME

class SettingsManager:
    """Manages application settings and user paths."""

    _instance = None

    def __new__(cls):
        if cls._instance is None:
            cls._instance = super(SettingsManager, cls).__new__(cls)
            cls._instance._init_settings()
        return cls._instance

    def _init_settings(self):
        """Initializes configuration directory and default settings."""
        self.config_dir = Path(platformdirs.user_config_dir(APP_NAME, APP_NAME))
        self.config_file = self.config_dir / "settings.json"

        # Ensure directory exists
        try:
            self.config_dir.mkdir(parents=True, exist_ok=True)
        except Exception:
            pass

        # Default document location (User's Documents folder, NEVER Program Files)
        try:
            docs_dir = Path(platformdirs.user_documents_dir())
        except Exception:
            docs_dir = Path.home() / "Documents"

        try:
            docs_dir.mkdir(parents=True, exist_ok=True)
        except Exception:
            pass

        self.default_excel_path = str(docs_dir / DEFAULT_EXCEL_FILENAME)
        self.settings = self._load()

    def _load(self) -> dict:
        """Loads settings from JSON file or returns defaults."""
        defaults = {
            "excel_path": self.default_excel_path,
            "theme": "System",           # System, Dark, Light
            "last_import_dir": "",
            "last_batch_dir": "",
            "auto_open_folder": False
        }

        if self.config_file.is_file():
            try:
                with open(self.config_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    defaults.update(data)
            except Exception:
                pass

        return defaults

    def save(self):
        """Persists current settings to disk."""
        try:
            self.config_dir.mkdir(parents=True, exist_ok=True)
            with open(self.config_file, "w", encoding="utf-8") as f:
                json.dump(self.settings, f, indent=4)
        except Exception:
            pass

    def get_excel_path(self) -> str:
        """Returns the configured or default path to the Excel file."""
        path = self.settings.get("excel_path", "").strip()
        if not path:
            return self.default_excel_path
        return path

    def set_excel_path(self, new_path: str):
        """Updates and persists the target Excel file path."""
        self.settings["excel_path"] = str(Path(new_path).resolve())
        self.save()

    def get(self, key: str, default=None):
        """Retrieves a configuration value."""
        return self.settings.get(key, default)

    def set(self, key: str, value):
        """Updates and saves a configuration key."""
        self.settings[key] = value
        self.save()
