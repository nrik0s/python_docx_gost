"""Paths are relative to the project, regardless of the working directory."""

from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent
TEMPLATES_DIR = PROJECT_DIR / "templates"
BACKUP_DIR = PROJECT_DIR / "templates_backup"
OUTPUT_DIR = PROJECT_DIR / "gost_files"
