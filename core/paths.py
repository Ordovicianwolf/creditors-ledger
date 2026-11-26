"""Where the tool keeps its files.

Portable rule: data sits in a 'data' folder beside the app (or the .exe), so the whole
folder can live on a USB stick or be copied to another PC. Bundled read-only files
(default config) come from the PyInstaller temp dir when frozen.
"""
import os
import sys
from pathlib import Path


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def bundle_dir() -> Path:
    return Path(getattr(sys, "_MEIPASS", app_dir()))


def data_dir(app_name: str) -> Path:
    override = os.environ.get("TOOL_DATA_DIR")
    d = Path(override) if override else app_dir() / "data"
    try:
        d.mkdir(parents=True, exist_ok=True)
        (d / ".w").write_text("x"); (d / ".w").unlink()
    except OSError:  # e.g. exe placed in Program Files: fall back to the user profile
        d = Path(os.environ.get("APPDATA", Path.home())) / app_name
        d.mkdir(parents=True, exist_ok=True)
    return d


def config_file(name: str) -> Path:
    """User-editable copy beside the app wins; otherwise the bundled default."""
    local = app_dir() / "config" / name
    return local if local.exists() else bundle_dir() / "config" / name
