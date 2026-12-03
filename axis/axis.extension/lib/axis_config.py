# -*- coding: utf-8 -*-
"""Machine configuration and roaming user settings helpers for Axis.

Compatible with IronPython 2.7 (pyRevit) and CPython 3.
"""

import io
import json
import os
import uuid

SCHEMA_VERSION = "1.0"
VENDOR_FOLDER = "Pascall-Watson"
TOOL_FOLDER = "Axis"
CONFIG_ENV_VAR = "PW_AXIS_CONFIG"
LOG_DIR_ENV_VAR = "PW_AXIS_LOG_DIR"
HOME_ENV_VAR = "PW_AXIS_HOME"
MACHINE_CONFIG_FILENAME = "config.json"
USER_SETTINGS_FILENAME = "settings.json"


def _read_env_path(name, environ=None):
    env = os.environ if environ is None else environ
    raw = env.get(name)
    if not raw:
        return None
    cleaned = str(raw).strip().strip('"')
    if not cleaned:
        return None
    return os.path.expandvars(cleaned)


def get_program_data_root(environ=None):
    env = os.environ if environ is None else environ
    base = env.get("PROGRAMDATA") or env.get("ALLUSERSPROFILE") or r"C:\ProgramData"
    return os.path.join(base, VENDOR_FOLDER, TOOL_FOLDER)


def get_roaming_user_root(environ=None):
    env = os.environ if environ is None else environ
    base = env.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, VENDOR_FOLDER, TOOL_FOLDER)


def get_local_user_root(environ=None):
    env = os.environ if environ is None else environ
    base = env.get("LOCALAPPDATA") or env.get("USERPROFILE") or os.path.expanduser("~")
    return os.path.join(base, VENDOR_FOLDER, TOOL_FOLDER)


def get_machine_config_path(environ=None):
    override = _read_env_path(CONFIG_ENV_VAR, environ=environ)
    if override:
        return override
    return os.path.join(get_program_data_root(environ=environ), MACHINE_CONFIG_FILENAME)


def get_user_settings_path(environ=None):
    return os.path.join(get_roaming_user_root(environ=environ), USER_SETTINGS_FILENAME)


def _read_json_dict(file_path):
    if not file_path or not os.path.isfile(file_path):
        return None
    with io.open(file_path, "r", encoding="utf-8-sig") as stream:
        data = json.load(stream)
    if isinstance(data, dict):
        return data
    return None


def _move_file_ex_replace(temp_path, target_path):
    import ctypes
    from ctypes import wintypes

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.MoveFileExW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD]
    kernel32.MoveFileExW.restype = wintypes.BOOL

    movefile_replace_existing = 0x1
    movefile_write_through = 0x8
    if not kernel32.MoveFileExW(
        temp_path, target_path, movefile_replace_existing | movefile_write_through
    ):
        raise ctypes.WinError(ctypes.get_last_error())


def _atomic_replace(temp_path, target_path):
    if hasattr(os, "replace"):
        os.replace(temp_path, target_path)
        return

    if os.path.exists(target_path):
        try:
            from System.IO import File as DotNetFile
        except ImportError:
            DotNetFile = None

        if DotNetFile is not None:
            # Propagate failures without deleting target_path so existing settings stay intact.
            DotNetFile.Replace(temp_path, target_path, None, True)
            return

        _move_file_ex_replace(temp_path, target_path)
        return

    os.rename(temp_path, target_path)


def write_json_atomic(file_path, payload):
    """Write a JSON object atomically as UTF-8 without BOM, ensuring schemaVersion."""
    if not isinstance(payload, dict):
        raise ValueError("payload must be a dictionary")

    data = dict(payload)
    if not data.get("schemaVersion"):
        data["schemaVersion"] = SCHEMA_VERSION

    parent = os.path.dirname(file_path)
    if parent and not os.path.isdir(parent):
        os.makedirs(parent)

    temp_path = "{0}.{1}.tmp".format(file_path, uuid.uuid4().hex)
    serialized = json.dumps(data, indent=2, sort_keys=True) + "\n"
    try:
        with io.open(temp_path, "w", encoding="utf-8", newline="\n") as stream:
            try:
                stream.write(serialized)
            except TypeError:
                stream.write(serialized.decode("utf-8"))
        _atomic_replace(temp_path, file_path)
    except Exception:
        try:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        except Exception:
            pass
        raise

    return file_path


def _resolve_configured_path(raw_value, base_dir):
    if not raw_value:
        return None
    expanded = os.path.expandvars(str(raw_value).strip().strip('"'))
    if not expanded:
        return None
    if os.path.isabs(expanded) or not base_dir:
        return os.path.abspath(expanded)
    return os.path.abspath(os.path.join(base_dir, expanded))


def load_machine_config(config_path=None, environ=None):
    """Load machine config from PW_AXIS_CONFIG or ProgramData\\Pascall-Watson\\Axis\\config.json."""
    resolved = config_path or get_machine_config_path(environ=environ)
    result = {"schemaVersion": SCHEMA_VERSION, "_sourcePath": resolved, "_loaded": False}
    try:
        data = _read_json_dict(resolved)
    except Exception:
        return result

    if data is None:
        return result

    merged = dict(data)
    if not merged.get("schemaVersion"):
        merged["schemaVersion"] = SCHEMA_VERSION

    base_dir = os.path.dirname(resolved)
    for key in ("parametersSettingsPath", "logDirectory"):
        if merged.get(key):
            merged[key] = _resolve_configured_path(merged[key], base_dir)

    merged["_sourcePath"] = resolved
    merged["_loaded"] = True
    return merged


def load_user_settings(settings_path=None, environ=None):
    """Load roaming user settings from %APPDATA%\\Pascall-Watson\\Axis\\settings.json."""
    resolved = settings_path or get_user_settings_path(environ=environ)
    try:
        data = _read_json_dict(resolved)
    except Exception:
        data = None

    if data is None:
        return {"schemaVersion": SCHEMA_VERSION}

    merged = dict(data)
    if not merged.get("schemaVersion"):
        merged["schemaVersion"] = SCHEMA_VERSION
    return merged


def save_user_settings(updates, settings_path=None, environ=None):
    """Merge updates into user settings.json atomically, preserving unrecognised keys."""
    resolved = settings_path or get_user_settings_path(environ=environ)
    existing = {}
    try:
        loaded = _read_json_dict(resolved)
        if loaded is not None:
            existing = dict(loaded)
    except Exception:
        existing = {}

    if updates:
        for key, value in updates.items():
            if value is not None:
                existing[key] = value

    if not existing.get("schemaVersion"):
        existing["schemaVersion"] = SCHEMA_VERSION

    return write_json_atomic(resolved, existing)
