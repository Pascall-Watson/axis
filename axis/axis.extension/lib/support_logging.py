# -*- coding: utf-8 -*-
"""Support-oriented structured logging for the pyRevit workflow."""

import datetime
import io
import os
import traceback
import uuid

from axis_config import LOG_DIR_ENV_VAR
from axis_config import get_local_user_root
from axis_config import get_roaming_user_root
from axis_config import load_machine_config

LOG_FILE_NAME = "axis-ui.log"
COMPONENT_NAME = "Axis.UI"
MAX_LOG_BYTES = 5 * 1024 * 1024  # 5 MB
MAX_BACKUP_COUNT = 5
LEGACY_LOG_FILENAMES = ("python-ui.log", "backend.log")

_legacy_notice_emitted = False


def _log_root(environ=None):
    env = os.environ if environ is None else environ
    override = env.get(LOG_DIR_ENV_VAR)
    if override and str(override).strip().strip('"'):
        return os.path.expandvars(str(override).strip().strip('"'))

    machine_config = load_machine_config(environ=env)
    if machine_config.get("logDirectory"):
        return machine_config["logDirectory"]

    return os.path.join(get_local_user_root(environ=env), "Logs")


def ensure_log_directory(environ=None):
    log_root = _log_root(environ=environ)
    if not os.path.isdir(log_root):
        os.makedirs(log_root)
    return log_root


def get_python_log_path(environ=None):
    return os.path.join(ensure_log_directory(environ=environ), LOG_FILE_NAME)


def _format_timestamp(now=None):
    current = datetime.datetime.now() if now is None else now
    return "{0}.{1:03d}".format(
        current.strftime("%Y-%m-%d %H:%M:%S"),
        int(current.microsecond // 1000),
    )


def _escape(value):
    return str(value).replace("\\", "\\\\").replace('"', '\\"').replace("\r", " ").replace("\n", " ")


def _rotate_if_needed(log_path, max_bytes=MAX_LOG_BYTES, backup_count=MAX_BACKUP_COUNT):
    if backup_count <= 0 or max_bytes <= 0:
        return
    if not os.path.exists(log_path):
        return

    try:
        if os.path.getsize(log_path) < max_bytes:
            return
    except OSError:
        return

    try:
        oldest = "{0}.{1}".format(log_path, backup_count)
        if os.path.exists(oldest):
            os.remove(oldest)

        for index in range(backup_count - 1, 0, -1):
            src = "{0}.{1}".format(log_path, index)
            dst = "{0}.{1}".format(log_path, index + 1)
            if os.path.exists(src):
                if os.path.exists(dst):
                    os.remove(dst)
                os.rename(src, dst)

        first_backup = "{0}.1".format(log_path)
        if os.path.exists(first_backup):
            os.remove(first_backup)
        os.rename(log_path, first_backup)
    except OSError:
        # Never fail workflow execution if another process briefly locks a rotated archive.
        pass


def _format_log_line(level, event_name, fields=None, now=None):
    payload = {"event": event_name}
    if fields:
        payload.update(fields)

    ordered_keys = ["event"]
    ordered_keys.extend(sorted([key for key in payload.keys() if key not in ordered_keys]))
    message = " ".join(
        ['{0}="{1}"'.format(key, _escape(payload[key])) for key in ordered_keys if payload.get(key) is not None]
    )
    return "{0} [{1}] [{2}] {3}".format(
        _format_timestamp(now=now),
        str(level).upper(),
        COMPONENT_NAME,
        message,
    )


def _append_line(log_path, line, max_bytes=MAX_LOG_BYTES, backup_count=MAX_BACKUP_COUNT):
    _rotate_if_needed(log_path, max_bytes=max_bytes, backup_count=backup_count)
    text = line + "\n"
    with io.open(log_path, "a", encoding="utf-8", newline="\n") as stream:
        try:
            stream.write(text)
        except TypeError:
            stream.write(text.decode("utf-8"))


def _find_legacy_logs(environ=None):
    legacy_dir = get_roaming_user_root(environ=environ)
    found = []
    for filename in LEGACY_LOG_FILENAMES:
        candidate = os.path.join(legacy_dir, filename)
        if os.path.isfile(candidate):
            found.append(candidate)
    return found


def _emit_legacy_notice_if_needed(log_path, environ=None, max_bytes=MAX_LOG_BYTES, backup_count=MAX_BACKUP_COUNT):
    global _legacy_notice_emitted
    if _legacy_notice_emitted:
        return
    _legacy_notice_emitted = True

    legacy_files = _find_legacy_logs(environ=environ)
    if not legacy_files:
        return

    notice_line = _format_log_line(
        "INFO",
        "legacy-logs-detected",
        {
            "legacyPaths": "; ".join(legacy_files),
            "note": "Runtime logs moved to LOCALAPPDATA; legacy files in APPDATA were left untouched.",
        },
    )
    _append_line(log_path, notice_line, max_bytes=max_bytes, backup_count=backup_count)


def write_log(
    level,
    event_name,
    fields=None,
    environ=None,
    max_bytes=MAX_LOG_BYTES,
    backup_count=MAX_BACKUP_COUNT,
):
    log_path = get_python_log_path(environ=environ)
    _emit_legacy_notice_if_needed(
        log_path,
        environ=environ,
        max_bytes=max_bytes,
        backup_count=backup_count,
    )
    line = _format_log_line(level, event_name, fields=fields)
    _append_line(log_path, line, max_bytes=max_bytes, backup_count=backup_count)
    return log_path


def log_exception(event_name, exception, fields=None, environ=None):
    payload = dict(fields or {})
    payload["exceptionType"] = exception.__class__.__name__
    payload["exceptionMessage"] = str(exception)
    payload["traceback"] = traceback.format_exc()
    return write_log("ERROR", event_name, payload, environ=environ)


class OperationLogger(object):
    def __init__(self, command_name):
        self.command_name = command_name
        self.session_id = uuid.uuid4().hex
        self.backend_log_path = None
        write_log(
            "INFO",
            "ui-command-start",
            {"command": self.command_name, "sessionId": self.session_id},
        )

    def set_backend_log_path(self, backend_log_path):
        if backend_log_path:
            self.backend_log_path = backend_log_path
            write_log(
                "INFO",
                "backend-log-discovered",
                {
                    "command": self.command_name,
                    "sessionId": self.session_id,
                    "backendLogPath": backend_log_path,
                },
            )

    def info(self, event_name, **fields):
        fields["command"] = self.command_name
        fields["sessionId"] = self.session_id
        return write_log("INFO", event_name, fields)

    def warning(self, event_name, **fields):
        fields["command"] = self.command_name
        fields["sessionId"] = self.session_id
        return write_log("WARN", event_name, fields)

    def exception(self, event_name, exception, **fields):
        fields["command"] = self.command_name
        fields["sessionId"] = self.session_id
        return log_exception(event_name, exception, fields)
