# -*- coding: utf-8 -*-
"""Runtime assembly loader for the hybrid pyRevit + C# workflow."""

import os

try:
    import clr
except ImportError:
    clr = None

try:
    from pyrevit import HOST_APP
except ImportError:
    HOST_APP = None

HOME_ENV_VAR = "PW_AXIS_HOME"
REGISTRY_KEY_PATH = r"SOFTWARE\Pascall-Watson\Axis"
REGISTRY_VALUE_NAME = "InstallPath"
DEFAULT_INSTALL_ROOT = r"C:\Program Files\Pascall-Watson\Axis"


class AssemblyLoadError(IOError):
    """Raised when the hybrid assembly cannot be found or loaded."""

    def __init__(self, message, revit_major, attempted_paths, resolved_path=None, inner_error=None):
        IOError.__init__(self, message)
        self.revit_major = revit_major
        self.attempted_paths = attempted_paths
        self.resolved_path = resolved_path
        self.inner_error = inner_error


def _extension_root():
    return os.path.dirname(os.path.dirname(__file__))


def _revit_major_version():
    if HOST_APP is None:
        raise RuntimeError("pyRevit HOST_APP is unavailable outside Revit.")
    return str(HOST_APP.version)


def _normalize_root(path):
    if not path:
        return None
    cleaned = os.path.expandvars(str(path).strip().strip('"'))
    if not cleaned:
        return None
    return os.path.normpath(cleaned)


def _read_registry_install_path():
    """Read HKLM\\SOFTWARE\\Pascall-Watson\\Axis\\InstallPath from the 64-bit Registry view."""
    reg_module = None
    try:
        import winreg as reg_module
    except ImportError:
        try:
            import _winreg as reg_module
        except ImportError:
            reg_module = None

    if reg_module is not None:
        try:
            access = reg_module.KEY_READ | getattr(reg_module, "KEY_WOW64_64KEY", 0x0100)
            key = reg_module.OpenKey(reg_module.HKEY_LOCAL_MACHINE, REGISTRY_KEY_PATH, 0, access)
            try:
                value, _value_type = reg_module.QueryValueEx(key, REGISTRY_VALUE_NAME)
                return _normalize_root(value)
            finally:
                reg_module.CloseKey(key)
        except Exception:
            return None

    try:
        from Microsoft.Win32 import RegistryHive
        from Microsoft.Win32 import RegistryKey
        from Microsoft.Win32 import RegistryView

        base_key = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64)
        try:
            sub_key = base_key.OpenSubKey(REGISTRY_KEY_PATH)
            if sub_key is None:
                return None
            try:
                return _normalize_root(sub_key.GetValue(REGISTRY_VALUE_NAME))
            finally:
                sub_key.Close()
        finally:
            base_key.Close()
    except Exception:
        return None


def _decoupled_install_roots(environ=None, registry_reader=None):
    """Return ordered, deduplicated Axis install roots per §1.4 discovery contract."""
    env = os.environ if environ is None else environ
    read_registry = _read_registry_install_path if registry_reader is None else registry_reader

    raw_roots = [
        _normalize_root(env.get(HOME_ENV_VAR)),
        _normalize_root(read_registry()),
        _normalize_root(DEFAULT_INSTALL_ROOT),
    ]

    roots = []
    seen = set()
    for root in raw_roots:
        if not root:
            continue
        key = os.path.normcase(root)
        if key not in seen:
            seen.add(key)
            roots.append(root)
    return roots


def _candidate_paths(revit_major, environ=None, registry_reader=None, extension_root=None):
    """Build ordered DLL candidate paths: decoupled roots first, then local dev fallback."""
    candidates = []
    seen = set()

    def _add(path):
        normalized = os.path.normpath(path)
        key = os.path.normcase(normalized)
        if key not in seen:
            seen.add(key)
            candidates.append(normalized)

    revit_folder = "Revit{0}".format(revit_major)
    versioned_dll = "ExcelExporterImporter.{0}.dll".format(revit_major)
    unversioned_dll = "ExcelExporterImporter.dll"

    for root in _decoupled_install_roots(environ=environ, registry_reader=registry_reader):
        _add(os.path.join(root, "Bin", revit_folder, versioned_dll))
        _add(os.path.join(root, "Bin", revit_folder, unversioned_dll))

    ext_root = _extension_root() if extension_root is None else extension_root
    if ext_root:
        _add(os.path.join(ext_root, "bin", revit_folder, versioned_dll))
        _add(os.path.join(ext_root, "bin", revit_folder, unversioned_dll))
        _add(os.path.join(ext_root, "bin", unversioned_dll))

    return candidates


def _raise_load_error(message, revit_major, attempted_paths, resolved_path=None, inner_error=None):
    raise AssemblyLoadError(message, revit_major, attempted_paths, resolved_path, inner_error)


def load_excel_exporter_importer_assembly(
    revit_major=None,
    environ=None,
    registry_reader=None,
    extension_root=None,
    reference_loader=None,
):
    """Load the version-matched C# assembly and return loaded path."""
    resolved_major = _revit_major_version() if revit_major is None else str(revit_major)
    attempted_paths = _candidate_paths(
        resolved_major,
        environ=environ,
        registry_reader=registry_reader,
        extension_root=extension_root,
    )

    loader_fn = reference_loader
    if loader_fn is None:
        if clr is None:
            _raise_load_error(
                "CLR loader is unavailable; Axis must be run inside pyRevit/Revit.",
                resolved_major,
                attempted_paths,
            )
        loader_fn = clr.AddReferenceToFileAndPath

    for path in attempted_paths:
        if os.path.exists(path):
            try:
                loader_fn(path)
                return path
            except Exception as exc:
                _raise_load_error(
                    "Axis backend assembly was found for Revit {0} but could not be loaded.".format(resolved_major),
                    resolved_major,
                    attempted_paths,
                    resolved_path=path,
                    inner_error=exc,
                )

    _raise_load_error(
        "Pascall-Watson Axis backend binaries were not found for Revit {0}. "
        "Install Pascall-Watson Axis via Company Portal / IT Service Desk, or set {1} / stage locally for development.".format(
            resolved_major, HOME_ENV_VAR
        ),
        resolved_major,
        attempted_paths,
    )
