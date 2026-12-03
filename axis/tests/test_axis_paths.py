# -*- coding: utf-8 -*-
"""Unit tests for Axis Python loader, config/settings, and support logging."""

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import types
import unittest

LIB_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "axis.extension", "lib"))
if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)

import axis_config
import loader
import support_logging


class AxisLoaderTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.mkdtemp(prefix="axis_py_loader_")

    def tearDown(self):
        shutil.rmtree(self.temp_dir, ignore_errors=True)

    def test_candidate_paths_follow_discovery_order(self):
        home_dir = os.path.join(self.temp_dir, "EnvHome")
        reg_dir = os.path.join(self.temp_dir, "RegHome")
        ext_dir = os.path.join(self.temp_dir, "DevExt")

        candidates = loader._candidate_paths(
            "2026",
            environ={loader.HOME_ENV_VAR: home_dir},
            registry_reader=lambda: reg_dir,
            extension_root=ext_dir,
        )

        expected = [
            os.path.normpath(os.path.join(home_dir, "Bin", "Revit2026", "ExcelExporterImporter.2026.dll")),
            os.path.normpath(os.path.join(home_dir, "Bin", "Revit2026", "ExcelExporterImporter.dll")),
            os.path.normpath(os.path.join(reg_dir, "Bin", "Revit2026", "ExcelExporterImporter.2026.dll")),
            os.path.normpath(os.path.join(reg_dir, "Bin", "Revit2026", "ExcelExporterImporter.dll")),
            os.path.normpath(os.path.join(loader.DEFAULT_INSTALL_ROOT, "Bin", "Revit2026", "ExcelExporterImporter.2026.dll")),
            os.path.normpath(os.path.join(loader.DEFAULT_INSTALL_ROOT, "Bin", "Revit2026", "ExcelExporterImporter.dll")),
            os.path.normpath(os.path.join(ext_dir, "bin", "Revit2026", "ExcelExporterImporter.2026.dll")),
            os.path.normpath(os.path.join(ext_dir, "bin", "Revit2026", "ExcelExporterImporter.dll")),
            os.path.normpath(os.path.join(ext_dir, "bin", "ExcelExporterImporter.dll")),
        ]
        self.assertEqual(candidates, expected)

    def test_load_prefers_pw_axis_home_over_dev_fallback(self):
        home_dir = os.path.join(self.temp_dir, "EnvHome")
        ext_dir = os.path.join(self.temp_dir, "DevExt")
        env_dll = os.path.join(home_dir, "Bin", "Revit2025", "ExcelExporterImporter.2025.dll")
        dev_dll = os.path.join(ext_dir, "bin", "Revit2025", "ExcelExporterImporter.2025.dll")
        os.makedirs(os.path.dirname(env_dll))
        os.makedirs(os.path.dirname(dev_dll))
        open(env_dll, "wb").close()
        open(dev_dll, "wb").close()

        loaded_refs = []
        resolved = loader.load_excel_exporter_importer_assembly(
            revit_major="2025",
            environ={loader.HOME_ENV_VAR: home_dir},
            registry_reader=lambda: None,
            extension_root=ext_dir,
            reference_loader=loaded_refs.append,
        )

        self.assertEqual(os.path.normpath(env_dll), resolved)
        self.assertEqual([os.path.normpath(env_dll)], loaded_refs)

    def test_load_raises_diagnostic_error_when_missing(self):
        ext_dir = os.path.join(self.temp_dir, "EmptyExt")
        with self.assertRaises(loader.AssemblyLoadError) as ctx:
            loader.load_excel_exporter_importer_assembly(
                revit_major="2027",
                environ={},
                registry_reader=lambda: None,
                extension_root=ext_dir,
                reference_loader=lambda _p: None,
            )

        self.assertIn("2027", str(ctx.exception))
        self.assertIn("Company Portal", str(ctx.exception))
        self.assertTrue(len(ctx.exception.attempted_paths) >= 4)


class AxisConfigTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.mkdtemp(prefix="axis_py_cfg_")

    def tearDown(self):
        shutil.rmtree(self.temp_dir, ignore_errors=True)

    def test_machine_config_honours_pw_axis_config_and_resolves_relative_paths(self):
        cfg_dir = os.path.join(self.temp_dir, "Managed")
        os.makedirs(cfg_dir)
        cfg_path = os.path.join(cfg_dir, "config.json")
        with open(cfg_path, "w") as stream:
            json.dump(
                {
                    "schemaVersion": "1.0",
                    "parametersSettingsPath": r"Resources\Custom.xml",
                    "logDirectory": r"Logs",
                },
                stream,
            )

        cfg = axis_config.load_machine_config(environ={axis_config.CONFIG_ENV_VAR: cfg_path})
        self.assertTrue(cfg["_loaded"])
        self.assertEqual("1.0", cfg["schemaVersion"])
        self.assertEqual(os.path.abspath(os.path.join(cfg_dir, "Resources", "Custom.xml")), cfg["parametersSettingsPath"])
        self.assertEqual(os.path.abspath(os.path.join(cfg_dir, "Logs")), cfg["logDirectory"])

    def test_user_settings_atomic_write_utf8_no_bom_preserves_unknown_keys(self):
        appdata = os.path.join(self.temp_dir, "AppData")
        settings_path = axis_config.get_user_settings_path(environ={"APPDATA": appdata})
        os.makedirs(os.path.dirname(settings_path))
        with open(settings_path, "wb") as stream:
            stream.write(b'{"futureKey": "keep-me", "lastExportMode": "Worksheets"}')

        axis_config.save_user_settings({"lastExportMode": "Workbooks"}, environ={"APPDATA": appdata})

        with open(settings_path, "rb") as stream:
            raw = stream.read()
        self.assertFalse(raw.startswith(b"\xef\xbb\xbf"))

        reloaded = axis_config.load_user_settings(environ={"APPDATA": appdata})
        self.assertEqual("1.0", reloaded["schemaVersion"])
        self.assertEqual("Workbooks", reloaded["lastExportMode"])
        self.assertEqual("keep-me", reloaded["futureKey"])

    def test_failed_dotnet_replace_propagates_and_preserves_existing_settings(self):
        appdata = os.path.join(self.temp_dir, "AppData")
        settings_path = axis_config.get_user_settings_path(environ={"APPDATA": appdata})
        os.makedirs(os.path.dirname(settings_path))
        original_content = '{"futureKey": "keep-me", "lastExportMode": "Worksheets", "schemaVersion": "1.0"}'
        with open(settings_path, "w") as stream:
            stream.write(original_content)

        class _FailingDotNetFile(object):
            @staticmethod
            def Replace(_src, _dst, _backup, _ignore_metadata_errors):
                raise IOError("simulated replace lock failure")

        fake_system = types.ModuleType("System")
        fake_system_io = types.ModuleType("System.IO")
        fake_system_io.File = _FailingDotNetFile
        fake_system.IO = fake_system_io

        saved_modules = {name: sys.modules.get(name) for name in ("System", "System.IO")}
        saved_os_replace = getattr(os, "replace", None)
        try:
            sys.modules["System"] = fake_system
            sys.modules["System.IO"] = fake_system_io
            if hasattr(os, "replace"):
                delattr(os, "replace")

            with self.assertRaises(IOError):
                axis_config.save_user_settings({"lastExportMode": "Workbooks"}, environ={"APPDATA": appdata})
        finally:
            if saved_os_replace is not None:
                os.replace = saved_os_replace
            for name, mod in saved_modules.items():
                if mod is None:
                    sys.modules.pop(name, None)
                else:
                    sys.modules[name] = mod

        # Existing settings must remain intact and no temp files should be left behind.
        self.assertTrue(os.path.isfile(settings_path))
        with open(settings_path, "r") as stream:
            self.assertEqual(original_content, stream.read())
        leftover_tmps = [f for f in os.listdir(os.path.dirname(settings_path)) if f.endswith(".tmp")]
        self.assertEqual([], leftover_tmps)


class SupportLoggingTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.mkdtemp(prefix="axis_py_log_")
        support_logging._legacy_notice_emitted = False

    def tearDown(self):
        support_logging._legacy_notice_emitted = False
        shutil.rmtree(self.temp_dir, ignore_errors=True)

    def test_defaults_to_localappdata_axis_logs_and_standard_format(self):
        local_appdata = os.path.join(self.temp_dir, "LocalAppData")
        appdata = os.path.join(self.temp_dir, "AppData")
        program_data = os.path.join(self.temp_dir, "ProgramData")
        env = {
            "LOCALAPPDATA": local_appdata,
            "APPDATA": appdata,
            "PROGRAMDATA": program_data,
        }

        log_path = support_logging.write_log("INFO", "ui-command-start", {"command": "axis"}, environ=env)
        expected = os.path.join(local_appdata, "Pascall-Watson", "Axis", "Logs", "axis-ui.log")
        self.assertEqual(expected, log_path)

        with open(log_path, "r") as stream:
            line = stream.readline().strip()

        self.assertRegex(
            line,
            r'^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.\d{3} \[INFO\] \[Axis\.UI\] event="ui-command-start" command="axis"$',
        )

    def test_honours_pw_axis_log_dir_and_rotates_by_size(self):
        log_dir = os.path.join(self.temp_dir, "CustomLogs")
        env = {
            "PW_AXIS_LOG_DIR": log_dir,
            "APPDATA": os.path.join(self.temp_dir, "AppData"),
            "PROGRAMDATA": os.path.join(self.temp_dir, "ProgramData"),
        }

        log_path = support_logging.write_log("INFO", "first", {"payload": "x" * 120}, environ=env, max_bytes=100, backup_count=2)
        support_logging.write_log("INFO", "second", {"payload": "y" * 120}, environ=env, max_bytes=100, backup_count=2)
        support_logging.write_log("INFO", "third", {"payload": "z" * 10}, environ=env, max_bytes=100, backup_count=2)

        self.assertEqual(os.path.join(log_dir, "axis-ui.log"), log_path)
        self.assertTrue(os.path.isfile(log_path + ".1"))
        self.assertTrue(os.path.isfile(log_path + ".2"))
        self.assertFalse(os.path.isfile(log_path + ".3"))

    def test_emits_one_time_notice_for_legacy_appdata_logs_without_deleting_them(self):
        local_appdata = os.path.join(self.temp_dir, "LocalAppData")
        appdata = os.path.join(self.temp_dir, "AppData")
        program_data = os.path.join(self.temp_dir, "ProgramData")
        legacy_dir = os.path.join(appdata, "Pascall-Watson", "Axis")
        os.makedirs(legacy_dir)
        legacy_ui = os.path.join(legacy_dir, "python-ui.log")
        with open(legacy_ui, "w") as stream:
            stream.write("old log\n")

        env = {
            "LOCALAPPDATA": local_appdata,
            "APPDATA": appdata,
            "PROGRAMDATA": program_data,
        }

        log_path = support_logging.write_log("INFO", "first-run", environ=env)
        support_logging.write_log("INFO", "second-run", environ=env)

        self.assertTrue(os.path.isfile(legacy_ui))
        with open(log_path, "r") as stream:
            content = stream.read()
        self.assertEqual(1, content.count('event="legacy-logs-detected"'))

    def test_cross_process_lock_synchronizes_concurrent_writes_and_rotations(self):
        log_dir = os.path.join(self.temp_dir, "ConcurrentLogs")
        worker_script = (
            "import os, sys;"
            "sys.path.insert(0, sys.argv[1]);"
            "import support_logging;"
            "env = {'PW_AXIS_LOG_DIR': sys.argv[2], 'APPDATA': sys.argv[3], 'PROGRAMDATA': sys.argv[3]};"
            "wid = sys.argv[4];"
            "[support_logging.write_log('INFO', 'concurrent-entry', {'worker': wid, 'seq': i}, environ=env, max_bytes=400, backup_count=5) for i in range(15)]"
        )

        procs = []
        for worker_id in range(4):
            procs.append(
                subprocess.Popen(
                    [sys.executable, "-c", worker_script, LIB_DIR, log_dir, self.temp_dir, str(worker_id)],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                )
            )

        for proc in procs:
            _out, err = proc.communicate(timeout=30)
            self.assertEqual(0, proc.returncode, "Worker failed: {0}".format(err))

        log_path = os.path.join(log_dir, "axis-ui.log")
        self.assertTrue(os.path.isfile(log_path))
        # Every line across active + rotated files must be intact (no torn/interleaved writes).
        line_pattern = re.compile(
            r'^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.\d{3} \[INFO\] \[Axis\.UI\] event="concurrent-entry" seq="\d+" worker="\d+"$'
        )
        total_lines = 0
        for name in os.listdir(log_dir):
            if name.startswith("axis-ui.log"):
                with open(os.path.join(log_dir, name), "r") as stream:
                    for raw_line in stream:
                        stripped = raw_line.strip()
                        if stripped:
                            self.assertRegex(stripped, line_pattern)
                            total_lines += 1
        self.assertGreater(total_lines, 0)


if __name__ == "__main__":
    unittest.main()
