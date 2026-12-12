"""Check the Windows build inventory without importing or launching any apps."""

import ast
import hashlib
import json
import os
import subprocess
import tempfile
from pathlib import Path
import re
import tomllib
import unittest


ROOT = Path(__file__).resolve().parents[3]
RAPIDPY = ROOT / "RapidPy"


def read_ast(path):
    return ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))


def assignment(tree, name):
    for statement in tree.body:
        if isinstance(statement, ast.Assign) and any(
            isinstance(target, ast.Name) and target.id == name for target in statement.targets
        ):
            return ast.literal_eval(statement.value)
    raise AssertionError(f"Missing assignment to {name}")


def app_entries():
    manifest = (ROOT / "tools/windows_apps.psd1").read_text(encoding="utf-8")
    rows = re.findall(r"(?m)^\s*(\w+)\s*=\s*@\{(.+)\}\s*$", manifest)
    return {
        name: dict(re.findall(r"(\w+)\s*=\s*'([^']+)'", values))
        for name, values in rows
    }


class WindowsInstallerInventoryTests(unittest.TestCase):
    def test_all_app_entry_points_match_their_startup_app_ids(self):
        entries = app_entries()
        modules = {path.parent.name for path in RAPIDPY.glob("*/main.py")}
        self.assertEqual(set(entries), modules | {"install_fwbell_drivers"})
        project = tomllib.loads((RAPIDPY / "pyproject.toml").read_text(encoding="utf-8"))
        self.assertLessEqual({entry.split(".")[0] for entry in project["project"]["scripts"].values()}, modules)

        ui = read_ast(RAPIDPY / "rapidpy_common/ui.py")
        icon_helper = next(node for node in ui.body if isinstance(node, ast.FunctionDef) and node.name == "set_app_icon")
        identity = next(
            node.value for node in ast.walk(icon_helper) if isinstance(node, ast.Assign)
            and any(isinstance(target, ast.Name) and target.id == "identity" for target in node.targets)
        )
        self.assertEqual(ast.unparse(identity), """app_id or f'RapidPy.{Path(icon_name).stem}'""")

        for module in sorted(modules):
            with self.subTest(module=module):
                app_path = RAPIDPY / module / module / "app.py"
                if not app_path.is_file():
                    app_path = RAPIDPY / module / "app.py"
                app = read_ast(app_path)
                starts = [
                    node for node in ast.walk(app)
                    if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "set_app_icon"
                    and isinstance(node.args[0], ast.Name) and node.args[0].id == "app"
                ]
                self.assertEqual(len(starts), 1)
                call = starts[0]
                explicit = next((keyword.value for keyword in call.keywords if keyword.arg == "app_id"), None)
                if explicit is None:
                    icon = call.args[1]
                    icon = assignment(app, icon.id) if isinstance(icon, ast.Name) else ast.literal_eval(icon)
                    expected = f"RapidPy.{Path(icon).stem}"
                elif isinstance(explicit, ast.Name):
                    expected = assignment(read_ast(app_path.with_name("branding.py")), explicit.id)
                else:
                    expected = ast.literal_eval(explicit)
                self.assertEqual(entries[module]["Aumid"], expected)

        driver = read_ast(ROOT / "installer/install_fwbell_drivers.py")
        self.assertEqual(entries["install_fwbell_drivers"]["Aumid"], assignment(driver, "APP_USER_MODEL_ID"))
        self.assertTrue(any(
            isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute)
            and node.func.attr == "SetCurrentProcessExplicitAppUserModelID"
            and ast.unparse(node.args[0]) == "APP_USER_MODEL_ID"
            for node in ast.walk(driver)
        ))

    def test_all_specs_and_batch_builds_are_registered(self):
        entries = app_entries()
        specs = {p.name for p in (ROOT / "installer").glob("*.spec")}
        self.assertEqual(specs, {"rapidpy_suite.spec", "install_fwbell_drivers.spec"})
        tree = read_ast(ROOT / "installer/rapidpy_suite.spec")
        calls = [node.func.id for node in ast.walk(tree)
                 if isinstance(node, ast.Call) and isinstance(node.func, ast.Name)]
        self.assertEqual(calls.count("Analysis"), 1)
        self.assertEqual(calls.count("COLLECT"), 1)
        project = tomllib.loads((RAPIDPY / "pyproject.toml").read_text(encoding="utf-8"))
        entries.pop("install_fwbell_drivers")
        self.assertEqual(len(entries), 18)
        self.assertEqual(entries["rapid_main"]["Console"], "RapidPyMainConsole")
        self.assertEqual(len({row["Exe"] for row in entries.values()}), len(entries))
        for module in entries:
            self.assertIn(module, project["tool"]["setuptools"]["packages"])
            self.assertTrue(list((RAPIDPY / module / "assets").glob("*.ico")))
        for batch in RAPIDPY.glob("*/build_windows.bat"):
            script = batch.read_text(encoding="utf-8")
            self.assertIn(f'build_rapid_main.ps1" -App {batch.parent.name}', script)
            self.assertNotIn("PyInstaller", script)
        builder = (ROOT / "installer/build_rapid_main.ps1").read_text()
        self.assertIn("RAPIDPY_BUILD_PYTHON", builder)
        self.assertIn("RAPIDPY_SKIP_INSTALL", builder)
        self.assertIn("install_windows_apps.ps1", builder)


@unittest.skipUnless(os.name == "nt", "Windows junctions require Windows")
class SuiteLayoutTests(unittest.TestCase):
    def test_switch_verify_locks_migration_prune_and_uninstall(self):
        # The child installer is always filesystem-only, even for -WhatIf.
        with tempfile.TemporaryDirectory(dir=os.getenv("RAPIDPY_INSTALL_TEST_DIR")) as temp:
            root = Path(temp)
            dist = root / "dist" / "RapidPy"
            dest = root / "install"
            current = dest / "current"
            versions = dest / "versions"
            entries = app_entries()
            entries.pop("install_fwbell_drivers")
            files = [row[key] + ".exe" for row in entries.values()
                     for key in ("Exe", "Console") if key in row]
            files.extend(["OperatorGuide.md", "Verify-RapidPy.ps1", "portable_bundle.psm1",
                          "_internal/runtime.dll", "_internal/launchers.json"])
            inventory = []
            for name in files:
                path = dist / name
                path.parent.mkdir(parents=True, exist_ok=True)
                payload = name.encode()
                path.write_bytes(payload)
                inventory.append(dict(path=name, size_bytes=len(payload), sha256=hashlib.sha256(payload).hexdigest()))
            (dist / "build_manifest.json").write_text(json.dumps(
                dict(schema="rapidpy.portable_build.v2", files=inventory)))

            def install(*args, success=True):
                result = subprocess.run([
                    "powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                    "-File", str(ROOT / "tools/install_windows_apps.ps1"), "-FilesOnly", "-NoDesktop",
                    "-InstallRoot", str(dest), "-DistDir", str(dist.parent), "-App", "RapidPyAFTuner", *args,
                ], capture_output=True, text=True, timeout=60)
                self.assertEqual(result.returncode == 0, success, result.stdout + result.stderr)
                return result.stdout

            install("-WhatIf")
            self.assertFalse(dest.exists())
            install()
            first = current.resolve(strict=True)
            self.assertEqual(first.parent, versions)
            self.assertTrue((first / "RapidPyMainConsole.exe").is_file())
            damaged = dist / "_internal/runtime.dll"
            damaged.write_bytes(b"changed")
            install(success=False)
            self.assertEqual(current.resolve(), first)
            self.assertEqual(list(versions.iterdir()), [first])
            damaged.write_bytes(b"_internal/runtime.dll")
            legacy = dest / "af_tuner/RapidPyAFTuner.exe"
            legacy.parent.mkdir()
            legacy.write_bytes(b"legacy")
            with (first / "_internal/runtime.dll").open("rb"), legacy.open("rb"):
                self.assertIn("Keeping busy legacy", install())
                second = current.resolve(strict=True)
                self.assertNotEqual(first, second)
                self.assertIn("Keeping busy", install())
                self.assertEqual(len(list(versions.iterdir())), 3)
                self.assertTrue((first / "RapidPyMain.exe").is_file())
                self.assertTrue(legacy.exists())
            install()
            self.assertEqual(len(list(versions.iterdir())), 2)
            self.assertFalse(first.exists())
            self.assertFalse(legacy.parent.exists())
            install("-Uninstall")
            self.assertFalse(dest.exists())


if __name__ == "__main__":
    unittest.main()
