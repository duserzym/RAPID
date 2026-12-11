"""Check the Windows build inventory without importing or launching any apps."""

import ast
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
        manifested = {entry[key] for entry in entries.values() for key in ("Exe", "Console") if key in entry}
        built = set()
        standalone = ROOT / "installer/rapid_standalone.spec"
        for spec in sorted((ROOT / "installer").glob("*.spec")):
            with self.subTest(spec=spec.name):
                tree = read_ast(spec)
                if spec == standalone:
                    for app, (exe, icon) in assignment(tree, "APPS").items():
                        self.assertEqual(exe, entries[app]["Exe"])
                        self.assertTrue((RAPIDPY / app / "assets" / icon).is_file())
                        built.add(exe)
                    continue
                names = {
                    ast.literal_eval(keyword.value)
                    for call in ast.walk(tree)
                    if isinstance(call, ast.Call) and isinstance(call.func, ast.Name) and call.func.id == "EXE"
                    for keyword in call.keywords if keyword.arg == "name"
                }
                self.assertTrue(names)
                self.assertLessEqual(names, manifested)
                built.update(names)

        self.assertEqual(manifested, built)
        for batch in sorted(RAPIDPY.glob("*/build_windows.bat")):
            with self.subTest(batch=batch.parent.name):
                script = batch.read_text(encoding="utf-8")
                self.assertIn('if "%RAPIDPY_SKIP_INSTALL%"=="1" exit /b 0', script)
                self.assertIn(f'install_windows_apps.ps1" -App {batch.parent.name}', script)
                self.assertIn(entries[batch.parent.name]["Exe"] + ".exe", script)


if __name__ == "__main__":
    unittest.main()
