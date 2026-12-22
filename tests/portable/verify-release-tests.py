"""Regression checks for release verification without requiring a candidate package."""

import ast
import pathlib
import unittest


# Load the pure transform without running the opt-in artifact verifier.
path = pathlib.Path(__file__).with_name("verify-release.py")
tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
functions = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name == "portable_ribbon"]
assert len(functions) == 1, "Expected one portable ribbon transform"
namespace = {}
exec(compile(ast.Module(body=functions, type_ignores=[]), str(path), "exec"), namespace)
portable_ribbon = namespace["portable_ribbon"]


class PortableRibbonTests(unittest.TestCase):
    def test_writer_plugin_name_changes_without_renaming_ui_ids(self):
        source = b'<tab id="OfficeHelperTab"><button id="OpenOfficeHelper" host="OfficeHelperWriter" /></tab>'
        expected = b'<tab id="OfficeHelperTab"><button id="OpenOfficeHelper" host="OfficeHelperPortableWriter" /></tab>'
        self.assertEqual(portable_ribbon(source, "writer"), expected)

    def test_sheet_only_changes_its_own_plugin_name(self):
        source = b'<group id="OfficeHelperGroup" host="OfficeHelperSheet"><button id="ReloadOfficeHelper" other="OfficeHelperWriter" /></group>'
        expected = b'<group id="OfficeHelperGroup" host="OfficeHelperPortableSheet"><button id="ReloadOfficeHelper" other="OfficeHelperWriter" /></group>'
        self.assertEqual(portable_ribbon(source, "sheet"), expected)

    def test_current_generic_ribbons_keep_ids_and_only_relabel_the_first_tab(self):
        source = '<tab id="OfficeHelperTab" label="小帮手"><button id="OpenOfficeHelper" label="小帮手" /></tab>'.encode("utf-8")
        expected = '<tab id="OfficeHelperTab" label="小帮手（便携版）"><button id="OpenOfficeHelper" label="小帮手" /></tab>'.encode("utf-8")
        for component in ["writer", "sheet"]:
            with self.subTest(component=component):
                self.assertEqual(portable_ribbon(source, component), expected)


if __name__ == "__main__":
    unittest.main()
