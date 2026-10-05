"""Rev AH drawing step: template choice, sheet layout, workbook cells, macro source.

SolidWorks is not required. The numbers and the skip/browse/draw rules are the
same ones ExportCrateWeldment.bas implements.
"""
from __future__ import annotations

import importlib.util
import re
import sys
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tests"))

import drawing_layout  # noqa: E402
import drawing_template  # noqa: E402

BAS = ROOT / "sw_macros" / "ExportCrateWeldment.bas"
REVAG = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAG.xlsm"
REVAH = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAH.xlsm"
ROOT_WIN = r"C:\Shop\CrateDesigner"


def _load_builder():
    path = ROOT / "tests" / "build" / "revah_workbook.py"
    spec = importlib.util.spec_from_file_location("revah_workbook", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _exists_factory(paths: set[str]):
    have = {str(drawing_template.PureWindowsPath(p)).lower() for p in paths}

    def exists(path: str) -> bool:
        return str(drawing_template.PureWindowsPath(path)).lower() in have

    return exists


class DrawingDecisionTest(unittest.TestCase):
    def decide(self, *, flag="Yes", cell="", selection=None, names=(), paths=()):
        return drawing_template.decide_drawing(
            root=ROOT_WIN,
            export_flag=flag,
            cell_text=cell,
            selection_text=selection,
            folder_names=list(names),
            exists=_exists_factory(set(paths)),
        )

    def test_no_skips_without_touching_a_template(self):
        got = self.decide(flag="No", names=["Only.drwdot"])
        self.assertEqual(got.action, "skip")
        self.assertIn("Create drawing is No", got.reason)
        self.assertEqual(got.template, "")

    def test_blank_flag_and_one_file_draws_from_the_folder(self):
        got = self.decide(flag="", names=["Shop.SLDDRT"])
        self.assertEqual(got.action, "draw")
        self.assertEqual(got.source, "folder")
        self.assertTrue(got.template.lower().endswith(r"drawing_templates\shop.slddrt"))

    def test_use_folder_token_matches_a_blank_cell(self):
        one = self.decide(cell="(use folder)", names=["A.drwdot"])
        blank = self.decide(cell="  ", names=["A.drwdot"])
        self.assertEqual(one.action, blank.action)
        self.assertEqual(one.template, blank.template)

    def test_no_template_skips_with_a_clear_reason(self):
        got = self.decide(cell="(use folder)")
        self.assertEqual(got.action, "skip")
        self.assertIn("No drawing template is set", got.reason)
        self.assertIn(".drwdot", got.reason)

    def test_several_templates_do_not_guess(self):
        got = self.decide(names=["B.drwdot", "A.slddrt", "~$A.drwdot", "notes.txt"])
        self.assertEqual(got.action, "skip")
        self.assertIn("A.slddrt", got.reason)
        self.assertIn("B.drwdot", got.reason)
        self.assertNotIn("notes.txt", got.reason)
        self.assertNotIn("~$", got.reason)

    def test_selection_file_beats_the_folder_and_skips_comments(self):
        text = "# comment\n\n' also a comment\ndrawing_templates\\Mine.drwdot\n"
        path = ROOT_WIN + r"\drawing_templates\Mine.drwdot"
        got = self.decide(selection=text, names=["Other.drwdot", "Mine.drwdot"], paths=[path])
        self.assertEqual(got.action, "draw")
        self.assertEqual(got.source, "file")
        self.assertTrue(got.template.lower().endswith(r"mine.drwdot"))

    def test_missing_selection_file_falls_through_to_the_only_template(self):
        got = self.decide(selection="missing.drwdot\n", names=["Only.drwdot"])
        self.assertEqual(got.action, "draw")
        self.assertEqual(got.source, "folder")
        self.assertIn("missing file", got.reason)

    def test_cell_path_wins_and_a_typed_name_is_found_in_the_folder(self):
        path = ROOT_WIN + r"\drawing_templates\Company.drwdot"
        got = self.decide(cell="Company.drwdot", names=["Company.drwdot", "Other.slddrt"], paths=[path])
        self.assertEqual(got.action, "draw")
        self.assertEqual(got.source, "cell")
        self.assertEqual(got.template, path)

    def test_missing_absolute_path_uses_the_same_file_name_in_the_folder(self):
        home = r"D:\PandaBird\Templates\Company.drwdot"
        shop = ROOT_WIN + r"\drawing_templates\Company.drwdot"
        got = self.decide(cell=home, paths=[shop])
        self.assertEqual(got.template, shop)
        self.assertEqual(drawing_template.prefer_relative(ROOT_WIN, shop), r"drawing_templates\Company.drwdot")

    def test_absolute_path_outside_the_project_stays_absolute(self):
        outside = r"D:\Standards\Company.drwdot"
        got = self.decide(cell=outside, paths=[outside])
        self.assertEqual(got.template, outside)
        self.assertEqual(drawing_template.prefer_relative(ROOT_WIN, outside), outside)

    def test_browse_is_explicit_and_a_missing_typed_path_does_not_guess(self):
        browse = self.decide(cell="(browse)", names=["Only.drwdot"])
        self.assertEqual(browse.action, "browse")
        missing = self.decide(cell="NoSuch.drwdot", names=["Only.drwdot"])
        self.assertEqual(missing.action, "skip")
        self.assertIn("was not found", missing.reason)

    def test_off_tokens(self):
        for flag in ("no", "OFF", "false", "0", "skip"):
            self.assertEqual(self.decide(flag=flag, names=["A.drwdot"]).action, "skip")


class DrawingLayoutTest(unittest.TestCase):
    def test_landscape_puts_ortho_on_the_left(self):
        front, iso = drawing_layout.sheet_view_boxes(0.4318, 0.2794)
        self.assertLess(front.center_x, iso.center_x)
        self.assertGreater(iso.height, 0)
        self.assertLess(iso.height, front.height)
        self.assertGreater(front.center_x - front.width / 2, 0)
        self.assertLess(iso.center_x + iso.width / 2, 0.4318)

    def test_portrait_puts_ortho_on_top(self):
        front, iso = drawing_layout.sheet_view_boxes(0.2, 0.4)
        self.assertGreater(front.center_y, iso.center_y)

    def test_fitted_scale_and_caps(self):
        self.assertAlmostEqual(drawing_layout.fitted_scale(1.0, 2.0, 1.0, 1.0, 1.0), 0.5)
        self.assertAlmostEqual(drawing_layout.fitted_scale(1.0, 0.01, 0.01, 10.0, 10.0), 20.0)
        self.assertAlmostEqual(drawing_layout.fitted_scale(1.0, 100.0, 100.0, 1.0, 1.0), 0.02)
        self.assertIsNone(drawing_layout.fitted_scale(0.0, 1.0, 1.0, 1.0, 1.0))

    def test_vba_constants_match(self):
        text = BAS.read_text(encoding="utf-8")
        for name in ("DRAW_MARGIN_FRAC", "DRAW_ISO_FRAC", "DRAW_FACTOR_MAX", "DRAW_FACTOR_MIN"):
            match = re.search(rf"^Const {name} As Double = ([0-9.]+)", text, re.M)
            self.assertIsNotNone(match, name)
            self.assertAlmostEqual(float(match.group(1)), getattr(drawing_layout, name))


class MacroSourceTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.text = BAS.read_text(encoding="utf-8")

    def test_rev_ag_solid_box_path_is_still_there(self):
        self.assertIn("Dim bd(0 To 8) As Double", self.text)
        self.assertIn("CreateBodyFromBox3-raw", self.text)
        self.assertIn("FeatureExtrusion3", self.text)
        self.assertIn("False, True, True, t0, off, flipStart", self.text)

    def test_drawing_step_is_after_the_part_save_and_cannot_abort_it(self):
        save_at = self.text.index("Part.SaveAs4")
        draw_at = self.text.index("CreateCrateDrawing root, outPath, Part")
        self.assertLess(save_at, draw_at)
        self.assertIn("Drawing skipped:", self.text)
        self.assertIn("NewDocument success=", self.text)
        self.assertIn("CreateDrawViewFromModelView3", self.text)
        self.assertIn("*Isometric", self.text)
        self.assertIn("*Front", self.text)
        self.assertIn("drawing_templates\\drawing_template.txt", self.text)
        self.assertIn("Drawing template:", self.text)
        self.assertNotIn("SOLIDWORKS Corp", self.text)

    def test_procedures_are_balanced(self):
        starts = ends = 0
        for line in self.text.splitlines():
            stripped = line.strip()
            if stripped.startswith("Function ") or stripped.startswith("Sub "):
                starts += 1
            elif stripped.startswith("End Function") or stripped.startswith("End Sub"):
                ends += 1
            self.assertNotRegex(stripped, r"^If .*\bDim\b")
        self.assertEqual(starts, ends)


class RevAhWorkbookTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        builder = _load_builder()
        cls.build_code = builder.main()

    def test_builder_writes_rev_ah(self):
        self.assertEqual(self.build_code, 0)
        self.assertTrue(REVAH.is_file())

    def test_apprev_vba_and_drawing_cells(self):
        with zipfile.ZipFile(REVAG) as old, zipfile.ZipFile(REVAH) as new:
            self.assertEqual(old.read("xl/vbaProject.bin"), new.read("xl/vbaProject.bin"))
            files = {name: new.read(name).decode("utf-8") for name in (
                "xl/workbook.xml",
                "xl/_rels/workbook.xml.rels",
                "xl/sharedStrings.xml",
                "xl/worksheets/sheet1.xml",
                "xl/styles.xml",
            )}
        wb = files["xl/workbook.xml"]
        sheet = files["xl/worksheets/sheet1.xml"]
        self.assertIn('<definedName name="AppRev">"Rev AH"</definedName>', wb)
        self.assertNotIn("Rev AG", wb)
        self.assertNotIn("Rev AG", sheet)
        self.assertIn("Drawing template", sheet)
        self.assertIn("(use folder)", sheet)
        self.assertIn(">Yes<", sheet)
        self.assertIn('s="233" t="inlineStr"><is><t>(use folder)</t>', sheet)
        cells = drawing_template.read_named_cells(
            files, ("DrawingTemplate", "DrawingExport", "AppRev")
        )
        self.assertEqual(cells["DrawingTemplate"], "(use folder)")
        self.assertEqual(cells["DrawingExport"], "Yes")
        # AppRev is a defined name whose refers-to is a constant, not a sheet cell.
        self.assertNotIn("AppRev", cells)

    def test_shared_string_cell_reader(self):
        files = {
            "xl/workbook.xml": (
                '<workbook><sheets><sheet name="Designer Calculator" sheetId="1" r:id="rId1"/>'
                '</sheets><definedNames>'
                '<definedName name="DrawingTemplate">\'Designer Calculator\'!$AF$84</definedName>'
                "</definedNames></workbook>"
            ),
            "xl/_rels/workbook.xml.rels": (
                '<Relationships><Relationship Id="rId1" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                'Target="worksheets/sheet1.xml"/></Relationships>'
            ),
            "xl/sharedStrings.xml": "<sst><si><t>ignore</t></si><si><t>Shop &amp; Field.drwdot</t></si></sst>",
            "xl/worksheets/sheet1.xml": '<c r="AF84" s="233" t="s"><v>1</v></c>',
        }
        cells = drawing_template.read_named_cells(files, ("DrawingTemplate",))
        self.assertEqual(cells["DrawingTemplate"], "Shop & Field.drwdot")


if __name__ == "__main__":
    unittest.main()
