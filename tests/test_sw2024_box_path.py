"""Rev AG solid-box path: source contract plus the axis-aligned extent math.

SolidWorks is not required. The math is the same rule as AxisAlignedExtents in
sw_macros/ExportCrateWeldment.bas (inches, before InchToM).
"""
from __future__ import annotations

import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BAS = ROOT / "sw_macros" / "ExportCrateWeldment.bas"
REVAG = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAG.xlsm"
REVU = ROOT / "Lumber_Efficiency_Designer_Calculator_RevU.xlsm"


def axis_aligned_extents(o, e1, e2, e3, sz):
    """Return (mn, ex) or None when the frame is not axis-aligned. Mirrors the VBA."""
    ev = (tuple(e1), tuple(e2), tuple(e3))
    mn = list(o)
    ex = [0.0, 0.0, 0.0]
    for edge in range(3):
        hits = [i for i in range(3) if abs(ev[edge][i]) > 0.001]
        if len(hits) != 1:
            return None
        axis = hits[0]
        comp = ev[edge][axis] * sz[edge]
        if comp < 0.0:
            mn[axis] = mn[axis] + comp
        ex[axis] = ex[axis] + abs(comp)
    if any(v <= 0.0001 for v in ex):
        return None
    return mn, ex


def cross(a, b):
    return (
        a[1] * b[2] - a[2] * b[1],
        a[2] * b[0] - a[0] * b[2],
        a[0] * b[1] - a[1] * b[0],
    )


def lumber_frame(p1, p2, face, thick, thick_axis):
    """Lumber branch of FillMemberFrame: centreline, face across e2, thick along e3."""
    e1 = [p2[i] - p1[i] for i in range(3)]
    length = sum(v * v for v in e1) ** 0.5
    e1 = [v / length for v in e1]
    e3 = [0.0, 0.0, 0.0]
    ta = "XYZ".index(thick_axis)
    e3[ta] = 1.0
    if abs(e1[ta]) > 0.999:
        e3[ta] = 0.0
        e3[1 if ta == 0 else 0] = 1.0
    dot = sum(e3[i] * e1[i] for i in range(3))
    e3 = [e3[i] - dot * e1[i] for i in range(3)]
    n = sum(v * v for v in e3) ** 0.5
    e3 = [v / n for v in e3]
    e2 = cross(e3, e1)
    o = [p1[i] - e2[i] * face / 2.0 - e3[i] * thick / 2.0 for i in range(3)]
    return o, e1, e2, e3, (length, face, thick)


class AxisAlignedExtentsTest(unittest.TestCase):
    def test_panel_on_origin(self):
        o = (0.0, 0.0, 0.0)
        got = axis_aligned_extents(o, (1, 0, 0), (0, 1, 0), (0, 0, 1), (36.0, 60.0, 0.4375))
        self.assertEqual(got[0], [0.0, 0.0, 0.0])
        self.assertEqual(got[1], [36.0, 60.0, 0.4375])

    def test_lumber_and_reversed_centreline_share_a_box(self):
        forward = lumber_frame((10, 5, 2), (30, 5, 2), 3.5, 1.5, "Z")
        backward = lumber_frame((30, 5, 2), (10, 5, 2), 3.5, 1.5, "Z")
        box_f = axis_aligned_extents(*forward)
        box_b = axis_aligned_extents(*backward)
        self.assertIsNotNone(box_f)
        for a, b in zip(box_f[0] + box_f[1], box_b[0] + box_b[1]):
            self.assertAlmostEqual(a, b, places=6)
        self.assertAlmostEqual(box_f[0][0], 10.0)
        self.assertAlmostEqual(box_f[0][1], 3.25)
        self.assertAlmostEqual(box_f[0][2], 1.25)
        self.assertEqual(box_f[1], [20.0, 3.5, 1.5])

    def test_diagonal_is_not_extruded(self):
        o, e1, e2, e3, sz = lumber_frame((0, 0, 0), (10, 10, 0), 3.5, 1.5, "Z")
        self.assertIsNone(axis_aligned_extents(o, e1, e2, e3, sz))


class MacroSourceTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.text = BAS.read_text(encoding="utf-8")

    def test_box_buffer_stays_double(self):
        self.assertIn("Dim bd(0 To 8) As Double", self.text)
        self.assertNotIn("Dim bd(0 To 8) As Variant", self.text)
        self.assertNotIn("Dim bd(0 To 8) As Object", self.text)
        pack = self.text.split("Function PackDoubles", 1)[1].split("End Function", 1)[0]
        self.assertIn("Dim d() As Double", pack)
        self.assertEqual(pack.count("As Variant"), 1)  # return type only, not the element array

    def test_attempt_order_and_log(self):
        choose = self.text.split("Function TryBoxApi", 1)[1].split("End Function", 1)[0]
        raw = choose.index("CreateBodyFromBox3-raw")
        packed = choose.index("CreateBodyFromBox3-packed")
        byval = choose.index("CreateBodyFromBox3-byval")
        box2 = choose.index("CreateBodyFromBox2")
        box = choose.index('"CreateBodyFromBox"')
        self.assertLess(raw, packed)
        self.assertLess(packed, byval)
        self.assertLess(byval, box2)
        self.assertLess(box2, box)
        self.assertIn("GetErrorMessages", self.text)
        self.assertIn("MemberBody Fail:", self.text)
        self.assertIn("FeatureExtrusion3", self.text)
        self.assertIn("OpenCrateLog", self.text)
        self.assertIn("Err.Number", self.text)
        # Merge result is the False immediately before UseFeatScope/UseAutoSelect (True, True).
        self.assertIn("False, True, True, t0, off, flipStart", self.text)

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
        self.assertGreater(starts, 10)


class RevAgWorkbookTest(unittest.TestCase):
    def test_apprev_and_vba_preserved(self):
        self.assertTrue(REVAG.is_file(), "Rev AG workbook was not built")
        with zipfile.ZipFile(REVU) as old, zipfile.ZipFile(REVAG) as new:
            self.assertEqual(old.read("xl/vbaProject.bin"), new.read("xl/vbaProject.bin"))
            wb = new.read("xl/workbook.xml").decode("utf-8")
            self.assertIn('<definedName name="AppRev">"Rev AG"</definedName>', wb)
            self.assertNotIn('"Rev U"', wb)
            for name in old.namelist():
                if name != "xl/workbook.xml" and not name.startswith("xl/worksheets/"):
                    self.assertEqual(old.read(name), new.read(name), name)
            for name in new.namelist():
                if name.startswith("xl/worksheets/"):
                    self.assertNotIn("Rev U", new.read(name).decode("utf-8"))


if __name__ == "__main__":
    unittest.main()
