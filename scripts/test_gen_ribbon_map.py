"""Tests for gen_ribbon_map.py.

Run: python scripts/test_gen_ribbon_map.py
"""
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import gen_ribbon_map as grm  # noqa: E402

NS2009 = "http://schemas.microsoft.com/office/2009/07/customui"
NS2006 = "http://schemas.microsoft.com/office/2006/01/customui"

FIXTURE = """<?xml version="1.0" encoding="utf-8"?>
<customUI onLoad="OnLoad" xmlns="%s">
\t<ribbon><tabs><tab id="T1" getVisible="cb">
\t\t<group id="G1" label="One &quot;quoted&quot;" getVisible="cb">
\t\t\t<button id="B1" getVisible="cb"/>
\t\t\t<button id="Static" label="no callbacks"/>
\t\t\t<splitButton id="S1" getEnabled="cb">
\t\t\t\t<button id="S1Main"/>
\t\t\t\t<menu id="M1"><button id="Inner" getLabel="cb"/></menu>
\t\t\t</splitButton>
\t\t\t<button idMso="ReviewNewComment" getVisible="cb"/>
\t\t\t<control idQ="x:Q1" getVisible="cb"/>
\t\t\t<button id="P1" getPressed="cb" getImage="cb"/>
\t\t\t<button id="ImgOnly" getImage="cb"/>
\t\t</group>
\t\t<group id="G2" label="Empty"><button id="E1"/></group>
\t\t<group idMso="GroupClipboard"><button id="InBuiltIn" getVisible="cb"/></group>
\t</tab></tabs></ribbon>
</customUI>
"""


def read(p):
    with open(p, "rb") as f:
        return f.read()


class Gen(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()
        self.xml = os.path.join(self.d, "customUI.xml.txt")
        self.write_xml(FIXTURE % NS2009)
        self.out = os.path.join(self.d, "Ribbon_Map.bas")

    def tearDown(self):
        shutil.rmtree(self.d, ignore_errors=True)

    def write_xml(self, text):
        with open(self.xml, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)

    def run_gen(self, *extra, out=None, date="26-12-08"):
        return grm.main(["--xml", self.xml, "--out", out or self.out, "--date", date] + list(extra))

    # ------------------------------------------------------------ reading
    def test_map_lists(self):
        m = grm.read_map(FIXTURE % NS2009, tuple(grm.GETTERS_DEFAULT.split(",")))
        self.assertEqual([g for g, _, _ in m], ["G1", "G2"])        # idMso group left out
        self.assertEqual(m[0][1], ["B1", "S1", "Inner", "P1"])     # nested, document order
        self.assertEqual(m[0][2], ["ReviewNewComment"])            # idMso children apart
        self.assertEqual(m[1][1], [])
        self.assertEqual(m[1][2], [])

    def test_namespace_2006(self):
        m = grm.read_map(FIXTURE % NS2006, tuple(grm.GETTERS_DEFAULT.split(",")))
        self.assertEqual(m[0][1], ["B1", "S1", "Inner", "P1"])

    def test_getters_option(self):
        m = grm.read_map(FIXTURE % NS2009, ("getImage",))
        self.assertEqual(m[0][1], ["P1", "ImgOnly"])

    # ------------------------------------------------------------ map module
    def test_map_module(self):
        self.assertEqual(self.run_gen(), 0)
        b = read(self.out)
        self.assertEqual(b.count(b"\r\n"), b.count(b"\n"))          # CRLF only
        t = b.decode("cp1252")
        self.assertIn('Attribute VB_Name = "Ribbon_Map"', t)
        self.assertIn("' Version: 1.0", t)
        self.assertIn('Ids = "G1,G2"', t)
        self.assertIn('Ids = "B1,S1,Inner,P1"', t)
        self.assertIn('Ids = "ReviewNewComment"', t)
        self.assertNotIn('Case "G2"', t)                            # no children, no Case
        self.assertIn("Public Function RibbonGroupChildrenMso(", t)

    def test_lint_clean(self):
        self.assertEqual(self.run_gen(), 0)
        xml_out = os.path.join(self.d, "Ribbon_Xml.bas")
        self.assertEqual(self.run_gen("--kind", "xml", out=xml_out), 0)
        r = subprocess.run([sys.executable, os.path.join(HERE, "vba_lint.py"), self.out, xml_out],
                           capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertIn("0 with warnings", r.stdout)

    def test_long_id_list_is_split(self):
        kids = "".join('<button id="Button%03dWithALongName" getVisible="cb"/>' % i for i in range(80))
        self.write_xml('<customUI xmlns="%s"><ribbon><tabs><tab id="T"><group id="G">%s</group>'
                       '</tab></tabs></ribbon></customUI>' % (NS2009, kids))
        self.assertEqual(self.run_gen(), 0)
        lines = read(self.out).decode("cp1252").split("\r\n")
        self.assertTrue(all(len(l) < 1000 for l in lines))
        self.assertTrue(any(l.strip().startswith("Ids = Ids & ") for l in lines))
        ids = "".join(l.split('"')[1] for l in lines
                      if l.strip().startswith("Ids = ") and "Button" in l)
        self.assertEqual(ids.split(","), ["Button%03dWithALongName" % i for i in range(80)])

    # ------------------------------------------------------------ xml module
    def test_xml_module(self):
        xml_out = os.path.join(self.d, "Ribbon_Xml.bas")
        src = FIXTURE % NS2009
        src = src.replace('label="Empty"', 'label="Tab\there ✓"')
        src = src.replace('<button id="E1"/>', '<button id="E1" label="%s"/>' % ("x" * 2000))
        self.write_xml(src)
        self.assertEqual(self.run_gen("--kind", "xml", out=xml_out), 0)
        t = read(xml_out).decode("cp1252")
        lines = t.split("\r\n")
        self.assertTrue(all(len(l) < 1000 for l in lines))
        self.assertIn('label=""One &quot;quoted&quot;""', t)          # quotes doubled
        self.assertIn('"Tab" & vbTab & "here " & ChrW(10003)', t)       # TAB and non-cp1252
        self.assertNotIn("\t", t)                                       # indentation gone
        self.assertIn("Public Function RibbonXmlText() As String", t)
        # rebuild the text the VBA would return and compare with the source
        body = t.split(grm.MARK)[1]
        rebuilt = []
        for l in body.split("\r\n"):
            s = l.strip()
            if s.startswith("s = s & "):
                rebuilt.append(self.eval_vba(s[len("s = s & "):]))
        expected = "".join(l.strip(" \t") + "\r\n" for l in src.split("\n")[:-1])
        self.assertEqual("".join(rebuilt), expected)

    @staticmethod
    def eval_vba(expr):
        """Evaluate the few VBA string forms the generator writes."""
        out, i = [], 0
        while i < len(expr):
            if expr.startswith(" & ", i):
                i += 3
            elif expr[i] == '"':
                j, buf = i + 1, []
                while True:
                    if expr[j] == '"' and expr[j + 1:j + 2] == '"':
                        buf.append('"')
                        j += 2
                    elif expr[j] == '"':
                        break
                    else:
                        buf.append(expr[j])
                        j += 1
                out.append("".join(buf))
                i = j + 1
            elif expr.startswith("vbCrLf", i):
                out.append("\r\n")
                i += 6
            elif expr.startswith("vbTab", i):
                out.append("\t")
                i += 5
            elif expr.startswith("ChrW(", i):
                j = expr.index(")", i)
                out.append(chr(int(expr[i + 5:j])))
                i = j + 1
            else:
                raise AssertionError("unexpected VBA at %r" % expr[i:])
        return "".join(out)

    # ------------------------------------------------------------ check and versions
    def test_check(self):
        self.assertEqual(self.run_gen("--check"), 1)                   # missing
        self.assertEqual(self.run_gen(), 0)
        self.assertEqual(self.run_gen("--check"), 0)                   # matches
        before = read(self.out)
        self.write_xml((FIXTURE % NS2009).replace('<button id="B1" getVisible="cb"/>', ""))
        self.assertEqual(self.run_gen("--check"), 1)                   # XML changed
        self.assertEqual(read(self.out), before)                       # --check writes nothing

    def test_check_sees_hand_edit_of_generated_part(self):
        self.assertEqual(self.run_gen(), 0)
        t = read(self.out).replace(b'"B1,S1,Inner,P1"', b'"B1,S1,Inner"')
        with open(self.out, "wb") as f:
            f.write(t)
        self.assertEqual(self.run_gen("--check"), 1)

    def test_check_ignores_header_edit(self):
        self.assertEqual(self.run_gen(), 0)
        t = read(self.out).replace(b"' Description:", b"' Description:\r\n'   (a note)")
        with open(self.out, "wb") as f:
            f.write(t)
        self.assertEqual(self.run_gen("--check"), 0)

    def test_regenerate_bumps_version(self):
        self.assertEqual(self.run_gen(), 0)
        self.assertEqual(self.run_gen(date="26-12-09"), 0)             # unchanged: no bump
        self.assertIn(b"' Version: 1.0", read(self.out))
        self.write_xml((FIXTURE % NS2009).replace('<button id="B1" getVisible="cb"/>', ""))
        self.assertEqual(self.run_gen(date="26-12-10"), 0)
        t = read(self.out).decode("cp1252")
        self.assertIn("' Version: 1.1", t)
        log = t.split("' Change Log:")[1]
        self.assertLess(log.index("v1.1 - 26-12-10"), log.index("v1.0 - 26-12-08"))
        self.assertIn("changed G1", log)
        self.assertEqual(self.run_gen("--check"), 0)

    def test_module_name_too_long(self):
        with self.assertRaises(SystemExit):
            self.run_gen(out=os.path.join(self.d, "A_Module_Name_Far_Too_Long.bas"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
