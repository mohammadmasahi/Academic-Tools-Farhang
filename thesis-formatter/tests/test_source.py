"""Static source checks only; not a VBA compiler or Word runtime test."""
from pathlib import Path
import re, unittest
P = Path(__file__).resolve().parents[1] / "src" / "ThesisFormatter.bas"
S = P.read_bytes().decode("ascii")
class SourceTests(unittest.TestCase):
    def test_import_metadata(self):
        self.assertTrue(S.startswith('Attribute VB_Name = "ThesisFormatter"'))
        self.assertRegex(S, r"(?m)^Option Explicit\r?$")
        self.assertLess(max(map(len,S.splitlines())),1023)
    def test_procedure_balance(self):
        self.assertEqual(len(re.findall(r"(?im)^(?:Private|Public) Sub ",S)),len(re.findall(r"(?im)^End Sub\r?$",S)))
        self.assertEqual(len(re.findall(r"(?im)^(?:Private|Public) Function ",S)),len(re.findall(r"(?im)^End Function\r?$",S)))
        self.assertEqual(len(set(re.findall(r"(?im)^(?:Private|Public) (?:Sub|Function) (\w+)",S))),len(re.findall(r"(?im)^(?:Private|Public) (?:Sub|Function) ",S)))
    def test_unicode(self):
        literals=re.findall(r'U16\("([A-F0-9]+)"\)',S)
        self.assertGreater(len(literals),50)
        decoded=[bytes.fromhex(x).decode("utf-16-be") for x in literals]
        self.assertIn("تنظیمات",decoded)
        self.assertIn("می",decoded)
        self.assertIn("ها",decoded)
    def test_safety_guards(self):
        for phrase in ['fso.CopyFile doc.FullName, backupPath, False','If Not TryCreateBackup() Then Exit Sub','If ActiveDocument.TrackRevisions Then','r.ContentControls.Count','r.OMaths.Count','Application.UndoRecord.StartCustomRecord','Application.ScreenUpdating = priorScreen','IsStandaloneDecimal(s, i)']:
            self.assertIn(phrase,S)
        self.assertNotIn('ActiveDocument.SaveCopyAs',S)
        self.assertNotIn('msoControlCheckBox',S)
    def test_project_license(self):
        self.assertIn('BSD 3-Clause', (P.parents[1]/'LICENSE').read_text())
if __name__=="__main__":unittest.main()
