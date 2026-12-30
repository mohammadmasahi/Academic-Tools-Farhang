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
    def test_terminal_stop(self):
        body=S.split("Private Function IsStandaloneDecimal")[1].split("End Function")[0]
        self.assertIn('If c = "." Then', body)
        self.assertIn('If b + 1 < Len(s) Then', body)
        self.assertRegex(body, r'Select Case Mid\$\(s, b \+ 2, 1\)\s+Case " ", vbTab, vbCr, vbLf, ChrW\(160\), ChrW\(11\)')
        self.assertRegex(body, r'Case Else\s+Exit Function\s+End Select')
    def test_number_chain_guards(self):
        body=S.split("Private Function IsStandaloneDecimal")[1].split("End Function")[0]
        self.assertEqual(body.count('IsWordChar(c) Or IsDecimalSeparator(c) Or c = "/" Or c = "," Or c = ChrW(&H66C)'), 2)
        self.assertIn('c = Mid$(s, a - 1, 1)',body)
        self.assertIn('c = Mid$(s, b + 1, 1)',body)
    def test_word_cases(self):
        self.assertIn("Public Sub TestDecimalBoundaries()", S)
        body=S.split("Public Sub TestDecimalBoundaries()")[1].split("End Sub")[0]
        self.assertEqual(body.count("If Not IsStandaloneDecimal("),4)
        self.assertEqual(body.count("If IsStandaloneDecimal("),5)
        self.assertNotIn("ActiveDocument", body)
    def test_project_license(self):
        self.assertIn('BSD 3-Clause', (P.parents[1]/'LICENSE').read_text())
if __name__=="__main__":unittest.main()
