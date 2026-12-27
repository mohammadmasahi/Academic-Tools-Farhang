"""Static checks only. Run TestEquationTableReview in desktop Word too."""
from pathlib import Path
import unittest

code = Path(__file__).with_name('EquationTableReview.bas').read_text('ascii')
review = code.split('Public Sub ReviewEquationTables()')[1].split('End Sub')[0]

class Checks(unittest.TestCase):
    def test_scope(self):
        for token in ('t.NestingLevel <> 1', 't.Rows.Count <> 1', 't.Columns.Count <> 2',
                      'MathOnly(y)', 'MathOnly(x)', 'NumberOK(x.Text)', 'NumberOK(y.Text)'):
            self.assertIn(token, code)

    def test_confirmation(self):
        self.assertIn('vbDefaultButton2', review)
        self.assertLess(review.index('If answer = vbYes'), review.index('t.Borders.Enable = False'))
        self.assertIn('If answer = vbCancel Then Exit For', review)

    def test_content_preserved(self):
        for token in ('.Text =', '.Delete', '.Unlink', '.Save', '.Update', '.Activate', '.DoVerb'):
            self.assertNotIn(token.lower(), code.split('Public Sub TestEquationTableReview')[0].lower())

    def test_math_types(self):
        self.assertIn('r.OMaths.Count = 1', code)
        self.assertIn('wdInlineShapeEmbeddedOLEObject', code)
        self.assertIn('CompactLabel(a.Text & z.Text)', code)

if __name__ == '__main__':
    unittest.main()
