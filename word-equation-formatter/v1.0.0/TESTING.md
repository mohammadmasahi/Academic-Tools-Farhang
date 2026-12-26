# Manual acceptance tests

Run in desktop Word on a disposable document containing native equations.

| Input | Expected logical text |
|---|---|
| E = 25.75 | E = ۲۵/۷۵ |
| X = 0.003 | X = ۰/۰۰۳ |
| K = ۱۲٫۳۵ | K = ۱۲/۳۵ |
| A = ١٢.٥ | A = ۱۲/۵ |

- Inspect Latin letters and numeric font settings and actual rendering.
- Check italic removal including native math italic.
- Compare fractions, matrices, roots, subscripts and superscripts before and after.
- Check visual digit order in RTL and LTR paragraphs.
- Verify ordinary document text remains unchanged.
- Check a second execution for unintended changes.
- Test multiplication dots and division slashes separately.

Status: manual tests pending; no Word runtime available during packaging.
