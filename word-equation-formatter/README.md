# Word Equation Formatter

I wanted to check the digits and decimal separators in my thesis without opening each equation in turn. This VBA macro works on native Word equations.

> **Experimental:** Always work on a copy. The macro has not been tested in desktop Word by the project authoring environment. The illustrations below are instructional diagrams, not screenshots or evidence of successful execution.

## What does it do?

Start on a copy. Compare one decimal, one fraction and one exponent with the original before you use the result.

<div dir="rtl" lang="fa">

اگر مسئله‌ات رقم‌ها و ممیز داخل فرمول‌های ورد است، اول روی کپی سند امتحان کن. یک عدد اعشاری، یک کسر و یک توان را با اصل سند مقایسه کن. این ابزار روی عکس فرمول کار نمی‌کند.

</div>

| Item | Before | Intended result |
| --- | --- | --- |
| Digits | `25.75` | `۲۵/۷۵` |
| Decimal separator | `.` or `٫` | `/` |
| Latin letters | Math/default font | Times New Roman |
| Digits and decimal slash | Default font | B Nazanin |
| Italic formatting | Italic | Upright |

![Expected results and verification](v1.0.0/docs/images/verification.svg)

## How it works

![Four-step workflow](v1.0.0/docs/images/workflow.svg)

The macro visits the equations available through Word's native equation collection and edits individual characters. It does not intentionally rebuild entire equations or edit ordinary document text. Nevertheless, complex mathematical structures and right-to-left rendering require manual verification.

## 1. What you need

- Microsoft Word desktop for Windows (not Word Online or mobile Word).
- Times New Roman and B Nazanin installed on Windows. The fonts are not included. Obtain B Nazanin from a legitimate source.
- Permission to run trusted VBA macros. No extra VBA libraries, Python or internet connection are required for formatting.
- A backup copy of your document.

To check fonts, open Word, select the Home tab and search for each font in the font dropdown.

## 2. Get the macro

On GitHub, click **Code > Download ZIP**, then right-click the downloaded archive in Windows Explorer and choose **Extract All**. If you already have the ZIP, just extract it. Find `word-equation-formatter/v1.0.0/EquationFormatter.bas` inside the extracted repository. This is the macro file; you do not need to double-click it.

## 3. Install and run it

![Illustrated installation steps](v1.0.0/docs/images/installation.svg)

1. Open a copy of your Word document. To keep the macro inside that document, use **File > Save As** and choose **Word Macro-Enabled Document (*.docm)**.
2. Press **Alt + F11** (some laptops also require Fn). This opens the Visual Basic Editor.
3. In the Project Explorer on the left, select the project belonging to your document. If the panel is hidden, press **Ctrl + R**.
4. In the editor, choose **File > Import File**. Browse to `EquationFormatter.bas` and click Open. A module named EquationFormatter should appear under Modules.
5. Press **Alt + F11** to return to Word. Make sure your intended document copy is active.
6. Press **Alt + F8**, select `FormatAllEquations` and click **Run**. If necessary, choose the current document in the Macros in dropdown.
7. Wait for the message showing the number of equations processed. This count does not prove that every formatting change succeeded.
8. Inspect the results before saving. Keep the original document unchanged.

If you prefer to reuse the macro across documents, you can import it into the Normal project instead, provided your Word configuration permits that. Only run code you trust; do not disable macro security globally.

## 4. Try a small example first

Create a blank Word document. Press **Alt + =** to insert a native equation and type `E = 25.75`. Create a second equation containing a fraction or exponent using the Equation ribbon. Add ordinary text containing `25.75` outside the equations. Save a copy and run the macro.

Check that the equation digits are Persian, the decimal slash appears in the intended order, and ordinary text is unchanged. Check the actual font and upright style in Word. Inspect the fraction and exponent for damage. See [the full test checklist](v1.0.0/TESTING.md).

## 5. Troubleshooting

| Problem | What to try |
| --- | --- |
| Alt + F11 does not work | Use Developer > Visual Basic, or try the Fn key. Enable Developer through File > Options > Customize Ribbon if needed. |
| Macro is missing | Check the selected project and confirm the BAS file was imported. |
| Macro is blocked | Review Word's Trust Center settings or contact your administrator. Do not enable all macros globally. |
| Zero equations processed | Confirm the document contains native Word equations, not pictures or legacy equation objects. |
| Font or italic does not change | Word can override ordinary formatting in math zones. This version cannot guarantee the requested math style. |
| Digits appear reversed or an equation changes unexpectedly | Stop and close the working copy without saving. Retain the original. |
| B Nazanin is missing | Install a legitimate copy of the font before running. |

## 6. Known limitations

This is an experimental range-based implementation, not a validated OMML transformation. Word can override font and italic settings in math zones. Character replacement may affect equation structure or bidirectional rendering. A period between digits may be a multiplication mark rather than a decimal point. Existing division slashes are styled as numbers. Only equations exposed by ActiveDocument.OMaths are processed; other stories and legacy equation objects are not explicitly traversed. No per-equation confirmation. Thousands grouping is not implemented. Test on a copy before production use.

## 7. Files in this project

| File | Purpose |
| --- | --- |
| `EquationFormatter.bas` | VBA macro to import into Word |
| `README.md` | This illustrated guide |
| `TESTING.md` | Manual verification checklist |
| `docs/images/` | Local SVG instructional diagrams |
| `.gitignore` | Excludes selected temporary and Word files |

## 8. Publishing your own copy to GitHub (optional)

Ordinary users can skip this section. If you have the separate publishing BAT, place it next to the ZIP, install [Git](https://git-scm.com/download/win) and [GitHub CLI](https://cli.github.com/), and sign in using `gh auth login` in Command Prompt. Run the BAT and enter a new repository name. It creates a private repository; it does not update an existing repository. The extraction folder must not already exist. Review any error messages before retrying.

## Verification status

The documentation and archive contents can be checked independently. Actual macro execution in Word and publishing on Windows have not been verified. See [TESTING.md](v1.0.0/TESTING.md).
