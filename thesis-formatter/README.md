# Thesis Formatter

[فارسی](README.fa.md) · [License](LICENSE) · [Changelog](CHANGELOG.md)

![Word VBA](https://img.shields.io/badge/Word-VBA-185ABD?logo=microsoftword&logoColor=white)
![Windows](https://img.shields.io/badge/Platform-Windows-0078D4?logo=windows&logoColor=white)
[![Releases](https://img.shields.io/badge/Preview-Releases-8250DF?logo=github&logoColor=white)](https://github.com/mohammadmasahi/Academic-Tools-Farhang/releases)

A Persian academic-document formatting macro for Microsoft Word desktop, developed with AI assistance by Mohammad Masahi. It runs locally and makes no network requests.

**v0.1.0 preview:** static checks only. Compilation and execution in Microsoft Word desktop are not yet verified.

## Features
- Optional ZWNJ (half-space) suggestions, Persian digits, Arabic letter normalization, punctuation and repeated-space cleanup.
- Optional decimal dot or Arabic decimal separator to slash, with simple numeric-token guards.
- Step-by-step review (selects the candidate and shows before/after) and automatic mode.
- Category highlighting, document-specific preferences, local backup and a grouped Undo record.
- Main-story text only; skips non-Persian paragraphs, protected document structures, existing revisions, content controls, plain URL/email markers, and paragraphs with fields, hyperlinks or equations.
- Preserves the existing Persian NimFaseleh and equation tools; this is a separate module.

## Install on Word for Windows (desktop, Word 2013+)
1. Use a disposable saved local copy of your document. Save as .docm if storing macros in the document.
2. Open Word and press Alt+F11. Use **File > Import File** and select [ThesisFormatter.bas](src/ThesisFormatter.bas). Remove an older same-named module first if one exists.
3. Choose **Debug > Compile VBAProject**. If it reports an error, stop and send the error and line to the maintainer.
4. Choose **Developer > Macros**, run `InstallThesisFormatter`, then look for the command bar under Add-ins. Alternatively run `RunStepByStep` from the Macros dialog.
5. Turn on the desired categories in Settings. All text-changing categories are off by default. Backup and highlighting are on by default.
6. Start with step-by-step on a test copy. Use automatic mode only once the suggested edits are appropriate. Never enable all macros globally; use your organization's trusted publisher/location process.

The importable .bas is ASCII with Unicode strings decoded at runtime (no code-page conversion needed). Source is not signed; do not lower Word's global macro security.

## Limitations
Rules are heuristics, not a Persian grammar checker. In mixed Persian/Latin text, numbers in citations, identifiers, units, dates and references may still be changed when the applicable category is enabled. Decimal slash is a thesis-specific visual convention; Word's RTL display depends on direction and fonts. Verify decimal order manually. No thousands grouping, equation formatting, headers/footers, footnotes or text-box formatting is performed. Existing highlight colors can be overwritten; ClearAllHighlights removes **all** body highlights. If tracking changes is enabled, formatting stops. Backup requires a saved local document; saving unsaved changes requires confirmation. Cancel preserves changes made up to that point; Undo or the backup restores them.

## Test
Run `python tests/test_source.py` from this folder for static checks. Follow [the manual verification checklist](docs/WORD-TESTS.md) before publishing a stable release.
