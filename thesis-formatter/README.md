<p align="right"><a href="README.fa.md">فارسی</a></p>

# Thesis Formatter

I used AI to draft the macro and ChatGPT to help revise the code, tests and guides. The idea is to review repeated edits in Persian text without accepting every suggestion at once. The macro runs locally in Word for Windows. Version 0.1.0 is a preview. Compilation and runtime checks in Word are still pending.

## Try it on one short document

1. Save a local test copy. Use a DOCM file if the macro will live in the document.
2. Press Alt+F11 and use **File > Import File** to import [ThesisFormatter.bas](src/ThesisFormatter.bas). Resolve any earlier module with the same name first. Choose **Debug > Compile VBAProject**. Stop if Word reports an error.
3. Press Alt+F8 and run `InstallThesisFormatter`. Look under **Add-ins**. Enable one kind of edit in Settings. Text edits start off. Backup and highlighting start on.
4. Run `RunStepByStep`. **Yes** applies the edit, **No** skips it and **Cancel** stops the review. Earlier edits remain. Review the result before trying `RunAutomatic`.

You can check half-spaces, Arabic letter forms, digits, decimal separators, punctuation and repeated spaces separately. The rules can also match references or dates. Check right-to-left numbers in Word. For equations, use the [separate equation tool](../word-equation-formatter/).

The macro works on main-body paragraphs with Persian letters and skips paragraphs with fields, hyperlinks, equations or tracked edits. It stops while Track Changes is on. A required backup must succeed first. Saving unsaved edits requires confirmation. Highlighting may replace existing colors. **ClearAllHighlights removes all body highlights**, including your own.

The module is unsigned. Keep Word's macro security settings in place. The ASCII source reconstructs Persian strings at runtime. To check the source, run `python tests/test_source.py` from this folder, then use the [manual Word checklist](docs/WORD-TESTS.md).

[Download the preview](https://github.com/mohammadmasahi/Academic-Tools-Farhang/releases/tag/thesis-formatter-v0.1.0) · [BSD 3-Clause license](LICENSE) · [Changes](CHANGELOG.md)
