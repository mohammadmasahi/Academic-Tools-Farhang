# Word desktop verification (manual, not yet executed)

Run on a disposable local document. Save and retain the original. Record Word version, Windows version, language and test result.

| Check | Expected |
|---|---|
| Import .bas on non-Persian Windows; Debug > Compile VBAProject | No compile errors; Persian UI readable |
| Install / remove toolbar; click option twice | Add-ins toolbar appears; option state toggles and persists for document |
| Start with no categories selected | No text changes |
| Enable digit conversion; text «عدد 123 و ٤٥٦» | «عدد ۱۲۳ و ۴۵۶»; numeric sequence unchanged |
| Decimal category: «اندازه 12.34» | Slash inserted between integer/fraction; inspect visual RTL ordering |
| «نسخه 1.2.3» and «نشانی 192.168.1.1» | Decimal pass does not replace multi-dot separators |
| Half-space «می رود»، «کتاب ها» | Review first; suggested changes highlighted |
| «كتاب يک» | Arabic Kaf/Ya normalized when letters enabled |
| Multiple spaces and punctuation | Only enabled category changes |
| Actual field, link, equation, revision, or content control in paragraph | Whole paragraph skipped; object preserved |
| English-only reference, URL/email paragraph | Skipped |
| Step-by-step Yes, No, Cancel | Candidate selected; Yes changes, No skips, Cancel stops further edits |
| Toggle Track Changes on | Formatting stops; tracking unchanged |
| Backup enabled, locally saved document | Unique backup created; same file size; failures abort |
| Undo after run | One grouped undo restores text edits (verify) |
| Table and text with surrogate pairs, footnote, header | Test table integrity and Unicode offsets; footnote/header unchanged |
| Cancel or force an editing error | Screen update restored; partial changes reported |
| Clear highlights | Only use deliberately; removes pre-existing and new body highlights |
