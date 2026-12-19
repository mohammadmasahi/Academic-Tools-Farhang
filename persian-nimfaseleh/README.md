# Persian NimFaseleh for Word

اصلاح نیم‌فاصله فارسی در Word ویندوز | Persian zero-width non-joiner (U+200C) correction.

**Current version:** [1.0.0](v1.0.0/)

## Features / امکانات
- Review mode: approve or reject individual suggestions.
- Automatic mode: 763 selected compounds and 9 plural suffix patterns.
- Works on a separate DOCX copy; excludes protected or complex content as described in the guide.
- واژه‌نامه تألیفی و قاعده‌محور؛ فایل TSV نمایشی است و تغییر آن کد را تغییر نمی‌دهد.

## Installation / نصب
1. Create a separate DOCM host in desktop Word for Windows.
2. Press Alt+F11, select the host project and import [NimFaseleh.bas](v1.0.0/NimFaseleh.bas).
3. Save and keep the host open. Open the target DOCX and press Alt+F8.
4. Select `NimFaseleh_Review` (recommended for theses) or `NimFaseleh_Auto`.
5. Confirm the output copy and inspect it using Review > Compare.

[راهنمای کامل فارسی](v1.0.0/Guide-FA.txt) · [Dictionary](v1.0.0/Dictionary.tsv) · [Custom vocabulary template](v1.0.0/NimFaseleh-User.txt)

## Limitations / محدودیت‌ها
The macro has not been runtime-tested in Microsoft Word. It does not provide complete grammatical analysis. Pagination may change. The dictionary is not an official Academy dictionary. See the guide for exclusions and source notes.
