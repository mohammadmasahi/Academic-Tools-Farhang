# Changelog

## 0.1.0 — 2026-12-28 (preview)
- Package supplied AI-assisted VBA module separately from existing Farhang tools.
- Replace locale-dependent VBA literals with ASCII-safe Unicode decoding.
- Use document-specific toggle button state, select the candidate in interactive review, and restore screen updating.
- Replace unsupported SaveCopyAs approach with a prompted save and unique local file copy; abort when required backup fails.
- Group changes into Word Undo, avoid modifying Track Changes settings, and guard protected/mixed-language paragraphs.
- Make text-changing categories opt-in; add simple decimal-token safeguards.
- Add bilingual documentation, scoped BSD-3-Clause license, source integrity checks and Word verification checklist.
