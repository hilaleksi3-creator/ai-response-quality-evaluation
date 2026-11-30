# Packaged version validation

Personal portfolio export prepared on 30 November 2026. Questions and answers are AI-generated synthetic examples; both scoring passes are AI-assisted Draft judgments.

The package is generated from a separate copy of the source project. Original project files are preserved. Data contents, scores, preferences, and justifications are unchanged; output filenames and presentation wording are adapted for the portfolio package.

Verification is performed on the actual extracted ZIP: run the builder, run the 19-case pytest validation suite, reopen CSV/XLSX/PDF/PNG files, reconcile counts and means, and scan the allowlisted package for excluded folders, credential patterns, and personal workstation paths. The PDF is rendered for visual checks. The workbook is rendered and its Summary formulas are recalculated in a separate engine.

Expected baseline: 10 question records, 20 synthetic answers, 100 criterion scores per pass; preference counts A=4, B=5, Tie=1. The second pass differs in nine criterion scores across six questions, with identical preferences.

Limits: no independent human evaluation or real-model benchmark; no native Microsoft Excel UI test. Formula caches may be empty in noncalculating preview tools until Excel recalculates on open. The fixed Q01-Q10 contract and 2-11 spreadsheet ranges require adaptation before adding records.
