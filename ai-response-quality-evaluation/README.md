# AI Response Quality Evaluation

Personal portfolio project using AI-generated synthetic questions and responses.
All evaluation judgments remain Draft. No customer work, independently measured model performance, or independently human-reviewed rating is claimed. A and B are anonymous synthetic answer groups, not actual models.

## What this project demonstrates

- Ten English questions and twenty synthetic answers across Python, Pandas, SQL, General Knowledge, and Logic (two questions per category).
- Five criteria scored 1-5: accuracy, helpfulness, clarity, instruction_following, and completeness.
- A/B/Tie preferences with concrete English comparisons of both answers.
- Strict input validation, a one-to-one ID join, and repeatable CSV, Excel, and PDF generation.
- Two AI-assisted draft evaluation passes. The second pass was made with access to the original scores; it is not independent human evaluation.

## Quick start: Windows PowerShell

Requires Python 3.10+ and a compatible TrueType font pair. From the extracted project folder:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe scripts\build_outputs.py
.\.venv\Scripts\python.exe -m pytest -q
```

No activation-policy change is required. Dependencies are pandas, openpyxl, reportlab, and pytest; they are installed rather than bundled. The generation step uses local data and needs no API keys or AI service calls. Package installation requires access to the package index. Close any output files open in Excel or a PDF editor before rebuilding.

On macOS/Linux, use `.venv/bin/python` in place of the Windows executable. The script searches Windows Arial and Linux DejaVu Sans regular/bold pairs. For another location set `AI_QUALITY_FONT` and `AI_QUALITY_BOLD_FONT` to two valid .ttf paths. Missing fonts produce an actionable error. No font binaries are distributed in this ZIP.

## Outputs

| File | Content |
| --- | --- |
| outputs/Project_Report.pdf | Project overview, methodology, all 25 rubric level definitions, all ten first-pass evaluations, second-pass comparison, results, and limitations. |
| outputs/Evaluation_Results.xlsx | Summary, Evaluations, Rubric, My Review; filtered tables, frozen headers, wrapped text, score/preference validation, live summary formulas. |
| outputs/Dataset.csv | One-to-one merge of the question/answer dataset and first-pass ratings. |
| outputs/summary.json | First-pass preference counts and criterion means. |
| assets/Portfolio_Cover.png | AI-generated illustrative cover; not a screenshot of measured performance. |
| Upwork_Description.txt | English title, role, description, suggested skills, and proposal introduction. |

The standalone Dataset.csv distributed outside the ZIP is the original five-column question/response dataset. Inside the source package, it is `data/evaluation_dataset.csv`. The merged `outputs/Dataset.csv` additionally includes the first-pass ratings. The distinction is intentional and documented here.

## Source schema and review provenance

- `data/evaluation_dataset.csv`: question_id, category, question, response_a, response_b. Stable unique IDs Q01-Q10; UTF-8 with quoted multiline fields.
- `data/evaluation_results.csv`: question_id, five a_ score columns and five b_ score columns, preferred_response, justification, review_status. This is the original AI-assisted sample pass.
- `data/my_review.csv`: the same schema for the completed AI-assisted second pass. The name is retained for compatibility; it does not imply the portfolio owner's independent review.
- `data/rubric.md` and `data/rubric_levels.json`: the portfolio rubric and machine-readable level definitions. It is not the official rubric of any company.
- `data/ai_review_notes.md`: reasons for the nine revised criterion scores across six questions. All ten preferences agree between passes.

Summary, merged CSV, and PDF result statistics use the first pass: A=4, B=5, Tie=1. My Review contains the second pass; it does not feed the first-pass Summary. All records remain Draft. Accuracy 1-2 represents a serious error; preference prioritizes central correctness over descriptive totals.

## Data validation and tests

The script rejects missing columns, duplicate/missing/unexpected IDs, empty question or answer fields, invalid category counts, invalid first-pass scores, invalid preferences, empty first-pass justification, and non-Draft status. The second-review validator permits partial blanks but validates supplied scores/preferences; the delivery fixture test additionally requires the included second pass to be complete and attributed.

Run the builder before the tests because export tests inspect the generated files. The validation suite contains 19 test cases. They verify defined data/export behaviors and do not establish that every qualitative judgment is correct. Excel formulas were also recalculated in a separate spreadsheet engine. Native Microsoft Excel UI behavior was not tested.

## Editing and rebuilding

Edit source CSVs and rerun the builder. Spreadsheet edits are not synchronized back to source CSVs and may be overwritten on rebuild. `--output-dir PATH` changes the destination. The script never changes its input files. It overwrites its named outputs, so back up changes made directly to output files.

This demonstration intentionally has a fixed ten-question contract and Summary ranges 2-11. Expanding it requires changing the ID/category contract, Excel ranges, hard-coded narrative counts, report design, and fixture expectations. When revising the rubric, keep rubric.md and rubric_levels.json synchronized.

## Reproducibility and sharing

This source package contains no virtual environment, dependency libraries, cache folders, Git history, credentials, personal contact details, or private workstation paths. The sample addresses in the question examples are fictional. The cover is generated illustrative artwork. No contact links or real client identities are included.

See VALIDATION.md for the packaged-version checks. Draft status is a data/review label and is retained in this portfolio export; it is not Upwork's publication setting. Independent human review and owner approval remain pending.
