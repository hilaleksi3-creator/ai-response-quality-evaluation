# Response Quality Evaluation Portfolio

A personal portfolio project demonstrating a structured workflow for comparing the quality of two answers to the same question.

![AI Response Quality Evaluation](ai-response-quality-evaluation/assets/Portfolio_Cover.png)

## Project

[AI Response Quality Evaluation](ai-response-quality-evaluation/README.md) includes:

- Ten AI-generated synthetic questions and twenty synthetic answers across Python, Pandas, SQL, General Knowledge, and Logic.
- A five-criterion rubric: accuracy, helpfulness, clarity, instruction following, and completeness.
- Two AI-assisted draft review passes with scores, A/B/Tie preferences, and English justifications.
- Input validation, one-to-one dataset joins, and repeatable CSV, Excel, and PDF generation.
- A 19-case test suite covering validation and output behaviors.

## Preview the deliverables

- [Project report](ai-response-quality-evaluation/outputs/Project_Report.pdf)
- [Evaluation workbook](ai-response-quality-evaluation/outputs/Evaluation_Results.xlsx)
- [Question and response dataset](ai-response-quality-evaluation/data/evaluation_dataset.csv)
- [Merged first-pass dataset](ai-response-quality-evaluation/outputs/Dataset.csv)
- [Rubric](ai-response-quality-evaluation/data/rubric.md)
- [Second-review explanation](ai-response-quality-evaluation/data/ai_review_notes.md)

## Run locally

Requires Python 3.10+; see the project README for font requirements and platform-specific setup.

```powershell
cd ai-response-quality-evaluation
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe scripts\build_outputs.py
.\.venv\Scripts\python.exe -m pytest -q
```

## Scope and provenance

This is a personal portfolio exercise, not client work or a real-model benchmark. The questions, responses, cover illustration, and draft assessments were prepared with AI assistance. A/B are synthetic response groups. The second pass had access to the first-pass ratings and is not independent human review. Draft labels remain visible.

The initial evaluation prefers A four times, B five times, and records one tie. These counts describe only the constructed sample. Automated checks do not establish real-world model superiority or independently validate every qualitative judgment.

No credentials, virtual environments, installed libraries, Git history from another project, or personal working notes are included.
