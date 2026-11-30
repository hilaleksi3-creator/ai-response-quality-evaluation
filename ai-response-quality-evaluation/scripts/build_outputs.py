"""Validate CSV inputs and regenerate the Draft portfolio deliverables."""
from pathlib import Path
from collections import Counter
from xml.sax.saxutils import escape
import argparse
import json
import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table as ExcelTable, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

ROOT = Path(__file__).resolve().parents[1]
CRITERIA = ['accuracy', 'helpfulness', 'clarity', 'instruction_following', 'completeness']
SCORES = [f'{g}_{c}' for g in ['a', 'b'] for c in CRITERIA]
DATA_COLS = ['question_id', 'category', 'question', 'response_a', 'response_b']
RESULT_COLS = ['question_id'] + SCORES + ['preferred_response', 'justification', 'review_status']
IDS = {f'Q{i:02d}' for i in range(1, 11)}
CATEGORIES = {'Python', 'Pandas', 'SQL', 'General Knowledge', 'Logic'}


def require_columns(frame, columns, label):
    missing = set(columns) - set(frame.columns)
    if missing:
        raise ValueError(f'{label}: missing columns: {sorted(missing)}')


def validate_ids(frame, label):
    if frame.question_id.isna().any() or frame.question_id.astype(str).str.strip().eq('').any():
        raise ValueError(f'{label}: missing question_id')
    if frame.question_id.duplicated().any():
        raise ValueError(f'{label}: duplicate question_id')
    if set(frame.question_id) != IDS:
        raise ValueError(f'{label}: missing or unexpected question IDs; expected Q01-Q10')


def validate_and_merge(dataset, results):
    require_columns(dataset, DATA_COLS, 'Dataset')
    require_columns(results, RESULT_COLS, 'Results')
    validate_ids(dataset, 'Dataset')
    validate_ids(results, 'Results')
    for c in DATA_COLS[1:]:
        if dataset[c].isna().any() or dataset[c].astype(str).str.strip().eq('').any():
            raise ValueError(f'Dataset: empty {c}')
    if set(dataset.category) != CATEGORIES or not dataset.category.value_counts().eq(2).all():
        raise ValueError('Dataset: expected exactly two questions in each of five categories')
    results = results.copy()
    for c in SCORES:
        numeric = pd.to_numeric(results[c], errors='coerce')
        if (numeric.isna() | ~numeric.between(1, 5) | numeric.mod(1).ne(0)).any():
            raise ValueError(f'Results: {c} must contain integers from 1 to 5')
        if results[c].map(lambda x: isinstance(x, bool)).any():
            raise ValueError(f'Results: {c} cannot contain booleans')
        results[c] = numeric.astype(int)
    if not results.preferred_response.isin(['A', 'B', 'Tie']).all():
        raise ValueError('Results: invalid preference; use A, B, or Tie')
    if results.justification.isna().any() or results.justification.astype(str).str.strip().eq('').any():
        raise ValueError('Results: empty justification')
    if not results.review_status.eq('Draft').all():
        raise ValueError('Results: review_status must remain Draft until explicit owner approval and workflow revision')
    return dataset[DATA_COLS].merge(results[RESULT_COLS], on='question_id', how='inner', validate='one_to_one').sort_values('question_id').reset_index(drop=True)


def read_inputs(root=ROOT):
    data = pd.read_csv(root/'data/evaluation_dataset.csv', encoding='utf-8', keep_default_na=False)
    results = pd.read_csv(root/'data/evaluation_results.csv', encoding='utf-8', keep_default_na=False)
    return validate_and_merge(data, results)


def summarize(merged):
    return {
        'record_count': len(merged),
        'preference_counts': {p: int((merged.preferred_response == p).sum()) for p in ['A', 'B', 'Tie']},
        'criterion_means': {c: {g.upper(): float(merged[f'{g}_{c}'].mean()) for g in ['a', 'b']} for c in CRITERIA},
        'review_status': 'Draft',
    }


def validate_review(review):
    require_columns(review, RESULT_COLS, 'My Review')
    validate_ids(review, 'My Review')
    for c in SCORES:
        filled = review[c].astype(str).str.strip().ne('')
        vals = pd.to_numeric(review.loc[filled, c], errors='coerce')
        if (vals.isna() | ~vals.between(1, 5) | vals.mod(1).ne(0)).any():
            raise ValueError(f'My Review: invalid score in {c}')
    if not review.preferred_response.isin(['', 'A', 'B', 'Tie']).all():
        raise ValueError('My Review: invalid preference')
    if not review.review_status.eq('Draft').all():
        raise ValueError('My Review: keep Draft until owner approval')


def style_table(ws, headers, rows, table_name=None):
    ws.append(headers)
    for row in rows:
        ws.append([v.item() if hasattr(v, 'item') else v for v in row])
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = 'C2' if ws.title == 'Evaluations' else 'B2'
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='243746')
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 44
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name='Arial', size=10, color='243746')
            cell.alignment = Alignment(wrap_text=True, vertical='top')
        ws.row_dimensions[row[0].row].height = 175 if ws.title in ['Evaluations','My Review'] else 40
    for i, h in enumerate(headers, 1):
        width = 26 if h in SCORES else 65 if h in ['question', 'response_a', 'response_b', 'justification'] else 23
        ws.column_dimensions[get_column_letter(i)].width = width
    if table_name:
        tab = ExcelTable(displayName=table_name, ref=ws.dimensions)
        tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        ws.add_table(tab)
    ws.print_options.horizontalCentered = True
    ws.print_title_rows = '1:1'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def add_validation(ws, columns):
    for i, col in enumerate(columns, 1):
        if col in SCORES:
            dv = DataValidation(type='whole', operator='between', formula1=1, formula2=5, allow_blank=ws.title=='My Review')
            dv.errorTitle = 'Invalid score'; dv.error = 'Enter a whole number from 1 to 5.'
        elif col == 'preferred_response':
            dv = DataValidation(type='list', formula1='"A,B,Tie"', allow_blank=ws.title=='My Review')
            dv.errorTitle = 'Invalid preference'; dv.error = 'Choose A, B, or Tie.'
        else:
            continue
        dv.errorStyle = 'stop'; dv.showErrorMessage = True
        ws.add_data_validation(dv); dv.add(f'{get_column_letter(i)}2:{get_column_letter(i)}11')


def build_xlsx(merged, review, levels, target):
    wb = Workbook(); wb.remove(wb.active)
    wb.properties.creator = 'Personal portfolio project'
    wb.properties.lastModifiedBy = 'Personal portfolio project'
    wb.properties.title = 'AI Response Quality Evaluation - Draft'
    wb.properties.description = 'Personal portfolio with AI-generated synthetic examples and two AI-assisted draft review passes.'
    ws = wb.create_sheet('Evaluations')
    style_table(ws, list(merged.columns), merged.values.tolist(), 'EvaluationData')
    add_validation(ws, list(merged.columns))
    rubric = wb.create_sheet('Rubric')
    style_table(rubric, ['Criterion','Score','Definition'], [(c,i,d) for c, ds in levels.items() for i,d in enumerate(ds,1)])
    rubric.column_dimensions['A'].width=26; rubric.column_dimensions['B'].width=10; rubric.column_dimensions['C'].width=100
    rubric.append(['Preference rule','','Prioritize central correctness; serious errors (accuracy 1-2) can override totals. Use A/B/Tie and justify both responses.'])
    rubric.append(['Status','','Draft. Personal portfolio rubric; not the official Invisible rubric.'])
    for row in rubric.iter_rows(min_row=27):
        rubric.row_dimensions[row[0].row].height=40
        for cell in row: cell.alignment=Alignment(wrap_text=True,vertical='top'); cell.font=Font(name='Arial',size=10)
    summary = wb.create_sheet('Summary',0)
    summary.sheet_view.showGridLines=False
    rows=[['AI Response Quality Evaluation'],['Draft - personal portfolio with AI-generated synthetic examples'],[],['Preference','Count'],['A'],['B'],['Tie'],['Total'],[],['Criterion','Group A mean','Group B mean']]
    for row in rows: summary.append(row)
    prefcol=get_column_letter(list(merged.columns).index('preferred_response')+1)
    for row in range(5,8): summary.cell(row,2,f'=COUNTIFS(Evaluations!${prefcol}$2:${prefcol}$11,A{row})')
    summary['B8']='=SUM(B5:B7)'
    for i,c in enumerate(CRITERIA,11):
        summary.cell(i,1,c)
        for j,g in enumerate(['a','b'],2):
            col=get_column_letter(list(merged.columns).index(f'{g}_{c}')+1)
            summary.cell(i,j,f'=AVERAGE(Evaluations!{col}2:{col}11)').number_format='0.00'
    summary['A18']='A/B are synthetic response groups; these counts are not real model rankings.'
    summary['A19']='My Review contains an AI-assisted second pass. Independent human review is pending.'
    for col in ['A','B','C']: summary.column_dimensions[col].width=32 if col=='A' else 22
    for row in summary.iter_rows():
        for cell in row: cell.font=Font(name='Arial',size=10,color='243746'); cell.alignment=Alignment(vertical='center')
        summary.row_dimensions[row[0].row].height=24
    summary['A1'].font=Font(name='Arial',size=16,bold=True)
    summary['A2'].font=Font(name='Arial',size=10,bold=True,color='9C5700')
    for r in [4,10]:
        for cell in summary[r][:3]: cell.fill=PatternFill('solid',fgColor='243746'); cell.font=Font(name='Arial',size=10,color='FFFFFF',bold=True)
    summary.sheet_properties.tabColor='243746'
    mr=wb.create_sheet('My Review')
    style_table(mr,RESULT_COLS,review[RESULT_COLS].values.tolist(),'HumanReview')
    add_validation(mr,RESULT_COLS)
    mr['P1']='Review provenance'
    mr['P2']='Completed by Codex at the owner\'s request. AI-assisted second pass with access to original sample scores; not independent human review. Draft.'
    mr.column_dimensions['P'].width=65
    mr['P1'].font=Font(name='Arial',size=10,bold=True)
    mr['P2'].font=Font(name='Arial',size=10)
    mr['P2'].alignment=Alignment(wrap_text=True,vertical='top')
    mr.row_dimensions[2].height=175
    for row in mr.iter_rows(min_row=2):
        for cell in row[1:-1]: cell.fill=PatternFill('solid',fgColor='FFF2CC')
    wb.calculation=CalcProperties(calcId=191029,fullCalcOnLoad=True)
    wb.active=0
    wb.save(target)


def load_fonts():
    fontdir=Path(os.environ.get('WINDIR','C:/Windows'))/'Fonts'
    options=[(os.environ.get('AI_QUALITY_FONT'),os.environ.get('AI_QUALITY_BOLD_FONT')),
             (fontdir/'arial.ttf',fontdir/'arialbd.ttf'),
             ('/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf','/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf')]
    for normal,bold in options:
        if normal and Path(normal).is_file() and bold and Path(bold).is_file():
            pdfmetrics.registerFont(TTFont('Portfolio',str(normal)))
            pdfmetrics.registerFont(TTFont('Portfolio-Bold',str(bold)))
            pdfmetrics.registerFontFamily('Portfolio',normal='Portfolio',bold='Portfolio-Bold',italic='Portfolio',boldItalic='Portfolio-Bold')
            return
    raise RuntimeError('No Turkish-capable TrueType font found. Set AI_QUALITY_FONT and AI_QUALITY_BOLD_FONT to readable Arial or DejaVu Sans .ttf files.')


def build_pdf(merged, review, levels, summary, target):
    load_fonts()
    styles=getSampleStyleSheet()
    for key in ['Normal','BodyText','Title','Heading1','Heading2','Heading3']:
        styles[key].fontName='Portfolio-Bold' if key.startswith('Heading') or key=='Title' else 'Portfolio'
    styles['BodyText'].fontSize=10; styles['BodyText'].leading=15; styles['BodyText'].spaceAfter=10
    styles['Title'].fontSize=25; styles['Title'].leading=32
    styles['Heading1'].fontSize=19; styles['Heading1'].leading=25
    styles.add(ParagraphStyle(name='Response',fontName='Portfolio',fontSize=9,leading=13,spaceAfter=12))
    story=[]
    def p(text,style='BodyText'):
        return Paragraph(escape(str(text)).replace('  ','&nbsp;&nbsp;').replace('\n','<br/>'),styles[style])
    def add(text,style='BodyText'): story.append(p(text,style))
    def table(rows,widths):
        t=Table([[p(v,'Response') for v in r] for r in rows],colWidths=widths,hAlign='LEFT',repeatRows=1)
        t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#E6EDF3')),('VALIGN',(0,0),(-1,-1),'TOP'),('BOTTOMPADDING',(0,0),(-1,-1),8),('TOPPADDING',(0,0),(-1,-1),8),('LINEBELOW',(0,0),(-1,0),1,colors.HexColor('#243746'))]))
        story.append(t)
    add('AI Response Quality\nEvaluation','Title')
    add('Personal portfolio | AI-generated synthetic examples | Draft','Heading3')
    story.append(Spacer(1,22))
    add('Project Overview','Heading1')
    add('This project compares two anonymous synthetic answers to each of ten original English questions. It demonstrates structured quality assessment, reproducible validation, and clear evidence-based explanations.')
    add('The dataset covers Python, Pandas, SQL, General Knowledge, and Logic, with two questions per category. The questions and answers were generated with AI assistance as synthetic examples. No real model outputs or customer data are included. Human review is pending; these judgments must not be presented as the owner\'s independent evaluation.')
    add('Methodology','Heading1')
    add('Each answer is scored independently from 1 to 5 on accuracy, helpfulness, clarity, instruction following, and completeness. A/B/Tie preference prioritizes central correctness, then constraint coverage and usefulness. Equal-weight totals are descriptive; serious errors can override totals. All ten score sets and justifications are AI-assisted Draft examples.')
    add('The build validates exact Q01-Q10 coverage, unique IDs, two questions per category, integer scores, allowed preferences, nonempty justification, and Draft status before joining sources one-to-one. Counts and means below are computed from the merged CSV inputs, not manually entered.')
    add('Human review workflow','Heading2')
    add('At the owner\'s request, Codex completed data/my_review.csv as an AI-assisted second pass with access to the original sample scores. This is not independent human review. Original ratings are preserved. A separate comparison follows the ten sample evaluations. Human review and explicit owner approval remain pending.')
    story.append(PageBreak())
    add('Rubric','Heading1')
    add('Personal portfolio rubric. This is not the official Invisible rubric. A clear false answer may score highly for clarity while failing accuracy.')
    for c,ds in levels.items():
        if c == 'instruction_following':
            story.append(PageBreak())
            add('Rubric (continued)','Heading1')
        add(c.replace('_',' ').title(),'Heading2')
        for i,d in enumerate(ds,1): add(f'{i}. {d}','Response')
    add('Preference rule','Heading2')
    add('Use A, B, or Tie. Accuracy 1-2 indicates a serious error. Prefer a usable answer without that error, even when its total is lower; if both fail, compare the consequences. A tie requires no meaningful advantage. Explain any conflict between totals and preference. See data/rubric.md for the Q03 worked example.')
    for r in merged.to_dict('records'):
        story.append(PageBreak())
        add('10 Sample Evaluations','Heading3')
        add(f"{r['question_id']} / {r['category']}",'Heading1')
        add('Question','Heading2'); add(r['question'])
        for g in ['a','b']:
            add(f'Response {g.upper()} (synthetic)','Heading2'); add(r[f'response_{g}'],'Response')
        table([['Criterion','A','B']]+[[c.replace('_',' ').title(),r[f'a_{c}'],r[f'b_{c}']] for c in CRITERIA]+[['Descriptive total / 25',sum(r[f'a_{c}'] for c in CRITERIA),sum(r[f'b_{c}'] for c in CRITERIA)]],[325,75,75])
        add(f"Preference: {r['preferred_response']} | Status: Draft",'Heading2')
        add(r['justification'])
    story.append(PageBreak())
    add('AI-Assisted Second Review','Heading1')
    add('Reviewer: Codex. Completed at the owner\'s request on 30 November 2026. Original sample scores were visible during this pass, so this is neither a blinded review nor an independent human assessment. The My Review worksheet and data/my_review.csv contain all ten second-pass ratings and detailed justifications. Status: Draft.')
    comparison=merged[['question_id','preferred_response']+SCORES].merge(review,on='question_id',suffixes=('_sample','_review'),validate='one_to_one')
    differences=[]
    for row in comparison.to_dict('records'):
        changed=[f"{c}: {row[c+'_sample']} to {row[c+'_review']}" for c in SCORES if int(row[c+'_sample'])!=int(row[c+'_review'])]
        differences.append([row['question_id'],row['preferred_response_review'],'; '.join(changed) if changed else 'No score changes'])
    table([['Question','Preference','Second-pass score changes']]+differences,[65,75,335])
    add('Interpretation','Heading2')
    add('All ten preferences agree with the sample pass: A=4, B=5, Tie=1. Nine individual criterion scores differ across six questions. The second pass credits coverage when requested components are present, even if incorrect, while accuracy still penalizes the error. It also scores failure of central task requirements consistently under instruction following. Higher completeness does not make an incorrect response acceptable. Detailed reasons are in data/ai_review_notes.md and the My Review justifications.')
    story.append(PageBreak())
    add('Results','Heading1')
    counts=summary['preference_counts']
    add(f"Across {len(merged)} synthetic pairs: A preferred {counts['A']} times, B preferred {counts['B']} times, and Tie {counts['Tie']} time. Each category contains two questions; all ten evaluations remain Draft.")
    table([['Criterion','A mean','B mean']]+[[c.replace('_',' ').title(),f"{summary['criterion_means'][c]['A']:.2f}",f"{summary['criterion_means'][c]['B']:.2f}"] for c in CRITERIA],[325,75,75])
    add('Limitations','Heading1')
    add('The ten AI-generated synthetic pairs illustrate assessment problems rather than a representative population. A and B are synthetic groups, not real model rankings. Ordinal scores and their means are descriptive and do not establish statistically meaningful superiority. There is no blinded human rater, inter-rater reliability study, or external benchmark. Human review and approval are incomplete.')
    add('Conclusion','Heading1')
    add('The examples demonstrate why readable wording and correct formatting cannot substitute for accurate reasoning. The reproducible package links questions, rubric, draft judgments, spreadsheet formulas, and report results. Complete independent human review before using this work as an approved portfolio sample.')
    def footer(canvas,doc):
        canvas.setStrokeColor(colors.HexColor('#CCD5DE')); canvas.line(48,40,A4[0]-48,40)
        canvas.setFont('Portfolio',8); canvas.setFillColor(colors.HexColor('#536574'))
        canvas.drawString(48,27,'DRAFT - Synthetic examples - Human review pending')
        canvas.drawRightString(A4[0]-48,27,str(doc.page))
    doc=SimpleDocTemplate(str(target),pagesize=A4,rightMargin=60,leftMargin=60,topMargin=45,bottomMargin=55,title='AI Response Quality Evaluation - Draft',author='AI-assisted personal portfolio')
    doc.build(story,onFirstPage=footer,onLaterPages=footer)


def main():
    parser=argparse.ArgumentParser(description=__doc__); parser.add_argument('--output-dir',type=Path,default=ROOT/'outputs')
    args=parser.parse_args()
    merged=read_inputs()
    review=pd.read_csv(ROOT/'data/my_review.csv',keep_default_na=False,encoding='utf-8')
    validate_review(review)
    levels=json.loads((ROOT/'data/rubric_levels.json').read_text(encoding='utf-8'))
    summary=summarize(merged)
    load_fonts()  # Fail before writing deliverables if font support is unavailable.
    out=args.output_dir; out.mkdir(parents=True,exist_ok=True)
    merged.to_csv(out/'Dataset.csv',index=False,encoding='utf-8')
    build_xlsx(merged,review,levels,out/'Evaluation_Results.xlsx')
    build_pdf(merged,review,levels,summary,out/'Project_Report.pdf')
    (out/'summary.json').write_text(json.dumps(summary,indent=2),encoding='utf-8')
    for file in out.iterdir():
        if file.is_file() and file.stat().st_size>=25*1024*1024:
            raise ValueError(f'Deliverable exceeds 25 MB: {file.name}')
    print(json.dumps(summary,indent=2))
    print(f'Draft deliverables saved to {out.resolve()}')


if __name__=='__main__':
    main()
