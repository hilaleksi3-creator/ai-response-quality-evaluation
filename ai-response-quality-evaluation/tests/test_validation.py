from pathlib import Path
import pandas as pd
import pytest
from openpyxl import load_workbook
from scripts.build_outputs import validate_and_merge, summarize, ROOT, SCORES, validate_review


@pytest.fixture
def sources():
    return tuple(pd.read_csv(ROOT/'data'/name,keep_default_na=False) for name in ['evaluation_dataset.csv','evaluation_results.csv'])


def test_valid_dataset_and_expected_counts(sources):
    merged=validate_and_merge(*sources)
    assert len(merged)==10
    assert summarize(merged)['preference_counts']=={'A':4,'B':5,'Tie':1}
    assert merged.review_status.eq('Draft').all()


@pytest.mark.parametrize('score',[0,6,2.5,'bad','',True])
def test_invalid_score(sources,score):
    data,results=sources
    results['a_accuracy']=results['a_accuracy'].astype(object)
    results.loc[0,'a_accuracy']=score
    with pytest.raises(ValueError,match='a_accuracy'):
        validate_and_merge(data,results)


@pytest.mark.parametrize('which',[0,1])
def test_duplicate_id(sources,which):
    sources[which].loc[1,'question_id']='Q01'
    with pytest.raises(ValueError,match='duplicate'):
        validate_and_merge(*sources)


@pytest.mark.parametrize('which',[0,1])
def test_missing_record(sources,which):
    frames=list(sources); frames[which]=frames[which].iloc[:-1]
    with pytest.raises(ValueError,match='missing or unexpected'):
        validate_and_merge(*frames)


@pytest.mark.parametrize('column,value,expected',[
    ('preferred_response','C','preference'),('justification','   ','justification'),
    ('review_status','Approved','Draft'),('question_id','Q11','question IDs')])
def test_invalid_result_fields(sources,column,value,expected):
    data,results=sources; results.loc[0,column]=value
    with pytest.raises(ValueError,match=expected): validate_and_merge(data,results)


def test_join_uses_ids_not_row_order(sources):
    data,results=sources
    merged=validate_and_merge(data,results.iloc[::-1])
    assert merged.loc[0,'question_id']=='Q01'
    assert merged.loc[0,'preferred_response']=='B'


def test_completed_ai_review_is_valid_and_attributed():
    review=pd.read_csv(ROOT/'data/my_review.csv',keep_default_na=False)
    validate_review(review)
    assert review[SCORES+['preferred_response','justification']].ne('').all().all()
    assert review.justification.str.startswith('AI second review:').all()
    original=pd.read_csv(ROOT/'data/evaluation_results.csv')
    assert review.preferred_response.equals(original.preferred_response)
    assert (review[SCORES].astype(int)!=original[SCORES]).sum().sum()==9


def test_export_contract(sources):
    merged=pd.read_csv(ROOT/'outputs/Dataset.csv',keep_default_na=False)
    pd.testing.assert_frame_equal(merged,validate_and_merge(*sources))
    wb=load_workbook(ROOT/'outputs/Evaluation_Results.xlsx')
    assert wb.sheetnames==['Summary','Evaluations','Rubric','My Review']
    ws=wb['Evaluations']; assert ws.max_row==11
    assert ws.freeze_panes=='C2'
    assert len(ws.data_validations.dataValidation)==11
    assert wb['Summary']['B5'].value.startswith('=COUNTIFS(')
    assert wb['Summary']['B11'].value=='=AVERAGE(Evaluations!F2:F11)'
    assert wb['My Review']['B2'].value==2
    assert 'not independent human review' in wb['My Review']['P2'].value


def test_missing_column(sources):
    data,results=sources
    with pytest.raises(ValueError,match='missing columns'):
        validate_and_merge(data,results.drop(columns='b_accuracy'))
