import io
from pathlib import Path
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from docx import Document
from docx.shared import Pt

st.set_page_config(page_title="특수학급 함께수업 설계도우미", page_icon="🌳", layout="wide")
BASE=Path(__file__).parent
STANDARDS=pd.read_csv(BASE/'data/standards.csv')
SAMPLE=pd.read_csv(BASE/'data/sample_students.csv')

COMM_LEVELS=['몸짓·시선','그림·AAC','반향어·따라 말하기','단어·짧은 문장','자발화','대화·설명']
READ_LEVELS=['문자 이전 단계','그림·상징','낱말','짧은 문장','문단','학년 수준 글','추론·평가']
WRITE_LEVELS=['선 긋기·그리기','따라 쓰기','낱말','문장 틀','독립 문장','문단·글','설명·주장·요약 글']
MATH_LEVELS=['감각·대응','수량·수 세기','기초 연산','곱셈·나눗셈','분수·소수','표·그래프','도형·측정','학년 수준 문제해결']

st.title('🌳 특수학급 함께수업 설계도우미')
st.caption('같은 주제·자료·수업 흐름 안에서 학생별 교육과정, 목표, 활동, 지원과 평가를 다르게 설계하는 무료 시범판')
st.warning('학생 실명·학교명·생년월일·의료기록 원문은 입력하지 마세요. 가명 또는 학생 코드만 사용하세요.')

if 'students' not in st.session_state:
    st.session_state.students=[]

def curriculum_recommend(s, subject):
    r=READ_LEVELS.index(s['읽기수준']); w=WRITE_LEVELS.index(s['쓰기수준']); c=COMM_LEVELS.index(s['의사소통수준'])
    if subject=='수학':
        m=MATH_LEVELS.index(s['수학수준'])
        if m<=1: return '기본교육과정', '실물·대응·수량 중심 접근이 우선임.'
        if m<=3: return '공통·기본 병행', '기초 수 개념은 공통 저학년군과 연결하고 생활·조작 지원을 병행할 필요가 있음.'
        return '수정 공통교육과정', '공통교육과정 핵심 개념에 접근 가능하나 범위와 언어 난이도 조정이 필요함.'
    if c<=1 and r<=1 and w<=1: return '기본교육과정', '기능적 의사소통과 그림·상징·행동 중심 접근이 우선임.'
    if r<=2 or w<=2: return '공통·기본 병행', '국어 영역별 수행 차이를 고려한 병행 적용이 필요함.'
    if r>=5 and w>=5: return '공통교육과정', '학년군 글과 문단 수준에 접근 가능함.'
    return '수정 공통교육과정', '핵심 개념은 유지하고 읽기 자료와 표현 수준을 조정하는 것이 적절함.'

def access_stage(s, subject):
    if subject=='수학':
        m=MATH_LEVELS.index(s['수학수준'])
        return ['감각·대응','수량·수 세기','기초 연산','곱셈·나눗셈','분수·소수','자료 해석','도형·측정','문제해결'][m]
    r=READ_LEVELS.index(s['읽기수준']); w=WRITE_LEVELS.index(s['쓰기수준']); c=COMM_LEVELS.index(s['의사소통수준'])
    score=round((r+w+c)/3)
    return ['감각·대응','그림·AAC','낱말','짧은 문장','문장·짧은 글','문단·요약','설명·관점'][min(score,6)]

def make_goal(s, subject, concept, action):
    stage=access_stage(s,subject)
    if subject=='국어':
        templates={
        '감각·대응':f'공통 자료에서 {concept}과 관련된 반복 그림·소리·대상을 탐색하고 같은 것에 반응할 수 있다.',
        '그림·AAC':f'그림상징 또는 사진 선택지에서 {concept}과 관련된 대상을 선택하여 표현할 수 있다.',
        '낱말':f'{concept}과 관련된 핵심 낱말을 찾거나 읽어 표현할 수 있다.',
        '짧은 문장':f'그림이나 문장 틀을 활용하여 {concept}을 한두 문장으로 표현할 수 있다.',
        '문장·짧은 글':f'{concept}을 파악하여 자신의 말로 3~5문장으로 표현할 수 있다.',
        '문단·요약':f'{concept}을 중심문장과 세부 내용으로 구분하여 한 문단으로 정리할 수 있다.',
        '설명·관점':f'청자와 목적을 고려하여 {concept}을 근거와 함께 설명하고 자신의 관점을 표현할 수 있다.'}
    else:
        templates={
        '감각·대응':f'실물과 감각 자료를 활용하여 {concept}과 관련된 같은 것·다른 것을 탐색할 수 있다.',
        '수량·수 세기':f'구체물을 세거나 일대일 대응하여 {concept}과 관련된 수량을 나타낼 수 있다.',
        '기초 연산':f'그림·구체물을 활용하여 {concept}과 관련된 한 단계 계산을 해결할 수 있다.',
        '곱셈·나눗셈':f'{concept}이 포함된 상황을 곱셈 또는 나눗셈식으로 나타내고 계산할 수 있다.',
        '분수·소수':f'구체물·그림·수직선을 활용하여 {concept}의 의미와 계산 과정을 설명할 수 있다.',
        '자료 해석':f'표나 그래프에서 {concept}과 관련된 정보를 찾아 비교하고 설명할 수 있다.',
        '도형·측정':f'조작 자료를 활용하여 {concept}의 특징을 찾고 분류하거나 측정할 수 있다.',
        '문제해결':f'{concept}이 포함된 생활 문제에서 필요한 정보를 찾고 해결 과정을 설명할 수 있다.'}
    return templates[stage]

def student_activity(stage, subject):
    if subject=='국어':
        return {'감각·대응':'보기·듣기·만지기·동일 대응','그림·AAC':'그림 선택·AAC 표현·붙이기','낱말':'핵심 낱말 찾기·읽기','짧은 문장':'장면 배열·문장 틀 완성','문장·짧은 글':'중요 내용 찾기·짧은 글쓰기','문단·요약':'중심·세부 구별·요약 문단','설명·관점':'근거 정리·청자 고려 발표'}[stage]
    return {'감각·대응':'실물 탐색·동일 대응·분류','수량·수 세기':'하나씩 짝짓기·세기','기초 연산':'구체물 조작·식 연결','곱셈·나눗셈':'묶기·나누기·식 만들기','분수·소수':'부분-전체 조작·수직선','자료 해석':'표·그래프 만들기와 읽기','도형·측정':'도형 조작·비교·측정','문제해결':'조건 표시·전략 선택·설명'}[stage]

def eval_sentence(s, subject, goal):
    stage=access_stage(s,subject)
    support=s['지원'] or '시각적·언어적 안내'
    core=goal.replace('할 수 있다.','함.').replace('수 있다.','함.')
    return f'{support}을 활용하여 {core} 새로운 자료에서 독립 수행 여부를 추가로 확인할 필요가 있음.'

def infer_concept(statement, topic):
    # lightweight rule-based extraction
    keys=['중심 내용','중심 생각','순서','의사 표현','경험','설명','의견','이유','감정','인물의 마음','낱말','문단','곱셈','나눗셈','분수','소수','규칙','도형','측정','표','그래프','자료','수']
    for k in keys:
        if k in str(statement): return k
    return topic or '핵심 개념'

def infer_action(statement):
    for a in ['표현','확인','설명','비교','계산','해결','분류','읽기','쓰기','추론','요약','탐구']:
        if a in str(statement): return a
    return '수행'

# --- Sidebar inputs ---
with st.sidebar:
    st.header('① 수업 기본정보')
    subject=st.selectbox('과목',['국어','수학'])
    period=st.text_input('월/주차','예: 9월 3주')
    unit=st.text_input('단원','예: 3. 낱말로 표현하기')
    topic=st.text_input('수업 주제','예: 내가 좋아하는 것 표현하기')
    curriculum_filter=st.multiselect('성취기준 교육과정',['공통교육과정','기본교육과정'],default=['공통교육과정','기본교육과정'])
    grade_filter=st.multiselect('학년군',['1~2학년군','3~4학년군','5~6학년군'],default=['1~2학년군','3~4학년군','5~6학년군'])
    stds=STANDARDS[(STANDARDS.과목==subject)&STANDARDS.교육과정유형.isin(curriculum_filter)&STANDARDS.학년군.isin(grade_filter)]
    options=(stds['성취기준번호']+' '+stds['성취기준원문']).tolist()
    selected=st.selectbox('기본 성취기준', options if options else ['해당 조건의 성취기준 없음'])
    sessions=st.number_input('차시 수',1,12,3)
    common_material=st.text_input('공통 자료','그림책, 장면 카드, 실물, 전자칠판')
    product=st.text_input('공동 산출물','학급 공동책 또는 게시판')

st.header('② 학생 특성 입력')
t1,t2=st.tabs(['학생 추가','예시 학생 불러오기'])
with t1:
    with st.form('student_form',clear_on_submit=True):
        c1,c2,c3=st.columns(3)
        alias=c1.text_input('가명/학생 코드')
        grade=c2.number_input('학년',1,12,2)
        focus=c3.number_input('집중 가능 시간(분)',1,120,20)
        c1,c2,c3,c4=st.columns(4)
        comm=c1.selectbox('의사소통',COMM_LEVELS)
        reading=c2.selectbox('읽기',READ_LEVELS)
        writing=c3.selectbox('쓰기',WRITE_LEVELS)
        math=c4.selectbox('수학',MATH_LEVELS)
        support=st.text_input('효과적인 지원','예: 실물·그림 단서, 교사 시범, 문장 틀')
        strength=st.text_input('강점·선호','예: 미술, 신체활동, 태블릿')
        notes=st.text_area('추가 특성')
        add=st.form_submit_button('학생 추가')
        if add and alias:
            st.session_state.students.append({'가명':alias,'학년':grade,'의사소통수준':comm,'읽기수준':reading,'쓰기수준':writing,'수학수준':math,'집중시간':focus,'지원':support,'강점':strength,'특성':notes})
with t2:
    st.dataframe(SAMPLE,use_container_width=True,hide_index=True)
    if st.button('예시 학생 3명 불러오기'):
        st.session_state.students=SAMPLE.to_dict('records')
        st.rerun()

if st.session_state.students:
    st.subheader('입력된 학생')
    st.dataframe(pd.DataFrame(st.session_state.students),use_container_width=True,hide_index=True)
    if st.button('학생 목록 초기화'):
        st.session_state.students=[]; st.rerun()

st.divider()
if st.button('✨ 공동수업 재구성 결과 만들기',type='primary',use_container_width=True):
    if not st.session_state.students:
        st.error('학생을 한 명 이상 입력하세요.')
    elif selected.startswith('해당 조건'):
        st.error('성취기준을 선택할 수 있도록 필터를 조정하세요.')
    else:
        code=selected.split(' ')[0]
        rec=STANDARDS[STANDARDS.성취기준번호==code].iloc[0]
        concept=infer_concept(rec.성취기준원문,topic)
        action=infer_action(rec.성취기준원문)
        st.session_state.result={'code':code,'statement':rec.성취기준원문,'concept':concept,'action':action,'subject':subject,'period':period,'unit':unit,'topic':topic,'sessions':sessions,'material':common_material,'product':product}

if 'result' in st.session_state:
    r=st.session_state.result
    st.header('③ 자동 생성 결과')
    st.info(f"**{r['period']} · {r['subject']} · {r['unit']}**  |  주제: {r['topic']}\n\n기준 성취기준: **{r['code']}** {r['statement']}")
    st.markdown(f"**공통 탐구 질문:** ‘{r['concept']}을/를 어떻게 찾고 표현할 수 있을까?’  \n**공통 자료:** {r['material']}  \n**공동 산출물:** {r['product']}")
    goal_rows=[]
    for s in st.session_state.students:
        curr,reason=curriculum_recommend(s,r['subject']); stage=access_stage(s,r['subject']); goal=make_goal(s,r['subject'],r['concept'],r['action'])
        goal_rows.append({'학생':s['가명'],'추천 교육과정':curr,'추천 근거':reason,'접근 단계':stage,'개별 학습 목표':goal,'공동수업 속 활동':student_activity(stage,r['subject']),'반응 방식':s['의사소통수준'] if r['subject']=='국어' else s['수학수준'],'지원':s['지원'],'평가 문구':eval_sentence(s,r['subject'],goal)})
    goals=pd.DataFrame(goal_rows)
    st.subheader('학생별 목표·활동·평가')
    st.dataframe(goals,use_container_width=True,hide_index=True)

    # lesson flow
    phases=[]
    session_count=int(r['sessions'])
    for i in range(1,session_count+1):
        if i==1: focus='공통 자료와 주제를 경험하고 선행 수준을 확인함.'
        elif i==session_count: focus=f'학생별 방식으로 표현하고 {r["product"]}을 완성·공유함.'
        else: focus=f'{r["concept"]}을/를 탐색하고 다양한 방식으로 연습함.'
        phases.append({'차시':i,'공동 차시 목표':focus,'도입':'같은 실물·그림·글·상황을 함께 경험함.','전개':'공통 핵심 질문을 중심으로 보기→고르기→배열→읽기·계산→쓰기·설명의 수준으로 참여함.','정리':'학생별 결과를 한 화면이나 공동 결과물에 모아 공유함.','평가':'정확성뿐 아니라 반응 방식, 촉진 수준, 지속 시간과 독립 수행을 기록함.'})
    flow=pd.DataFrame(phases)
    st.subheader('차시별 공통 흐름')
    st.dataframe(flow,use_container_width=True,hide_index=True)

    # simultaneous matrix
    matrix=[]
    for phase,teacher in [('도입','공통 자료를 제시하고 탐구 질문을 확인함.'),('전개 1',f'{r["concept"]} 관련 핵심 요소를 함께 탐색함.'),('전개 2','공동 산출물을 수준별 방식으로 제작함.'),('정리','모든 학생의 결과를 공유하고 되돌아봄.')]:
        row={'단계':phase,'교사·공통 활동':teacher,'공통 자료':r['material']}
        for s in st.session_state.students:
            stage=access_stage(s,r['subject']); row[s['가명']]=student_activity(stage,r['subject'])
        matrix.append(row)
    matrix_df=pd.DataFrame(matrix)
    st.subheader('한 수업 안의 동시 운영표')
    st.dataframe(matrix_df,use_container_width=True,hide_index=True)

    # exports
    def xlsx_bytes():
        bio=io.BytesIO(); wb=Workbook(); ws=wb.active; ws.title='수업개요'
        overview=[['기간',r['period']],['과목',r['subject']],['단원',r['unit']],['주제',r['topic']],['성취기준',r['code']],['성취기준 원문',r['statement']],['공통 자료',r['material']],['공동 산출물',r['product']]]
        for row in overview: ws.append(row)
        for name,df in [('학생별목표',goals),('차시별흐름',flow),('동시운영표',matrix_df)]:
            sh=wb.create_sheet(name); sh.append(list(df.columns))
            for rr in df.itertuples(index=False,name=None): sh.append(list(rr))
            for cell in sh[1]: cell.fill=PatternFill('solid',fgColor='5B9BD5'); cell.font=Font(color='FFFFFF',bold=True); cell.alignment=Alignment(wrap_text=True)
            for col in sh.columns:
                letter=col[0].column_letter; sh.column_dimensions[letter].width=min(max(len(str(c.value or '')) for c in col)+2,45)
                for c in col: c.alignment=Alignment(vertical='top',wrap_text=True)
        wb.save(bio); return bio.getvalue()
    def docx_bytes():
        bio=io.BytesIO(); doc=Document(); doc.add_heading('특수학급 공동수업 재구성 결과',0)
        doc.add_paragraph(f"{r['period']} | {r['subject']} | {r['unit']} | {r['topic']}")
        doc.add_paragraph(f"기준 성취기준: {r['code']} {r['statement']}")
        for title,df in [('학생별 목표·활동·평가',goals),('차시별 공통 흐름',flow),('동시 운영표',matrix_df)]:
            doc.add_heading(title,1); table=doc.add_table(rows=1,cols=len(df.columns)); table.style='Table Grid'
            for j,c in enumerate(df.columns): table.rows[0].cells[j].text=str(c)
            for rr in df.itertuples(index=False,name=None):
                cells=table.add_row().cells
                for j,v in enumerate(rr): cells[j].text=str(v)
        doc.save(bio); return bio.getvalue()
    c1,c2=st.columns(2)
    c1.download_button('📥 결과 엑셀 내려받기',xlsx_bytes(),'공동수업_재구성_결과.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',use_container_width=True)
    c2.download_button('📥 결과 DOCX 내려받기',docx_bytes(),'공동수업_재구성_결과.docx','application/vnd.openxmlformats-officedocument.wordprocessingml.document',use_container_width=True)

st.divider()
with st.expander('앱의 판단 원칙과 한계'):
    st.markdown('''- 공식 성취기준 번호와 원문은 업로드된 2022 개정 교육과정 별책에서 자동 추출한 DB를 사용함.\n- 교육과정 추천은 진단명이 아니라 입력한 실제 수행 수준을 이용한 규칙 기반 초안임.\n- 개별 목표와 평가 문구는 공식 성취기준 원문이 아니라 특수학급 공동수업용 재구성 문장임.\n- 자동 추출 성취기준은 배포 전 공식 PDF 원문과 최종 대조하는 것이 필요함.\n- 본 시범판은 입력 내용을 서버 DB에 저장하지 않음.''')
