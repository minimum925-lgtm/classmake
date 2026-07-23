# 특수학급 함께수업 설계도우미

2022 개정 공통교육과정·특수교육 기본교육과정의 국어·수학 성취기준과 학생 수행 특성을 연결하여, 한 수업 안의 학생별 목표·활동·지원·평가 초안을 만드는 무료 Streamlit 시범판입니다.

## 로컬 실행

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## 무료 배포(Streamlit Community Cloud)

1. GitHub 무료 계정에서 새 저장소를 만듭니다.
2. 이 폴더의 `app.py`, `requirements.txt`, `data/` 폴더를 업로드합니다.
3. Streamlit Community Cloud에서 GitHub 저장소를 연결합니다.
4. Main file path를 `app.py`로 선택하고 Deploy를 누릅니다.

## 개인정보 보호

- 학생 실명·학교명·생년월일·의료기록 원문을 입력하지 않습니다.
- 가명이나 학생 코드를 사용합니다.
- 현재 앱은 별도 DB 저장 기능이 없습니다.

## 데이터 출처

- 교육부 고시 제2022-33호 [별책5] 국어과 교육과정
- 교육부 고시 제2022-33호 [별책8] 수학과 교육과정
- 교육부 고시 제2022-34호 [별책3] 기본 교육과정(국가교육위원회 일부개정 포함 자료)

`data/standards.csv`는 PDF에서 자동 추출했으므로 실제 공개 배포 전에 공식 원문과 최종 대조하세요.
