# AI 문서 분석 및 분류 스크립트 설계 (Python)

## 1. 개요

본 문서는 경기도교육청 정보자원통합 사업 문서들을 AI 기반으로 분석하고 분류하기 위한 Python 스크립트의 상세 설계안을 제시합니다. 이 스크립트는 다양한 문서 형식에서 텍스트를 추출하고, 추출된 텍스트를 AI 모델로 분석하여 문서의 핵심 정보(요약, 설명, 분류, 검색어)를 도출하는 것을 목표로 합니다.

## 2. 주요 기능 및 모듈 구성

AI 문서 분석 및 분류 스크립트는 다음과 같은 주요 기능과 모듈로 구성됩니다.

### 2.1. 문서 텍스트 추출 모듈 (Document Text Extraction Module)

다양한 형식의 문서에서 텍스트 콘텐츠를 안정적으로 추출하는 역할을 합니다. 각 문서 형식별로 적합한 라이브러리를 활용합니다.

*   **지원 문서 형식:** `.xlsx`, `.pptx`, `.pdf`, `.hwp`
*   **기술 스택 및 접근 방식:**
    *   **Excel (.xlsx):** `openpyxl` 라이브러리를 사용하여 워크시트의 셀 내용을 읽어옵니다.
    *   **PowerPoint (.pptx):** `python-pptx` 라이브러리를 사용하여 슬라이드의 텍스트 상자 내용을 추출합니다.
    *   **PDF (.pdf):** `PyPDF2` 또는 `pdfminer.six` 라이브러리를 사용하여 PDF 문서의 텍스트를 추출합니다. 이미지 기반 PDF의 경우 OCR(Optical Character Recognition) 솔루션(예: `Tesseract`와 `Pillow` 연동)을 고려할 수 있습니다.
    *   **HWP (.hwp):** `hwp5.py` 또는 `pyhwp`와 같은 한글 문서 파싱 라이브러리를 사용합니다. (주의: HWP 파싱은 외부 라이브러리 의존성이 높고, 환경 설정이 복잡할 수 있습니다.)

```python
import os
from openpyxl import load_workbook
from pptx import Presentation
from PyPDF2 import PdfReader
# import hwp5

def extract_text_from_excel(file_path):
    workbook = load_workbook(file_path)
    text = []
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value:
                    text.append(str(cell.value))
    return " ".join(text)

def extract_text_from_pptx(file_path):
    prs = Presentation(file_path)
    text = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text:
                text.append(shape.text)
    return " ".join(text)

def extract_text_from_pdf(file_path):
    reader = PdfReader(file_path)
    text = []
    for page in reader.pages:
        text.append(page.extract_text())
    return " ".join(text)

def extract_text_from_hwp(file_path):
    # HWP 파일 파싱 로직 (hwp5.py 또는 pyhwp 사용 예시)
    # 이 부분은 실제 라이브러리 설치 및 사용법에 따라 달라질 수 있습니다.
    # try:
    #     hwp_doc = hwp5.Reader(file_path)
    #     text = hwp_doc.text
    #     return text
    # except Exception as e:
    #     print(f"Error extracting text from HWP: {e}")
    return "HWP extraction not implemented yet."

def get_document_text(file_path):
    _, ext = os.path.splitext(file_path)
    ext = ext.lower()
    if ext == '.xlsx':
        return extract_text_from_excel(file_path)
    elif ext == '.pptx':
        return extract_text_from_pptx(file_path)
    elif ext == '.pdf':
        return extract_text_from_pdf(file_path)
    elif ext == '.hwp':
        return extract_text_from_hwp(file_path)
    else:
        return "Unsupported file type."

```

### 2.2. AI 분석 및 분류 모듈 (AI Analysis & Classification Module)

추출된 텍스트를 기반으로 문서의 핵심 정보를 분석하고 분류합니다. 이 모듈은 자연어 처리(NLP) 기술을 활용합니다.

*   **주요 기능:**
    *   **문서 요약 (50자 이내):** 문서의 핵심 내용을 간략하게 요약합니다.
    *   **문서 설명 (200자 이내):** 문서의 상세한 내용을 설명합니다.
    *   **주요 검색어 추출:** 문서의 핵심 키워드를 추출합니다.
    *   **문서 분류:** '시스템 운영 관련 문서'와 '기타 결과서/분류체계 필요 문서'로 분류합니다.
*   **기술 스택 및 접근 방식:**
    *   **LLM (Large Language Model) 활용:** OpenAI API (GPT-3.5/GPT-4) 또는 Hugging Face Transformers 라이브러리를 사용하여 사전 학습된 언어 모델을 활용합니다. 특히 한국어 문서 처리에 강점을 가진 모델을 선택합니다.
    *   **프롬프트 엔지니어링:** LLM에 문서 텍스트와 함께 명확한 지시(요약, 설명, 분류 기준 등)를 제공하여 원하는 형식의 출력을 얻습니다.
    *   **텍스트 전처리:** 불필요한 문자 제거, 토큰화, 불용어 처리 등 기본적인 NLP 전처리를 수행합니다.
    *   **분류 기준:** '시스템 운영'과 관련된 키워드(예: 서버, 네트워크, 데이터베이스, 장애, 모니터링, 백업, 보안, 유지보수, 배포, 인프라 등)를 정의하고, 이를 기반으로 문서의 관련성을 판단합니다.

```python
# OpenAI API를 활용한 AI 분석 예시 (실제 API 키 필요)
from openai import OpenAI

client = OpenAI()

def analyze_document_with_ai(document_text):
    prompt = f"""
    다음 문서 내용을 분석하여 다음 정보를 JSON 형식으로 제공해 주세요:
    1. 'summary': 문서의 핵심 내용을 50자 이내로 요약.
    2. 'description': 문서의 상세 내용을 200자 이내로 설명.
    3. 'keywords': 문서의 주요 검색어 5개 (쉼표로 구분).
    4. 'category': 문서가 '시스템 운영 관련 문서'인지 '기타 결과서 또는 분류체계 필요 문서'인지 분류. 시스템 운영 관련 키워드(서버, 네트워크, 데이터베이스, 장애, 모니터링, 백업, 보안, 유지보수, 배포, 인프라, 시스템, 운영)를 포함하면 '시스템 운영 관련 문서'로 분류하고, 그렇지 않으면 '기타 결과서 또는 분류체계 필요 문서'로 분류합니다.

    문서 내용:
    {document_text}
    """

    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini", # 또는 gpt-3.5-turbo 등
            messages=[
                {"role": "system", "content": "You are a helpful assistant that analyzes documents and extracts key information."},
                {"role": "user", "content": prompt}
            ],
            response_format={ "type": "json_object" }
        )
        ai_output = response.choices[0].message.content
        import json
        return json.loads(ai_output)
    except Exception as e:
        print(f"AI analysis error: {e}")
        return {"summary": "", "description": "", "keywords": "", "category": "분류 실패"}

```

### 2.3. 메타데이터 저장 모듈 (Metadata Storage Module)

AI 분석 결과를 구조화된 형태로 저장합니다. SQLite 데이터베이스를 사용하여 로컬에서 쉽게 관리할 수 있도록 합니다.

*   **저장할 메타데이터:**
    *   `original_filename`: 원본 파일명
    *   `new_filename`: 변경될 파일명 (문서 요약)
    *   `summary`: 문서 요약 (50자 이내)
    *   `description`: 문서 설명 (200자 이내)
    *   `keywords`: 주요 검색어 (쉼표로 구분된 문자열)
    *   `category`: 문서 분류 ('시스템 운영 관련 문서' 또는 '기타 결과서 또는 분류체계 필요 문서')
    *   `file_path`: 원본 파일의 절대 경로
    *   `processed_date`: 처리 일시
*   **기술 스택:** `sqlite3` (Python 내장 라이브러리)

```python
import sqlite3
import datetime

def initialize_database(db_path):
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            original_filename TEXT NOT NULL,
            new_filename TEXT NOT NULL,
            summary TEXT,
            description TEXT,
            keywords TEXT,
            category TEXT,
            file_path TEXT NOT NULL,
            processed_date TEXT
        )
    """)
    conn.commit()
    conn.close()

def save_document_metadata(db_path, metadata):
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute("""
        INSERT INTO documents (original_filename, new_filename, summary, description, keywords, category, file_path, processed_date)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        metadata['original_filename'],
        metadata['new_filename'],
        metadata['summary'],
        metadata['description'],
        metadata['keywords'],
        metadata['category'],
        metadata['file_path'],
        datetime.datetime.now().isoformat()
    ))
    conn.commit()
    conn.close()

```

## 3. 전체 스크립트 흐름

1.  **초기화:** 데이터베이스를 초기화합니다.
2.  **문서 탐색:** 지정된 폴더(`pc ai_op_knowledge`) 내의 모든 지원 문서 파일을 탐색합니다.
3.  **텍스트 추출:** 각 문서 파일에서 텍스트를 추출합니다.
4.  **AI 분석:** 추출된 텍스트를 AI 모델에 전달하여 요약, 설명, 키워드, 분류를 얻습니다.
5.  **메타데이터 생성:** AI 분석 결과와 파일 정보를 조합하여 메타데이터를 생성합니다.
6.  **메타데이터 저장:** 생성된 메타데이터를 데이터베이스에 저장합니다.
7.  **파일명 변경 (선택적):** 문서 요약을 기반으로 파일명을 변경합니다.

## 4. 구현 시 고려사항

*   **HWP 파싱:** `hwp5.py` 또는 `pyhwp` 라이브러리의 설치 및 의존성 관리가 필요합니다. 특히 `hwp5.py`는 외부 실행 파일(`hwp5conv`)을 필요로 할 수 있습니다.
*   **AI API 키 관리:** OpenAI API 키는 환경 변수 등으로 안전하게 관리해야 합니다.
*   **오류 처리:** 파일 읽기 오류, AI API 호출 오류 등 발생 가능한 예외 상황에 대한 견고한 오류 처리가 필요합니다.
*   **성능:** 대량의 문서 처리 시 텍스트 추출 및 AI 분석에 시간이 오래 걸릴 수 있으므로, 비동기 처리 또는 병렬 처리를 고려할 수 있습니다.
*   **분류 정확도:** AI 모델의 분류 정확도는 프롬프트 엔지니어링 및 학습 데이터에 따라 달라질 수 있습니다. 초기에는 규칙 기반 분류와 LLM 분류를 병행하여 정확도를 높이는 방안을 고려할 수 있습니다.
*   **환경 설정:** 필요한 Python 라이브러리(`openpyxl`, `python-pptx`, `PyPDF2`, `openai` 등)를 `pip`를 통해 설치해야 합니다.

## 5. 다음 단계

이 설계안을 바탕으로 실제 Python 스크립트를 구현하고 테스트를 진행합니다. 특히 HWP 문서 처리 부분과 AI 모델의 분류 정확도 개선에 중점을 둡니다.
