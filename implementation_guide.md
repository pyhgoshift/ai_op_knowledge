# 경기도교육청 정보자원통합 사업 문서 관리 시스템 구현 가이드

## 1. 개요

본 문서는 경기도교육청 정보자원통합 사업 관련 문서들을 AI 기반으로 분석, 분류, 목록화하고, 이를 검색할 수 있는 웹 기반 시스템의 구현을 위한 상세 가이드라인을 제공합니다. 이 가이드는 시스템의 전체 아키텍처부터 각 모듈의 구현 방법, Google Apps Script 연동, 그리고 시스템 운영을 위한 전반적인 지침을 포함합니다. 목표는 사용자님이 이 가이드를 통해 시스템을 성공적으로 구축하고 활용할 수 있도록 돕는 것입니다.

## 2. 시스템 아키텍처 요약

시스템은 다음과 같은 주요 구성 요소로 이루어집니다.

*   **문서 수집 및 전처리 모듈:** 다양한 형식의 문서에서 텍스트를 추출합니다.
*   **AI 문서 분석 및 분류 모듈:** 추출된 텍스트를 AI로 분석하여 요약, 설명, 키워드, 분류를 도출합니다.
*   **메타데이터 관리 및 저장소:** AI 분석 결과를 SQLite 데이터베이스에 저장합니다.
*   **파일 시스템 연동 모듈:** 메타데이터를 기반으로 파일명을 변경하고 파일을 분류 폴더로 이동합니다.
*   **웹 검색 인터페이스:** Flask와 Whoosh 검색 엔진을 사용하여 문서 검색 및 조회를 제공합니다.
*   **Google Antigravity 연동 모듈:** Google Apps Script를 통해 Python 시스템의 기능을 원격으로 제어합니다.

자세한 내용은 [architecture_design.md](/home/ubuntu/ai_op_knowledge/architecture_design.md)를 참조하십시오.

## 3. 구현 환경 설정

### 3.1. 구현 폴더

모든 프로젝트 파일은 `/home/ubuntu/ai_op_knowledge` 폴더 내에 위치합니다.

### 3.2. Python 환경 설정

Python 3.8 이상 버전을 권장합니다. 필요한 라이브러리는 다음과 같습니다.

```bash
pip install Flask openpyxl python-pptx PyPDF2 openai whoosh
# HWP 파일 처리를 위해 hwp5.py 또는 pyhwp 설치 필요 (별도 안내 참조)
```

### 3.3. OpenAI API 키 설정

AI 문서 분석을 위해 OpenAI API 키가 필요합니다. 환경 변수로 설정하거나 `config.py` 파일에 안전하게 저장합니다.

```bash
export OPENAI_API_KEY="YOUR_OPENAI_API_KEY"
```

## 4. 각 모듈 구현 상세 가이드

### 4.1. AI 문서 분석 및 분류 스크립트 구현

이 스크립트는 다양한 문서 형식에서 텍스트를 추출하고, AI를 활용하여 문서의 핵심 내용을 요약, 설명, 키워드, 분류합니다.

1.  **`ai_document_analysis_script.py` 파일 생성:** 다음 코드를 작성합니다.

    ```python
    # ai_document_analysis_script.py
    import os
    from openpyxl import load_workbook
    from pptx import Presentation
    from PyPDF2 import PdfReader
    # import hwp5 # HWP 라이브러리 (설치 및 사용법 별도 확인)
    from openai import OpenAI
    import sqlite3
    import datetime
    import json
    import re

    # OpenAI 클라이언트 초기화
    client = OpenAI()

    # --- 텍스트 추출 함수 --- #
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
        # 예: hwp_doc = hwp5.Reader(file_path); return hwp_doc.text
        print(f"Warning: HWP extraction not fully implemented. Skipping {file_path}")
        return ""

    def get_document_text(file_path):
        _, ext = os.path.splitext(file_path)
        ext = ext.lower()
        if ext == ".xlsx":
            return extract_text_from_excel(file_path)
        elif ext == ".pptx":
            return extract_text_from_pptx(file_path)
        elif ext == ".pdf":
            return extract_text_from_pdf(file_path)
        elif ext == ".hwp":
            return extract_text_from_hwp(file_path)
        else:
            print(f"Unsupported file type: {file_path}")
            return ""

    # --- AI 분석 함수 --- #
    def analyze_document_with_ai(document_text):
        if not document_text.strip():
            return {"summary": "", "description": "", "keywords": "", "category": "분석 불가"}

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
            return json.loads(ai_output)
        except Exception as e:
            print(f"AI analysis error: {e}")
            return {"summary": "", "description": "", "keywords": "", "category": "분류 실패"}

    # --- 데이터베이스 함수 --- #
    def initialize_database(db_path):
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS documents (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                original_filename TEXT NOT NULL,
                new_filename TEXT,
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
            metadata["original_filename"],
            metadata["new_filename"],
            metadata["summary"],
            metadata["description"],
            metadata["keywords"],
            metadata["category"],
            metadata["file_path"],
            datetime.datetime.now().isoformat()
        ))
        conn.commit()
        conn.close()

    def update_document_metadata(db_path, doc_id, new_filename, new_file_path):
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        cursor.execute("UPDATE documents SET new_filename = ?, file_path = ? WHERE id = ?", (new_filename, new_file_path, doc_id))
        conn.commit()
        conn.close()

    # --- 메인 분석 로직 --- #
    def run_analysis(target_directory, db_path):
        initialize_database(db_path)
        supported_extensions = [".xlsx", ".pptx", ".pdf", ".hwp"]

        for root, _, files in os.walk(target_directory):
            for file_name in files:
                file_path = os.path.join(root, file_name)
                _, ext = os.path.splitext(file_name)

                if ext.lower() in supported_extensions:
                    print(f"Processing {file_path}...")
                    document_text = get_document_text(file_path)
                    if document_text:
                        ai_result = analyze_document_with_ai(document_text)
                        
                        # 파일명 변경을 위한 요약 사용
                        new_filename_base = ai_result["summary"]
                        if not new_filename_base:
                            new_filename_base = os.path.splitext(file_name)[0] # 요약 없으면 원본 파일명 사용

                        metadata = {
                            "original_filename": file_name,
                            "new_filename": new_filename_base + ext, # 초기에는 요약+확장자로 설정
                            "summary": ai_result["summary"],
                            "description": ai_result["description"],
                            "keywords": ai_result["keywords"],
                            "category": ai_result["category"],
                            "file_path": file_path # 초기에는 원본 경로
                        }
                        save_document_metadata(db_path, metadata)
                        print(f"Saved metadata for {file_name}")
                    else:
                        print(f"Could not extract text from {file_name}. Skipping AI analysis.")

    if __name__ == "__main__":
        # 예시 사용법: 현재 디렉토리의 'documents' 폴더를 분석
        # run_analysis("./documents", "./documents.db")
        print("Please call run_analysis(target_directory, db_path) function.")
    ```

2.  **HWP 라이브러리 설치 (선택 사항):** `hwp5.py` 또는 `pyhwp` 라이브러리는 Python 패키지 관리자를 통해 설치가 어려울 수 있습니다. 해당 라이브러리의 GitHub 페이지나 공식 문서를 참조하여 설치 및 사용법을 확인해야 합니다. (예: `hwp5.py`는 외부 `hwp5conv` 실행 파일이 필요할 수 있습니다.)

자세한 내용은 [ai_document_analysis_script_design.md](/home/ubuntu/ai_op_knowledge/ai_document_analysis_script_design.md)를 참조하십시오.

### 4.2. 문서 분류체계 및 파일명 변경 자동화 구현

AI 분석 결과를 기반으로 파일을 분류하고 파일명을 변경하는 스크립트입니다.

1.  **`document_processor.py` 파일 생성:** 다음 코드를 작성합니다.

    ```python
    # document_processor.py
    import os
    import shutil
    import sqlite3
    import re

    def sanitize_filename(filename):
        # 파일명에 사용할 수 없는 특수 문자 제거 및 공백 처리
        sanitized = re.sub(r'[\\/*?:"<>|]', '', filename)
        return sanitized.strip()

    def get_unique_filename(directory, base_name, extension):
        # 파일명 중복 방지 처리
        new_filename = f"{base_name}{extension}"
        counter = 1
        while os.path.exists(os.path.join(directory, new_filename)):
            new_filename = f"{base_name}({counter}){extension}"
            counter += 1
        return new_filename

    def process_document_files(db_path, source_dir, target_base_dir):
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        
        # 아직 처리되지 않은 문서 (new_filename이 original_filename과 동일한 경우) 또는
        # 파일 경로가 source_dir에 있는 문서들을 대상으로 함
        cursor.execute("SELECT id, original_filename, new_filename, summary, category, file_path FROM documents WHERE file_path LIKE ?", (os.path.join(source_dir, '%'),))
        documents_to_process = cursor.fetchall()

        for doc in documents_to_process:
            doc_id, original_filename, current_new_filename, summary, category, current_file_path = doc
            
            # 분류 폴더 경로 설정
            if category == '시스템 운영 관련 문서':
                target_sub_dir = 'system_operation'
                category_tag = '[시스템 운영]'
            elif category == '기타 결과서 또는 분류체계 필요 문서':
                target_sub_dir = 'others'
                category_tag = '[기타]'
            else:
                print(f"Skipping {original_filename}: Unknown category '{category}'")
                continue

            target_dir = os.path.join(target_base_dir, target_sub_dir)
            
            # 분류 폴더 생성
            if not os.path.exists(target_dir):
                os.makedirs(target_dir)
                
            # 새로운 파일명 생성
            _, ext = os.path.splitext(original_filename)
            # AI 요약이 없으면 원본 파일명 사용
            effective_summary = summary if summary else os.path.splitext(original_filename)[0]
            new_filename_base = f"{category_tag} {effective_summary}"
            sanitized_base_name = sanitize_filename(new_filename_base)
            final_new_filename = get_unique_filename(target_dir, sanitized_base_name, ext)
            
            # 파일 이동 및 이름 변경
            target_path = os.path.join(target_dir, final_new_filename)
            try:
                # 원본 파일이 source_dir에 있는지 확인
                if os.path.exists(current_file_path):
                    shutil.move(current_file_path, target_path) # 파일을 이동하면서 이름 변경
                    
                    # 데이터베이스 업데이트
                    cursor.execute("UPDATE documents SET new_filename = ?, file_path = ? WHERE id = ?", (final_new_filename, target_path, doc_id))
                    print(f"Processed: {original_filename} -> {final_new_filename}")
                else:
                    print(f"Original file not found at {current_file_path}. Skipping move for {original_filename}.")
            except Exception as e:
                print(f"Error processing {original_filename}: {e}")
                
        conn.commit()
        conn.close()

    if __name__ == "__main__":
        # 예시 사용법: 
        # process_document_files("./documents.db", "./documents_raw", "./documents_processed")
        print("Please call process_document_files(db_path, source_dir, target_base_dir) function.")
    ```

2.  **원본 파일 관리:** `shutil.move`는 파일을 이동시키므로 원본 파일이 사라집니다. 원본을 보존하려면 `shutil.copy2`를 사용한 후 원본을 수동으로 삭제하는 로직을 추가해야 합니다.

자세한 내용은 [document_classification_and_renaming_design.md](/home/ubuntu/ai_op_knowledge/document_classification_and_renaming_design.md)를 참조하십시오.

### 4.3. 문서 검색 웹 사이트 구현

Flask를 사용하여 메타데이터를 검색하고 표시하는 웹 애플리케이션을 구축합니다.

1.  **프로젝트 구조 생성:** `ai_op_knowledge` 폴더 내에 `app.py`, `search_engine.py`, `templates` 폴더, `static` 폴더를 생성합니다.

    ```
    ai_op_knowledge/
    ├── app.py
    ├── search_engine.py
    ├── templates/
    │   ├── base.html
    │   ├── index.html
    │   └── document_detail.html
    ├── static/
    │   ├── css/
    │   │   └── style.css
    │   └── js/
    │       └── script.js
    └── documents.db
    ```

2.  **`search_engine.py` 파일 생성:** Whoosh 검색 엔진을 초기화하고 검색 기능을 제공합니다.

    ```python
    # search_engine.py
    from whoosh.fields import Schema, TEXT, ID, KEYWORD
    from whoosh.index import create_in, open_dir, exists_in
    from whoosh.qparser import QueryParser
    import os
    import sqlite3

    class WhooshSearchEngine:
        def __init__(self, db_path, index_dir='whoosh_index'):
            self.db_path = db_path
            self.index_dir = index_dir
            self.schema = Schema(
                id=ID(stored=True),
                original_filename=TEXT(stored=True),
                new_filename=TEXT(stored=True),
                summary=TEXT(stored=True),
                description=TEXT(stored=True),
                keywords=KEYWORD(stored=True, scorable=True),
                category=TEXT(stored=True),
                file_path=TEXT(stored=True)
            )
            self.initialize_index()
        
        def initialize_index(self):
            if not os.path.exists(self.index_dir):
                os.makedirs(self.index_dir)
                self.index = create_in(self.index_dir, self.schema)
            else:
                self.index = open_dir(self.index_dir)
            
            # 데이터베이스에서 문서 정보를 읽어 인덱싱 (초기화 시 또는 업데이트 시)
            self.index_documents()

        def index_documents(self):
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            cursor.execute("SELECT id, original_filename, new_filename, summary, description, keywords, category, file_path FROM documents")
            documents = cursor.fetchall()
            conn.close()
            
            writer = self.index.writer()
            for doc in documents:
                # Whoosh는 필드 이름으로 데이터를 받으므로 딕셔너리 형태로 변환
                doc_data = {
                    'id': str(doc[0]),
                    'original_filename': doc[1] or '',
                    'new_filename': doc[2] or '',
                    'summary': doc[3] or '',
                    'description': doc[4] or '',
                    'keywords': doc[5] or '',
                    'category': doc[6] or '',
                    'file_path': doc[7] or ''
                }
                writer.add_document(**doc_data)
            writer.commit()
            print("Whoosh index updated.")
        
        def search(self, query_text, category_filter=None):
            searcher = self.index.searcher()
            
            # 여러 필드에서 검색하도록 QueryParser 설정
            parser = QueryParser("description", self.index.schema)
            parser.add_field("summary")
            parser.add_field("keywords")

            query = parser.parse(query_text)
            
            results = []
            for hit in searcher.search(query, limit=None):
                # 카테고리 필터 적용
                if category_filter and hit["category"] != category_filter:
                    continue
                
                results.append({
                    'id': int(hit["id"]),
                    'original_filename': hit["original_filename"],
                    'new_filename': hit["new_filename"],
                    'summary': hit["summary"],
                    'description': hit["description"],
                    'keywords': hit["keywords"],
                    'category': hit["category"],
                    'file_path': hit["file_path"]
                })
            
            searcher.close()
            return results
    ```

3.  **`app.py` 파일 생성:** Flask 웹 애플리케이션의 메인 로직을 구현합니다.

    ```python
    # app.py
    from flask import Flask, render_template, request, jsonify, send_file
    import sqlite3
    from search_engine import WhooshSearchEngine
    import os
    import sys

    # ai_document_analysis_script.py와 document_processor.py를 임포트하기 위해 경로 추가
    sys.path.append(os.path.dirname(os.path.abspath(__file__)))
    import ai_document_analysis_script
    import document_processor

    app = Flask(__name__)
    app.config["DATABASE"] = os.path.join(os.path.dirname(os.path.abspath(__file__)), "documents.db")
    app.config["DOCUMENTS_RAW_DIR"] = os.path.join(os.path.dirname(os.path.abspath(__file__)), "raw_documents") # 원본 문서 폴더
    app.config["DOCUMENTS_PROCESSED_DIR"] = os.path.join(os.path.dirname(os.path.abspath(__file__)), "processed_documents") # 처리된 문서 폴더

    # API 키 설정 (환경 변수에서 로드)
    API_KEY = os.environ.get("MY_APP_API_KEY", "your_secure_api_key_here")

    # Whoosh 검색 엔진 초기화
    search_engine = WhooshSearchEngine(app.config["DATABASE"], os.path.join(os.path.dirname(os.path.abspath(__file__)), "whoosh_index"))

    def get_db():
        db = sqlite3.connect(app.config["DATABASE"])
        db.row_factory = sqlite3.Row
        return db

    @app.route("/")
    def index():
        return render_template("index.html")

    @app.route("/api/search", methods=["POST"])
    def search():
        data = request.json
        query = data.get("query", "")
        category_filter = data.get("category", "")
        
        if not query:
            return jsonify({"error": "Query is required"}), 400
        
        results = search_engine.search(query, category_filter)
        
        return jsonify({
            "query": query,
            "results": results,
            "total": len(results)
        })

    @app.route("/api/document/<int:doc_id>")
    def get_document_detail(doc_id):
        db = get_db()
        cursor = db.cursor()
        cursor.execute("SELECT * FROM documents WHERE id = ?", (doc_id,))
        doc = cursor.fetchone()
        db.close()
        
        if not doc:
            return jsonify({"error": "Document not found"}), 404
        
        return jsonify({
            "id": doc["id"],
            "original_filename": doc["original_filename"],
            "new_filename": doc["new_filename"],
            "summary": doc["summary"],
            "description": doc["description"],
            "keywords": doc["keywords"],
            "category": doc["category"],
            "file_path": doc["file_path"],
            "processed_date": doc["processed_date"]
        })

    @app.route("/api/download/<int:doc_id>")
    def download_document(doc_id):
        db = get_db()
        cursor = db.cursor()
        cursor.execute("SELECT file_path, new_filename FROM documents WHERE id = ?", (doc_id,))
        doc = cursor.fetchone()
        db.close()
        
        if not doc or not os.path.exists(doc["file_path"]):
            return jsonify({"error": "Document not found or file missing"}), 404
        
        return send_file(doc["file_path"], as_attachment=True, download_name=doc["new_filename"])

    @app.route("/api/categories")
    def get_categories():
        db = get_db()
        cursor = db.cursor()
        cursor.execute("SELECT DISTINCT category FROM documents WHERE category IS NOT NULL AND category != ''")
        categories = [row[0] for row in cursor.fetchall()]
        db.close()
        
        return jsonify({"categories": categories})

    # --- Google Apps Script 연동을 위한 API 엔드포인트 --- #
    @app.route("/api/start_analysis", methods=["POST"])
    def start_analysis_api():
        data = request.get_json()
        if not data or data.get("api_key") != API_KEY:
            return jsonify({"status": "error", "message": "Unauthorized"}), 401
        
        target_directory = data.get("target_directory", app.config["DOCUMENTS_RAW_DIR"])
        
        try:
            ai_document_analysis_script.run_analysis(target_directory, app.config["DATABASE"])
            document_processor.process_document_files(app.config["DATABASE"], target_directory, app.config["DOCUMENTS_PROCESSED_DIR"])
            search_engine.index_documents() # 인덱스 업데이트
            return jsonify({"status": "success", "message": f"Document analysis and processing started for {target_directory}."})
        except Exception as e:
            return jsonify({"status": "error", "message": f"Error during analysis and processing: {str(e)}"}), 500

    @app.route("/api/reindex_search", methods=["POST"])
    def reindex_search_api():
        data = request.get_json()
        if not data or data.get("api_key") != API_KEY:
            return jsonify({"status": "error", "message": "Unauthorized"}), 401
        
        try:
            search_engine.index_documents()
            return jsonify({"status": "success", "message": "Search index reindexed."})
        except Exception as e:
            return jsonify({"status": "error", "message": f"Error reindexing search: {str(e)}"}), 500


    if __name__ == "__main__":
        # 원본 문서 및 처리된 문서 저장 디렉토리 생성
        os.makedirs(app.config["DOCUMENTS_RAW_DIR"], exist_ok=True)
        os.makedirs(app.config["DOCUMENTS_PROCESSED_DIR"], exist_ok=True)
        ai_document_analysis_script.initialize_database(app.config["DATABASE"])
        app.run(debug=True, host="0.0.0.0", port=5000)
    ```

4.  **`templates/index.html` 파일 생성:** 웹 페이지의 기본 구조와 검색 폼을 정의합니다.

    ```html
    <!DOCTYPE html>
    <html lang="ko">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>경기도교육청 정보자원통합 사업 문서 검색 시스템</title>
        <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
        <style>
            body { font-family: 'Arial', sans-serif; background-color: #f8f9fa; }
            .container { max-width: 960px; margin-top: 50px; background-color: #ffffff; padding: 30px; border-radius: 8px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }
            h1 { color: #0056b3; margin-bottom: 30px; text-align: center; }
            .search-box { display: flex; gap: 10px; margin-bottom: 30px; flex-wrap: wrap; }
            .search-box input, .search-box select { flex-grow: 1; min-width: 200px; }
            .search-box button { flex-shrink: 0; }
            .table th { background-color: #e9ecef; }
            .modal-body p { margin-bottom: 5px; }
        </style>
    </head>
    <body>
        <div class="container">
            <h1>경기도교육청 정보자원통합 사업 문서 검색</h1>
            
            <div class="search-box">
                <input type="text" id="searchQuery" class="form-control" placeholder="검색어를 입력하세요 (문서 설명, 요약, 키워드)..." aria-label="Search query">
                <select id="categoryFilter" class="form-select" aria-label="Category filter">
                    <option value="">모든 분류</option>
                    <!-- 카테고리 옵션은 JavaScript로 동적으로 로드됩니다 -->
                </select>
                <button id="searchBtn" class="btn btn-primary">검색</button>
            </div>
            
            <div id="searchResults" class="mt-4">
                <!-- 검색 결과가 여기에 표시됩니다 -->
            </div>
        </div>

        <!-- 문서 상세 모달 -->
        <div class="modal fade" id="documentDetailModal" tabindex="-1" aria-labelledby="documentDetailModalLabel" aria-hidden="true">
            <div class="modal-dialog modal-dialog-centered modal-lg">
                <div class="modal-content">
                    <div class="modal-header">
                        <h5 class="modal-title" id="documentDetailModalLabel">문서 상세 정보</h5>
                        <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="Close"></button>
                    </div>
                    <div class="modal-body">
                        <p><strong>문서명:</strong> <span id="detailNewFilename"></span></p>
                        <p><strong>원본 파일명:</strong> <span id="detailOriginalFilename"></span></p>
                        <p><strong>요약:</strong> <span id="detailSummary"></span></p>
                        <p><strong>설명:</strong> <span id="detailDescription"></span></p>
                        <p><strong>키워드:</strong> <span id="detailKeywords"></span></p>
                        <p><strong>분류:</strong> <span id="detailCategory"></span></p>
                        <p><strong>파일 경로:</strong> <span id="detailFilePath"></span></p>
                        <p><strong>처리 일시:</strong> <span id="detailProcessedDate"></span></p>
                    </div>
                    <div class="modal-footer">
                        <a id="downloadLink" href="#" class="btn btn-success">다운로드</a>
                        <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">닫기</button>
                    </div>
                </div>
            </div>
        </div>
        
        <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/js/bootstrap.bundle.min.js"></script>
        <script>
            document.addEventListener('DOMContentLoaded', function() {
                const searchQueryInput = document.getElementById('searchQuery');
                const categoryFilterSelect = document.getElementById('categoryFilter');
                const searchBtn = document.getElementById('searchBtn');
                const searchResultsDiv = document.getElementById('searchResults');
                const documentDetailModal = new bootstrap.Modal(document.getElementById('documentDetailModal'));

                // 카테고리 로드
                fetch('/api/categories')
                    .then(response => response.json())
                    .then(data => {
                        data.categories.forEach(category => {
                            const option = document.createElement('option');
                            option.value = category;
                            option.textContent = category;
                            categoryFilterSelect.appendChild(option);
                        });
                    })
                    .catch(error => console.error('Error loading categories:', error));

                searchBtn.addEventListener('click', performSearch);
                searchQueryInput.addEventListener('keypress', function(e) {
                    if (e.key === 'Enter') performSearch();
                });

                function performSearch() {
                    const query = searchQueryInput.value;
                    const category = categoryFilterSelect.value;
                    
                    if (!query) {
                        alert('검색어를 입력하세요.');
                        return;
                    }
                    
                    fetch('/api/search', {
                        method: 'POST',
                        headers: {
                            'Content-Type': 'application/json'
                        },
                        body: JSON.stringify({
                            query: query,
                            category: category
                        })
                    })
                    .then(response => response.json())
                    .then(data => displayResults(data))
                    .catch(error => {
                        console.error('Error:', error);
                        searchResultsDiv.innerHTML = '<p class="text-danger">검색 중 오류가 발생했습니다.</p>';
                    });
                }

                function displayResults(data) {
                    if (data.results.length === 0) {
                        searchResultsDiv.innerHTML = '<p>검색 결과가 없습니다.</p>';
                        return;
                    }
                    
                    let html = `<p>총 ${data.total}개의 문서를 찾았습니다.</p>`;
                    html += '<div class="table-responsive"><table class="table table-striped table-hover">';
                    html += '<thead><tr><th>문서명</th><th>요약</th><th>분류</th><th>작업</th></tr></thead>';
                    html += '<tbody>';
                    
                    data.results.forEach(doc => {
                        html += `<tr>
                            <td>${doc.new_filename}</td>
                            <td>${doc.summary}</td>
                            <td>${doc.category}</td>
                            <td>
                                <button class="btn btn-sm btn-info me-2" onclick="viewDetail(${doc.id})">상세보기</button>
                                <a href="/api/download/${doc.id}" class="btn btn-sm btn-success">다운로드</a>
                            </td>
                        </tr>`;
                    });
                    
                    html += '</tbody></table></div>';
                    searchResultsDiv.innerHTML = html;
                }

                window.viewDetail = function(docId) {
                    fetch(`/api/document/${docId}`)
                    .then(response => response.json())
                    .then(doc => {
                        if (doc.error) {
                            alert(doc.error);
                            return;
                        }
                        document.getElementById('detailNewFilename').textContent = doc.new_filename;
                        document.getElementById('detailOriginalFilename').textContent = doc.original_filename;
                        document.getElementById('detailSummary').textContent = doc.summary;
                        document.getElementById('detailDescription').textContent = doc.description;
                        document.getElementById('detailKeywords').textContent = doc.keywords;
                        document.getElementById('detailCategory').textContent = doc.category;
                        document.getElementById('detailFilePath').textContent = doc.file_path;
                        document.getElementById('detailProcessedDate').textContent = doc.processed_date;
                        document.getElementById('downloadLink').href = `/api/download/${doc.id}`;
                        documentDetailModal.show();
                    })
                    .catch(error => console.error('Error:', error));
                };
            });
        </script>
    </body>
    </html>
    ```

자세한 내용은 [web_search_interface_design.md](/home/ubuntu/ai_op_knowledge/web_search_interface_design.md)를 참조하십시오.

### 4.4. Google Apps Script (Antigravity) 연동 명령 체계

Google Apps Script를 사용하여 Python Flask 애플리케이션의 API 엔드포인트를 호출합니다. 이를 통해 Google Workspace 환경에서 문서 분석 및 검색 엔진 재인덱싱을 트리거할 수 있습니다.

1.  **Flask 애플리케이션 공개:** 개발 환경에서는 `ngrok`과 같은 터널링 서비스를 사용하여 로컬 Flask 서버를 외부에서 접근 가능하도록 합니다. 운영 환경에서는 Flask 앱을 클라우드 서버에 배포해야 합니다.

    ```bash
    # ngrok 설치 및 실행 예시
    # ngrok authtoken YOUR_NGROK_AUTH_TOKEN
    ngrok http 5000
    ```
    `ngrok`이 제공하는 `https://<random_subdomain>.ngrok-free.app` 형태의 URL을 기록해 둡니다.

2.  **Google Apps Script 작성:** Google Sheets (또는 다른 Google Workspace 앱)에서 `확장 프로그램 > Apps Script`를 선택하여 스크립트 편집기를 엽니다. 다음 코드를 작성하고 `YOUR_FLASK_APP_URL`과 `your_secure_api_key_here`를 실제 값으로 대체합니다.

    ```javascript
    function triggerDocumentAnalysis() {
      const API_ENDPOINT = "YOUR_FLASK_APP_URL/api/start_analysis"; // ngrok 또는 배포된 Flask 앱 URL
      const API_KEY = "your_secure_api_key_here"; // app.py에 설정된 API 키와 동일
      const TARGET_DIR = "/home/ubuntu/ai_op_knowledge/raw_documents"; // 분석할 문서가 있는 경로 (Flask 앱 서버 기준)

      const options = {
        'method' : 'post',
        'contentType': 'application/json',
        'payload' : JSON.stringify({
          'api_key': API_KEY,
          'target_directory': TARGET_DIR
        }),
        'muteHttpExceptions': true // 오류 발생 시에도 응답을 받기 위함
      };

      try {
        const response = UrlFetchApp.fetch(API_ENDPOINT, options);
        const jsonResponse = JSON.parse(response.getContentText());
        Logger.log('Analysis triggered: ' + JSON.stringify(jsonResponse));
        Browser.msgBox('문서 분석 시작', jsonResponse.message || '응답 메시지 없음', Browser.Buttons.OK);
      } catch (e) {
        Logger.log('Error triggering analysis: ' + e.toString());
        Browser.msgBox('오류 발생', '문서 분석 시작 중 오류가 발생했습니다: ' + e.toString(), Browser.Buttons.OK);
      }
    }

    function triggerReindexSearch() {
      const API_ENDPOINT = "YOUR_FLASK_APP_URL/api/reindex_search"; // ngrok 또는 배포된 Flask 앱 URL
      const API_KEY = "your_secure_api_key_here"; // app.py에 설정된 API 키와 동일

      const options = {
        'method' : 'post',
        'contentType': 'application/json',
        'payload' : JSON.stringify({
          'api_key': API_KEY
        }),
        'muteHttpExceptions': true
      };

      try {
        const response = UrlFetchApp.fetch(API_ENDPOINT, options);
        const jsonResponse = JSON.parse(response.getContentText());
        Logger.log('Reindex triggered: ' + JSON.stringify(jsonResponse));
        Browser.msgBox('검색 엔진 재인덱싱', jsonResponse.message || '응답 메시지 없음', Browser.Buttons.OK);
      } catch (e) {
        Logger.log('Error reindexing: ' + e.toString());
        Browser.msgBox('오류 발생', '검색 엔진 재인덱싱 중 오류가 발생했습니다: ' + e.toString(), Browser.Buttons.OK);
      }
    }
    ```

3.  **Google Sheets에서 버튼 생성 및 스크립트 할당:**
    *   Google Sheets에서 `삽입 > 그림` 또는 `삽입 > 그리기`를 통해 버튼 모양을 만듭니다.
    *   생성된 버튼을 마우스 오른쪽 버튼으로 클릭하고 `스크립트 할당`을 선택합니다.
    *   `triggerDocumentAnalysis` 또는 `triggerReindexSearch` 함수 이름을 입력하고 확인합니다.
    *   버튼 클릭 시 스크립트 실행 권한 요청이 나타나면 승인합니다.

자세한 내용은 [google_apps_script_integration_design.md](/home/ubuntu/ai_op_knowledge/google_apps_script_integration_design.md)를 참조하십시오.

## 5. 시스템 운영 및 유지보수

*   **정기적인 문서 분석:** 새로운 문서가 추가될 때마다 `triggerDocumentAnalysis` 스크립트를 실행하여 문서 분석 및 분류를 수행합니다.
*   **검색 엔진 재인덱싱:** 문서 내용이 변경되거나 새로운 문서가 많이 추가된 경우 `triggerReindexSearch`를 실행하여 검색 엔진의 인덱스를 최신 상태로 유지합니다.
*   **로그 모니터링:** Flask 애플리케이션 및 Python 스크립트의 로그를 정기적으로 확인하여 오류나 성능 문제를 파악합니다.
*   **백업:** `documents.db` 파일과 `whoosh_index` 폴더를 정기적으로 백업하여 데이터 손실에 대비합니다.
*   **보안 업데이트:** 사용된 라이브러리(Flask, OpenAI 등) 및 Python 버전을 최신 상태로 유지하여 보안 취약점을 방지합니다.

## 6. 결론

이 가이드에 제시된 단계를 따르면 경기도교육청 정보자원통합 사업 문서들을 AI 기반으로 효율적으로 관리하고 검색할 수 있는 시스템을 성공적으로 구축할 수 있습니다. 각 모듈의 구현과 연동 과정에서 발생할 수 있는 문제에 대해서는 해당 모듈의 설계 문서를 참조하거나 추가적인 기술 지원을 요청할 수 있습니다.

--- 

**References**

*   [Flask Documentation](https://flask.palletsprojects.com/)
*   [Whoosh Documentation](https://whoosh.readthedocs.io/)
*   [OpenAI API Documentation](https://platform.openai.com/docs/)
*   [Google Apps Script Documentation](https://developers.google.com/apps-script/)
*   [openpyxl Documentation](https://openpyxl.readthedocs.io/)
*   [python-pptx Documentation](https://python-pptx.readthedocs.io/)
*   [PyPDF2 Documentation](https://pypdf2.readthedocs.io/)
