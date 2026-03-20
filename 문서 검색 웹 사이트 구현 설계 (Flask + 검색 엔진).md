# 문서 검색 웹 사이트 구현 설계 (Flask + 검색 엔진)

## 1. 개요

본 문서는 경기도교육청 정보자원통합 사업 문서들을 검색하고 조회할 수 있는 웹 기반 사용자 인터페이스의 상세 설계를 제시합니다. Flask 프레임워크를 기반으로 백엔드 API를 구현하고, 전문 검색 엔진(Whoosh)을 통합하여 빠르고 정확한 문서 검색 기능을 제공합니다. 사용자는 웹 인터페이스를 통해 문서 설명, 키워드, 분류 등을 기준으로 문서를 검색하고, 검색 결과에서 문서의 위치, 요약, 상세 설명 등을 확인할 수 있습니다.

## 2. 시스템 아키텍처

### 2.1. 기술 스택

*   **백엔드:** Python Flask (웹 프레임워크)
*   **데이터베이스:** SQLite (메타데이터 저장소)
*   **검색 엔진:** Whoosh (전문 검색 엔진, 경량 솔루션)
*   **프론트엔드:** HTML5, CSS3, JavaScript (Bootstrap 프레임워크 활용)
*   **API 통신:** JSON (RESTful API)

### 2.2. 주요 기능

1.  **문서 검색 (Document Search):** 사용자가 입력한 키워드를 기반으로 메타데이터(문서명, 요약, 설명, 키워드)를 검색합니다.
2.  **필터링 (Filtering):** 문서 분류(시스템 운영 관련 문서, 기타 문서)를 기준으로 검색 결과를 필터링합니다.
3.  **검색 결과 표시 (Search Results Display):** 검색 결과를 표 형식으로 표시하며, 각 항목에 문서명, 요약, 설명, 파일 경로 등을 포함합니다.
4.  **문서 상세 조회 (Document Detail View):** 검색 결과에서 특정 문서를 선택하면 상세 정보(요약, 설명, 키워드, 분류, 파일 경로 등)를 표시합니다.
5.  **문서 다운로드 (Document Download):** 사용자가 검색 결과에서 문서를 직접 다운로드할 수 있는 기능을 제공합니다. (선택적)

## 3. 데이터베이스 스키마

메타데이터는 다음과 같은 구조로 저장됩니다.

| 필드명 | 데이터 타입 | 설명 |
|--------|-----------|------|
| id | INTEGER (PK) | 문서 고유 ID |
| original_filename | TEXT | 원본 파일명 |
| new_filename | TEXT | 변경된 파일명 |
| summary | TEXT | 문서 요약 (50자 이내) |
| description | TEXT | 문서 설명 (200자 이내) |
| keywords | TEXT | 주요 검색어 (쉼표로 구분) |
| category | TEXT | 문서 분류 |
| file_path | TEXT | 파일의 절대 경로 |
| processed_date | TEXT | 처리 일시 |

## 4. 백엔드 구현 (Flask 예시)

### 4.1. 프로젝트 구조

```
ai_op_knowledge/
├── app.py                      # Flask 애플리케이션 메인 파일
├── config.py                   # 설정 파일
├── database.py                 # 데이터베이스 연동 모듈
├── search_engine.py            # Whoosh 검색 엔진 모듈
├── templates/
│   ├── base.html              # 기본 템플릿
│   ├── index.html             # 검색 페이지
│   ├── search_results.html    # 검색 결과 페이지
│   └── document_detail.html   # 문서 상세 조회 페이지
├── static/
│   ├── css/
│   │   └── style.css          # 스타일시트
│   └── js/
│       └── script.js          # 클라이언트 스크립트
└── documents.db               # SQLite 데이터베이스
```

### 4.2. Flask 애플리케이션 코드

```python
# app.py
from flask import Flask, render_template, request, jsonify, send_file
import sqlite3
from search_engine import WhooshSearchEngine
import os

app = Flask(__name__)
app.config['DATABASE'] = 'documents.db'
app.config['DOCUMENTS_DIR'] = '/path/to/documents'

search_engine = WhooshSearchEngine(app.config['DATABASE'])

def get_db():
    db = sqlite3.connect(app.config['DATABASE'])
    db.row_factory = sqlite3.Row
    return db

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/search', methods=['POST'])
def search():
    data = request.json
    query = data.get('query', '')
    category_filter = data.get('category', '')
    
    if not query:
        return jsonify({'error': 'Query is required'}), 400
    
    # Whoosh 검색 엔진을 통한 검색
    results = search_engine.search(query, category_filter)
    
    return jsonify({
        'query': query,
        'results': results,
        'total': len(results)
    })

@app.route('/api/document/<int:doc_id>')
def get_document_detail(doc_id):
    db = get_db()
    cursor = db.cursor()
    cursor.execute("SELECT * FROM documents WHERE id = ?", (doc_id,))
    doc = cursor.fetchone()
    db.close()
    
    if not doc:
        return jsonify({'error': 'Document not found'}), 404
    
    return jsonify({
        'id': doc['id'],
        'original_filename': doc['original_filename'],
        'new_filename': doc['new_filename'],
        'summary': doc['summary'],
        'description': doc['description'],
        'keywords': doc['keywords'],
        'category': doc['category'],
        'file_path': doc['file_path'],
        'processed_date': doc['processed_date']
    })

@app.route('/api/download/<int:doc_id>')
def download_document(doc_id):
    db = get_db()
    cursor = db.cursor()
    cursor.execute("SELECT file_path, new_filename FROM documents WHERE id = ?", (doc_id,))
    doc = cursor.fetchone()
    db.close()
    
    if not doc or not os.path.exists(doc['file_path']):
        return jsonify({'error': 'Document not found'}), 404
    
    return send_file(doc['file_path'], as_attachment=True, download_name=doc['new_filename'])

@app.route('/api/categories')
def get_categories():
    db = get_db()
    cursor = db.cursor()
    cursor.execute("SELECT DISTINCT category FROM documents")
    categories = [row[0] for row in cursor.fetchall()]
    db.close()
    
    return jsonify({'categories': categories})

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
```

### 4.3. Whoosh 검색 엔진 모듈

```python
# search_engine.py
from whoosh.fields import Schema, TEXT, ID, KEYWORD
from whoosh.index import create_in, open_dir
from whoosh.qparser import QueryParser
import os
import sqlite3

class WhooshSearchEngine:
    def __init__(self, db_path):
        self.db_path = db_path
        self.index_dir = 'whoosh_index'
        self.initialize_index()
    
    def initialize_index(self):
        # Whoosh 인덱스 스키마 정의
        schema = Schema(
            id=ID(stored=True),
            original_filename=TEXT(stored=True),
            new_filename=TEXT(stored=True),
            summary=TEXT(stored=True),
            description=TEXT(stored=True),
            keywords=KEYWORD(stored=True),
            category=TEXT(stored=True),
            file_path=TEXT(stored=True)
        )
        
        # 인덱스 디렉토리 생성
        if not os.path.exists(self.index_dir):
            os.makedirs(self.index_dir)
            self.index = create_in(self.index_dir, schema)
        else:
            self.index = open_dir(self.index_dir)
        
        # 데이터베이스에서 문서 정보를 읽어 인덱싱
        self.index_documents()
    
    def index_documents(self):
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM documents")
        documents = cursor.fetchall()
        conn.close()
        
        writer = self.index.writer()
        for doc in documents:
            writer.add_document(
                id=str(doc[0]),
                original_filename=doc[1] or '',
                new_filename=doc[2] or '',
                summary=doc[3] or '',
                description=doc[4] or '',
                keywords=doc[5] or '',
                category=doc[6] or '',
                file_path=doc[7] or ''
            )
        writer.commit()
    
    def search(self, query_text, category_filter=None):
        searcher = self.index.searcher()
        
        # 다중 필드 검색 (요약, 설명, 키워드)
        query = QueryParser("description", self.index.schema).parse(query_text)
        
        results = []
        for hit in searcher.search(query, limit=None):
            # 카테고리 필터 적용
            if category_filter and hit['category'] != category_filter:
                continue
            
            results.append({
                'id': int(hit['id']),
                'original_filename': hit['original_filename'],
                'new_filename': hit['new_filename'],
                'summary': hit['summary'],
                'description': hit['description'],
                'keywords': hit['keywords'],
                'category': hit['category'],
                'file_path': hit['file_path']
            })
        
        searcher.close()
        return results
```

## 5. 프론트엔드 구현

### 5.1. HTML 템플릿 (index.html)

```html
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>경기도교육청 정보자원통합 사업 문서 검색 시스템</title>
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/css/bootstrap.min.css">
    <link rel="stylesheet" href="{{ url_for('static', filename='css/style.css') }}">
</head>
<body>
    <div class="container mt-5">
        <h1>경기도교육청 정보자원통합 사업 문서 검색</h1>
        
        <div class="search-box">
            <input type="text" id="searchQuery" class="form-control" placeholder="검색어를 입력하세요...">
            <select id="categoryFilter" class="form-select mt-2">
                <option value="">모든 분류</option>
                <option value="시스템 운영 관련 문서">시스템 운영 관련 문서</option>
                <option value="기타 결과서 또는 분류체계 필요 문서">기타 결과서 또는 분류체계 필요 문서</option>
            </select>
            <button id="searchBtn" class="btn btn-primary mt-2">검색</button>
        </div>
        
        <div id="searchResults" class="mt-4">
            <!-- 검색 결과가 여기에 표시됩니다 -->
        </div>
    </div>
    
    <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/js/bootstrap.bundle.min.js"></script>
    <script src="{{ url_for('static', filename='js/script.js') }}"></script>
</body>
</html>
```

### 5.2. JavaScript 클라이언트 스크립트 (script.js)

```javascript
// script.js
document.getElementById('searchBtn').addEventListener('click', performSearch);
document.getElementById('searchQuery').addEventListener('keypress', function(e) {
    if (e.key === 'Enter') performSearch();
});

function performSearch() {
    const query = document.getElementById('searchQuery').value;
    const category = document.getElementById('categoryFilter').value;
    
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
    .catch(error => console.error('Error:', error));
}

function displayResults(data) {
    const resultsDiv = document.getElementById('searchResults');
    
    if (data.results.length === 0) {
        resultsDiv.innerHTML = '<p>검색 결과가 없습니다.</p>';
        return;
    }
    
    let html = `<p>총 ${data.total}개의 문서를 찾았습니다.</p>`;
    html += '<table class="table table-striped">';
    html += '<thead><tr><th>문서명</th><th>요약</th><th>분류</th><th>작업</th></tr></thead>';
    html += '<tbody>';
    
    data.results.forEach(doc => {
        html += `<tr>
            <td>${doc.new_filename}</td>
            <td>${doc.summary}</td>
            <td>${doc.category}</td>
            <td>
                <button class="btn btn-sm btn-info" onclick="viewDetail(${doc.id})">상세보기</button>
                <a href="/api/download/${doc.id}" class="btn btn-sm btn-success">다운로드</a>
            </td>
        </tr>`;
    });
    
    html += '</tbody></table>';
    resultsDiv.innerHTML = html;
}

function viewDetail(docId) {
    fetch(`/api/document/${docId}`)
    .then(response => response.json())
    .then(data => showDetailModal(data))
    .catch(error => console.error('Error:', error));
}

function showDetailModal(doc) {
    const detailHtml = `
        <div class="modal fade" id="detailModal" tabindex="-1">
            <div class="modal-dialog">
                <div class="modal-content">
                    <div class="modal-header">
                        <h5 class="modal-title">${doc.new_filename}</h5>
                        <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
                    </div>
                    <div class="modal-body">
                        <p><strong>요약:</strong> ${doc.summary}</p>
                        <p><strong>설명:</strong> ${doc.description}</p>
                        <p><strong>키워드:</strong> ${doc.keywords}</p>
                        <p><strong>분류:</strong> ${doc.category}</p>
                        <p><strong>파일 경로:</strong> ${doc.file_path}</p>
                    </div>
                    <div class="modal-footer">
                        <a href="/api/download/${doc.id}" class="btn btn-success">다운로드</a>
                        <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">닫기</button>
                    </div>
                </div>
            </div>
        </div>
    `;
    
    document.body.insertAdjacentHTML('beforeend', detailHtml);
    const modal = new bootstrap.Modal(document.getElementById('detailModal'));
    modal.show();
}
```

## 6. 배포 및 실행

1.  **의존성 설치:** `pip install flask whoosh`
2.  **Flask 애플리케이션 실행:** `python app.py`
3.  **웹 브라우저 접속:** `http://localhost:5000`

## 7. 향후 개선 사항

*   **고급 검색 필터:** 날짜 범위, 파일 크기 등 추가 필터 옵션 제공
*   **검색 결과 정렬:** 관련도, 최신순, 파일명 순 등 다양한 정렬 옵션 제공
*   **검색 히스토리:** 사용자의 검색 기록을 저장하고 빠른 재검색 기능 제공
*   **사용자 인증:** 특정 사용자 그룹만 특정 문서에 접근할 수 있도록 권한 관리 기능 추가
*   **문서 미리보기:** 웹 인터페이스에서 문서의 미리보기 기능 제공 (PDF, 이미지 등)
