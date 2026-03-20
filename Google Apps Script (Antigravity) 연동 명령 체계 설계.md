# Google Apps Script (Antigravity) 연동 명령 체계 설계

## 1. 개요

본 문서는 경기도교육청 정보자원통합 사업 문서 관리 시스템의 Python 백엔드와 Google Apps Script (Antigravity) 간의 연동 명령 체계를 설계합니다. 이 연동을 통해 사용자는 Google Workspace 환경에서 Python 기반 시스템의 특정 기능을 원격으로 실행하거나 자동화할 수 있게 됩니다. 주요 목표는 Google Apps Script를 통한 시스템 제어 및 작업 트리거링을 가능하게 하는 것입니다.

## 2. 연동 아키텍처

Google Apps Script는 직접적으로 로컬 Python 스크립트를 실행할 수 없습니다. 따라서, Python 애플리케이션에 웹 API 엔드포인트를 노출하고, Google Apps Script가 이 엔드포인트를 호출하는 방식으로 연동을 구현합니다.

### 2.1. 기술 스택

*   **Google Apps Script:** Google Workspace 서비스(Google Sheets, Docs, Drive 등)와 연동하여 스크립트를 실행합니다.
*   **Python Flask (백엔드):** 웹 API 엔드포인트를 제공하여 Google Apps Script의 요청을 수신하고 처리합니다.
*   **ngrok 또는 유사 터널링 서비스 (개발/테스트 환경):** 로컬에서 실행되는 Flask 애플리케이션을 외부에서 접근 가능하도록 임시 공개 URL을 제공합니다. (실제 운영 환경에서는 고정 IP 또는 도메인을 가진 서버에 배포)

### 2.2. 데이터 흐름

1.  **사용자 액션:** Google Sheets의 버튼 클릭, 특정 시간 트리거 등 Google Apps Script를 실행하는 사용자 액션이 발생합니다.
2.  **Apps Script 실행:** Google Apps Script 코드가 실행됩니다.
3.  **HTTP 요청:** Apps Script는 Python Flask 애플리케이션의 공개된 API 엔드포인트로 HTTP POST/GET 요청을 보냅니다.
4.  **Flask API 수신:** Flask 애플리케이션은 요청을 수신하고, 요청에 포함된 데이터를 파싱합니다.
5.  **Python 로직 실행:** Flask 애플리케이션은 수신된 요청에 따라 문서 분석 시작, 검색 엔진 재인덱싱 등 해당 Python 로직을 실행합니다.
6.  **응답 반환:** Flask 애플리케이션은 처리 결과를 HTTP 응답으로 Apps Script에 반환합니다.
7.  **Apps Script 처리:** Apps Script는 응답을 받아 사용자에게 결과를 표시하거나 추가 작업을 수행합니다.

## 3. Python Flask API 엔드포인트 설계

Python Flask 애플리케이션에 Google Apps Script가 호출할 수 있는 API 엔드포인트를 추가합니다. 보안을 위해 API 키 또는 토큰 기반 인증을 포함하는 것이 중요합니다.

### 3.1. API 엔드포인트 예시

*   **문서 분석 시작:** `/api/start_analysis` (POST)
    *   **기능:** `ai_document_analysis_script.py`의 문서 분석 프로세스를 시작합니다.
    *   **요청 바디 (JSON):** `{"api_key": "YOUR_API_KEY", "target_directory": "/path/to/documents"}`
    *   **응답:** `{"status": "success", "message": "Document analysis started."}` 또는 `{"status": "error", "message": "Error details."}`
*   **검색 엔진 재인덱싱:** `/api/reindex_search` (POST)
    *   **기능:** Whoosh 검색 엔진의 인덱스를 업데이트합니다.
    *   **요청 바디 (JSON):** `{"api_key": "YOUR_API_KEY"}`
    *   **응답:** `{"status": "success", "message": "Search index reindexed."}`

### 3.2. Flask API 코드 예시 (app.py에 추가)

```python
# app.py (기존 Flask 코드에 추가)

# API 키 설정 (실제 환경에서는 환경 변수 또는 설정 파일에서 로드)
API_KEY = os.environ.get("MY_APP_API_KEY", "your_secure_api_key_here")

@app.route("/api/start_analysis", methods=["POST"])
def start_analysis():
    data = request.get_json()
    if not data or data.get("api_key") != API_KEY:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401
    
    target_directory = data.get("target_directory", "/home/ubuntu/ai_op_knowledge")
    
    # 여기에 ai_document_analysis_script.py 의 메인 함수 호출 로직 추가
    # 예: from ai_document_analysis_script import run_analysis
    #     run_analysis(target_directory, app.config["DATABASE"])
    
    return jsonify({"status": "success", "message": "Document analysis started for " + target_directory})

@app.route("/api/reindex_search", methods=["POST"])
def reindex_search():
    data = request.get_json()
    if not data or data.get("api_key") != API_KEY:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401
    
    # 검색 엔진 재인덱싱 로직 호출
    # 예: search_engine.index_documents() # WhooshSearchEngine 클래스의 메서드 호출
    
    return jsonify({"status": "success", "message": "Search index reindexed."})

```

## 4. Google Apps Script 구현 예시

Google Apps Script는 `UrlFetchApp` 서비스를 사용하여 외부 웹 API를 호출할 수 있습니다. 스크립트 편집기(script.google.com)에서 새 프로젝트를 생성하고 다음 코드를 추가합니다.

### 4.1. 문서 분석 시작 함수

```javascript
function triggerDocumentAnalysis() {
  const API_ENDPOINT = "YOUR_FLASK_APP_URL/api/start_analysis"; // Flask 앱의 공개 URL
  const API_KEY = "your_secure_api_key_here"; // Python 앱과 동일한 API 키
  const TARGET_DIR = "/home/ubuntu/ai_op_knowledge"; // 분석할 문서 디렉토리

  const options = {
    'method' : 'post',
    'contentType': 'application/json',
    'payload' : JSON.stringify({
      'api_key': API_KEY,
      'target_directory': TARGET_DIR
    })
  };

  try {
    const response = UrlFetchApp.fetch(API_ENDPOINT, options);
    const jsonResponse = JSON.parse(response.getContentText());
    Logger.log('Analysis triggered: ' + jsonResponse.message);
    Browser.msgBox('문서 분석 시작', jsonResponse.message, Browser.Buttons.OK);
  } catch (e) {
    Logger.log('Error triggering analysis: ' + e.toString());
    Browser.msgBox('오류 발생', '문서 분석 시작 중 오류가 발생했습니다: ' + e.toString(), Browser.Buttons.OK);
  }
}
```

### 4.2. 검색 엔진 재인덱싱 함수

```javascript
function triggerReindexSearch() {
  const API_ENDPOINT = "YOUR_FLASK_APP_URL/api/reindex_search"; // Flask 앱의 공개 URL
  const API_KEY = "your_secure_api_key_here"; // Python 앱과 동일한 API 키

  const options = {
    'method' : 'post',
    'contentType': 'application/json',
    'payload' : JSON.stringify({
      'api_key': API_KEY
    })
  };

  try {
    const response = UrlFetchApp.fetch(API_ENDPOINT, options);
    const jsonResponse = JSON.parse(response.getContentText());
    Logger.log('Reindex triggered: ' + jsonResponse.message);
    Browser.msgBox('검색 엔진 재인덱싱', jsonResponse.message, Browser.Buttons.OK);
  } catch (e) {
    Logger.log('Error reindexing: ' + e.toString());
    Browser.msgBox('오류 발생', '검색 엔진 재인덱싱 중 오류가 발생했습니다: ' + e.toString(), Browser.Buttons.OK);
  }
}
```

### 4.3. Google Sheets에서 버튼과 연동

Google Sheets에서 `삽입 > 그림` 또는 `삽입 > 그리기`를 통해 버튼을 만들고, 버튼에 스크립트를 할당할 수 있습니다. 예를 들어, `triggerDocumentAnalysis` 함수를 버튼에 할당하면 버튼 클릭 시 문서 분석 프로세스를 시작할 수 있습니다.

## 5. 보안 고려사항

*   **API 키/토큰:** API 키를 사용하여 무단 접근을 방지합니다. API 키는 환경 변수나 보안 설정 파일에 저장하고, Google Apps Script 코드에 직접 노출되지 않도록 주의합니다.
*   **HTTPS 사용:** Flask 애플리케이션이 배포될 때는 반드시 HTTPS를 사용하여 통신을 암호화해야 합니다.
*   **IP 화이트리스트:** Flask 서버에서 Google Apps Script의 요청이 오는 IP 주소를 제한하여 보안을 강화할 수 있습니다.
*   **권한 관리:** Google Apps Script는 `UrlFetchApp`을 사용하기 위해 외부 서비스 연결 권한이 필요합니다. 스크립트 실행 시 권한 부여 요청이 발생합니다.

## 6. 구현 시 고려사항

*   **Flask 애플리케이션 배포:** 로컬에서 `ngrok`을 사용하여 테스트할 수 있지만, 실제 운영 환경에서는 Flask 애플리케이션을 안정적인 서버(예: Google Cloud Run, AWS EC2, Heroku 등)에 배포하여 24시간 접근 가능한 공개 URL을 확보해야 합니다.
*   **오류 처리 및 로깅:** API 호출 실패, Python 스크립트 실행 오류 등에 대한 상세한 로깅 및 오류 처리가 필요합니다.
*   **비동기 처리:** 문서 분석과 같이 시간이 오래 걸리는 작업은 비동기적으로 처리하여 Apps Script의 타임아웃을 방지해야 합니다. (예: Flask에서 Celery와 같은 태스크 큐 사용)

## 7. 다음 단계

이 설계안을 바탕으로 Flask 애플리케이션에 API 엔드포인트를 추가하고, Google Apps Script 코드를 작성하여 연동을 테스트합니다. 특히 보안 및 안정적인 통신 채널 확보에 중점을 둡니다.
