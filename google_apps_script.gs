/**
 * 경기도교육청 정보자원통합 사업 문서 관리 시스템
 * Google Apps Script 연동 스크립트
 * 
 * 사용 방법:
 * 1. Google Sheets에서 "확장 프로그램 > Apps Script" 선택
 * 2. 아래 코드를 복사하여 붙여넣기
 * 3. FLASK_APP_URL과 API_KEY를 실제 값으로 수정
 * 4. 함수를 실행하거나 Google Sheets 버튼에 연동
 */

// ============================================================================
// 설정
// ============================================================================

// Flask 애플리케이션의 공개 URL (ngrok 또는 배포된 서버)
// 예: "https://abc123.ngrok-free.app" 또는 "https://your-domain.com"
const FLASK_APP_URL = "YOUR_FLASK_APP_URL";

// Python 애플리케이션의 API 키 (app.py의 API_KEY와 동일해야 함)
const API_KEY = "YOUR_API_KEY";

// ============================================================================
// 문서 분석 시작 함수
// ============================================================================

/**
 * 문서 분석을 시작합니다.
 * Google Sheets의 버튼에 이 함수를 연동하여 사용합니다.
 */
function triggerDocumentAnalysis() {
  const API_ENDPOINT = FLASK_APP_URL + "/api/admin/start_analysis";
  const TARGET_DIR = "/home/ubuntu/ai_op_knowledge/raw_documents";
  
  const options = {
    'method': 'post',
    'contentType': 'application/json',
    'payload': JSON.stringify({
      'api_key': API_KEY,
      'target_directory': TARGET_DIR
    }),
    'muteHttpExceptions': true
  };
  
  try {
    Logger.log("문서 분석 요청 시작...");
    Logger.log("엔드포인트: " + API_ENDPOINT);
    
    const response = UrlFetchApp.fetch(API_ENDPOINT, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();
    
    Logger.log("응답 코드: " + responseCode);
    Logger.log("응답 내용: " + responseText);
    
    if (responseCode === 200) {
      const jsonResponse = JSON.parse(responseText);
      const message = jsonResponse.message + 
                     "\n분석된 문서: " + jsonResponse.analyzed_documents + "개" +
                     "\n처리된 문서: " + jsonResponse.processed_documents + "개";
      
      Browser.msgBox(
        '✓ 문서 분석 완료',
        message,
        Browser.Buttons.OK
      );
      
      // 스프레드시트에 로그 기록
      logToSheet("문서 분석", "성공", jsonResponse.message);
    } else {
      const errorResponse = JSON.parse(responseText);
      const errorMessage = errorResponse.message || "알 수 없는 오류";
      
      Browser.msgBox(
        '✗ 오류 발생',
        '문서 분석 중 오류가 발생했습니다:\n' + errorMessage,
        Browser.Buttons.OK
      );
      
      logToSheet("문서 분석", "실패", errorMessage);
    }
  } catch (e) {
    Logger.log("예외 발생: " + e.toString());
    Browser.msgBox(
      '✗ 오류 발생',
      '문서 분석 시작 중 오류가 발생했습니다:\n' + e.toString(),
      Browser.Buttons.OK
    );
    
    logToSheet("문서 분석", "오류", e.toString());
  }
}

// ============================================================================
// 검색 엔진 재인덱싱 함수
// ============================================================================

/**
 * 검색 엔진을 재인덱싱합니다.
 * 문서 내용이 변경되었을 때 호출합니다.
 */
function triggerReindexSearch() {
  const API_ENDPOINT = FLASK_APP_URL + "/api/admin/reindex_search";
  
  const options = {
    'method': 'post',
    'contentType': 'application/json',
    'payload': JSON.stringify({
      'api_key': API_KEY
    }),
    'muteHttpExceptions': true
  };
  
  try {
    Logger.log("검색 엔진 재인덱싱 요청 시작...");
    Logger.log("엔드포인트: " + API_ENDPOINT);
    
    const response = UrlFetchApp.fetch(API_ENDPOINT, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();
    
    Logger.log("응답 코드: " + responseCode);
    Logger.log("응답 내용: " + responseText);
    
    if (responseCode === 200) {
      const jsonResponse = JSON.parse(responseText);
      
      Browser.msgBox(
        '✓ 재인덱싱 완료',
        jsonResponse.message,
        Browser.Buttons.OK
      );
      
      logToSheet("검색 엔진 재인덱싱", "성공", jsonResponse.message);
    } else {
      const errorResponse = JSON.parse(responseText);
      const errorMessage = errorResponse.message || "알 수 없는 오류";
      
      Browser.msgBox(
        '✗ 오류 발생',
        '검색 엔진 재인덱싱 중 오류가 발생했습니다:\n' + errorMessage,
        Browser.Buttons.OK
      );
      
      logToSheet("검색 엔진 재인덱싱", "실패", errorMessage);
    }
  } catch (e) {
    Logger.log("예외 발생: " + e.toString());
    Browser.msgBox(
      '✗ 오류 발생',
      '검색 엔진 재인덱싱 중 오류가 발생했습니다:\n' + e.toString(),
      Browser.Buttons.OK
    );
    
    logToSheet("검색 엔진 재인덱싱", "오류", e.toString());
  }
}

// ============================================================================
// CSV 내보내기 함수
// ============================================================================

/**
 * 문서 목록을 CSV로 내보냅니다.
 */
function exportDocumentListToCSV() {
  const API_ENDPOINT = FLASK_APP_URL + "/api/admin/export_csv";
  
  const options = {
    'method': 'post',
    'contentType': 'application/json',
    'payload': JSON.stringify({
      'api_key': API_KEY
    }),
    'muteHttpExceptions': true
  };
  
  try {
    Logger.log("CSV 내보내기 요청 시작...");
    
    const response = UrlFetchApp.fetch(API_ENDPOINT, options);
    const responseCode = response.getResponseCode();
    
    if (responseCode === 200) {
      const blob = response.getBlob();
      const fileName = "document_list_" + new Date().getTime() + ".csv";
      
      // 현재 폴더에 파일 저장
      const folder = DriveApp.getRootFolder();
      folder.createFile(blob).setName(fileName);
      
      Browser.msgBox(
        '✓ CSV 내보내기 완료',
        '파일명: ' + fileName,
        Browser.Buttons.OK
      );
      
      logToSheet("CSV 내보내기", "성공", fileName);
    } else {
      Browser.msgBox(
        '✗ 오류 발생',
        'CSV 내보내기 중 오류가 발생했습니다.',
        Browser.Buttons.OK
      );
      
      logToSheet("CSV 내보내기", "실패", "응답 코드: " + responseCode);
    }
  } catch (e) {
    Logger.log("예외 발생: " + e.toString());
    Browser.msgBox(
      '✗ 오류 발생',
      'CSV 내보내기 중 오류가 발생했습니다:\n' + e.toString(),
      Browser.Buttons.OK
    );
    
    logToSheet("CSV 내보내기", "오류", e.toString());
  }
}

// ============================================================================
// 유틸리티 함수
// ============================================================================

/**
 * 스프레드시트의 로그 시트에 작업 로그를 기록합니다.
 */
function logToSheet(action, status, message) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let logSheet = spreadsheet.getSheetByName("작업 로그");
    
    // 로그 시트가 없으면 생성
    if (!logSheet) {
      logSheet = spreadsheet.insertSheet("작업 로그");
      logSheet.appendRow(["시간", "작업", "상태", "메시지"]);
    }
    
    // 로그 추가
    const timestamp = new Date().toLocaleString('ko-KR');
    logSheet.appendRow([timestamp, action, status, message]);
    
    // 시트 정렬 (최신 항목이 위에 오도록)
    logSheet.sort(1, false);
  } catch (e) {
    Logger.log("로그 기록 오류: " + e.toString());
  }
}

/**
 * 설정 확인 함수
 * 설정이 올바른지 확인합니다.
 */
function checkConfiguration() {
  Logger.log("=== 설정 확인 ===");
  Logger.log("Flask App URL: " + FLASK_APP_URL);
  Logger.log("API Key: " + (API_KEY === "YOUR_API_KEY" ? "⚠ 설정되지 않음" : "✓ 설정됨"));
  
  if (FLASK_APP_URL === "YOUR_FLASK_APP_URL") {
    Logger.log("⚠ Flask App URL을 설정해주세요!");
  } else {
    Logger.log("✓ Flask App URL 설정됨");
  }
  
  if (API_KEY === "YOUR_API_KEY") {
    Logger.log("⚠ API Key를 설정해주세요!");
  } else {
    Logger.log("✓ API Key 설정됨");
  }
  
  Logger.log("=================");
}

/**
 * 간단한 연결 테스트
 */
function testConnection() {
  const API_ENDPOINT = FLASK_APP_URL + "/api/categories";
  
  const options = {
    'method': 'get',
    'muteHttpExceptions': true
  };
  
  try {
    Logger.log("연결 테스트 중...");
    const response = UrlFetchApp.fetch(API_ENDPOINT, options);
    const responseCode = response.getResponseCode();
    
    if (responseCode === 200) {
      Logger.log("✓ 연결 성공!");
      const data = JSON.parse(response.getContentText());
      Logger.log("카테고리: " + data.categories.join(", "));
    } else {
      Logger.log("✗ 연결 실패 (응답 코드: " + responseCode + ")");
    }
  } catch (e) {
    Logger.log("✗ 연결 오류: " + e.toString());
  }
}

// ============================================================================
// 메뉴 생성 함수
// ============================================================================

/**
 * 스프레드시트에 커스텀 메뉴를 추가합니다.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  ui.createMenu('📄 문서 관리')
    .addItem('✓ 문서 분석 시작', 'triggerDocumentAnalysis')
    .addItem('🔄 검색 엔진 재인덱싱', 'triggerReindexSearch')
    .addItem('📥 CSV 내보내기', 'exportDocumentListToCSV')
    .addSeparator()
    .addItem('⚙️ 설정 확인', 'checkConfiguration')
    .addItem('🔗 연결 테스트', 'testConnection')
    .addToUi();
}
