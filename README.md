# 🚀 PyhgoShift: AI OP Knowledge (문서 관리 플랫폼)
> **"인간의 개입을 0으로 만드는 문서 지능화의 시작"**

본 프로젝트는 경기도교육청 정보자원통합 사업의 효율성을 극대화하기 위해 설계된 **AI 기반 차세대 문서 관리 및 자동 분류 시스템**입니다. NVIDIA의 초고성능 클라우드 AI와 Ollama 기반의 오프라인 로컬 AI를 모두 지원하며, 산적해 있는 운영 문서를 스스로 읽고 요약하여 체계적으로 분류합니다.

---

## 🏛️ 'The 7 Parks' 아키텍처
본 시스템은 7가지 페르소나 아키텍처를 기반으로 설계되었습니다.
- **파일럿 박 (CPO)**: 문서 관리 체계 및 폴더 구조 설계
- **이노베이터 박 (CTO)**: Flask & Glassmorphism 기반 프리미엄 대시보드 구현
- **고든 박 (CSO)**: 로컬 파일 시스템 보안 및 데이터 정합성 검증
- **시냅스 박 (COO)**: API 연동 및 데이터베이스(SQLite/Whoosh) 최적화
- **프롬프트 박 (CAO)**: 문서 요약 및 분류를 위한 정밀 프롬프트 설계

---

## ✨ 핵심 기능 (Key Features)

### 1. 하이브리드 AI 분석 엔진
- **Cloud Mode**: NVIDIA API (Qwen 3.5 122B 등)를 사용한 초정밀 분석 (인터넷 필요)
- **Local Mode**: **Ollama** 연동을 통한 완전 폐쇄망(Offline) 분석 지원
- **추천 모델**: `exaone3.5:2.4b` (속도 중점), `qwen2.5:7b` (품질 중점)

### 2. 가이브 모드(Vibe) 대시보드 v2
- **운영문서 폴더 선택**: 시스템 내의 어떤 폴더든 선택 시 즉시 인덱스 로드
- **실시간 프로그래스**: 문서 스캔, 텍스트 추출, AI 분류 과정을 실시간 게이지와 로그로 확인
- **스마트 검색**: 파일명뿐만 아니라 AI가 생성한 '문서 개요'와 '키워드' 기반 검색 가능

### 3. 지능형 분류 및 표준화
- **자동 분류**: 주제 영역(HW, SW, NW 등)에 따른 자동 카테고리 지정
- **파일명 표준화**: `[카테고리] 신규파일명_날짜.ext` 형식으로 물리적 파일 자동 변경 및 백업
- **텍스트 추출기**: Excel(XLSX), PPTX, PDF, HWP 등 공공기관 필수 포맷 모두 대응

---

## 🛠️ 설치 및 설정 가이드 (Installation)

### 1. 환경 준비
- **Python 3.9+** 설치
- (오프라인 사용 시) **Ollama** 설치 및 모델 다운로드 (`ollama pull exaone3.5:2.4b`)

### 2. 패키지 설치
```bash
pip install -r requirements.txt
```

### 3. 설정 (config.json)
`config.json` 파일을 생성하여 아래와 같이 설정하거나, 웹 화면의 [환경설정] 탭에서 직접 입력하세요.
```json
{
    "target_directory": "D:\\OperatingDocs",
    "categories": "HW, SW, NW, 보안, 정책, 매뉴얼",
    "ai_model": "ollama/exaone3.5:2.4b",
    "api_key": "YOUR_NVIDIA_API_KEY_IF_CLOUD"
}
```

---

## 🚀 실행 (Usage)

1. 서버 실행:
   ```bash
   python app.py
   ```
2. 웹 접속: `http://localhost:5000` 접속
3. **폴더 선택**: [대시보드]에서 [운영파일 폴더 선택] 버튼 클릭
4. **분석**: [문서관리] 탭에서 로봇 가동 버튼을 눌러 AI 분류 시작
5. **검색**: [대시보드]에서 키워드로 즉시 문서 조회 및 실행 (더블 클릭 시 열기)

---

## 📂 프로젝트 구조 (Structure)
```text
.
├── app.py                # Flask 웹 서버 및 API 엔드포인트
├── ai_document_analysis.py # AI 분석 및 텍스트 추출 핵심 엔진
├── document_processor.py   # 파일 물리적 처리 (이동, 이름 변경)
├── search_engine.py      # Whoosh 기반 텍스트 엔진
├── templates/
│   └── index.html        # Glassmorphism 디자인 웹 UI
├── requirements.txt      # 의존성 패키지 목록
└── .gitignore            # 보안용 업로드 제외 설정
```

---

## 📧 Contact & Support
- **Project Owner**: PyhgoShift Deployment Team
- **Philosophy**: INNOVATIVE EGO DESTRUCTION

---
*본 프로젝트는 경기도교육청 정보자원통합 사업의 지적 자산을 보호하며, AI 기반의 효율적인 업무 환경을 조성하는 데 목적이 있습니다.*
