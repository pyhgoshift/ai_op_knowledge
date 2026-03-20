#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
경기도교육청 정보자원통합 사업 문서 AI 분석 모듈
문서에서 텍스트를 추출하고 AI를 활용하여 요약, 설명, 키워드, 분류를 생성합니다.
"""

import os
import sys
import sqlite3
import datetime
import json
import re
from pathlib import Path

# 문서 처리 라이브러리
from openpyxl import load_workbook
from pptx import Presentation
from PyPDF2 import PdfReader

# NVIDIA API 설정 (기본값)
NVIDIA_API_KEY = os.environ.get("NVIDIA_API_KEY", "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")


# ============================================================================
# 텍스트 추출 함수들
# ============================================================================

def extract_text_from_excel(file_path):
    """Excel 파일에서 텍스트 추출"""
    try:
        workbook = load_workbook(file_path)
        text = []
        for sheet in workbook.worksheets:
            text.append(f"[시트: {sheet.title}]")
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value:
                        text.append(str(cell.value))
        return " ".join(text)
    except Exception as e:
        print(f"Excel 추출 오류 ({file_path}): {e}")
        return ""


def extract_text_from_pptx(file_path):
    """PowerPoint 파일에서 텍스트 추출"""
    try:
        prs = Presentation(file_path)
        text = []
        for slide_idx, slide in enumerate(prs.slides, 1):
            text.append(f"[슬라이드 {slide_idx}]")
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text:
                    text.append(shape.text)
        return " ".join(text)
    except Exception as e:
        print(f"PowerPoint 추출 오류 ({file_path}): {e}")
        return ""


def extract_text_from_pdf(file_path):
    """PDF 파일에서 텍스트 추출"""
    try:
        reader = PdfReader(file_path)
        text = []
        for page_idx, page in enumerate(reader.pages, 1):
            page_text = page.extract_text()
            if page_text:
                text.append(f"[페이지 {page_idx}]")
                text.append(page_text)
        return " ".join(text)
    except Exception as e:
        print(f"PDF 추출 오류 ({file_path}): {e}")
        return ""


def extract_text_from_hwp(file_path):
    """HWP 파일에서 텍스트 추출 (기본 구현)"""
    try:
        # hwp5.py 또는 pyhwp 라이브러리가 필요합니다.
        # 현재는 파일명을 기반으로 간단한 처리만 수행
        print(f"경고: HWP 파일 처리는 완전히 구현되지 않았습니다 ({file_path})")
        return f"HWP 파일: {os.path.basename(file_path)}"
    except Exception as e:
        print(f"HWP 추출 오류 ({file_path}): {e}")
        return ""


def get_document_text(file_path):
    """파일 형식에 따라 텍스트 추출"""
    _, ext = os.path.splitext(file_path)
    ext = ext.lower()
    
    if ext == ".xlsx" or ext == ".xls":
        return extract_text_from_excel(file_path)
    elif ext == ".pptx" or ext == ".ppt":
        return extract_text_from_pptx(file_path)
    elif ext == ".pdf":
        return extract_text_from_pdf(file_path)
    elif ext == ".hwp":
        return extract_text_from_hwp(file_path)
    else:
        print(f"지원하지 않는 파일 형식: {file_path}")
        return ""


# ============================================================================
# AI 분석 함수
# ============================================================================

def analyze_document_with_ai(document_text, file_name="", ai_model=None, ai_api_key=None, custom_categories=None):
    """
    OpenAI/Nvidia API를 사용하여 문서 분석
    주제영역(카테고리), 파일명, 요약을 생성합니다.
    """
    categories_str = custom_categories if custom_categories else "HW, SW, NW, 보안, 정책, 매뉴얼, 기타"
    
    if not document_text or not document_text.strip():
        return {
            "category": "기타",
            "summary": os.path.splitext(file_name)[0][:30],
            "new_filename": "빈문서",
            "description": "문서 내용이 비어있습니다."
        }
    
    # 텍스트 길이 제한 (API 토큰 제한 고려)
    max_text_length = 3000
    if len(document_text) > max_text_length:
        document_text = document_text[:max_text_length] + "..."
    
    prompt = f"""
당신은 문서 분류 및 분석 전문가입니다. 다음 문서 내용을 정밀 분석하여 JSON 형식으로만 응답해 주세요.

[요청 사항]
1. 'category': 제시된 분류 체계 [{categories_str}] 중 문서의 성격에 부합하는 하나를 선택하세요. 
   - 문서가 어떤 범주에도 확실하게 속하지 않거나 판단이 모호하다면 반드시 '기타'로 분류하십시오.
2. 'new_filename': 문서의 핵심 주제를 가장 잘 나타내는 직관적인 한글 파일명을 생성하세요. (확장자 제외, 공백 없이 10자 이내, 특수문자 금지)
3. 'summary': 문서의 목적, 주요 내용, 대상 등을 포함하여 100자 이내로 구체적이고 명확한 '문서 개요'를 작성하세요. 
   - 단순한 나열이 아닌, 문서를 읽지 않고도 내용을 파악할 수 있도록 핵심 정보를 담아야 합니다.
4. 'keywords': 문서에서 추출한 핵심 키워드 3~5개를 쉼표로 구분하여 작성하세요.
5. 'description': 문서에 대한 추가적인 상세 설명을 100자 이내로 작성하세요.

[분석 대상 문서 내용]
파일명: {file_name}
내용 요약본:
{document_text}

[응답 형식]
반드시 유효한 JSON 형식이어야 하며, 마크다운 코드 블록 없이 순수 JSON만 반환하세요.
예: {{"category": "...", "new_filename": "...", "summary": "...", "keywords": "...", "description": "..."}}
"""
    
    try:
        import requests
        
        target_model = ai_model if ai_model else "qwen/qwen3.5-122b-a10b"
        target_api_key = ai_api_key if ai_api_key else NVIDIA_API_KEY
        
        # Ollama 로컬 분석 지원 (ollama/ 접두사 사용)
        is_ollama = target_model.startswith("ollama/")
        if is_ollama:
            # ollama/ 접두사 제거하여 순수 모델명 추출
            actual_model = target_model.replace("ollama/", "")
            invoke_url = "http://localhost:11434/v1/chat/completions" # Ollama OpenAI 호환 API
            headers = {
                "Content-Type": "application/json"
            }
        else:
            actual_model = target_model
            invoke_url = "https://integrate.api.nvidia.com/v1/chat/completions"
            headers = {
                "Authorization": f"Bearer {target_api_key}",
                "Accept": "application/json"
            }
        
        payload = {
            "model": actual_model,
            "messages": [
                {
                    "role": "system",
                    "content": "You are a helpful assistant that analyzes documents and extracts key information in Korean. Output must be valid JSON ONLY without any markdown formatting or extra text."
                },
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            "max_tokens": 1024,
            "temperature": 0.3,
            "top_p": 0.95,
            "stream": False
        }
        
        response = requests.post(invoke_url, headers=headers, json=payload, timeout=60) # 로컬은 시간이 더 걸릴 수 있음
        response.raise_for_status()
        
        resp_json = response.json()
        ai_output = resp_json['choices'][0]['message']['content'].strip()
        
        if "```json" in ai_output:
            ai_output = ai_output.split("```json")[-1].split("```")[0].strip()
        elif "```" in ai_output:
            ai_output = ai_output.split("```")[-1].split("```")[0].strip()
        
        result = json.loads(ai_output)
        
        # 키워드 처리
        kw_data = result.get("keywords") or ""
        if isinstance(kw_data, list):
            kw_data = ", ".join(kw_data)
        elif not isinstance(kw_data, str):
            kw_data = str(kw_data)
            
        return {
            "category": result.get("category") or "기타",
            "summary": (result.get("summary") or "")[:100],
            "new_filename": (result.get("new_filename") or "분석문서").replace(" ", "")[:10],
            "description": (result.get("description") or "")[:100],
            "keywords": kw_data[:100]
        }
    except Exception as e:
        print(f"AI 분석 오류: {e}")
        return {
            "category": "기타",
            "summary": f"내용 분석 오류 ({os.path.splitext(file_name)[0]})",
            "new_filename": "오류문서",
            "description": f"에러: {str(e)}",
            "keywords": "오류"
        }


# ============================================================================
# 데이터베이스 함수
# ============================================================================

def initialize_database(db_path):
    """SQLite 데이터베이스 초기화"""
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
    print(f"데이터베이스 초기화 완료: {db_path}")


def save_document_metadata(db_path, metadata):
    """문서 메타데이터를 데이터베이스에 저장"""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    cursor.execute("""
        INSERT INTO documents 
        (original_filename, new_filename, summary, description, keywords, category, file_path, processed_date)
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


def document_exists(db_path, file_path):
    """문서가 이미 데이터베이스에 있는지 확인"""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    cursor.execute("SELECT id FROM documents WHERE file_path = ?", (file_path,))
    result = cursor.fetchone()
    conn.close()
    
    return result is not None


# ============================================================================
# 메인 분석 함수
# ============================================================================

def run_analysis(target_directory, db_path, ai_model=None, ai_api_key=None, custom_categories=None):
    """
    지정된 디렉토리의 모든 문서를 분석하고 메타데이터를 저장합니다.
    """
    print(f"\n{'='*70}")
    print(f"문서 분석 시작: {target_directory}")
    if ai_model:
        print(f"적용 모델: {ai_model}")
    print(f"{'='*70}\n")
    
    base_dir = os.path.dirname(os.path.abspath(__file__)) if '__file__' in globals() else os.getcwd()
    progress_file = os.path.join(base_dir, 'analysis_progress.json')
    
    def update_progress(current, total, filename, status="running"):
        try:
            with open(progress_file, 'w', encoding='utf-8') as pf:
                json.dump({"status": status, "current": current, "total": total, "currentFile": filename}, pf, ensure_ascii=False)
        except:
            pass

    update_progress(0, 0, "스캔 진행 중...")

    # 색인 JSON 파일 경로 설정 (폴더명_index.json)
    folder_name = os.path.basename(os.path.normpath(target_directory))
    json_index_path = os.path.join(target_directory, f"{folder_name}_index.json")
    
    index_data = {}
    if os.path.exists(json_index_path):
        try:
            with open(json_index_path, 'r', encoding='utf-8') as f:
                index_data = json.load(f)
        except Exception as e:
            print(f"JSON 인덱스 로드 오류: {e}")

    # 지원 확장자 등록
    supported_extensions = [".xlsx", ".xls", ".pptx", ".ppt", ".pdf", ".hwp", ".doc", ".docx"]
    
    # 1단계: 분석 대상 수집 (이미 JSON에 있는 것 제외)
    target_files = []
    indexed_originals = {meta.get("original_filename") for meta in index_data.values() if isinstance(meta, dict)}
    
    for root, _, files in os.walk(target_directory):
        for file_name in files:
            file_path = os.path.join(root, file_name)
            _, ext = os.path.splitext(file_name)
            
            if ext.lower() not in supported_extensions:
                continue
            
            if file_name in indexed_originals or str(file_name).endswith("_index.json"):
                continue # 이미 인덱싱되었거나 인덱스 파일 자체인 경우 스킵
                
            target_files.append((root, file_name, file_path, ext))
            
    total_files = len(target_files)
    processed_count = 0
    skipped_count = 0
    
    if total_files == 0:
        update_progress(0, 0, "신규 대상 문서가 없습니다.", "completed")
        return 0

    # 2단계: 순차 분석 처리
    for idx, f_info in enumerate(target_files):
        root, file_name, file_path, ext = f_info
        update_progress(idx, total_files, file_name)
        
        print(f"\n[{idx+1}/{total_files} 처리 중] {file_name}")
        
        # 텍스트 추출
        print(f"  → 텍스트 추출 중...")
        document_text = get_document_text(file_path)
        if not document_text:
            print(f"  ⚠ 텍스트 추출 실패")
            skipped_count += 1
            continue
            
        print(f"  → 추출된 텍스트 길이: {len(document_text)} 자")
        
        # AI 분석
        print(f"  → AI 분석 중...")
        ai_result = analyze_document_with_ai(document_text, file_name, ai_model, ai_api_key, custom_categories)
        print(f"  ✓ 주제: {ai_result['category']}")
        print(f"  ✓ 신규파일명: {ai_result['new_filename']}")
        
        # 메타데이터 생성 및 파일명 규칙(한글파일명_YYMMDD) 적용
        base_new_name = ai_result["new_filename"]
        base_new_name = re.sub(r'[\\/*?:"<>|]', "", base_new_name) # 특수기호 제거
        today_str = datetime.datetime.now().strftime("%y%m%d")
        final_new_filename = f"{base_new_name}_{today_str}{ext}"
        new_file_path = os.path.join(root, final_new_filename)
        
        # 파일 이름 물리적 변경
        try:
            os.rename(file_path, new_file_path)
            print(f"  ✓ 파일 변경 완료: {file_name} -> {final_new_filename}")
        except Exception as e:
            print(f"  ⚠ 파일 변경 실패: {e}")
            new_file_path = file_path # 실패시 원본경로 유지
            final_new_filename = file_name
            
        # JSON 증분 업데이트
        index_data[final_new_filename] = {
            "category": ai_result["category"],
            "summary": ai_result["summary"],
            "description": ai_result["description"],
            "original_filename": file_name,
            "processed_date": datetime.datetime.now().isoformat(),
            "file_path": new_file_path
        }
        
        with open(json_index_path, 'w', encoding='utf-8') as f:
            json.dump(index_data, f, ensure_ascii=False, indent=4)
            
        processed_count += 1
        
    update_progress(total_files, total_files, "분석 완료", "completed")
    
    print(f"\n{'='*70}")
    print(f"분석 완료!")
    print(f"  - 처리된 문서: {processed_count}개")
    print(f"  - 건너뛴/실패한 문서: {skipped_count}개")
    print(f"{'='*70}\n")
    
    return processed_count


if __name__ == "__main__":
    # 테스트 실행
    if len(sys.argv) > 1:
        target_dir = sys.argv[1]
    else:
        target_dir = "./raw_documents"
    
    db_path = "./documents.db"
    run_analysis(target_dir, db_path)
