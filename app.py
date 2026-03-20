#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
경기도교육청 정보자원통합 사업 문서 관리 시스템
Flask 웹 애플리케이션
"""

import os
import sys
import sqlite3
import json
import tkinter as tk
from tkinter import filedialog
from pathlib import Path
from flask import Flask, render_template, request, jsonify, send_file

# 같은 디렉토리의 모듈 임포트
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ai_document_analysis
import document_processor
from search_engine import DocumentSearchEngine

# ============================================================================
# Flask 애플리케이션 설정
# ============================================================================

app = Flask(__name__)
app.config['JSON_AS_ASCII'] = False  # 한글 JSON 처리

# 경로 설정
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app.config['DATABASE'] = os.path.join(BASE_DIR, 'documents.db')
app.config['RAW_DOCUMENTS_DIR'] = os.path.join(BASE_DIR, 'raw_documents')
app.config['PROCESSED_DOCUMENTS_DIR'] = os.path.join(BASE_DIR, 'processed_documents')
app.config['WHOOSH_INDEX_DIR'] = os.path.join(BASE_DIR, 'whoosh_index')

# API 키 (환경 변수에서 로드, 없으면 기본값)
API_KEY = os.environ.get('MY_APP_API_KEY', 'default_api_key_change_me')

# 검색 엔진 초기화
search_engine = DocumentSearchEngine(app.config['DATABASE'], app.config['WHOOSH_INDEX_DIR'])

# ============================================================================
# 데이터베이스 함수
# ============================================================================

def get_db():
    """데이터베이스 연결"""
    db = sqlite3.connect(app.config['DATABASE'])
    db.row_factory = sqlite3.Row
    return db


# ============================================================================
# 웹 페이지 라우트
# ============================================================================

@app.route('/')
def index():
    """메인 페이지"""
    return render_template('index.html')


# ============================================================================
# API 라우트 - 설정 및 상태
# ============================================================================

@app.route('/api/config', methods=['GET', 'POST'])
def manage_config():
    config_path = os.path.join(BASE_DIR, 'config.json')
    if request.method == 'GET':
        if os.path.exists(config_path): # Corrected config_file to config_path
            try:
                with open(config_path, 'r', encoding='utf-8') as f: # Corrected config_file to config_path
                    return jsonify(json.load(f))
            except:
                pass
        return jsonify({
            "target_directory": os.path.join(BASE_DIR, "raw_documents"),
            "categories": "HW, SW, NW, 보안, 정책, 매뉴얼",
            "ai_model": "qwen/qwen3.5-122b-a10b",
            "api_key": ""
        })
    else:
        data = request.get_json()
        try: # Added try block for file write
            with open(config_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
            return jsonify({"status": "success"})
        except Exception as e:
            return jsonify({"status": "error", "message": str(e)}), 500

@app.route('/api/browse_operating_folder', methods=['POST'])
def browse_operating_folder():
    """운영문서 폴더 선택 및 해당 폴더 내 색인 파일 확인"""
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    
    target_dir = filedialog.askdirectory(title="운영문서 폴더를 선택하세요")
    root.destroy()
    
    if not target_dir:
        return jsonify({"status": "cancelled"})
    
    # 해당 폴더에 {폴더명}_index.json 파일이 있는지 확인
    idx_filename = f"{os.path.basename(os.path.normpath(target_dir))}_index.json"
    json_index_path = os.path.join(target_dir, idx_filename)
    
    index_exists = os.path.exists(json_index_path)
    
    # 설정 파일 업데이트 (우선순위를 위해 target_directory 반영)
    if index_exists:
        config_path = os.path.join(BASE_DIR, 'config.json')
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                config = json.load(f)
            config['target_directory'] = target_dir
            with open(config_path, 'w', encoding='utf-8') as f:
                json.dump(config, f, ensure_ascii=False, indent=4)
                
    return jsonify({
        "status": "success",
        "target_dir": target_dir,
        "index_file": idx_filename,
        "index_exists": index_exists
    })

@app.route('/api/check_new_files', methods=['POST'])
def check_new_files():
    data = request.get_json() or {}
    target_dir = data.get('target_directory', '')
    
    if not os.path.exists(target_dir):
        return jsonify({"count": 0, "status": "dir_not_found"})
    
    supported_extensions = [".xlsx", ".xls", ".pptx", ".ppt", ".pdf", ".hwp", ".doc", ".docx"]
    
    # Check indexed files
    idx_filename = f"{os.path.basename(os.path.normpath(target_dir))}_index.json"
    json_index_path = os.path.join(target_dir, idx_filename)
    indexed_files = set()
    if os.path.exists(json_index_path):
        try:
            with open(json_index_path, 'r', encoding='utf-8') as f:
                index_data = json.load(f)
                for final_name, meta in index_data.items():
                    indexed_files.add(meta.get('original_filename'))
        except:
            pass
            
    # Count unindexed
    new_files_count = 0
    for root, _, files in os.walk(target_dir):
        for file in files:
            _, ext = os.path.splitext(file)
            if ext.lower() in supported_extensions:
                if file not in indexed_files:
                    new_files_count += 1
                    
    return jsonify({
        "count": new_files_count, 
        "status": "success",
        "index_file": idx_filename,
        "target_dir": target_dir
    })

@app.route('/api/progress', methods=['GET'])
def get_progress():
    progress_file = os.path.join(BASE_DIR, 'analysis_progress.json')
    if os.path.exists(progress_file):
        try:
            with open(progress_file, 'r', encoding='utf-8') as f:
                return jsonify(json.load(f))
        except:
            pass
    return jsonify({"status": "idle", "current": 0, "total": 0, "currentFile": ""})


# ============================================================================
# API 라우트 - 검색 및 조회
# ============================================================================

@app.route('/api/search', methods=['POST'])
def search_documents():
    """
    문서 검색 API
    JSON 데이터베이스 우선
    """
    data = request.get_json() or {}
    query = data.get('query', '').strip()
    category_filter = data.get('category', '').strip() or None
    
    # Config에서 target_directory 가져오기
    target_dir = ""
    config_path = os.path.join(BASE_DIR, 'config.json')
    if os.path.exists(config_path):
        try:
            import json
            with open(config_path, 'r', encoding='utf-8') as f:
                target_dir = json.load(f).get('target_directory', '')
        except:
            pass

    results = []
    idx_info = "global"

    # 우선적으로 선택된 폴더 내의 JSON 인덱스를 검색
    if target_dir and os.path.exists(target_dir):
        idx_filename = f"{os.path.basename(os.path.normpath(target_dir))}_index.json"
        json_index_path = os.path.join(target_dir, idx_filename)
        
        if os.path.exists(json_index_path):
            try:
                with open(json_index_path, 'r', encoding='utf-8') as f:
                    index_data = json.load(f)
                
                idx_info = idx_filename
                
                # 인덱스 데이터를 순회하며 필터링 및 검색어 매칭
                for filename, meta in index_data.items():
                    # 카테고리 필터
                    doc_cat = meta.get('category', '기타')
                    if category_filter and category_filter not in doc_cat:
                        continue
                    
                    # 검색어 필터 (파일명 또는 요약에 포함되어야 함)
                    if query:
                        q_lower = query.lower()
                        match = (q_lower in filename.lower() or 
                                 q_lower in meta.get('summary', '').lower() or 
                                 q_lower in meta.get('original_filename', '').lower())
                        if not match:
                            continue
                            
                    results.append({
                        'new_filename': filename,
                        'summary': meta.get('summary', ''),
                        'original_filename': meta.get('original_filename', ''),
                        'file_path': meta.get('file_path', ''),
                        'category': doc_cat
                    })
                
                results.reverse() # 최신순
                
                return jsonify({
                    'query': query,
                    'results': results,
                    'total': len(results),
                    'index_file': idx_info
                })
            except Exception as e:
                print(f"JSON 인덱스 로드 실패 (Search): {e}")

    # JSON 인덱스가 없거나 실패한 경우 Whoosh 검색 (하위 호환)
    results = search_engine.search(query, category_filter, limit=100)
    
    return jsonify({
        'query': query,
        'results': results,
        'total': len(results),
        'index_file': 'sqlite/whoosh (global)'
    })

@app.route('/api/open', methods=['POST'])
def open_document():
    """호스트 OS의 로컬 프로그램으로 파일을 직접 열기 (Windows 전용)"""
    data = request.get_json() or {}
    file_path = data.get('file_path', '').replace('\\\\', '\\')
    
    print(f"[파일 열기 요청] {file_path}")
    
    if os.path.exists(file_path):
        try:
            # Windows에서 공백이나 한글 포함 경로를 안전하게 처리하기 위해 겹따옴표 처리 가능성이 있으나 startfile은 객체로 인식함
            os.startfile(os.path.normpath(file_path))
            return jsonify({'status': 'success'})
        except Exception as e:
            print(f"[에러] 파일 열기 실패: {e}")
            return jsonify({'status': 'error', 'message': str(e)}), 500
    else:
        print(f"[에러] 파일을 찾을 수 없음: {file_path}")
        return jsonify({'status': 'error', 'message': f'파일을 찾을 수 없습니다: {file_path}'}), 404


@app.route('/api/document/<int:doc_id>')
def get_document_detail(doc_id):
    """
    문서 상세 정보 조회 API
    """
    doc = search_engine.get_document_by_id(doc_id)
    
    if not doc:
        return jsonify({'error': '문서를 찾을 수 없습니다.'}), 404
    
    return jsonify(doc)


@app.route('/api/categories')
def get_categories():
    """
    모든 카테고리 조회 API
    """
    categories = search_engine.get_categories()
    return jsonify({'categories': categories})


@app.route('/api/download/<int:doc_id>')
def download_document(doc_id):
    """
    문서 다운로드 API
    """
    doc = search_engine.get_document_by_id(doc_id)
    
    if not doc or not os.path.exists(doc['file_path']):
        return jsonify({'error': '문서를 찾을 수 없습니다.'}), 404
    
    return send_file(
        doc['file_path'],
        as_attachment=True,
        download_name=doc['new_filename']
    )


@app.route('/api/statistics')
def get_statistics():
    """문서 통계 조회 API (선택된 폴더 인덱스 우선)"""
    # 1. Config에서 target_directory 확인
    target_dir = ""
    config_path = os.path.join(BASE_DIR, 'config.json')
    if os.path.exists(config_path):
        try:
            import json
            with open(config_path, 'r', encoding='utf-8') as f:
                target_dir = json.load(f).get('target_directory', '')
        except:
            pass

    # 2. 로컬 JSON 인덱스 확인
    if target_dir and os.path.exists(target_dir):
        idx_filename = f"{os.path.basename(os.path.normpath(target_dir))}_index.json"
        json_index_path = os.path.join(target_dir, idx_filename)
        
        if os.path.exists(json_index_path):
            try:
                with open(json_index_path, 'r', encoding='utf-8') as f:
                    index_data = json.load(f)
                
                category_stats = {}
                for meta in index_data.values():
                    cat = meta.get('category', '기타')
                    category_stats[cat] = category_stats.get(cat, 0) + 1
                
                return jsonify({
                    'total_documents': len(index_data),
                    'category_statistics': category_stats,
                    'source': 'json_folder'
                })
            except:
                pass

    # 3. 인덱스 없으면 전역 DB 사용 (기존 로직 하위 호환)
    db = get_db()
    cursor = db.cursor()
    try:
        cursor.execute("SELECT COUNT(*) FROM documents")
        total_docs = cursor.fetchone()[0]
        cursor.execute("SELECT category, COUNT(*) as count FROM documents WHERE category IS NOT NULL GROUP BY category")
        category_stats = {row[0]: row[1] for row in cursor.fetchall()}
        db.close()
        return jsonify({
            'total_documents': total_docs,
            'category_statistics': category_stats,
            'source': 'global_db'
        })
    except Exception as e:
        if db: db.close()
        return jsonify({'error': str(e)}), 500


# ============================================================================
# API 라우트 - 관리 기능 (API 키 인증 필요)
# ============================================================================

@app.route('/api/select_directory', methods=['GET'])
def select_directory():
    """서버 호스트 파일 탐색기를 열어 디렉토리를 선택"""
    def open_dialog():
        root = tk.Tk()
        root.withdraw()
        root.attributes('-topmost', 1)
        path = filedialog.askdirectory(parent=root, title="AI 분석 대상 폴더를 선택하세요")
        root.destroy()
        return path

    try:
        dir_path = open_dialog()
        if dir_path:
            dir_path = os.path.normpath(dir_path)
            return jsonify({'status': 'success', 'path': dir_path})
        else:
            return jsonify({'status': 'canceled'})
    except Exception as e:
        return jsonify({'status': 'error', 'message': str(e)}), 500

def verify_api_key(request):
    """API 키 검증"""
    data = request.get_json() or {}
    provided_key = data.get('api_key', '')
    return provided_key == API_KEY


@app.route('/api/admin/start_analysis', methods=['POST'])
def start_analysis():
    """
    문서 분석 시작 API (Google Apps Script 연동용)
    
    요청 바디:
    {
        "api_key": "YOUR_API_KEY",
        "target_directory": "/path/to/documents" (선택사항)
    }
    """
    if not verify_api_key(request):
        return jsonify({'status': 'error', 'message': '인증 실패'}), 401
    
    data = request.get_json() or {}
    target_directory = data.get('target_directory', app.config['RAW_DOCUMENTS_DIR'])
    
    ai_model = data.get('ai_model')
    ai_api_key = data.get('ai_api_key')
    custom_categories = data.get('custom_categories') # API에서 받는 커스텀 카테고리
    
    try:
        print(f"\n[API] 문서 분석 시작 요청: {target_directory}")
        if ai_model:
            print(f"[API] 적용 모델: {ai_model}")
        
        # 1. 문서 분석
        count = ai_document_analysis.run_analysis(
            target_directory, 
            app.config['DATABASE'],
            ai_model=ai_model,
            ai_api_key=ai_api_key,
            custom_categories=custom_categories
        )
        
        # 2. 문서 분류 및 파일명 변경 (레거시 무시, ai_document_analysis에서 이미 수행함)
        # processed_count = count
        processed_count = count
        
        # 3. 검색 엔진 인덱스 업데이트
        search_engine.index_documents()
        
        return jsonify({
            'status': 'success',
            'message': f'문서 분석 및 처리 완료',
            'analyzed_documents': count,
            'processed_documents': processed_count
        })
    except Exception as e:
        print(f"[API] 오류: {str(e)}")
        return jsonify({
            'status': 'error',
            'message': f'분석 중 오류 발생: {str(e)}'
        }), 500


@app.route('/api/admin/reindex_search', methods=['POST'])
def reindex_search():
    """
    검색 엔진 재인덱싱 API (Google Apps Script 연동용)
    
    요청 바디:
    {
        "api_key": "YOUR_API_KEY"
    }
    """
    if not verify_api_key(request):
        return jsonify({'status': 'error', 'message': '인증 실패'}), 401
    
    try:
        print("\n[API] 검색 엔진 재인덱싱 요청")
        search_engine.index_documents()
        
        return jsonify({
            'status': 'success',
            'message': '검색 엔진 재인덱싱 완료'
        })
    except Exception as e:
        print(f"[API] 오류: {str(e)}")
        return jsonify({
            'status': 'error',
            'message': f'재인덱싱 중 오류 발생: {str(e)}'
        }), 500


@app.route('/api/admin/export_csv', methods=['POST'])
def export_csv():
    """
    문서 목록을 CSV로 내보내기 API
    
    요청 바디:
    {
        "api_key": "YOUR_API_KEY"
    }
    """
    if not verify_api_key(request):
        return jsonify({'status': 'error', 'message': '인증 실패'}), 401
    
    try:
        output_file = os.path.join(BASE_DIR, 'document_list.csv')
        success = document_processor.export_document_list_to_csv(app.config['DATABASE'], output_file)
        
        if success:
            return send_file(output_file, as_attachment=True, download_name='document_list.csv')
        else:
            return jsonify({'status': 'error', 'message': 'CSV 내보내기 실패'}), 500
    except Exception as e:
        return jsonify({'status': 'error', 'message': str(e)}), 500


# ============================================================================
# 오류 처리
# ============================================================================

@app.errorhandler(404)
def not_found(error):
    """404 오류 처리"""
    return jsonify({'error': '요청한 페이지를 찾을 수 없습니다.'}), 404


@app.errorhandler(500)
def internal_error(error):
    """500 오류 처리"""
    return jsonify({'error': '서버 오류가 발생했습니다.'}), 500


# ============================================================================
# 애플리케이션 초기화 및 실행
# ============================================================================

def init_app():
    """애플리케이션 초기화"""
    print(f"\n{'='*70}")
    print(f"경기도교육청 정보자원통합 사업 문서 관리 시스템")
    print(f"{'='*70}\n")
    
    # 필수 디렉토리 생성
    for directory in [
        app.config['RAW_DOCUMENTS_DIR'],
        app.config['PROCESSED_DOCUMENTS_DIR'],
        app.config['WHOOSH_INDEX_DIR']
    ]:
        os.makedirs(directory, exist_ok=True)
        print(f"✓ 디렉토리 준비: {directory}")
    
    # 데이터베이스 초기화
    ai_document_analysis.initialize_database(app.config['DATABASE'])
    
    # 검색 엔진 초기화
    global search_engine
    search_engine = DocumentSearchEngine(app.config['DATABASE'], app.config['WHOOSH_INDEX_DIR'])
    
    print(f"\n{'='*70}")
    print(f"API 키: {API_KEY}")
    print(f"데이터베이스: {app.config['DATABASE']}")
    print(f"{'='*70}\n")


if __name__ == '__main__':
    init_app()
    
    # Flask 개발 서버 실행
    print("Flask 서버 시작 중...\n")
    app.run(
        debug=True,
        host='0.0.0.0',
        port=5000,
        use_reloader=False  # 자동 재로드 비활성화 (API 키 재설정 방지)
    )
