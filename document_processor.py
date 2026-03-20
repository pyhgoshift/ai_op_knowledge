#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
경기도교육청 정보자원통합 사업 문서 분류 및 파일명 변경 모듈
AI 분석 결과를 기반으로 문서를 분류하고 파일명을 변경합니다.
"""

import os
import shutil
import sqlite3
import re
from pathlib import Path


# ============================================================================
# 파일명 처리 함수
# ============================================================================

def sanitize_filename(filename):
    """
    파일명에 사용할 수 없는 특수 문자를 제거합니다.
    """
    # 파일명에 사용할 수 없는 특수 문자 제거
    sanitized = re.sub(r'[\\/*?:"<>|]', '', filename)
    # 앞뒤 공백 제거
    sanitized = sanitized.strip()
    # 연속된 공백을 단일 공백으로 변환
    sanitized = re.sub(r'\s+', ' ', sanitized)
    return sanitized


def get_unique_filename(directory, base_name, extension):
    """
    파일명 중복을 방지하기 위해 고유한 파일명을 생성합니다.
    """
    new_filename = f"{base_name}{extension}"
    
    if not os.path.exists(os.path.join(directory, new_filename)):
        return new_filename
    
    # 중복 발생 시 숫자 추가
    counter = 1
    while True:
        new_filename = f"{base_name}({counter}){extension}"
        if not os.path.exists(os.path.join(directory, new_filename)):
            return new_filename
        counter += 1


# ============================================================================
# 문서 처리 함수
# ============================================================================

def process_document_files(db_path, target_base_dir):
    """
    데이터베이스의 문서 메타데이터를 기반으로 파일을 분류하고 이름을 변경합니다.
    """
    print(f"\n{'='*70}")
    print(f"문서 분류 및 파일명 변경 시작")
    print(f"대상 디렉토리: {target_base_dir}")
    print(f"{'='*70}\n")
    
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    # 아직 처리되지 않은 문서 조회 (file_path가 raw_documents에 있는 경우)
    cursor.execute("""
        SELECT id, original_filename, new_filename, summary, category, file_path 
        FROM documents 
        WHERE file_path LIKE '%raw_documents%'
    """)
    documents_to_process = cursor.fetchall()
    
    if not documents_to_process:
        print("처리할 문서가 없습니다.")
        conn.close()
        return 0
    
    print(f"처리할 문서: {len(documents_to_process)}개\n")
    
    processed_count = 0
    failed_count = 0
    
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
            print(f"[오류] {original_filename}: 알 수 없는 분류 '{category}'")
            failed_count += 1
            continue
        
        target_dir = os.path.join(target_base_dir, target_sub_dir)
        
        # 분류 폴더 생성
        if not os.path.exists(target_dir):
            os.makedirs(target_dir)
            print(f"[생성] 폴더: {target_dir}")
        
        # 새로운 파일명 생성
        _, ext = os.path.splitext(original_filename)
        
        # AI 요약이 없으면 원본 파일명 사용
        effective_summary = summary if summary else os.path.splitext(original_filename)[0]
        
        # 파일명에 분류 태그 추가
        new_filename_base = f"{category_tag} {effective_summary}"
        sanitized_base_name = sanitize_filename(new_filename_base)
        
        # 파일명 길이 제한 (Windows 호환성: 255자)
        max_filename_length = 200
        if len(sanitized_base_name) > max_filename_length:
            sanitized_base_name = sanitized_base_name[:max_filename_length]
        
        final_new_filename = get_unique_filename(target_dir, sanitized_base_name, ext)
        target_path = os.path.join(target_dir, final_new_filename)
        
        try:
            # 원본 파일 존재 확인
            if not os.path.exists(current_file_path):
                print(f"[오류] {original_filename}: 원본 파일을 찾을 수 없음")
                print(f"  경로: {current_file_path}")
                failed_count += 1
                continue
            
            # 파일 이동 및 이름 변경
            print(f"\n[처리] {original_filename}")
            print(f"  분류: {category}")
            print(f"  원본 경로: {current_file_path}")
            print(f"  새 경로: {target_path}")
            
            shutil.move(current_file_path, target_path)
            
            # 데이터베이스 업데이트
            cursor.execute(
                "UPDATE documents SET new_filename = ?, file_path = ? WHERE id = ?",
                (final_new_filename, target_path, doc_id)
            )
            
            print(f"  ✓ 완료: {final_new_filename}")
            processed_count += 1
            
        except Exception as e:
            print(f"[오류] {original_filename} 처리 중 오류 발생:")
            print(f"  {str(e)}")
            failed_count += 1
    
    conn.commit()
    conn.close()
    
    print(f"\n{'='*70}")
    print(f"분류 및 파일명 변경 완료!")
    print(f"  - 처리된 문서: {processed_count}개")
    print(f"  - 실패한 문서: {failed_count}개")
    print(f"{'='*70}\n")
    
    return processed_count


def get_document_list(db_path):
    """
    데이터베이스의 모든 문서 목록을 조회합니다.
    """
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT id, original_filename, new_filename, summary, description, keywords, category, file_path, processed_date
        FROM documents
        ORDER BY processed_date DESC
    """)
    
    documents = cursor.fetchall()
    conn.close()
    
    return documents


def export_document_list_to_csv(db_path, output_file):
    """
    문서 목록을 CSV 파일로 내보냅니다.
    """
    import csv
    
    documents = get_document_list(db_path)
    
    try:
        with open(output_file, 'w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f)
            
            # 헤더
            writer.writerow([
                '번호', '원본 파일명', '변경된 파일명', '요약', '설명', '키워드', 
                '분류', '파일 경로', '처리 일시'
            ])
            
            # 데이터
            for idx, doc in enumerate(documents, 1):
                writer.writerow([
                    idx,
                    doc[1],  # original_filename
                    doc[2],  # new_filename
                    doc[3],  # summary
                    doc[4],  # description
                    doc[5],  # keywords
                    doc[6],  # category
                    doc[7],  # file_path
                    doc[8]   # processed_date
                ])
        
        print(f"✓ 문서 목록을 CSV 파일로 내보냈습니다: {output_file}")
        return True
    except Exception as e:
        print(f"✗ CSV 파일 내보내기 오류: {e}")
        return False


if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1:
        target_dir = sys.argv[1]
    else:
        target_dir = "./processed_documents"
    
    db_path = "./documents.db"
    process_document_files(db_path, target_dir)
