#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
경기도교육청 정보자원통합 사업 문서 검색 엔진 모듈
Whoosh를 사용하여 문서 메타데이터를 검색합니다.
"""

import os
import sqlite3
from whoosh.fields import Schema, TEXT, ID, KEYWORD
from whoosh.index import create_in, open_dir, exists_in
from whoosh.qparser import QueryParser, MultifieldParser
from whoosh.analysis import StemmingAnalyzer, SimpleAnalyzer


class DocumentSearchEngine:
    """Whoosh 기반 문서 검색 엔진"""
    
    def __init__(self, db_path, index_dir='whoosh_index'):
        """
        검색 엔진 초기화
        
        Args:
            db_path (str): SQLite 데이터베이스 경로
            index_dir (str): Whoosh 인덱스 디렉토리
        """
        self.db_path = db_path
        self.index_dir = index_dir
        
        # 스키마 정의 (한글 처리를 위해 SimpleAnalyzer 사용)
        self.schema = Schema(
            id=ID(stored=True),
            original_filename=TEXT(stored=True, analyzer=SimpleAnalyzer()),
            new_filename=TEXT(stored=True, analyzer=SimpleAnalyzer()),
            summary=TEXT(stored=True, analyzer=SimpleAnalyzer()),
            description=TEXT(stored=True, analyzer=SimpleAnalyzer()),
            keywords=KEYWORD(stored=True, scorable=True),
            category=TEXT(stored=True),
            file_path=TEXT(stored=True)
        )
        
        self.initialize_index()
    
    def initialize_index(self):
        """Whoosh 인덱스 초기화"""
        # 인덱스 디렉토리 생성
        if not os.path.exists(self.index_dir):
            os.makedirs(self.index_dir)
            self.index = create_in(self.index_dir, self.schema)
            print(f"✓ 새로운 인덱스 생성: {self.index_dir}")
        else:
            try:
                self.index = open_dir(self.index_dir)
                print(f"✓ 기존 인덱스 열기: {self.index_dir}")
            except Exception as e:
                print(f"⚠ 인덱스 열기 실패, 새로 생성: {e}")
                self.index = create_in(self.index_dir, self.schema)
        
        # 데이터베이스에서 문서 정보를 읽어 인덱싱
        self.index_documents()
    
    def index_documents(self):
        """
        데이터베이스의 모든 문서를 인덱싱합니다.
        """
        if not os.path.exists(self.db_path):
            print(f"⚠ 데이터베이스를 찾을 수 없습니다: {self.db_path}")
            return
        
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        try:
            cursor.execute("""
                SELECT id, original_filename, new_filename, summary, description, 
                       keywords, category, file_path 
                FROM documents
            """)
            documents = cursor.fetchall()
        except sqlite3.OperationalError:
            print("⚠ 문서 테이블이 없습니다. 먼저 문서를 분석해주세요.")
            conn.close()
            return
        
        conn.close()
        
        if not documents:
            print("⚠ 인덱싱할 문서가 없습니다.")
            return
        
        # 기존 인덱스 삭제 후 재생성
        try:
            writer = self.index.writer()
            writer.cancel()
        except:
            pass
        
        # 새로운 인덱스 생성
        writer = self.index.writer()
        
        for doc in documents:
            doc_id, original_filename, new_filename, summary, description, keywords, category, file_path = doc
            
            try:
                writer.add_document(
                    id=str(doc_id),
                    original_filename=original_filename or '',
                    new_filename=new_filename or '',
                    summary=summary or '',
                    description=description or '',
                    keywords=keywords or '',
                    category=category or '',
                    file_path=file_path or ''
                )
            except Exception as e:
                print(f"⚠ 문서 인덱싱 오류 ({original_filename}): {e}")
        
        writer.commit()
        print(f"✓ 인덱싱 완료: {len(documents)}개 문서")
    
    def search(self, query_text, category_filter=None, limit=100):
        """
        문서를 검색합니다.
        
        Args:
            query_text (str): 검색 쿼리
            category_filter (str): 분류 필터 (선택사항)
            limit (int): 최대 검색 결과 수
        
        Returns:
            list: 검색 결과 리스트
        """
        if not query_text or not query_text.strip():
            return []
        
        try:
            searcher = self.index.searcher()
            
            # 여러 필드에서 검색
            parser = MultifieldParser(
                ['summary', 'description', 'keywords', 'new_filename', 'original_filename'],
                schema=self.index.schema
            )
            
            query = parser.parse(query_text)
            results = []
            
            for hit in searcher.search(query, limit=limit):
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
        
        except Exception as e:
            print(f"✗ 검색 오류: {e}")
            return []
    
    def get_categories(self):
        """
        데이터베이스에서 모든 카테고리를 조회합니다.
        
        Returns:
            list: 카테고리 리스트
        """
        if not os.path.exists(self.db_path):
            return []
        
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        try:
            cursor.execute("SELECT DISTINCT category FROM documents WHERE category IS NOT NULL AND category != ''")
            categories = [row[0] for row in cursor.fetchall()]
        except:
            categories = []
        
        conn.close()
        return categories
    
    def get_document_by_id(self, doc_id):
        """
        ID로 문서를 조회합니다.
        
        Args:
            doc_id (int): 문서 ID
        
        Returns:
            dict: 문서 정보
        """
        if not os.path.exists(self.db_path):
            return None
        
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        cursor.execute("""
            SELECT id, original_filename, new_filename, summary, description, 
                   keywords, category, file_path, processed_date
            FROM documents
            WHERE id = ?
        """, (doc_id,))
        
        row = cursor.fetchone()
        conn.close()
        
        if not row:
            return None
        
        return {
            'id': row[0],
            'original_filename': row[1],
            'new_filename': row[2],
            'summary': row[3],
            'description': row[4],
            'keywords': row[5],
            'category': row[6],
            'file_path': row[7],
            'processed_date': row[8]
        }


if __name__ == "__main__":
    # 테스트
    engine = DocumentSearchEngine("./documents.db", "./whoosh_index")
    
    # 카테고리 조회
    categories = engine.get_categories()
    print(f"카테고리: {categories}")
    
    # 검색 테스트
    results = engine.search("시스템")
    print(f"검색 결과: {len(results)}개")
    for result in results[:3]:
        print(f"  - {result['new_filename']}")
