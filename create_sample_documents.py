#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
테스트용 샘플 문서 생성 스크립트
"""

import os
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from reportlab.lib.units import inch


def create_sample_excel():
    """샘플 Excel 파일 생성"""
    wb = Workbook()
    ws = wb.active
    ws.title = "시스템 운영"
    
    # 헤더
    ws['A1'] = "2024년 서버 보안 점검 결과"
    ws['A2'] = "점검 일시: 2024-03-19"
    ws['A3'] = ""
    
    # 데이터
    ws['A4'] = "항목"
    ws['B4'] = "상태"
    ws['C4'] = "비고"
    
    data = [
        ["OS 패치", "완료", "최신 보안 패치 적용됨"],
        ["방화벽 설정", "양호", "정상 작동"],
        ["백업 시스템", "완료", "일일 자동 백업 실행"],
        ["모니터링", "활성", "24시간 모니터링 중"],
        ["침입 탐지", "정상", "이상 탐지 없음"]
    ]
    
    for idx, row in enumerate(data, 5):
        ws[f'A{idx}'] = row[0]
        ws[f'B{idx}'] = row[1]
        ws[f'C{idx}'] = row[2]
    
    # 저장
    output_path = os.path.join(os.path.dirname(__file__), "raw_documents", "sample_server_security_check.xlsx")
    wb.save(output_path)
    print(f"✓ Excel 샘플 생성: {output_path}")


def create_sample_powerpoint():
    """샘플 PowerPoint 파일 생성"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # 슬라이드 1: 제목
    slide1 = prs.slides.add_slide(prs.slide_layouts[6])  # 빈 레이아웃
    left = Inches(1)
    top = Inches(2.5)
    width = Inches(8)
    height = Inches(2)
    
    title_box = slide1.shapes.add_textbox(left, top, width, height)
    title_frame = title_box.text_frame
    title_frame.word_wrap = True
    p = title_frame.paragraphs[0]
    p.text = "2024년 데이터베이스 최적화 프로젝트"
    p.font.size = Pt(44)
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER
    
    # 슬라이드 2: 내용
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])
    
    content_box = slide2.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(5))
    text_frame = content_box.text_frame
    text_frame.word_wrap = True
    
    p = text_frame.paragraphs[0]
    p.text = "프로젝트 개요"
    p.font.size = Pt(32)
    p.font.bold = True
    
    p = text_frame.add_paragraph()
    p.text = "• 목표: 데이터베이스 쿼리 성능 50% 개선"
    p.font.size = Pt(18)
    p.level = 0
    
    p = text_frame.add_paragraph()
    p.text = "• 기간: 2024년 3월 ~ 5월"
    p.font.size = Pt(18)
    
    p = text_frame.add_paragraph()
    p.text = "• 담당: 시스템 운영팀"
    p.font.size = Pt(18)
    
    # 저장
    output_path = os.path.join(os.path.dirname(__file__), "raw_documents", "sample_database_optimization.pptx")
    prs.save(output_path)
    print(f"✓ PowerPoint 샘플 생성: {output_path}")


def create_sample_pdf():
    """샘플 PDF 파일 생성"""
    output_path = os.path.join(os.path.dirname(__file__), "raw_documents", "sample_network_infrastructure_report.pdf")
    
    c = canvas.Canvas(output_path, pagesize=letter)
    width, height = letter
    
    # 제목
    c.setFont("Helvetica-Bold", 20)
    c.drawString(1*inch, height - 1*inch, "2024년 네트워크 인프라 구축 보고서")
    
    # 내용
    c.setFont("Helvetica", 12)
    y_position = height - 1.5*inch
    
    lines = [
        "보고 일자: 2024년 3월 19일",
        "",
        "1. 프로젝트 개요",
        "   - 기존 네트워크 인프라 현대화",
        "   - 클라우드 기반 아키텍처 도입",
        "   - 보안 강화 및 성능 개선",
        "",
        "2. 주요 성과",
        "   - 네트워크 대역폭 3배 증가",
        "   - 보안 위협 탐지율 99.9%",
        "   - 시스템 가용성 99.99% 달성",
        "",
        "3. 향후 계획",
        "   - 추가 보안 모니터링 강화",
        "   - 재해 복구 시스템 구축",
        "   - 정기적인 성능 모니터링"
    ]
    
    for line in lines:
        c.drawString(1*inch, y_position, line)
        y_position -= 0.3*inch
    
    c.save()
    print(f"✓ PDF 샘플 생성: {output_path}")


def main():
    """메인 함수"""
    print("\n샘플 문서 생성 중...\n")
    
    # raw_documents 디렉토리 확인
    raw_docs_dir = os.path.join(os.path.dirname(__file__), "raw_documents")
    if not os.path.exists(raw_docs_dir):
        os.makedirs(raw_docs_dir)
        print(f"✓ 디렉토리 생성: {raw_docs_dir}")
    
    # 샘플 문서 생성
    try:
        create_sample_excel()
        create_sample_powerpoint()
        create_sample_pdf()
        
        print("\n✓ 모든 샘플 문서가 생성되었습니다!")
        print(f"위치: {raw_docs_dir}")
        print("\n다음 단계:")
        print("1. 웹 서버 실행: python3 app.py")
        print("2. 문서 분석 시작: Google Apps Script 또는 API 호출")
        print("3. http://localhost:5000 에서 검색 시작")
    except Exception as e:
        print(f"✗ 오류 발생: {e}")


if __name__ == "__main__":
    main()
