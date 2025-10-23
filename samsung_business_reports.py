#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
삼성전자 사업보고서 검색 스크립트 (keyword=사업보고서)
"""

import requests
import json
import os
import tempfile
import re
from datetime import datetime, timedelta
from urllib.parse import urlparse
import PyPDF2
import docx
import zipfile

API_KEY = "ZGVlcHNlYXJjaDoyMWNkNTExODVkN2RlNjFjMGY0Yg=="
BASE_URL = "https://api-v2.deepsearch.com/v1/articles/documents/disclosure"

def extract_text_from_file(file_url, max_pages=10, skip_pages=3):
    """첨부파일에서 텍스트를 추출합니다. (목차에서 페이지 번호 찾아서 추출)"""
    
    try:
        print(f"📄 첨부파일 텍스트 추출 중: {file_url}")
        
        # 파일 다운로드
        response = requests.get(file_url, timeout=30)
        response.raise_for_status()
        
        # 파일 확장자 확인
        parsed_url = urlparse(file_url)
        file_extension = os.path.splitext(parsed_url.path)[1].lower()
        
        # 임시 파일로 저장
        with tempfile.NamedTemporaryFile(delete=False, suffix=file_extension) as temp_file:
            temp_file.write(response.content)
            temp_file_path = temp_file.name
        
        extracted_text = ""
        
        # 파일 형식에 따른 텍스트 추출
        if file_extension == '.pdf':
            # 목차에서 '이사의 경영진단 및 분석의견' 페이지 번호 찾기
            target_page = find_management_analysis_page_number(temp_file_path)
            
            if target_page:
                # 찾은 페이지부터 추출
                extracted_text = extract_text_from_pdf(temp_file_path, max_pages, skip_pages, target_page)
            else:
                # 페이지 번호를 찾지 못한 경우 기본 방식으로 추출
                extracted_text = extract_text_from_pdf(temp_file_path, max_pages, skip_pages)
        elif file_extension in ['.doc', '.docx']:
            extracted_text = extract_text_from_docx(temp_file_path)
        elif file_extension == '.txt':
            extracted_text = extract_text_from_txt(temp_file_path)
        elif file_extension == '.zip':
            extracted_text = extract_text_from_zip(temp_file_path)
        else:
            print(f"⚠️ 지원하지 않는 파일 형식: {file_extension}")
            return "지원하지 않는 파일 형식입니다."
        
        # 임시 파일 삭제
        os.unlink(temp_file_path)
        
        return extracted_text
        
    except Exception as e:
        print(f"❌ 텍스트 추출 실패: {e}")
        return f"텍스트 추출 실패: {str(e)}"

def extract_text_from_pdf(file_path, max_pages=10, skip_pages=3, target_page=None):
    """PDF 파일에서 텍스트를 추출합니다. (특정 페이지부터 또는 첫 몇 페이지 제외)"""
    try:
        with open(file_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            text = ""
            
            total_pages = len(pdf_reader.pages)
            
            # 목차에서 찾은 페이지 번호가 있으면 해당 페이지부터 추출
            if target_page is not None:
                # PDF 페이지는 0부터 시작하므로 -1
                start_page = max(0, target_page - 1)
                end_page = min(start_page + max_pages, total_pages)
                print(f"📄 PDF 추출: 총 {total_pages}페이지 중 {start_page+1}~{end_page}페이지 추출 (목차에서 찾은 페이지 {target_page}부터)")
            else:
                # 첫 skip_pages 페이지를 제외하고 시작
                start_page = skip_pages
                end_page = min(start_page + max_pages, total_pages)
                print(f"📄 PDF 추출: 총 {total_pages}페이지 중 {start_page+1}~{end_page}페이지 추출 (첫 {skip_pages}페이지 제외)")
            
            for page_num in range(start_page, end_page):
                page = pdf_reader.pages[page_num]
                text += page.extract_text() + "\n"
            
            if total_pages > end_page:
                if target_page:
                    text += f"\n[참고: 총 {total_pages}페이지 중 {start_page+1}~{end_page}페이지 추출됨 (목차에서 찾은 페이지 {target_page}부터)]"
                else:
                    text += f"\n[참고: 총 {total_pages}페이지 중 {start_page+1}~{end_page}페이지 추출됨 (첫 {skip_pages}페이지 목차 제외)]"
            
            return text.strip()
            
    except Exception as e:
        return f"PDF 텍스트 추출 실패: {str(e)}"

def extract_text_from_docx(file_path):
    """DOCX 파일에서 텍스트를 추출합니다."""
    try:
        doc = docx.Document(file_path)
        text = ""
        
        for paragraph in doc.paragraphs:
            text += paragraph.text + "\n"
        
        return text.strip()
        
    except Exception as e:
        return f"DOCX 텍스트 추출 실패: {str(e)}"

def extract_text_from_txt(file_path):
    """TXT 파일에서 텍스트를 추출합니다."""
    try:
        with open(file_path, 'r', encoding='utf-8') as file:
            return file.read()
    except UnicodeDecodeError:
        try:
            with open(file_path, 'r', encoding='cp949') as file:
                return file.read()
        except Exception as e:
            return f"TXT 텍스트 추출 실패: {str(e)}"
    except Exception as e:
        return f"TXT 텍스트 추출 실패: {str(e)}"

def extract_text_from_zip(file_path):
    """ZIP 파일에서 텍스트를 추출합니다."""
    try:
        with zipfile.ZipFile(file_path, 'r') as zip_file:
            text_files = []
            
            for file_info in zip_file.filelist:
                if file_info.filename.lower().endswith(('.txt', '.pdf', '.doc', '.docx')):
                    text_files.append(file_info.filename)
            
            if not text_files:
                return "ZIP 파일에 텍스트 파일이 없습니다."
            
            # 첫 번째 텍스트 파일 추출
            first_file = text_files[0]
            with zip_file.open(first_file) as file:
                if first_file.lower().endswith('.txt'):
                    content = file.read()
                    try:
                        return content.decode('utf-8')
                    except UnicodeDecodeError:
                        return content.decode('cp949')
                else:
                    return f"ZIP 내 파일 형식 ({first_file})은 현재 지원하지 않습니다."
                    
    except Exception as e:
        return f"ZIP 텍스트 추출 실패: {str(e)}"

def find_management_analysis_page_number(file_path):
    """목차에서 '이사의 경영진단 및 분석의견' 섹션의 페이지 번호를 찾습니다."""
    try:
        print("🔍 목차에서 '이사의 경영진단 및 분석의견' 페이지 번호 검색 중...")
        
        with open(file_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            
            # 첫 3페이지(목차)에서 검색
            for page_num in range(min(3, len(pdf_reader.pages))):
                page = pdf_reader.pages[page_num]
                page_text = page.extract_text()
                
                # '이사의 경영진단 및 분석의견' 패턴들
                patterns = [
                    r'이사의\s*경영진단\s*및\s*분석의견.*?(\d+)',
                    r'이사의\s*경영진단\s*및\s*분석\s*의견.*?(\d+)',
                    r'경영진단\s*및\s*분석의견.*?(\d+)',
                    r'경영진단\s*및\s*분석\s*의견.*?(\d+)'
                ]
                
                for pattern in patterns:
                    match = re.search(pattern, page_text, re.IGNORECASE)
                    if match:
                        page_number = int(match.group(1))
                        print(f"✅ 페이지 번호 발견: {page_number}")
                        return page_number
            
            print("⚠️ 목차에서 페이지 번호를 찾을 수 없습니다.")
            return None
            
    except Exception as e:
        print(f"❌ 페이지 번호 검색 실패: {e}")
        return None

def extract_management_analysis_section(text):
    """텍스트에서 '이사의 경영진단 및 분석의견' 섹션을 추출합니다."""
    
    try:
        print("🔍 '이사의 경영진단 및 분석의견' 섹션 추출 중...")
        
        # 로마 숫자 패턴 (I, II, III, IV, V, VI, VII, VIII, IX, X 등)
        roman_pattern = r'[IVX]+\.?\s*'
        
        # '이사의 경영진단 및 분석의견' 패턴들
        target_patterns = [
            r'이사의\s*경영진단\s*및\s*분석의견',
            r'이사의\s*경영진단\s*및\s*분석\s*의견',
            r'경영진단\s*및\s*분석의견',
            r'경영진단\s*및\s*분석\s*의견'
        ]
        
        # 텍스트를 줄 단위로 분할
        lines = text.split('\n')
        
        target_section_start = -1
        target_section_end = -1
        
        # 섹션 시작점 찾기
        for i, line in enumerate(lines):
            line_clean = re.sub(r'\s+', ' ', line.strip())
            
            # 로마 숫자 + '이사의 경영진단 및 분석의견' 패턴 찾기
            for pattern in target_patterns:
                if re.search(pattern, line_clean, re.IGNORECASE):
                    # 앞에 로마 숫자가 있는지 확인
                    roman_match = re.search(r'^' + roman_pattern + pattern, line_clean, re.IGNORECASE)
                    if roman_match:
                        target_section_start = i
                        print(f"✅ 섹션 시작점 발견: {line.strip()}")
                        break
            
            if target_section_start != -1:
                break
        
        if target_section_start == -1:
            print("⚠️ '이사의 경영진단 및 분석의견' 섹션을 찾을 수 없습니다.")
            return "해당 섹션을 찾을 수 없습니다."
        
        # 다음 로마 숫자 섹션 찾기 (섹션 끝점)
        for i in range(target_section_start + 1, len(lines)):
            line_clean = re.sub(r'\s+', ' ', lines[i].strip())
            
            # 로마 숫자로 시작하는 다음 섹션 찾기
            if re.match(r'^' + roman_pattern + r'[가-힣]', line_clean):
                target_section_end = i
                print(f"✅ 섹션 끝점 발견: {lines[i].strip()}")
                break
        
        # 끝점을 찾지 못한 경우 텍스트 끝까지
        if target_section_end == -1:
            target_section_end = len(lines)
            print("📄 섹션 끝점을 찾지 못해 텍스트 끝까지 추출합니다.")
        
        # 섹션 추출
        section_lines = lines[target_section_start:target_section_end]
        section_text = '\n'.join(section_lines).strip()
        
        if section_text:
            print(f"✅ 섹션 추출 완료: {len(section_text)}자")
            return section_text
        else:
            print("⚠️ 추출된 섹션이 비어있습니다.")
            return "추출된 섹션이 비어있습니다."
            
    except Exception as e:
        print(f"❌ 섹션 추출 실패: {e}")
        return f"섹션 추출 실패: {str(e)}"

def search_business_reports():
    """keyword=사업보고서 조건으로 사업보고서를 검색합니다."""
    
    print("🔍 삼성전자 사업보고서 검색 (keyword=사업보고서)")
    print("="*60)
    
    # 여러 기간으로 검색
    search_periods = [
        # 최근 1년
        ((datetime.now() - timedelta(days=365)).strftime("%Y-%m-%d"), 
         datetime.now().strftime("%Y-%m-%d")),
        # # 1년 전 ~ 2년 전
        # ((datetime.now() - timedelta(days=730)).strftime("%Y-%m-%d"), 
        #  (datetime.now() - timedelta(days=365)).strftime("%Y-%m-%d")),
        # # 2년 전 ~ 3년 전
        # ((datetime.now() - timedelta(days=1095)).strftime("%Y-%m-%d"), 
        #  (datetime.now() - timedelta(days=730)).strftime("%Y-%m-%d")),
        # # 3년 전 ~ 4년 전
        # ((datetime.now() - timedelta(days=1460)).strftime("%Y-%m-%d"), 
        #  (datetime.now() - timedelta(days=1095)).strftime("%Y-%m-%d")),
        # # 4년 전 ~ 5년 전
        # ((datetime.now() - timedelta(days=1825)).strftime("%Y-%m-%d"), 
        #  (datetime.now() - timedelta(days=1460)).strftime("%Y-%m-%d")),
    ]
    
    all_reports = []
    
    for i, (date_from, date_to) in enumerate(search_periods, 1):
        print(f"\n📅 검색 기간 {i}: {date_from} ~ {date_to}")
        
        params = {
            "company_name": "삼성전자",
            "date_from": date_from,
            "date_to": date_to,
            "keyword": "사업보고서",  # keyword 조건 추가
            "page_size": 50,
            "api_key": API_KEY
        }
        
        try:
            response = requests.get(BASE_URL, params=params, timeout=30)
            response.raise_for_status()
            data = response.json()
            
            if data and 'data' in data:
                documents = data['data']
                print(f"✅ {len(documents)}개 사업보고서 발견")
                print(f"📊 총 아이템 수: {data.get('total_items', 'N/A')}")
                
                all_reports.extend(documents)
                
                # 각 사업보고서 출력
                for doc in documents:
                    print(f"📄 {doc.get('title', 'N/A')}")
                    print(f"   📅 {doc.get('published_at', 'N/A')}")
                    print(f"   👤 {doc.get('author', 'N/A')}")
            else:
                print("📭 해당 기간에 사업보고서 없음")
                
        except Exception as e:
            print(f"❌ API 호출 실패: {e}")
    
    return all_reports

def analyze_reports(reports):
    """사업보고서들을 분석합니다."""
    
    if not reports:
        print("\n❌ 사업보고서를 찾을 수 없습니다.")
        return
    
    print(f"\n📊 사업보고서 분석 결과")
    print("="*60)
    print(f"📈 총 {len(reports)}개의 사업보고서 발견")
    
    # 연도별 분류
    yearly_reports = {}
    
    for doc in reports:
        published_at = doc.get('published_at', '')
        year = published_at[:4] if published_at else 'Unknown'
        
        if year not in yearly_reports:
            yearly_reports[year] = []
        
        yearly_reports[year].append(doc)
    
    # 연도별 출력
    for year in sorted(yearly_reports.keys(), reverse=True):
        reports_in_year = yearly_reports[year]
        print(f"\n📅 {year}년: {len(reports_in_year)}개")
        
        for i, doc in enumerate(reports_in_year, 1):
            print(f"   {i}. {doc.get('title', 'N/A')}")
            print(f"      📅 발행일: {doc.get('published_at', 'N/A')}")
            print(f"      👤 작성자: {doc.get('author', 'N/A')}")
            print(f"      📝 요약: {doc.get('summary', 'N/A')}")
            
            if doc.get('content_url'):
                print(f"      🔗 원문: {doc.get('content_url')}")
            
            if doc.get('attachments'):
                print(f"      📎 첨부파일: {len(doc.get('attachments', []))}개")
                for j, attachment in enumerate(doc.get('attachments', []), 1):
                    print(f"         {j}. {attachment}")
            
            print()


def save_management_sections(reports, management_sections):
    """'이사의 경영진단 및 분석의견' 섹션들을 별도 파일로 저장합니다."""
    
    if not management_sections:
        return False
    
    print("📊 경영진단 섹션 파일 저장 중...")
    
    try:
        # 보고서 정보를 파일명에 포함
        report_title = reports[0].get('title', '사업보고서').replace(' ', '_').replace('(', '').replace(')', '').replace('.', '')
        
        # 종목코드와 종목명 추출 (API 응답에서 가져오거나 기본값 설정)
        stock_code = reports[0].get('stock_code', '005930')  # API에서 종목코드 가져오기
        stock_name = reports[0].get('company_name', '삼성전자')  # API에서 회사명 가져오기
        
        filename = f"{stock_code}_{stock_name}_{report_title}_경영진단_분석의견.txt"
        
        with open(filename, 'w', encoding='utf-8') as f:
            f.write("="*80 + "\n")
            f.write(f"{stock_name}({stock_code}) 사업보고서 - 이사의 경영진단 및 분석의견\n")
            f.write("="*80 + "\n\n")
            
            for i, (report, section) in enumerate(zip(reports, management_sections), 1):
                f.write(f"[{i}] {report.get('title', 'N/A')}\n")
                f.write(f"발행일: {report.get('published_at', 'N/A')}\n")
                f.write("-"*60 + "\n")
                f.write(section)
                f.write("\n\n" + "="*80 + "\n\n")
        
        print(f"✅ 경영진단 섹션 저장 완료: {filename}")
        return True
        
    except Exception as e:
        print(f"❌ 섹션 저장 실패: {e}")
        return False

def extract_management_sections(reports):
    """사업보고서들에서 '이사의 경영진단 및 분석의견' 섹션을 추출합니다."""
    
    if not reports:
        return False
    
    print("📊 경영진단 섹션 추출 중...")
    
    # 경영진단 섹션들을 수집
    management_sections = []
    
    for doc in reports:
        print(f"📄 처리 중: {doc.get('title', 'N/A')}")
        
        # 첨부파일 처리 및 텍스트 추출
        if doc.get('attachments'):
            attachments = doc.get('attachments', [])
            
            # 첫 번째 첨부파일에서 텍스트 추출
            if attachments:
                first_attachment = attachments[0]
                print(f"📄 첫 번째 첨부파일 텍스트 추출 중: {first_attachment}")
                extracted_text = extract_text_from_file(first_attachment, max_pages=10, skip_pages=3)
                
                # '이사의 경영진단 및 분석의견' 섹션만 추출
                management_section = extract_management_analysis_section(extracted_text)
                
                # 섹션 수집
                management_sections.append(management_section)
            else:
                management_sections.append("첨부파일이 없습니다.")
        else:
            management_sections.append("첨부파일이 없습니다.")
    
    # 경영진단 섹션들을 별도 파일로 저장
    if management_sections:
        save_management_sections(reports, management_sections)
        return True
    
    return False

def main():
    """메인 함수"""
    print("🚀 삼성전자 사업보고서 검색 시작 (keyword=사업보고서)")
    print("="*60)
    
    # 사업보고서 검색
    reports = search_business_reports()
    
    # 결과 분석
    analyze_reports(reports)
    
    # 경영진단 섹션 추출
    if reports:
        extract_management_sections(reports)
        
        print("\n" + "="*60)
        print("🎉 완료!")
        print("="*60)
        print("📁 생성된 파일: [보고서제목]_경영진단_분석의견.txt")
        print("📄 텍스트 파일을 확인해보세요!")
        print("="*60)
    else:
        print("\n❌ 사업보고서를 찾을 수 없습니다.")

if __name__ == "__main__":
    main()
