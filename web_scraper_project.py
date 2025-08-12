import requests
from bs4 import BeautifulSoup
import pandas as pd
import datetime
import time
import os
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import threading
import sys
from io import StringIO
import re

# 텍스트 출력을 GUI로 리다이렉트하기 위한 클래스
class TextRedirector:
    def __init__(self, text_widget):
        self.text_widget = text_widget
        self.buffer = StringIO()
        
    def write(self, string):
        self.buffer.write(string)
        self.text_widget.insert(tk.END, string)
        self.text_widget.see(tk.END)
        self.text_widget.update()
        
    def flush(self):
        pass

class WebScraper:
    def __init__(self):
        self.data = []
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Language': 'ko-KR,ko;q=0.9,en;q=0.8',
            'Accept-Encoding': 'gzip, deflate, br',
            'Connection': 'keep-alive',
            'Upgrade-Insecure-Requests': '1'
        })
    
    def get_post_links(self, url, search_keywords=None, exclude_keywords=None, min_length=2, max_length=150):
        """
        메인 페이지에서 게시글 링크들을 수집하는 함수
        
        Args:
            url (str): 메인 페이지 URL
            search_keywords (list): 포함되어야 할 키워드 리스트
            exclude_keywords (list): 제외할 키워드 리스트
            min_length (int): 최소 텍스트 길이
            max_length (int): 최대 텍스트 길이
        
        Returns:
            list: 게시글 링크 리스트
        """
        try:
            print(f"게시글 링크 수집 중: {url}")
            
            # 요청 전 딜레이 추가
            time.sleep(1)
            
            response = self.session.get(url, timeout=15)
            print(f"응답 상태코드: {response.status_code}")
            print(f"응답 헤더: {dict(response.headers)}")
            
            response.raise_for_status()
            
            soup = BeautifulSoup(response.content, 'html.parser')
            links = []
            
            # 페이지 구조 분석
            print(f"페이지 제목: {soup.title.string if soup.title else 'N/A'}")
            all_links_count = len(soup.find_all('a', href=True))
            print(f"전체 링크 수: {all_links_count}")
            
            # 소리전자 특화 패턴 (번호 기반 스크래핑)
            if 'soriaudio.com' in url.lower():
                print("🔄 소리전자 사이트 감지 - 전용 스크래핑 모드로 전환")
                return self.get_soriaudio_post_links(url, search_keywords, exclude_keywords, min_length, max_length)
            
            # 사이트별 특화 패턴 (일반 사이트)
            site_specific_patterns = [
                # 소리전자 사이트 패턴
                'a[href*="document_srl="]',
                'a[href*="mid="]',
                'a[href*="document_srl"]',
                'a[href*="&mid="]',
                'a[href*="?mid="]',
                'a[href*="&document_srl="]',
                'a[href*="?document_srl="]',
                # 소리전자 특화 패턴 추가
                'a[href*="listStyle=webzine"]',
                'a[href*="&listStyle="]',
                'a[href*="?listStyle="]',
                # 일반적인 게시글 패턴
                'a[href*="/board/"]',
                'a[href*="/post/"]',
                'a[href*="/item/"]',
                'a[href*="/product/"]',
                'a[href*="/view/"]',
                'a[href*="/detail/"]',
                'a[href*="/article/"]',
                'a[href*="/content/"]',
                'a[href*="/page/"]',
                'a[href*="/list/"]',
                'a[href*="/show/"]',
                'a[href*="/read/"]',
                'a[href*="/trade/"]',
                'a[href*="/market/"]',
                'a[href*="/sale/"]',
                'a[href*="/buy/"]',
                'a[href*="/sell/"]',
                'a[href*="/used/"]',
                'a[href*="/second/"]',
                'a[href*="/deal/"]',
                # 오디오/전자제품 관련 패턴
                'a[href*="/audio/"]',
                'a[href*="/electronics/"]',
                'a[href*="/component/"]',
                'a[href*="/parts/"]',
                'a[href*="/equipment/"]',
                'a[href*="/device/"]',
                'a[href*="/gear/"]',
                'a[href*="/tool/"]',
                'a[href*="/kit/"]',
                'a[href*="/module/"]',
                # 일반적인 게시판 패턴들 추가
                'a[href*="?no="]',
                'a[href*="&no="]',
                'a[href*="?seq="]',
                'a[href*="&seq="]',
                'a[href*="?idx="]',
                'a[href*="&idx="]',
                'a[href*="?id="]',
                'a[href*="&id="]',
                'a[href*="?uid="]',
                'a[href*="&uid="]',
                'a[href*="?num="]',
                'a[href*="&num="]',
                'a[href*="?code="]',
                'a[href*="&code="]',
                # 클래스 기반 패턴
                '.post-link',
                '.item-link',
                '.product-link',
                '.article-link',
                '.trade-link',
                '.market-link',
                '.sale-link',
                '.buy-link',
                '.sell-link',
                '.used-link',
                '.deal-link',
                '.audio-link',
                '.electronics-link',
                '.component-link',
                '.parts-link',
                # 클래스 포함 패턴
                'a[class*="post"]',
                'a[class*="item"]',
                'a[class*="product"]',
                'a[class*="article"]',
                'a[class*="content"]',
                'a[class*="list"]',
                'a[class*="view"]',
                'a[class*="detail"]',
                'a[class*="trade"]',
                'a[class*="market"]',
                'a[class*="sale"]',
                'a[class*="buy"]',
                'a[class*="sell"]',
                'a[class*="used"]',
                'a[class*="deal"]',
                'a[class*="audio"]',
                'a[class*="electronics"]',
                'a[class*="component"]',
                'a[class*="parts"]',
                # ID 기반 패턴
                'a[id*="post"]',
                'a[id*="item"]',
                'a[id*="product"]',
                'a[id*="trade"]',
                'a[id*="market"]',
                'a[id*="sale"]',
                'a[id*="buy"]',
                'a[id*="sell"]',
                'a[id*="used"]',
                'a[id*="deal"]',
                'a[id*="audio"]',
                'a[id*="electronics"]',
                'a[id*="component"]',
                'a[id*="parts"]'
            ]
            
            print(f"링크 패턴 검색 중...")
            for pattern in site_specific_patterns:
                elements = soup.select(pattern)
                print(f"패턴 '{pattern}'에서 {len(elements)}개 요소 발견")
                for element in elements:
                    href = element.get('href')
                    link_text = element.get_text(strip=True)
                    
                    if href and self.is_valid_link(href, link_text, search_keywords, exclude_keywords, min_length, max_length):
                        # 상대 URL을 절대 URL로 변환
                        if href.startswith('/'):
                            base_url = '/'.join(url.split('/')[:3])  # http(s)://domain.com
                            full_url = base_url + href
                        elif href.startswith('http'):
                            full_url = href
                        else:
                            full_url = url.rstrip('/') + '/' + href.lstrip('/')
                        
                        if full_url not in links:
                            links.append(full_url)
                            print(f"  링크 추가: {full_url} (텍스트: {link_text})")
            
            # 모든 링크를 확인하여 게시글 링크 찾기 (백업 방법)
            if len(links) < 5:  # 링크가 5개 미만일 때만 백업 방법 사용
                print(f"패턴 매칭으로 {len(links)}개 링크 발견. 추가 검색을 시작합니다...")
                all_links = soup.find_all('a', href=True)
                print(f"전체 링크 수: {len(all_links)}")
                
                # 숫자 패턴이 있는 링크들 (게시글 ID를 나타낼 가능성이 높음)
                number_patterns = [
                    r'\d+',  # 숫자가 포함된 링크
                    r'no=\d+', r'id=\d+', r'seq=\d+', r'idx=\d+', r'num=\d+', r'uid=\d+', r'code=\d+'
                ]
                
                # 중고거래 및 오디오/전자제품 관련 키워드
                trade_keywords = [
                    'board', 'post', 'item', 'product', 'view', 'detail', 'article', 'content', 'page', 'list', 'show', 'read',
                    'trade', 'market', 'sale', 'buy', 'sell', 'used', 'second', 'deal',
                    'audio', 'electronics', 'component', 'parts', 'equipment', 'device', 'gear', 'tool', 'kit', 'module',
                    'document_srl', 'mid', 'srl', 'listStyle', 'webzine',  # 사이트별 특화 키워드
                    '거래', '판매', '구매', '중고', '매물', '물품', '상품',
                    '오디오', '전자', '부품', '장비', '기기', '도구', '키트', '모듈',
                    '앰프', '스피커', '튜너', 'CDP', '턴테이블', '카트리지', '진공관', '트랜스', 'PCB',
                    'WT-', 'HIOKI', 'TOA', 'BIRD', 'CTS', 'Monster',  # 소리전자 제품명 패턴
                    'amplifier', 'speaker', 'tuner', 'turntable', 'cartridge', 'tube', 'transformer'
                ]
                
                for link in all_links:
                    href = link.get('href')
                    link_text = link.get_text(strip=True)
                    
                    if not href:
                        continue
                    
                    # 숫자 패턴이 있는 링크를 우선적으로 확인
                    has_number = any(re.search(pattern, href) for pattern in number_patterns)
                    
                    # 키워드 매칭 또는 숫자 패턴 확인
                    keyword_match = any(keyword in href.lower() for keyword in trade_keywords)
                    
                    # 더 관대한 조건: 링크 텍스트가 충분히 길거나, 숫자 패턴이 있거나, 키워드가 매칭되면 수집
                    if len(link_text) >= min_length and (len(link_text) <= 50 or has_number or keyword_match):
                        if self.is_valid_link(href, link_text, search_keywords, exclude_keywords, min_length, max_length):
                            if href.startswith('/'):
                                base_url = '/'.join(url.split('/')[:3])
                                full_url = base_url + href
                            elif href.startswith('http'):
                                full_url = href
                            else:
                                full_url = url.rstrip('/') + '/' + href.lstrip('/')
                            
                            if full_url not in links:
                                links.append(full_url)
                                print(f"  추가 링크: {full_url} (텍스트: {link_text[:50]}...)")
            
            print(f"수집된 게시글 링크: {len(links)}개")
            return links
            
        except requests.exceptions.RequestException as e:
            print(f"네트워크 오류: {e}")
            print("재시도를 위해 잠시 대기 중...")
            time.sleep(5)
            return []
        except Exception as e:
            print(f"게시글 링크 수집 오류: {e}")
            import traceback
            print(f"상세 오류 정보: {traceback.format_exc()}")
            return []
    
    def get_soriaudio_post_links(self, url, search_keywords=None, exclude_keywords=None, min_length=2, max_length=150):
        """
        소리전자 사이트 전용 링크 수집 함수 (간단 버전)
        
        Args:
            url (str): 소리전자 페이지 URL
            search_keywords (list): 포함되어야 할 키워드 리스트
            exclude_keywords (list): 제외할 키워드 리스트
            min_length (int): 최소 텍스트 길이
            max_length (int): 최대 텍스트 길이
        
        Returns:
            list: 게시글 링크 리스트
        """
        try:
            print(f"소리전자 전용 스크래핑 시작: {url}")
            
            # 간단한 requests 요청
            import requests
            import re
            
            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
            }
            
            response = requests.get(url, headers=headers, timeout=10)
            print(f"응답 상태코드: {response.status_code}")
            
            if response.status_code != 200:
                print(f"접속 실패: {response.status_code}")
                return []
            
            # document_srl 번호들 추출
            srl_pattern = r'document_srl=(\d+)'
            matches = re.findall(srl_pattern, response.text)
            
            print(f"발견된 document_srl 번호: {len(matches)}개")
            
            if not matches:
                print("document_srl 번호를 찾을 수 없습니다.")
                return []
            
            # 중복 제거 및 정렬
            unique_numbers = list(set(matches))
            unique_numbers.sort(reverse=True)  # 최신순 정렬
            
            # URL 생성 (특정 게시판만 필터링)
            links = []
            mid = self.extract_mid_from_url(url)
            
            # 허용된 게시판 목록 - 각 게시판별 개별 스크래핑 지원
            # 사용자가 선택한 특정 게시판만 스크래핑하도록 변경
            allowed_boards = {
                'm_eqp': '계측기',
                'm_part': '부품',
                'm_import': '수입',
                'm_sell': '판매장터',
                'm_buy': '구매요청'
            }
            
            print(f"🏷️ 게시판 확인: '{mid}' (URL에서 추출)")
            print(f"📋 사용 가능한 게시판: {list(allowed_boards.keys())}")
            
            if mid not in allowed_boards:
                print(f"❌ 알 수 없는 게시판입니다: '{mid}'")
                print(f"   사용 가능한 게시판:")
                for board_id, board_name in allowed_boards.items():
                    print(f"   - {board_id}: {board_name}")
                print(f"   예시 URL: https://www.soriaudio.com/index.php?mid=m_eqp")
                return []
            
            board_name = allowed_boards[mid]
            print(f"✅ 게시판 확인 완료: {mid} ({board_name})")
            print(f"📂 현재 스크래핑 대상: {board_name} 게시판만")
            
            for number in unique_numbers[:50]:  # 최대 50개만
                full_url = f"https://www.soriaudio.com/index.php?mid={mid}&document_srl={number}"
                links.append(full_url)
                
                # 각 링크가 어떤 게시판인지 로깅
                if len(links) <= 3:  # 처음 3개만 상세 로깅
                    print(f"  🔍 생성된 링크 {len(links)}: {full_url}")
                    print(f"      게시판: {mid}")
                
                if len(links) % 10 == 0:  # 10개마다 진행 상황 출력
                    print(f"  링크 생성 중... {len(links)}개 완료 (게시판: {mid})")
            
            print(f"소리전자에서 수집된 게시글 링크: {len(links)}개")
            return links
            
        except Exception as e:
            print(f"소리전자 링크 수집 오류: {e}")
            return []
    
    def extract_mid_from_url(self, url):
        """URL에서 mid 파라미터 추출"""
        import re
        mid_match = re.search(r'mid=([^&]+)', url)
        return mid_match.group(1) if mid_match else 'm_eqp'
    
    def get_board_name(self, board_id):
        """게시판 ID를 한글 이름으로 변환"""
        board_names = {
            'm_eqp': '계측기',
            'm_part': '부품',
            'm_import': '수입',
            'm_sell': '판매장터',
            'm_buy': '구매요청'
        }
        return board_names.get(board_id, board_id)
    
    def is_valid_link(self, href, link_text, search_keywords=None, exclude_keywords=None, min_length=2, max_length=150):
        """
        링크가 유효한지 검사하는 함수
        
        Args:
            href (str): 링크 URL
            link_text (str): 링크 텍스트
            search_keywords (list): 포함되어야 할 키워드 리스트
            exclude_keywords (list): 제외할 키워드 리스트
            min_length (int): 최소 텍스트 길이
            max_length (int): 최대 텍스트 길이
        
        Returns:
            bool: 유효한 링크인지 여부
        """
        # 텍스트 길이 검사
        if len(link_text) < min_length or len(link_text) > max_length:
            return False
        
        # 공지사항, 이벤트 등 제외 키워드 (기본 제외)
        default_exclude_keywords = [
            '공지사항', '안내', '이벤트', '광고', '홍보', '배너', '팝업',
            'notice', 'announcement', 'event', 'ad', 'advertisement', 'banner', 'popup',
            '관리자', 'admin', '운영자', 'operator',
            '도움말', 'help', '지원', 'support', '문의', 'contact',
            '로그인', 'login', '회원가입', 'register', 'signup',
            '개인정보', 'privacy', '이용약관', 'terms', '정책', 'policy',
            '검색', 'search', '필터', 'filter', '정렬', 'sort',
            '다음', 'next', '이전', 'prev', '처음', 'first', '마지막', 'last'
        ]
        
        # 제외 키워드 검사 (사용자 지정 + 기본 제외)
        all_exclude_keywords = default_exclude_keywords
        if exclude_keywords:
            all_exclude_keywords.extend(exclude_keywords)
        
        for keyword in all_exclude_keywords:
            if keyword.lower() in link_text.lower() or keyword.lower() in href.lower():
                print(f"  제외됨 (키워드 '{keyword}'): {link_text}")
                return False
        
        # 검색 키워드 검사 (선택적)
        if search_keywords:
            found_keyword = False
            for keyword in search_keywords:
                if keyword.lower() in link_text.lower() or keyword.lower() in href.lower():
                    found_keyword = True
                    break
            
            if not found_keyword:
                print(f"  제외됨 (검색 키워드 없음): {link_text}")
                return False
        
        # 일반적인 제외 패턴 검사
        exclude_patterns = [
            'login', 'logout', 'register', 'signup', 'signin',
            'admin', 'manage', 'setting', 'config',
            'help', 'support', 'contact', 'about',
            'privacy', 'terms', 'policy'
        ]
        
        for pattern in exclude_patterns:
            if pattern in href.lower():
                print(f"  제외됨 (패턴 '{pattern}'): {link_text}")
                return False
        
        return True
    
    def scrape_post_details(self, post_url):
        """
        개별 게시글에서 상세 정보를 스크래핑하는 함수
        
        Args:
            post_url (str): 게시글 URL
        
        Returns:
            dict: 수집된 정보
        """
        try:
            print(f"게시글 상세 정보 수집 중: {post_url}")
            
            # 요청 전 딜레이 추가
            time.sleep(2)
            
            # 소리전자 사이트용 특별 헤더 (인코딩 문제 해결)
            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
                'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
                'Accept-Language': 'ko-KR,ko;q=0.9,en;q=0.8',
                'Accept-Encoding': 'gzip, deflate'  # br 제거로 인코딩 문제 해결
            }
            
            response = self.session.get(post_url, timeout=15, headers=headers)
            response.raise_for_status()
            
            # 인코딩 강제 설정
            response.encoding = 'utf-8'
            
            soup = BeautifulSoup(response.text, 'html.parser')
            
            # 판매자 정보 찾기
            seller_info = self.find_seller_info(soup)
            
            # 가격 정보 찾기
            price_info = self.find_price_info(soup)
            
            # 물품 이름 찾기
            product_name = self.find_product_name(soup)
            
            # 제목 찾기 (물품 이름이 없을 경우)
            if not product_name:
                product_name = self.find_title(soup)
            
            # 게시글 작성 시간 찾기
            post_timestamp = self.find_post_timestamp(soup)
            
            return {
                'seller': seller_info,
                'price': price_info,
                'product_name': product_name,
                'url': post_url,
                'timestamp': datetime.datetime.now(),
                'post_date': post_timestamp
            }
            
        except requests.exceptions.RequestException as e:
            print(f"네트워크 오류 (게시글 세부정보): {e}")
            return None
        except Exception as e:
            print(f"게시글 상세 정보 수집 오류: {e}")
            print(f"오류 발생 URL: {post_url}")
            return None
    
    def find_seller_info(self, soup):
        """판매자 정보를 찾는 함수 (소리전자 특화)"""
        
        # 1. 소리전자 특화 패턴: "by 이름" 형태에서 실제 작성자 찾기
        by_pattern_elements = soup.find_all(string=re.compile(r'by\s+\S+', re.IGNORECASE))
        for element in by_pattern_elements:
            text = element.strip()
            if text.startswith('by ') and len(text) < 50:
                seller_name = text.replace('by ', '').strip()
                # 관리자나 운영자 계정 제외하고 실제 사용자만
                if seller_name and len(seller_name) < 20 and seller_name not in ['관리자', 'admin', '운영자', '비야']:
                    print(f"판매자 정보 발견 (by 패턴): {seller_name}")
                    return seller_name
        
        # 2. 닉네임/멤버 클래스에서 찾기
        nick_patterns = ['.nick', '.member', '.author']
        for pattern in nick_patterns:
            elements = soup.select(pattern)
            for element in elements:
                text = element.get_text(strip=True)
                # "by" 제거하고 순수 이름만 추출
                if text.startswith('by '):
                    text = text.replace('by ', '').strip()
                
                if text and len(text) < 20 and text not in ['지종호', '비야']:  # 관리자 계정 제외
                    print(f"판매자 정보 발견 ({pattern}): {text}")
                    return text
        
        # 3. 테이블에서 판매자 정보 찾기
        tables = soup.find_all('table')
        for table in tables:
            rows = table.find_all('tr')
            for row in rows:
                cells = row.find_all(['td', 'th'])
                if len(cells) >= 2:
                    header = cells[0].get_text(strip=True)
                    value = cells[1].get_text(strip=True)
                    
                    if any(keyword in header for keyword in ['판매자', '작성자', '글쓴이', '등록자']):
                        if value and len(value) < 20:
                            print(f"판매자 정보 발견 (테이블): {value}")
                            return value
        
        # 4. 일반적인 패턴 검색
        seller_keywords = ['판매자', '작성자', '글쓴이', '등록자', '올린이']
        for keyword in seller_keywords:
            elements = soup.find_all(string=re.compile(keyword, re.IGNORECASE))
            for element in elements:
                parent = element.parent
                if parent:
                    text = parent.get_text(strip=True)
                    # 키워드 뒤의 이름 추출
                    if keyword in text:
                        parts = text.split(keyword)
                        if len(parts) > 1:
                            name_part = parts[1].strip()
                            # 첫 번째 단어만 추출 (이름일 가능성이 높음)
                            name = name_part.split()[0] if name_part.split() else ""
                            if name and len(name) < 20:
                                print(f"판매자 정보 발견 (키워드 '{keyword}'): {name}")
                                return name
        
        print("판매자 정보를 찾을 수 없습니다.")
        return "판매자 정보 없음"
    
    def find_price_info(self, soup):
        """가격 정보를 찾는 함수 (소리전자 특화)"""
        # 가격 패턴 (숫자 + 원, $, ₩ 등)
        price_pattern = r'[\d,]+원|[\d,]+₩|\$[\d,]+|[\d,]+달러|[\d,]+만원|[\d,]+천원|[\d,]+만\s*원'
        
        # 1. 소리전자 특화 - 테이블에서 '가격' 찾기
        tables = soup.find_all('table')
        for table in tables:
            rows = table.find_all('tr')
            for row in rows:
                cells = row.find_all(['td', 'th'])
                if len(cells) >= 2:
                    header = cells[0].get_text(strip=True)
                    value = cells[1].get_text(strip=True)
                    
                    # '가격' 헤더가 있는 행 찾기
                    if header == '가격' or '가격' in header:
                        if re.search(price_pattern, value):
                            print(f"가격 정보 발견 (테이블 가격 행): {value}")
                            return value
        
        # 2. 테이블의 모든 셀에서 가격 패턴 찾기
        for table in tables:
            rows = table.find_all('tr')
            for row in rows:
                cells = row.find_all(['td', 'th'])
                for cell in cells:
                    text = cell.get_text(strip=True)
                    if re.search(price_pattern, text) and '가격' not in text:  # '가격' 헤더 제외
                        print(f"가격 정보 발견 (테이블 셀): {text}")
                        return text
        
        # 3. 특정 div나 span에서 가격 찾기
        price_containers = soup.find_all(['div', 'span'], string=re.compile(price_pattern))
        for container in price_containers:
            text = container.get_text(strip=True)
            if re.search(price_pattern, text):
                print(f"가격 정보 발견 (컨테이너): {text}")
                return text
        
        # 4. "가격" 키워드 주변에서 찾기
        price_keyword_elements = soup.find_all(string=re.compile('가격', re.IGNORECASE))
        for element in price_keyword_elements:
            parent = element.parent
            if parent:
                # 부모 요소의 형제 요소들에서 가격 찾기
                for sibling in parent.find_next_siblings():
                    text = sibling.get_text(strip=True)
                    if re.search(price_pattern, text):
                        print(f"가격 정보 발견 (가격 키워드 주변): {text}")
                        return text
                
                # 부모 요소 자체에서 가격 찾기
                parent_text = parent.get_text(strip=True)
                price_matches = re.findall(price_pattern, parent_text)
                if price_matches:
                    # 가격만 추출 (가장 큰 금액)
                    prices = []
                    for match in price_matches:
                        # 숫자만 추출해서 비교
                        num_str = re.sub(r'[^\d,]', '', match).replace(',', '')
                        if num_str.isdigit():
                            prices.append((int(num_str), match))
                    
                    if prices:
                        # 가장 큰 금액 반환 (주 가격일 가능성이 높음)
                        best_price = max(prices, key=lambda x: x[0])[1]
                        print(f"가격 정보 발견 (가격 키워드 - 최대값): {best_price}")
                        return best_price
        
        # 5. 전체 텍스트에서 가격 패턴 검색 (마지막 수단)
        all_text = soup.get_text()
        price_matches = re.findall(price_pattern, all_text)
        if price_matches:
            # 중복 제거 및 가장 적절한 가격 선택
            unique_prices = list(set(price_matches))
            
            # 만원 단위 가격 우선 (일반적인 중고거래 가격)
            for price in unique_prices:
                if '만원' in price or ('원' in price and ',' in price):
                    print(f"가격 정보 발견 (전체 텍스트 - 우선순위): {price}")
                    return price
            
            # 없으면 첫 번째 가격
            print(f"가격 정보 발견 (전체 텍스트): {unique_prices[0]}")
            return unique_prices[0]
        
        print("가격 정보를 찾을 수 없습니다.")
        return "가격 정보 없음"
    
    def find_product_name(self, soup):
        """물품 이름을 찾는 함수 (소리전자 특화)"""
        
        # 1. 소리전자 특화 - title 태그에서 제품명 추출
        if soup.title:
            title_text = soup.title.get_text(strip=True)
            # " - 음반-장터 - 소리전자" 같은 부분 제거
            if ' - ' in title_text:
                # 첫 번째 부분이 제품명
                product_name = title_text.split(' - ')[0].strip()
                if product_name and len(product_name) > 5:  # 너무 짧지 않은 제목
                    print(f"제품명 발견 (title 태그): {product_name}")
                    return product_name
        
        # 2. h1, h2, h3 태그에서 찾기
        heading_tags = ['h1', 'h2', 'h3']
        for tag in heading_tags:
            elements = soup.find_all(tag)
            for element in elements:
                text = element.get_text(strip=True)
                if text and 5 < len(text) < 100:  # 적절한 길이
                    # 소리전자나 로그인 관련 제목 제외
                    if not any(keyword in text for keyword in ['소리전자', '로그인', '회원가입', '인기글']):
                        print(f"제품명 발견 ({tag}): {text}")
                        return text
        
        # 3. 테이블에서 제목/제품명 찾기
        tables = soup.find_all('table')
        for table in tables:
            rows = table.find_all('tr')
            for row in rows:
                cells = row.find_all(['td', 'th'])
                if len(cells) >= 2:
                    header = cells[0].get_text(strip=True)
                    value = cells[1].get_text(strip=True)
                    
                    # '제목', '제품명', '상품명' 등의 헤더 찾기
                    if any(keyword in header for keyword in ['제목', '제품', '상품', '물품', '품목']):
                        if value and 5 < len(value) < 100:
                            print(f"제품명 발견 (테이블 {header}): {value}")
                            return value
        
        # 4. div content 영역에서 제품명 찾기
        content_divs = soup.find_all('div', class_=lambda x: x and 'content' in x.lower() if x else False)
        for div in content_divs:
            # div 내의 첫 번째 줄을 제품명으로 간주
            text_lines = div.get_text(strip=True).split('\n')
            for line in text_lines[:3]:  # 상위 3줄만 확인
                line = line.strip()
                if line and 5 < len(line) < 100:
                    # 가격이나 기타 정보가 아닌 제품명 같은 텍스트
                    if not re.search(r'[\d,]+원|가격|판매자|작성자', line):
                        print(f"제품명 발견 (content div): {line}")
                        return line
        
        # 5. 특정 키워드가 포함된 요소에서 제품명 추출
        product_keywords = ['판매', '매물', '팝니다', '팔아요']
        for keyword in product_keywords:
            elements = soup.find_all(string=re.compile(keyword, re.IGNORECASE))
            for element in elements:
                text = element.strip()
                if text and 10 < len(text) < 100:
                    # 키워드가 포함된 문장에서 제품명 추출
                    print(f"제품명 발견 (키워드 '{keyword}'): {text}")
                    return text
        
        # 6. 마지막 수단: 첫 번째 의미있는 텍스트
        body = soup.find('body')
        if body:
            text_content = body.get_text(strip=True)
            lines = [line.strip() for line in text_content.split('\n') if line.strip()]
            
            for line in lines:
                if 10 < len(line) < 100:
                    # 일반적인 메뉴나 네비게이션 텍스트 제외
                    exclude_patterns = [
                        '소리전자', '로그인', '회원가입', '메뉴', '홈', '게시판',
                        '검색', '목록', '이전', '다음', '댓글', '조회'
                    ]
                    
                    if not any(pattern in line for pattern in exclude_patterns):
                        print(f"제품명 발견 (본문 첫 줄): {line}")
                        return line
        
        print("물품명을 찾을 수 없습니다.")
        return "제품명 정보 없음"
    
    def find_post_timestamp(self, soup):
        """게시글 작성 시간을 찾는 함수"""
        import re
        
        # 1. 날짜 패턴들
        date_patterns = [
            r'\d{4}[.-]\d{1,2}[.-]\d{1,2}\s+\d{1,2}:\d{2}',  # 2025.08.11 18:57
            r'\d{4}[.-]\d{1,2}[.-]\d{1,2}',                   # 2025.08.11
            r'\d{1,2}[/-]\d{1,2}[/-]\d{4}',                  # 08/11/2025
            r'\d{4}년\s*\d{1,2}월\s*\d{1,2}일'                # 2025년 8월 11일
        ]
        
        # 2. 테이블에서 날짜 정보 찾기
        tables = soup.find_all('table')
        for table in tables:
            rows = table.find_all('tr')
            for row in rows:
                cells = row.find_all(['td', 'th'])
                if len(cells) >= 2:
                    header = cells[0].get_text(strip=True)
                    value = cells[1].get_text(strip=True)
                    
                    # 날짜 관련 헤더 찾기
                    if any(keyword in header for keyword in ['등록일', '작성일', '날짜', '시간', '등록']):
                        for pattern in date_patterns:
                            if re.search(pattern, value):
                                print(f"게시글 작성 시간 발견 (테이블): {value}")
                                return value
        
        # 3. 전체 텍스트에서 날짜 패턴 찾기
        all_text = soup.get_text()
        
        # 가장 상세한 패턴부터 찾기
        for pattern in date_patterns:
            matches = re.findall(pattern, all_text)
            if matches:
                # 2025년 이후의 날짜만 (현실적인 게시글 날짜)
                for match in matches:
                    if '2025' in match or '2024' in match:
                        print(f"게시글 작성 시간 발견 (텍스트): {match}")
                        return match
        
        # 4. 특정 클래스나 ID에서 날짜 찾기
        date_elements = soup.find_all(['span', 'div', 'td'], class_=lambda x: x and any(keyword in x.lower() for keyword in ['date', 'time', 'regdate']) if x else False)
        
        for element in date_elements:
            text = element.get_text(strip=True)
            for pattern in date_patterns:
                if re.search(pattern, text):
                    print(f"게시글 작성 시간 발견 (날짜 요소): {text}")
                    return text
        
        # 5. 메타 정보 영역에서 찾기
        meta_areas = soup.find_all(['div', 'span'], class_=lambda x: x and any(keyword in x.lower() for keyword in ['meta', 'info', 'detail']) if x else False)
        
        for area in meta_areas:
            text = area.get_text(strip=True)
            for pattern in date_patterns:
                matches = re.findall(pattern, text)
                if matches:
                    print(f"게시글 작성 시간 발견 (메타 영역): {matches[0]}")
                    return matches[0]
        
        print("게시글 작성 시간을 찾을 수 없습니다.")
        return "작성 시간 정보 없음"
    
    def find_title(self, soup):
        """제목을 찾는 함수"""
        # 제목 태그들
        title_tags = ['h1', 'h2', 'h3']
        
        for tag in title_tags:
            elements = soup.find_all(tag)
            for element in elements:
                text = element.get_text(strip=True)
                if text and len(text) < 200:
                    return text
        
        return "제목 없음"
    
    def scrape_website_with_posts(self, url, max_posts=300, search_keywords=None, exclude_keywords=None, min_length=2, max_length=150):
        """
        웹사이트에서 게시글들을 수집하는 함수
        
        Args:
            url (str): 메인 페이지 URL
            max_posts (int): 최대 수집할 게시글 수
            search_keywords (list): 포함되어야 할 키워드 리스트
            exclude_keywords (list): 제외할 키워드 리스트
            min_length (int): 최소 텍스트 길이
            max_length (int): 최대 텍스트 길이
        
        Returns:
            list: 수집된 데이터 리스트
        """
        try:
            # 게시글 링크 수집
            post_links = self.get_post_links(url, search_keywords, exclude_keywords, min_length, max_length)
            
            if not post_links:
                print("게시글 링크를 찾을 수 없습니다.")
                return []
            
            # 최대 게시글 수 제한
            post_links = post_links[:max_posts]
            
            scraped_data = []
            
            # 각 게시글에서 정보 수집
            for i, post_url in enumerate(post_links, 1):
                print(f"게시글 {i}/{len(post_links)} 처리 중...")
                
                # 게시판 정보 추출 및 로깅
                import re
                mid_match = re.search(r'mid=([^&]+)', post_url)
                board_name = mid_match.group(1) if mid_match else 'unknown'
                
                print(f"  🏷️ 게시판: {board_name} | URL: {post_url[:80]}...")
                
                post_data = self.scrape_post_details(post_url)
                if post_data:
                    # 게시판 정보를 데이터에 추가
                    post_data['board'] = board_name
                    post_data['board_name'] = self.get_board_name(board_name)
                    scraped_data.append(post_data)
                    print(f"  ✅ 수집 완료: {post_data.get('product_name', 'N/A')[:30]}... (게시판: {board_name})")
                else:
                    print(f"  ❌ 수집 실패 (게시판: {board_name})")
                
                # 요청 간격 추가 (서버 부하 방지)
                time.sleep(1)
            
            print(f"총 {len(scraped_data)}개의 게시글 정보를 수집했습니다.")
            return scraped_data
            
        except Exception as e:
            print(f"웹사이트 스크래핑 오류: {e}")
            return []
    
    def scrape_with_selenium_posts(self, url, max_posts=300, search_keywords=None, exclude_keywords=None, min_length=2, max_length=150):
        """
        Selenium을 사용한 게시글 스크래핑
        
        Args:
            url (str): 메인 페이지 URL
            max_posts (int): 최대 수집할 게시글 수
            search_keywords (list): 포함되어야 할 키워드 리스트
            exclude_keywords (list): 제외할 키워드 리스트
            min_length (int): 최소 텍스트 길이
            max_length (int): 최대 텍스트 길이
        
        Returns:
            list: 수집된 데이터 리스트
        """
        try:
            print(f"Selenium으로 게시글 수집 시작: {url}")
            
            # Chrome 옵션 설정
            chrome_options = Options()
            chrome_options.add_argument('--headless')
            chrome_options.add_argument('--no-sandbox')
            chrome_options.add_argument('--disable-dev-shm-usage')
            chrome_options.add_argument('--disable-gpu')
            chrome_options.add_argument('--window-size=1920,1080')
            chrome_options.add_argument('--disable-blink-features=AutomationControlled')
            chrome_options.add_experimental_option('excludeSwitches', ['enable-automation'])
            chrome_options.add_experimental_option('useAutomationExtension', False)
            chrome_options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
            
            driver = webdriver.Chrome(options=chrome_options)
            driver.get(url)
            
            # 페이지 로딩 대기
            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.TAG_NAME, "body"))
            )
            
            # 게시글 링크 수집
            link_patterns = [
                'a[href*="/board/"]',
                'a[href*="/post/"]',
                'a[href*="/item/"]',
                'a[href*="/product/"]',
                'a[href*="/view/"]',
                'a[href*="/detail/"]'
            ]
            
            post_links = []
            for pattern in link_patterns:
                elements = driver.find_elements(By.CSS_SELECTOR, pattern)
                for element in elements:
                    href = element.get_attribute('href')
                    link_text = element.text.strip()
                    
                    if href and self.is_valid_link(href, link_text, search_keywords, exclude_keywords, min_length, max_length):
                        if href not in post_links:
                            post_links.append(href)
            
            if not post_links:
                print("게시글 링크를 찾을 수 없습니다.")
                driver.quit()
                return []
            
            # 최대 게시글 수 제한
            post_links = post_links[:max_posts]
            
            scraped_data = []
            
            # 각 게시글에서 정보 수집
            for i, post_url in enumerate(post_links, 1):
                print(f"게시글 {i}/{len(post_links)} 처리 중...")
                
                driver.get(post_url)
                time.sleep(2)  # 페이지 로딩 대기
                
                # 페이지 소스에서 정보 추출
                page_source = driver.page_source
                soup = BeautifulSoup(page_source, 'html.parser')
                
                post_data = {
                    'seller': self.find_seller_info(soup),
                    'price': self.find_price_info(soup),
                    'product_name': self.find_product_name(soup) or self.find_title(soup),
                    'url': post_url,
                    'timestamp': datetime.datetime.now()
                }
                
                scraped_data.append(post_data)
                
                # 요청 간격 추가
                time.sleep(1)
            
            driver.quit()
            print(f"Selenium으로 {len(scraped_data)}개의 게시글 정보를 수집했습니다.")
            return scraped_data
            
        except Exception as e:
            print(f"Selenium 스크래핑 오류: {e}")
            if 'driver' in locals():
                driver.quit()
            return []

class ExcelManager:
    def __init__(self):
        self.excel_file = None
    
    def create_excel_with_daily_sheets(self, filename):
        """
        일자별 시트가 있는 엑셀 파일 생성
        
        Args:
            filename (str): 엑셀 파일명
        """
        self.excel_file = filename
        print(f"엑셀 파일 생성: {filename}")
    
    def add_data_to_sheet(self, data, date=None):
        """
        게시판별, 날짜별로 시트에 데이터 추가
        
        Args:
            data (list): 추가할 데이터
            date (str): 날짜 (기본값: 오늘)
        """
        if date is None:
            date = datetime.datetime.now().strftime("%Y-%m-%d")
        
        if not data:
            print("저장할 데이터가 없습니다.")
            return
        
        # 게시판별로 데이터 분류
        board_data = {}
        for item in data:
            board_id = item.get('board', 'unknown')
            board_name = item.get('board_name', board_id)
            
            if board_id not in board_data:
                board_data[board_id] = {
                    'name': board_name,
                    'data': []
                }
            board_data[board_id]['data'].append(item)
        
        # 각 게시판별로 별도 시트에 저장
        mode = 'a' if os.path.exists(self.excel_file) else 'w'
        with pd.ExcelWriter(self.excel_file, engine='openpyxl', mode=mode) as writer:
            for board_id, board_info in board_data.items():
                board_name = board_info['name']
                board_data_list = board_info['data']
                
                # 시트명: 날짜_게시판명 (예: 2025-08-11_계측기)
                sheet_name = f"{date}_{board_name}"
                
                # 데이터프레임 생성
                df = pd.DataFrame(board_data_list)
                
                # 시트에 저장
                df.to_excel(writer, sheet_name=sheet_name, index=False)
                print(f"📊 {board_name} 게시판 데이터를 '{sheet_name}' 시트에 저장: {len(board_data_list)}개")
        
        print(f"✅ 총 {len(board_data)}개 게시판의 데이터를 저장했습니다.")

class WebScraperGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("웹 스크래핑 도구")
        self.root.geometry("1000x700")
        self.root.minsize(800, 600)
        
        self.scraper = WebScraper()
        self.excel_manager = ExcelManager()
        self.running = False
        
        self.setup_styles()
        self.create_widgets()
    
    def setup_styles(self):
        style = ttk.Style()
        style.configure('TButton', font=('맑은 고딕', 11))
        style.configure('TLabel', font=('맑은 고딕', 11))
        style.configure('Header.TLabel', font=('맑은 고딕', 16, 'bold'))
    
    def create_widgets(self):
        # 메인 프레임
        main_frame = ttk.Frame(self.root, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 제목
        header_label = ttk.Label(main_frame, text="웹 스크래핑 도구", style='Header.TLabel')
        header_label.pack(pady=(0, 20))
        
        # 노트북 (탭) 생성
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        
        # 설정 탭
        config_tab = ttk.Frame(self.notebook)
        self.notebook.add(config_tab, text="설정")
        self.create_config_tab(config_tab)
        
        # 실행 탭
        run_tab = ttk.Frame(self.notebook)
        self.notebook.add(run_tab, text="실행")
        self.create_run_tab(run_tab)
        
        # 상태 표시줄
        self.status_var = tk.StringVar()
        self.status_var.set("준비")
        status_bar = ttk.Label(main_frame, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM, pady=(5, 0))
    
    def create_config_tab(self, parent):
        # 왼쪽 패널 (URL 및 설정)
        left_panel = ttk.Frame(parent)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        
        # URL 설정
        url_frame = ttk.LabelFrame(left_panel, text="URL 설정", padding=10)
        url_frame.pack(fill=tk.X, padx=5, pady=5)
        
        # 게시판 선택 (소리전자 전용)
        board_selection_frame = ttk.Frame(url_frame)
        board_selection_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(board_selection_frame, text="소리전자 게시판 선택:").pack(anchor='w')
        self.board_var = tk.StringVar(value="m_eqp")
        
        board_options = {
            'm_eqp': '계측기',
            'm_part': '부품',
            'm_import': '수입',
            'm_sell': '판매장터',
            'm_buy': '구매요청'
        }
        
        board_combo_frame = ttk.Frame(board_selection_frame)
        board_combo_frame.pack(fill=tk.X, pady=5)
        
        board_combo = ttk.Combobox(board_combo_frame, textvariable=self.board_var, 
                                  values=list(board_options.keys()), width=15, state="readonly")
        board_combo.pack(side=tk.LEFT, padx=(0, 10))
        
        # 선택된 게시판 이름 표시
        self.board_name_var = tk.StringVar(value=board_options[self.board_var.get()])
        board_name_label = ttk.Label(board_combo_frame, textvariable=self.board_name_var, foreground="blue")
        board_name_label.pack(side=tk.LEFT)
        
        # 게시판 선택 시 이벤트
        def on_board_change(*args):
            selected_board = self.board_var.get()
            self.board_name_var.set(board_options.get(selected_board, ""))
            # URL 자동 업데이트
            new_url = f"https://www.soriaudio.com/index.php?mid={selected_board}"
            self.url_entry.delete(0, tk.END)
            self.url_entry.insert(0, new_url)
        
        self.board_var.trace('w', on_board_change)
        
        # URL 입력 또는 커스텀 URL
        ttk.Label(url_frame, text="또는 직접 URL 입력:").pack(anchor='w', pady=(10, 5))
        self.url_entry = ttk.Entry(url_frame, width=50)
        self.url_entry.pack(fill=tk.X, pady=5)
        
        # 기본 URL 설정
        self.url_entry.insert(0, f"https://www.soriaudio.com/index.php?mid={self.board_var.get()}")
        
        # URL 도움말 라벨 추가
        help_label = ttk.Label(url_frame, text="💡 위에서 게시판을 선택하거나 직접 URL을 입력하세요", 
                              foreground="gray", font=("맑은 고딕", 8))
        help_label.pack(anchor='w', pady=(2, 0))
        
        # 테스트 버튼 추가
        test_frame = ttk.Frame(url_frame)
        test_frame.pack(fill=tk.X, pady=5)
        ttk.Button(test_frame, text="링크 테스트", command=self.test_links).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(test_frame, text="페이지 분석", command=self.analyze_page).pack(side=tk.LEFT)
        
        # 수집 설정
        collection_frame = ttk.LabelFrame(left_panel, text="수집 설정", padding=10)
        collection_frame.pack(fill=tk.X, padx=5, pady=10)
        
        ttk.Label(collection_frame, text="최대 수집 게시글 수:").pack(anchor='w', pady=(0, 5))
        self.max_posts_var = tk.IntVar(value=300)
        max_posts_scale = ttk.Scale(collection_frame, from_=1, to=300, variable=self.max_posts_var, orient=tk.HORIZONTAL)
        max_posts_scale.pack(fill=tk.X, pady=5)
        
        max_posts_label = ttk.Label(collection_frame, textvariable=tk.StringVar(value="300개"))
        max_posts_label.pack(anchor='w')
        
        # 검색 조건 설정
        search_frame = ttk.LabelFrame(left_panel, text="검색 조건 설정", padding=10)
        search_frame.pack(fill=tk.X, padx=5, pady=10)
        
        # 검색 모드 선택
        self.search_mode_var = tk.StringVar(value="auto")
        ttk.Label(search_frame, text="검색 모드:").pack(anchor='w', pady=(0, 5))
        search_mode_frame = ttk.Frame(search_frame)
        search_mode_frame.pack(fill=tk.X, pady=5)
        
        ttk.Radiobutton(search_mode_frame, text="자동 (중고거래 관련 자동 탐지)", 
                       variable=self.search_mode_var, value="auto").pack(anchor='w')
        ttk.Radiobutton(search_mode_frame, text="키워드 기반 (아래 키워드 사용)", 
                       variable=self.search_mode_var, value="keyword").pack(anchor='w')
        ttk.Radiobutton(search_mode_frame, text="모든 링크 (필터링만 적용)", 
                       variable=self.search_mode_var, value="all").pack(anchor='w')
        
        # 검색 키워드
        ttk.Label(search_frame, text="포함 키워드 (쉼표로 구분):").pack(anchor='w', pady=(0, 5))
        self.search_keywords_entry = ttk.Entry(search_frame)
        self.search_keywords_entry.pack(fill=tk.X, pady=5)
        # 기본 중고거래 및 오디오 키워드 설정
        self.search_keywords_entry.insert(0, "중고,판매,매물,거래,구매,물품,상품,중고거래,중고매물,오디오,전자,부품,앰프,스피커,튜너,CDP,턴테이블,카트리지,진공관,트랜스,PCB,WT-,HIOKI,TOA,BIRD,CTS,Monster")
        
        # 제외 키워드
        ttk.Label(search_frame, text="제외 키워드 (쉼표로 구분):").pack(anchor='w', pady=(0, 5))
        self.exclude_keywords_entry = ttk.Entry(search_frame)
        self.exclude_keywords_entry.pack(fill=tk.X, pady=5)
        # 기본 제외 키워드 설정
        self.exclude_keywords_entry.insert(0, "공지,안내,이벤트,광고,홍보,배너,팝업,관리자,운영자,도움말,지원,문의,로그인,회원가입")
        
        # 텍스트 길이 설정
        length_frame = ttk.Frame(search_frame)
        length_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(length_frame, text="최소 텍스트 길이:").pack(side=tk.LEFT)
        self.min_length_var = tk.IntVar(value=2)
        min_length_spin = ttk.Spinbox(length_frame, from_=1, to=20, width=10, textvariable=self.min_length_var)
        min_length_spin.pack(side=tk.LEFT, padx=(5, 10))
        
        ttk.Label(length_frame, text="최대 텍스트 길이:").pack(side=tk.LEFT)
        self.max_length_var = tk.IntVar(value=150)
        max_length_spin = ttk.Spinbox(length_frame, from_=50, to=500, width=10, textvariable=self.max_length_var)
        max_length_spin.pack(side=tk.LEFT, padx=5)
        
        # 엑셀 파일 설정
        excel_frame = ttk.LabelFrame(left_panel, text="엑셀 파일 설정", padding=10)
        excel_frame.pack(fill=tk.X, padx=5, pady=10)
        
        ttk.Label(excel_frame, text="엑셀 파일명:").pack(anchor='w', pady=(0, 5))
        
        excel_file_frame = ttk.Frame(excel_frame)
        excel_file_frame.pack(fill=tk.X, pady=5)
        
        self.excel_file_entry = ttk.Entry(excel_file_frame)
        self.excel_file_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(excel_file_frame, text="찾아보기", command=self.browse_excel_file).pack(side=tk.RIGHT)
        
        # 옵션 설정
        options_frame = ttk.LabelFrame(left_panel, text="옵션 설정", padding=10)
        options_frame.pack(fill=tk.X, padx=5, pady=10)
        
        self.use_selenium_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(options_frame, text="Selenium 사용 (동적 웹사이트)", 
                       variable=self.use_selenium_var).pack(anchor='w')
        
        self.delay_var = tk.DoubleVar(value=1.0)
        ttk.Label(options_frame, text="요청 간격 (초):").pack(anchor='w', pady=(10, 5))
        delay_scale = ttk.Scale(options_frame, from_=0.1, to=10.0, variable=self.delay_var, orient=tk.HORIZONTAL)
        delay_scale.pack(fill=tk.X, pady=5)
        
        # 오른쪽 패널 (예시 및 도움말)
        right_panel = ttk.Frame(parent)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # 예시 프레임
        example_frame = ttk.LabelFrame(right_panel, text="사용 예시", padding=10)
        example_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        example_text = """
사용 예시:

1. 게시판 선택 또는 URL 입력:
   
   🎯 게시판별 스크래핑 지원:
   - m_eqp: 계측기 게시판
   - m_part: 부품 게시판  
   - m_import: 수입 게시판
   - m_sell: 판매장터 게시판
   - m_buy: 구매요청 게시판
   
   💡 각 게시판은 별도의 엑셀 시트에 저장됩니다.
   예: "2025-08-11_계측기", "2025-08-11_부품"

2. 수집 설정:
   - 최대 게시글 수 설정 (최대 300개)
   - Selenium 사용 여부 선택

3. 검색 조건 설정:
   - 검색 모드 선택:
     * 자동: 중고거래 및 오디오/전자제품 관련 게시글 자동 탐지
     * 키워드 기반: 사용자 지정 키워드로 검색
     * 모든 링크: 필터링만 적용
   - 포함 키워드: 원하는 키워드가 포함된 게시글만 수집
     예: "중고,판매,매물,오디오,앰프,스피커" (쉼표로 구분)
   - 제외 키워드: 제외할 키워드가 포함된 게시글 제외
     예: "공지,안내,이벤트,광고" (쉼표로 구분)
   - 텍스트 길이: 게시글 제목의 최소/최대 길이 설정 (권장: 2~150자)

4. 엑셀 파일명 입력:
   scraped_data.xlsx

5. 실행 버튼 클릭

결과:
- 지정한 조건에 맞는 게시글만 자동으로 찾습니다
- 각 게시글에 들어가서 정보를 수집합니다
- 판매자, 가격, 물품명을 자동으로 추출합니다
- 일자별로 시트가 생성됩니다

기본 설정:
- 자동 모드: 중고거래 및 오디오/전자제품 관련 게시글 자동 탐지
- 제외 키워드: 공지, 안내, 이벤트, 광고 등 자동 제외
- 텍스트 길이: 2~150자 (한국어 최적화)

지원하는 제품 유형:
- 오디오 장비: 앰프, 스피커, 튜너, CDP, 턴테이블, 카트리지
- 전자 부품: 진공관, 트랜스, PCB, 콘덴서, 저항
- 중고거래: 판매, 구매, 매물, 거래
        """
        
        example_label = ttk.Label(example_frame, text=example_text, justify=tk.LEFT)
        example_label.pack(fill=tk.BOTH, expand=True)
    
    def create_run_tab(self, parent):
        # 왼쪽 패널 (실행 컨트롤)
        left_panel = ttk.Frame(parent)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        
        # 실행 컨트롤 프레임
        control_frame = ttk.LabelFrame(left_panel, text="실행 컨트롤", padding=10)
        control_frame.pack(fill=tk.X, padx=5, pady=5)
        
        # 실행 버튼
        self.run_button = ttk.Button(control_frame, text="스크래핑 시작", command=self.start_scraping)
        self.run_button.pack(fill=tk.X, pady=5)
        
        # 중지 버튼
        self.stop_button = ttk.Button(control_frame, text="중지", command=self.stop_scraping, state=tk.DISABLED)
        self.stop_button.pack(fill=tk.X, pady=5)
        
        # 통계 프레임
        stats_frame = ttk.LabelFrame(left_panel, text="수집 통계", padding=10)
        stats_frame.pack(fill=tk.X, padx=5, pady=10)
        
        self.stats_text = tk.StringVar()
        self.stats_text.set("수집된 게시글: 0개\n저장된 시트: 0개")
        stats_label = ttk.Label(stats_frame, textvariable=self.stats_text)
        stats_label.pack(anchor='w')
        
        # 오른쪽 패널 (로그 출력)
        right_panel = ttk.Frame(parent)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # 로그 출력 영역
        log_frame = ttk.LabelFrame(right_panel, text="실행 로그")
        log_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 로그 텍스트 위젯
        self.log_text = scrolledtext.ScrolledText(log_frame, wrap=tk.WORD)
        self.log_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 로그 클리어 버튼
        button_frame = ttk.Frame(log_frame)
        button_frame.pack(pady=5)
        
        ttk.Button(button_frame, text="로그 지우기", command=self.clear_log).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(button_frame, text="단일 게시글 테스트", command=self.test_single_post).pack(side=tk.LEFT)
    
    def browse_excel_file(self):
        filename = filedialog.asksaveasfilename(
            title="엑셀 파일 저장",
            defaultextension=".xlsx",
            filetypes=[("Excel 파일", "*.xlsx"), ("모든 파일", "*.*")]
        )
        if filename:
            self.excel_file_entry.delete(0, tk.END)
            self.excel_file_entry.insert(0, filename)
    
    def test_links(self):
        """링크 테스트 기능"""
        url = self.url_entry.get().strip()
        if not url:
            messagebox.showerror("오류", "URL을 입력해주세요.")
            return
        
        try:
            print("링크 테스트 시작...")
            
            # 로그 출력을 GUI로 리다이렉트
            old_stdout = sys.stdout
            sys.stdout = TextRedirector(self.log_text)
            
            try:
                links = self.scraper.get_post_links(url)
                if links:
                    result_msg = f"발견된 링크: {len(links)}개\n\n첫 번째 링크들:\n"
                    for i, link in enumerate(links[:5], 1):
                        result_msg += f"{i}. {link}\n"
                    if len(links) > 5:
                        result_msg += f"... 및 {len(links) - 5}개 더"
                    messagebox.showinfo("테스트 결과", result_msg)
                else:
                    messagebox.showwarning("테스트 결과", "링크를 찾을 수 없습니다.\n\n로그를 확인하여 자세한 정보를 확인하세요.")
            finally:
                sys.stdout = old_stdout
                
        except Exception as e:
            messagebox.showerror("오류", f"테스트 중 오류 발생: {e}")
    
    def analyze_page(self):
        """페이지 분석 기능"""
        url = self.url_entry.get().strip()
        if not url:
            messagebox.showerror("오류", "URL을 입력해주세요.")
            return
        
        try:
            print("페이지 분석 시작...")
            response = self.scraper.session.get(url, timeout=10)
            response.raise_for_status()
            
            soup = BeautifulSoup(response.content, 'html.parser')
            
            # 모든 링크 수집
            all_links = soup.find_all('a', href=True)
            print(f"전체 링크 수: {len(all_links)}")
            
            # 링크 패턴 분석
            patterns = ['board', 'post', 'item', 'product', 'view', 'detail', 'article', 'content', 'page', 'list', 'show', 'read']
            pattern_counts = {}
            
            for link in all_links:
                href = link.get('href', '').lower()
                for pattern in patterns:
                    if pattern in href:
                        pattern_counts[pattern] = pattern_counts.get(pattern, 0) + 1
            
            # 결과 출력
            result = f"페이지 분석 결과:\n전체 링크: {len(all_links)}개\n\n패턴별 링크 수:\n"
            for pattern, count in pattern_counts.items():
                result += f"{pattern}: {count}개\n"
            
            messagebox.showinfo("분석 결과", result)
            
        except Exception as e:
            messagebox.showerror("오류", f"분석 중 오류 발생: {e}")
    
    def start_scraping(self):
        if self.running:
            return
        
        # 입력 유효성 검사
        url = self.url_entry.get().strip()
        if not url:
            messagebox.showerror("오류", "URL을 입력해주세요.")
            return
        
        # 소리전자 사이트 URL 검증
        if 'soriaudio.com' in url.lower():
            import re
            mid_match = re.search(r'mid=([^&]+)', url)
            if mid_match:
                mid = mid_match.group(1)
                allowed_boards = {
                    'm_eqp': '계측기',
                    'm_part': '부품',
                    'm_import': '수입',
                    'm_sell': '판매장터',
                    'm_buy': '구매요청'
                }
                if mid not in allowed_boards:
                    board_list = '\n'.join([f"  - {bid}: {bname}" for bid, bname in allowed_boards.items()])
                    messagebox.showerror("게시판 오류", 
                        f"알 수 없는 게시판입니다: {mid}\n\n"
                        f"사용 가능한 게시판:\n{board_list}\n\n"
                        f"예시 URL:\n"
                        f"https://www.soriaudio.com/index.php?mid=m_eqp")
                    return
                else:
                    # 선택된 게시판 확인 메시지
                    board_name = allowed_boards[mid]
                    print(f"📂 선택된 게시판: {board_name} ({mid})")
            else:
                # mid가 없는 경우 (메인 페이지 등)
                messagebox.showerror("URL 오류", 
                    "게시판이 지정되지 않은 URL입니다.\n\n"
                    "특정 게시판 URL을 사용해주세요:\n"
                    "예시: https://www.soriaudio.com/index.php?mid=m_eqp")
                return
        
        excel_file = self.excel_file_entry.get().strip()
        if not excel_file:
            messagebox.showerror("오류", "엑셀 파일명을 입력해주세요.")
            return
        
        # 실행 준비
        self.running = True
        self.run_button.config(state=tk.DISABLED)
        self.stop_button.config(state=tk.NORMAL)
        self.status_var.set("스크래핑 중...")
        
        # 로그 리다이렉션
        old_stdout = sys.stdout
        sys.stdout = TextRedirector(self.log_text)
        
        # 별도 스레드에서 실행
        thread = threading.Thread(target=self.scraping_thread, args=(url, excel_file, old_stdout))
        thread.daemon = True
        thread.start()
    
    def scraping_thread(self, url, excel_file, old_stdout):
        try:
            print("웹 스크래핑 시작...")
            print(f"URL: {url}")
            print(f"엑셀 파일: {excel_file}")
            print(f"최대 게시글 수: {self.max_posts_var.get()}개")
            
            # 검색 조건 파싱
            search_keywords = None
            exclude_keywords = None
            
            # 검색 모드에 따른 키워드 설정
            search_mode = self.search_mode_var.get()
            print(f"검색 모드: {search_mode}")
            
            if search_mode == "keyword":
                # 키워드 기반 검색
                if self.search_keywords_entry.get().strip():
                    search_keywords = [kw.strip() for kw in self.search_keywords_entry.get().split(',') if kw.strip()]
                    print(f"검색 키워드: {search_keywords}")
            elif search_mode == "auto":
                # 자동 모드 - 중고거래 및 오디오 관련 키워드 자동 설정
                search_keywords = ["중고", "판매", "매물", "거래", "구매", "물품", "상품", "중고거래", "중고매물", "오디오", "전자", "부품", "앰프", "스피커", "튜너", "CDP", "턴테이블", "카트리지", "진공관", "트랜스", "PCB", "WT-", "HIOKI", "TOA", "BIRD", "CTS", "Monster"]
                print(f"자동 검색 키워드: {search_keywords}")
            else:
                # 모든 링크 모드 - 검색 키워드 없음
                print("모든 링크 모드 - 키워드 필터링 없음")
            
            if self.exclude_keywords_entry.get().strip():
                exclude_keywords = [kw.strip() for kw in self.exclude_keywords_entry.get().split(',') if kw.strip()]
                print(f"제외 키워드: {exclude_keywords}")
            
            print(f"텍스트 길이 범위: {self.min_length_var.get()}~{self.max_length_var.get()}")
            
            # 엑셀 매니저 초기화
            self.excel_manager.create_excel_with_daily_sheets(excel_file)
            
            # 스크래핑 실행
            if self.use_selenium_var.get():
                data = self.scraper.scrape_with_selenium_posts(
                    url, 
                    self.max_posts_var.get(),
                    search_keywords,
                    exclude_keywords,
                    self.min_length_var.get(),
                    self.max_length_var.get()
                )
            else:
                data = self.scraper.scrape_website_with_posts(
                    url, 
                    self.max_posts_var.get(),
                    search_keywords,
                    exclude_keywords,
                    self.min_length_var.get(),
                    self.max_length_var.get()
                )
            
            if data:
                # 엑셀에 데이터 저장
                self.excel_manager.add_data_to_sheet(data)
                print(f"데이터 저장 완료: {len(data)}개 게시글")
                
                # 통계 업데이트
                self.root.after(0, lambda: self.update_stats(len(data)))
                
                # 완료 메시지
                self.root.after(0, lambda: messagebox.showinfo("완료", f"스크래핑이 완료되었습니다.\n수집된 게시글: {len(data)}개"))
            else:
                print("수집된 데이터가 없습니다.")
                self.root.after(0, lambda: messagebox.showwarning("경고", "수집된 데이터가 없습니다."))
        
        except Exception as e:
            print(f"오류 발생: {e}")
            error_msg = str(e)
            self.root.after(0, lambda: messagebox.showerror("오류", f"스크래핑 중 오류가 발생했습니다: {error_msg}"))
        
        finally:
            # 리소스 정리
            sys.stdout = old_stdout
            self.running = False
            self.root.after(0, lambda: self.run_button.config(state=tk.NORMAL))
            self.root.after(0, lambda: self.stop_button.config(state=tk.DISABLED))
            self.root.after(0, lambda: self.status_var.set("준비"))
    
    def stop_scraping(self):
        self.running = False
        self.status_var.set("중지됨")
        print("스크래핑이 중지되었습니다.")
    
    def update_stats(self, data_count):
        self.stats_text.set(f"수집된 게시글: {data_count}개\n저장된 시트: 1개")
    
    def clear_log(self):
        self.log_text.delete(1.0, tk.END)
    
    def test_single_post(self):
        """단일 게시글 테스트 기능"""
        # 간단한 대화상자로 URL 입력
        from tkinter import simpledialog
        
        post_url = simpledialog.askstring("단일 게시글 테스트", "테스트할 게시글 URL을 입력하세요:")
        if not post_url:
            return
        
        try:
            print(f"단일 게시글 테스트 시작: {post_url}")
            
            # 로그 출력을 GUI로 리다이렉트
            old_stdout = sys.stdout
            sys.stdout = TextRedirector(self.log_text)
            
            try:
                post_data = self.scraper.scrape_post_details(post_url)
                if post_data:
                    result_msg = f"게시글 정보 수집 성공!\n\n"
                    result_msg += f"판매자: {post_data.get('seller', 'N/A')}\n"
                    result_msg += f"가격: {post_data.get('price', 'N/A')}\n"
                    result_msg += f"제품명: {post_data.get('product_name', 'N/A')}\n"
                    result_msg += f"URL: {post_data.get('url', 'N/A')}"
                    messagebox.showinfo("테스트 결과", result_msg)
                else:
                    messagebox.showwarning("테스트 결과", "게시글 정보를 수집할 수 없습니다.\n\n로그를 확인하여 자세한 정보를 확인하세요.")
            finally:
                sys.stdout = old_stdout
                
        except Exception as e:
            messagebox.showerror("오류", f"테스트 중 오류 발생: {e}")

# 메인 함수
if __name__ == "__main__":
    root = tk.Tk()
    app = WebScraperGUI(root)
    root.mainloop() 