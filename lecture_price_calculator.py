"""
강의 가격 책정 계산기
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from typing import List, Dict
from datetime import datetime
try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False

class LecturePriceCalculator:
    def __init__(self, root):
        self.root = root
        self.root.title("강의 가격 책정 계산기")
        self.root.geometry("900x750")
        self.root.configure(bg='#F5F7FA')
        
        # 타사 수강료 데이터 저장
        self.competitor_entries: List[Dict] = []
        
        self.create_widgets()
    
    def create_widgets(self):
        # 노트북 (탭) 생성
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('TNotebook', background='#F5F7FA')
        style.configure('TNotebook.Tab', padding=[20, 10], font=('맑은 고딕', 11))
        style.configure('TFrame', background='#F5F7FA')
        
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 탭 1: 기본 계산기
        tab1 = ttk.Frame(notebook)
        notebook.add(tab1, text="기본 계산")
        self.create_basic_tab(tab1)
        
        # 탭 2: 환급 커리큘럼
        tab2 = ttk.Frame(notebook)
        notebook.add(tab2, text="환급 커리큘럼")
        self.create_refund_tab(tab2)
        
        # 탭 3: 타사 수강료
        tab3 = ttk.Frame(notebook)
        notebook.add(tab3, text="타사 수강료")
        self.create_competitor_tab(tab3)
    
    def create_basic_tab(self, parent):
        """기본 계산 탭"""
        # 스크롤 가능한 프레임
        canvas = tk.Canvas(parent, bg='#F5F7FA', highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg='#F5F7FA')
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # 메인 프레임
        main_frame = tk.Frame(scrollable_frame, bg='#F5F7FA')
        main_frame.pack(fill='both', expand=True, padx=20, pady=20)
        
        # 제목
        title = tk.Label(main_frame, text="차시당 가격 계산기", 
                        font=('맑은 고딕', 18, 'bold'), bg='#F5F7FA', fg='#2C3E50')
        title.pack(pady=(0, 20))
        
        # 입력 프레임
        input_frame = tk.Frame(main_frame, bg='#FFFFFF', relief='flat')
        input_frame.pack(fill='x', pady=10)
        input_frame.config(highlightbackground='#D0D8E0', highlightthickness=2)
        
        # 정가 입력
        price_frame = tk.Frame(input_frame, bg='#FFFFFF')
        price_frame.pack(fill='x', padx=20, pady=12)
        
        tk.Label(price_frame, text="정가 (원):", font=('맑은 고딕', 12), 
                bg='#FFFFFF', width=15, anchor='w', fg='#2C3E50').pack(side='left')
        self.price_entry = tk.Entry(price_frame, font=('맑은 고딕', 12), width=20, relief='solid', bd=1)
        self.price_entry.pack(side='left', padx=10)
        
        # 차시 수 입력
        session_frame = tk.Frame(input_frame, bg='#FFFFFF')
        session_frame.pack(fill='x', padx=20, pady=12)
        
        tk.Label(session_frame, text="차시 수:", font=('맑은 고딕', 12), 
                bg='#FFFFFF', width=15, anchor='w', fg='#2C3E50').pack(side='left')
        self.session_entry = tk.Entry(session_frame, font=('맑은 고딕', 12), width=20, relief='solid', bd=1)
        self.session_entry.pack(side='left', padx=10)
        
        # 계산 버튼
        calc_btn = tk.Button(input_frame, text="계산하기", font=('맑은 고딕', 12),
                           bg='#3498DB', fg='white', relief='flat', bd=0, padx=20, pady=8,
                           command=self.calculate_price_per_session, cursor='hand2')
        calc_btn.pack(pady=15)
        
        # 결과 프레임
        result_frame = tk.Frame(main_frame, bg='#EBF2F7', relief='flat')
        result_frame.pack(fill='x', pady=10)
        result_frame.config(highlightbackground='#D0D8E0', highlightthickness=2)
        
        tk.Label(result_frame, text="📊 결과", font=('맑은 고딕', 16, 'bold'),
                bg='#EBF2F7', fg='#2C3E50').pack(pady=(10, 5))
        
        self.basic_result_label = tk.Label(result_frame, text="차시당 가격: - 원", 
                                          font=('맑은 고딕', 14),
                                          bg='#EBF2F7', fg='#2C3E50')
        self.basic_result_label.pack(pady=(5, 15))
    
    def create_refund_tab(self, parent):
        """환급 커리큘럼 탭"""
        # 스크롤 가능한 프레임
        canvas = tk.Canvas(parent, bg='#F5F7FA', highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg='#F5F7FA')
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # 메인 프레임
        main_frame = tk.Frame(scrollable_frame, bg='#F5F7FA')
        main_frame.pack(fill='both', expand=True, padx=20, pady=20)
        
        # 제목
        title = tk.Label(main_frame, text="환급 커리큘럼 수강료 계산기", 
                        font=('맑은 고딕', 18, 'bold'), bg='#F5F7FA', fg='#2C3E50')
        title.pack(pady=(0, 20))
        
        # 입력 프레임
        input_frame = tk.Frame(main_frame, bg='#FFFFFF', relief='flat')
        input_frame.pack(fill='x', pady=10)
        input_frame.config(highlightbackground='#D0D8E0', highlightthickness=2)
        
        # 차시 수 입력
        session_frame = tk.Frame(input_frame, bg='#FFFFFF')
        session_frame.pack(fill='x', padx=20, pady=12)
        
        tk.Label(session_frame, text="차시 수:", font=('맑은 고딕', 12), 
                bg='#FFFFFF', width=15, anchor='w', fg='#2C3E50').pack(side='left')
        self.refund_session_entry = tk.Entry(session_frame, font=('맑은 고딕', 12), width=20, relief='solid', bd=1)
        self.refund_session_entry.pack(side='left', padx=10)
        
        # 조정계수 입력
        coef_frame = tk.Frame(input_frame, bg='#FFFFFF')
        coef_frame.pack(fill='x', padx=20, pady=12)
        
        tk.Label(coef_frame, text="조정계수:", font=('맑은 고딕', 12), 
                bg='#FFFFFF', width=15, anchor='w', fg='#2C3E50').pack(side='left')
        self.coef_entry = tk.Entry(coef_frame, font=('맑은 고딕', 12), width=20, relief='solid', bd=1)
        self.coef_entry.insert(0, "1.0")
        self.coef_entry.pack(side='left', padx=10)
        
        # 계산 버튼
        calc_btn = tk.Button(input_frame, text="계산하기", font=('맑은 고딕', 12),
                           bg='#3498DB', fg='white', relief='flat', bd=0, padx=20, pady=8,
                           command=self.calculate_refund, cursor='hand2')
        calc_btn.pack(pady=15)
        
        # 결과 프레임
        result_frame = tk.Frame(main_frame, bg='#EBF2F7', relief='flat')
        result_frame.pack(fill='x', pady=10)
        result_frame.config(highlightbackground='#D0D8E0', highlightthickness=2)
        
        tk.Label(result_frame, text="💰 결과", font=('맑은 고딕', 16, 'bold'),
                bg='#EBF2F7', fg='#2C3E50').pack(pady=(10, 5))
        
        self.standard_refund_label = tk.Label(result_frame, text="표준환급가: - 원", 
                                             font=('맑은 고딕', 11),
                                             bg='#EBF2F7', fg='#2C3E50')
        self.standard_refund_label.pack(pady=5)
        
        self.large_refund_label = tk.Label(result_frame, text="대기업 환급가 (40%): - 원", 
                                          font=('맑은 고딕', 11),
                                          bg='#EBF2F7', fg='#2C3E50')
        self.large_refund_label.pack(pady=5)
        
        self.medium_refund_label = tk.Label(result_frame, text="중소기업 환급가 (80%): - 원", 
                                           font=('맑은 고딕', 11),
                                           bg='#EBF2F7', fg='#2C3E50')
        self.medium_refund_label.pack(pady=5)
        
        self.priority_refund_label = tk.Label(result_frame, text="우선지원기업 환급가 (90%): - 원", 
                                             font=('맑은 고딕', 11),
                                             bg='#EBF2F7', fg='#2C3E50')
        self.priority_refund_label.pack(pady=(5, 15))
    
    def create_competitor_tab(self, parent):
        """타사 수강료 탭"""
        # 스크롤 가능한 프레임
        canvas = tk.Canvas(parent, bg='#F5F7FA', highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        self.competitor_scrollable_frame = tk.Frame(canvas, bg='#F5F7FA')
        
        self.competitor_scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=self.competitor_scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # 메인 프레임
        main_frame = tk.Frame(self.competitor_scrollable_frame, bg='#F5F7FA')
        main_frame.pack(fill='both', expand=True, padx=20, pady=20)
        
        # 제목
        title = tk.Label(main_frame, text="타사 수강료 계산기", 
                        font=('맑은 고딕', 18, 'bold'), bg='#F5F7FA', fg='#2C3E50')
        title.pack(pady=(0, 20))
        
        # 자사 학습 시간 입력
        our_time_frame = tk.Frame(main_frame, bg='#EBF2F7', relief='flat')
        our_time_frame.pack(fill='x', pady=10)
        our_time_frame.config(highlightbackground='#D0D8E0', highlightthickness=2)
        
        tk.Label(our_time_frame, text="자사 학습 시간 (시간)", 
                font=('맑은 고딕', 12, 'bold'), bg='#EBF2F7', fg='#2C3E50').pack(pady=(10, 5))
        
        time_input_frame = tk.Frame(our_time_frame, bg='#EBF2F7')
        time_input_frame.pack(pady=(0, 10))
        
        self.our_time_entry = tk.Entry(time_input_frame, font=('맑은 고딕', 12), width=15, relief='solid', bd=1)
        self.our_time_entry.pack(side='left', padx=10)
        tk.Label(time_input_frame, text="시간", font=('맑은 고딕', 11), 
                bg='#EBF2F7', fg='#2C3E50').pack(side='left')
        
        # 타사 정보 입력 영역
        self.competitor_input_frame = tk.Frame(main_frame, bg='#F5F7FA')
        self.competitor_input_frame.pack(fill='both', expand=True, pady=10)
        
        # 추가 버튼
        btn_frame = tk.Frame(main_frame, bg='#F5F7FA')
        btn_frame.pack(fill='x', pady=10)
        
        add_btn = tk.Button(btn_frame, text="타사 추가", font=('맑은 고딕', 11),
                          bg='#95A5A6', fg='white', relief='flat', bd=0, padx=15, pady=6,
                          command=self.add_competitor, cursor='hand2')
        add_btn.pack(side='left', padx=5)
        
        calc_btn = tk.Button(btn_frame, text="계산하기", font=('맑은 고딕', 11),
                           bg='#3498DB', fg='white', relief='flat', bd=0, padx=15, pady=6,
                           command=self.calculate_competitors, cursor='hand2')
        calc_btn.pack(side='left', padx=5)
        
        export_btn = tk.Button(btn_frame, text="엑셀 다운로드", font=('맑은 고딕', 11),
                             bg='#27AE60', fg='white', relief='flat', bd=0, padx=15, pady=6,
                             command=self.export_to_excel, cursor='hand2')
        export_btn.pack(side='left', padx=5)
        
        # 결과 프레임
        self.competitor_result_frame = tk.Frame(main_frame, bg='#EBF2F7', relief='flat')
        self.competitor_result_frame.pack(fill='both', expand=True, pady=10)
        self.competitor_result_frame.config(highlightbackground='#D0D8E0', highlightthickness=2)
        
        tk.Label(self.competitor_result_frame, text="📊 결과", 
                font=('맑은 고딕', 16, 'bold'),
                bg='#EBF2F7', fg='#2C3E50').pack(pady=(10, 5))
        
        # 첫 번째 타사 추가
        self.add_competitor()
    
    def add_competitor(self):
        """타사 정보 입력 필드 추가"""
        if len(self.competitor_entries) >= 10:
            messagebox.showwarning("경고", "최대 10개까지만 추가할 수 있습니다")
            return
        
        index = len(self.competitor_entries)
        
        # 타사 정보 프레임
        comp_frame = tk.Frame(self.competitor_input_frame, bg='#FFFFFF', relief='flat')
        comp_frame.pack(fill='x', pady=5)
        comp_frame.config(highlightbackground='#D0D8E0', highlightthickness=2)
        
        # 헤더
        header_frame = tk.Frame(comp_frame, bg='#EBF2F7')
        header_frame.pack(fill='x')
        
        tk.Label(header_frame, text=f"타사 {index + 1}", 
                font=('맑은 고딕', 12, 'bold'), bg='#EBF2F7', fg='#2C3E50').pack(side='left', padx=10, pady=5)
        
        if index > 0:  # 첫 번째는 삭제 불가
            delete_btn = tk.Button(header_frame, text="X", font=('맑은 고딕', 9),
                                  bg='#95A5A6', fg='white', bd=0, relief='flat', padx=5, pady=2,
                                  command=lambda: self.remove_competitor(index), cursor='hand2')
            delete_btn.pack(side='right', padx=10)
        
        # 입력 필드들
        fields_frame = tk.Frame(comp_frame, bg='#FFFFFF')
        fields_frame.pack(fill='x', padx=10, pady=10)
        
        # 타사 강의명 (선택)
        name_frame = tk.Frame(fields_frame, bg='#FFFFFF')
        name_frame.pack(fill='x', pady=3)
        tk.Label(name_frame, text="강의명 (선택):", font=('맑은 고딕', 11), 
                bg='#FFFFFF', width=12, anchor='w', fg='#2C3E50').pack(side='left')
        course_name_entry = tk.Entry(name_frame, font=('맑은 고딕', 11), width=30, relief='solid', bd=1)
        course_name_entry.pack(side='left', padx=5)
        
        # 타사 학습 시간 (시간과 분)
        time_frame = tk.Frame(fields_frame, bg='#FFFFFF')
        time_frame.pack(fill='x', pady=3)
        tk.Label(time_frame, text="학습 시간:", font=('맑은 고딕', 11), 
                bg='#FFFFFF', width=12, anchor='w', fg='#2C3E50').pack(side='left')
        hour_entry = tk.Entry(time_frame, font=('맑은 고딕', 11), width=10, relief='solid', bd=1)
        hour_entry.pack(side='left', padx=5)
        tk.Label(time_frame, text="시간", font=('맑은 고딕', 10), bg='#FFFFFF').pack(side='left')
        minute_entry = tk.Entry(time_frame, font=('맑은 고딕', 11), width=10, relief='solid', bd=1)
        minute_entry.pack(side='left', padx=5)
        tk.Label(time_frame, text="분", font=('맑은 고딕', 10), bg='#FFFFFF').pack(side='left')
        
        # 타사 정가
        price_frame = tk.Frame(fields_frame, bg='#FFFFFF')
        price_frame.pack(fill='x', pady=3)
        tk.Label(price_frame, text="정가:", font=('맑은 고딕', 11), 
                bg='#FFFFFF', width=12, anchor='w', fg='#2C3E50').pack(side='left')
        price_entry = tk.Entry(price_frame, font=('맑은 고딕', 11), width=15, relief='solid', bd=1)
        price_entry.pack(side='left', padx=5)
        tk.Label(price_frame, text="원", font=('맑은 고딕', 10), bg='#FFFFFF').pack(side='left')
        
        # 타사 할인가
        discount_frame = tk.Frame(fields_frame, bg='#FFFFFF')
        discount_frame.pack(fill='x', pady=3)
        tk.Label(discount_frame, text="할인가:", font=('맑은 고딕', 11), 
                bg='#FFFFFF', width=12, anchor='w', fg='#2C3E50').pack(side='left')
        discount_entry = tk.Entry(discount_frame, font=('맑은 고딕', 11), width=15, relief='solid', bd=1)
        discount_entry.pack(side='left', padx=5)
        tk.Label(discount_frame, text="원", font=('맑은 고딕', 10), bg='#FFFFFF').pack(side='left')
        
        # 결과 레이블들
        result_labels_frame = tk.Frame(comp_frame, bg='#F8FAFB')
        result_labels_frame.pack(fill='x', padx=10, pady=10)
        
        minutes_label = tk.Label(result_labels_frame, text="분 환산: - 분", 
                                font=('맑은 고딕', 10), bg='#F8FAFB', anchor='w', fg='#2C3E50')
        minutes_label.pack(fill='x', pady=2)
        
        discount_rate_label = tk.Label(result_labels_frame, text="할인율: - %", 
                                      font=('맑은 고딕', 10), bg='#F8FAFB', anchor='w', fg='#2C3E50')
        discount_rate_label.pack(fill='x', pady=2)
        
        our_price_label = tk.Label(result_labels_frame, text="자사 정가: - 원", 
                                  font=('맑은 고딕', 10), bg='#F8FAFB', anchor='w', fg='#2C3E50')
        our_price_label.pack(fill='x', pady=2)
        
        our_fee_label = tk.Label(result_labels_frame, text="자사 수강료: - 원", 
                                font=('맑은 고딕', 11), bg='#F8FAFB', fg='#3498DB', anchor='w')
        our_fee_label.pack(fill='x', pady=2)
        
        # 데이터 저장
        entry_data = {
            'frame': comp_frame,
            'course_name_entry': course_name_entry,
            'hour_entry': hour_entry,
            'minute_entry': minute_entry,
            'price_entry': price_entry,
            'discount_entry': discount_entry,
            'minutes_label': minutes_label,
            'discount_rate_label': discount_rate_label,
            'our_price_label': our_price_label,
            'our_fee_label': our_fee_label,
            'index': index
        }
        
        self.competitor_entries.append(entry_data)
    
    def remove_competitor(self, index):
        """타사 정보 삭제"""
        for i, entry_data in enumerate(self.competitor_entries):
            if entry_data['index'] == index:
                entry_data['frame'].destroy()
                self.competitor_entries.pop(i)
                break
        
        # 인덱스 재정렬
        for i, entry_data in enumerate(self.competitor_entries):
            entry_data['index'] = i
    
    def calculate_price_per_session(self):
        """차시당 가격 계산"""
        try:
            price = float(self.price_entry.get().replace(',', ''))
            sessions = float(self.session_entry.get())
            
            if sessions == 0:
                messagebox.showerror("오류", "차시 수는 0이 될 수 없습니다")
                return
            
            price_per_session = price / sessions
            self.basic_result_label.config(
                text=f"차시당 가격: {price_per_session:,.0f} 원"
            )
            
        except ValueError:
            messagebox.showerror("오류", "올바른 숫자를 입력해주세요")
    
    def calculate_refund(self):
        """환급 커리큘럼 계산"""
        try:
            sessions = float(self.refund_session_entry.get())
            coef = float(self.coef_entry.get())
            
            # 표준환급가
            standard_refund = sessions * 2970
            
            # 각 기업 유형별 환급가
            large_company = standard_refund * coef * 0.4
            medium_company = standard_refund * coef * 0.8
            priority_company = standard_refund * coef * 0.9
            
            self.standard_refund_label.config(
                text=f"표준환급가: {standard_refund:,.0f} 원"
            )
            self.large_refund_label.config(
                text=f"대기업 환급가 (40%): {large_company:,.0f} 원"
            )
            self.medium_refund_label.config(
                text=f"중소기업 환급가 (80%): {medium_company:,.0f} 원"
            )
            self.priority_refund_label.config(
                text=f"우선지원기업 환급가 (90%): {priority_company:,.0f} 원"
            )
            
        except ValueError:
            messagebox.showerror("오류", "올바른 숫자를 입력해주세요")
    
    def calculate_competitors(self):
        """타사 수강료 계산"""
        try:
            our_time = float(self.our_time_entry.get())
            
            total_minutes = 0
            total_discount_rate = 0
            total_our_price = 0
            total_our_fee = 0
            valid_count = 0
            
            for entry_data in self.competitor_entries:
                try:
                    # 입력값 가져오기
                    comp_hours = float(entry_data['hour_entry'].get())
                    comp_minutes_input = float(entry_data['minute_entry'].get())
                    comp_price = float(entry_data['price_entry'].get().replace(',', ''))
                    comp_discount = float(entry_data['discount_entry'].get().replace(',', ''))
                    
                    # 분 계산
                    minutes = comp_hours * 60 + comp_minutes_input
                    
                    # 할인율 계산
                    if comp_price == 0:
                        discount_rate = 0
                    else:
                        discount_rate = ((comp_price - comp_discount) / comp_price) * 100
                    
                    # 자사 정가 계산
                    if minutes == 0:
                        our_price = 0
                    else:
                        our_price = (comp_price / minutes) * 60 * our_time
                    
                    # 자사 수강료 계산
                    our_fee = our_price * (discount_rate / 100)
                    
                    # 결과 표시
                    entry_data['minutes_label'].config(text=f"분 환산: {minutes:,.0f} 분 ⏱")
                    entry_data['discount_rate_label'].config(text=f"할인율: {round(discount_rate)} % 💸")
                    entry_data['our_price_label'].config(text=f"자사 정가: {our_price:,.0f} 원 💰")
                    entry_data['our_fee_label'].config(text=f"자사 수강료: {our_fee:,.0f} 원 ✨")
                    
                    # 합계 계산
                    total_minutes += minutes
                    total_discount_rate += discount_rate
                    total_our_price += our_price
                    total_our_fee += our_fee
                    valid_count += 1
                    
                except ValueError:
                    # 빈 필드는 무시
                    entry_data['minutes_label'].config(text="분 환산: - 분")
                    entry_data['discount_rate_label'].config(text="할인율: - %")
                    entry_data['our_price_label'].config(text="자사 정가: - 원")
                    entry_data['our_fee_label'].config(text="자사 수강료: - 원")
            
            # 평균 계산 및 표시
            if valid_count > 0:
                avg_minutes = total_minutes / valid_count
                avg_discount_rate = total_discount_rate / valid_count
                avg_our_price = total_our_price / valid_count
                avg_our_fee = total_our_fee / valid_count
                
                # 기존 평균 레이블 삭제
                for widget in self.competitor_result_frame.winfo_children():
                    if widget.winfo_class() == 'Label' and '평균' in widget.cget('text'):
                        widget.destroy()
                
                # 새 평균 레이블 추가
                tk.Label(self.competitor_result_frame, 
                        text=f"평균 분 환산: {avg_minutes:,.0f} 분",
                        font=('맑은 고딕', 12), bg='#EBF2F7', fg='#2C3E50').pack(pady=3)
                
                tk.Label(self.competitor_result_frame, 
                        text=f"평균 할인율: {round(avg_discount_rate)} %",
                        font=('맑은 고딕', 12), bg='#EBF2F7', fg='#2C3E50').pack(pady=3)
                
                tk.Label(self.competitor_result_frame, 
                        text=f"평균 자사 정가: {avg_our_price:,.0f} 원",
                        font=('맑은 고딕', 12), bg='#EBF2F7', fg='#2C3E50').pack(pady=3)
                
                tk.Label(self.competitor_result_frame, 
                        text=f"평균 자사 수강료: {avg_our_fee:,.0f} 원",
                        font=('맑은 고딕', 12), bg='#EBF2F7', fg='#3498DB').pack(pady=(3, 10))
            
        except ValueError:
            messagebox.showwarning("경고", "자사 학습 시간을 올바르게 입력해주세요")
    
    def export_to_excel(self):
        """타사 수강료 계산 결과를 엑셀로 내보내기"""
        if not EXCEL_AVAILABLE:
            messagebox.showerror("오류", "openpyxl 라이브러리가 설치되지 않았습니다.\n\n터미널에서 다음 명령어를 실행하세요:\npip install openpyxl")
            return
        
        # 데이터 수집
        data_rows = []
        
        # 평균 계산을 위한 변수
        sum_minutes = 0
        sum_price = 0
        sum_discount_price = 0
        sum_discount_rate = 0
        sum_our_price = 0
        sum_our_fee = 0
        count_all = 0
        count_with_discount = 0
        
        for idx, entry_data in enumerate(self.competitor_entries):
            try:
                # 입력값 가져오기
                course_name = entry_data['course_name_entry'].get().strip()
                if not course_name:
                    course_name = f"타사 {idx + 1}"
                
                comp_hours = float(entry_data['hour_entry'].get())
                comp_minutes_input = float(entry_data['minute_entry'].get())
                comp_price = float(entry_data['price_entry'].get().replace(',', ''))
                comp_discount = float(entry_data['discount_entry'].get().replace(',', ''))
                
                # 계산
                minutes = comp_hours * 60 + comp_minutes_input
                
                our_time = float(self.our_time_entry.get())
                if minutes == 0:
                    our_price = 0
                else:
                    our_price = (comp_price / minutes) * 60 * our_time
                
                # 할인이 없는 경우 체크 (정가 = 할인가)
                has_discount = (comp_price != comp_discount)
                
                if has_discount:
                    if comp_price == 0:
                        discount_rate = 0
                    else:
                        discount_rate = ((comp_price - comp_discount) / comp_price) * 100
                    our_fee = our_price * (discount_rate / 100)
                    
                    # 데이터 행 추가 (할인 있음)
                    data_rows.append([
                        idx + 1,  # No.
                        course_name,  # 강의명
                        minutes,  # 시간(분) - 숫자로 저장
                        comp_price,  # 정가 - 숫자로 저장
                        comp_discount,  # 할인가 - 숫자로 저장
                        round(discount_rate),  # 정가 할인율 - 반올림하여 저장
                        our_price,  # 자사 정가 - 숫자로 저장
                        our_fee  # 자사 수강료(정가 할인) - 숫자로 저장
                    ])
                    
                    # 평균 계산용
                    sum_minutes += minutes
                    sum_price += comp_price
                    sum_discount_price += comp_discount
                    sum_discount_rate += discount_rate
                    sum_our_price += our_price
                    sum_our_fee += our_fee
                    count_with_discount += 1
                    count_all += 1
                else:
                    # 데이터 행 추가 (할인 없음)
                    data_rows.append([
                        idx + 1,  # No.
                        course_name,  # 강의명
                        minutes,  # 시간(분) - 숫자로 저장
                        comp_price,  # 정가 - 숫자로 저장
                        "-",  # 할인가
                        "-",  # 정가 할인율
                        our_price,  # 자사 정가 - 숫자로 저장
                        "-"  # 자사 수강료(정가 할인)
                    ])
                    
                    # 평균 계산용 (할인 제외 항목만)
                    sum_minutes += minutes
                    sum_price += comp_price
                    sum_our_price += our_price
                    count_all += 1
                
            except ValueError:
                # 빈 필드는 무시
                continue
        
        if not data_rows:
            messagebox.showwarning("경고", "저장할 데이터가 없습니다.\n먼저 계산을 수행해주세요.")
            return
        
        # 파일 저장 대화상자
        default_filename = f"타사수강료_비교_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=default_filename
        )
        
        if not file_path:
            return
        
        try:
            # 엑셀 워크북 생성
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "타사 수강료 비교"
            
            # 헤더 설정
            headers = ["No.", "강의명", "시간(분)", "정가", "할인가", "정가 할인율", "자사 정가", "자사 수강료(정가 할인)"]
            ws.append(headers)
            
            # 헤더 스타일 적용
            header_fill = PatternFill(start_color="3498DB", end_color="3498DB", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF", size=12)
            
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_num)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            
            # 데이터 입력
            for row_data in data_rows:
                ws.append(row_data)
            
            # 평균 행 추가
            if count_all > 0:
                avg_row = [
                    "",  # No. (빈칸)
                    "평균",  # 강의명 칸에 "평균"
                    sum_minutes / count_all,  # 평균 시간(분)
                    sum_price / count_all,  # 평균 정가
                    sum_discount_price / count_with_discount if count_with_discount > 0 else "-",  # 평균 할인가
                    round(sum_discount_rate / count_with_discount) if count_with_discount > 0 else "-",  # 평균 할인율 (반올림)
                    sum_our_price / count_all,  # 평균 자사 정가
                    sum_our_fee / count_with_discount if count_with_discount > 0 else "-"  # 평균 자사 수강료
                ]
                ws.append(avg_row)
                
                # 평균 행 스타일 적용
                avg_row_num = ws.max_row
                avg_fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
                avg_font = Font(bold=True, size=11)
                
                for col_num in range(1, len(headers) + 1):
                    cell = ws.cell(row=avg_row_num, column=col_num)
                    cell.fill = avg_fill
                    cell.font = avg_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            
            # 열 너비 자동 조정
            column_widths = [8, 25, 12, 15, 15, 15, 15, 20]
            for i, width in enumerate(column_widths, 1):
                ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width
            
            # 데이터 셀 스타일 및 포맷 적용
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=len(headers)):
                for col_idx, cell in enumerate(row, 1):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    
                    # 숫자 포맷 적용 (No.와 강의명 제외)
                    if col_idx == 3 and isinstance(cell.value, (int, float)):
                        # 시간(분)
                        cell.number_format = '#,##0'
                    elif col_idx in [4, 5, 7, 8] and isinstance(cell.value, (int, float)):
                        # 정가, 할인가, 자사 정가, 자사 수강료
                        cell.number_format = '#,##0'
                    elif col_idx == 6 and isinstance(cell.value, (int, float)):
                        # 정가 할인율
                        cell.number_format = '0"%"'
            
            # 파일 저장
            wb.save(file_path)
            messagebox.showinfo("성공", f"엑셀 파일이 저장되었습니다.\n\n{file_path}")
            
        except Exception as e:
            messagebox.showerror("오류", f"파일 저장 중 오류가 발생했습니다:\n{str(e)}")

def main():
    root = tk.Tk()
    app = LecturePriceCalculator(root)
    root.mainloop()

if __name__ == "__main__":
    main()
