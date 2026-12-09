import os
import re
import socket
import subprocess
import time
import ctypes
import threading
from dotenv import load_dotenv
import pyautogui
import pyperclip
import pandas as pd
import pypdf
import customtkinter as ctk
from tkinter import filedialog, messagebox
from openai import OpenAI

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import StaleElementReferenceException

# 🎯 Windows DPI 스케일링 보정 (CustomTkinter 및 PyAutoGUI 좌표 정합성 유지)
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

load_dotenv()
client = OpenAI()

SHEET_URL = "https://docs.google.com/spreadsheets/d/1Cewofh1RBR1zqznDonA1ADjiw4SLosV7JGIpPH916V0/edit?gid=0#gid=0"
TARGET_BUY_URL = "https://valeo.determine.com/t/ui/md/home"

# 🎯 크롬 원격 디버깅 설정
CHROME_PATHS = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
]
PROFILE_DIR = r"C:\ChromeProfile_Automation_v4"
DEBUG_PORT = 9222

# 🎯 코드 → (Invoicing Company, Cost Center) 매핑 테이블
CODE_MAP = {
    "ANY1": ("KJ03", "OO2144"),
    "OO2144": ("KJ03", "OO2144"),
    "YQ1060": ("KJ03", "YQ1060"),
    "OO1063": ("KJ03", "OO1063"),
    "OO1090": ("KJ03", "OO1090"),
    "ANS1": ("T58", "OM1060"),
    "OM1060": ("T58", "OM1060"),
    "KYO1": ("A13", "OJ1060"),
    "OJ1060": ("A13", "OJ1060"),
    "SEO1": ("KJ03", "OO1063"),
    "SEO3": ("KJ03", "YQ1060"),
}


# -------------------------------------------------------------------------
# 0. 디버깅 크롬 실행 및 연결 헬퍼 함수
# -------------------------------------------------------------------------
def find_chrome_executable() -> str:
    for path in CHROME_PATHS:
        if os.path.exists(path):
            return path
    raise FileNotFoundError("Chrome 실행 파일(chrome.exe)을 찾을 수 없습니다. CHROME_PATHS를 확인해주세요.")


def is_debug_chrome_running(port: int = DEBUG_PORT) -> bool:
    """디버깅 포트가 열려 있는지(크롬이 켜져 있는지) 확인"""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.3)
        return s.connect_ex(("127.0.0.1", port)) == 0


def launch_debug_chrome():
    """디버깅 포트를 열어 크롬 실행 (이미 켜져 있으면 중복 실행 방지)"""
    if is_debug_chrome_running():
        return False

    chrome_exe = find_chrome_executable()
    os.makedirs(PROFILE_DIR, exist_ok=True)

    subprocess.Popen([
        chrome_exe,
        f"--remote-debugging-port={DEBUG_PORT}",
        f"--user-data-dir={PROFILE_DIR}",
        "--no-first-run",
        "--no-default-browser-check",
        TARGET_BUY_URL,
    ])
    return True


def get_attached_driver():
    """이미 실행 중인 디버깅 크롬에 Selenium 연결"""
    options = Options()
    options.add_experimental_option("debuggerAddress", f"127.0.0.1:{DEBUG_PORT}")
    return webdriver.Chrome(options=options)


def resolve_company_and_cc(file_name: str, invoice_text: str, tsv_data: str, user_keyword: str = None):
    """🚨 계급(우선순위) 기반 철벽 매칭 시스템"""
    if user_keyword:
        kw = user_keyword.upper()
        for code, (comp, cc) in CODE_MAP.items():
            if code in kw:
                return comp, cc

    for code, (comp, cc) in CODE_MAP.items():
        if code in tsv_data.upper():
            return comp, cc

    for code, (comp, cc) in CODE_MAP.items():
        if code in file_name.upper():
            return comp, cc

    for code, (comp, cc) in CODE_MAP.items():
        if code in invoice_text.upper():
            return comp, cc
    return None, None


# -------------------------------------------------------------------------
# 1. 파일(PDF / Excel) 텍스트 데이터 파싱 함수 (로컬 파일 경로 기반)
# -------------------------------------------------------------------------
def extract_text_from_path(file_path: str) -> str:
    ext = os.path.splitext(file_path)[1].lower().lstrip('.')
    extracted_text = ""

    if ext == 'pdf':
        reader = pypdf.PdfReader(file_path)
        for page in reader.pages:
            text = page.extract_text()
            if text:
                extracted_text += text + "\n"

    elif ext in ['xlsx', 'xls']:
        excel_data = pd.read_excel(file_path, sheet_name=None)
        for sheet_name, df in excel_data.items():
            extracted_text += f"\n--- Sheet: {sheet_name} ---\n"
            extracted_text += df.to_string(index=False) + "\n"

    return extracted_text.strip()


# -------------------------------------------------------------------------
# 2. AI 분석 함수 (Invoicing Company 오염 철벽 정제)
# -------------------------------------------------------------------------
def analyze_invoice_by_price(invoice_text: str, sheet_url: str, user_keyword: str = None, file_name: str = ""):
    sheet_id = sheet_url.split('/d/')[1].split('/')[0]
    gid = sheet_url.split('gid=')[1].split('#')[0] if 'gid=' in sheet_url else '0'
    export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"

    df = pd.read_csv(export_url)
    sheet_csv_text = df.to_csv(index=False, sep='^')

    prompt = f"""
너는 구매 포털 데이터 등록 자동화 매니저야.
아래 지시사항을 '절대적'으로 준수해.

[구글 시트 템플릿 DB]:
{sheet_csv_text}

[업로드된 파일 이름]:
{file_name}

[읽어온 파일 본문 내용]:
{invoice_text}

[타겟 매칭 키워드]:
{user_keyword if user_keyword else "없음"}

[지시사항]
1. 🎯 **[본문 내 전체 항목 코드 식별 - 단일 아님, 전체 스캔]**:
  - 견적서의 '파일명'과 본문의 '청구 내역(품목명, Description 등)' 부분만 집중적으로 스캔해서 등장하는 모든 사이트/품목 코드를 빠짐없이 리스트업해.
  - 🚨 [주소지 배제 강력 규칙]: 'Invoice Address', '청구지 주소', '사업장 주소' 등 주소란에 기재된 지역명은 단순 본사/청구 담당지일 뿐이므로 절대 코드 매칭 대상으로 삼지 마. (예: 주소지가 경주라도 청구 품목/파일명이 안산이면 안산(ANS1)만 추출해).
  - 🚨 코드가 여러 개면(SEO1, SEO3처럼) **각각을 완전히 독립적인 개별 항목으로 취급**해. 하나로 합치거나 대표 코드 하나만 고르지 마.
  - 파일명이나 본문에 한글 지역명/공급사명이 있다면 템플릿의 영문 코드로 스마트하게 매칭해.
     (예: '안산' ➔ 'ANS1', '경주' ➔ 'KYO1', '광명' ➔ 'SEO1/3 등)

2. 🎯 **[코드별 템플릿 행 매칭 (문자열 완전 동일성 강제)]**:
- 1번에서 확정된 코드 **하나하나에 대해** [구글 시트 템플릿 DB]에서 글자 하나까지 100% 동일한 코드가 포함된 행을 찾아.
  - 🚨🚨 **[접두사 유사 = 다른 코드]**: "SEO1"과 "SEO3"처럼 앞부분이 같아도 끝자리가 다르면 완전히 별개의 코드다. 절대 서로의 대체나 중복으로 착각해서 하나를 빼먹거나 합치지 마.
  - 🚨🚨 **[동일 코드라도 Short description 포맷이 다르면 별개 항목 — 절대 함께 매칭 금지]**:
    - 같은 코드(예: ANS1)를 포함하더라도, Short description의 **괄호 구성 형태**가 다르면 서로 완전히 다른 항목이다. 
    - 예시: "ANAM IT support service fee (ANS1)"는 괄호 안에 코드만 단독으로 들어있는 **표준 포맷**이고, "ANAM IT support service fee(출장비)-ANS1"는 괄호 안에 "출장비"(다른 단어)가 들어가고 그 뒤에 "-ANS1"이 붙은 **변형/추가 항목**이다. 이 둘은 코드 문자열이 겹치더라도 서로 다른 항목이므로 절대 함께 추출하지 마.
    - 판단 기준: Short description에서 코드가 **괄호 안에 단독으로("(코드)")** 들어있는 표준 포맷 행만 매칭 대상으로 삼아라. 코드 앞뒤에 "출장비", "택배비", 기타 한글/영문 수식어가 붙어 코드가 변형된 형태로 등장하는 행은, [타겟 매칭 키워드]나 견적서 본문이 그 변형 항목을 명시적으로 요구하지 않는 한 **절대 매칭하지 마라.**
  - 🚨 **[연속 행 묶음]**: 특정 코드 하나가 DB에서 빈 줄 없이 연달아 중복되어 있다면(완전히 동일한 코드이고, 완전히 동일한 Short description 포맷일 때만) 그 연속 블록 전체를 그 코드의 결과로 추출해.
  - 판단 순서: ① 코드별로 완전 일치 행 탐색 → ② Short description 포맷이 표준 단독 괄호 형태인지 확인(변형 항목이면 제외) → ③ 남은 행들 중에서만 연속 중복 여부 확인. 코드 간에 절대 섞지 마.

3. 🚨 **[Cost Center — DB 원본 값 절대 유지, 그룹 기본값으로 덮어쓰기 금지]**:
- 각 코드로 찾은 템플릿 행의 **Cost Center 값은 해당 행에 원래 적혀있던 DB 원본 값을 그대로 사용**해. 
  - 아래 그룹 매핑은 오직 **Invoicing Company를 결정할 때만** 사용하고, Cost Center 컬럼 자체를 그룹 기본값으로 바꿔치기하지 마:
    - 코드(ANY1, H77, OO2144, YQ1060, OO1063, OO1090 등)가 속한 행 👉 Invoicing Company: **KJ03** / Cost Center는 그 행의 DB 원본값 그대로(OO1063이면 OO1063, YQ1060이면 YQ1060 등 각자 다르게 유지)
    - 코드(ANS1, OM1060) 👉 Invoicing Company: **T58** / Cost Center는 DB 원본값 유지
    - 코드(KYO1, OJ1060) 👉 Invoicing Company: **A13** / Cost Center는 DB 원본값 유지
  - 🚨 즉 같은 Invoicing Company 그룹 안에서도, 코드마다 Cost Center가 다를 수 있다는 걸 명심해. 절대 한 그룹이라고 해서 모든 행에 동일한 CC를 강제하지 마.

4. 🎯 **[다중 항목 결과 병합 - 한 줄이 아니라 코드 개수만큼의 줄]**:
- 1번에서 식별된 코드가 N개라면, 최종 데이터는 **N개의 행**으로 구성해. (SEO1, SEO3 두 개면 데이터 2줄)
  - 각 행은 자신이 매칭된 템플릿 행의 모든 컬럼 값(Short description, Technology, Supplier, Unit price, Cost Center 등)을 그대로 반영해야 해.
  - 🚨 **단 하나의 예외로 'Unit price' 컬럼은 템플릿의 기존 금액을 절대 무시하고 무조건 방금 본문에서 추출한 실제 공급가액(예: 238596)으로 덮어써서(수정해서) 출력해!**
  - 모든 코드의 Invoicing Company가 동일한 그룹으로 판정되면 헤더의 Invoicing Company는 한 번만 표기하고, 데이터 행들만 아래에 쭉 나열해.
  - 🚨 **[내부 검증용, 출력 절대 금지]**: 추출한 모든 템플릿 행의 'Unit price' 합계가 견적서 본문에 적힌 전체 항목의 공급가액 합계(VAT 제외)와 일치하는지 **너 스스로 속으로만 계산해서 확인**해. 이 검증 과정, 계산 결과, 합계 숫자는 **최종 답변에 절대 텍스트로 출력하지 마.** 오직 6번 출력 형식에 정의된 줄들만 출력해.

5. 🚨 **[포맷 무결성 철벽 방어]**:
- 템플릿 DB의 컬럼 구분자는 `^` 기호야.
  - 출력할 때 띄어쓰기(스페이스)나 탭을 임의로 쓰지 말고 원본 그대로 `^` 기호로 26개 칸을 유지해. 빈 칸도 `^^`처럼 기호를 유지해.

6. ⚠️ **[출력 형식 규칙 - 이 형식 외 그 어떤 텍스트도 절대 출력 금지]**:
- 첫 번째 줄: Invoicing Company (A13, T58, KJ03) — 그룹이 같으면 한 번만
  - 두 번째 줄: 26개 컬럼 헤더(1행) ➔ 반드시 `^` 기호로 연결
  - 세 번째 줄부터: 코드별 데이터 행 ➔ 각 행 반드시 `^` 기호로 연결, 코드 개수만큼 줄 생성 (각 행의 Cost Center는 DB 원본값 그대로 개별 반영)
  - 🚨🚨 **[절대 출력 금지 목록]**: 아래와 같은 문구/텍스트는 어떤 형태로든 절대 출력하지 마.
    - "Unit price 합계", "합계: OOO KRW" 등 금액 합산 결과
    - "반영 완료!", "매칭 완료!", "확인 완료!" 등 작업 완료 알림 문구
    - "템플릿 분석 완료", "검토 중..." 등 진행 상태 멘트
    - 그 외 위 4개 줄(Invoicing Company / 헤더 / 데이터 행들) 이외의 모든 부연 설명, 인사말, 마무리 멘트
  - 위 4개 항목(Invoicing Company, 헤더, 데이터 행)을 제외한 어떤 줄도 답변에 포함되면 안 돼. 검증은 네 머릿속에서만 하고, 결과 텍스트에는 절대 드러내지 마.
"""

    response = client.chat.completions.create(
        model="gpt-4.1-mini",
        messages=[{"role": "user", "content": prompt}],
        temperature=0.0,
    )

    raw_result = response.choices[0].message.content
    clean_text = re.sub(r'```tsv\n|```[a-zA-Z]*\n|```|"""', '', raw_result).strip('\r\n')

    lines = clean_text.split('\n')
    header_idx = next((i for i, line in enumerate(lines) if line.strip().startswith('Purchase item')), None)

    if header_idx is None:
        tsv_data = clean_text.replace('^', '\t')
    else:
        tsv_data = '\n'.join(lines[header_idx:]).replace('^', '\t')

    inv_company, cost_center = resolve_company_and_cc(file_name, invoice_text, tsv_data, user_keyword)
    return tsv_data, inv_company, cost_center


# -------------------------------------------------------------------------
# 3. CustomTkinter 데스크톱 GUI 애플리케이션
# -------------------------------------------------------------------------
ctk.set_appearance_mode("System")  # OS 다크/라이트 모드 자동 연동
ctk.set_default_color_theme("blue")


class EProcurementApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("📑 E-Procurement 견적서 자동 등록 어시스턴트")
        self.geometry("1040x700")
        self.minsize(920, 620)

        self.selected_files: list[str] = []
        self.is_running_task = False

        # 레이아웃: 좌측 컨트롤 패널(고정폭) + 우측 실시간 로그 패널(가변폭)
        self.grid_columnconfigure(0, weight=0, minsize=360)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_left_panel()
        self._build_right_panel()

        # 2초마다 디버깅 크롬 포트 상태 자동 갱신
        self._poll_chrome_status()

    # -------------------- UI 레이아웃 구성 --------------------
    def _build_left_panel(self):
        left = ctk.CTkFrame(self, width=360, corner_radius=0)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 2))
        left.grid_propagate(False)

        title_lbl = ctk.CTkLabel(
            left, text="📑 E-Procurement 자동화", font=ctk.CTkFont(size=19, weight="bold")
        )
        title_lbl.pack(anchor="w", padx=20, pady=(20, 4))

        sub_lbl = ctk.CTkLabel(
            left,
            text="최초 1회 크롬 SSO 로그인 후 재인증 없이 즉시 등록",
            font=ctk.CTkFont(size=12),
            text_color="gray",
        )
        sub_lbl.pack(anchor="w", padx=20, pady=(0, 15))

        # --- 섹션 1: 크롬 연결 관리 ---
        sec1 = ctk.CTkFrame(left)
        sec1.pack(fill="x", padx=16, pady=(0, 12))

        ctk.CTkLabel(sec1, text="🌐 1. 브라우저 연결 상태", font=ctk.CTkFont(size=14, weight="bold")).pack(
            anchor="w", padx=12, pady=(10, 6)
        )

        self.chrome_status_lbl = ctk.CTkLabel(
            sec1, text="확인 중...", font=ctk.CTkFont(size=13, weight="bold")
        )
        self.chrome_status_lbl.pack(anchor="w", padx=12, pady=(0, 8))

        self.launch_chrome_btn = ctk.CTkButton(
            sec1,
            text="🌐 구매 포털 크롬 켜기 (최초 1회)",
            command=self.on_launch_chrome,
            height=34,
        )
        self.launch_chrome_btn.pack(fill="x", padx=12, pady=(0, 8))

        self.new_tab_var = ctk.BooleanVar(value=True)
        self.new_tab_chk = ctk.CTkCheckBox(
            sec1,
            text="작업마다 새 탭에서 열기 (이전 작업 보존)",
            variable=self.new_tab_var,
            font=ctk.CTkFont(size=12),
        )
        self.new_tab_chk.pack(anchor="w", padx=12, pady=(2, 12))

        # --- 섹션 2: 파일 선택 및 옵션 ---
        sec2 = ctk.CTkFrame(left)
        sec2.pack(fill="both", expand=True, padx=16, pady=(0, 12))

        ctk.CTkLabel(sec2, text="📁 2. 견적서 파일 및 옵션", font=ctk.CTkFont(size=14, weight="bold")).pack(
            anchor="w", padx=12, pady=(10, 8)
        )

        btn_row = ctk.CTkFrame(sec2, fg_color="transparent")
        btn_row.pack(fill="x", padx=12, pady=(0, 6))
        btn_row.grid_columnconfigure(0, weight=3)
        btn_row.grid_columnconfigure(1, weight=1)

        self.select_file_btn = ctk.CTkButton(
            btn_row, text="📄 PDF / Excel 파일 선택", command=self.on_select_files, height=32
        )
        self.select_file_btn.grid(row=0, column=0, sticky="ew", padx=(0, 6))

        self.clear_file_btn = ctk.CTkButton(
            btn_row,
            text="초기화",
            fg_color="gray45",
            hover_color="gray35",
            command=self.on_clear_files,
            height=32,
        )
        self.clear_file_btn.grid(row=0, column=1, sticky="ew")

        self.file_list_box = ctk.CTkTextbox(sec2, height=75, font=ctk.CTkFont(size=12))
        self.file_list_box.pack(fill="x", padx=12, pady=(0, 10))
        self._update_file_list_display()

        ctk.CTkLabel(sec2, text="🎯 Target Item (선택 사항)", font=ctk.CTkFont(size=12, weight="bold")).pack(
            anchor="w", padx=12, pady=(0, 4)
        )
        self.keyword_entry = ctk.CTkEntry(
            sec2, placeholder_text="예: ANS1, SEO1 (비워두면 자동)"
        )
        self.keyword_entry.pack(fill="x", padx=12, pady=(0, 10))

        ctk.CTkLabel(
            sec2, text="📝 또는 견적서 텍스트 직접 입력 (파일 없을 때)", font=ctk.CTkFont(size=12, weight="bold")
        ).pack(anchor="w", padx=12, pady=(0, 4))

        self.direct_text_box = ctk.CTkTextbox(sec2, height=90, font=ctk.CTkFont(size=12))
        self.direct_text_box.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        # --- 하단 실행 버튼 ---
        self.start_btn = ctk.CTkButton(
            left,
            text="🚀 분석 및 포털 자동 등록 시작",
            font=ctk.CTkFont(size=15, weight="bold"),
            fg_color="#1f6aa5",
            hover_color="#144870",
            height=46,
            command=self.on_start_automation,
        )
        self.start_btn.pack(fill="x", padx=16, pady=(0, 16))

    def _build_right_panel(self):
        right = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        right.grid(row=0, column=1, sticky="nsew", padx=16, pady=16)
        right.grid_rowconfigure(1, weight=3)
        right.grid_rowconfigure(3, weight=1)
        right.grid_columnconfigure(0, weight=1)

        header_frame = ctk.CTkFrame(right, fg_color="transparent")
        header_frame.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        ctk.CTkLabel(
            header_frame, text="🖥️ 실시간 진행 로그 (1~16단계)", font=ctk.CTkFont(size=15, weight="bold")
        ).pack(side="left")

        ctk.CTkButton(
            header_frame,
            text="로그 지우기",
            width=90,
            height=26,
            fg_color="gray45",
            hover_color="gray35",
            command=self.clear_log,
        ).pack(side="right")

        self.log_box = ctk.CTkTextbox(
            right, font=ctk.CTkFont(family="Consolas", size=12), state="disabled", wrap="word"
        )
        self.log_box.grid(row=1, column=0, sticky="nsew", pady=(0, 12))

        ctk.CTkLabel(
            right, text="📋 추출된 TSV 데이터 (클립보드 자동 복사됨)", font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=2, column=0, sticky="w", pady=(0, 6))

        self.tsv_box = ctk.CTkTextbox(
            right, height=150, font=ctk.CTkFont(family="Consolas", size=11), wrap="none"
        )
        self.tsv_box.grid(row=3, column=0, sticky="nsew")

    # -------------------- 스레드 안전 UI 업데이트 헬퍼 --------------------
    def log(self, message: str):
        """백그라운드 스레드에서도 안전하게 로그 창에 한 줄 추가"""
        timestamp = time.strftime("%H:%M:%S")
        formatted = f"[{timestamp}] {message}\n"
        self.after(0, self._append_log, formatted)

    def _append_log(self, text: str):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", text)
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def clear_log(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def set_tsv_preview(self, tsv_text: str):
        def _update():
            self.tsv_box.delete("1.0", "end")
            self.tsv_box.insert("1.0", tsv_text)
        self.after(0, _update)

    def set_running_state(self, running: bool):
        self.is_running_task = running

        def _update():
            if running:
                self.start_btn.configure(state="disabled", text="⏳ 자동 등록 진행 중...")
                self.select_file_btn.configure(state="disabled")
                self.clear_file_btn.configure(state="disabled")
            else:
                self.start_btn.configure(state="normal", text="🚀 분석 및 포털 자동 등록 시작")
                self.select_file_btn.configure(state="normal")
                self.clear_file_btn.configure(state="normal")

        self.after(0, _update)

    def _poll_chrome_status(self):
        if is_debug_chrome_running():
            self.chrome_status_lbl.configure(
                text=f"🟢 디버깅 크롬 연결됨 (Port: {DEBUG_PORT})", text_color="#2fa572"
            )
        else:
            self.chrome_status_lbl.configure(
                text="🔴 디버깅 크롬이 꺼져 있습니다.", text_color="#e04f5f"
            )
        self.after(2000, self._poll_chrome_status)

    # -------------------- 이벤트 핸들러 --------------------
    def on_launch_chrome(self):
        try:
            launched = launch_debug_chrome()
            if launched:
                self.log("🌐 디버깅 크롬을 실행했습니다. 열린 창에서 SSO 로그인을 완료해주세요.")
            else:
                self.log("ℹ️ 이미 디버깅 크롬이 실행 중입니다.")
        except Exception as e:
            messagebox.showerror("크롬 실행 실패", str(e))
            self.log(f"❌ 크롬 실행 실패: {e}")

    def on_select_files(self):
        paths = filedialog.askopenfilenames(
            title="견적서 PDF 또는 Excel 파일 선택",
            filetypes=[("PDF / Excel Files", "*.pdf *.xlsx *.xls"), ("All Files", "*.*")],
        )
        if paths:
            self.selected_files = list(paths)
            self._update_file_list_display()
            self.log(f"📁 파일 {len(self.selected_files)}개 선택됨.")

    def on_clear_files(self):
        self.selected_files = []
        self._update_file_list_display()

    def _update_file_list_display(self):
        self.file_list_box.configure(state="normal")
        self.file_list_box.delete("1.0", "end")
        if not self.selected_files:
            self.file_list_box.insert("1.0", "선택된 파일 없음")
        else:
            names = [f"• {os.path.basename(p)}" for p in self.selected_files]
            self.file_list_box.insert("1.0", "\n".join(names))
        self.file_list_box.configure(state="disabled")

    def on_start_automation(self):
        if self.is_running_task:
            return

        if not is_debug_chrome_running():
            messagebox.showwarning(
                "크롬 미실행",
                "구매 포털 크롬이 켜져 있지 않습니다!\n왼쪽 상단의 [구매 포털 크롬 켜기] 버튼을 눌러 SSO 로그인을 먼저 완료해주세요.",
            )
            return

        direct_text = self.direct_text_box.get("1.0", "end").strip()
        if not self.selected_files and not direct_text:
            messagebox.showwarning("입력 필요", "견적서 파일을 선택하거나 텍스트를 직접 입력해주세요.")
            return

        target_keyword = self.keyword_entry.get().strip() or None
        open_in_new_tab = self.new_tab_var.get()
        files_copy = list(self.selected_files)

        self.set_running_state(True)
        worker = threading.Thread(
            target=self._run_automation_worker,
            args=(files_copy, direct_text, target_keyword, open_in_new_tab),
            daemon=True,
        )
        worker.start()

    # -------------------- 백그라운드 자동화 워커 스레드 --------------------
    def _run_automation_worker(
        self,
        file_paths: list[str],
        direct_text: str,
        target_keyword: str | None,
        open_in_new_tab: bool,
    ):
        try:
            self.log("==========================================")
            invoice_content = ""
            source_name = ""

            if file_paths:
                self.log(f"📄 파일 {len(file_paths)}개에서 텍스트 추출 중...")
                file_names_str = " / ".join(os.path.basename(p) for p in file_paths)
                for path in file_paths:
                    fname = os.path.basename(path)
                    invoice_content += f"\n\n--- [파일명: {fname}] ---\n"
                    invoice_content += extract_text_from_path(path)
                source_name = f"다중 파일 ({len(file_paths)}개): {file_names_str}"
            else:
                invoice_content = direct_text
                source_name = "직접 입력한 텍스트"

            self.log(f"🤖 GPT-4o 템플릿 매칭 및 금액 분석 요청 중... (키워드: {target_keyword or '자동'})")
            tsv_result, invoicing_company_value, cost_center_value = analyze_invoice_by_price(
                invoice_content,
                SHEET_URL,
                user_keyword=target_keyword,
                file_name=source_name,
            )

            pyperclip.copy(tsv_result)
            self.set_tsv_preview(tsv_result)
            self.log(
                f"✅ 템플릿 분석 완료! Invoicing Company: [{invoicing_company_value}], Cost Center: [{cost_center_value}]"
            )

            # 🎯 이미 켜져 있는 디버깅 크롬에 연결
            try:
                driver = get_attached_driver()
            except Exception as attach_e:
                self.log("❌ 실행 중인 크롬에 연결하지 못했습니다. 크롬을 모두 닫고 다시 켜주세요.")
                raise attach_e

            try:
                driver.switch_to.default_content()

                if open_in_new_tab:
                    driver.switch_to.new_window('tab')

                driver.get(TARGET_BUY_URL)
                self.log("🚀 기존 SSO 세션으로 구매 포털 접속 중...")

                try:
                    driver.maximize_window()
                except Exception:
                    pass

                # 1. New Requisition 클릭
                new_req_xpath = '//*[@id="bpackLayout"]/div[1]/section/article[2]/div/div[1]/div[1]/button'
                try:
                    iframe = WebDriverWait(driver, 30).until(
                        EC.presence_of_element_located((By.TAG_NAME, "iframe"))
                    )
                    driver.switch_to.frame(iframe)

                    btn = WebDriverWait(driver, 20).until(
                        EC.element_to_be_clickable((By.XPATH, new_req_xpath))
                    )
                    time.sleep(1.0)
                    btn.click()
                    self.log("⚡ 1단계: New Requisition 클릭 완료!")

                except Exception:
                    self.log("⚠️ 최초 접속 지연 발생. 타겟 URL로 재접속을 시도합니다...")
                    driver.switch_to.default_content()
                    driver.get(TARGET_BUY_URL)
                    iframe = WebDriverWait(driver, 30).until(
                        EC.presence_of_element_located((By.TAG_NAME, "iframe"))
                    )
                    driver.switch_to.frame(iframe)
                    btn = WebDriverWait(driver, 20).until(
                        EC.element_to_be_clickable((By.XPATH, new_req_xpath))
                    )
                    time.sleep(1.0)
                    btn.click()
                    self.log("⚡ 1단계: 재접속 후 New Requisition 클릭 완료!")

                # 2단계: Invoicing Company 입력
                test_input_value = invoicing_company_value
                try:
                    self.log("⌨️ 2단계: Invoicing Company 입력창 탐색 중...")
                    time.sleep(2.5)

                    inv_xpath = '//label[contains(., "Invoicing")]/following::input[1]'
                    input_field = WebDriverWait(driver, 15).until(
                        EC.presence_of_element_located((By.XPATH, inv_xpath))
                    )

                    try:
                        WebDriverWait(driver, 5).until(
                            EC.element_to_be_clickable((By.XPATH, inv_xpath))
                        ).click()
                    except Exception:
                        driver.execute_script("arguments[0].click();", input_field)

                    time.sleep(0.5)
                    input_field.send_keys(Keys.CONTROL + "a")
                    input_field.send_keys(Keys.BACKSPACE)
                    time.sleep(0.5)

                    input_field.send_keys(test_input_value)
                    self.log(f"⌨️ '{test_input_value}' 입력 완료! 목록 대기 중...")
                    time.sleep(3.5)

                    input_field.send_keys(Keys.ARROW_DOWN)
                    time.sleep(0.5)
                    input_field.send_keys(Keys.ENTER)
                    time.sleep(2.0)
                    self.log("🎉 2단계: Invoicing Company 선택 완료!")

                except Exception as e:
                    self.log(f"⚠️ 2단계 실패: {e}")

                # 3단계: Ship to 버튼 클릭 (DOM 리렌더링 Stale 에러 완벽 방어)
                ship_to_xpath = '//button[@data-btname="RECDPTIDcombo"]'
                for attempt in range(3):
                    try:
                        self.log(f"🖱️ 3단계: RECDPTIDcombo 버튼 탐색 중... (시도 {attempt + 1}/3)")
                        # ignored_exceptions를 주면 대기 중 DOM이 갈아끼워져도 죽지 않고 새 요소를 다시 기다림
                        combo_btn = WebDriverWait(
                            driver, 10, ignored_exceptions=(StaleElementReferenceException,)
                        ).until(EC.element_to_be_clickable((By.XPATH, ship_to_xpath)))
                        
                        combo_btn.click()
                        time.sleep(1.5)
                        self.log("🎉 3단계: Ship to 버튼 클릭 성공!")
                        break  # 성공 시 루프 탈출

                    except StaleElementReferenceException:
                        # click() 직전 0.01초 사이에 갈아끼워졌을 경우 0.5초 쉬고 새 버튼 재탐색
                        self.log("🔄 화면 갱신 감지됨(Stale). 새 버튼을 다시 잡습니다...")
                        time.sleep(0.5)
                    except Exception as e:
                        if attempt == 2:
                            self.log(f"⚠️ 3단계 최종 실패: {e}")
                        else:
                            time.sleep(0.5)

                # 4. Cost Center 입력
                test_cost_center = cost_center_value
                try:
                    self.log("🖱️ 4단계: INVDPTIDcombo 콤보박스 버튼 탐색 중...")
                    time.sleep(1.0)

                    combo_inv_xpath = '//button[@data-btname="INVDPTIDcombo"]'
                    WebDriverWait(driver, 10).until(
                        EC.presence_of_element_located((By.XPATH, combo_inv_xpath))
                    )
                    combo_inv_btn = driver.find_element(By.XPATH, combo_inv_xpath)

                    try:
                        combo_inv_btn.click()
                    except Exception:
                        driver.execute_script("arguments[0].click();", combo_inv_btn)

                    time.sleep(0.8)
                    active_input = driver.switch_to.active_element
                    active_input.send_keys(test_cost_center)
                    self.log(f"⌨️ Cost Center '{test_cost_center}' 입력 완료!")

                    time.sleep(2.0)
                    active_input.send_keys(Keys.ARROW_DOWN)
                    time.sleep(0.5)
                    active_input.send_keys(Keys.ENTER)
                    time.sleep(2.5)
                    self.log("🎉 4단계: Cost Center 선택 완료!")

                except Exception as e:
                    self.log(f"⚠️ 4단계 실패: {e}")

                # 5. 점 3개 메뉴 클릭 후 -> Import 클릭
                try:
                    self.log("🖱️ 5단계: 우측 상단 점 3개 메뉴 열기 시도...")
                    time.sleep(1.0)

                    open_menu_script = """
                        const host = document.querySelector('newcart-dropdown-menu');
                        if (host && host.shadowRoot) {
                            const menuBtn = host.shadowRoot.querySelector('.newcart-dropdown-button');
                            if (menuBtn) {
                                menuBtn.click();
                                return "OPEN_SUCCESS";
                            }
                        }
                        return "FAIL";
                    """
                    open_result = driver.execute_script(open_menu_script)

                    if open_result == "OPEN_SUCCESS":
                        time.sleep(1.0)
                        click_import_script = """
                            const host = document.querySelector('newcart-dropdown-menu');
                            if (host && host.shadowRoot) {
                                const importBtn = host.shadowRoot.querySelector('a[data-id="form_import"]');
                                if (importBtn) {
                                    importBtn.click();
                                    return "IMPORT_SUCCESS";
                                }
                            }
                            return "FAIL";
                        """
                        import_result = driver.execute_script(click_import_script)

                        if import_result == "IMPORT_SUCCESS":
                            self.log("🎉 5단계: Import 팝업 띄우기 성공!")
                        else:
                            self.log("⚠️ 5단계: 메뉴는 열었으나 Import 버튼을 누르지 못했습니다.")
                    else:
                        self.log("⚠️ 5단계: 점 3개 메뉴 자체를 찾지 못했습니다 (NO_HOST).")

                except Exception as e:
                    self.log(f"⚠️ 5단계 예외 발생: {e}")

                # 6. Import 텍스트 에어리어(Textarea)에 템플릿 내용 붙여넣기
                try:
                    self.log("⌨️ 6단계: 템플릿 입력창(Textarea) 탐색 중...")
                    time.sleep(1.5)

                    textarea = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.XPATH, '//textarea'))
                    )

                    textarea.click()
                    time.sleep(0.3)
                    textarea.send_keys(Keys.CONTROL + "a")
                    textarea.send_keys(Keys.BACKSPACE)
                    time.sleep(0.3)

                    driver.execute_script("arguments[0].value = arguments[1];", textarea, tsv_result)
                    textarea.send_keys(Keys.SPACE)
                    textarea.send_keys(Keys.BACKSPACE)

                    self.log("🎉 6단계: 템플릿 데이터 붙여넣기 성공!")
                    time.sleep(1.0)

                except Exception as e:
                    self.log(f"⚠️ 6단계 실패: {e}")

                # 7. 템플릿 처리(Import) 버튼 클릭 및 동기화 대기
                sync_btn_xpath = '//*[@id="Edit"]/div[3]/div[1]/table/tbody/tr/td[3]/button'
                try:
                    self.log("🖱️ 7단계: Import 완료(동기화) 버튼 클릭 및 대기 중(9초)...")
                    sync_btn = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.XPATH, sync_btn_xpath))
                    )
                    sync_btn.click()
                    time.sleep(9.0)
                    self.log("🎉 7단계: 파란색 Import 동기화 완료!")
                except Exception as e:
                    self.log(f"⚠️ 7단계 일반 클릭 실패, JS 클릭 재시도: {e}")
                    try:
                        sync_btn = driver.find_element(By.XPATH, sync_btn_xpath)
                        driver.execute_script("arguments[0].click();", sync_btn)
                        time.sleep(9.0)
                    except Exception as inner_e:
                        self.log(f"⚠️ 7단계 최종 실패: {inner_e}")

                # 8. My Cart 버튼 클릭
                next_btn_xpath = '//*[@id="Edit"]/div[3]/div[2]/table/tbody/tr/td/button/span'
                try:
                    time.sleep(1.0)
                    next_btn = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.XPATH, next_btn_xpath))
                    )
                    next_btn.click()
                    self.log("🎉 8단계: My cart 버튼 클릭 성공!")
                    time.sleep(1.5)
                except Exception as e:
                    self.log(f"⚠️ 8단계 일반 클릭 실패, JS 재시도: {e}")
                    try:
                        next_btn = driver.find_element(By.XPATH, next_btn_xpath)
                        driver.execute_script("arguments[0].click();", next_btn)
                        time.sleep(1.5)
                    except Exception:
                        pass

                # 9. summary check 버튼 클릭
                confirm_btn_xpath = '//*[@id="Edit"]/div[3]/div/div/div/div/div/div/div/div[3]/div/div/div/div[2]/div[2]/button'
                try:
                    time.sleep(1.0)
                    confirm_btn = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.XPATH, confirm_btn_xpath))
                    )
                    confirm_btn.click()
                    self.log("🎉 9단계: Summary check 버튼 클릭 성공!")
                    time.sleep(3.0)
                except Exception as e:
                    self.log(f"⚠️ 9단계 일반 클릭 실패, JS 재시도: {e}")
                    try:
                        confirm_btn = driver.find_element(By.XPATH, confirm_btn_xpath)
                        driver.execute_script("arguments[0].click();", confirm_btn)
                        time.sleep(3.0)
                    except Exception:
                        pass

                # 10. proceed to requisition 버튼 클릭
                popup_btn_xpath = '//*[@id="popForm_CART_POPUP"]/div[5]/div[1]/div/div/div[1]/div/div/div/div/button'
                try:
                    time.sleep(1.0)
                    popup_btn = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.XPATH, popup_btn_xpath))
                    )
                    popup_btn.click()
                    self.log("⚡ 10단계: Proceed to requisition 버튼 클릭 성공!")
                    time.sleep(2.0)
                except Exception as e:
                    self.log(f"⚠️ 10단계 일반 클릭 실패, JS 재시도: {e}")
                    try:
                        popup_btn = driver.find_element(By.XPATH, popup_btn_xpath)
                        driver.execute_script("arguments[0].click();", popup_btn)
                        time.sleep(2.0)
                    except Exception:
                        pass

                # 11. attachments 버튼 클릭
                next_action_btn_xpath = '//*[@id="Edit"]/div[3]/div[1]/table/tbody/tr/td[2]/button'
                try:
                    time.sleep(1.0)
                    next_action_btn = WebDriverWait(driver, 15).until(
                        EC.element_to_be_clickable((By.XPATH, next_action_btn_xpath))
                    )
                    next_action_btn.click()
                    self.log("🎉 11단계: Attachments 버튼 클릭 성공!")
                    time.sleep(2.0)
                except Exception as e:
                    self.log(f"⚠️ 11단계 일반 클릭 실패, JS 재시도: {e}")
                    try:
                        next_action_btn = driver.find_element(By.XPATH, next_action_btn_xpath)
                        driver.execute_script("arguments[0].click();", next_action_btn)
                        time.sleep(2.0)
                    except Exception:
                        pass

                # 12. DOCSBLOCK 클릭
                docsblock_xpath = '//*[@id="DOCSBLOCK"]'
                try:
                    time.sleep(1.0)
                    docsblock_btn = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.XPATH, docsblock_xpath))
                    )
                    docsblock_btn.click()
                    self.log("🎉 12단계: DOCSBLOCK 영역 열기 성공!")
                    time.sleep(1.5)
                except Exception as e:
                    self.log(f"⚠️ 12단계 일반 클릭 실패, JS 재시도: {e}")
                    try:
                        docsblock_btn = driver.find_element(By.XPATH, docsblock_xpath)
                        driver.execute_script("arguments[0].click();", docsblock_btn)
                        time.sleep(1.5)
                    except Exception:
                        pass

                # 13. DOCSBLOCK 내부 첨부/추가 버튼 클릭
                add_doc_btn_xpath = '//*[@id="DOCSBLOCK"]/div/div/div/div[4]/div[1]/table/tbody/tr/td/button'
                try:
                    time.sleep(1.0)
                    add_doc_btn = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.XPATH, add_doc_btn_xpath))
                    )
                    add_doc_btn.click()
                    self.log("🎉 13단계: 문서 추가 버튼 클릭 성공!")
                    time.sleep(1.5)
                except Exception as e:
                    self.log(f"⚠️ 13단계 일반 클릭 실패, JS 재시도: {e}")
                    try:
                        add_doc_btn = driver.find_element(By.XPATH, add_doc_btn_xpath)
                        driver.execute_script("arguments[0].click();", add_doc_btn)
                        time.sleep(1.5)
                    except Exception:
                        pass

                # 14. 파일 탐색(Browse) 버튼 클릭 및 원본 파일 경로 바로 업로드(PyAutoGUI)
                browse_btn_xpath = '//*[starts-with(@id, "FILENAME") and contains(@id, "browse")]'
                try:
                    self.log("🖱️ 14단계: 파일 탐색(Browse) 버튼 클릭 중...")
                    time.sleep(1.0)
                    browse_btn = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.XPATH, browse_btn_xpath))
                    )
                    browse_btn.click()
                    time.sleep(2.0)

                    if file_paths:
                        target_file_path = os.path.abspath(file_paths[0])
                        self.log(f"📂 원본 파일 직접 첨부 중: {target_file_path}")

                        pyperclip.copy(target_file_path)
                        time.sleep(0.5)

                        pyautogui.hotkey('alt', 'n')
                        time.sleep(0.3)
                        pyautogui.hotkey('ctrl', 'v')
                        time.sleep(0.5)
                        pyautogui.press('enter')

                        self.log("🎉 14단계: 윈도우 파일 첨부 완료!")
                        time.sleep(4.0)
                    else:
                        self.log("ℹ️ 선택된 파일이 없어(텍스트 직접 입력) 파일 첨부를 건너뜁니다.")

                except Exception as e:
                    self.log(f"⚠️ 14단계 일반 클릭 실패, JS 재시도: {e}")
                    try:
                        browse_btn = driver.find_element(By.XPATH, browse_btn_xpath)
                        driver.execute_script("arguments[0].click();", browse_btn)
                        time.sleep(2.0)

                        if file_paths:
                            pyperclip.copy(os.path.abspath(file_paths[0]))
                            time.sleep(0.5)
                            pyautogui.hotkey('alt', 'n')
                            time.sleep(0.3)
                            pyautogui.hotkey('ctrl', 'v')
                            time.sleep(0.5)
                            pyautogui.press('enter')
                            time.sleep(2.0)
                    except Exception:
                        pass

                # 15. Add & Back to requisition 버튼 클릭
                final_btn_xpath = '//*[@id="Edit"]/div[3]/div[1]/table/tbody/tr/td[1]/button'
                try:
                    self.log("🖱️ 15단계: Add & Back to requisition 버튼 탐색 중...")
                    time.sleep(3.0)
                    final_btn = WebDriverWait(driver, 15).until(
                        EC.element_to_be_clickable((By.XPATH, final_btn_xpath))
                    )
                    final_btn.click()
                    self.log("🎉 15단계: Add & Back to requisition 클릭 성공!")
                    time.sleep(3.0)
                except Exception as e:
                    self.log(f"⚠️ 15단계 일반 클릭 실패, JS 재시도: {e}")
                    try:
                        final_btn = driver.find_element(By.XPATH, final_btn_xpath)
                        driver.execute_script("arguments[0].click();", final_btn)
                        self.log("🎉 15단계: JS 클릭으로 최종 버튼 클릭 성공!")
                        time.sleep(3.0)
                    except Exception as inner_e:
                        self.log(f"⚠️ 15단계 최종 실패: {inner_e}")

                # 16. DESCRIPTION 입력 (규칙 적용 텍스트 합성)
                desc_xpath = '//*[@id="DESCRIPTION"]'
                description_text = ""
                try:
                    self.log("⌨️ 16단계: DESCRIPTION 입력창 탐색 중...")
                    time.sleep(1.5)

                    try:
                        tsv_lines = tsv_result.split('\n')
                        headers = tsv_lines[0].split('\t')
                        desc_idx = next(i for i, h in enumerate(headers) if 'Short description' in h)
                        short_desc = tsv_lines[1].split('\t')[desc_idx].strip()
                    except Exception as e:
                        self.log(f"⚠️ short_desc 추출 실패: {e}")
                        short_desc = ""

                    current_ym = time.strftime("%Y.%m")
                    description_text = f"Seokhoon Byun {short_desc}-{current_ym}"

                    desc_input = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.XPATH, desc_xpath))
                    )

                    desc_input.click()
                    time.sleep(0.3)
                    desc_input.send_keys(Keys.CONTROL + "a")
                    desc_input.send_keys(Keys.BACKSPACE)
                    time.sleep(0.3)

                    desc_input.send_keys(description_text)
                    self.log(f"🎉 16단계: DESCRIPTION ('{description_text}') 입력 완료!")
                    time.sleep(2.0)

                except Exception as e:
                    self.log(f"⚠️ 16단계 일반 입력 실패, JS 재시도: {e}")
                    try:
                        desc_input = driver.find_element(By.XPATH, desc_xpath)
                        driver.execute_script("arguments[0].value = arguments[1];", desc_input, description_text)
                        desc_input.send_keys(Keys.SPACE, Keys.BACKSPACE)
                        self.log("🎉 16단계: JS로 DESCRIPTION 입력 완료!")
                        time.sleep(2.0)
                    except Exception as inner_e:
                        self.log(f"⚠️ 16단계 최종 실패: {inner_e}")

                # 작업 종료 후 TSV 데이터를 다시 클립보드에 복구 (14단계에서 파일 경로로 덮어써졌으므로)
                pyperclip.copy(tsv_result)
                self.log(
                    f"✅ 모든 자동 등록 단계 완료! (Invoicing Company: {invoicing_company_value}, Cost Center: {cost_center_value})"
                )

            except Exception as fatal_e:
                self.log(f"❌ 브라우저 자동화 중 치명적 오류 발생: {fatal_e}")

        except Exception as e:
            self.log(f"❌ 처리 중 오류 발생: {e}")
            self.after(0, lambda err=str(e): messagebox.showerror("오류 발생", err))

        finally:
            self.set_running_state(False)


if __name__ == "__main__":
    app = EProcurementApp()
    app.mainloop()
