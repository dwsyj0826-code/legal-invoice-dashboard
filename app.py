"""
⚖️ 법무팀 외부 로펌 비용 대시보드 (slim)
대웅 법무1팀 · 구글 드라이브 인보이스 자동 집계

주요 특징:
- Drive 기반 영속 캐시 (file_id × modifiedTime) → 신규/변경 파일만 재파싱
- 병렬 다운로드·파싱 (최대 10개 동시)
- 정기자문 계약 자동연장 추적 (의사표시 마감 지난 계약 → 자동연장 N회 플래그)
- 법무비용 시트 교차검증 (파싱 금액 vs 실제 지급 금액)
"""

import streamlit as st
import pandas as pd
import plotly.graph_objects as go
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload
import pdfplumber
import openpyxl
import io
import re
import json
from datetime import datetime, date, timedelta
from dateutil.relativedelta import relativedelta
from pathlib import Path
import gc

# ============================================================
# 페이지 설정
# ============================================================
st.set_page_config(
    page_title="정기자문 비용 현황",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ============================================================
# 상수
# ============================================================
ROOT_FOLDER_ID = st.secrets.get("ROOT_FOLDER_ID", "1HleAj4z6DH9KxMjyuf56lRD4b-c7pOyh")
LEGAL_COST_SHEET_ID = st.secrets.get("LEGAL_COST_SHEET_ID", "1KiSI0ZdXvp_SHeiiz2DJX0Cl-Wv0CnJiRhzp72f9LgY")
CONTRACT_SHEET_ID = st.secrets.get("CONTRACT_SHEET_ID", "1JrsPcObnk9QVQEZj834SsOn-6QnfS8re7siPWJcGBKM")

CACHE_FILE_NAME = "parsed_cache.json"

INVOICE_KEYWORDS = ["자문료", "인보이스", "invoice", "청구", "보수금"]
EXCLUDE_KEYWORDS = ["할인 전", "할인전", "이체확인증", "납부확인서", "실비"]

FIRM_ORDER = [
    "DLS", "D&A", "SLP", "지평", "율촌", "김앤장", "광장", "세종_인도네시아",
]

FIRM_COLORS = {
    "광장": "#7BA7D9", "김앤장": "#E8998D", "지평": "#A3C9A8",
    "D&A": "#B8A0D9", "율촌": "#F0C987", "율촌(영문)": "#E8D687",
    "SLP": "#9EC5D9", "DLS": "#D9A87B", "세종": "#A0D4C8",
    "세종_인도네시아": "#8FC7B9",
}

FIRM_DISPLAY_NAMES = {
    "율촌_일반 자문업무 (정성무, 유일한, 안유선)": "율촌",
    "율촌_일반 자문업무 (영문계약, 인니)": "율촌(영문)",
    "디엘에스": "DLS",
    "대륙아주": "D&A",
}


def order_firms(firms):
    """로펌 리스트를 FIRM_ORDER 순서로 정렬."""
    s = set(firms)
    return [f for f in FIRM_ORDER if f in s] + sorted(f for f in s if f not in FIRM_ORDER)


# ============================================================
# 2025년 수동 입력 데이터 (PDF 파싱 포기, VAT 제외 금액)
# 2025년 폴더 구조가 불규칙해 2026년부터 자동 파싱.
# ============================================================
MANUAL_2025 = {
    "DLS": {1: 11_545_000, 2: 27_000_000, 3: 11_876_000, 4: 8_149_000,
            5: 3_885_000, 7: 3_208_000, 9: 6_414_000, 10: 4_045_000,
            11: 6_103_000, 12: 7_475_000},
    "D&A": {1: 14_734_200, 2: 13_612_000, 3: 9_840_000, 4: 6_938_000,
            5: 5_000_000, 6: 5_000_000, 7: 5_000_000, 8: 5_000_000,
            9: 5_000_000, 10: 5_000_000, 11: 13_857_000, 12: 17_253_000},
    "SLP": {1: 11_900_000, 2: 24_352_500, 3: 14_960_000, 4: 10_965_000,
            5: 4_122_500, 6: 13_387_500, 7: 6_205_000, 8: 4_037_500,
            9: 10_497_500, 10: 9_265_000, 11: 24_352_500, 12: 7_607_500},
}

_DV = "https://drive.google.com/file/d/{}/view"
MANUAL_2025_LINKS = {
    "SLP": {1: _DV.format("1XgvZJYICrbep_ai6_uzw2hz9br-zBFjy"),
            2: _DV.format("1BuHbosIQSPUjcP9y9yDrGt4BVGecs-1o"),
            3: _DV.format("1x3tO9XFKb8dWsu090FYICbMAy_KKhVrE"),
            4: _DV.format("11ZorYxJBDlgOLpud2rT5QiKJLMrqUoA5"),
            5: _DV.format("1JE2vy90gxkE7EonIinDoJ0vNvuEh7lUA"),
            6: _DV.format("1AVDEC2txMz-lLRhvj42MuiUIHlo8j1Va"),
            7: _DV.format("1btB44kWkSuhGuBEkzrAAJkMr1I4oK4Ly"),
            8: _DV.format("1-Ec6ys_35gI5xK6KsRJVPk2JDElTOLjv"),
            9: _DV.format("1aNZ7h-Lz7VvpG6vrupzuLdW7uX8n7J5M"),
            10: _DV.format("1-nGKMV5lgEIWCeyh_DyKqsQUBhpgPqjw"),
            11: _DV.format("1T50PwmDiEZsgtD0gvN9Pi3DuhapFlwbZ"),
            12: _DV.format("1Uu37_coEQm6SxbzjzUFlfE0jCxbZ4aVC")},
    "DLS": {1: _DV.format("1hqvTcIwuPNwKzryQEE4OWltRRrOZz_YS"),
            2: _DV.format("1jRroTg2A5mm_k1CSoTbT9JS_UJZbGXEe"),
            3: _DV.format("1BMTSywETWrflKNlmX2HLuq04-59zJa8p"),
            4: _DV.format("1GiXAF9KiBJavSEwOcBi69jIlejsIbMds"),
            7: _DV.format("1DHihoOUe-1tZvfCaSvvgz3ZQnNZfQlQn"),
            9: _DV.format("1i1zIOBzmEBjF_cKWNACILy6yv5L9wKDU"),
            10: _DV.format("1YexQ6TTV6ZtbbR9PIWr9qaPtmiVcYXe_"),
            11: _DV.format("1uMKWo2853Up51qmX6fxpesJy9ZfSmQtJ"),
            12: _DV.format("16vtpoQvMOUnvnNOutcSXKEAgCn1Ix0Xm")},
    "D&A": {1: _DV.format("1Y7YkOUVLxPf0V4qsUqZaOYf9SrFYuj4B"),
            2: _DV.format("1BknK5jttIfnSXfYeqsreQEh5SDUFs2NC"),
            3: _DV.format("1NPKPGfkAynFV7FOY2zp9dJXKaC8aR6Ji"),
            4: _DV.format("1cFWvRJgHmYQh4MQJM4VXxw3OZu2I6q7G"),
            5: _DV.format("1dm2BNuqoTCbxupkOmyrNeCEi03Yvu3JH"),
            6: _DV.format("1mztuMH_WZc-1KcfeqGFrPHk-NQ3rZWe9"),
            7: _DV.format("1nb9hj1FrAs99rXfpn5rusujgKZQlqnVF"),
            8: _DV.format("1iOrsG5_dURBS42D6WjBM1fhQgzLM3JEm"),
            9: _DV.format("1to_OChLoCtmmzSwgxUkIjOjehq9GKWi_"),
            10: _DV.format("18ewlRGslAHLGj3pKDPlSH6YN6lgSy3M3"),
            11: _DV.format("19ybE_b0QAQx2Z5RQI7JrmsOo9wfRyu8j"),
            12: _DV.format("12WqqLZTIlAc_Xuez7KcQ6SPenyZb90Dp")},
}

# 2026년 파싱 오버라이드 (edge case)
MANUAL_2026_OVERRIDES = [
    {"파일명_힌트": "Invoice.493547", "로펌": "김앤장", "지정_연도": 2026, "지정_월": 3},
    {"파일명_힌트": "2611535", "로펌": "세종_인도네시아", "지정_연도": 2026, "지정_월": 6},
]


# ============================================================
# 정기자문 계약 정보 (2026년 기준) — 자동연장 추적용
# ============================================================
CONTRACTS_2026 = [
    {"로펌": "율촌", "구분": "일반자문",
     "시작": "2025-12-08", "종료": "2026-11-08",
     "자동연장": "30일 전 의사표시 없으면 3개월씩 자동연장",
     "의사표시이력": [],
     "비용": "시간당 요율 25% 할인", "컨택": "정성무 변호사"},
    {"로펌": "율촌", "구분": "국영문 TF",
     "시작": "2026-05-06", "종료": "2027-04-05",
     "자동연장": "30일 전 의사표시 없으면 1년씩 자동연장",
     "의사표시이력": [],
     "비용": "시간당 23만원 & 60시간 상한 + 초과분 시간당요율 25% 할인",
     "컨택": "양재선 변호사"},
    {"로펌": "세종", "구분": "일반자문",
     "시작": "2025-12-08", "종료": "2026-12-31",
     "자동연장": "30일 전 의사표시 없으면 3개월씩 자동연장",
     "의사표시이력": [],
     "비용": "시간당 요율 30% 할인", "컨택": "김성태 변호사"},
    {"로펌": "지평", "구분": "일반자문",
     "시작": "2026-02-03", "종료": "2027-01-03",
     "자동연장": "30일 전 의사표시 없으면 3개월씩 자동연장",
     "의사표시이력": [],
     "비용": "12시간 100만원 + 초과분 20% 할인", "컨택": "박효민 변호사"},
    {"로펌": "세종_인도네시아", "구분": "인도네시아 정기",
     "시작": "2026-03-01", "종료": "2027-02-28",
     "자동연장": "30일 전 의사표시 없으면 3개월씩 자동연장",
     "의사표시이력": [],
     "비용": "분기별 12h/500만원 + 초과분 시간당 USD 350",
     "컨택": "이대호 변호사"},
    {"로펌": "김앤장", "구분": "일반자문",
     "시작": "2026-03-01", "종료": "2027-02-28",
     "자동연장": "30일 전 의사표시 없으면 3개월씩 자동연장",
     "의사표시이력": [],
     "비용": "8시간 300만원 + 초과분 10% 할인", "컨택": "류시연 변호사"},
    {"로펌": "광장", "구분": "일반자문",
     "시작": "2026-04-01", "종료": "2027-03-31",
     "자동연장": "30일 전 의사표시 없으면 1년씩 자동연장",
     "의사표시이력": [],
     "비용": "4시간 150만원 (이월X) + 초과분 15% 할인",
     "컨택": "김용비 변호사"},
    {"로펌": "SLP", "구분": "미체결",
     "시작": None, "종료": None,
     "자동연장": "계약 체결 필요",
     "의사표시이력": [],
     "비용": "시간당 요율 (할인 X)", "컨택": "박상진 변호사"},
    {"로펌": "DLS", "구분": "미체결",
     "시작": None, "종료": None,
     "자동연장": "계약 체결 필요",
     "의사표시이력": [],
     "비용": "시간당 요율 (할인 X)", "컨택": "이승한 변호사"},
    {"로펌": "D&A", "구분": "자동연장",
     "시작": "2023-05-24", "종료": None,
     "자동연장": "2023년 계약 자동연장 (부속합의서 20231205)",
     "의사표시이력": [],
     "비용": "20시간 500만원 + 초과분 시간당 요율", "컨택": "박재성 변호사"},
]


def extract_cycle_months(s):
    """자동연장 주기(개월) 추출."""
    if not s: return None
    if "3개월" in s: return 3
    if "1년" in s or "12개월" in s: return 12
    if "6개월" in s: return 6
    return None


def get_contract_alerts(today=None):
    """
    계약 알림 생성.
    반환: [(계약, 유효종료까지_일, 유효마감까지_일, 등급, 연장횟수), ...]
    등급: "재협상필요"(자동연장 2회+), "긴급"(30일 이내 or 미체결),
          "자동연장"(1회 연장됨), "주의"(60일 이내), "여유"(그 외)
    """
    today = today or date.today()
    result = []
    notice_days = 30

    for c in CONTRACTS_2026:
        if c.get("구분") == "미체결":
            result.append((c, None, None, "긴급", 0))
            continue
        if not c.get("종료"):
            result.append((c, None, None, "여유", 0))
            continue

        try:
            orig_end = date.fromisoformat(c["종료"])
        except Exception:
            result.append((c, None, None, "여유", 0))
            continue

        history = c.get("의사표시이력", []) or []
        has_action = any(h.get("유형") in ("해지통보", "재협상") for h in history)
        cycle = extract_cycle_months(c.get("자동연장", ""))

        end = orig_end
        renewals = 0
        if not has_action and cycle:
            while (end - timedelta(days=notice_days)) < today:
                renewals += 1
                end = end + relativedelta(months=cycle)

        notice = end - timedelta(days=notice_days)
        d_end = (end - today).days
        d_notice = (notice - today).days

        if renewals >= 2:
            grade = "재협상필요"
        elif renewals == 1:
            grade = "긴급" if d_notice <= 30 else "자동연장"
        elif d_notice <= 30:
            grade = "긴급"
        elif d_notice <= 60:
            grade = "주의"
        else:
            grade = "여유"

        result.append((c, d_end, d_notice, grade, renewals))
    return result


# ============================================================
# Google 서비스 (Drive + Sheets)
# ============================================================
@st.cache_resource
def get_services():
    """Drive + Sheets API 서비스."""
    creds_dict = json.loads(st.secrets["GOOGLE_SERVICE_ACCOUNT"])
    creds = service_account.Credentials.from_service_account_info(
        creds_dict,
        scopes=[
            "https://www.googleapis.com/auth/drive",
            "https://www.googleapis.com/auth/spreadsheets.readonly",
        ],
    )
    drive = build("drive", "v3", credentials=creds)
    sheets = build("sheets", "v4", credentials=creds)
    return drive, sheets


# ============================================================
# Drive 파일 조작
# ============================================================
def list_folder(drive, folder_id):
    """폴더 내 파일/하위폴더 목록 (modifiedTime 포함)."""
    items, page_token = [], None
    while True:
        resp = drive.files().list(
            q=f"'{folder_id}' in parents and trashed = false",
            fields="nextPageToken, files(id, name, mimeType, webViewLink, modifiedTime)",
            pageToken=page_token,
            orderBy="name",
        ).execute()
        items.extend(resp.get("files", []))
        page_token = resp.get("nextPageToken")
        if not page_token:
            break
    return items


def download_file(drive, file_id):
    req = drive.files().get_media(fileId=file_id)
    buf = io.BytesIO()
    dl = MediaIoBaseDownload(buf, req)
    done = False
    while not done:
        _, done = dl.next_chunk()
    buf.seek(0)
    return buf


def get_display_name(folder_name):
    return FIRM_DISPLAY_NAMES.get(folder_name, folder_name)


def _has_keyword(fname):
    low = fname.lower()
    return any(kw.lower() in low for kw in INVOICE_KEYWORDS)


def _is_excluded(fname):
    return any(kw in fname for kw in EXCLUDE_KEYWORDS)


def select_invoices(files):
    """인보이스 후보 (PDF 우선, 없으면 xlsx)."""
    pdfs = [f for f in files if f["name"].lower().endswith(".pdf") and not _is_excluded(f["name"])]
    xlsxs = [f for f in files if f["name"].lower().endswith(".xlsx") and not _is_excluded(f["name"])]
    return pdfs if pdfs else xlsxs


# ============================================================
# 파일명 → 월 추출
# ============================================================
def extract_file_date(fname):
    """YYMMDD 추출 (중복 제거용)."""
    m = re.search(r"(?<!\d)(2[56]\d{4})(?!\d)", fname)
    return int(m.group(1)) if m else 0


def extract_month_from_name(fname):
    """파일명/폴더명 → (year, month)."""
    m = re.search(r"(\d{1,2})\s*월", fname)
    if m:
        month = int(m.group(1))
        y = re.search(r"(202[4-9])", fname)
        return (int(y.group(1)) if y else 2026, month)
    m = re.search(r"(202[4-9])[.\s]+(\d{2})", fname)
    if m: return (int(m.group(1)), int(m.group(2)))
    m = re.search(r"\((2[4-9])(\d{2})\)", fname)
    if m: return (2000 + int(m.group(1)), int(m.group(2)))
    m = re.search(r"(?<!\d)(2[4-9])\.(\d{2})", fname)
    if m: return (2000 + int(m.group(1)), int(m.group(2)))
    m = re.search(r"(2[4-9])(\d{2})\d{4}", fname)
    if m: return (2000 + int(m.group(1)), int(m.group(2)))
    m = re.search(r"(202[4-9])(\d{2})\d{2}", fname)
    if m: return (int(m.group(1)), int(m.group(2)))
    return None


def extract_month_from_pdf_text(text):
    """PDF 본문 → (year, month). 파일명보다 우선 적용."""
    if not text: return None
    t = re.sub(r"\s+", " ", text)
    # 광장: "보수금(2026년 4월)"
    m = re.search(r"보수금\s*\(\s*(202[4-9])\s*년\s*(\d{1,2})\s*월\s*\)", t)
    if m: return (int(m.group(1)), int(m.group(2)))
    # 율촌: "2026-05-01부터 2026-05-31까지"
    m = re.search(r"(202[4-9])-(\d{2})-\d{2}\s*부터\s*(202[4-9])-(\d{2})-\d{2}", t)
    if m: return (int(m.group(1)), int(m.group(2)))
    # D&A: "N월 자문료"
    m = re.search(r"(\d{1,2})\s*월\s*(?:법률\s*)?자문료", t)
    if m: return (2026, int(m.group(1)))
    # D&A: "(2026. N.)"
    m = re.search(r"\(\s*(202[4-9])\.\s*(\d{1,2})\.\s*\)", t)
    if m: return (int(m.group(1)), int(m.group(2)))
    # 김앤장: "2026년 5월 1일부터"
    m = re.search(r"(202[4-9])\s*년\s*(\d{1,2})\s*월\s*\d+\s*일\s*부터", t)
    if m: return (int(m.group(1)), int(m.group(2)))
    # 범용: "2026년 N월"
    m = re.search(r"(202[4-9])\s*년\s*(\d{1,2})\s*월", t)
    if m: return (int(m.group(1)), int(m.group(2)))
    return None


# ============================================================
# PDF / XLSX 금액 파싱 (로펌별 패턴)
# ============================================================
def _clean(s):
    return int(re.sub(r"[^\d]", "", s))


def parse_pdf_amount(text, firm):
    """로펌별 PDF 텍스트에서 VAT 제외 금액 추출."""
    t = re.sub(r"\s+", " ", text)

    if firm == "광장":
        m = re.search(r"보수금\s*합\s*계\s*[:：]\s*(?:금\s*)?([\d,]+)\s*원", t)
        if m: return _clean(m.group(1))

    elif firm == "김앤장":
        m = re.search(r"자\s*문\s*료\s*[￦₩W]?\s*([\d,]+)", t)
        if m: return _clean(m.group(1))

    elif firm == "지평":
        # "소 계 ￦ 16,029,280" (통화기호 필수, timesheet 소계 제외)
        matches = list(re.finditer(r"소\s*계\s*[￦₩W\\]+\s*([\d,]{4,})", t))
        if matches: return _clean(matches[-1].group(1))

    elif firm == "D&A":
        m = re.search(r"공급가\s*[Ww₩￦\\￥]?\s*([\d,]{7,})", t)
        if m: return _clean(m.group(1))
        m = re.search(r"자문료\s*합계\s*\(\s*\d+\s*%\s*할인\s*후\s*\)\s*([\d,]+)", t)
        if m: return _clean(m.group(1))
        m = re.search(r"자문료\s*합계\s*[:：]?\s*([\d,]{7,})", t)
        if m: return _clean(m.group(1))
        m = re.search(r"총\s*법률자문료\s*\([^)]+\)\s*([\d,]+)", t)
        if m: return int(round(_clean(m.group(1)) / 1.1))

    elif firm.startswith("율촌"):
        m = re.search(r"(?<!합)보수금\s*[:：]\s*([\d,]+)\s*원", t)
        if m: return _clean(m.group(1))

    elif firm == "SLP":
        m = re.search(r"법률\s*자문료\s*([\d,]+)", t)
        if m: return _clean(m.group(1))
        amounts = re.findall(r"₩\s*([\d,]+)", t)
        if amounts:
            try:
                total = _clean(amounts[-1])
                if total > 100_000: return total
            except Exception:
                pass

    elif firm in ("세종_인도네시아", "세종"):
        t_ns = t.replace(" ", "")
        # (2) 초과 자문료 "법률자문료(US$...) \ 28,034,104"
        m = re.search(r"법률자문료\s*\(US\$[^)]*\)\\?([\d,]+)", t_ns)
        if m: return _clean(m.group(1))
        m = re.search(r"법률자문료\\?([\d,]+)", t_ns)
        if m and "법률고문료" not in t_ns[:t_ns.find(m.group(0)) + 50]:
            return _clean(m.group(1))
        # (1) 정기: "법률고문료 \ 5,000,000"
        m = re.search(r"법률고문료\\([\d,]+)", t_ns)
        if m: return _clean(m.group(1))
        m = re.search(r"법률고문료\s*[₩￦W]?\s*([\d,]+)\s*\(10%\s*부가가치세\s*포함\)", t_ns)
        if m: return int(round(_clean(m.group(1)) / 1.1))
        m = re.search(r"청구\s*금액\s*[:：]?\s*([\d,]+)\s*원", t)
        if m: return _clean(m.group(1))
        m = re.search(r"자문료\s*합계\s*[:：]?\s*([\d,]+)\s*원", t)
        if m: return _clean(m.group(1))

    # 범용 폴백
    m = re.search(r"(?:소\s*계|공급가액?|보수금|자문료)\s*[￦₩W:：]?\s*([\d,]+)", t)
    if m:
        val = _clean(m.group(1))
        if val > 100_000: return val

    return None


def parse_dls_xlsx(buf):
    """DLS xlsx: '총합계' 셀 오른쪽 값 (청구본 기준)."""
    try:
        wb = openpyxl.load_workbook(buf, data_only=True)

        def sheet_priority(ws):
            t, tl = (ws.title or ""), (ws.title or "").lower()
            if "양식" in t: return -1
            score = 0
            if "청구본" in t: score += 4
            if "rate" in tl: score += 2
            return score

        sheets = sorted([ws for ws in wb.worksheets if sheet_priority(ws) >= 0],
                        key=sheet_priority, reverse=True)

        for ws in sheets:
            last_totals = []
            for row in ws.iter_rows(values_only=True):
                if not row: continue
                total_pos = [i for i, v in enumerate(row)
                             if v and ("총합계" in str(v) or "총 금액" in str(v))]
                if not total_pos: continue
                right = [float(v) for v in row[total_pos[-1] + 1:]
                         if isinstance(v, (int, float)) and v > 100_000]
                if right: last_totals = right
            if last_totals:
                return int(round(min(last_totals) if len(last_totals) >= 2 else last_totals[0]))

        # 폴백: TOTAL 컬럼 합산
        for ws in sheets:
            header_row = header_col = None
            for row in ws.iter_rows(values_only=False):
                for cell in row:
                    if cell.value and str(cell.value).strip().upper() == "TOTAL":
                        header_row, header_col = cell.row, cell.column
                        break
                if header_row: break
            if header_row and header_col:
                total = 0
                for r in ws.iter_rows(min_row=header_row + 1, min_col=header_col,
                                      max_col=header_col, values_only=True):
                    v = r[0]
                    if isinstance(v, (int, float)) and v > 0:
                        total += int(v)
                if total > 100_000: return int(round(total))
        return None
    except Exception:
        return None


def parse_xlsx_amount(buf):
    """범용 xlsx 파싱."""
    try:
        wb = openpyxl.load_workbook(buf, data_only=True)
        best = 0
        for ws in wb.worksheets:
            if "양식" in (ws.title or ""): continue
            for row in ws.iter_rows(values_only=False):
                for cell in row:
                    if cell.value and "총합계" in str(cell.value):
                        for other in row:
                            v = other.value
                            if isinstance(v, (int, float)) and v > 10_000:
                                best = max(best, int(v))
        return best if best > 0 else None
    except Exception:
        return None


# ============================================================
# 파일 1개 파싱 (병렬 실행용)
# ============================================================
def parse_single_file(drive, firm, file_info):
    """파일 1개 파싱 → {로펌, 연도, 월, 금액, 파일명, 링크, modifiedTime}."""
    fname = file_info["name"]
    result = {
        "로펌": firm,
        "파일명": fname,
        "링크": file_info.get("webViewLink", ""),
        "modifiedTime": file_info.get("modifiedTime", ""),
        "파일날짜": extract_file_date(fname),
    }

    amount = None
    pdf_month = None

    try:
        if fname.lower().endswith(".pdf"):
            buf = download_file(drive, file_info["id"])
            with pdfplumber.open(buf) as pdf:
                text = "\n".join((p.extract_text() or "") for p in pdf.pages)
            pdf_month = extract_month_from_pdf_text(text)
            amount = parse_pdf_amount(text, firm)
        elif fname.lower().endswith(".xlsx"):
            buf = download_file(drive, file_info["id"])
            amount = parse_dls_xlsx(buf) if firm == "DLS" else parse_xlsx_amount(buf)
    except Exception as e:
        result["오류"] = str(e)
        return result

    # 월 결정: PDF 본문 → 파일명
    month_info = pdf_month or extract_month_from_name(fname)
    if not month_info:
        result["오류"] = "월 추출 실패"
        return result

    year, month = month_info
    result["연도"] = year
    result["월"] = month
    result["기간"] = f"{year}-{month:02d}"
    result["금액"] = amount

    return result


# ============================================================
# Drive 영속 캐시 (ROOT_FOLDER에 parsed_cache.json 저장)
# ============================================================
def find_cache_file(drive):
    """ROOT_FOLDER_ID 아래에서 parsed_cache.json 찾기."""
    try:
        resp = drive.files().list(
            q=f"'{ROOT_FOLDER_ID}' in parents and name = '{CACHE_FILE_NAME}' and trashed = false",
            fields="files(id, modifiedTime)",
        ).execute()
        files = resp.get("files", [])
        return files[0] if files else None
    except Exception:
        return None


def load_cache_from_drive(drive):
    """캐시 파일 로드. 없으면 {} 반환."""
    try:
        f = find_cache_file(drive)
        if not f: return {}
        buf = download_file(drive, f["id"])
        return json.loads(buf.read().decode("utf-8"))
    except Exception:
        return {}


def save_cache_to_drive(drive, cache):
    """캐시 파일 Drive에 업로드/업데이트."""
    try:
        data = json.dumps(cache, ensure_ascii=False, indent=2, default=str)
        media = MediaIoBaseUpload(io.BytesIO(data.encode("utf-8")),
                                  mimetype="application/json", resumable=False)
        existing = find_cache_file(drive)
        if existing:
            drive.files().update(fileId=existing["id"], media_body=media).execute()
        else:
            drive.files().create(
                body={"name": CACHE_FILE_NAME, "parents": [ROOT_FOLDER_ID]},
                media_body=media, fields="id",
            ).execute()
        return True
    except Exception:
        return False


# ============================================================
# 전체 데이터 수집 (캐시 + 병렬)
# ============================================================
def apply_overrides(records):
    """edge case 오버라이드 적용."""
    for r in records:
        fname = r.get("파일명", "")
        firm = r.get("로펌", "")
        for ov in MANUAL_2026_OVERRIDES:
            if ov["파일명_힌트"] in fname and firm == ov["로펌"]:
                r["연도"] = ov["지정_연도"]
                r["월"] = ov["지정_월"]
                r["기간"] = f"{ov['지정_연도']}-{ov['지정_월']:02d}"
                break
    return records


@st.cache_data(ttl=3600, show_spinner=False)
def collect_invoices():
    """
    Drive 전체 스캔 → 캐시에 없는 신규/변경 파일만 병렬 파싱.
    반환: (records, errors, stats)
    """
    drive, _ = get_services()
    cache = load_cache_from_drive(drive)
    errors = []
    stats = {"cached": 0, "new": 0, "failed": 0}

    # 1. 전체 폴더 스캔 (로펌별)
    firm_folders = [f for f in list_folder(drive, ROOT_FOLDER_ID)
                    if f["mimeType"] == "application/vnd.google-apps.folder"]

    all_files = []  # [(firm, file_info), ...]
    for folder in firm_folders:
        firm = get_display_name(folder["name"])
        contents = list_folder(drive, folder["id"])
        sub_folders = [c for c in contents if c["mimeType"] == "application/vnd.google-apps.folder"]
        direct = [c for c in contents if c["mimeType"] != "application/vnd.google-apps.folder"]

        for inv in select_invoices(direct):
            all_files.append((firm, inv))
        for sf in sub_folders:
            sf_files = [f for f in list_folder(drive, sf["id"])
                        if f["mimeType"] != "application/vnd.google-apps.folder"]
            for inv in select_invoices(sf_files):
                all_files.append((firm, inv))

    # 2. 캐시 체크 (file_id + modifiedTime)
    to_parse = []
    for firm, f in all_files:
        key = f["id"]
        if key in cache and cache[key].get("modifiedTime") == f.get("modifiedTime"):
            stats["cached"] += 1
        else:
            to_parse.append((firm, f))

    # 3. 신규 파일 순차 파싱 (Streamlit Cloud 1GB 메모리 한도 때문)
    #    파일 하나 끝낼 때마다 명시적 gc.collect()로 pdfplumber 버퍼 즉시 해제
    #    10개씩 처리 후 중간 캐시 저장 (크래시 발생 시 진척 보존)
    if to_parse:
        for i, (firm, f) in enumerate(to_parse):
            try:
                result = parse_single_file(drive, firm, f)
                if "오류" in result:
                    errors.append(f"[{firm}] {result['오류']}: {f['name']}")
                    stats["failed"] += 1
                else:
                    cache[f["id"]] = result
                    stats["new"] += 1
            except Exception as e:
                errors.append(f"[{firm}] 파싱 예외: {f['name']} ({e})")
                stats["failed"] += 1
            finally:
                gc.collect()  # pdfplumber/openpyxl 메모리 즉시 해제

            # 10개마다 캐시 중간 저장 (크래시 대비)
            if (i + 1) % 10 == 0:
                save_cache_to_drive(drive, cache)

        # 캐시 최종 저장
        save_cache_to_drive(drive, cache)

    # 4. 유효 레코드만 추출 (삭제된 파일 제외)
    valid_ids = {f["id"] for _, f in all_files}
    records = [{**v, "파일ID": k} for k, v in cache.items()
               if k in valid_ids and v.get("금액", 0) > 0 and v.get("기간")]

    # 5. edge case 오버라이드
    records = apply_overrides(records)

    # 6. 로펌+월 중복 제거 (파일명 날짜 최신 우선)
    if records:
        df = pd.DataFrame(records)
        df = df.sort_values(["파일날짜"], ascending=False)
        df = df.drop_duplicates(subset=["로펌", "기간"], keep="first")
        records = df.to_dict("records")

    # 7. 표시용 필드
    for r in records:
        r["표시기간"] = r["기간"]
        r["표시연도"] = r["연도"]
        r["표시월"] = r["월"]

    return records, errors, stats


@st.cache_data(ttl=86400, show_spinner=False)
def collect_2025_manual():
    """2025년 수동 입력 데이터."""
    records = []
    for firm, months in MANUAL_2025.items():
        for month, amount in months.items():
            if not amount or amount <= 0: continue
            link = MANUAL_2025_LINKS.get(firm, {}).get(month, "")
            records.append({
                "로펌": firm, "연도": 2025, "월": month,
                "기간": f"2025-{month:02d}",
                "표시기간": f"2025-{month:02d}",
                "표시연도": 2025, "표시월": month,
                "금액": amount,
                "파일명": f"2025-{month:02d} {firm} 정기자문료",
                "링크": link,
            })
    return records


# ============================================================
# 법무비용 시트 교차검증
# ============================================================
@st.cache_data(ttl=3600, show_spinner=False)
def load_sheet_totals(year):
    """
    법무비용 시트에서 연도별 지급월 합계 로드.
    반환: {로펌: {지급월: 금액}} (대략 추정, 정확한 매핑 아님)
    """
    try:
        _, sheets = get_services()
        resp = sheets.spreadsheets().values().get(
            spreadsheetId=LEGAL_COST_SHEET_ID,
            range=f"'{year}년'",
        ).execute()
        return resp.get("values", [])
    except Exception:
        return []


def cross_validate(records, year):
    """
    파싱 금액 vs 시트 지급 금액 교차검증.
    로펌별 연간 총액을 비교 (지급월 ≠ 자문월이라 월별 매칭은 어려움).
    반환: [{로펌, 파싱합계, 시트합계, 차이, 상태}]
    """
    sheet_rows = load_sheet_totals(year)
    if not sheet_rows:
        return []

    # 파싱 합계 (로펌별)
    parsed_totals = {}
    for r in records:
        if r["표시연도"] != year: continue
        parsed_totals[r["로펌"]] = parsed_totals.get(r["로펌"], 0) + r["금액"]

    # 시트에서 로펌별 숫자 찾기 (휴리스틱: 로펌명이 들어간 행의 숫자 합산)
    sheet_totals = {}
    firm_names = list(parsed_totals.keys()) + ["대륙아주", "디.엘.에스", "에스엘파트너스", "세종_인니"]
    for row in sheet_rows:
        if not row: continue
        row_text = " ".join(str(c) for c in row)
        for firm in firm_names:
            if firm in row_text:
                std_firm = {"대륙아주": "D&A", "디.엘.에스": "DLS",
                            "에스엘파트너스": "SLP", "세종_인니": "세종_인도네시아"}.get(firm, firm)
                for c in row:
                    try:
                        v = float(str(c).replace(",", ""))
                        if v > 100_000:
                            sheet_totals[std_firm] = sheet_totals.get(std_firm, 0) + int(v)
                    except (ValueError, TypeError):
                        pass
                break

    results = []
    all_firms = set(parsed_totals.keys()) | set(sheet_totals.keys())
    for firm in sorted(all_firms):
        p = parsed_totals.get(firm, 0)
        s = sheet_totals.get(firm, 0)
        diff = p - s
        if p == 0 and s == 0: continue
        status = "일치" if abs(diff) < 100_000 else ("파싱>시트" if diff > 0 else "시트>파싱")
        results.append({
            "로펌": firm, "파싱합계": p, "시트합계": s,
            "차이": diff, "상태": status,
        })
    return results


# ============================================================
# UI 헬퍼
# ============================================================
def apply_custom_css():
    st.markdown("""
    <style>
    html, body, [class*="css"] { font-size: 16px; }
    div[data-testid="stMetric"] {
        background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%);
        border-radius: 12px; padding: 16px 20px;
        border-left: 4px solid #1B4F72;
    }
    div[data-testid="stMetric"] label { font-size: 0.95rem !important; color: #495057; }
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] {
        font-size: 1.6rem !important; font-weight: 700; color: #1B4F72;
    }
    section[data-testid="stSidebar"] { background: #f8f9fa; }
    span[data-baseweb="tag"] { background-color: #5a5a5a !important; }
    span[data-baseweb="tag"] span { color: white !important; }
    </style>
    """, unsafe_allow_html=True)


def check_password():
    if st.session_state.get("password_correct", False):
        return True
    expected = st.secrets.get("DASHBOARD_PASSWORD", "dw2026")
    st.title("🔒 정기자문 비용 현황")
    st.caption("대웅 법무1팀 · 접근 인증")
    pw = st.text_input("비밀번호", type="password", key="pw_input")
    if st.button("확인", type="primary"):
        if pw == expected:
            st.session_state["password_correct"] = True
            st.rerun()
        else:
            st.error("비밀번호가 일치하지 않습니다.")
    return False


def render_contract_alerts():
    """사이드바 계약 확인 섹션."""
    alerts = get_contract_alerts()
    urgent = sum(1 for a in alerts if a[3] in ("긴급", "재협상필요"))
    renewal = sum(1 for a in alerts if a[3] == "자동연장")
    warn = sum(1 for a in alerts if a[3] == "주의")

    hdr = "#### 🔔 계약 확인"
    parts = []
    if urgent > 0: parts.append(f"<span style='color:#C0392B;'>{urgent}건 긴급</span>")
    if renewal > 0: parts.append(f"<span style='color:#D35400;'>{renewal}건 자동연장</span>")
    if warn > 0: parts.append(f"<span style='color:#B7950B;'>{warn}건 주의</span>")
    if parts:
        hdr += " (" + " · ".join(parts) + ")"
    st.markdown(hdr, unsafe_allow_html=True)

    order = {"재협상필요": 0, "긴급": 1, "자동연장": 2, "주의": 3, "여유": 4}
    sorted_alerts = sorted(alerts, key=lambda x: (order[x[3]], x[2] if x[2] is not None else 9999))

    expanded = (urgent + renewal + warn) > 0
    with st.expander("계약 만료·의사표시 마감", expanded=expanded):
        for c, d_end, d_notice, grade, renewals in sorted_alerts:
            color = {"재협상필요": "#C0392B", "긴급": "#C0392B", "자동연장": "#D35400",
                     "주의": "#B7950B", "여유": "#7B7D7D"}[grade]
            emoji = {"재협상필요": "🔴", "긴급": "🔴", "자동연장": "🟠",
                     "주의": "🟡", "여유": "🟢"}[grade]

            badge = ""
            if grade == "재협상필요":
                badge = f" <b>[재협상 필요 · 자동연장 {renewals}회]</b>"
            elif grade == "자동연장":
                badge = f" <b>[자동연장 {renewals}회]</b>"

            if c["구분"] == "미체결":
                body = (f"<div style='padding:4px 0; border-bottom:1px solid #eee;'>"
                        f"<div style='color:{color}; font-weight:600; font-size:13px;'>"
                        f"{emoji} {c['로펌']} — <b>미체결</b></div>"
                        f"<div style='font-size:11px; color:#555;'>{c['자동연장']}</div>"
                        f"<div style='font-size:11px; color:#888;'>담당: {c['컨택']}</div>"
                        f"</div>")
            elif c["종료"] is None:
                body = (f"<div style='padding:4px 0; border-bottom:1px solid #eee;'>"
                        f"<div style='color:{color}; font-weight:600; font-size:13px;'>"
                        f"{emoji} {c['로펌']} ({c['구분']})</div>"
                        f"<div style='font-size:11px; color:#555;'>{c['자동연장']}</div>"
                        f"</div>")
            else:
                orig_end = c["종료"]
                cyc = extract_cycle_months(c["자동연장"])
                if renewals > 0 and cyc:
                    eff_end = (date.fromisoformat(orig_end)
                               + relativedelta(months=cyc * renewals)).isoformat()
                else:
                    eff_end = orig_end
                eff_notice = (date.fromisoformat(eff_end) - timedelta(days=30)).isoformat()

                renewal_line = ""
                if renewals > 0:
                    renewal_line = (f"<div style='font-size:11px; color:#D35400;'>"
                                    f"⚠ 원 종료: {orig_end} → 자동연장 {renewals}회</div>")

                body = (f"<div style='padding:4px 0; border-bottom:1px solid #eee;'>"
                        f"<div style='color:{color}; font-weight:600; font-size:13px;'>"
                        f"{emoji} {c['로펌']} ({c['구분']}){badge}</div>"
                        f"{renewal_line}"
                        f"<div style='font-size:11px;'>현재 유효 종료: <b>{eff_end}</b> ({d_end}일)</div>"
                        f"<div style='font-size:11px;'>다음 의사표시 마감: <b>{eff_notice}</b> ({d_notice}일)</div>"
                        f"<div style='font-size:10px; color:#888;'>{c['자동연장']}</div>"
                        f"</div>")
            st.markdown(body, unsafe_allow_html=True)


# ============================================================
# 메인
# ============================================================
def main():
    if not check_password():
        st.stop()

    apply_custom_css()

    st.title("⚖️ 정기자문 비용 현황")
    st.caption("대웅 법무1팀 · 구글 드라이브 인보이스 자동 집계 (캐시 기반)")

    # ---- 데이터 로드 ----
    with st.spinner("📂 데이터 로딩 중... (캐시된 파일은 스킵)"):
        records_2026, errors, stats = collect_invoices()
        records_2025 = collect_2025_manual()
        records = records_2026 + records_2025

    if not records:
        st.error("인보이스 데이터를 찾을 수 없습니다.")
        if errors:
            with st.expander("⚠️ 오류 상세"):
                for e in errors: st.text(e)
        st.stop()

    df = pd.DataFrame(records)

    # ---- 사이드바 ----
    with st.sidebar:
        st.markdown("""
        <div style="padding:8px 0 4px 0; border-bottom:1px solid #dee2e6; margin-bottom:12px;">
            <div style="font-size:20px; font-weight:700; color:#1B4F72;">⚖️ 정기자문 비용</div>
            <div style="font-size:13px; color:#6c757d;">대웅 법무1팀</div>
        </div>
        """, unsafe_allow_html=True)

        st.markdown("#### 🔍 필터")
        years = sorted(df["표시연도"].unique())
        sel_year = st.selectbox("연도", years, index=len(years) - 1, key="sel_year")

        all_firms = order_firms(df["로펌"].unique())
        if "sel_firms" not in st.session_state:
            st.session_state["sel_firms"] = all_firms
        sel_firms = st.multiselect("로펌", all_firms, key="sel_firms")

        # 로펌 태그 색상
        css_parts = ["<style>"]
        for firm, color in FIRM_COLORS.items():
            css_parts.append(
                f'[data-baseweb="tag"]:has([aria-label*="{firm}"]),'
                f'[data-baseweb="tag"]:has([title="{firm}"]) {{'
                f'background-color:{color} !important; color:#2C3E50 !important;}}'
            )
        css_parts.append("</style>")
        st.markdown("\n".join(css_parts), unsafe_allow_html=True)

        st.divider()
        render_contract_alerts()

        st.divider()
        st.markdown("#### ⚙️ 기타")
        col1, col2 = st.columns(2)
        with col1:
            if st.button("🔄 새로고침", use_container_width=True,
                         help="Drive에서 최신 파일 다시 확인 (캐시는 유지)"):
                st.cache_data.clear()
                st.rerun()
        with col2:
            if st.button("🗑 캐시 초기화", use_container_width=True,
                         help="전체 재파싱 (시간 오래 걸림)"):
                try:
                    drive, _ = get_services()
                    f = find_cache_file(drive)
                    if f:
                        drive.files().delete(fileId=f["id"]).execute()
                    st.cache_data.clear()
                    st.rerun()
                except Exception as e:
                    st.error(f"캐시 삭제 실패: {e}")

        # 파싱 통계
        st.caption(
            f"📊 캐시 {stats['cached']}건 재사용 · 신규 파싱 {stats['new']}건"
            + (f" · 실패 {stats['failed']}건" if stats['failed'] else "")
        )

        if errors:
            with st.expander(f"⚠️ 파싱 이슈 ({len(errors)}건)"):
                for e in errors: st.caption(e)

    # ---- 필터 적용 ----
    fdf = df[(df["표시연도"] == sel_year) & (df["로펌"].isin(sel_firms))].copy()
    if fdf.empty:
        st.warning("선택한 조건에 해당하는 데이터가 없습니다.")
        st.stop()

    firms_sorted = order_firms(fdf["로펌"].unique())

    # ---- KPI ----
    period_totals = fdf.groupby("표시기간")["금액"].sum()
    all_periods = sorted(fdf["표시기간"].unique())
    period_from, period_to = all_periods[0], all_periods[-1]

    st.markdown(f"""
    <div style="background:#eaf3fb; padding:10px 16px; border-radius:8px;
                border-left:4px solid #1B4F72; margin-bottom:12px; font-size:15px;">
        📅 <b>조회 기간</b>: {period_from} ~ {period_to} &nbsp;·&nbsp; 총 {len(period_totals)}개월
    </div>
    """, unsafe_allow_html=True)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("총 비용 (VAT 제외)", f"₩{fdf['금액'].sum():,.0f}",
              help=f"{period_from} ~ {period_to}")
    c2.metric("월평균", f"₩{period_totals.mean():,.0f}" if len(period_totals) else "-",
              help=f"구간 {len(period_totals)}개월")
    peak_period = period_totals.idxmax() if len(period_totals) else "-"
    peak_amount = period_totals.max() if len(period_totals) else 0
    c3.metric("최고 지출월", str(peak_period),
              help=f"₩{peak_amount:,.0f}")
    c4.metric("활성 로펌", f"{fdf['로펌'].nunique()}곳")

    st.divider()

    # ---- 최근 2개월 요약 ----
    latest_period_global = sorted(df["표시기간"].unique(), reverse=True)[0] if not df.empty else None
    all_periods_desc = sorted(fdf["표시기간"].unique(), reverse=True)

    if "recent_offset" not in st.session_state:
        st.session_state["recent_offset"] = 0
    max_off = max(0, len(all_periods_desc) - 2)
    off = min(st.session_state["recent_offset"], max_off)
    display_months = all_periods_desc[off:off + 2]

    _, col_prev, col_next = st.columns([12, 1, 1])
    with col_prev:
        if st.button("◀", disabled=off >= max_off, use_container_width=True, key="prev"):
            st.session_state["recent_offset"] = off + 1
            st.rerun()
    with col_next:
        if st.button("▶", disabled=off <= 0, use_container_width=True, key="next"):
            st.session_state["recent_offset"] = off - 1
            st.rerun()

    html = ['<table style="width:100%; border-collapse:collapse; font-size:15px; table-layout:fixed;">']
    html.append('<tr style="background:#f1f3f5; border-bottom:2px solid #dee2e6;">')
    html.append('<th style="padding:10px; text-align:center;">비용발생월</th>')
    for firm in firms_sorted:
        html.append(f'<th style="padding:10px; text-align:center;">{firm}</th>')
    html.append('<th style="padding:10px; text-align:center; background:#dee2e6;">총 금액</th></tr>')

    for period in display_months:
        is_latest = (period == latest_period_global)
        bg = "background:#FFF9C4;" if is_latest else ""
        fw = "700" if is_latest else "500"
        html.append(f'<tr style="border-bottom:1px solid #dee2e6; {bg}">')
        html.append(f'<td style="padding:10px; font-weight:{fw}; text-align:center;">{period}</td>')
        row_total = 0
        for firm in firms_sorted:
            row_data = fdf[(fdf["로펌"] == firm) & (fdf["표시기간"] == period)]
            if not row_data.empty:
                amt = row_data["금액"].sum()
                link = row_data.iloc[0]["링크"]
                row_total += amt
                if link:
                    html.append(f'<td style="padding:10px; text-align:center; font-weight:{fw};">'
                                f'<a href="{link}" target="_blank" style="color:#1B4F72; text-decoration:none;">₩{amt:,.0f}</a></td>')
                else:
                    html.append(f'<td style="padding:10px; text-align:center; font-weight:{fw};">₩{amt:,.0f}</td>')
            else:
                html.append('<td style="padding:10px; text-align:center; color:#ccc;">-</td>')
        html.append(f'<td style="padding:10px; text-align:center; font-weight:700; color:#1B4F72; background:#E9ECEF;">₩{row_total:,.0f}</td></tr>')
    html.append('</table>')
    st.markdown("".join(html), unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)
    st.divider()

    # ---- 막대 차트 ----
    chart_df = fdf.groupby(["표시기간", "로펌"], as_index=False)["금액"].sum()
    periods_sorted = sorted(chart_df["표시기간"].unique())

    fig = go.Figure()
    chart_firms = [f for f in firms_sorted if f in chart_df["로펌"].unique()]
    for firm in chart_firms:
        fd = chart_df[chart_df["로펌"] == firm]
        fig.add_trace(go.Bar(
            x=fd["표시기간"], y=fd["금액"], name=firm,
            marker_color=FIRM_COLORS.get(firm, "#95A5A6"),
            text=fd["금액"].apply(lambda v: f"{v/10_000:,.0f}만"),
            textposition="outside", textfont=dict(size=13, color="#212529"),
            cliponaxis=False,
            hovertemplate="%{x}<br>%{fullData.name}: ₩%{y:,.0f}<extra></extra>",
        ))

    cat_totals = chart_df.groupby("표시기간")["금액"].sum()
    xticktext = [f"{cat}<br><b>(합계 ₩{cat_totals.get(cat, 0)/10_000:,.0f}만)</b>"
                 for cat in periods_sorted]

    y_max = float(chart_df["금액"].max()) if not chart_df.empty else 0
    fig.update_layout(
        barmode="group",
        xaxis=dict(title="월", type="category", categoryorder="array",
                   categoryarray=periods_sorted, tickvals=periods_sorted,
                   ticktext=xticktext, tickfont=dict(size=13)),
        yaxis=dict(title="금액 (원)", tickformat=",", tickfont=dict(size=13),
                   range=[0, y_max * 1.25] if y_max > 0 else None),
        legend=dict(orientation="h", y=-0.22, x=0.5, xanchor="center", font=dict(size=14)),
        height=560, margin=dict(t=30, b=100), template="plotly_white",
    )
    st.plotly_chart(fig, use_container_width=True)

    # ---- 피벗 테이블 (st.dataframe) ----
    st.subheader("📊 로펌별 월별 합계")
    pivot = fdf.pivot_table(values="금액", index="로펌", columns="표시기간",
                            aggfunc="sum", fill_value=0,
                            margins=True, margins_name="합계")
    cols = sorted([c for c in pivot.columns if c != "합계"]) + ["합계"]
    pivot = pivot.reindex(columns=cols)
    row_order = [f for f in firms_sorted if f in pivot.index] + (["합계"] if "합계" in pivot.index else [])
    pivot = pivot.reindex(index=row_order)

    st.dataframe(
        pivot.style.format("₩{:,.0f}").map(
            lambda v: "color: #ccc" if v == 0 else "", subset=pivot.columns
        ),
        use_container_width=True,
    )

    # ---- 교차검증 ----
    st.markdown("<div style='height:2rem'></div>", unsafe_allow_html=True)
    st.subheader("🔍 시트 교차검증")
    st.caption("법무비용 시트 지급 금액 vs 파싱 자문 금액 (연간 총액 기준 · 지급 ≠ 자문이라 월별은 비교 어려움)")

    validation = cross_validate(records, sel_year)
    if validation:
        vdf = pd.DataFrame(validation)
        vdf["파싱합계"] = vdf["파싱합계"].apply(lambda x: f"₩{x:,.0f}")
        vdf["시트합계"] = vdf["시트합계"].apply(lambda x: f"₩{x:,.0f}")
        vdf["차이"] = vdf["차이"].apply(lambda x: f"₩{x:+,.0f}" if x else "₩0")

        def color_status(val):
            if val == "일치": return "color: #2E7D32"
            return "color: #D35400"

        st.dataframe(
            vdf.style.map(color_status, subset=["상태"]),
            use_container_width=True, hide_index=True,
        )
    else:
        st.info("교차검증 데이터 없음")

    # ---- 상세 내역 ----
    st.markdown("<div style='height:2rem'></div>", unsafe_allow_html=True)
    st.subheader("📋 상세 내역")

    fc1, fc2 = st.columns(2)
    with fc1:
        detail_firms = st.multiselect("로펌 필터", firms_sorted, default=firms_sorted, key="detail_firm")
    with fc2:
        all_months = sorted(fdf["표시기간"].unique(), reverse=True)
        if "detail_months" not in st.session_state:
            st.session_state["detail_months"] = all_months
        detail_months = st.multiselect("월 필터", all_months, key="detail_months")

    tbl = fdf[
        (fdf["로펌"].isin(detail_firms)) & (fdf["표시기간"].isin(detail_months))
    ][["로펌", "표시기간", "금액", "파일명", "링크"]].copy()
    tbl = tbl.sort_values(["표시기간", "로펌"], ascending=[False, True]).reset_index(drop=True)
    tbl["금액(VAT제외)"] = tbl["금액"].apply(lambda x: f"₩{x:,.0f}")
    tbl = tbl.drop(columns=["금액"]).rename(columns={"표시기간": "비용발생월"})

    st.dataframe(
        tbl,
        column_config={
            "링크": st.column_config.LinkColumn("PDF", display_text="📄 열기"),
            "파일명": st.column_config.TextColumn("파일명", width="large"),
        },
        hide_index=True, use_container_width=True,
    )


# ============================================================
# 실행
# ============================================================
if __name__ == "__main__":
    main()
