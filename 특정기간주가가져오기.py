# 종목명이 다르면 업데이트 치는거 KRX1.xlsx의 파일을 업데이트 하는 것

import requests
import os
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl import load_workbook

# ==========================================
# [설정] 엑셀 셀 위치 및 API 키
# ==========================================
API_KEY = "4DE08B1B08A74F11A8B212A8CCD202631A2DC78C"     # 인증키
FILE_NAME = "KRX1.xlsx"        # 파일명
SHEET_NAME = "Sheet1"         # 시트명

# 설정값이 입력된 셀 주소
CELL_START_DATE = "S1"        # V1 (시작일)
CELL_END_DATE   = "S2"        # V2 (종료일)
CELL_TARGET_STOCK = "S3"      # V3 (종목명)

# 관리할 컬럼명 (초기화 및 저장 대상)
TARGET_COLUMNS = [
    "기준일자", "종목코드", "종목명", "시장구분", "소속부", 
    "종가", "대비", "등락률", "시가", "고가", "저가", 
    "거래량", "거래대금", "시가총액", "상장주식수"
]
# ==========================================

def get_config(ws, c_v1, c_v2, c_v3):
    """엑셀 설정값 읽기"""
    v1 = ws[c_v1].value
    v2 = ws[c_v2].value
    v3 = ws[c_v3].value
    
    def clean(val):
        if val is None: return ""
        if isinstance(val, datetime): return val.strftime("%Y%m%d")
        return str(val).strip().replace("-", "").replace(".", "")

    return clean(v1), clean(v2), str(v3).strip() if v3 else ""

def fetch_one_day(api_key, stock_name, date_dt):
    """하루치 데이터 조회 (병렬 처리용)"""
    url = "https://data-dbg.krx.co.kr/svc/apis/sto/stk_bydd_trd"
    headers = {"Content-Type": "application/json", "AUTH_KEY": api_key}
    date_str = date_dt.strftime("%Y%m%d")
    try:
        res = requests.get(url, headers=headers, params={"basDd": date_str}, timeout=10)
        if res.status_code == 200:
            data = res.json().get("OutBlock_1", [])
            target = [x for x in data if x['ISU_NM'] == stock_name]
            if target:
                item = target[0]
                return {
                    "기준일자": date_dt.strftime("%Y-%m-%d"),
                    "종목코드": item["ISU_CD"], "종목명": item["ISU_NM"],
                    "시장구분": item["MKT_NM"], "소속부": item["SECT_TP_NM"],
                    "종가": int(item["TDD_CLSPRC"].replace(',', '')),
                    "대비": int(item["CMPPREVDD_PRC"].replace(',', '')),
                    "등락률": float(item["FLUC_RT"].replace(',', '')),
                    "시가": int(item["TDD_OPNPRC"].replace(',', '')),
                    "고가": int(item["TDD_HGPRC"].replace(',', '')),
                    "저가": int(item["TDD_LWPRC"].replace(',', '')),
                    "거래량": int(item["ACC_TRDVOL"].replace(',', '')),
                    "거래대금": int(item["ACC_TRDVAL"].replace(',', '')),
                    "시가총액": int(item["MKTCAP"].replace(',', '')),
                    "상장주식수": int(item["LIST_SHRS"].replace(',', ''))
                }
    except Exception:
        pass
    return None

def get_krx_data(api_key, stock_name, start_date, end_date):
    """API 데이터 가져오기 (주말 제외 + 병렬 요청)"""
    print(f"📡 API 데이터 요청 중... ({stock_name}, {start_date}~{end_date})")
    try:
        curr = datetime.strptime(start_date, "%Y%m%d")
        end = datetime.strptime(end_date, "%Y%m%d")
    except ValueError:
        print("❌ 날짜 형식이 잘못되었습니다.")
        return []

    # 주말 제외한 날짜 목록 생성
    dates = []
    while curr <= end:
        if curr.weekday() < 5:  # 월~금만
            dates.append(curr)
        curr += timedelta(days=1)

    print(f"📅 조회 대상: {len(dates)}일 (주말 제외)")

    result_list = []
    # 10개씩 병렬 요청
    with ThreadPoolExecutor(max_workers=10) as executor:
        futures = {executor.submit(fetch_one_day, api_key, stock_name, d): d for d in dates}
        done = 0
        for future in as_completed(futures):
            done += 1
            if done % 20 == 0 or done == len(dates):
                print(f"  진행중... {done}/{len(dates)}")
            result = future.result()
            if result:
                result_list.append(result)

    # 날짜순 정렬
    result_list.sort(key=lambda x: x["기준일자"])
    return result_list

def run_process():
    if not os.path.exists(FILE_NAME):
        print(f"❌ 파일이 없습니다: {FILE_NAME}")
        return

    # 1. 엑셀 파일 로드
    wb = load_workbook(FILE_NAME)
    if SHEET_NAME not in wb.sheetnames:
        print(f"❌ 시트가 없습니다: {SHEET_NAME}")
        return
    ws = wb[SHEET_NAME]

    # 2. 설정값(V1, V2, V3) 읽기
    v1, v2, v3 = get_config(ws, CELL_START_DATE, CELL_END_DATE, CELL_TARGET_STOCK)
    if not v1 or not v2 or not v3:
        print("❌ 설정값(V1, V2, V3)을 읽지 못했습니다. 셀 위치를 확인하세요.")
        return

    print(f"📄 설정값 확인: '{v3}' (기간: {v1}~{v2})")

    # 3. 헤더 위치 찾기 ("종목명" 컬럼 찾기)
    header_map = {}
    for col_idx, cell in enumerate(ws[1], start=1):
        if cell.value in TARGET_COLUMNS:
            header_map[cell.value] = col_idx

    if "종목명" not in header_map:
        print("❌ '종목명' 헤더(C열 추정)를 찾을 수 없습니다.")
        return
    
    col_name_idx = header_map["종목명"]

    # ==========================================
    # [핵심 로직] 종목명 비교 (Check)
    # ==========================================
    # 첫 번째 데이터 행(2행)의 종목명을 확인합니다.
    first_data_name = ws.cell(row=2, column=col_name_idx).value
    current_stock_name = str(first_data_name).strip() if first_data_name else ""

    if current_stock_name == v3:
        print(f"✅ 현재 파일의 종목명이 '{v3}'와 일치합니다.")
        print("👉 프로세스를 즉시 종료합니다. (수정 없음)")
        return
    else:
        print(f"⚠️ 파일의 종목명('{current_stock_name}')이 '{v3}'와 다릅니다.")
        print("👉 기존 데이터를 삭제하고 새로 불러옵니다.")

    # ==========================================
    # [실행] 1. API 호출 -> 2. 전체 삭제 -> 3. 저장
    # ==========================================
    
    # 1. API 데이터 가져오기
    new_data_list = get_krx_data(API_KEY, v3, v1, v2)
    
    if not new_data_list:
        print("❌ API 조회 실패: 데이터를 가져오지 못했습니다. (기존 데이터 유지)")
        return

    # 2. 기존 데이터 '값'만 삭제 (Clear)
    print("🧹 기존 데이터 지우는 중...")
    max_row = ws.max_row
    # 데이터가 있는 행(2행)부터 끝까지 지정된 컬럼만 지움
    for r in range(2, max_row + 1):
        for col_name in TARGET_COLUMNS:
            if col_name in header_map:
                ws.cell(row=r, column=header_map[col_name]).value = None

    # 3. 새 데이터 입력
    print(f"📝 {len(new_data_list)}건의 데이터 입력 중...")
    for i, data in enumerate(new_data_list):
        row_idx = 2 + i
        for col_name, val in data.items():
            if col_name in header_map:
                ws.cell(row=row_idx, column=header_map[col_name]).value = val

    # 4. 저장
    try:
        wb.save(FILE_NAME)
        print(f"✅ 완료! '{v3}' 종목 데이터로 교체되었습니다.")
    except Exception as e:
        print(f"❌ 저장 실패 (파일이 열려있나요?): {e}")

if __name__ == "__main__":
    run_process()