import streamlit as st
import pandas as pd
import json
import os
import string
import re
from io import BytesIO
import io
import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill
from copy import copy
import zipfile

st.set_page_config(page_title="봉우리 발주 취합 시스템", layout="wide")

# --- 1. 설정 데이터 로드 및 초기화 (호환성 유지) ---
DB_FILE = "web_settings.json"

def load_settings():
    default_settings = {
        "input_mappings": {},
        "output_mapping": {
            "수취인명": "A", "수취인연락처": "B", "수취인주소": "E", 
            "수량": "F", "상품명": "D", "배송메세지": "H", 
            "주문자명": "J", "주문자연락처": "K", "취합업체": "M",
            "번호": "N", "보내는 주소": "O", "업체명2": "P"
        },
        "fixed_values": {
            "sender_address": "경기 남양주시 화도읍 답내리 220-2(디더블유대)",
            "courier_name": "롯데택배"
        },
        "google_sheet_url": ""
    }
    
    if os.path.exists(DB_FILE):
        with open(DB_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            for k, v in default_settings["output_mapping"].items():
                if k not in data.get("output_mapping", {}):
                    data.setdefault("output_mapping", {})[k] = v
            if "fixed_values" not in data:
                data["fixed_values"] = default_settings["fixed_values"]
            elif "courier_name" not in data["fixed_values"]:
                data["fixed_values"]["courier_name"] = "롯데택배"
            return data
    return default_settings

def save_settings(data):
    with open(DB_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

if 'settings' not in st.session_state:
    st.session_state.settings = load_settings()

# --- 알파벳 열 번호 변환 함수 ---
def col_to_num(col_str):
    if not col_str: return None
    clean_str = re.sub(r'[^A-Za-z]', '', str(col_str)).upper()
    if not clean_str: return None
    
    num = 0
    for c in clean_str:
        num = num * 26 + (ord(c) - ord('A') + 1)
    return num - 1

def num_to_col(n):
    if n is None or n < 0: return ""
    string_col = ""
    n += 1
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        string_col = chr(65 + remainder) + string_col
    return string_col

# --- [신규] 주문자명/주문자연락처 전용 입력 파싱 함수 ---
def parse_orderer_input(val_str):
    """
    입력 예시:
    - 'J' -> {'col': 9, 'fallback': ''} (기존처럼 열만 지정)
    - '봉우리' -> {'col': None, 'fallback': '봉우리'} (고정값만 지정)
    - 'J / 봉우리' 또는 'J, 봉우리' -> {'col': 9, 'fallback': '봉우리'} (J열 우선, 빈칸일 때 '봉우리')
    """
    if not val_str or not str(val_str).strip():
        return None
    s = str(val_str).strip()
    
    # '열알파벳 / 고정값' 또는 '열알파벳, 고정값' 형태인지 확인
    m = re.match(r'^([A-Za-z]{1,2})\s*[/,]\s*(.+)$', s)
    if m:
        return {"col": col_to_num(m.group(1)), "fallback": m.group(2).strip()}
    
    # 순수 영문 1~2글자면 열 번호로 인식
    if re.fullmatch(r'[A-Za-z]{1,2}', s):
        return {"col": col_to_num(s), "fallback": ""}
        
    # 그 외(한글, 숫자 등)는 고정값으로 인식
    return {"col": None, "fallback": s}


# --- [신규] .xlsx / .xls(.xls 자동 변환 포함) 워크북 로드 함수 ---
def load_workbook_any(uploaded_file):
    """
    업로드된 엑셀 파일(.xlsx 또는 .xls)을 openpyxl Workbook으로 반환합니다.
    - .xlsx: 원본 서식 그대로 load_workbook
    - .xls: xlrd로 데이터(및 가능하면 기본값)를 읽어 새 openpyxl Workbook으로 자동 변환
    """
    filename = uploaded_file.name.lower()
    uploaded_file.seek(0)
    if filename.endswith('.xls'):
        df_raw = pd.read_excel(uploaded_file, header=None, engine='xlrd', dtype=object)
        wb = Workbook()
        ws = wb.active
        for r_idx, row in enumerate(df_raw.itertuples(index=False), start=1):
            for c_idx, val in enumerate(row, start=1):
                if pd.isna(val):
                    ws.cell(row=r_idx, column=c_idx, value=None)
                else:
                    ws.cell(row=r_idx, column=c_idx, value=val)
        return wb, True  # (workbook, converted_from_xls)
    else:
        wb = openpyxl.load_workbook(uploaded_file, data_only=False)
        return wb, False

# --- 구글 시트 상품명 사전 불러오기 ---
@st.cache_data(ttl=60)
def load_product_dict(url):
    if not url: return {}
    try:
        df = pd.read_csv(url)
        return dict(zip(df.iloc[:, 0].astype(str).str.strip(), df.iloc[:, 1].astype(str).str.strip()))
    except Exception as e:
        st.error(f"구글 시트를 불러오는 데 실패했습니다: {e}")
        return {}

# --- 메인 화면 탭 구성 ---
st.title("🍎 봉우리 발주 취합 시스템 (Web Ver.)")

tab1, tab3, tab7, tab4, tab2, tab5, tab6 = st.tabs([
    "📦 대량 취합 실행", 
    "🚚 송장 정돈 및 검수",
    "🏷️ 업체별 송장 기입",
    "🔢 수량별 행 분리",
    "⚙️ 거래처 양식 관리", 
    "🛠️ 최종 출력 양식 관리", 
    "🔗 구글 시트 연동"
])

# ==========================================
# 탭 1: 대량 취합 실행 (취합 실패 파일 추적 안내 추가)
# ==========================================
with tab1:
    st.header("📦 엑셀 파일 대량 취합")
    
    uploaded_files = st.file_uploader("취합할 엑셀 파일들을 드래그해서 올려주세요", type=["xlsx", "xls"], accept_multiple_files=True)
    
    if 'deleted_files' not in st.session_state:
        st.session_state.deleted_files = set()

    if uploaded_files:
        st.write("---")
        comp_list = sorted(list(st.session_state.settings["input_mappings"].keys()))
        
        if 'file_order' not in st.session_state:
            st.session_state.file_order = []
        if 'last_uploaded_names' not in st.session_state:
            st.session_state.last_uploaded_names = set()

        current_names = {f.name for f in uploaded_files}
        if current_names != st.session_state.last_uploaded_names:
            st.session_state.file_order = [f for f in st.session_state.file_order if f in current_names]
            for f in uploaded_files:
                if f.name not in st.session_state.file_order:
                    st.session_state.file_order.append(f.name)
            st.session_state.last_uploaded_names = current_names
            st.session_state.deleted_files = st.session_state.deleted_files.intersection(current_names)
            
        file_dict = {f.name: f for f in uploaded_files}
        active_file_order = [fn for fn in st.session_state.file_order if fn not in st.session_state.deleted_files and fn in file_dict]

        if active_file_order:
            file_company_map = {}
            
            st.write("💡 **위아래 화살표(🔼/🔽)로 순서를 변경하고, 우측 [❌] 버튼으로 해당 파일을 목록에서 지울 수 있습니다.**")
            
            for i, fname in enumerate(active_file_order):
                col_btn, col_name, col_sel, col_del = st.columns([1, 4, 3, 1])
                
                with col_btn:
                    b1, b2 = st.columns(2)
                    with b1:
                        if st.button("🔼", key=f"up_{fname}") and i > 0:
                            prev_fname = active_file_order[i-1]
                            idx1 = st.session_state.file_order.index(fname)
                            idx2 = st.session_state.file_order.index(prev_fname)
                            st.session_state.file_order[idx1], st.session_state.file_order[idx2] = st.session_state.file_order[idx2], st.session_state.file_order[idx1]
                            st.rerun()
                    with b2:
                        if st.button("🔽", key=f"down_{fname}") and i < len(active_file_order) - 1:
                            next_fname = active_file_order[i+1]
                            idx1 = st.session_state.file_order.index(fname)
                            idx2 = st.session_state.file_order.index(next_fname)
                            st.session_state.file_order[idx1], st.session_state.file_order[idx2] = st.session_state.file_order[idx2], st.session_state.file_order[idx1]
                            st.rerun()
                with col_name:
                    st.write(f"📄 {fname}")
                with col_sel:
                    file_company_map[fname] = st.selectbox(f"{fname} 업체 선택", ["-- 선택 --"] + comp_list, key=f"sel_{fname}", label_visibility="collapsed")
                with col_del:
                    if st.button("❌", key=f"del_{fname}", help="이 파일을 리스트에서 지우기"):
                        st.session_state.deleted_files.add(fname)
                        st.rerun()
            
            st.write("")
            if st.button("🚀 취합 시작", type="primary", use_container_width=True):
                all_rows = []
                missing_products = set()
                failed_files = []   # 실패/오류 파일 기록 리스트
                success_files = []  # 성공 파일 기록 리스트
                
                prod_dict = load_product_dict(st.session_state.settings.get("google_sheet_url", ""))
                
                with st.spinner('파일을 병합하고 상품명을 변환하는 중...'):
                    for fname in active_file_order:
                        file = file_dict[fname]
                        comp = file_company_map.get(fname, "-- 선택 --")
                        if comp == "-- 선택 --":
                            failed_files.append((fname, "업체 미선택"))
                            continue
                        
                        m = st.session_state.settings["input_mappings"][comp]
                        
                        df = None
                        file.seek(0)
                        try:
                            df = pd.read_excel(file, header=None, engine='openpyxl')
                        except Exception:
                            try:
                                file.seek(0)
                                df = pd.read_excel(file, header=None, engine='xlrd')
                            except ImportError:
                                st.error("서버에 xlrd 부품이 없습니다. Streamlit 앱을 지웠다가 다시 만들어주세요!")
                                st.stop()
                            except Exception:
                                try:
                                    file.seek(0)
                                    html_data = file.getvalue().decode('utf-8', errors='ignore')
                                    dfs = pd.read_html(html_data)
                                    df = dfs[0]
                                except Exception:
                                    failed_files.append((fname, "파일 읽기 오류 (손상되거나 지원하지 않는 엑셀 포맷)"))
                                    continue
                        
                        if df is None or df.empty:
                            failed_files.append((fname, "데이터 내용이 비어있음"))
                            continue
                            
                        data_df = df.iloc[m['시작행'] - 1:]
                        file_valid_rows = 0
                        
                        for _, row in data_df.iterrows():
                            name_col = m['cols'].get('수취인명')
                            if name_col is None or name_col not in row.index or pd.isna(row[name_col]) or str(row[name_col]).strip() == "": 
                                continue
                            
                            row_data = {}
                            for field in st.session_state.settings["output_mapping"].keys():
                                if field in ["취합업체", "번호", "보내는 주소", "업체명2"]:
                                    continue
                                    
                                c = m['cols'].get(field)
                                
                                # [수정] 주문자명, 주문자연락처 전용 처리 (열 우선 + 빈칸일 때 고정값 / 또는 고정값 단독)
                                if field in ["주문자명", "주문자연락처"] and isinstance(c, dict):
                                    col_idx = c.get("col")
                                    fallback_val = c.get("fallback", "")
                                    cell_val = ""
                                    if col_idx is not None and col_idx in row.index:
                                        v = row[col_idx]
                                        cell_val = "" if pd.isna(v) else str(v).strip()
                                    row_data[field] = cell_val if cell_val != "" else fallback_val
                                else:
                                    # 기존 방식 그대로 유지
                                    if c is not None and isinstance(c, int) and c in row.index:
                                        v = row[c]
                                        row_data[field] = "" if pd.isna(v) else str(v).strip()
                                    else:
                                        row_data[field] = ""
                                    
                            row_data["취합업체"] = comp
                            
                            original_prod = row_data.get("상품명", "")
                            if original_prod:
                                if original_prod in prod_dict:
                                    row_data["상품명"] = prod_dict[original_prod]
                                else:
                                    missing_products.add(original_prod)
                                    row_data["상품명"] = original_prod
                                    row_data["_is_missing"] = True
                            
                            try:
                                q_idx = m['cols'].get('수량')
                                if q_idx is not None and q_idx in row.index:
                                    cnt = int(float(row[q_idx]))
                                else:
                                    cnt = 1
                            except: cnt = 1
                            
                            row_data["수량"] = 1
                            for _ in range(cnt):
                                all_rows.append(row_data.copy())
                                file_valid_rows += 1
                                
                        if file_valid_rows > 0:
                            success_files.append((fname, file_valid_rows))
                        else:
                            failed_files.append((fname, f"유효 데이터 0건 (설정된 시작행 {m['시작행']}행 이후로 '수취인명' 열 데이터를 찾을 수 없음)"))
                                
                if all_rows:
                    out_map = st.session_state.settings["output_mapping"]
                    
                    max_col_num = max([col_to_num(v) for v in out_map.values() if v])
                    final_cols = [num_to_col(i) for i in range(max_col_num + 1)]
                    final_df = pd.DataFrame(columns=final_cols)
                    
                    sender_address_text = st.session_state.settings.get("fixed_values", {}).get("sender_address", "")
                    
                    for idx, row_data in enumerate(all_rows):
                        excel_row_num = idx + 2
                        for field, target_col in out_map.items():
                            if target_col:
                                clean_col = re.sub(r'[^A-Za-z]', '', target_col).upper()
                                if clean_col:
                                    if field == "번호":
                                        val = idx + 1
                                    elif field == "보내는 주소":
                                        val = sender_address_text
                                    elif field == "업체명2":
                                        val = f"=M{excel_row_num}"
                                    else:
                                        val = row_data.get(field, "")
                                        
                                    final_df.loc[idx, clean_col] = val

                    new_headers = []
                    for col_letter in final_df.columns:
                        mapped_field = None
                        for field, target_col in out_map.items():
                            if target_col and re.sub(r'[^A-Za-z]', '', target_col).upper() == col_letter:
                                mapped_field = field
                                break
                                
                        if mapped_field:
                            new_headers.append(mapped_field)
                        else:
                            new_headers.append(col_letter)
                            
                    final_df.columns = new_headers
                    
                    output = BytesIO()
                    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                        final_df.to_excel(writer, index=False)
                        
                        workbook = writer.book
                        worksheet = writer.sheets['Sheet1']
                        orange_format = workbook.add_format({'bg_color': '#F4B084'})
                        
                        max_row = len(final_df)
                        max_col = len(final_df.columns) - 1
                        worksheet.autofilter(0, 0, max_row, max_col)
                        
                        prod_col_letter = out_map.get("상품명", "")
                        clean_prod_col = re.sub(r'[^A-Za-z]', '', prod_col_letter).upper()
                        prod_col_idx = col_to_num(clean_prod_col) if clean_prod_col else None
                        
                        if prod_col_idx is not None:
                            for idx, r_data in enumerate(all_rows):
                                if r_data.get("_is_missing"):
                                    worksheet.write(idx + 1, prod_col_idx, r_data.get("상품명", ""), orange_format)
                    
                    excel_data = output.getvalue()
                    
                    st.success(f"✅ 총 {len(all_rows)}건의 데이터 취합이 완료되었습니다! (성공 파일 {len(success_files)}개)")
                    
                    if failed_files:
                        st.error(f"⚠️ **다음 {len(failed_files)}개 파일은 취합에서 제외되었거나 실패했습니다:**")
                        for f_name, reason in failed_files:
                            st.write(f"• ❌ **{f_name}** ➡️ *사유: {reason}*")
                    
                    if missing_products:
                        st.warning("⚠️ 아래 상품명들은 구글 시트에 등록되지 않아 변환되지 않았습니다. 시트에 추가해주세요.")
                        st.code("\n".join(missing_products))
                    else:
                        st.info("✨ 모든 상품명이 완벽하게 변환되었습니다.")
                    
                    st.download_button(
                        label="💾 통합 엑셀 파일 다운로드",
                        data=excel_data,
                        file_name="발주취합완료.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )
                else:
                    st.error("❌ 유효한 데이터를 추출하지 못했습니다.")
                    if failed_files:
                        st.subheader("실패한 파일 상세 원인")
                        for f_name, reason in failed_files:
                            st.write(f"• ❌ **{f_name}** ➡️ *사유: {reason}*")

# ==========================================
# 탭 2: 거래처 양식 관리
# ==========================================
with tab2:
    st.header("⚙ 거래처(입력) 양식 관리")
    col_list, col_edit = st.columns([1, 2])
    
    comp_list = sorted(list(st.session_state.settings["input_mappings"].keys()))
    
    with col_list:
        st.subheader("등록된 업체 목록")
        selected_comp = st.selectbox("수정할 업체 선택 (새로 추가하려면 '신규 추가' 선택)", ["-- 신규 추가 --"] + comp_list)
        if selected_comp != "-- 신규 추가 --" and st.button("🗑️ 업체 삭제"):
            del st.session_state.settings["input_mappings"][selected_comp]
            save_settings(st.session_state.settings)
            st.rerun()
            
        st.write("---")
        st.subheader("📥 설정 파일 백업")
        current_settings_json = json.dumps(st.session_state.settings, ensure_ascii=False, indent=4)
        st.download_button(
            label="💾 현재 설정 파일(json) 다운로드",
            data=current_settings_json,
            file_name="web_settings.json",
            mime="application/json"
        )

    with col_edit:
        st.subheader("양식 상세 설정")
        
        default_comp_name = "" if selected_comp == "-- 신규 추가 --" else selected_comp
        default_start_row = 2
        if selected_comp != "-- 신규 추가 --":
            default_start_row = st.session_state.settings["input_mappings"].get(selected_comp, {}).get("시작행", 2)

        comp_name = st.text_input("업체명", value=default_comp_name, key=f"comp_name_{selected_comp}")
        start_row = st.number_input("데이터 시작 행 (숫자)", min_value=1, value=int(default_start_row), key=f"start_row_{selected_comp}")
        
        st.write("엑셀에서 데이터가 있는 열(A, B, C...) 알파벳을 입력하세요.")
        st.caption("💡 **주문자명 / 주문자연락처**는 고정값 설정이 가능합니다: ① **고정값만 입력** (예: `봉우리`) ② **열 + 빈칸일 때 고정값** (예: `J / 봉우리` 또는 `K, 010-1234-5678`)")
        
        exclude_fields = ["취합업체", "번호", "보내는 주소", "업체명2"]
        fields = [f for f in st.session_state.settings["output_mapping"].keys() if f not in exclude_fields]
        entries = {}
        
        edit_cols = st.columns(2)
        for i, f in enumerate(fields):
            curr_val = ""
            if selected_comp != "-- 신규 추가 --":
                comp_data = st.session_state.settings["input_mappings"].get(selected_comp, {})
                c_val = comp_data.get("cols", {}).get(f)
                
                # [수정] 저장된 형태에 맞게 입력창에 표시
                if f in ["주문자명", "주문자연락처"] and isinstance(c_val, dict):
                    col_part = num_to_col(c_val.get("col")) if c_val.get("col") is not None else ""
                    fb_part = c_val.get("fallback", "")
                    if col_part and fb_part:
                        curr_val = f"{col_part} / {fb_part}"
                    elif col_part:
                        curr_val = col_part
                    else:
                        curr_val = fb_part
                else:
                    curr_val = num_to_col(c_val) if isinstance(c_val, int) else ""
            
            with edit_cols[i % 2]:
                entries[f] = st.text_input(f, value=curr_val, key=f"in_{f}_{selected_comp}")

        st.write("---")
        st.write("**송장 기입용 열 설정 (탭 3에서 사용)**")
        st.caption("발주서에 택배사 입력 칸이 없으면 비워 두세요. (택배사 문구는 탭 6의 고정값 사용)")

        curr_courier_col = ""
        curr_invoice_col = ""
        if selected_comp != "-- 신규 추가 --":
            comp_data = st.session_state.settings["input_mappings"].get(selected_comp, {})
            if isinstance(comp_data.get("택배사열"), int):
                curr_courier_col = num_to_col(comp_data.get("택배사열"))
            if isinstance(comp_data.get("운송장열"), int):
                curr_invoice_col = num_to_col(comp_data.get("운송장열"))

        inv_col1, inv_col2 = st.columns(2)
        with inv_col1:
            courier_col_input = st.text_input("택배사 열 (없으면 빈칸)", value=curr_courier_col, key=f"courier_col_{selected_comp}")
        with inv_col2:
            invoice_col_input = st.text_input("운송장번호 열", value=curr_invoice_col, key=f"invoice_col_{selected_comp}")

        if st.button("💾 업체 양식 저장"):
            if comp_name:
                mapped_cols = {}
                for k, v in entries.items():
                    if k in ["주문자명", "주문자연락처"]:
                        mapped_cols[k] = parse_orderer_input(v)
                    else:
                        mapped_cols[k] = col_to_num(v)
                        
                st.session_state.settings["input_mappings"][comp_name] = {
                    "cols": mapped_cols,
                    "시작행": start_row,
                    "택배사열": col_to_num(courier_col_input),
                    "운송장열": col_to_num(invoice_col_input)
                }
                save_settings(st.session_state.settings)
                st.success(f"[{comp_name}] 양식이 저장되었습니다.")
                st.rerun()
            else:
                st.warning("업체명을 입력해주세요.")

# ==========================================
# 탭 3: 송장 정돈 및 검수
# ==========================================
with tab3:
    st.header("🚚 송장 원본 정돈 및 연계비용 검수")
    st.write("송장 원본 엑셀을 업로드하면 필요한 열 추출/정렬 및 연계비용 강조 파일로 자동 변환합니다.")

    uploaded_file = st.file_uploader("송장 원본 엑셀 파일 업로드", type=["xlsx", "xls"], key="tab3_invoice_file")

    if uploaded_file is not None:
        try:
            df = pd.read_excel(uploaded_file, dtype={
                '운송장번호': str, 
                '주문번호': str
            })

            target_cols = [
                '운송장번호', '수하인명', '수하인기본주소', '송하인명', 
                'A', '상품명', '상품코드', '주문번호', '쇼핑몰', '연계비용'
            ]

            available_cols = [col for col in target_cols if col in df.columns]
            df_filtered = df[available_cols].copy()

            if '상품코드' in df_filtered.columns:
                df_filtered['상품코드'] = pd.to_numeric(df_filtered['상품코드'], errors='coerce')
                df_filtered = df_filtered.sort_values(by='상품코드', ascending=True)

            st.success(f"총 {len(df_filtered)}건의 데이터가 성공적으로 정돈되었습니다.")

            def highlight_cost(row):
                if '연계비용' in row and pd.notnull(row['연계비용']) and float(row['연계비용']) > 170:
                    return ['background-color: #FFFF99'] * len(row)
                return [''] * len(row)

            st.dataframe(df_filtered.style.apply(highlight_cost, axis=1), use_container_width=True)

            output = io.BytesIO()
            wb = Workbook()
            ws = wb.active
            ws.title = "송장정리"

            headers = list(df_filtered.columns)
            ws.append(headers)

            for _, r in df_filtered.iterrows():
                row_values = []
                for col in headers:
                    val = r[col]
                    if pd.isna(val):
                        row_values.append("")
                    elif col == '상품코드':
                        try:
                            row_values.append(int(val) if float(val).is_integer() else float(val))
                        except ValueError:
                            row_values.append(val)
                    else:
                        row_values.append(str(val))
                ws.append(row_values)

            for col_idx, col_name in enumerate(headers, start=1):
                if col_name in ['운송장번호', '주문번호']:
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = '@'
                elif col_name == '상품코드':
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = '#,##0'

            if ws.max_row >= 1 and ws.max_column >= 1:
                from openpyxl.utils import get_column_letter
                max_col_letter = get_column_letter(ws.max_column)
                ws.auto_filter.ref = f"A1:{max_col_letter}{ws.max_row}"

            yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

            if '연계비용' in available_cols:
                cost_col_idx = available_cols.index('연계비용') + 1

                for row in range(2, ws.max_row + 1):
                    val = ws.cell(row=row, column=cost_col_idx).value
                    if val is not None:
                        try:
                            if float(val) > 170:
                                for col in range(1, len(available_cols) + 1):
                                    ws.cell(row=row, column=col).fill = yellow_fill
                        except ValueError:
                            pass

            wb.save(output)
            output.seek(0)

            st.download_button(
                label="📥 정돈된 송장 엑셀 파일 다운로드",
                data=output,
                file_name="정돈된 엑셀 파일.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        except Exception as e:
            st.error(f"파일 처리 중 오류가 발생했습니다: {e}")

# ==========================================
# 탭 4: 수량별 행 분리
# ==========================================
with tab4:
    st.header("🔢 업체 발주서 수량별 행 분리")
    st.write("발주서의 수량이 2 이상인 주문건을 원본 서식(셀 색상, 폰트, 테두리 등) 그대로 수량 1개당 1개 행으로 자동 분리합니다.")
    
    tab4_file = st.file_uploader("업체 발주서 엑셀 파일 업로드", type=["xlsx", "xls"], key="tab4_file_uploader")
    
    col_t4_1, col_t4_2 = st.columns(2)
    with col_t4_1:
        tab4_start_row = st.number_input("데이터 시작 행 (숫자)", min_value=1, value=2, key="tab4_start_row")
    with col_t4_2:
        tab4_qty_col_letter = st.text_input("수량 열 알파벳 (예: F)", value="F", key="tab4_qty_col_letter").upper()
        
    if tab4_file is not None:
        qty_col_idx_0 = col_to_num(tab4_qty_col_letter)
        
        if qty_col_idx_0 is None:
            st.error("올바른 수량 열 알파벳을 입력해 주세요.")
        else:
            if st.button("🚀 수량별 행 분리 실행", type="primary", use_container_width=True, key="tab4_run_btn"):
                try:
                    tab4_file.seek(0)
                    src_wb = openpyxl.load_workbook(tab4_file, data_only=False)
                    src_ws = src_wb.active
                    
                    new_wb = Workbook()
                    new_ws = new_wb.active
                    new_ws.title = src_ws.title
                    
                    for col_letter, col_def in src_ws.column_dimensions.items():
                        new_ws.column_dimensions[col_letter].width = col_def.width

                    def copy_cell_style(src_cell, target_cell):
                        target_cell.value = src_cell.value
                        if src_cell.has_style:
                            target_cell.font = copy(src_cell.font)
                            target_cell.border = copy(src_cell.border)
                            target_cell.fill = copy(src_cell.fill)
                            target_cell.number_format = copy(src_cell.number_format)
                            target_cell.protection = copy(src_cell.protection)
                            target_cell.alignment = copy(src_cell.alignment)

                    for r in range(1, tab4_start_row):
                        new_ws.row_dimensions[r].height = src_ws.row_dimensions[r].height
                        for c in range(1, src_ws.max_column + 1):
                            s_cell = src_ws.cell(row=r, column=c)
                            t_cell = new_ws.cell(row=r, column=c)
                            copy_cell_style(s_cell, t_cell)

                    new_row_idx = tab4_start_row
                    qty_col_1based = qty_col_idx_0 + 1
                    
                    original_data_count = 0
                    expanded_data_count = 0

                    for r in range(tab4_start_row, src_ws.max_row + 1):
                        row_cells = [src_ws.cell(row=r, column=c) for c in range(1, src_ws.max_column + 1)]
                        if all(cell.value is None for cell in row_cells):
                            continue
                            
                        original_data_count += 1
                        
                        qty_cell = src_ws.cell(row=r, column=qty_col_1based)
                        try:
                            if qty_cell.value is None:
                                cnt = 1
                            else:
                                cnt = int(float(qty_cell.value))
                                if cnt < 1: cnt = 1
                        except Exception:
                            cnt = 1

                        expanded_data_count += cnt
                        
                        for _ in range(cnt):
                            new_ws.row_dimensions[new_row_idx].height = src_ws.row_dimensions[r].height
                            for c in range(1, src_ws.max_column + 1):
                                s_cell = src_ws.cell(row=r, column=c)
                                t_cell = new_ws.cell(row=new_row_idx, column=c)
                                copy_cell_style(s_cell, t_cell)
                                
                                if c == qty_col_1based:
                                    t_cell.value = 1
                                    
                            new_row_idx += 1

                    output_tab4 = BytesIO()
                    new_wb.save(output_tab4)
                    excel_data_tab4 = output_tab4.getvalue()
                    
                    base_filename = os.path.splitext(tab4_file.name)[0]
                    download_filename = f"{base_filename}_수량분리.xlsx"
                    
                    st.success(f"✅ 서식 보존 수량별 행 분리가 완료되었습니다! (원본 {original_data_count}행 ➡️ 총 {expanded_data_count}행으로 분리됨)")
                    
                    st.download_button(
                        label=f"💾 '{download_filename}' 다운로드",
                        data=excel_data_tab4,
                        file_name=download_filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )
                except Exception as e:
                    st.error(f"서식 보존 행 분리 처리 중 오류가 발생했습니다: {e}")

# ==========================================
# 탭 5: 최종 출력 양식 관리
# ==========================================
with tab5:
    st.header("🛠️ 최종 출력 양식 관리 (도착지 열 설정)")
    st.write("최종적으로 만들어질 엑셀 파일에서 각 데이터가 어느 열(A, B, C...)에 들어갈지 설정합니다.")
    
    out_cols = st.columns(3)
    new_output = {}
    
    for i, (field, current_col) in enumerate(st.session_state.settings["output_mapping"].items()):
        with out_cols[i % 3]:
            new_output[field] = st.text_input(f"{field} (최종 열)", value=current_col, key=f"out_{field}").upper()
            
    st.write("---")
    st.subheader("📌 텍스트 고정값 설정")
    new_sender_address = st.text_input("보내는 주소에 들어갈 문구", value=st.session_state.settings["fixed_values"].get("sender_address", ""))
    new_courier_name = st.text_input("공통 택배사 이름 (송장 기입 시 사용)", value=st.session_state.settings["fixed_values"].get("courier_name", "롯데택배"))
            
    if st.button("💾 최종 양식 저장"):
        st.session_state.settings["output_mapping"] = new_output
        st.session_state.settings["fixed_values"]["sender_address"] = new_sender_address
        st.session_state.settings["fixed_values"]["courier_name"] = new_courier_name
        save_settings(st.session_state.settings)
        st.success("최종 출력 양식 및 고정값이 업데이트되었습니다!")

# ==========================================
# 탭 6: 구글 시트 연동 설정
# ==========================================
with tab6:
    st.header("🔗 상품명 변환용 구글 시트 연결")
    st.info("구글 시트에서 [파일] -> [공유] -> [웹에 게시]를 누르고 'CSV' 형식으로 게시한 링크를 아래에 붙여넣어 주세요.")
    
    gs_url = st.text_input("구글 시트 CSV 링크", value=st.session_state.settings.get("google_sheet_url", ""))
    if st.button("💾 링크 저장 및 테스트"):
        st.session_state.settings["google_sheet_url"] = gs_url
        save_settings(st.session_state.settings)
        dict_test = load_product_dict(gs_url)
        if dict_test:
            st.success(f"연결 성공! 총 {len(dict_test)}개의 상품명 변환 규칙을 불러왔습니다.")
            with st.expander("등록된 상품명 미리보기"):
                st.dataframe(pd.DataFrame(list(dict_test.items()), columns=["원본 상품명", "변환될 상품명"]))

# ==========================================
# 탭 7: 업체별 송장 기입 (상품코드 순 + 수하인/주소 교차 검토 + .xls 자동 변환)
# ==========================================
with tab7:
    st.header("🏷️ 업체별 발주서 송장 자동 기입")
    st.write("정돈된 송장 파일의 [업체명(쇼핑몰) + 상품코드 오름차순] 순서대로 원본 발주서에 택배사와 운송장번호를 넣고, 수하인명과 건수로 자동 검토합니다.")

    courier_fixed_val = st.session_state.settings.get("fixed_values", {}).get("courier_name", "롯데택배")
    st.info(f"현재 적용될 공통 택배사 고정값: **{courier_fixed_val}** (탭 6에서 변경 가능)")

    inv_summary_file = st.file_uploader("1. 정돈된 송장 엑셀 파일 업로드 (1개)", type=["xlsx", "xls"], key="tab7_summary_file")
    vendor_files = st.file_uploader("2. 오늘 받은 업체별 원본 발주서 업로드 (여러 개 가능, .xls 자동 변환 지원)", type=["xlsx", "xls"], accept_multiple_files=True, key="tab7_vendor_files")

    if inv_summary_file and vendor_files:
        try:
            inv_df = pd.read_excel(inv_summary_file, dtype=str)
            required_cols = {"운송장번호", "상품코드", "쇼핑몰", "수하인명"}
            if not required_cols.issubset(set(inv_df.columns)):
                st.error(f"정돈된 송장 파일에 필수 열({', '.join(required_cols)})이 없습니다.")
                st.stop()

            inv_df["상품코드_정렬"] = pd.to_numeric(inv_df["상품코드"], errors="coerce")
            inv_df["쇼핑몰_정리"] = inv_df["쇼핑몰"].fillna("").astype(str).str.strip()

            comp_list = sorted(list(st.session_state.settings["input_mappings"].keys()))

            st.write("---")
            st.write("**업로드한 발주서별로 업체를 선택해 주세요.** (송장 파일의 `쇼핑몰` 이름이 다를 때만 오른쪽 칸에 직접 입력)")

            file_configs = {}
            for vf in vendor_files:
                c1, c2, c3 = st.columns([5, 2.5, 2.5])
                with c1:
                    badge = " (.xls 자동변환)" if vf.name.lower().endswith(".xls") else ""
                    st.write(f"📄 {vf.name}{badge}")
                with c2:
                    sel_comp = st.selectbox(
                        "업체 양식",
                        ["-- 선택 --"] + comp_list,
                        key=f"t7_comp_{vf.name}",
                        label_visibility="collapsed"
                    )
                with c3:
                    custom_mall = st.text_input(
                        "쇼핑몰명 직접입력",
                        value="",
                        placeholder="다를 때만 입력 (예: 돌돌, 미다름1)",
                        key=f"t7_custom_mall_{vf.name}",
                        label_visibility="collapsed"
                    )
                file_configs[vf.name] = (vf, sel_comp, custom_mall.strip())

            def norm_text(val):
                if val is None or pd.isna(val):
                    return ""
                return re.sub(r"\s+", "", str(val)).lower()

            if st.button("🚀 송장 기입 및 교차 검토 실행", type="primary", use_container_width=True, key="tab7_run_btn"):
                zip_buffer = BytesIO()
                check_rows = []
                converted_files = []
                result_files = []
                processed_count = 0

                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                    for fname, (vf, comp, custom_mall) in file_configs.items():
                        if comp == "-- 선택 --":
                            check_rows.append({
                                "파일명": fname, "행": "-", "상태": "제외",
                                "사유": "업체 미선택",
                                "발주서 수취인": "-", "송장 수하인": "-", "운송장번호": "-"
                            })
                            continue
                        mall = custom_mall if custom_mall else comp

                        m = st.session_state.settings["input_mappings"][comp]
                        start_row = int(m.get("시작행", 2))
                        name_col_0 = m["cols"].get("수취인명")
                        qty_col_0 = m["cols"].get("수량")
                        courier_col_0 = m.get("택배사열")
                        inv_col_0 = m.get("운송장열")

                        if inv_col_0 is None:
                            check_rows.append({
                                "파일명": fname, "행": "-", "상태": "오류",
                                "사유": f"[{comp}] 양식에 '운송장번호 열'이 설정되지 않음 (탭 5 확인)",
                                "발주서 수취인": "-", "송장 수하인": "-", "운송장번호": "-"
                            })
                            continue

                        target_inv = inv_df[inv_df["쇼핑몰_정리"] == mall].sort_values(
                            by=["상품코드_정렬", "상품코드"], ascending=True
                        ).reset_index(drop=True)

                        try:
                            wb, was_xls = load_workbook_any(vf)
                            if was_xls:
                                converted_files.append(fname)
                        except Exception as load_err:
                            check_rows.append({
                                "파일명": fname, "행": "-", "상태": "파일오류",
                                "사유": f"엑셀 읽기/변환 실패: {load_err}",
                                "발주서 수취인": "-", "송장 수하인": "-", "운송장번호": "-"
                            })
                            continue

                        ws = wb.active

                        inv_ptr = 0
                        total_inv = len(target_inv)

                        for r in range(start_row, ws.max_row + 1):
                            if name_col_0 is None:
                                break
                            v_name = ws.cell(row=r, column=name_col_0 + 1).value
                            if v_name is None or str(v_name).strip() == "":
                                continue

                            qty = 1
                            if qty_col_0 is not None:
                                q_val = ws.cell(row=r, column=qty_col_0 + 1).value
                                try:
                                    qty = max(1, int(float(q_val)))
                                except Exception:
                                    qty = 1

                            if inv_ptr >= total_inv:
                                check_rows.append({
                                    "파일명": fname, "행": r, "상태": "건수부족",
                                    "사유": "송장 파일의 해당 업체 건수가 부족함",
                                    "발주서 수취인": str(v_name).strip(), "송장 수하인": "-", "운송장번호": "-"
                                })
                                continue

                            slice_df = target_inv.iloc[inv_ptr : inv_ptr + qty]
                            inv_ptr += len(slice_df)

                            waybills = [str(w).strip() for w in slice_df["운송장번호"].fillna("").tolist() if str(w).strip()]
                            waybill_str = ", ".join(waybills)

                            if courier_col_0 is not None:
                                c_cell = ws.cell(row=r, column=courier_col_0 + 1)
                                c_cell.value = courier_fixed_val

                            i_cell = ws.cell(row=r, column=inv_col_0 + 1)
                            i_cell.value = waybill_str
                            i_cell.number_format = "@"

                            first_inv_row = slice_df.iloc[0]
                            inv_name = str(first_inv_row.get("수하인명", "")).strip()

                            name_ok = norm_text(v_name) == norm_text(inv_name)
                            qty_ok = len(slice_df) == qty

                            if not (name_ok and qty_ok):
                                reasons = []
                                if not name_ok:
                                    reasons.append("수취인명 불일치")
                                if not qty_ok:
                                    reasons.append(f"수량 부족({len(slice_df)}/{qty})")
                                check_rows.append({
                                    "파일명": fname, "행": r, "상태": "검토필요",
                                    "사유": ", ".join(reasons),
                                    "발주서 수취인": str(v_name).strip(),
                                    "송장 수하인": inv_name,
                                    "운송장번호": waybill_str
                                })

                        if inv_ptr < total_inv:
                            check_rows.append({
                                "파일명": fname, "행": "-", "상태": "송장남음",
                                "사유": f"송장 파일에 미사용 송장 {total_inv - inv_ptr}건 남음",
                                "발주서 수취인": "-", "송장 수하인": "-", "운송장번호": "-"
                            })

                        out_io = BytesIO()
                        wb.save(out_io)
                        file_bytes = out_io.getvalue()
                        base_name = os.path.splitext(fname)[0]
                        out_filename = f"{base_name}-송장.xlsx"
                        zf.writestr(out_filename, file_bytes)
                        result_files.append((out_filename, file_bytes))
                        processed_count += 1

                st.session_state.tab7_results = {
                    "processed_count": processed_count,
                    "converted_files": converted_files,
                    "check_rows": check_rows,
                    "zip_bytes": zip_buffer.getvalue(),
                    "result_files": result_files,
                }

            if "tab7_results" in st.session_state:
                res = st.session_state.tab7_results
                if res["processed_count"] > 0:
                    st.write("---")
                    st.success(f"총 {res['processed_count']}개 파일에 송장 기입이 완료되었습니다.")
                    if res["converted_files"]:
                        st.info(f".xls 파일 자동 변환 완료(.xlsx로 저장됨): {', '.join(res['converted_files'])}")
                    if res["check_rows"]:
                        st.warning(f"교차 검토 결과 확인이 필요한 항목이 {len(res['check_rows'])}건 있습니다. 아래 표를 확인해 주세요.")
                        st.dataframe(pd.DataFrame(res["check_rows"]), use_container_width=True)
                    else:
                        st.info("모든 파일의 수하인명과 건수가 일치합니다.")

                    st.download_button(
                        label="💾 완료된 송장 발주서 전체 ZIP 다운로드",
                        data=res["zip_bytes"],
                        file_name="업체별_송장기입완료.zip",
                        mime="application/zip",
                        type="primary",
                        use_container_width=True,
                        key="tab7_zip_download"
                    )

                    st.write("**📄 개별 파일 다운로드**")
                    for idx, (out_fname, f_bytes) in enumerate(res["result_files"]):
                        st.download_button(
                            label=f"📥 {out_fname}",
                            data=f_bytes,
                            file_name=out_fname,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"tab7_single_dl_{idx}"
                        )
                else:
                    st.error("처리된 파일이 없습니다. 아래 오류 사유를 확인해 주세요.")
                    if res["check_rows"]:
                        st.dataframe(pd.DataFrame(res["check_rows"]), use_container_width=True)

        except Exception as e:
            st.error(f"송장 기입 처리 중 오류가 발생했습니다: {e}")
