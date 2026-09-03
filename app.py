import streamlit as st
import pandas as pd
import warnings
import re

warnings.simplefilter("ignore", UserWarning)

st.set_page_config(page_title="이화학 구매요청서 자동 검토 시스템", layout="wide", page_icon="🧪")

st.title("🧪 이화학 구매요청서 코드 기준 정밀 검토 시스템")
st.caption("구매요청서의 [비고(코드)]와 전체구매파일의 [코드]를 대조하여 [규격, Cat No., 제조사, 가격/단가]를 비교·검증합니다.")
st.markdown("---")

col1, col2 = st.columns(2)
with col1:
    req_file = st.file_uploader("📂 1. 주간 구매요청서 파일 선택 (.xlsx)", type=["xlsx"])
with col2:
    master_file = st.file_uploader("📂 2. 전체구매파일(재고현황) 선택 (.xlsx)", type=["xlsx"])

if req_file and master_file:
    try:
        # -------------------------------------------------------------
        # 1. 엑셀 데이터 로드
        # -------------------------------------------------------------
        req_raw = pd.read_excel(req_file, header=None)
        req_header_idx = 0
        for idx, row in req_raw.iterrows():
            row_str = [str(val) for val in row.values]
            if any('품명' in s for s in row_str) and any('비고' in s for s in row_str):
                req_header_idx = idx
                break
        req_df = pd.read_excel(req_file, skiprows=req_header_idx)
        req_df.columns = [str(col).replace('\n', '').strip() for col in req_df.columns]

        master_raw = pd.read_excel(master_file, header=None)
        m_header_idx = 0
        for idx, row in master_raw.iterrows():
            row_str = [str(val) for val in row.values]
            if any('코드' in s for s in row_str) and (any('원상품명' in s for s in row_str) or any('품명' in s for s in row_str)):
                m_header_idx = idx
                break
        master_df = pd.read_excel(master_file, skiprows=m_header_idx)
        master_df.columns = [str(col).replace('\n', '').strip() for col in master_df.columns]

        # -------------------------------------------------------------
        # 2. 열(Column) 매칭 자동 추정 및 수동 선택 인터페이스
        # -------------------------------------------------------------
        st.markdown("### ⚙️ 파일 열(Column) 매칭 설정")
        st.info("💡 아래 열 선택이 실제 엑셀의 항목과 일치하는지 확인해 주세요. 필요 시 직접 변경할 수 있습니다.")

        c1, c2 = st.columns(2)

        with c1:
            st.subheader("📋 [1] 구매요청서 열 선택")
            req_cols = list(req_df.columns)
            
            def safe_idx(cols, keywords, default=0):
                for i, col in enumerate(cols):
                    if any(kw in str(col) for kw in keywords):
                        return i
                return default

            req_code_col = st.selectbox("코드(비고) 열", req_cols, index=safe_idx(req_cols, ['비고', '코드'], len(req_cols)-1))
            req_item_col = st.selectbox("품명 열", req_cols, index=safe_idx(req_cols, ['품명', '상품명']))
            req_spec_col = st.selectbox("요청서 규격 열", req_cols, index=safe_idx(req_cols, ['규격']))
            req_cat_col = st.selectbox("요청서 Cat No. 열", req_cols, index=safe_idx(req_cols, ['Cat', 'cat']))
            req_mfg_col = st.selectbox("요청서 제조사 열", req_cols, index=safe_idx(req_cols, ['제조사']))
            req_price_col = st.selectbox("요청서 단가 열", req_cols, index=safe_idx(req_cols, ['단가', '금액']))
            qty_col = st.selectbox("요청서 수량 열", req_cols, index=safe_idx(req_cols, ['수량', '청구량']))
            req_total_col = st.selectbox("요청서 총액 열", req_cols, index=safe_idx(req_cols, ['총액', '합계']))

        with c2:
            st.subheader("📦 [2] 전체구매파일(재고현황) 열 선택")
            master_cols = list(master_df.columns)

            master_code_col = st.selectbox("재고현황 코드 열", master_cols, index=safe_idx(master_cols, ['코드']))
            master_spec_col = st.selectbox("재고현황 규격 열", master_cols, index=safe_idx(master_cols, ['규격']))
            master_cat_col = st.selectbox("재고현황 Cat No. 열", master_cols, index=safe_idx(master_cols, ['Cat', 'cat', '카탈로그']))
            master_mfg_col = st.selectbox("재고현황 제조사 열", master_cols, index=safe_idx(master_cols, ['제조사', '메이커']))
            master_price_col = st.selectbox("재고현황 단가 열", master_cols, index=safe_idx(master_cols, ['단가', '가격', '금액']))

        st.markdown("---")

        # -------------------------------------------------------------
        # 3. 데이터 정제 및 정규화
        # -------------------------------------------------------------
        def format_code_7digits(val):
            if pd.isna(val) or str(val).strip() in ['', 'nan', 'None', '-']:
                return ""
            s = str(val).strip().replace('.0', '')
            digits = re.sub(r'\D', '', s)
            if not digits:
                return s
            if len(digits) <= 4:
                return f"004{digits.zfill(4)}"
            return digits.zfill(7)

        def clean_str(val):
            if pd.isna(val) or str(val).strip() in ['', 'nan', 'None', '-']:
                return ""
            return str(val).strip()

        master_df['norm_code'] = master_df[master_code_col].apply(format_code_7digits)

        # -------------------------------------------------------------
        # 4. 검증 실행 버튼 및 대조 로직
        # -------------------------------------------------------------
        if st.button("🔍 설정된 열 기준으로 검토 시작", type="primary", use_container_width=True):
            errors = []
            duplicates = []
            processed_codes = []

            for idx, row in req_df.iterrows():
                excel_row_num = idx + req_header_idx + 2
                raw_code = clean_str(row.get(req_code_col, ''))
                item_name = clean_str(row.get(req_item_col, ''))

                if not raw_code:
                    continue

                req_code_norm = format_code_7digits(raw_code)
                matched_row = None

                # 1단계: 완전 일치 대조
                candidates = master_df[master_df['norm_code'] == req_code_norm]
                if len(candidates) >= 1:
                    matched_row = candidates.iloc[0]

                # 2단계: 미존재 처리
                if matched_row is None:
                    errors.append({
                        "엑셀 행": f"{excel_row_num}행",
                        "품명": item_name if item_name else "품명 미기재",
                        "코드 번호": req_code_norm if req_code_norm else raw_code,
                        "오류 구분": "코드 미존재",
                        "상세 진단 내용": f"비고란 코드 [{raw_code}]에 해당하는 상품이 재고현황에 없습니다."
                    })
                    continue

                final_code = matched_row['norm_code']

                # 중복 체크
                if final_code in processed_codes:
                    duplicates.append({
                        "엑셀 행": f"{excel_row_num}행",
                        "품명": item_name if item_name else "품명 미기재",
                        "코드 번호": final_code,
                        "진단 내용": f"코드 [{final_code}]가 요청서 내에 중복 작성되었습니다."
                    })
                else:
                    processed_codes.append(final_code)

                # 필드 비교 함수
                def compare_field(field_name, r_col, m_col):
                    if r_col and m_col:
                        r_val = clean_str(row.get(r_col, ''))
                        m_val = clean_str(matched_row.get(m_col, ''))

                        if r_val.replace(" ", "").lower() != m_val.replace(" ", "").lower():
                            r_disp = "-" if r_val == "" else r_val
                            m_disp = "-" if m_val == "" else m_val
                            return {
                                "엑셀 행": f"{excel_row_num}행",
                                "품명": item_name if item_name else "품명 미기재",
                                "코드 번호": final_code,
                                "오류 구분": f"{field_name} 불일치",
                                "상세 진단 내용": f"요청서: [{r_disp}] ↔ 전체구매파일: [{m_disp}]"
                            }
                    return None

                # 1) 규격, Cat No., 제조사 대조
                for f_name, r_c, m_c in [("규격", req_spec_col, master_spec_col), 
                                         ("Cat No.", req_cat_col, master_cat_col), 
                                         ("제조사", req_mfg_col, master_mfg_col)]:
                    err = compare_field(f_name, r_c, m_c)
                    if err:
                        errors.append(err)

                # 2) 단가 대조
                if req_price_col and master_price_col:
                    try:
                        r_price = float(row[req_price_col])
                        m_price = float(matched_row[master_price_col])
                        if r_price != m_price:
                            errors.append({
                                "엑셀 행": f"{excel_row_num}행",
                                "품명": item_name if item_name else "품명 미기재",
                                "코드 번호": final_code,
                                "오류 구분": "단가 불일치",
                                "상세 진단 내용": f"요청서 단가({r_price:,.0f}원) ↔ 전체구매파일 단가({m_price:,.0f}원)"
                            })
                    except (ValueError, TypeError):
                        pass

                # 3) 총액 수식 대조
                if req_price_col and qty_col and req_total_col:
                    try:
                        price = float(row[req_price_col])
                        qty = float(row[qty_col])
                        total = float(row[req_total_col])

                        if price * qty != total:
                            errors.append({
                                "엑셀 행": f"{excel_row_num}행",
                                "품명": item_name if item_name else "품명 미기재",
                                "코드 번호": final_code,
                                "오류 구분": "총액 수식 오류",
                                "상세 진단 내용": f"단가×수량 계산금액({price * qty:,.0f}원) != 작성된 총액({total:,.0f}원)"
                            })
                    except (ValueError, TypeError):
                        pass

            # -------------------------------------------------------------
            # 5. 결과 리포트 출력
            # -------------------------------------------------------------
            st.markdown("### 📊 검토 결과 리포트")

            metric1, metric2, metric3 = st.columns(3)
            metric1.metric("총 검토 품목 수", f"{len(req_df)} 건")
            metric2.metric("중복 요청", f"{len(duplicates)} 건", delta_color="inverse")
            metric3.metric("불일치/오류 건수", f"{len(errors)} 건", delta_color="inverse")

            st.markdown("---")

            if duplicates:
                st.error(f"⚠️ **중복 입력 항목 ({len(duplicates)}건)**")
                st.dataframe(pd.DataFrame(duplicates), use_container_width=True, hide_index=True)

            if errors:
                st.warning(f"🚨 **코드 대조 불일치 항목 상세 ({len(errors)}건)**")
                df_err = pd.DataFrame(errors)

                def highlight_code_errors(row):
                    if row["오류 구분"] == "코드 미존재":
                        return ['background-color: #ffcccc; color: #b30000; font-weight: bold;'] * len(row)
                    return [''] * len(row)

                styled_df = df_err[["엑셀 행", "품명", "코드 번호", "오류 구분", "상세 진단 내용"]].style.apply(highlight_code_errors, axis=1)
                st.dataframe(styled_df, use_container_width=True, hide_index=True)
            elif not duplicates:
                st.success("✅ **모든 품목의 코드, 규격, Cat No., 제조사, 단가 및 수식이 완벽히 일치합니다.**")

    except Exception as e:
        st.error(f"❌ 파일 분석 중 오류가 발생했습니다: {e}")