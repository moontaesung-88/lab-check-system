import re
import warnings
import pandas as pd
import streamlit as st

warnings.simplefilter("ignore", UserWarning)

st.set_page_config(
    page_title="이화학 구매요청서 자동 검토 시스템", layout="wide", page_icon="🧪"
)

st.title("🧪 이화학 구매요청서 코드 기준 정밀 검토 시스템")
st.caption(
    "구매요청서의 [비고(코드)]와 전체구매파일의 [코드]를 대조하여 [규격,"
    " Cat No., 제조사, 가격/단가]를 비교·검증합니다."
)
st.markdown("---")

col1, col2 = st.columns(2)
with col1:
  req_file = st.file_uploader(
      "📂 1. 주간 구매요청서 파일 선택 (.xlsx)", type=["xlsx"]
  )
with col2:
  master_file = st.file_uploader(
      "📂 2. 전체구매파일(재고현황) 선택 (.xlsx)", type=["xlsx"]
  )


def clean_str(val):
  if pd.isna(val):
    return ""
  s = str(val).strip()
  if s.lower() in ["", "nan", "none", "-"]:
    return ""
  return s


def to_code_key(val):
  s = clean_str(val)
  if not s:
    return ""
  if re.fullmatch(r"\d+\.0", s):
    s = s[:-2]
  digits = re.sub(r"\D", "", s)
  if not digits:
    return s.lower()
  # 앞자리 0을 제거해 '0040205'와 '40205'를 동일한 키로 통일
  return digits.lstrip("0") or "0"


def norm_text(val):
  return re.sub(r"\s+", "", clean_str(val)).lower()


def parse_number(val):
  s = clean_str(val)
  if not s:
    return None
  s = s.replace(",", "").replace("원", "")
  try:
    return float(s)
  except ValueError:
    return None


def find_header_row(file_obj, required_keywords):
  file_obj.seek(0)
  raw = pd.read_excel(file_obj, header=None)
  best_idx = 0
  best_score = -1
  for idx, row in raw.iterrows():
    row_text = " ".join(str(v) for v in row.values if pd.notna(v))
    score = sum(1 for kw in required_keywords if kw in row_text)
    if score > best_score:
      best_score = score
      best_idx = idx
  return best_idx


def load_clean_df(file_obj, header_idx):
  file_obj.seek(0)
  df = pd.read_excel(file_obj, skiprows=header_idx)
  new_cols = []
  seen = {}
  for i, col in enumerate(df.columns):
    name = str(col).replace("\n", " ").strip()
    if not name or name.lower().startswith("unnamed"):
      name = f"빈열_{i+1}"
    if name in seen:
      seen[name] += 1
      name = f"{name}_{seen[name]}"
    else:
      seen[name] = 1
    new_cols.append(name)
  df.columns = new_cols
  df = df.dropna(how="all").reset_index(drop=True)
  return df


if req_file and master_file:
  try:
    req_header_idx = find_header_row(req_file, ["품명", "비고", "규격", "단가"])
    m_header_idx = find_header_row(
        master_file, ["코드", "원상품명", "규격", "제조사", "단가"]
    )

    req_df = load_clean_df(req_file, req_header_idx)
    master_df = load_clean_df(master_file, m_header_idx)

    st.markdown("### ⚙️ 파일 열(Column) 매칭 설정")
    st.info(
        "💡 엑셀 구조에 따라 열 이름이 다를 수 있습니다. 아래에서 실제"
        " 항목과 맞는 열을 한 번 확인해 주세요."
    )

    def find_col_idx(cols, candidates, default=0):
      for kw in candidates:
        for i, c in enumerate(cols):
          if kw.lower() in str(c).lower():
            return i
      return min(default, max(len(cols) - 1, 0))

    c1, c2 = st.columns(2)
    req_cols = list(req_df.columns)
    master_cols = list(master_df.columns)

    with c1:
      st.subheader("📋 [1] 구매요청서 열 선택")
      req_code_col = st.selectbox(
          "코드(비고) 열", req_cols, index=find_col_idx(req_cols, ["비고", "코드"])
      )
      req_item_col = st.selectbox(
          "품명 열", req_cols, index=find_col_idx(req_cols, ["품명", "상품명"])
      )
      req_spec_col = st.selectbox(
          "요청서 규격 열", req_cols, index=find_col_idx(req_cols, ["규격"])
      )
      req_cat_col = st.selectbox(
          "요청서 Cat No. 열",
          req_cols,
          index=find_col_idx(req_cols, ["cat", "카탈로그"]),
      )
      req_mfg_col = st.selectbox(
          "요청서 제조사 열", req_cols, index=find_col_idx(req_cols, ["제조사"])
      )
      req_price_col = st.selectbox(
          "요청서 단가/금액 열",
          req_cols,
          index=find_col_idx(req_cols, ["단가", "금액"]),
      )
      qty_col = st.selectbox(
          "요청서 수량/청구량 열",
          req_cols,
          index=find_col_idx(req_cols, ["청구량", "수량"]),
      )
      req_total_col = st.selectbox(
          "요청서 총액 열", req_cols, index=find_col_idx(req_cols, ["총액", "합계"])
      )

    with c2:
      st.subheader("📦 [2] 전체구매파일(재고현황) 열 선택")
      master_code_col = st.selectbox(
          "재고현황 코드 열",
          master_cols,
          index=find_col_idx(master_cols, ["코드"]),
      )
      master_item_col = st.selectbox(
          "재고현황 원상품명/품명 열",
          master_cols,
          index=find_col_idx(master_cols, ["원상품명", "품명", "상품명"]),
      )
      master_spec_col = st.selectbox(
          "재고현황 규격 열",
          master_cols,
          index=find_col_idx(master_cols, ["규격"]),
      )
      master_cat_col = st.selectbox(
          "재고현황 Cat No. 열",
          master_cols,
          index=find_col_idx(master_cols, ["cat", "카탈로그"]),
      )
      master_mfg_col = st.selectbox(
          "재고현황 제조사 열",
          master_cols,
          index=find_col_idx(master_cols, ["제조사", "메이커"]),
      )
      master_price_col = st.selectbox(
          "재고현황 단가 열",
          master_cols,
          index=find_col_idx(master_cols, ["단가", "가격", "금액"]),
      )

    st.markdown("---")

    master_df["_code_key"] = master_df[master_code_col].apply(to_code_key)
    master_df["_item_norm"] = master_df[master_item_col].apply(norm_text)

    if st.button("🔍 검토 시작", type="primary", use_container_width=True):
      errors = []
      duplicates = []
      seen_keys = set()

      for idx, row in req_df.iterrows():
        excel_row_num = idx + req_header_idx + 2
        raw_code = clean_str(row.get(req_code_col, ""))
        item_name = clean_str(row.get(req_item_col, ""))

        if not raw_code and not item_name:
          continue

        r_key = to_code_key(raw_code)
        matched_row = None

        # 1단계: 정규화된 코드 키 완전 일치
        if r_key:
          exact_matches = master_df[master_df["_code_key"] == r_key]
          if len(exact_matches) == 1:
            matched_row = exact_matches.iloc[0]
          elif len(exact_matches) > 1:
            # 같은 코드가 여러 개면 품명이 가장 일치하는 행 선택
            r_item_n = norm_text(item_name)
            best_m = exact_matches.iloc[0]
            for _, cand in exact_matches.iterrows():
              if r_item_n and (
                  r_item_n in cand["_item_norm"]
                  or cand["_item_norm"] in r_item_n
              ):
                best_m = cand
                break
            matched_row = best_m

        # 2단계: 앞자리 생략 등으로 완전 일치가 안 될 때 뒷자리 매칭
        if matched_row is None and r_key and r_key.isdigit():
          suffix_matches = master_df[
              master_df["_code_key"].str.endswith(r_key, na=False)
          ]
          if len(suffix_matches) == 1:
            matched_row = suffix_matches.iloc[0]
          elif len(suffix_matches) > 1:
            r_item_n = norm_text(item_name)
            for _, cand in suffix_matches.iterrows():
              if r_item_n and (
                  r_item_n in cand["_item_norm"]
                  or cand["_item_norm"] in r_item_n
              ):
                matched_row = cand
                break
            if matched_row is None:
              matched_row = suffix_matches.iloc[0]

        if matched_row is None:
          errors.append({
              "엑셀 행": f"{excel_row_num}행",
              "품명": item_name or "품명 미기재",
              "코드 번호": raw_code,
              "오류 구분": "코드 미존재",
              "상세 진단 내용": (
                  f"비고란 코드 [{raw_code}]에 해당하는 상품이 재고현황에"
                  " 없습니다."
              ),
          })
          continue

        display_code = clean_str(matched_row.get(master_code_col, "")) or raw_code
        dedup_key = matched_row["_code_key"] or display_code

        if dedup_key in seen_keys:
          duplicates.append({
              "엑셀 행": f"{excel_row_num}행",
              "품명": item_name or "품명 미기재",
              "코드 번호": display_code,
              "진단 내용": (
                  f"코드 [{display_code}]가 요청서 내에 중복 작성되었습니다."
              ),
          })
        else:
          seen_keys.add(dedup_key)

        def check_text_field(label, r_col, m_col):
          r_val = clean_str(row.get(r_col, ""))
          m_val = clean_str(matched_row.get(m_col, ""))
          if norm_text(r_val) != norm_text(m_val):
            errors.append({
                "엑셀 행": f"{excel_row_num}행",
                "품명": item_name or "품명 미기재",
                "코드 번호": display_code,
                "오류 구분": f"{label} 불일치",
                "상세 진단 내용": (
                    f"요청서: [{r_val or '-'}] ↔ 전체구매파일: [{m_val or '-'}]"
                ),
            })

        check_text_field("규격", req_spec_col, master_spec_col)
        check_text_field("Cat No.", req_cat_col, master_cat_col)
        check_text_field("제조사", req_mfg_col, master_mfg_col)

        r_price = parse_number(row.get(req_price_col, ""))
        m_price = parse_number(matched_row.get(master_price_col, ""))
        if r_price is not None and m_price is not None and r_price != m_price:
          errors.append({
              "엑셀 행": f"{excel_row_num}행",
              "품명": item_name or "품명 미기재",
              "코드 번호": display_code,
              "오류 구분": "단가 불일치",
              "상세 진단 내용": (
                  f"요청서 단가({r_price:,.0f}원) ↔ 전체구매파일"
                  f" 단가({m_price:,.0f}원)"
              ),
          })

        qty = parse_number(row.get(qty_col, ""))
        total = parse_number(row.get(req_total_col, ""))
        if r_price is not None and qty is not None and total is not None:
          if round(r_price * qty, 2) != round(total, 2):
            errors.append({
                "엑셀 행": f"{excel_row_num}행",
                "품명": item_name or "품명 미기재",
                "코드 번호": display_code,
                "오류 구분": "총액 수식 오류",
                "상세 진단 내용": (
                    f"단가×수량({r_price * qty:,.0f}원) != 작성된"
                    f" 총액({total:,.0f}원)"
                ),
            })

      st.markdown("### 📊 검토 결과 리포트")
      m1, m2, m3 = st.columns(3)
      m1.metric("총 검토 품목 수", f"{len(req_df)} 건")
      m2.metric("중복 요청", f"{len(duplicates)} 건")
      m3.metric("불일치/오류 건수", f"{len(errors)} 건")
      st.markdown("---")

      if duplicates:
        st.error(f"⚠️ 중복 입력 항목 ({len(duplicates)}건)")
        st.dataframe(
            pd.DataFrame(duplicates), use_container_width=True, hide_index=True
        )

      if errors:
        st.warning(f"🚨 코드 대조 불일치 항목 상세 ({len(errors)}건)")
        df_err = pd.DataFrame(errors)

        def highlight_errors(r):
          if r["오류 구분"] == "코드 미존재":
            return [
                "background-color: #ffcccc; color: #b30000; font-weight:"
                " bold;"
            ] * len(r)
          return [""] * len(r)

        st.dataframe(
            df_err.style.apply(highlight_errors, axis=1),
            use_container_width=True,
            hide_index=True,
        )
      elif not duplicates:
        st.success("✅ 모든 품목이 이상 없이 일치합니다.")

  except Exception as e:
    st.error(f"❌ 파일 분석 중 오류가 발생했습니다: {e}")
