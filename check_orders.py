import pandas as pd
import glob
import warnings

# 단순 인쇄 경고 메시지 숨기기
warnings.simplefilter("ignore", UserWarning)

# 1. 폴더 내 파일 자동 탐색
files = glob.glob("*.xlsx")

req_file = None
master_file = None

for f in files:
    if "전체" in f or "master" in f.lower():
        master_file = f
    elif "구매요청서" in f or "BFL" in f:
        req_file = f

if not req_file or not master_file:
    print("❌ 엑셀 파일을 찾을 수 없습니다.")
    print(f"현재 폴더 내 xlsx 파일 목록: {files}")
    exit()

print(f"📄 요청서 파일: {req_file}")
print(f"📄 마스터 파일: {master_file}\n")

try:
    # 2. 엑셀 파일 불러오기 (헤더 위치 자동 검색)
    req_raw = pd.read_excel(req_file, header=None)
    
    # 구매요청서에서 '품명'이나 '비고'가 들어있는 헤더 행 찾기
    header_idx = 4  # 기본값: 5번째 행(index 4)
    for idx, row in req_raw.iterrows():
        row_str = [str(val) for val in row.values]
        if any('품명' in s for s in row_str) and any('비고' in s for s in row_str):
            header_idx = idx
            break
            
    req_df = pd.read_excel(req_file, skiprows=header_idx)
    master_df = pd.read_excel(master_file)

    # 컬럼명 정리 (줄바꿈 및 공백 제거)
    req_df.columns = [str(col).replace('\n', '').strip() for col in req_df.columns]
    master_df.columns = [str(col).replace('\n', '').strip() for col in master_df.columns]

    # 비고/번호 열 자동 찾기 (비고, 번호, 관리번호, ID 등)
    def find_id_column(df):
        candidates = ['비고', '번호', '관리번호', 'ID', 'No', 'Cat.No']
        for col in df.columns:
            for cand in candidates:
                if cand in col:
                    return col
        return df.columns[-1] # 못 찾으면 마지막 열 선택

    req_id_col = find_id_column(req_df)
    master_id_col = find_id_column(master_df)

    print(f"🔍 매칭 키 컬럼 - 요청서: [{req_id_col}] | 마스터: [{master_id_col}]\n")

    # 데이터 타입 통일 (문자열 변환)
    req_df[req_id_col] = req_df[req_id_col].astype(str).str.strip().str.replace('.0', '', regex=False)
    master_df[master_id_col] = master_df[master_id_col].astype(str).str.strip().str.replace('.0', '', regex=False)

    errors = []
    duplicates = []

    # 3. 중복 요청 검사
    valid_ref_df = req_df[~req_df[req_id_col].isin(['nan', 'None', '', 'NaN'])]
    dup_refs = valid_ref_df[valid_ref_df.duplicated(subset=[req_id_col], keep=False)]

    if not dup_refs.empty:
        for ref_num, group in dup_refs.groupby(req_id_col):
            row_numbers = [idx + header_idx + 2 for idx in group.index]
            duplicates.append(f"비고/번호 '{ref_num}' 중복 입력 -> [엑셀 행 위치: {row_numbers}]")

    # 4. 마스터 파일과 대조 및 수식 검토
    for idx, row in req_df.iterrows():
        ref_num = row[req_id_col]
        excel_row_num = idx + header_idx + 2
        
        if pd.isna(ref_num) or ref_num in ['nan', 'None', '']:
            continue

        matched = master_df[master_df[master_id_col] == ref_num]
        
        if matched.empty:
            errors.append(f"[행 {excel_row_num}] 번호 '{ref_num}': 마스터 파일에 해당 번호가 없습니다.")
            continue
        
        master_row = matched.iloc[0]
        
        # 비교할 주요 항목들
        fields_to_check = ['제조사', 'Cat.No', '품명', '규격', '금액']
        for field in fields_to_check:
            # 유효한 열 이름 검색
            req_field_col = next((c for c in req_df.columns if field in c), None)
            master_field_col = next((c for c in master_df.columns if field in c), None)
            
            if req_field_col and master_field_col:
                req_val = str(row.get(req_field_col, '')).strip()
                master_val = str(master_row.get(master_field_col, '')).strip()
                
                if req_val != master_val and req_val != 'nan':
                    errors.append(
                        f"[행 {excel_row_num}] 번호 '{ref_num}' - {field} 불일치 | "
                        f"요청서: '{req_val}' vs Master: '{master_val}'"
                    )

        # 금액 * 청구량 == 총액 검증
        price_col = next((c for c in req_df.columns if '금액' in c), None)
        qty_col = next((c for c in req_df.columns if '청구량' in c), None)
        total_col = next((c for c in req_df.columns if '총액' in c), None)

        if price_col and qty_col and total_col:
            try:
                price = float(row[price_col])
                qty = float(row[qty_col])
                total = float(row[total_col])
                
                if price * qty != total:
                    errors.append(
                        f"[행 {excel_row_num}] 번호 '{ref_num}' - 총액 수식 오류 | "
                        f"계산값({price * qty:,.0f}) != 입력값({total:,.0f})"
                    )
            except (ValueError, TypeError):
                pass

    # 5. 결과 리포트 출력
    print("=" * 65)
    print("              구매요청서 자동 검토 결과 리포트")
    print("=" * 65)

    if duplicates:
        print("\n🔄 [중복 요청 경고]")
        for dup in duplicates:
            print(f" • {dup}")
    else:
        print("\n✅ 중복 신청된 항목이 없습니다.")

    if errors:
        print(f"\n⚠️ [오탈자 및 금액 오류 : 총 {len(errors)}건]")
        for err in errors:
            print(f" • {err}")
    else:
        print("\n✅ 오탈자 및 금액 불일치 항목이 없습니다.")

    print("=" * 65)

except Exception as e:
    print(f"\n❌ 실행 중 오류가 발생했습니다: {e}")