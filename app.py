import streamlit as st
import pandas as pd
import io
import re

# 웹앱 기본 설정
st.set_page_config(page_title="엑셀 데이터 추출 및 합산 앱 V3", layout="wide")

st.title("📊 엑셀 데이터 통합 및 3단계 정산 앱")
st.write("파일명의 날짜와 주문일을 매칭하여 데이터를 추출하고, 세 가지 형태의 시트로 요약해 줍니다.")

# 1. 연도 선택 기능
st.subheader("1. 연도 선택")
selected_year = st.number_input(
    "데이터를 추출할 연도를 입력하세요 (예: 2025)", 
    min_value=2000, 
    max_value=2100, 
    value=2025, 
    step=1
)

# 2. 파일 업로드 기능
st.subheader("2. 엑셀 파일 업로드")
uploaded_files = st.file_uploader(
    "'1105분류완료.xlsx' 형태의 엑셀 파일들을 모두 올려주세요.", 
    accept_multiple_files=True, 
    type=['xlsx']
)

# 3. 데이터 처리 및 합산 실행
if uploaded_files:
    if st.button("데이터 추출 및 정산 시작 🚀"):
        all_data = [] # 추출된 데이터를 모을 리스트
        
        progress_text = "데이터를 처리하는 중입니다..."
        my_bar = st.progress(0, text=progress_text)
        
        for idx, file in enumerate(uploaded_files):
            # 파일명에서 날짜(4자리 숫자) 추출
            match = re.search(r'(\d{4})분류완료', file.name)
            
            if not match:
                st.warning(f"⚠️ '{file.name}' 파일명에서 날짜(4자리)를 찾을 수 없어 건너뜁니다.")
                continue
            
            mmdd = match.group(1)
            target_date = f"{selected_year}{mmdd}"
            
            try:
                # 엑셀 파일 읽기
                df = pd.read_excel(file)
                
                # 추가된 필수 컬럼 '도매가격' 포함
                required_cols = ['주문일', '브랜드', '상품명', '색상', '사이즈', '수량', '도매가격']
                
                # 컬럼 존재 여부 체크
                missing_cols = [col for col in required_cols if col not in df.columns]
                if missing_cols:
                    st.error(f"❌ '{file.name}' 파일에 필수 컬럼이 없습니다: {', '.join(missing_cols)}")
                    continue
                    
                # 날짜 필터링
                df['주문일_str'] = df['주문일'].astype(str).str.replace(".0", "", regex=False)
                df_filtered = df[df['주문일_str'] == target_date].copy()
                
                # 필요한 컬럼만 추출
                df_extracted = df_filtered[required_cols]
                
                if not df_extracted.empty:
                    all_data.append(df_extracted)
                    
            except Exception as e:
                st.error(f"❌ '{file.name}' 처리 중 오류 발생: {e}")
                
            my_bar.progress((idx + 1) / len(uploaded_files), text=progress_text)
        
        my_bar.empty()
        
        if all_data:
            # --- Sheet 1: 전체 데이터 통합 ---
            df_master = pd.concat(all_data, ignore_index=True)
            df_master = df_master.sort_values(by='주문일')
            
            # --- Sheet 2: 합산 데이터 생성 (기존 유지) ---
            df_summary = df_master.groupby(['브랜드', '상품명', '색상'], as_index=False)['수량'].sum()
            df_summary.rename(columns={'수량': '수량(색상별 합계)'}, inplace=True)
            
            df_total_per_product = df_summary.groupby('상품명')['수량(색상별 합계)'].sum().reset_index()
            df_total_per_product.rename(columns={'수량(색상별 합계)': '상품 총수량'}, inplace=True)
            
            df_summary_final = pd.merge(df_summary, df_total_per_product, on='상품명', how='left')
            df_summary_final = df_summary_final.sort_values(by=['브랜드', '상품명'])
            
            # --- Sheet 3: 브랜드/상품별 총합 및 도매가격 생성 (새로 추가) ---
            # 브랜드와 상품명을 기준으로 수량은 더하고, 도매가격은 묶인 데이터 중 첫 번째 값을 가져옴
            df_sheet3 = df_master.groupby(['브랜드', '상품명'], as_index=False).agg({'수량': 'sum', '도매가격': 'first'})
            df_sheet3.rename(columns={'수량': '상품수량 총합'}, inplace=True)
            df_sheet3 = df_sheet3.sort_values(by=['브랜드', '상품명'])
            
            # 메모리에 엑셀 파일 생성
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df_master.to_excel(writer, index=False, sheet_name='1_전체데이터(날짜순)')
                df_summary_final.to_excel(writer, index=False, sheet_name='2_색상별_합산')
                df_sheet3.to_excel(writer, index=False, sheet_name='3_상품별_총합_도매가')
            
            output.seek(0)
            
            st.success("✅ 시트 3개가 포함된 최종 정산 파일 처리가 완료되었습니다!")
            
            st.download_button(
                label="📥 3단계 정산 결과 엑셀 다운로드",
                data=output,
                file_name=f"{selected_year}년_통합정산_결과.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.error("조건에 맞는 데이터가 없습니다.")
