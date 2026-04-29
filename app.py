import streamlit as st
import pandas as pd
import io
import re

# 웹앱 기본 설정
st.set_page_config(page_title="엑셀 데이터 추출 및 합산 앱", layout="wide")

st.title("📊 엑셀 데이터 추출 및 합산 앱")
st.write("파일명의 날짜와 주문일을 매칭하여 데이터를 추출하고 합산합니다.")

# 1. 연도 선택 기능 (사용자가 직접 선택하거나 입력)
st.subheader("1. 연도 선택")
selected_year = st.number_input(
    "데이터를 추출할 연도를 입력하세요 (예: 2025)", 
    min_value=2000, 
    max_value=2100, 
    value=2025, 
    step=1
)

# 2. 파일 업로드 기능 (여러 개 파일 동시 업로드)
st.subheader("2. 엑셀 파일 업로드")
uploaded_files = st.file_uploader(
    "'1105분류완료.xlsx' 형태의 엑셀 파일들을 모두 올려주세요.", 
    accept_multiple_files=True, 
    type=['xlsx']
)

# 3. 데이터 처리 및 합산 실행
if uploaded_files:
    if st.button("데이터 추출 및 합산 시작 🚀"):
        all_data = [] # 추출된 데이터를 모을 리스트
        
        # 진행 상태 표시
        progress_text = "데이터를 처리하는 중입니다..."
        my_bar = st.progress(0, text=progress_text)
        
        for idx, file in enumerate(uploaded_files):
            # 파일명에서 날짜(4자리 숫자) 추출 (예: 1105분류완료.xlsx -> 1105)
            match = re.search(r'(\d{4})분류완료', file.name)
            
            if not match:
                st.warning(f"⚠️ '{file.name}' 파일명에서 날짜(4자리)를 찾을 수 없어 건너뜁니다.")
                continue
            
            mmdd = match.group(1)
            target_date = f"{selected_year}{mmdd}" # 예: 20251105
            
            try:
                # 엑셀 파일 읽기
                df = pd.read_excel(file)
                
                # 추출할 필수 컬럼 정의 (C, H, I, J, K, L 열에 해당하는 헤더명)
                required_cols = ['주문일', '브랜드', '상품명', '색상', '사이즈', '수량']
                
                # 파일에 해당 컬럼이 모두 있는지 검증
                missing_cols = [col for col in required_cols if col not in df.columns]
                if missing_cols:
                    st.error(f"❌ '{file.name}' 파일에 다음 필수 컬럼이 없습니다: {', '.join(missing_cols)}")
                    continue
                    
                # 1. 날짜 필터링: '주문일' 컬럼에서 target_date(예: 20251105)와 일치하는 행만 추출
                # (엑셀에서 숫자형으로 인식될 수 있으므로 문자로 변환하여 비교)
                df_filtered = df[df['주문일'].astype(str).str.replace(".0", "", regex=False) == target_date]
                
                # 2. 특정 컬럼만 가져오기
                df_extracted = df_filtered[required_cols]
                
                if not df_extracted.empty:
                    all_data.append(df_extracted)
                else:
                    st.info(f"ℹ️ '{file.name}' 에는 주문일이 '{target_date}'인 데이터가 없습니다.")
                    
            except Exception as e:
                st.error(f"❌ '{file.name}' 처리 중 오류 발생: {e}")
                
            # 프로그레스 바 업데이트
            my_bar.progress((idx + 1) / len(uploaded_files), text=progress_text)
        
        my_bar.empty() # 처리 완료 후 프로그레스 바 숨김
        
        # 4. 결과 파일 생성
        if all_data:
            # 리스트에 모인 모든 데이터프레임을 하나로 이어 붙임
            df_master = pd.concat(all_data, ignore_index=True)
            
            # 주문일(날짜) 순서대로 오름차순 정렬
            df_master = df_master.sort_values(by='주문일')
            
            # Sheet 2를 위한 합산 데이터 생성 (상품명, 색상, 사이즈가 같은 것끼리 수량 합산)
            df_summary = df_master.groupby(['상품명', '색상', '사이즈'], as_index=False)['수량'].sum()
            
            # 메모리 상에서 엑셀 파일로 저장 준비
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                # 시트 1: 이어붙인 전체 데이터
                df_master.to_excel(writer, index=False, sheet_name='전체데이터(순서대로)')
                # 시트 2: 합산 데이터
                df_summary.to_excel(writer, index=False, sheet_name='상품별_수량합산')
            
            output.seek(0) # 파일 포인터를 처음으로 되돌림
            
            st.success("✅ 데이터 추출 및 합산이 성공적으로 완료되었습니다!")
            
            # 다운로드 버튼 제공
            st.download_button(
                label="📥 최종 결과 엑셀 파일 다운로드",
                data=output,
                file_name=f"{selected_year}년_통합_및_합산결과.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.error("조건에 맞는 데이터가 추출되지 않았습니다. 파일과 연도를 다시 확인해주세요.")