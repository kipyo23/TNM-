import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="TNM 투어 월별 정산 자동 집계", layout="wide")
st.title("TNM 투어 월별 정산 자동 집계")

uploaded_file = st.file_uploader("📤 엑셀 파일 업로드", type=["xlsx"])

if uploaded_file:
    xls = pd.ExcelFile(uploaded_file)
    event_sheets = [s for s in xls.sheet_names if s.startswith("행사")]

    def extract_event_info_fixed(df_raw):
        df = df_raw.copy().fillna('')
        info = {}
        try:
            info['날짜'] = pd.to_datetime(df.iloc[4, 3]).date()
        except:
            info['날짜'] = None
        try:
            info['행사번호'] = str(df.iloc[5, 3]).strip()
        except:
            info['행사번호'] = None
        try:
            info['총지출(마나트)'] = float(str(df.iloc[13, 3]).replace(',', ''))
        except:
            info['총지출(마나트)'] = 0.0
        try:
            info['총지출(원화)'] = float(str(df.iloc[13, 4]).replace(',', ''))
        except:
            info['총지출(원화)'] = 0.0

        pay_methods = ['바우처', '인보이스', '현금']
        for pay in pay_methods:
            mask = df.iloc[:, -1].astype(str).str.contains(pay)
            manat_sum = 0.0
            krw_sum = 0.0
            for idx in df[mask].index:
                try:
                    manat_sum += float(str(df.iloc[idx, 3]).replace(',', ''))
                except:
                    pass
                try:
                    krw_sum += float(str(df.iloc[idx, 4]).replace(',', ''))
                except:
                    pass
            info[f'{pay}(마나트)'] = manat_sum
            info[f'{pay}(원화)'] = krw_sum
        return info

    records_fixed = []
    for s in event_sheets:
        df_s = pd.read_excel(xls, sheet_name=s, header=None)
        rec = extract_event_info_fixed(df_s)
        rec['시트명'] = s
        records_fixed.append(rec)

    df_events_fixed = pd.DataFrame(records_fixed)
    df_events_fixed['월'] = pd.to_datetime(df_events_fixed['날짜']).dt.to_period('M')

    monthly_summary = df_events_fixed.groupby('월').agg({
        '총지출(마나트)': 'sum',
        '총지출(원화)': 'sum',
        '바우처(마나트)': 'sum',
        '바우처(원화)': 'sum',
        '인보이스(마나트)': 'sum',
        '인보이스(원화)': 'sum',
        '현금(마나트)': 'sum',
        '현금(원화)': 'sum',
    }).reset_index()

    st.subheader("📊 행사별 집계")
    st.dataframe(df_events_fixed)

    st.subheader("📅 월별 합계")
    st.dataframe(monthly_summary)

    # 다운로드 버튼
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_events_fixed.to_excel(writer, index=False, sheet_name="행사별 집계")
        monthly_summary.to_excel(writer, index=False, sheet_name="월별 집계")
    output.seek(0)

    st.download_button(
        label="📥 엑셀 다운로드",
        data=output,
        file_name="TNM_정산_집계.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
