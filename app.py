import streamlit as st
import pandas as pd
from openpyxl import load_workbook

# Excel dosya yolu
EXCEL_PATH = r"C:\Users\34580\Desktop\Yakın Okuma\YAKIN OKUMA 1. EKİP.xlsx"
SHEET_NAME = "Sayfa1"   # gerekirse değiştirin

# Excel okuma
def load_data():
    try:
        df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME)
    except FileNotFoundError:
        df = pd.DataFrame(columns=["İSTASYON ADI", "MEKANİK BASINÇ", "E.H.D. BASINÇ",
                                   "MEKANİK SICAKLIK", "E.H.D. SICAKLIK",
                                   "MEKANİK SAYAÇ", "E.H.D. M3", "E.H.D. Sm3"])
    return df

# Excel’e veri ekleme
def append_data(new_data):
    try:
        book = load_workbook(EXCEL_PATH)
        writer = pd.ExcelWriter(EXCEL_PATH, engine="openpyxl")
        writer.book = book
        writer.sheets = {ws.title: ws for ws in book.worksheets}
        start_row = writer.sheets[SHEET_NAME].max_row
        new_data.to_excel(writer, SHEET_NAME, startrow=start_row, index=False, header=False)
        writer.close()
    except FileNotFoundError:
        new_data.to_excel(EXCEL_PATH, sheet_name=SHEET_NAME, index=False)

# Streamlit arayüz
st.title("📊 Saha Veri Girişi")
st.write("Personel sahadan istasyon verilerini girsin ve kaydetsin")

df = load_data()

# İstasyon listesi
istasyonlar = df["İSTASYON ADI"].dropna().unique().tolist() if not df.empty else []
istasyonlar += ["Yeni İstasyon"]

# Giriş alanları
istasyon = st.selectbox("İstasyon Seç", istasyonlar)
mekanik_basinc = st.text_input("MEKANİK BASINÇ (bar)")
ehd_basinc = st.text_input("E.H.D. BASINÇ (bar)")
mekanik_sicaklik = st.text_input("MEKANİK SICAKLIK (°C)")
ehd_sicaklik = st.text_input("E.H.D. SICAKLIK (°C)")
mekanik_sayac = st.text_input("MEKANİK SAYAÇ")
ehd_m3 = st.text_input("E.H.D. M3")
ehd_sm3 = st.text_input("E.H.D. Sm3")

# Kaydet butonu
if st.button("Kaydet"):
    new_row = pd.DataFrame({
        "İSTASYON ADI": [istasyon],
        "MEKANİK BASINÇ": [mekanik_basinc],
        "E.H.D. BASINÇ": [ehd_basinc],
        "MEKANİK SICAKLIK": [mekanik_sicaklik],
        "E.H.D. SICAKLIK": [ehd_sicaklik],
        "MEKANİK SAYAÇ": [mekanik_sayac],
        "E.H.D. M3": [ehd_m3],
        "E.H.D. Sm3": [ehd_sm3]
    })
    append_data(new_row)
    st.success("✅ Veri kaydedildi!")

# Mevcut veriler
st.subheader("📋 Mevcut Veriler")
st.dataframe(df)
