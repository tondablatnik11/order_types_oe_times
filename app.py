import streamlit as st
import pandas as pd
from io import BytesIO

# Nastavení stránky
st.set_page_config(page_title="Sjednocení zakázek", layout="centered")

st.title("Sjednocení zakázek a typů 📦")
st.write("Nahrajte TXT soubor se seznamem zakázek (pořadí bude zachováno) a soubor s typy (Excel nebo CSV), abyste získali spojenou tabulku.")

# 1. Nahrání souborů uživatelem
txt_file = st.file_uploader("1. Nahrajte TXT soubor se seznamem zakázek", type=["txt"])
excel_file = st.file_uploader("2. Nahrajte soubor s detaily (Excel .xlsx nebo .csv)", type=["xlsx", "csv"])

if txt_file is not None and excel_file is not None:
    if st.button("Sjednotit data"):
        try:
            with st.spinner('Zpracovávám data...'):
                # -- Zpracování TXT --
                # Přečteme obsah souboru, dekódujeme z bytů na text a rozdělíme na řádky
                content = txt_file.getvalue().decode("utf-8").splitlines()
                deliveries = [line.strip() for line in content if line.strip()]
                
                df_txt = pd.DataFrame(deliveries, columns=['Delivery'])
                df_txt['Delivery'] = df_txt['Delivery'].astype(str)

                # -- Zpracování Excel/CSV --
                if excel_file.name.endswith('.csv'):
                    df_excel = pd.read_csv(excel_file)
                else:
                    df_excel = pd.read_excel(excel_file)
                
                # Zkontrolujeme, zda existuje sloupec Delivery
                if 'Delivery' not in df_excel.columns:
                    st.error("Nahraný Excel/CSV soubor neobsahuje sloupec s názvem 'Delivery'. Zkontrolujte hlavičku tabulky.")
                else:
                    df_excel['Delivery'] = df_excel['Delivery'].astype(str)

                    # -- Spojení dat --
                    # 'left' merge zachová pořadí podle df_txt
                    df_merged = pd.merge(df_txt, df_excel, on='Delivery', how='left')

                    # -- Příprava Excelu ke stažení do paměti --
                    output = BytesIO()
                    with pd.ExcelWriter(output, engine='openpyxl') as writer:
                        df_merged.to_excel(writer, index=False, sheet_name='Sjednoceno')
                    
                    processed_data = output.getvalue()

                    st.success("Data byla úspěšně sjednocena!")
                    
                    # Tlačítko pro stažení
                    st.download_button(
                        label="📥 Stáhnout výsledek jako Excel",
                        data=processed_data,
                        file_name="sjednocene_zakazky.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
        except Exception as e:
            st.error(f"Nastala chyba při zpracování: {e}")
