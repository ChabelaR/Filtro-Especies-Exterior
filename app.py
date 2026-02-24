import streamlit as st
import pandas as pd
import openpyxl
from io import BytesIO

st.title("Filtrador de Especies")
st.write("Subi el Excel con los precios y te devolvemos el archivo filtrado listo para usar.")

archivo = st.file_uploader("Subi tu archivo Excel", type=["xlsx"])

if archivo:
    with st.spinner("Procesando..."):
        df = pd.read_excel(archivo, header=1)
        st.write(f"Archivo leido: {len(df):,} filas en total")

        df_filtrado = df[df["Fuente"].str.strip().str.lower() == "bbg"]
        st.write(f"Filas con fuente bbg: {len(df_filtrado):,}")

        df_filtrado = df_filtrado[df_filtrado["Moneda"].str.strip().str.upper() == "USD EXTERIOR"]
        st.write(f"Filas con moneda USD EXTERIOR: {len(df_filtrado):,}")

        df_final = df_filtrado[["CSVA", "Precio"]].copy()
        df_final["Precio"] = pd.to_numeric(df_final["Precio"], errors="coerce")
        df_final["Precio 2"] = df_final["Precio"] / 10000
        df_final = df_final[["CSVA", "Precio 2"]].rename(columns={"Precio 2": "Precio"})

        st.subheader("Vista previa del resultado")
        st.dataframe(df_final.head(20))

        buffer = BytesIO()
        df_final.to_excel(buffer, index=False)
        buffer.seek(0)

        wb = openpyxl.load_workbook(buffer)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
            for cell in row:
                cell.number_format = "0.00"

        output = BytesIO()
        wb.save(output)
        output.seek(0)

    st.download_button(
        label="Descargar Excel filtrado",
        data=output,
        file_name="Especies_filtrado.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
