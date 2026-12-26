from pathlib import Path

import streamlit as st

LOGO = Path(__file__).parent / "logo.png"

st.set_page_config(page_title="Herramientas de análisis", layout="wide")

if LOGO.exists():
    st.logo(str(LOGO), size="large")

# Para agregar un programa: crear su archivo en programas/ y sumar una línea aquí
pagina = st.navigation({
    "UPS": [
        st.Page("programas/huawei_ups.py", title="Graficador UPS Huawei"),
    ],
})
pagina.run()
