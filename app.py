import streamlit as st

st.set_page_config(
    page_title="Portal de Recepción CD HYO",
    page_icon="📦",
    layout="centered",
)

st.title("📦 Portal de Recepción CD HYO")
st.write("Selecciona la herramienta que necesitas usar:")
st.divider()

col1, col2 = st.columns(2)

with col1:
    st.subheader("1. Punta Negra")
    st.caption("Generar plantilla de recepción Punta Negra.")
    if st.button("Abrir Recepción Punta Negra", use_container_width=True, type="primary"):
        st.switch_page("pages/1_Recepcion_Punta_Negra.py")

with col2:
    st.subheader("2. Control por Vueltas")
    st.caption("Generar guía de recepción por vueltas en bultos.")
    if st.button("Abrir Control por Vueltas", use_container_width=True, type="primary"):
        st.switch_page("pages/2_Recepcion_por_Vueltas.py")

st.divider()
st.caption("Más herramientas se irán agregando aquí próximamente.")
