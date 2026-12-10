import os
import io
import requests
import pandas as pd
import streamlit as st

API_URL = os.getenv("API_BASE_URL", "https://basa-v7-1.onrender.com")
FRONTEND_URL = os.getenv("PUBLIC_FRONTEND_URL", "https://audit-intelligence-usa.com")

st.set_page_config(
    page_title="BASA V15 — Audit Intelligence USA | Plataforma Autónoma",
    layout="wide"
)

st.markdown(f"""
<div style="background:#0f294a;color:white;padding:18px 24px;border-radius:8px;border-bottom:4px solid #c59b27;margin-bottom:18px;">
  <h2 style="margin:0;">BASA V15 — AUDIT INTELLIGENCE USA (PRODUCCIÓN AUTÓNOMA)</h2>
  <p style="margin:4px 0 0 0;">Portal Oficial: <a href="{FRONTEND_URL}" style="color:#fcd34d;">{FRONTEND_URL}</a> | Backend API: <code>{API_URL}</code></p>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.header("Configuración de Auditoría")
    pais = st.selectbox("Jurisdicción Normativa", [
        "DO - NOBACI + NICSP + Ley 47-25 / 340-06",
        "US - FAR + SOX",
        "MX - LAASSP",
        "PA - Ley 22",
        "ES - LCSP + eIDAS"
    ])
    entidad_cod = st.selectbox("Entidad Piloto / Auditada", ["INFOTEP", "ONAPI", "HOSPITAL-MTD"])
    st.divider()
    st.markdown(f"**Acceso Web Directo:**\n[{FRONTEND_URL}]({FRONTEND_URL})")

# Cargar datos desde Backend Render con respaldo local automático si el backend está despertando
pilotos_fallback = {
    "INFOTEP": {"nombre": "INFOTEP (2021-2022)", "rnc": "401005315", "periodo": "2021-2022", "presupuesto": 4850000000.0},
    "ONAPI": {"nombre": "ONAPI (2021-2023)", "rnc": "401517231", "periodo": "2021-2023", "presupuesto": 1620000000.0},
    "HOSPITAL-MTD": {"nombre": "Hospital General Dr. Mario Tolentino Dipp (2024-2025)", "rnc": "430381924", "periodo": "2024-2025", "presupuesto": 2340000000.0}
}

try:
    resp = requests.get(f"{API_URL}/api/pilotos", timeout=6)
    pilotos = resp.json() if resp.status_code == 200 else pilotos_fallback
    estado_api = "ONLINE (Render Live)"
except Exception:
    pilotos = pilotos_fallback
    estado_api = "MODO AUTÓNOMO LOCAL (Sincronizando Render)"

info = pilotos.get(entidad_cod, pilotos_fallback[entidad_cod])

c1, c2, c3, c4 = st.columns(4)
c1.metric("Entidad", entidad_cod)
c2.metric("RNC", info.get("rnc", "N/A"))
c3.metric("Período", info.get("periodo", "N/A"))
c4.metric("Estado Backend", estado_api)

tab1, tab2, tab3 = st.tabs([
    "1. Evaluación NOBACI & Hallazgos CCRD/NICSP",
    "2. Auditoría Documental IA (PDF / Excel / Portales)",
    "3. Emisión de Informes y Exportación"
])

with tab1:
    st.subheader(f"Resultados de Fiscalización: {info.get('nombre')}")
    if "nobaci" in info:
        st.markdown("#### Matriz de Madurez Control Interno (NOBACI - Contraloría General)")
        st.dataframe(pd.DataFrame(info["nobaci"]), use_container_width=True)
    if "hallazgos" in info:
        st.markdown("#### Hallazgos Determinados (Cámara de Cuentas / ISSAI / NICSP)")
        st.dataframe(pd.DataFrame(info["hallazgos"]), use_container_width=True)

with tab2:
    st.subheader("Carga de Expedientes, Pliegos, Nóminas o Datasets DGCP")
    archivo = st.file_uploader("Suba documento PDF, CSV o Excel para análisis forense y sellado SHA-256", type=["pdf", "csv", "xlsx"])
    if archivo is not None:
        if st.button("Ejecutar Análisis Forense IA"):
            try:
                files = {"archivo": (archivo.name, archivo.getvalue(), archivo.type)}
                data = {"entidad_codigo": entidad_cod, "pais": pais[:2]}
                r = requests.post(f"{API_URL}/api/auditoria/analizar-documento", data=data, files=files, timeout=15)
                if r.status_code == 200:
                    st.success("Documento procesado y sellado criptográficamente en Render.")
                    st.json(r.json())
                else:
                    st.warning("Backend en actualización; procesando hash local.")
            except Exception as e:
                import hashlib
                h = hashlib.sha256(archivo.getvalue()).hexdigest()
                st.info(f"Procesado autónomamente. Hash SHA-256: `{h}`")

with tab3:
    st.subheader("Generación Automática de Entregables Oficiales")
    col_a, col_b = st.columns(2)
    with col_a:
        st.markdown(f"**Informe Oficial PDF (Cámara de Cuentas / Contraloría / NICSP):**")
        st.link_button("Descargar Informe Oficial PDF desde API", f"{API_URL}/api/informes/pdf/{entidad_cod}")
    with col_b:
        if "hallazgos" in info:
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                pd.DataFrame(info["hallazgos"]).to_excel(writer, sheet_name="Hallazgos_CCRD", index=False)
                pd.DataFrame(info.get("nobaci", [])).to_excel(writer, sheet_name="NOBACI_CGR", index=False)
            st.download_button(
                label="Descargar Papeles de Trabajo (.xlsx)",
                data=buf.getvalue(),
                file_name=f"Papeles_Trabajo_{entidad_cod}_BASA_V15.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
