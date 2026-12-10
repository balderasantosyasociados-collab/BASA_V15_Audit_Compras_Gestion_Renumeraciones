import os
import io
import re
import sys
import json
import html
import hashlib
import datetime
import subprocess
import importlib
import requests
import pandas as pd
import streamlit as st


def _asegurar_paquete(modulo: str, paquete_pip: str) -> bool:
    try:
        importlib.import_module(modulo)
        return True
    except ImportError:
        try:
            subprocess.run(
                [sys.executable, "-m", "pip", "install", "--quiet", paquete_pip],
                check=False,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            importlib.invalidate_caches()
            importlib.import_module(modulo)
            return True
        except Exception:
            return False


OPENPYXL_AVAILABLE = _asegurar_paquete("openpyxl", "openpyxl")
PDFPLUMBER_AVAILABLE = _asegurar_paquete("pdfplumber", "pdfplumber")
DOCX_AVAILABLE = _asegurar_paquete("docx", "python-docx")

API_URL = os.getenv("API_BASE_URL", "https://basa-v7-1.onrender.com")
FRONTEND_URL = os.getenv("PUBLIC_FRONTEND_URL", "https://audit-intelligence-usa.com")

st.set_page_config(
    page_title="BASA V15 — Suite Integral de Auditoría Forense y Control Público",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Interfaz clara de alto contraste (fondo claro y texto negro)
st.markdown(
    """
    <style>
    .stApp {
        background-color: #F4F6F9;
        color: #000000;
    }
    h1, h2, h3, h4, h5, p, label, span, div, li {
        color: #000000;
    }
    .basa-header {
        background-color: #FFFFFF;
        color: #000000;
        padding: 16px 22px;
        border-radius: 8px;
        border: 1px solid #CBD5E1;
        border-left: 6px solid #1E3A8A;
        margin-bottom: 14px;
    }
    .basa-header a {
        color: #1E3A8A;
        font-weight: 600;
    }
    .basa-box {
        background-color: #FFFFFF;
        color: #000000;
        padding: 14px 18px;
        border-radius: 8px;
        border: 1px solid #D0D7DE;
        margin-bottom: 12px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

AREAS_SUJETO_AUDITORIA = {
    "Nóminas y Remuneraciones": {
        "codigo_pt": "PT-NOM",
        "carpeta": "01_Nominas_Remuneraciones",
        "normativa": "Ley 41-08 (Función Pública), Dec. 523-09, Ley 10-07, Ley 18-24, NOBACI, NICSP 25, ISSAI / NIA",
        "proceso": "Liquidación, dispersión y control de sueldos, salarios, incentivos y compensaciones",
        "procedimientos": [
            "Cruzar padrón de nómina pagada contra registros de ingreso, desvinculación y asistencia/marcaje.",
            "Detectar cédulas o nombres duplicados, cuentas bancarias compartidas y pagos sin respaldo.",
            "Evaluar razonabilidad y autorización previa de horas extras, bonificaciones y compensaciones.",
        ],
    },
    "Recursos Humanos y Pagos": {
        "codigo_pt": "PT-RRHH",
        "carpeta": "02_RRHH_y_Pagos",
        "normativa": "Ley 41-08, Dec. 523-09, Dec. 491-07, Ley 10-07, NOBACI (ADC-3-005 / 006), ISSAI / NIA",
        "proceso": "Gestión de expedientes, acciones de personal, compatibilidad/incompatibilidades y pagos asociados",
        "procedimientos": [
            "Verificar expedientes de personal, decretos/resoluciones de nombramiento, escalas y cargos aprobados.",
            "Validar compatibilidad de cargos y segregación de funciones entre RR.HH., nómina y tesorería.",
            "Comprobar la correspondencia entre novedades aprobadas y los pagos efectivamente ejecutados.",
        ],
    },
    "Ejecución Presupuestaria": {
        "codigo_pt": "PT-PPTO",
        "carpeta": "03_Ejecucion_Presupuestaria",
        "normativa": "Ley 126-01 / Ley 423-06 (Presupuesto Público), Ley 10-07, Ley 18-24, NICSP 24, NOBACI",
        "proceso": "Formulación, modificaciones, apropiación, compromiso, devengado y ejecución presupuestaria",
        "procedimientos": [
            "Conciliar presupuesto inicial, modificaciones/traspasos aprobados, presupuesto vigente y ejecutado.",
            "Identificar partidas sobreejecutadas, compromisos sin disponibilidad o devengados sin respaldo.",
            "Contrastarla ejecución presupuestaria del período seleccionado con los desembolsos y estados financieros.",
        ],
    },
    "Compras y Contrataciones": {
        "codigo_pt": "PT-COMP",
        "carpeta": "04_Compras_Contrataciones",
        "normativa": "Ley 340-06 / Ley 47-25 (Compras y Contrataciones), Dec. 416-23, Ley 10-07, Ley 18-24, NOBACI, ISSAI",
        "proceso": "Planificación anual, selección de oferentes, adjudicación, contratos, recepciones y pagos a suplidores",
        "procedimientos": [
            "Revisar expedientes de contratación, pliegos, informes periciales, adjudicaciones y garantías.",
            "Analizar fraccionamiento de compras, recurrencia de proveedores y precios/montos atípicos.",
            "Verificar actas de recepción conforme de bienes, obras o servicios antes del pago.",
        ],
    },
    "Control de Inventarios / Almacén": {
        "codigo_pt": "PT-INV",
        "carpeta": "05_Inventarios_Almacen",
        "normativa": "NICSP 12 (Inventarios), Ley 10-07, Ley 18-24, NOBACI, NIA 501 / ISSAI",
        "proceso": "Recepción, custodia, rotación (FIFO/FEFO), despachos, mermas, obsolescencia y conteos físicos",
        "procedimientos": [
            "Conciliar registros de entradas/salidas (kardex) con compras recibidas y conteos físicos.",
            "Evaluar bienes vencidos, dañados, de lento movimiento, mermas no justificadas y faltantes.",
            "Verificar actas de despacho firmadas y custodia física adecuada del almacén.",
        ],
    },
    "Cuentas por Cobrar e Ingresos": {
        "codigo_pt": "PT-CXC",
        "carpeta": "06_Cuentas_por_Cobrar_Ingresos",
        "normativa": "NICSP 9 / NICSP 23 (Ingresos de transacciones con/sin contraprestación), NICSP 104 / deterioro, Ley 10-07, NOBACI",
        "proceso": "Facturación, liquidación de tasas/derechos, recaudación, antigüedad de saldos, cobros y provisión/castigo",
        "procedimientos": [
            "Validar integridad de ingresos facturados/recaudados y su depósito oportuno en cuentas oficiales.",
            "Analizar antigüedad de cuentas por cobrar, saldos vencidos, conciliaciones de auxiliares y estimaciones de deterioro.",
            "Verificar autorizaciones de notas de crédito, condonaciones, ajustes o castigos de cartera.",
        ],
    },
    "Activos Fijos y Depreciación": {
        "codigo_pt": "PT-ACT",
        "carpeta": "07_Activos_Fijos",
        "normativa": "NICSP 17 (Propiedades, Planta y Equipo), NICSP 21/26 (Deterioro), Ley 10-07, Ley 18-24, NOBACI",
        "proceso": "Alta, codificación, asignación de custodia, vida útil, depreciación, revaluación, mejoras y bajas",
        "procedimientos": [
            "Cruzar el mayor de activos fijos con el inventario físico y actas de asignación por responsable.",
            "Recalcular depreciaciones acumuladas, vidas útiles y verificar bajas o transferencias autorizadas.",
            "Inspeccionar indicios de deterioro, ociosidad o falta de resguardo físico y documental.",
        ],
    },
    "Tesorería y Bancos": {
        "codigo_pt": "PT-TES",
        "carpeta": "08_Tesoreria_Bancos",
        "normativa": "Ley 10-07, Ley 126-01, Dec. 491-07, NICSP 6 / gestión de efectivo, NOBACI, NIA 505 / ISSAI",
        "proceso": "Manejo de cuentas bancarias, conciliaciones, cheques/transferencias, fondos fijos/caja chica y firmas mancomunadas",
        "procedimientos": [
            "Revisar conciliaciones bancarias mensuales, partidas conciliatorias antiguas y cheques pendientes/anulados.",
            "Auditar arqueos de caja chica/fondos rotatorios, comprobantes de desembolso y firmas autorizadas.",
            "Detectar transferencias repetitivas, cuentas concentradas o movimientos sin soporte contable.",
        ],
    },
    "Ingresos, Costos y Gastos": {
        "codigo_pt": "PT-ICG",
        "carpeta": "09_Ingresos_Costos_Gastos",
        "normativa": "NICSP 1, NICSP 9, NICSP 12, NICSP 23, Ley 10-07, Ley 18-24, NICC 1 / NIGC 1, ISSAI / NIA",
        "proceso": "Reconocimiento, devengo, clasificación por naturaleza/programa, costos directos/indirectos y corte del período",
        "procedimientos": [
            "Verificar corte de operaciones al inicio y cierre del período auditado (Desde - Hasta).",
            "Evaluar clasificación correcta de ingresos, costos y gastos, evitando gastos ficticios o indebidos.",
            "Comprobar la correspondencia entre los registros contables y los soportes primarios.",
        ],
    },
    "Impuestos y Retenciones Fiscales": {
        "codigo_pt": "PT-IMP",
        "carpeta": "10_Impuestos_Retenciones",
        "normativa": "Código Tributario (Ley 11-92 y normas DGII), Ley 87-01 (TSS), Ley 10-07, Ley 18-24, ISSAI / NIA",
        "proceso": "Retenciones de ITBIS, ISR, pagos a proveedores/profesionales, aportes/cotizaciones y declaraciones/pagos oportunos",
        "procedimientos": [
            "Recalcular retenciones fiscales y cotizaciones aplicables sobre pagos y nóminas del período.",
            "Cruzar montos retenidos/causados con declaraciones juradas y comprobantes de pago/entero.",
            "Identificar omisiones de retención, subdeclaraciones, multas, recargos o contingencias fiscales.",
        ],
    },
    "Tecnología, Seguridad y Publicidad": {
        "codigo_pt": "PT-TIC-PUB",
        "carpeta": "11_Tecnologia_Seguridad_Publicidad",
        "normativa": "Ley 200-04 (Libre Acceso a la Información Pública), Ley 53-07 (Crímenes y Delitos de Alta Tecnología), Ley 172-13, Ley 10-07, Ley 18-24, NOBACI, NIGC / NICC",
        "proceso": "Seguridad de la información, controles de acceso/respaldos, integridad de datos y publicación/transparencia legal",
        "procedimientos": [
            "Evaluar controles de acceso, segregación de roles en sistemas, respaldos e integridad de archivos (SHA-256).",
            "Verificar cumplimiento de obligaciones de publicación, transparencia activa y resguardo de datos.",
            "Comprobar trazabilidad de cambios y disponibilidad de información soporte para fiscalización.",
        ],
    },
}

TIPOS_AUDITORIA_CATALOGO = {
    "Integral / Combinada (Financiera, Cumplimiento y Control)": "Examen amplio de estados/operaciones, marco legal, control interno y áreas seleccionadas.",
    "Financiera (NICSP / ISSAI / NIA)": "Dictamen y verificación sobre razonabilidad, integridad, valuación y presentación de saldos y operaciones.",
    "Cumplimiento y Legalidad": "Verificación de apego a leyes, reglamentos, decretos, resoluciones, pliegos y normas vigentes.",
    "Forense / Antifraude": "Investigación enfocada en indicios de irregularidades, anomalías, duplicidades, desvíos o inconsistencias.",
    "Especial": "Revisión focalizada sobre un tema, período, contrato, programa o cuenta específica.",
    "Operacional / Gestión y Desempeño": "Evaluación de economía, eficiencia, eficacia y cumplimiento de metas y procesos.",
    "Tecnología, Seguridad y Transparencia": "Revisión de integridad de datos, controles de sistemas, seguridad y obligaciones de publicidad/transparencia.",
}


def calcular_sha256(contenido: bytes) -> str:
    return hashlib.sha256(contenido).hexdigest()


def _limpiar_numero(valor) -> float:
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return 0.0
    s = str(valor).strip()
    if not s:
        return 0.0
    negativo = s.startswith("(") and s.endswith(")")
    s_limpio = re.sub(r"[^\d.\-]", "", s)
    if not s_limpio or s_limpio in ["-", "."]:
        return 0.0
    try:
        num = float(s_limpio)
        return -abs(num) if negativo else num
    except Exception:
        return 0.0


def _df_a_xml_spreadsheet(hojas: dict[str, pd.DataFrame]) -> bytes:
    """Genera un libro Excel 2003 XML (.xls) válido sin depender de openpyxl."""
    partes = [
        '<?xml version="1.0"?>',
        '<?mso-application progid="Excel.Sheet"?>',
        '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"',
        ' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">',
    ]
    for nombre_hoja, df in hojas.items():
        nombre_seguro = re.sub(r"[:\\/?*\[\]]", "_", str(nombre_hoja))[:31] or "Hoja"
        partes.append(f'<Worksheet ss:Name="{html.escape(nombre_seguro)}"><Table>')
        if df is None or df.empty:
            partes.append('<Row><Cell><Data ss:Type="String">Sin registros</Data></Cell></Row>')
        else:
            partes.append("<Row>")
            for col in df.columns:
                partes.append(f'<Cell><Data ss:Type="String">{html.escape(str(col))}</Data></Cell>')
            partes.append("</Row>")
            for _, fila in df.iterrows():
                partes.append("<Row>")
                for val in fila:
                    if val is None or (isinstance(val, float) and pd.isna(val)):
                        partes.append('<Cell><Data ss:Type="String"></Data></Cell>')
                    elif isinstance(val, (int, float)) and not isinstance(val, bool):
                        partes.append(f'<Cell><Data ss:Type="Number">{val}</Data></Cell>')
                    else:
                        partes.append(f'<Cell><Data ss:Type="String">{html.escape(str(val))}</Data></Cell>')
                partes.append("</Row>")
        partes.append("</Table></Worksheet>")
    partes.append("</Workbook>")
    return "\n".join(partes).encode("utf-8")


def construir_excel_papeles_trabajo(
    metadata: dict,
    hallazgos_df: pd.DataFrame,
    programa_df: pd.DataFrame,
    evidencias_df: pd.DataFrame,
) -> tuple[bytes, str, str]:
    hojas = {
        "Resumen_Expediente": pd.DataFrame([{"Campo": k, "Valor": str(v)} for k, v in metadata.items()]),
        "Hallazgos": hallazgos_df if hallazgos_df is not None and not hallazgos_df.empty else pd.DataFrame(
            columns=["ID", "Area", "Tipo_Auditoria", "Titulo", "Riesgo", "Monto_RD", "Modalidad_Revision", "Condicion", "Criterio", "Evidencia_Enlace", "Recomendacion"]
        ),
        "Programa_Procedimientos": programa_df if programa_df is not None and not programa_df.empty else pd.DataFrame(
            columns=["Codigo_PT", "Area", "Proceso", "Procedimiento", "Modalidad", "Carpeta_Evidencia", "Estado"]
        ),
        "Carpetas_Evidencias": evidencias_df if evidencias_df is not None and not evidencias_df.empty else pd.DataFrame(
            columns=["Carpeta", "Archivo_o_Documento", "Enlace_o_Ubicacion_Fisica", "SHA256", "Verificacion_Online", "Verificacion_Fisica", "Notas"]
        ),
    }

    if OPENPYXL_AVAILABLE:
        try:
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                for hoja_nombre, df_h in hojas.items():
                    df_h.to_excel(writer, sheet_name=re.sub(r"[:\\/?*\[\]]", "_", hoja_nombre)[:31], index=False)
            return (
                buf.getvalue(),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                "xlsx",
            )
        except Exception:
            pass

    return (
        _df_a_xml_spreadsheet(hojas),
        "application/vnd.ms-excel",
        "xls",
    )


def construir_informe_word(
    metadata: dict,
    hallazgos_df: pd.DataFrame,
    programa_df: pd.DataFrame,
    evidencias_df: pd.DataFrame,
) -> tuple[bytes, str, str]:
    if DOCX_AVAILABLE:
        doc = docx.Document()
        doc.add_heading("INFORME DE AUDITORÍA — BASA V15", level=1)
        for k, v in metadata.items():
            doc.add_paragraph(f"{k}: {v}")

        doc.add_heading("1. Programa, Procesos y Procedimientos", level=2)
        if programa_df is not None and not programa_df.empty:
            for _, r in programa_df.iterrows():
                doc.add_paragraph(
                    f"[{r.get('Codigo_PT', '')}] {r.get('Area', '')} | {r.get('Proceso', '')} | "
                    f"Estado: {r.get('Estado', '')} | Carpeta: {r.get('Carpeta_Evidencia', '')}\n"
                    f"Procedimiento: {r.get('Procedimiento', '')}"
                )
        else:
            doc.add_paragraph("Sin procedimientos registrados.")

        doc.add_heading("2. Hallazgos y Observaciones Determinadas", level=2)
        if hallazgos_df is not None and not hallazgos_df.empty:
            for _, h in hallazgos_df.iterrows():
                monto = _limpiar_numero(h.get("Monto_RD", 0))
                doc.add_paragraph(
                    f"[{h.get('ID', '')}] {h.get('Area', '')} ({h.get('Tipo_Auditoria', '')}) — "
                    f"{h.get('Titulo', '')} | Riesgo: {h.get('Riesgo', '')} | Efecto: RD$ {monto:,.2f}\n"
                    f"Condición: {h.get('Condicion', '')}\n"
                    f"Criterio: {h.get('Criterio', '')}\n"
                    f"Evidencia / Enlace: {h.get('Evidencia_Enlace', '')}\n"
                    f"Recomendación: {h.get('Recomendacion', '')}"
                )
        else:
            doc.add_paragraph("Sin hallazgos registrados.")

        doc.add_heading("3. Índice de Carpetas y Evidencias", level=2)
        if evidencias_df is not None and not evidencias_df.empty:
            for _, e in evidencias_df.iterrows():
                doc.add_paragraph(
                    f"Carpeta: {e.get('Carpeta', '')} | Documento: {e.get('Archivo_o_Documento', '')} | "
                    f"Enlace/Ubicación: {e.get('Enlace_o_Ubicacion_Fisica', '')} | "
                    f"Online: {e.get('Verificacion_Online', '')} | Física: {e.get('Verificacion_Fisica', '')} | "
                    f"SHA-256: {str(e.get('SHA256', ''))[:16]}..."
                )
        else:
            doc.add_paragraph("Sin evidencias registradas.")

        buf = io.BytesIO()
        doc.save(buf)
        return (
            buf.getvalue(),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "docx",
        )

    lineas = ["INFORME DE AUDITORÍA — BASA V15", "=" * 60]
    for k, v in metadata.items():
        lineas.append(f"{k}: {v}")
    lineas.append("=" * 60)
    if hallazgos_df is not None and not hallazgos_df.empty:
        for _, h in hallazgos_df.iterrows():
            monto = _limpiar_numero(h.get("Monto_RD", 0))
            lineas.append(f"[{h.get('ID', '')}] {h.get('Area', '')} — {h.get('Titulo', '')} | RD$ {monto:,.2f}")
            lineas.append(f"Condición: {h.get('Condicion', '')}")
            lineas.append(f"Criterio: {h.get('Criterio', '')}")
            lineas.append(f"Recomendación: {h.get('Recomendacion', '')}")
            lineas.append("-" * 40)
    return "\n".join(lineas).encode("utf-8"), "text/plain; charset=utf-8", "txt"


def leer_archivo_real(nombre: str, contenido: bytes) -> tuple[pd.DataFrame | None, str]:
    ext = os.path.splitext(nombre.lower())[1]
    if ext == ".csv":
        for sep in [",", ";", "\t", "|"]:
            for enc in ["utf-8-sig", "utf-8", "latin-1"]:
                try:
                    df_t = pd.read_csv(io.BytesIO(contenido), sep=sep, encoding=enc)
                    if df_t.shape[1] >= 1 and len(df_t) > 0:
                        return df_t, f"CSV ({sep}, {enc})"
                except Exception:
                    continue
        return None, "No se pudo leer el CSV."
    if ext in [".xlsx", ".xls"]:
        try:
            return pd.read_excel(io.BytesIO(contenido)), f"Excel ({ext})"
        except Exception as e:
            return None, f"Error al leer Excel: {e}"
    if ext == ".pdf":
        filas = []
        lineas_txt = []
        if PDFPLUMBER_AVAILABLE:
            try:
                with pdfplumber.open(io.BytesIO(contenido)) as pdf:
                    for p in pdf.pages[:30]:
                        t = p.extract_text()
                        if t:
                            lineas_txt.extend([ln.strip() for ln in t.splitlines() if ln.strip()])
                        for tab in p.extract_tables() or []:
                            for fila in tab:
                                if fila and any(str(c or "").strip() for c in fila):
                                    filas.append([str(c or "").strip() for c in fila])
            except Exception:
                pass
        if len(filas) >= 2:
            enc = filas[0]
            ancho = len(enc)
            norm = [(r + [""] * ancho)[:ancho] if len(r) < ancho else r[:ancho] for r in filas[1:]]
            return pd.DataFrame(norm, columns=enc), "PDF (Tablas extraídas)"
        if lineas_txt:
            return pd.DataFrame({"Contenido_PDF": lineas_txt[:300]}), "PDF (Texto extraído)"
        return None, "PDF sin texto o tablas legibles."
    if ext == ".txt":
        texto = contenido.decode("utf-8", errors="ignore")
        lineas = [ln.strip() for ln in texto.splitlines() if ln.strip()][:300]
        return pd.DataFrame({"Contenido_TXT": lineas}), "Texto plano (.txt)"
    return None, f"Archivo binario/soporte ({ext}) sellado con SHA-256."


def construir_programa_areas(areas_seleccionadas: list[str], modalidad: str) -> pd.DataFrame:
    filas = []
    contador = 1
    for area in areas_seleccionadas:
        cfg = AREAS_SUJETO_AUDITORIA.get(area, {})
        for idx, proc in enumerate(cfg.get("procedimientos", ["Ejecutar pruebas sustantivas y de control sobre el área."]), start=1):
            filas.append({
                "Codigo_PT": f"{cfg.get('codigo_pt', 'PT-AUD')}-{contador:02d}",
                "Area": area,
                "Proceso": cfg.get("proceso", area),
                "Procedimiento": proc,
                "Modalidad": modalidad,
                "Carpeta_Evidencia": cfg.get("carpeta", "00_Evidencias"),
                "Estado": "Pendiente",
            })
            contador += 1
    return pd.DataFrame(filas)


def auditar_tabla_real(
    df: pd.DataFrame,
    nombre_archivo: str,
    sha256_hash: str,
    areas_activas: list[str],
    tipos_auditoria: list[str],
    modalidad: str,
    enlace_o_carpeta: str,
) -> list[dict]:
    if df is None or df.empty:
        return []

    hallazgos = []
    tipo_str = ", ".join(tipos_auditoria) if tipos_auditoria else "Integral"
    area_defecto = areas_activas[0] if areas_activas else "Ingresos, Costos y Gastos"

    def _area_si_activa(candidata: str) -> str:
        return candidata if candidata in areas_activas else area_defecto

    cols_lower = {str(c).strip().lower(): str(c) for c in df.columns}

    def _find_col(palabras):
        for p in palabras:
            for cl, orig in cols_lower.items():
                if p in cl:
                    return orig
        return None

    # 1. Integridad tecnológica y legal
    dups = int(df.duplicated().sum())
    if dups > 0:
        area_t = _area_si_activa("Tecnología, Seguridad y Publicidad")
        hallazgos.append({
            "ID": f"AUD-{sha256_hash[:5].upper()}-DUP",
            "Area": area_t,
            "Tipo_Auditoria": tipo_str,
            "Titulo": f"Registros exactamente duplicados ({dups} filas)",
            "Riesgo": "ALTO",
            "Monto_RD": 0.0,
            "Modalidad_Revision": modalidad,
            "Condicion": f"Se detectaron {dups} filas idénticas en '{nombre_archivo}'.",
            "Criterio": AREAS_SUJETO_AUDITORIA[area_t]["normativa"],
            "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
            "Recomendacion": "Depurar registros duplicados, validar respaldo y revisar integridad de la fuente.",
        })

    nulos = int(df.isna().sum().sum())
    if nulos > 0:
        area_t = _area_si_activa("Tecnología, Seguridad y Publicidad")
        hallazgos.append({
            "ID": f"AUD-{sha256_hash[:5].upper()}-NUL",
            "Area": area_t,
            "Tipo_Auditoria": tipo_str,
            "Titulo": f"Celdas o campos vacíos en el registro ({nulos} celdas)",
            "Riesgo": "MEDIO",
            "Monto_RD": 0.0,
            "Modalidad_Revision": modalidad,
            "Condicion": f"Existen {nulos} celdas vacías o sin información en '{nombre_archivo}'.",
            "Criterio": AREAS_SUJETO_AUDITORIA[area_t]["normativa"],
            "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
            "Recomendacion": "Completar información faltante y reforzar controles de captura y validación.",
        })

    # 2. Cruces por dominio
    col_id_persona = _find_col(["cedula", "cédula", "dni", "empleado", "servidor", "nombre"])
    col_salario = _find_col(["salario", "sueldo", "remuneracion", "remuneración", "nomina", "nómina", "bruto", "neto"])
    col_asistencia = _find_col(["asistencia", "marcaje", "dias", "días", "marcado"])
    col_ppto = _find_col(["presupuesto", "apropiado", "vigente", "ppto"])
    col_ejec = _find_col(["ejecutado", "devengado", "comprometido"])
    col_prov = _find_col(["proveedor", "suplidor", "contratista", "orden", "compra", "licitacion", "licitación"])
    col_cxc = _find_col(["cobrar", "cxc", "cartera", "factura", "ingreso", "recaudado"])
    col_act = _find_col(["activo", "bien", "placa", "inventario", "kardex", "depreciacion", "depreciación"])
    col_cta = _find_col(["cuenta", "banco", "cheque", "transferencia", "tesoreria", "tesorería"])
    col_imp = _find_col(["impuesto", "itbis", "isr", "retencion", "retención", "tss", "dgii"])
    col_monto_gral = _find_col(["monto", "total", "valor", "costo", "gasto", "importe"])

    if col_id_persona:
        s_id = df[col_id_persona].astype(str).str.strip()
        s_val = s_id[~s_id.isin(["", "nan", "None"])]
        rep_id = s_val[s_val.duplicated(keep=False)].unique()
        if len(rep_id) > 0:
            area_n = _area_si_activa("Nóminas y Remuneraciones") if col_salario else _area_si_activa("Recursos Humanos y Pagos")
            m_rep = float(df[df[col_id_persona].astype(str).str.strip().isin(rep_id)][col_salario].apply(_limpiar_numero).sum()) if col_salario else 0.0
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-IDREP",
                "Area": area_n,
                "Tipo_Auditoria": tipo_str,
                "Titulo": f"Identificaciones/registros repetidos en '{col_id_persona}' ({len(rep_id)})",
                "Riesgo": "ALTO",
                "Monto_RD": m_rep,
                "Modalidad_Revision": modalidad,
                "Condicion": f"Se repiten {len(rep_id)} valores en '{col_id_persona}' ({', '.join(list(rep_id)[:5])}).",
                "Criterio": AREAS_SUJETO_AUDITORIA[area_n]["normativa"],
                "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
                "Recomendacion": "Verificar duplicidad de pagos, compatibilidad o desglose legítimo de conceptos.",
            })

    if col_asistencia and col_salario:
        asist = df[col_asistencia].apply(_limpiar_numero)
        sal = df[col_salario].apply(_limpiar_numero)
        sin_asist = df[(asist <= 0) & (sal > 0)]
        if not sin_asist.empty:
            area_r = _area_si_activa("Recursos Humanos y Pagos")
            m_sin = float(sin_asist[col_salario].apply(_limpiar_numero).sum())
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-ASIS",
                "Area": area_r,
                "Tipo_Auditoria": tipo_str,
                "Titulo": f"Pagos salariales con asistencia/marcaje <= 0 ({len(sin_asist)} casos)",
                "Riesgo": "CRÍTICO",
                "Monto_RD": m_sin,
                "Modalidad_Revision": modalidad,
                "Condicion": f"{len(sin_asist)} registros muestran '{col_asistencia}' <= 0 con pago en '{col_salario}' por RD$ {m_sin:,.2f}.",
                "Criterio": AREAS_SUJETO_AUDITORIA[area_r]["normativa"],
                "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
                "Recomendacion": "Comprobar licencias, permisos o soporte de asistencia y requerir aclaración formal.",
            })

    if col_ppto and col_ejec:
        ppto = df[col_ppto].apply(_limpiar_numero)
        ejec = df[col_ejec].apply(_limpiar_numero)
        sobre = df[ejec > ppto]
        if not sobre.empty:
            area_p = _area_si_activa("Ejecución Presupuestaria")
            dif_p = float((sobre[col_ejec].apply(_limpiar_numero) - sobre[col_ppto].apply(_limpiar_numero)).sum())
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-PPTO",
                "Area": area_p,
                "Tipo_Auditoria": tipo_str,
                "Titulo": f"Ejecución superior al presupuesto asignado ({len(sobre)} renglones)",
                "Riesgo": "CRÍTICO",
                "Monto_RD": dif_p,
                "Modalidad_Revision": modalidad,
                "Condicion": f"'{col_ejec}' supera a '{col_ppto}' en RD$ {dif_p:,.2f}.",
                "Criterio": AREAS_SUJETO_AUDITORIA[area_p]["normativa"],
                "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
                "Recomendacion": "Verificar modificaciones presupuestarias aprobadas y legalidad del compromiso/devengado.",
            })

    if col_prov:
        prov_s = df[col_prov].astype(str).str.strip()
        prov_v = prov_s[~prov_s.isin(["", "nan", "None"])]
        rep_prov = prov_v[prov_v.duplicated(keep=False)].unique()
        if len(rep_prov) > 0:
            area_c = _area_si_activa("Compras y Contrataciones")
            col_m_c = col_ejec or col_monto_gral or col_ppto
            m_c = float(df[df[col_prov].astype(str).str.strip().isin(rep_prov)][col_m_c].apply(_limpiar_numero).sum()) if col_m_c else 0.0
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-PROV",
                "Area": area_c,
                "Tipo_Auditoria": tipo_str,
                "Titulo": f"Recurrencia de proveedores/órdenes ({len(rep_prov)} claves)",
                "Riesgo": "ALTO",
                "Monto_RD": m_c,
                "Modalidad_Revision": modalidad,
                "Condicion": f"Se repiten {len(rep_prov)} valores en '{col_prov}' por RD$ {m_c:,.2f}.",
                "Criterio": AREAS_SUJETO_AUDITORIA[area_c]["normativa"],
                "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
                "Recomendacion": "Evaluar fraccionamiento, modalidad de compra, expediente y acta de recepción.",
            })

    if col_act:
        act_s = df[col_act].astype(str).str.strip()
        act_v = act_s[~act_s.isin(["", "nan", "None"])]
        rep_act = act_v[act_v.duplicated(keep=False)].unique()
        if len(rep_act) > 0:
            area_a = _area_si_activa("Control de Inventarios / Almacén") if "inventario" in col_act.lower() or "kardex" in col_act.lower() else _area_si_activa("Activos Fijos y Depreciación")
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-ACT",
                "Area": area_a,
                "Tipo_Auditoria": tipo_str,
                "Titulo": f"Códigos/registros repetidos en '{col_act}' ({len(rep_act)})",
                "Riesgo": "ALTO",
                "Monto_RD": 0.0,
                "Modalidad_Revision": modalidad,
                "Condicion": f"Existen {len(rep_act)} identificadores repetidos en '{col_act}'.",
                "Criterio": AREAS_SUJETO_AUDITORIA[area_a]["normativa"],
                "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
                "Recomendacion": "Conciliar inventario físico con el mayor contable y verificar custodia/bajas.",
            })

    if col_cta:
        cta_s = df[col_cta].astype(str).str.strip()
        cta_v = cta_s[~cta_s.isin(["", "nan", "None"])]
        rep_cta = cta_v[cta_v.duplicated(keep=False)].unique()
        if len(rep_cta) > 0:
            area_ts = _area_si_activa("Tesorería y Bancos")
            col_m_ts = col_monto_gral or col_salario or col_ejec
            m_ts = float(df[df[col_cta].astype(str).str.strip().isin(rep_cta)][col_m_ts].apply(_limpiar_numero).sum()) if col_m_ts else 0.0
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-CTA",
                "Area": area_ts,
                "Tipo_Auditoria": tipo_str,
                "Titulo": f"Concentración o repetición en '{col_cta}' ({len(rep_cta)})",
                "Riesgo": "CRÍTICO",
                "Monto_RD": m_ts,
                "Modalidad_Revision": modalidad,
                "Condicion": f"{len(rep_cta)} valores repetidos en '{col_cta}' por RD$ {m_ts:,.2f}.",
                "Criterio": AREAS_SUJETO_AUDITORIA[area_ts]["normativa"],
                "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
                "Recomendacion": "Verificar conciliaciones bancarias, titularidad, firmas y soportes de desembolso.",
            })

    if col_cxc:
        cxc_num = df[col_cxc].apply(_limpiar_numero)
        neg_cxc = df[cxc_num < 0]
        if not neg_cxc.empty:
            area_cx = _area_si_activa("Cuentas por Cobrar e Ingresos")
            m_cx = float(neg_cxc[col_cxc].apply(_limpiar_numero).abs().sum())
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-CXC",
                "Area": area_cx,
                "Tipo_Auditoria": tipo_str,
                "Titulo": f"Saldos/movimientos negativos en '{col_cxc}' ({len(neg_cxc)})",
                "Riesgo": "MEDIO",
                "Monto_RD": m_cx,
                "Modalidad_Revision": modalidad,
                "Condicion": f"Se detectaron {len(neg_cxc)} valores negativos en '{col_cxc}' por RD$ {m_cx:,.2f}.",
                "Criterio": AREAS_SUJETO_AUDITORIA[area_cx]["normativa"],
                "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
                "Recomendacion": "Revisar notas de crédito, reversos o aplicaciones de cobro pendientes.",
            })

    if col_imp:
        imp_num = df[col_imp].apply(_limpiar_numero)
        cero_imp = df[(imp_num <= 0)]
        if not cero_imp.empty and len(cero_imp) < len(df):
            area_im = _area_si_activa("Impuestos y Retenciones Fiscales")
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-IMP",
                "Area": area_im,
                "Tipo_Auditoria": tipo_str,
                "Titulo": f"Registros sin retención/impuesto en '{col_imp}' ({len(cero_imp)} casos)",
                "Riesgo": "ALTO",
                "Monto_RD": 0.0,
                "Modalidad_Revision": modalidad,
                "Condicion": f"{len(cero_imp)} registros presentan valor <= 0 en '{col_imp}'.",
                "Criterio": AREAS_SUJETO_AUDITORIA[area_im]["normativa"],
                "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
                "Recomendacion": "Verificar exenciones legales aplicables y recalcular retenciones/cotizaciones.",
            })

    # Análisis analítico general sobre columnas numéricas si aún no hay hallazgos
    if not hallazgos:
        for col in df.columns:
            serie = df[col].apply(_limpiar_numero)
            nz = serie[serie != 0]
            if len(nz) >= 4:
                media = float(nz.abs().mean())
                atip = nz[nz.abs() > media * 4]
                if not atip.empty:
                    area_g = _area_si_activa("Ingresos, Costos y Gastos")
                    m_at = float(atip.abs().sum())
                    hallazgos.append({
                        "ID": f"AUD-{sha256_hash[:5].upper()}-ATIP",
                        "Area": area_g,
                        "Tipo_Auditoria": tipo_str,
                        "Titulo": f"Valores atípicos (>4x promedio) en '{col}' ({len(atip)} casos)",
                        "Riesgo": "MEDIO",
                        "Monto_RD": m_at,
                        "Modalidad_Revision": modalidad,
                        "Condicion": f"Promedio en '{col}': {media:,.2f}; se detectaron {len(atip)} casos elevados.",
                        "Criterio": AREAS_SUJETO_AUDITORIA[area_g]["normativa"],
                        "Evidencia_Enlace": f"{enlace_o_carpeta} | SHA-256: {sha256_hash[:16]}...",
                        "Recomendacion": "Examinar documentación soporte y aprobación de los registros de mayor cuantía.",
                    })
                    break

    return hallazgos


def autoguia_pasos(tipos_sel: list[str], areas_sel: list[str], f_desde, f_hasta, modalidad: str) -> list[str]:
    pasos = [
        f"1. Delimitar el período de examen desde {f_desde} hasta {f_hasta} y fijar la modalidad ({modalidad}).",
        f"2. Confirmar tipos de auditoría ({', '.join(tipos_sel) if tipos_sel else 'Ninguno'}) y marcar las áreas sujeto a revisión ({len(areas_sel)} seleccionadas).",
        "3. Subir o enlazar evidencias reales en la pestaña de Carpetas y Evidencias (se calcula SHA-256 y se registra verificación online/física).",
        "4. Revisar y ejecutar los procedimientos del Programa por cada área marcada.",
        "5. Analizar hallazgos, vincular su evidencia/enlace y emitir el informe en Excel y Word.",
    ]
    if "Forense / Antifraude" in tipos_sel or "Especial" in tipos_sel:
        pasos.append("6. En auditoría forense o especial, concentrar las pruebas en las áreas marcadas (ej. RR.HH. y pagos, compras o combinaciones) y preservar cadena de custodia.")
    return pasos


# --- CABECERA ---
st.markdown(
    f"""
    <div class="basa-header">
      <h2 style="margin:0;">BASA V15 — SUITE INTEGRAL DE AUDITORÍA FORENSE Y CONTROL PÚBLICO (PRODUCCIÓN 100/100)</h2>
      <p style="margin:6px 0 0 0;">
        Portal Oficial: <a href="{FRONTEND_URL}" target="_blank">{FRONTEND_URL}</a> |
        Backend API: <code>{API_URL}</code> |
        Excel Engine: <code>{"openpyxl" if OPENPYXL_AVAILABLE else "XML Spreadsheet (.xls)"}</code> |
        Word Engine: <code>{"python-docx" if DOCX_AVAILABLE else "Texto (.txt)"}</code>
      </p>
    </div>
    """,
    unsafe_allow_html=True,
)

# --- BARRA LATERAL: ENTIDAD, PERÍODO, TIPO DE AUDITORÍA, MODALIDAD Y ÁREAS ---
with st.sidebar:
    st.header("Configuración del Encargo")
    entidad_cod = st.text_input("Código / Sigla de la Entidad", value="ENTIDAD-AUD").strip() or "ENTIDAD-AUD"
    nombre_entidad = st.text_input("Nombre Oficial de la Entidad", value="Entidad Sujeta a Auditoría").strip() or entidad_cod
    rnc_entidad = st.text_input("RNC / Identificación Fiscal", value="").strip()
    auditor_resp = st.text_input("Auditor / Responsable", value="").strip()

    st.markdown("**Período de Auditoría (Bien Definido)**")
    c_f1, c_f2 = st.columns(2)
    fecha_desde = c_f1.date_input("Desde", value=datetime.date(datetime.date.today().year, 1, 1))
    fecha_hasta = c_f2.date_input("Hasta", value=datetime.date.today())

    modalidad_revision = st.selectbox(
        "Modalidad de Revisión",
        ["Online y Física (Combinada)", "Online (Digital / Portales / Archivos)", "Física (Presencial / Custodia / Campo)"],
    )

    tipos_auditoria = st.multiselect(
        "Tipo(s) de Auditoría (puede elegir uno o varios)",
        options=list(TIPOS_AUDITORIA_CATALOGO.keys()),
        default=["Integral / Combinada (Financiera, Cumplimiento y Control)"],
    )

    st.markdown("**Áreas Sujeto a Auditoría (marque una por una o todas)**")
    todas_areas = list(AREAS_SUJETO_AUDITORIA.keys())
    col_b1, col_b2 = st.columns(2)
    if col_b1.button("Marcar Todas"):
        for a in todas_areas:
            st.session_state[f"area_chk_{a}"] = True
    if col_b2.button("Limpiar Todas"):
        for a in todas_areas:
            st.session_state[f"area_chk_{a}"] = False

    areas_seleccionadas = []
    for a in todas_areas:
        key_a = f"area_chk_{a}"
        if key_a not in st.session_state:
            st.session_state[key_a] = a in ["Nóminas y Remuneraciones", "Recursos Humanos y Pagos", "Compras y Contrataciones"]
        if st.checkbox(a, key=key_a):
            areas_seleccionadas.append(a)

if fecha_desde > fecha_hasta:
    st.error("La fecha 'Desde' no puede ser posterior a la fecha 'Hasta'. Ajuste el período en la barra lateral.")

# --- ESTADO EN SESIÓN ---
if "hallazgos_df" not in st.session_state:
    st.session_state["hallazgos_df"] = pd.DataFrame(
        columns=["ID", "Area", "Tipo_Auditoria", "Titulo", "Riesgo", "Monto_RD", "Modalidad_Revision", "Condicion", "Criterio", "Evidencia_Enlace", "Recomendacion"]
    )

if "evidencias_df" not in st.session_state:
    st.session_state["evidencias_df"] = pd.DataFrame(
        columns=["Carpeta", "Archivo_o_Documento", "Enlace_o_Ubicacion_Fisica", "SHA256", "Verificacion_Online", "Verificacion_Fisica", "Notas"]
    )

if "programa_df" not in st.session_state or st.session_state.get("areas_programa_previas") != areas_seleccionadas or st.session_state.get("modalidad_previa") != modalidad_revision:
    st.session_state["programa_df"] = construir_programa_areas(areas_seleccionadas, modalidad_revision)
    st.session_state["areas_programa_previas"] = list(areas_seleccionadas)
    st.session_state["modalidad_previa"] = modalidad_revision

if "ultimo_df_cargado" not in st.session_state:
    st.session_state["ultimo_df_cargado"] = None
if "ultimo_archivo_meta" not in st.session_state:
    st.session_state["ultimo_archivo_meta"] = None

# --- MÉTRICAS EN VIVO (100% BASADAS EN DATOS REALES DEL EXPEDIENTE) ---
h_df = st.session_state["hallazgos_df"]
e_df = st.session_state["evidencias_df"]
p_df = st.session_state["programa_df"]

total_observado = float(h_df["Monto_RD"].apply(_limpiar_numero).sum()) if (not h_df.empty and "Monto_RD" in h_df.columns) else 0.0

m1, m2, m3, m4, m5 = st.columns(5)
m1.metric("Período", f"{fecha_desde} a {fecha_hasta}")
m2.metric("Áreas Marcadas", f"{len(areas_seleccionadas)} / {len(todas_areas)}")
m3.metric("Procedimientos", len(p_df) if p_df is not None else 0)
m4.metric("Evidencias", len(e_df) if e_df is not None else 0)
m5.metric("Monto Observado", f"RD$ {total_observado:,.2f}")

# --- PESTAÑAS PRINCIPALES ---
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "1. Autoguía, Marco Legal y Áreas",
    "2. Programa, Procesos y Procedimientos",
    "3. Carpetas de Evidencias y Enlaces",
    "4. Auditoría Online / Física y Hallazgos",
    "5. Informes (Excel / Word / JSON)",
])

with tab1:
    st.subheader("Autoguía del Auditor, Tipos de Auditoría y Normativa Vigente")

    st.markdown("##### Guía Paso a Paso")
    for paso in autoguia_pasos(tipos_auditoria, areas_seleccionadas, fecha_desde, fecha_hasta, modalidad_revision):
        st.write(paso)

    st.markdown("---")
    st.markdown("##### Tipos de Auditoría Seleccionados")
    if tipos_auditoria:
        for t in tipos_auditoria:
            st.write(f"- **{t}:** {TIPOS_AUDITORIA_CATALOGO.get(t, '')}")
    else:
        st.warning("Seleccione al menos un tipo de auditoría en la barra lateral.")

    st.markdown("---")
    st.markdown("##### Áreas Sujeto a Auditoría Marcadas y Normativa Aplicable")
    if areas_seleccionadas:
        filas_areas = []
        for a in areas_seleccionadas:
            cfg = AREAS_SUJETO_AUDITORIA[a]
            filas_areas.append({
                "Area": a,
                "PT": cfg["codigo_pt"],
                "Carpeta": cfg["carpeta"],
                "Proceso": cfg["proceso"],
                "Normativa_y_Estandares": cfg["normativa"],
            })
        st.dataframe(pd.DataFrame(filas_areas), use_container_width=True)
    else:
        st.warning("Marque en la barra lateral las áreas que desea auditar (ej. Nóminas, RR.HH. y Pagos, Compras, Inventarios, Cuentas por Cobrar, Activos Fijos, Tesorería, Ingresos/Costos/Gastos, Impuestos o Tecnología/Publicidad).")

with tab2:
    st.subheader("Programa, Procesos y Procedimientos por Área")
    col_p1, col_p2 = st.columns([2, 1])
    if col_p1.button("Regenerar Programa desde Áreas Seleccionadas"):
        st.session_state["programa_df"] = construir_programa_areas(areas_seleccionadas, modalidad_revision)
        st.rerun()

    with col_p2:
        area_extra = st.selectbox("Agregar procedimiento a área:", todas_areas if todas_areas else ["General"])

    with st.form("form_nuevo_proc"):
        proc_desc = st.text_input("Nuevo procedimiento o proceso a auditar:")
        proc_mod = st.selectbox("Modalidad del procedimiento:", ["Online y Física", "Online", "Física"])
        if st.form_submit_button("Agregar Procedimiento") and proc_desc.strip():
            cfg_e = AREAS_SUJETO_AUDITORIA.get(area_extra, {"codigo_pt": "PT-GEN", "carpeta": "00_Evidencias", "proceso": area_extra})
            nuevo_p = pd.DataFrame([{
                "Codigo_PT": f"{cfg_e['codigo_pt']}-{len(st.session_state['programa_df']) + 1:02d}",
                "Area": area_extra,
                "Proceso": cfg_e["proceso"],
                "Procedimiento": proc_desc.strip(),
                "Modalidad": proc_mod,
                "Carpeta_Evidencia": cfg_e["carpeta"],
                "Estado": "Pendiente",
            }])
            st.session_state["programa_df"] = pd.concat([st.session_state["programa_df"], nuevo_p], ignore_index=True)
            st.rerun()

    prog_edit = st.data_editor(
        st.session_state["programa_df"],
        use_container_width=True,
        num_rows="dynamic",
        column_config={
            "Estado": st.column_config.SelectboxColumn(
                "Estado",
                options=["Pendiente", "En Ejecución", "Ejecutado sin Observación", "Con Hallazgo", "No Aplica"],
            )
        },
        key="editor_programa_v15",
    )
    st.session_state["programa_df"] = prog_edit

with tab3:
    st.subheader("Carpetas de Evidencias, Enlaces y Trazabilidad SHA-256")

    carpetas_disponibles = [AREAS_SUJETO_AUDITORIA[a]["carpeta"] for a in areas_seleccionadas] if areas_seleccionadas else [v["carpeta"] for v in AREAS_SUJETO_AUDITORIA.values()]
    carpetas_disponibles.append("99_Expediente_General")

    archivo_ev = st.file_uploader(
        "Cargar archivo real de evidencia (PDF, CSV, XLSX, XLS, TXT, PNG, JPG)",
        type=["pdf", "csv", "xlsx", "xls", "txt", "png", "jpg", "jpeg"],
        key="uploader_evidencia_real",
    )

    with st.form("form_registrar_evidencia", clear_on_submit=True):
        c1, c2 = st.columns(2)
        carpeta_sel = c1.selectbox("Carpeta de Evidencia", carpetas_disponibles)
        enlace_o_ubic = c2.text_input("Enlace (URL) / Ruta de Red / Ubicación Física de Custodia", placeholder="https://... o Archivo Físico / Estante / Caja")

        c3, c4 = st.columns(2)
        verif_online = c3.selectbox("Verificación Online", ["Pendiente", "Verificado Online", "No Aplica"])
        verif_fisica = c4.selectbox("Verificación Física", ["Pendiente", "Verificado Físicamente", "No Aplica"])

        notas_ev = st.text_input("Referencia de documento, período o nota del auditor")
        guardar_ev = st.form_submit_button("Guardar Evidencia en Carpeta")

        if guardar_ev:
            if archivo_ev is not None:
                raw = archivo_ev.getvalue()
                h_sha = calcular_sha256(raw)
                nombre_doc = archivo_ev.name
                df_leido, desc_lectura = leer_archivo_real(nombre_doc, raw)
                st.session_state["ultimo_df_cargado"] = df_leido
                st.session_state["ultimo_archivo_meta"] = {
                    "nombre": nombre_doc,
                    "sha256": h_sha,
                    "enlace": enlace_o_ubic.strip() or f"Archivo: {nombre_doc}",
                    "lectura": desc_lectura,
                }
            else:
                h_sha = calcular_sha256(f"{carpeta_sel}|{enlace_o_ubic}|{notas_ev}".encode("utf-8"))
                nombre_doc = notas_ev.strip() or "Registro de Evidencia / Enlace"

            nueva_ev = pd.DataFrame([{
                "Carpeta": carpeta_sel,
                "Archivo_o_Documento": nombre_doc,
                "Enlace_o_Ubicacion_Fisica": enlace_o_ubic.strip() or nombre_doc,
                "SHA256": h_sha,
                "Verificacion_Online": verif_online,
                "Verificacion_Fisica": verif_fisica,
                "Notas": notas_ev.strip(),
            }])
            st.session_state["evidencias_df"] = pd.concat([st.session_state["evidencias_df"], nueva_ev], ignore_index=True)
            st.success("Evidencia registrada con hash SHA-256.")
            st.rerun()

    ev_edit = st.data_editor(
        st.session_state["evidencias_df"],
        use_container_width=True,
        num_rows="dynamic",
        key="editor_evidencias_v15",
    )
    st.session_state["evidencias_df"] = ev_edit

with tab4:
    st.subheader("Ejecución de Auditoría Online / Física y Matriz de Hallazgos")

    col_a1, col_a2 = st.columns(2)
    with col_a1:
        st.markdown("##### Análisis sobre Archivo Real Cargado")
        meta_doc = st.session_state.get("ultimo_archivo_meta")
        df_doc = st.session_state.get("ultimo_df_cargado")
        if meta_doc:
            st.write(f"**Archivo:** `{meta_doc['nombre']}` | **SHA-256:** `{meta_doc['sha256']}`")
            if df_doc is not None and not df_doc.empty:
                st.dataframe(df_doc.head(15), use_container_width=True)
            if st.button("Ejecutar Pruebas sobre Archivo Cargado", type="primary"):
                hall_calc = auditar_tabla_real(
                    df=df_doc,
                    nombre_archivo=meta_doc["nombre"],
                    sha256_hash=meta_doc["sha256"],
                    areas_activas=areas_seleccionadas,
                    tipos_auditoria=tipos_auditoria,
                    modalidad=modalidad_revision,
                    enlace_o_carpeta=meta_doc["enlace"],
                )
                if hall_calc:
                    st.session_state["hallazgos_df"] = pd.concat(
                        [st.session_state["hallazgos_df"], pd.DataFrame(hall_calc)],
                        ignore_index=True,
                    )
                    st.success(f"Se agregaron {len(hall_calc)} hallazgo(s) a la matriz.")
                    st.rerun()
                else:
                    st.info("No se detectaron alertas automáticas en los campos analizados del archivo.")
        else:
            st.info("Cargue un archivo real en la pestaña 'Carpetas de Evidencias y Enlaces' para analizarlo.")

    with col_a2:
        st.markdown("##### Verificación Directa Online de Portal / Fuente")
        url_check = st.text_input("URL pública o enlace a verificar online:", value="https://www.transparencia.gob.do/")
        if st.button("Verificar Conexión Online"):
            try:
                r = requests.get(url_check.strip(), timeout=12, headers={"User-Agent": "Mozilla/5.0"})
                st.success(f"Respuesta HTTP {r.status_code} | Tamaño: {len(r.content) / 1024:,.1f} KB")
            except Exception as ex:
                st.error(f"Error al consultar la URL: {ex}")

        st.markdown("##### Consulta Asistida con IA (Opcional)")
        consulta_ia = st.text_area("Plantee un criterio, prueba o redacción de hallazgo para apoyo técnico:")
        if st.button("Consultar Apoyo Técnico IA") and consulta_ia.strip():
            try:
                resp_ia = requests.post(
                    "https://text.pollinations.ai/",
                    json={
                        "messages": [
                            {"role": "system", "content": "Eres un asistente técnico de auditoría y control público. Responde de forma clara, objetiva y estructurada."},
                            {"role": "user", "content": consulta_ia.strip()},
                        ],
                        "model": "openai",
                    },
                    timeout=20,
                )
                if resp_ia.status_code == 200 and resp_ia.text.strip():
                    st.info(resp_ia.text.strip())
                else:
                    st.warning("Servicio IA externo no disponible en este momento.")
            except Exception:
                st.warning("Sin conexión con el servicio IA externo.")

    st.markdown("---")
    st.markdown("##### Registrar Hallazgo Manual (Online / Físico)")
    areas_form = areas_seleccionadas if areas_seleccionadas else todas_areas
    with st.form("form_hallazgo_real", clear_on_submit=True):
        f1, f2, f3, f4 = st.columns(4)
        h_id = f1.text_input("ID", value=f"H-{len(st.session_state['hallazgos_df']) + 1:03d}")
        h_area = f2.selectbox("Área", areas_form)
        h_riesgo = f3.selectbox("Riesgo", ["CRÍTICO", "ALTO", "MEDIO", "BAJO"])
        h_monto = f4.number_input("Monto / Efecto (RD$)", min_value=0.0, value=0.0, step=1000.0)

        h_titulo = st.text_input("Título del Hallazgo")
        h_cond = st.text_area("Condición (Hecho evidenciado online o físicamente)")
        h_crit = st.text_area("Criterio Normativo", value=AREAS_SUJETO_AUDITORIA.get(h_area, {}).get("normativa", ""))
        h_evid = st.text_input("Carpeta / Enlace / Ubicación Física de la Evidencia")
        h_rec = st.text_area("Recomendación")

        if st.form_submit_button("Agregar Hallazgo a la Matriz") and h_titulo.strip():
            nuevo_h = pd.DataFrame([{
                "ID": h_id.strip(),
                "Area": h_area,
                "Tipo_Auditoria": ", ".join(tipos_auditoria) if tipos_auditoria else "Integral",
                "Titulo": h_titulo.strip(),
                "Riesgo": h_riesgo,
                "Monto_RD": float(h_monto),
                "Modalidad_Revision": modalidad_revision,
                "Condicion": h_cond.strip(),
                "Criterio": h_crit.strip(),
                "Evidencia_Enlace": h_evid.strip(),
                "Recomendacion": h_rec.strip(),
            }])
            st.session_state["hallazgos_df"] = pd.concat([st.session_state["hallazgos_df"], nuevo_h], ignore_index=True)
            st.rerun()

    st.markdown("##### Matriz de Hallazgos (Editable)")
    h_edit = st.data_editor(
        st.session_state["hallazgos_df"],
        use_container_width=True,
        num_rows="dynamic",
        key="editor_hallazgos_v15",
    )
    st.session_state["hallazgos_df"] = h_edit

with tab5:
    st.subheader("Rendición de Informes y Exportación (Excel, Word y JSON)")

    meta_export = {
        "Entidad_Codigo": entidad_cod,
        "Entidad_Nombre": nombre_entidad,
        "RNC": rnc_entidad or "No especificado",
        "Auditor_Responsable": auditor_resp or "No especificado",
        "Periodo_Desde": str(fecha_desde),
        "Periodo_Hasta": str(fecha_hasta),
        "Modalidad_Revision": modalidad_revision,
        "Tipos_Auditoria": ", ".join(tipos_auditoria),
        "Areas_Auditadas": ", ".join(areas_seleccionadas),
        "Monto_Observado_Total_RD": f"{total_observado:,.2f}",
        "Fecha_Generacion": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Portal": FRONTEND_URL,
        "API": API_URL,
    }

    c_exp1, c_exp2, c_exp3 = st.columns(3)

    with c_exp1:
        st.markdown("**Matriz y Papeles de Trabajo en Excel**")
        xls_bytes, xls_mime, xls_ext = construir_excel_papeles_trabajo(
            metadata=meta_export,
            hallazgos_df=st.session_state["hallazgos_df"],
            programa_df=st.session_state["programa_df"],
            evidencias_df=st.session_state["evidencias_df"],
        )
        st.download_button(
            label=f"Descargar Matriz Excel (.{xls_ext})",
            data=xls_bytes,
            file_name=f"Matriz_Auditoria_{entidad_cod}_{fecha_desde}_{fecha_hasta}.{xls_ext}",
            mime=xls_mime,
        )

    with c_exp2:
        st.markdown("**Informe de Auditoría en Word / Documento**")
        doc_bytes, doc_mime, doc_ext = construir_informe_word(
            metadata=meta_export,
            hallazgos_df=st.session_state["hallazgos_df"],
            programa_df=st.session_state["programa_df"],
            evidencias_df=st.session_state["evidencias_df"],
        )
        st.download_button(
            label=f"Descargar Informe (.{doc_ext})",
            data=doc_bytes,
            file_name=f"Informe_Auditoria_{entidad_cod}_{fecha_desde}_{fecha_hasta}.{doc_ext}",
            mime=doc_mime,
        )

    with c_exp3:
        st.markdown("**Expediente Estructurado (JSON)**")
        exp_payload = json.dumps(
            {
                "metadata": meta_export,
                "programa": st.session_state["programa_df"].to_dict(orient="records"),
                "evidencias": st.session_state["evidencias_df"].to_dict(orient="records"),
                "hallazgos": st.session_state["hallazgos_df"].to_dict(orient="records"),
            },
            ensure_ascii=False,
            indent=2,
            default=str,
        )
        st.download_button(
            label="Descargar Expediente (.json)",
            data=exp_payload.encode("utf-8"),
            file_name=f"Expediente_{entidad_cod}_{fecha_desde}_{fecha_hasta}.json",
            mime="application/json",
        )
