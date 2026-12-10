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
from urllib.parse import urljoin, quote_plus
from html.parser import HTMLParser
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
PIL_AVAILABLE = _asegurar_paquete("PIL", "Pillow")
PYTESSERACT_AVAILABLE = _asegurar_paquete("pytesseract", "pytesseract")
RAPIDOCR_AVAILABLE = _asegurar_paquete("rapidocr_onnxruntime", "rapidocr_onnxruntime")

if PIL_AVAILABLE:
    from PIL import Image, ImageOps
if PYTESSERACT_AVAILABLE:
    import pytesseract
if RAPIDOCR_AVAILABLE:
    from rapidocr_onnxruntime import RapidOCR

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
    </style>
    """,
    unsafe_allow_html=True,
)

AREAS_SUJETO_AUDITORIA = {
    "Ejecución Presupuestaria": {
        "codigo_pt": "PT-PPTO",
        "carpeta": "01_Ejecucion_Presupuestaria",
        "normativa": "Ley 126-01 / Ley 423-06 (Presupuesto Público), Ley 10-07, Ley 18-24, NICSP 24, NOBACI",
        "proceso": "Formulación, apropiación, modificaciones/traspasos, compromiso, devengado y ejecución por rubro",
        "procedimientos": [
            "Analizar la ejecución presupuestaria rubro por rubro (servicios personales, bienes/servicios, transferencias, activos/obras).",
            "Detectar sobreejecuciones frente al presupuesto aprobado/vigente, variaciones atípicas y compromisos sin respaldo.",
            "Conciliar el reporte presupuestario con la evidencia documental, portal oficial y estados financieros.",
        ],
    },
    "Nóminas y Remuneraciones": {
        "codigo_pt": "PT-NOM",
        "carpeta": "02_Nominas_Remuneraciones",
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
        "carpeta": "03_RRHH_y_Pagos",
        "normativa": "Ley 41-08, Dec. 523-09, Dec. 491-07, Ley 10-07, NOBACI (ADC-3-005 / 006), ISSAI / NIA",
        "proceso": "Gestión de expedientes, acciones de personal, compatibilidad/incompatibilidades y pagos asociados",
        "procedimientos": [
            "Verificar expedientes de personal, decretos/resoluciones de nombramiento, escalas y cargos aprobados.",
            "Validar compatibilidad de cargos y segregación de funciones entre RR.HH., nómina y tesorería.",
            "Comprobar la correspondencia entre novedades aprobadas y los pagos efectivamente ejecutados.",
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


class _ExtractorEnlaces(HTMLParser):
    def __init__(self):
        super().__init__()
        self.enlaces = []
        self._href = None
        self._texto = []

    def handle_starttag(self, tag, attrs):
        if tag.lower() == "a":
            for k, v in attrs:
                if k.lower() == "href" and v:
                    self._href = v.strip()
                    self._texto = []

    def handle_data(self, data):
        if self._href is not None:
            self._texto.append(data)

    def handle_endtag(self, tag):
        if tag.lower() == "a" and self._href is not None:
            self.enlaces.append((" ".join("".join(self._texto).split()), self._href))
            self._href = None
            self._texto = []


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


def _ocr_imagen_bytes(contenido: bytes) -> str:
    if not PIL_AVAILABLE:
        return ""
    try:
        img = Image.open(io.BytesIO(contenido))
        img_proc = ImageOps.grayscale(img)
        if PYTESSERACT_AVAILABLE:
            try:
                txt = pytesseract.image_to_string(img_proc, lang="spa+eng")
                if txt and txt.strip():
                    return txt.strip()
            except Exception:
                try:
                    txt = pytesseract.image_to_string(img_proc)
                    if txt and txt.strip():
                        return txt.strip()
                except Exception:
                    pass
        if RAPIDOCR_AVAILABLE:
            engine = RapidOCR()
            res, _ = engine(img_proc)
            if res:
                return "\n".join([item[1] for item in res if len(item) > 1])
    except Exception:
        return ""
    return ""


def _lineas_a_dataframe_si_tabulares(lineas: list[str], etiqueta_col: str) -> pd.DataFrame:
    filas_sep = []
    for ln in lineas:
        if "\t" in ln:
            partes = [p.strip() for p in ln.split("\t") if p.strip()]
        elif "  " in ln:
            partes = [p.strip() for p in re.split(r"\s{2,}", ln) if p.strip()]
        elif "|" in ln:
            partes = [p.strip() for p in ln.split("|") if p.strip()]
        else:
            partes = []
        if len(partes) >= 2:
            filas_sep.append(partes)
    if len(filas_sep) >= 2:
        ancho = max(len(r) for r in filas_sep)
        enc = [f"Col_{i+1}" for i in range(ancho)]
        norm = [(r + [""] * ancho)[:ancho] for r in filas_sep]
        return pd.DataFrame(norm, columns=enc)
    return pd.DataFrame({etiqueta_col: lineas[:300]})


def leer_cualquier_fuente(nombre: str, contenido: bytes) -> tuple[pd.DataFrame | None, str, str]:
    """
    Lee archivos digitales (CSV, XLSX, XLS, DOCX, PDF, TXT) o imágenes/escaneos (PNG, JPG, JPEG, WEBP).
    Retorna: (dataframe_extraido, texto_extraido, descripcion_metodo)
    """
    ext = os.path.splitext(nombre.lower())[1]

    if ext == ".csv":
        for sep in [",", ";", "\t", "|"]:
            for enc in ["utf-8-sig", "utf-8", "latin-1"]:
                try:
                    df_t = pd.read_csv(io.BytesIO(contenido), sep=sep, encoding=enc)
                    if df_t.shape[1] >= 1 and len(df_t) > 0:
                        return df_t, df_t.head(80).to_string(), f"CSV ({sep}, {enc})"
                except Exception:
                    continue
        return None, "", "No se pudo leer el archivo CSV."

    if ext in [".xlsx", ".xls"]:
        try:
            df_t = pd.read_excel(io.BytesIO(contenido))
            return df_t, df_t.head(80).to_string(), f"Excel ({ext})"
        except Exception as e:
            return None, "", f"Error al leer Excel: {e}"

    if ext == ".docx" and DOCX_AVAILABLE:
        try:
            doc = docx.Document(io.BytesIO(contenido))
            parrafos = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
            filas_tablas = []
            for tab in doc.tables:
                for row in tab.rows:
                    celdas = [c.text.strip() for c in row.cells]
                    if any(celdas):
                        filas_tablas.append(celdas)
            texto_completo = "\n".join(parrafos)
            if len(filas_tablas) >= 2:
                enc = filas_tablas[0]
                ancho = len(enc)
                norm = [(r + [""] * ancho)[:ancho] if len(r) < ancho else r[:ancho] for r in filas_tablas[1:]]
                return pd.DataFrame(norm, columns=enc), texto_completo or pd.DataFrame(norm, columns=enc).to_string(), "Word (.docx — Tablas y texto)"
            if parrafos:
                return _lineas_a_dataframe_si_tabulares(parrafos, "Contenido_Word"), texto_completo, "Word (.docx — Texto)"
            return None, "", "Documento Word sin contenido legible."
        except Exception as e:
            return None, "", f"Error al leer Word: {e}"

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
            df_pdf = pd.DataFrame(norm, columns=enc)
            return df_pdf, "\n".join(lineas_txt) or df_pdf.to_string(), "PDF (Tablas extraídas)"
        if lineas_txt:
            return _lineas_a_dataframe_si_tabulares(lineas_txt, "Contenido_PDF"), "\n".join(lineas_txt), "PDF (Texto extraído)"
        return None, "", "PDF escaneado o sin capa de texto; conserve el archivo y registre su verificación física/OCR."

    if ext in [".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"]:
        texto_ocr = _ocr_imagen_bytes(contenido)
        if texto_ocr.strip():
            lineas = [ln.strip() for ln in texto_ocr.splitlines() if ln.strip()]
            return _lineas_a_dataframe_si_tabulares(lineas, "Texto_Escaneo_OCR"), texto_ocr, "Imagen / Escaneo Físico (OCR extraído)"
        return None, "", "Imagen / Documento físico cargado y sellado (sin motor OCR local instalado en el contenedor)."

    if ext == ".txt":
        texto = contenido.decode("utf-8", errors="ignore")
        lineas = [ln.strip() for ln in texto.splitlines() if ln.strip()]
        if lineas:
            return _lineas_a_dataframe_si_tabulares(lineas, "Contenido_TXT"), texto, "Texto plano (.txt)"
        return None, "", "Archivo TXT vacío."

    return None, "", f"Archivo adjunto ({ext}) registrado y sellado con SHA-256."


def auditar_rubros_presupuestarios(df: pd.DataFrame, fuente_ref: str, sha256_hash: str, areas_activas: list[str], tipos_str: str, modalidad: str) -> list[dict]:
    """
    Analiza específicamente la ejecución presupuestaria por rubro/partida:
    presupuesto inicial/aprobado/vigente vs. comprometido/devengado/ejecutado/pagado.
    """
    if df is None or df.empty:
        return []

    cols_lower = {str(c).strip().lower(): str(c) for c in df.columns}

    def _buscar(palabras):
        for p in palabras:
            for cl, orig in cols_lower.items():
                if p in cl:
                    return orig
        return None

    col_rubro = _buscar(["rubro", "partida", "objeto", "capitulo", "capítulo", "programa", "cuenta", "concepto", "clasificador"])
    col_ppto_vig = _buscar(["vigente", "modificado", "apropiado", "presupuesto", "asignado", "ppto", "inicial"])
    col_ejec = _buscar(["ejecutado", "devengado", "comprometido", "pagado", "gasto"])

    if not (col_ppto_vig and col_ejec):
        return []

    hallazgos = []
    area_ppto = "Ejecución Presupuestaria" if "Ejecución Presupuestaria" in areas_activas else (areas_activas[0] if areas_activas else "Ejecución Presupuestaria")
    criterio_ppto = AREAS_SUJETO_AUDITORIA["Ejecución Presupuestaria"]["normativa"]

    if col_rubro:
        trabajo = pd.DataFrame({
            "rubro": df[col_rubro].astype(str).str.strip().replace("", "Rubro Sin Especificar"),
            "ppto": df[col_ppto_vig].apply(_limpiar_numero),
            "ejec": df[col_ejec].apply(_limpiar_numero),
        })
        agrupado = trabajo.groupby("rubro", as_index=False).agg({"ppto": "sum", "ejec": "sum"})
        for _, r in agrupado.iterrows():
            rubro_nom = str(r["rubro"])
            p_val = float(r["ppto"])
            e_val = float(r["ejec"])
            if e_val > p_val:
                exceso = e_val - p_val
                pct = ((exceso / p_val) * 100) if p_val > 0 else 100.0
                hallazgos.append({
                    "ID": f"PPTO-R-{sha256_hash[:4].upper()}-{abs(hash(rubro_nom)) % 900 + 100}",
                    "Area": area_ppto,
                    "Rubro_Presupuestario": rubro_nom,
                    "Tipo_Auditoria": tipos_str,
                    "Titulo": f"Sobreejecución en rubro '{rubro_nom}' (+{pct:.1f}%)",
                    "Riesgo": "CRÍTICO",
                    "Monto_RD": exceso,
                    "Modalidad_Revision": modalidad,
                    "Condicion": (
                        f"Rubro '{rubro_nom}': ejecutado/devengado RD$ {e_val:,.2f} frente a presupuesto "
                        f"RD$ {p_val:,.2f} (exceso de RD$ {exceso:,.2f})."
                    ),
                    "Criterio": criterio_ppto,
                    "Evidencia_Enlace": f"{fuente_ref} | SHA-256: {sha256_hash[:16]}...",
                    "Recomendacion": "Verificar modificaciones/traspasos presupuestarios aprobados, disponibilidad y soportes del rubro.",
                })
            elif p_val == 0 and e_val > 0:
                hallazgos.append({
                    "ID": f"PPTO-R-{sha256_hash[:4].upper()}-{abs(hash(rubro_nom)) % 900 + 100}",
                    "Area": area_ppto,
                    "Rubro_Presupuestario": rubro_nom,
                    "Tipo_Auditoria": tipos_str,
                    "Titulo": f"Ejecución sin presupuesto asignado en rubro '{rubro_nom}'",
                    "Riesgo": "ALTO",
                    "Monto_RD": e_val,
                    "Modalidad_Revision": modalidad,
                    "Condicion": f"Rubro '{rubro_nom}' registra ejecución por RD$ {e_val:,.2f} con presupuesto asignado de RD$ 0.00.",
                    "Criterio": criterio_ppto,
                    "Evidencia_Enlace": f"{fuente_ref} | SHA-256: {sha256_hash[:16]}...",
                    "Recomendacion": "Validar si existió apropiación o reasignación presupuestaria previa y comprobar legalidad del gasto.",
                })
    return hallazgos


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

    tipo_str = ", ".join(tipos_auditoria) if tipos_auditoria else "Integral"
    hallazgos = auditar_rubros_presupuestarios(
        df, f"{nombre_archivo} ({enlace_o_carpeta})", sha256_hash, areas_activas, tipo_str, modalidad
    )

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

    dups = int(df.duplicated().sum())
    if dups > 0:
        area_t = _area_si_activa("Tecnología, Seguridad y Publicidad")
        hallazgos.append({
            "ID": f"AUD-{sha256_hash[:5].upper()}-DUP",
            "Area": area_t,
            "Rubro_Presupuestario": "General / Integridad de Datos",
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
            "Rubro_Presupuestario": "General / Completitud",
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

    col_id_persona = _find_col(["cedula", "cédula", "dni", "empleado", "servidor", "nombre"])
    col_salario = _find_col(["salario", "sueldo", "remuneracion", "remuneración", "nomina", "nómina", "bruto", "neto"])
    col_asistencia = _find_col(["asistencia", "marcaje", "dias", "días", "marcado"])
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
                "Rubro_Presupuestario": "Servicios Personales",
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
                "Rubro_Presupuestario": "Servicios Personales",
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

    if col_prov:
        prov_s = df[col_prov].astype(str).str.strip()
        prov_v = prov_s[~prov_s.isin(["", "nan", "None"])]
        rep_prov = prov_v[prov_v.duplicated(keep=False)].unique()
        if len(rep_prov) > 0:
            area_c = _area_si_activa("Compras y Contrataciones")
            col_m_c = col_monto_gral or col_salario
            m_c = float(df[df[col_prov].astype(str).str.strip().isin(rep_prov)][col_m_c].apply(_limpiar_numero).sum()) if col_m_c else 0.0
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-PROV",
                "Area": area_c,
                "Rubro_Presupuestario": "Bienes y Servicios / Compras",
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
            area_a = _area_si_activa("Control de Inventarios / Almacén") if ("inventario" in col_act.lower() or "kardex" in col_act.lower()) else _area_si_activa("Activos Fijos y Depreciación")
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-ACT",
                "Area": area_a,
                "Rubro_Presupuestario": "Bienes Muebles, Inmuebles e Intangibles / Inventarios",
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
            col_m_ts = col_monto_gral or col_salario
            m_ts = float(df[df[col_cta].astype(str).str.strip().isin(rep_cta)][col_m_ts].apply(_limpiar_numero).sum()) if col_m_ts else 0.0
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-CTA",
                "Area": area_ts,
                "Rubro_Presupuestario": "Tesorería / Desembolsos",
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
                "Rubro_Presupuestario": "Ingresos y Cuentas por Cobrar",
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
        cero_imp = df[imp_num <= 0]
        if not cero_imp.empty and len(cero_imp) < len(df):
            area_im = _area_si_activa("Impuestos y Retenciones Fiscales")
            hallazgos.append({
                "ID": f"AUD-{sha256_hash[:5].upper()}-IMP",
                "Area": area_im,
                "Rubro_Presupuestario": "Retenciones y Obligaciones Fiscales",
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
                        "Rubro_Presupuestario": str(col),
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


def buscar_en_portal_y_web(url_portal: str, termino: str) -> tuple[list[dict], str]:
    """
    Rastrea enlaces y documentos en el portal indicado y devuelve coincidencias útiles para presupuestos/auditoría.
    """
    enlaces_encontrados = []
    nota = ""
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        "Accept-Language": "es-DO,es;q=0.9",
    }
    try:
        r = requests.get(url_portal.strip(), headers=headers, timeout=15)
        nota = f"HTTP {r.status_code} | Tamaño: {len(r.content) / 1024:,.1f} KB"
        if r.status_code == 200:
            extractor = _ExtractorEnlaces()
            extractor.feed(r.text)
            palabras = [p.lower() for p in re.findall(r"\w+", termino) if len(p) > 2]
            vistos = set()
            for txt, href in extractor.enlaces:
                url_abs = urljoin(url_portal.strip(), href)
                if url_abs in vistos:
                    continue
                vistos.add(url_abs)
                combinado = f"{txt} {url_abs}".lower()
                es_doc = any(url_abs.lower().endswith(ext) for ext in [".pdf", ".xlsx", ".xls", ".csv", ".docx", ".zip"])
                coincide = (not palabras) or any(pw in combinado for pw in palabras) or any(
                    k in combinado for k in ["presupuesto", "ejecucion", "ejecución", "ppto", "nomina", "nómina", "transparencia", "financiero"]
                )
                if coincide or es_doc:
                    enlaces_encontrados.append({
                        "Titulo_Enlace": txt[:110] or "Documento / Enlace",
                        "Tipo": "Documento Descargable" if es_doc else "Sección / Portal",
                        "URL": url_abs,
                    })
    except Exception as ex:
        nota = f"No se pudo rastrear directamente desde el servidor: {ex}"
    return enlaces_encontrados[:40], nota


def consultar_ia_apoyo(prompt_usuario: str) -> str:
    try:
        resp = requests.post(
            "https://text.pollinations.ai/",
            json={
                "messages": [
                    {
                        "role": "system",
                        "content": (
                            "Eres un asistente técnico de auditoría forense, ejecución presupuestaria por rubros, "
                            "NICSP, NOBACI, ISSAI/NIA y control público. Responde de forma clara, práctica y estructurada."
                        ),
                    },
                    {"role": "user", "content": prompt_usuario},
                ],
                "model": "openai",
            },
            timeout=20,
        )
        if resp.status_code == 200 and resp.text.strip():
            return resp.text.strip()
    except Exception:
        pass
    return ""


def construir_programa_areas(areas_seleccionadas: list[str], modalidad: str) -> pd.DataFrame:
    filas = []
    contador = 1
    for area in areas_seleccionadas:
        cfg = AREAS_SUJETO_AUDITORIA.get(area, {})
        for proc in cfg.get("procedimientos", ["Ejecutar pruebas sustantivas y de control sobre el área."]):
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


def _df_a_xml_spreadsheet(hojas: dict[str, pd.DataFrame]) -> bytes:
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
    rubros_df: pd.DataFrame,
    hallazgos_df: pd.DataFrame,
    programa_df: pd.DataFrame,
    evidencias_df: pd.DataFrame,
) -> tuple[bytes, str, str]:
    hojas = {
        "Resumen_Expediente": pd.DataFrame([{"Campo": k, "Valor": str(v)} for k, v in metadata.items()]),
        "Ejecucion_Por_Rubro": rubros_df if rubros_df is not None and not rubros_df.empty else pd.DataFrame(
            columns=["Rubro_Presupuestario", "Presupuesto_Vigente", "Ejecutado", "Variacion_RD", "Variacion_Pct", "Estado_Rubro"]
        ),
        "Hallazgos": hallazgos_df if hallazgos_df is not None and not hallazgos_df.empty else pd.DataFrame(
            columns=["ID", "Area", "Rubro_Presupuestario", "Tipo_Auditoria", "Titulo", "Riesgo", "Monto_RD", "Modalidad_Revision", "Condicion", "Criterio", "Evidencia_Enlace", "Recomendacion"]
        ),
        "Programa_Procedimientos": programa_df if programa_df is not None and not programa_df.empty else pd.DataFrame(
            columns=["Codigo_PT", "Area", "Proceso", "Procedimiento", "Modalidad", "Carpeta_Evidencia", "Estado"]
        ),
        "Carpetas_Evidencias": evidencias_df if evidencias_df is not None and not evidencias_df.empty else pd.DataFrame(
            columns=["Carpeta", "Tipo_Fuente", "Archivo_o_Documento", "Enlace_o_Ubicacion_Fisica", "SHA256", "Verificacion_Online", "Verificacion_Fisica", "Notas"]
        ),
    }

    if OPENPYXL_AVAILABLE:
        try:
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                for hoja_nombre, df_h in hojas.items():
                    df_h.to_excel(writer, sheet_name=re.sub(r"[:\\/?*\[\]]", "_", hoja_nombre)[:31], index=False)
            return buf.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "xlsx"
        except Exception:
            pass

    return _df_a_xml_spreadsheet(hojas), "application/vnd.ms-excel", "xls"


def construir_informe_word(
    metadata: dict,
    rubros_df: pd.DataFrame,
    hallazgos_df: pd.DataFrame,
    programa_df: pd.DataFrame,
    evidencias_df: pd.DataFrame,
) -> tuple[bytes, str, str]:
    if DOCX_AVAILABLE:
        doc = docx.Document()
        doc.add_heading("INFORME DE AUDITORÍA — BASA V15", level=1)
        for k, v in metadata.items():
            doc.add_paragraph(f"{k}: {v}")

        doc.add_heading("1. Análisis de Ejecución Presupuestaria por Rubro", level=2)
        if rubros_df is not None and not rubros_df.empty:
            for _, r in rubros_df.iterrows():
                doc.add_paragraph(
                    f"Rubro: {r.get('Rubro_Presupuestario', '')} | Presupuesto: RD$ {_limpiar_numero(r.get('Presupuesto_Vigente', 0)):,.2f} | "
                    f"Ejecutado: RD$ {_limpiar_numero(r.get('Ejecutado', 0)):,.2f} | Variación: RD$ {_limpiar_numero(r.get('Variacion_RD', 0)):,.2f} | "
                    f"Estado: {r.get('Estado_Rubro', '')}"
                )
        else:
            doc.add_paragraph("Sin detalle de rubros presupuestarios registrado.")

        doc.add_heading("2. Programa, Procesos y Procedimientos", level=2)
        if programa_df is not None and not programa_df.empty:
            for _, r in programa_df.iterrows():
                doc.add_paragraph(
                    f"[{r.get('Codigo_PT', '')}] {r.get('Area', '')} | {r.get('Proceso', '')} | "
                    f"Estado: {r.get('Estado', '')} | Carpeta: {r.get('Carpeta_Evidencia', '')}\n"
                    f"Procedimiento: {r.get('Procedimiento', '')}"
                )
        else:
            doc.add_paragraph("Sin procedimientos registrados.")

        doc.add_heading("3. Hallazgos y Observaciones Determinadas", level=2)
        if hallazgos_df is not None and not hallazgos_df.empty:
            for _, h in hallazgos_df.iterrows():
                monto = _limpiar_numero(h.get("Monto_RD", 0))
                doc.add_paragraph(
                    f"[{h.get('ID', '')}] {h.get('Area', '')} ({h.get('Tipo_Auditoria', '')}) — "
                    f"{h.get('Titulo', '')} | Rubro: {h.get('Rubro_Presupuestario', 'N/A')} | Riesgo: {h.get('Riesgo', '')} | Efecto: RD$ {monto:,.2f}\n"
                    f"Condición: {h.get('Condicion', '')}\n"
                    f"Criterio: {h.get('Criterio', '')}\n"
                    f"Evidencia / Enlace: {h.get('Evidencia_Enlace', '')}\n"
                    f"Recomendación: {h.get('Recomendacion', '')}"
                )
        else:
            doc.add_paragraph("Sin hallazgos registrados.")

        doc.add_heading("4. Trazabilidad de Carpetas, Evidencias y Enlaces", level=2)
        if evidencias_df is not None and not evidencias_df.empty:
            for _, e in evidencias_df.iterrows():
                doc.add_paragraph(
                    f"Carpeta: {e.get('Carpeta', '')} | Origen: {e.get('Tipo_Fuente', '')} | Documento: {e.get('Archivo_o_Documento', '')} | "
                    f"Enlace/Ubicación: {e.get('Enlace_o_Ubicacion_Fisica', '')} | "
                    f"Online: {e.get('Verificacion_Online', '')} | Física: {e.get('Verificacion_Fisica', '')} | "
                    f"SHA-256: {e.get('SHA256', '')}"
                )
        else:
            doc.add_paragraph("Sin evidencias registradas.")

        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "docx"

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


def construir_tabla_rubros(df: pd.DataFrame | None) -> pd.DataFrame:
    cols_salida = ["Rubro_Presupuestario", "Presupuesto_Vigente", "Ejecutado", "Variacion_RD", "Variacion_Pct", "Estado_Rubro"]
    if df is None or df.empty:
        return pd.DataFrame(columns=cols_salida)

    cols_lower = {str(c).strip().lower(): str(c) for c in df.columns}

    def _buscar(palabras):
        for p in palabras:
            for cl, orig in cols_lower.items():
                if p in cl:
                    return orig
        return None

    col_rubro = _buscar(["rubro", "partida", "objeto", "capitulo", "capítulo", "programa", "cuenta", "concepto", "clasificador"])
    col_ppto = _buscar(["vigente", "modificado", "apropiado", "presupuesto", "asignado", "ppto", "inicial"])
    col_ejec = _buscar(["ejecutado", "devengado", "comprometido", "pagado", "gasto"])

    if not (col_ppto and col_ejec):
        return pd.DataFrame(columns=cols_salida)

    base = pd.DataFrame({
        "rubro": df[col_rubro].astype(str).str.strip().replace("", "Rubro Sin Especificar") if col_rubro else "Presupuesto Total",
        "ppto": df[col_ppto].apply(_limpiar_numero),
        "ejec": df[col_ejec].apply(_limpiar_numero),
    })
    agrup = base.groupby("rubro", as_index=False).agg({"ppto": "sum", "ejec": "sum"})
    filas = []
    for _, r in agrup.iterrows():
        p_val = float(r["ppto"])
        e_val = float(r["ejec"])
        var_rd = e_val - p_val
        var_pct = ((var_rd / p_val) * 100.0) if p_val > 0 else (100.0 if e_val > 0 else 0.0)
        if e_val > p_val:
            estado = "SOBREEJECUTADO"
        elif p_val > 0 and (e_val / p_val) < 0.50:
            estado = "SUBEJECUCIÓN (<50%)"
        else:
            estado = "DENTRO DEL MARGEN"
        filas.append({
            "Rubro_Presupuestario": r["rubro"],
            "Presupuesto_Vigente": p_val,
            "Ejecutado": e_val,
            "Variacion_RD": var_rd,
            "Variacion_Pct": round(var_pct, 2),
            "Estado_Rubro": estado,
        })
    return pd.DataFrame(filas)


# --- CABECERA ---
st.markdown(
    f"""
    <div class="basa-header">
      <h2 style="margin:0;">BASA V15 — SUITE INTEGRAL DE AUDITORÍA FORENSE Y CONTROL PÚBLICO (PRODUCCIÓN 100/100)</h2>
      <p style="margin:6px 0 0 0;">
        Portal Oficial: <a href="{FRONTEND_URL}" target="_blank">{FRONTEND_URL}</a> |
        Backend API: <code>{API_URL}</code> |
        Excel: <code>{"openpyxl" if OPENPYXL_AVAILABLE else "XML (.xls)"}</code> |
        Word: <code>{"python-docx" if DOCX_AVAILABLE else "Texto (.txt)"}</code> |
        OCR Imágenes: <code>{"pytesseract" if PYTESSERACT_AVAILABLE else ("rapidocr" if RAPIDOCR_AVAILABLE else "Básico")}</code>
      </p>
    </div>
    """,
    unsafe_allow_html=True,
)

# --- BARRA LATERAL ---
with st.sidebar:
    st.header("Configuración del Encargo")
    entidad_cod = st.text_input("Código / Sigla de la Entidad", value="ENTIDAD-AUD").strip() or "ENTIDAD-AUD"
    nombre_entidad = st.text_input("Nombre Oficial de la Entidad", value="Entidad Sujeta a Auditoría").strip() or entidad_cod
    rnc_entidad = st.text_input("RNC / Identificación Fiscal", value="").strip()
    auditor_resp = st.text_input("Auditor / Responsable", value="").strip()

    st.markdown("**Período de Auditoría**")
    c_f1, c_f2 = st.columns(2)
    fecha_desde = c_f1.date_input("Desde", value=datetime.date(datetime.date.today().year, 1, 1))
    fecha_hasta = c_f2.date_input("Hasta", value=datetime.date.today())

    modalidad_revision = st.selectbox(
        "Modalidad de Revisión",
        ["Online y Física (Combinada)", "Online (Digital / Portales / Archivos)", "Física (Presencial / Custodia / Campo)"],
    )

    tipos_auditoria = st.multiselect(
        "Tipo(s) de Auditoría",
        options=list(TIPOS_AUDITORIA_CATALOGO.keys()),
        default=["Integral / Combinada (Financiera, Cumplimiento y Control)"],
    )

    st.markdown("**Áreas Sujeto a Auditoría**")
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
            st.session_state[key_a] = a in ["Ejecución Presupuestaria", "Nóminas y Remuneraciones", "Recursos Humanos y Pagos", "Compras y Contrataciones"]
        if st.checkbox(a, key=key_a):
            areas_seleccionadas.append(a)

if fecha_desde > fecha_hasta:
    st.error("La fecha 'Desde' no puede ser posterior a la fecha 'Hasta'. Ajuste el período en la barra lateral.")

# --- ESTADO EN SESIÓN ---
if "hallazgos_df" not in st.session_state:
    st.session_state["hallazgos_df"] = pd.DataFrame(
        columns=["ID", "Area", "Rubro_Presupuestario", "Tipo_Auditoria", "Titulo", "Riesgo", "Monto_RD", "Modalidad_Revision", "Condicion", "Criterio", "Evidencia_Enlace", "Recomendacion"]
    )

if "evidencias_df" not in st.session_state:
    st.session_state["evidencias_df"] = pd.DataFrame(
        columns=["Carpeta", "Tipo_Fuente", "Archivo_o_Documento", "Enlace_o_Ubicacion_Fisica", "SHA256", "Verificacion_Online", "Verificacion_Fisica", "Notas"]
    )

if "rubros_df" not in st.session_state:
    st.session_state["rubros_df"] = pd.DataFrame(
        columns=["Rubro_Presupuestario", "Presupuesto_Vigente", "Ejecutado", "Variacion_RD", "Variacion_Pct", "Estado_Rubro"]
    )

if "programa_df" not in st.session_state or st.session_state.get("areas_programa_previas") != areas_seleccionadas or st.session_state.get("modalidad_previa") != modalidad_revision:
    st.session_state["programa_df"] = construir_programa_areas(areas_seleccionadas, modalidad_revision)
    st.session_state["areas_programa_previas"] = list(areas_seleccionadas)
    st.session_state["modalidad_previa"] = modalidad_revision

if "ultimo_df_cargado" not in st.session_state:
    st.session_state["ultimo_df_cargado"] = None
if "ultimo_texto_extraido" not in st.session_state:
    st.session_state["ultimo_texto_extraido"] = ""
if "ultimo_archivo_meta" not in st.session_state:
    st.session_state["ultimo_archivo_meta"] = None
if "enlaces_portal_hallados" not in st.session_state:
    st.session_state["enlaces_portal_hallados"] = []

# --- MÉTRICAS ---
h_df = st.session_state["hallazgos_df"]
e_df = st.session_state["evidencias_df"]
p_df = st.session_state["programa_df"]
r_df = st.session_state["rubros_df"]

total_observado = float(h_df["Monto_RD"].apply(_limpiar_numero).sum()) if (not h_df.empty and "Monto_RD" in h_df.columns) else 0.0
total_ppto_rubros = float(r_df["Presupuesto_Vigente"].apply(_limpiar_numero).sum()) if (not r_df.empty and "Presupuesto_Vigente" in r_df.columns) else 0.0
total_ejec_rubros = float(r_df["Ejecutado"].apply(_limpiar_numero).sum()) if (not r_df.empty and "Ejecutado" in r_df.columns) else 0.0

m1, m2, m3, m4, m5, m6 = st.columns(6)
m1.metric("Período", f"{fecha_desde} a {fecha_hasta}")
m2.metric("Áreas Marcadas", f"{len(areas_seleccionadas)}/{len(todas_areas)}")
m3.metric("Rubros Auditados", len(r_df))
m4.metric("Ejecutado (Rubros)", f"RD$ {total_ejec_rubros:,.2f}")
m5.metric("Evidencias", len(e_df))
m6.metric("Monto Observado", f"RD$ {total_observado:,.2f}")

# --- PESTAÑAS ---
tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "1. Autoguía y Áreas",
    "2. Ejecución Presupuestaria por Rubro",
    "3. Búsqueda en Portales / Google e IA",
    "4. Fuentes, Escaneos (OCR) y Carpetas",
    "5. Auditoría Online/Física y Hallazgos",
    "6. Informes (Excel / Word / JSON)",
])

with tab1:
    st.subheader("Autoguía del Auditor, Tipos de Auditoría y Áreas Sujeto a Control")
    pasos = [
        f"1. Período definido: {fecha_desde} a {fecha_hasta} | Modalidad: {modalidad_revision}.",
        f"2. Tipos seleccionados: {', '.join(tipos_auditoria) if tipos_auditoria else 'Ninguno'} | Áreas marcadas: {len(areas_seleccionadas)}.",
        "3. Localice presupuestos o documentos en portales/Google (pestaña 3) o cargue archivos digitales/escaneos físicos (pestaña 4).",
        "4. Audite por rubro presupuestario (pestaña 2) y ejecute cruces/pruebas online y físicas (pestaña 5).",
        "5. Exporte trazabilidad completa, matriz en Excel e informe en Word (pestaña 6).",
    ]
    for p in pasos:
        st.write(p)

    if areas_seleccionadas:
        st.markdown("##### Áreas Marcadas y Normativa Aplicable")
        st.dataframe(
            pd.DataFrame([
                {
                    "Area": a,
                    "PT": AREAS_SUJETO_AUDITORIA[a]["codigo_pt"],
                    "Carpeta": AREAS_SUJETO_AUDITORIA[a]["carpeta"],
                    "Proceso": AREAS_SUJETO_AUDITORIA[a]["proceso"],
                    "Normativa": AREAS_SUJETO_AUDITORIA[a]["normativa"],
                }
                for a in areas_seleccionadas
            ]),
            use_container_width=True,
        )

    st.markdown("##### Programa, Procesos y Procedimientos")
    st.session_state["programa_df"] = st.data_editor(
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

with tab2:
    st.subheader("Auditoría de Ejecución Presupuestaria por Rubro")
    st.caption("Cargue o ingrese partidas/rubros con presupuesto y ejecución para evaluar variaciones, sobreejecuciones o subejecuciones por rubro.")

    c_r1, c_r2 = st.columns([2, 1])
    if c_r1.button("Calcular Rubros desde el Último Archivo Cargado"):
        df_fuente = st.session_state.get("ultimo_df_cargado")
        if df_fuente is not None and not df_fuente.empty:
            calc_r = construir_tabla_rubros(df_fuente)
            if not calc_r.empty:
                st.session_state["rubros_df"] = calc_r
                st.success(f"Se calcularon {len(calc_r)} rubro(s) presupuestario(s) desde el archivo cargado.")
                st.rerun()
            else:
                st.warning("El archivo cargado no contiene columnas reconocibles de rubro/presupuesto/ejecutado; puede registrar o editar rubros manualmente abajo.")
        else:
            st.info("No hay un archivo tabular cargado aún. Registre o cargue una fuente con rubros.")

    with st.form("form_agregar_rubro", clear_on_submit=True):
        st.markdown("##### Agregar Rubro Presupuestario Manualmente")
        fr1, fr2, fr3 = st.columns(3)
        r_nom = fr1.text_input("Nombre / Código del Rubro", placeholder="Ej. 211 - Sueldos / 231 - Materiales y Suministros")
        r_ppto = fr2.number_input("Presupuesto Vigente / Modificado (RD$)", min_value=0.0, value=0.0, step=10000.0)
        r_ejec = fr3.number_input("Ejecutado / Devengado (RD$)", min_value=0.0, value=0.0, step=10000.0)
        if st.form_submit_button("Agregar Rubro") and r_nom.strip():
            var_rd = float(r_ejec) - float(r_ppto)
            var_pct = ((var_rd / float(r_ppto)) * 100.0) if r_ppto > 0 else (100.0 if r_ejec > 0 else 0.0)
            est = "SOBREEJECUTADO" if r_ejec > r_ppto else ("SUBEJECUCIÓN (<50%)" if (r_ppto > 0 and (r_ejec / r_ppto) < 0.50) else "DENTRO DEL MARGEN")
            nueva_r = pd.DataFrame([{
                "Rubro_Presupuestario": r_nom.strip(),
                "Presupuesto_Vigente": float(r_ppto),
                "Ejecutado": float(r_ejec),
                "Variacion_RD": var_rd,
                "Variacion_Pct": round(var_pct, 2),
                "Estado_Rubro": est,
            }])
            st.session_state["rubros_df"] = pd.concat([st.session_state["rubros_df"], nueva_r], ignore_index=True)
            st.rerun()

    rubros_edit = st.data_editor(
        st.session_state["rubros_df"],
        use_container_width=True,
        num_rows="dynamic",
        key="editor_rubros_ppto",
    )
    st.session_state["rubros_df"] = rubros_edit

    if not rubros_edit.empty and st.button("Generar Hallazgos desde Rubros Sobreejecutados o Sin Presupuesto", type="primary"):
        nuevos_h_rubro = []
        meta_ref = st.session_state.get("ultimo_archivo_meta") or {"nombre": "Matriz de Rubros", "sha256": calcular_sha256(rubros_edit.to_csv(index=False).encode("utf-8")), "enlace": "Pestaña Ejecución Presupuestaria por Rubro"}
        for _, r in rubros_edit.iterrows():
            p_v = _limpiar_numero(r.get("Presupuesto_Vigente", 0))
            e_v = _limpiar_numero(r.get("Ejecutado", 0))
            nom_r = str(r.get("Rubro_Presupuestario", "Rubro")).strip()
            if e_v > p_v:
                dif = e_v - p_v
                nuevos_h_rubro.append({
                    "ID": f"PPTO-{abs(hash(nom_r)) % 9000 + 1000}",
                    "Area": "Ejecución Presupuestaria",
                    "Rubro_Presupuestario": nom_r,
                    "Tipo_Auditoria": ", ".join(tipos_auditoria),
                    "Titulo": f"Sobreejecución presupuestaria en rubro '{nom_r}'",
                    "Riesgo": "CRÍTICO",
                    "Monto_RD": dif,
                    "Modalidad_Revision": modalidad_revision,
                    "Condicion": f"Ejecutado RD$ {e_v:,.2f} vs. Presupuesto Vigente RD$ {p_v:,.2f} (variación RD$ {dif:,.2f}).",
                    "Criterio": AREAS_SUJETO_AUDITORIA["Ejecución Presupuestaria"]["normativa"],
                    "Evidencia_Enlace": f"{meta_ref['enlace']} | SHA-256: {meta_ref['sha256'][:16]}...",
                    "Recomendacion": "Validar modificación presupuestaria autorizada y soportes del rubro.",
                })
        if nuevos_h_rubro:
            st.session_state["hallazgos_df"] = pd.concat([st.session_state["hallazgos_df"], pd.DataFrame(nuevos_h_rubro)], ignore_index=True)
            st.success(f"Se incorporaron {len(nuevos_h_rubro)} hallazgo(s) presupuestario(s) por rubro.")
            st.rerun()
        else:
            st.info("Ningún rubro supera su presupuesto vigente.")

with tab3:
    st.subheader("Localización de Presupuestos y Evidencias en Portales, Google e IA")
    st.caption("Ingrese la URL de un portal o entidad, busque términos clave y use asistencia IA para identificar qué documentos o presupuestos localizar.")

    col_w1, col_w2 = st.columns(2)
    portal_objetivo = col_w1.text_input("Portal o URL a rastrear:", value="https://www.transparencia.gob.do/")
    termino_busq = col_w2.text_input("Término / Presupuesto / Rubro a localizar:", value=f"presupuesto {nombre_entidad} {fecha_desde.year}")

    query_google = quote_plus(f"{termino_busq} site:{portal_objetivo.replace('https://', '').replace('http://', '').split('/')[0]}" if "http" in portal_objetivo else termino_busq)
    st.markdown(f"Buscar en Google: [Abrir búsqueda en Google](https://www.google.com/search?q={query_google})")

    if st.button("Rastrear Enlaces y Documentos en el Portal", type="primary"):
        enlaces_res, nota_r = buscar_en_portal_y_web(portal_objetivo, termino_busq)
        st.session_state["enlaces_portal_hallados"] = enlaces_res
        st.info(nota_r)

    if st.session_state["enlaces_portal_hallados"]:
        df_links = pd.DataFrame(st.session_state["enlaces_portal_hallados"])
        st.dataframe(df_links, use_container_width=True)

        sel_url_idx = st.selectbox(
            "Seleccione un enlace localizado para registrar su trazabilidad o intentar cargarlo:",
            options=list(range(len(st.session_state["enlaces_portal_hallados"]))),
            format_func=lambda i: f"{st.session_state['enlaces_portal_hallados'][i]['Tipo']} — {st.session_state['enlaces_portal_hallados'][i]['Titulo_Enlace']}",
        )
        link_obj = st.session_state["enlaces_portal_hallados"][sel_url_idx]

        c_l1, c_l2 = st.columns(2)
        if c_l1.button("Registrar Enlace en Carpeta de Evidencias (Trazabilidad)"):
            h_link = calcular_sha256(link_obj["URL"].encode("utf-8"))
            nueva_ev_l = pd.DataFrame([{
                "Carpeta": "01_Ejecucion_Presupuestaria",
                "Tipo_Fuente": "Portal / Enlace Web",
                "Archivo_o_Documento": link_obj["Titulo_Enlace"],
                "Enlace_o_Ubicacion_Fisica": link_obj["URL"],
                "SHA256": h_link,
                "Verificacion_Online": "Localizado en Portal",
                "Verificacion_Fisica": "No Aplica",
                "Notas": f"Búsqueda: {termino_busq}",
            }])
            st.session_state["evidencias_df"] = pd.concat([st.session_state["evidencias_df"], nueva_ev_l], ignore_index=True)
            st.success("Enlace guardado en Carpetas de Evidencias.")
            st.rerun()

        if c_l2.button("Descargar y Leer Documento desde el Enlace"):
            try:
                rd = requests.get(link_obj["URL"], timeout=20, headers={"User-Agent": "Mozilla/5.0"})
                rd.raise_for_status()
                raw_d = rd.content
                h_d = calcular_sha256(raw_d)
                nom_d = link_obj["URL"].split("/")[-1] or "recurso_portal.pdf"
                if "." not in nom_d:
                    nom_d += ".html" if "html" in rd.headers.get("Content-Type", "").lower() else ".bin"
                df_d, txt_d, desc_d = leer_cualquier_fuente(nom_d, raw_d)
                st.session_state["ultimo_df_cargado"] = df_d
                st.session_state["ultimo_texto_extraido"] = txt_d
                st.session_state["ultimo_archivo_meta"] = {
                    "nombre": nom_d,
                    "sha256": h_d,
                    "enlace": link_obj["URL"],
                    "lectura": desc_d,
                }
                if df_d is not None and not df_d.empty:
                    posible_r = construir_tabla_rubros(df_d)
                    if not posible_r.empty:
                        st.session_state["rubros_df"] = posible_r
                st.success(f"Recurso descargado ({desc_d}) con SHA-256: `{h_d[:16]}...`")
            except Exception as ex_d:
                st.error(f"No se pudo descargar el enlace directamente: {ex_d}")

    st.markdown("---")
    st.markdown("##### Identificación y Plan de Búsqueda Asistida con IA")
    contexto_busqueda_ia = st.text_area(
        "Describa qué presupuesto, rubro, entidad, portal o documento busca para que la IA le indique qué buscar y dónde:",
        value=f"Entidad: {nombre_entidad} ({entidad_cod}), Período: {fecha_desde} a {fecha_hasta}, Portal: {portal_objetivo}, Búsqueda: {termino_busq}",
    )
    if st.button("Identificar y Sugerir Búsqueda con IA"):
        resp_ia = consultar_ia_apoyo(
            f"Ayúdame a identificar y localizar documentos presupuestarios y de auditoría para este caso:\n{contexto_busqueda_ia}\n"
            "Indica qué archivos o secciones buscar (presupuesto aprobado, modificado, ejecución por rubro, estados, portales/datos abiertos) y qué cruces realizar."
        )
        if resp_ia:
            st.info(resp_ia)
        else:
            st.warning("Servicio IA externo sin respuesta en este momento; utilice los enlaces y filtros superiores.")

with tab4:
    st.subheader("Carga de Cualquier Fuente (PDF, Word, Excel, CSV, TXT, Escaneos / Imágenes) y Carpetas")

    carpetas_disponibles = [AREAS_SUJETO_AUDITORIA[a]["carpeta"] for a in areas_seleccionadas] if areas_seleccionadas else [v["carpeta"] for v in AREAS_SUJETO_AUDITORIA.values()]
    carpetas_disponibles.append("99_Expediente_General")

    archivo_fuente = st.file_uploader(
        "Suba archivo digital o documento físico escaneado/fotografiado:",
        type=["pdf", "docx", "xlsx", "xls", "csv", "txt", "png", "jpg", "jpeg", "webp"],
        key="uploader_fuente_universal",
    )

    with st.form("form_fuente_universal", clear_on_submit=True):
        f_c1, f_c2, f_c3 = st.columns(3)
        carpeta_ev = f_c1.selectbox("Carpeta de Destino", carpetas_disponibles)
        tipo_fuente_ev = f_c2.selectbox(
            "Tipo de Fuente",
            ["Archivo Digital (PDF/Word/Excel/CSV)", "Escaneo / Imagen de Documento Físico", "Portal / Fuente Online", "Custodia Física / Expediente"],
        )
        enlace_custodia_ev = f_c3.text_input("Enlace (URL) / Ruta / Ubicación Física", placeholder="URL o ubicación física (archivo, estante, caja)")

        f_c4, f_c5 = st.columns(2)
        v_online_ev = f_c4.selectbox("Validación Online", ["Pendiente", "Verificado Online", "No Aplica"])
        v_fisica_ev = f_c5.selectbox("Validación Física", ["Pendiente", "Verificado Físicamente", "No Aplica"])

        notas_ev = st.text_input("Descripción, período o referencia de trazabilidad")
        procesar_guardar = st.form_submit_button("Procesar Fuente, Sellar SHA-256 y Guardar en Carpeta", type="primary")

        if procesar_guardar:
            if archivo_fuente is not None:
                raw_bytes = archivo_fuente.getvalue()
                h_sha = calcular_sha256(raw_bytes)
                nom_doc = archivo_fuente.name
                df_ext, txt_ext, desc_met = leer_cualquier_fuente(nom_doc, raw_bytes)
                st.session_state["ultimo_df_cargado"] = df_ext
                st.session_state["ultimo_texto_extraido"] = txt_ext
                st.session_state["ultimo_archivo_meta"] = {
                    "nombre": nom_doc,
                    "sha256": h_sha,
                    "enlace": enlace_custodia_ev.strip() or f"Archivo: {nom_doc}",
                    "lectura": desc_met,
                }
                if df_ext is not None and not df_ext.empty:
                    rubros_auto = construir_tabla_rubros(df_ext)
                    if not rubros_auto.empty:
                        st.session_state["rubros_df"] = rubros_auto
            else:
                h_sha = calcular_sha256(f"{carpeta_ev}|{tipo_fuente_ev}|{enlace_custodia_ev}|{notas_ev}".encode("utf-8"))
                nom_doc = notas_ev.strip() or "Registro de Evidencia / Custodia"

            nueva_ev = pd.DataFrame([{
                "Carpeta": carpeta_ev,
                "Tipo_Fuente": tipo_fuente_ev,
                "Archivo_o_Documento": nom_doc,
                "Enlace_o_Ubicacion_Fisica": enlace_custodia_ev.strip() or nom_doc,
                "SHA256": h_sha,
                "Verificacion_Online": v_online_ev,
                "Verificacion_Fisica": v_fisica_ev,
                "Notas": notas_ev.strip(),
            }])
            st.session_state["evidencias_df"] = pd.concat([st.session_state["evidencias_df"], nueva_ev], ignore_index=True)
            st.success(f"Fuente registrada y sellada con SHA-256: `{h_sha}`")
            st.rerun()

    meta_act = st.session_state.get("ultimo_archivo_meta")
    if meta_act:
        st.info(f"**Última fuente procesada:** `{meta_act['nombre']}` | **Método:** {meta_act['lectura']} | **SHA-256:** `{meta_act['sha256']}`")
        if st.session_state.get("ultimo_df_cargado") is not None and not st.session_state["ultimo_df_cargado"].empty:
            st.dataframe(st.session_state["ultimo_df_cargado"].head(20), use_container_width=True)
        elif st.session_state.get("ultimo_texto_extraido"):
            st.text_area("Texto extraído de la fuente:", value=st.session_state["ultimo_texto_extraido"][:4000], height=180)

    st.markdown("##### Carpetas y Trazabilidad de Evidencias (Editable)")
    st.session_state["evidencias_df"] = st.data_editor(
        st.session_state["evidencias_df"],
        use_container_width=True,
        num_rows="dynamic",
        key="editor_evidencias_v15",
    )

with tab5:
    st.subheader("Auditoría Online / Física y Matriz de Hallazgos")

    meta_doc = st.session_state.get("ultimo_archivo_meta")
    df_doc = st.session_state.get("ultimo_df_cargado")

    if meta_doc and df_doc is not None and not df_doc.empty:
        if st.button("Ejecutar Auditoría Automática sobre Fuente Cargada (Rubros, Áreas e Integridad)", type="primary"):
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
                st.session_state["hallazgos_df"] = pd.concat([st.session_state["hallazgos_df"], pd.DataFrame(hall_calc)], ignore_index=True)
                st.success(f"Se agregaron {len(hall_calc)} hallazgo(s) a la matriz.")
                st.rerun()
            else:
                st.info("No se detectaron alertas automáticas en la estructura/campos del archivo cargado.")

    areas_form = areas_seleccionadas if areas_seleccionadas else todas_areas
    with st.form("form_hallazgo_manual_v15", clear_on_submit=True):
        st.markdown("##### Registrar Hallazgo Manual (Online / Físico)")
        fh1, fh2, fh3, fh4 = st.columns(4)
        h_id = fh1.text_input("ID", value=f"H-{len(st.session_state['hallazgos_df']) + 1:03d}")
        h_area = fh2.selectbox("Área", areas_form)
        h_riesgo = fh3.selectbox("Riesgo", ["CRÍTICO", "ALTO", "MEDIO", "BAJO"])
        h_monto = fh4.number_input("Monto / Efecto (RD$)", min_value=0.0, value=0.0, step=1000.0)

        fh5, fh6 = st.columns(2)
        h_rubro = fh5.text_input("Rubro Presupuestario / Partida / Cuenta", value="General")
        h_evid = fh6.text_input("Carpeta / Enlace / Ubicación Física de la Evidencia")

        h_titulo = st.text_input("Título del Hallazgo")
        h_cond = st.text_area("Condición (Hecho evidenciado online o físicamente)")
        h_crit = st.text_area("Criterio Normativo", value=AREAS_SUJETO_AUDITORIA.get(h_area, {}).get("normativa", ""))
        h_rec = st.text_area("Recomendación")

        if st.form_submit_button("Agregar Hallazgo") and h_titulo.strip():
            nuevo_h = pd.DataFrame([{
                "ID": h_id.strip(),
                "Area": h_area,
                "Rubro_Presupuestario": h_rubro.strip() or "General",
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
    st.session_state["hallazgos_df"] = st.data_editor(
        st.session_state["hallazgos_df"],
        use_container_width=True,
        num_rows="dynamic",
        key="editor_hallazgos_v15",
    )

with tab6:
    st.subheader("Rendición de Informes y Exportación con Trazabilidad (Excel, Word y JSON)")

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
        "Total_Presupuesto_Rubros_RD": f"{total_ppto_rubros:,.2f}",
        "Total_Ejecutado_Rubros_RD": f"{total_ejec_rubros:,.2f}",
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
            rubros_df=st.session_state["rubros_df"],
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
            rubros_df=st.session_state["rubros_df"],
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
        st.markdown("**Expediente con Trazabilidad Completa (JSON)**")
        exp_payload = json.dumps(
            {
                "metadata": meta_export,
                "rubros_presupuestarios": st.session_state["rubros_df"].to_dict(orient="records"),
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
