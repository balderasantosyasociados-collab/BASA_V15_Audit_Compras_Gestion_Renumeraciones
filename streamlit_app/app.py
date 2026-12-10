import os
import io
import re
import json
import hashlib
import datetime
import requests
import pandas as pd
import streamlit as st

try:
    import pdfplumber
    PDFPLUMBER_AVAILABLE = True
except ImportError:
    PDFPLUMBER_AVAILABLE = False

try:
    import docx
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

API_URL = os.getenv("API_BASE_URL", "https://basa-v7-1.onrender.com")
FRONTEND_URL = os.getenv("PUBLIC_FRONTEND_URL", "https://audit-intelligence-usa.com")

st.set_page_config(
    page_title="BASA V15 — Audit Intelligence USA | Plataforma Autónoma 100/100",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Interfaz de alto contraste: fondo claro y texto negro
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
        padding: 18px 24px;
        border-radius: 8px;
        border: 1px solid #CBD5E1;
        border-left: 6px solid #1E3A8A;
        margin-bottom: 18px;
    }
    .basa-header a {
        color: #1E3A8A;
        font-weight: 600;
        text-decoration: underline;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

PILOTOS_FALLBACK = {
    "INFOTEP": {
        "nombre": "INFOTEP (2021-2022)",
        "rnc": "401005315",
        "periodo": "2021-2022",
        "presupuesto": 4850000000.0,
        "nobaci": [
            {
                "Componente": "Ambiente de Control (NOBACI)",
                "Codigo": "ADC-3-001",
                "Nivel_Madurez": "Intermedio",
                "Puntaje": 74,
                "Observacion": "Manuales vigentes; reforzar segregación de accesos y trazabilidad de novedades.",
            },
            {
                "Componente": "Evaluación de Riesgos",
                "Codigo": "ADC-3-002",
                "Nivel_Madurez": "Básico",
                "Puntaje": 65,
                "Observacion": "Matriz de riesgos parcial en compras menores, tesorería y remuneraciones variables.",
            },
            {
                "Componente": "Actividades de Control",
                "Codigo": "ADC-3-005 / 006",
                "Nivel_Madurez": "Intermedio",
                "Puntaje": 76,
                "Observacion": "Controles previos definidos; pendientes cruces automáticos de asistencia, nómina y activos.",
            },
            {
                "Componente": "Información y Comunicación",
                "Codigo": "ADC-3-007",
                "Nivel_Madurez": "Alto",
                "Puntaje": 84,
                "Observacion": "Reportes presupuestarios y de ejecución periódicos con trazabilidad documental.",
            },
            {
                "Componente": "Monitoreo y Seguimiento",
                "Codigo": "ADC-3-008",
                "Nivel_Madurez": "Básico",
                "Puntaje": 62,
                "Observacion": "Seguimiento parcial a recomendaciones anteriores y cierres de expedientes.",
            },
        ],
        "hallazgos": [
            {
                "ID": "H-INF-01",
                "Area": "Nóminas y RR.HH.",
                "Titulo": "Inconsistencia en soporte de compensaciones y horas extraordinarias",
                "Riesgo": "ALTO",
                "Monto_RD": 1850000.0,
                "Condicion": "Pagos extraordinarios registrados sin certificación detallada de jornada o marcaje en expedientes revisados.",
                "Criterio": "Ley 41-08, Dec. 523-09, Ley 10-07, Ley 18-24 y NOBACI",
                "Recomendacion": "Exigir validación previa de supervisión y control de asistencia antes de autorizar compensaciones.",
            },
            {
                "ID": "H-INF-02",
                "Area": "Compras y Presupuesto",
                "Titulo": "Expedientes de contratación con documentación incompleta o ejecución desfasada",
                "Riesgo": "MEDIO",
                "Monto_RD": 3420000.0,
                "Condicion": "Faltantes puntuales de actas de recepción o soportes comparativos en procesos muestreados.",
                "Criterio": "Ley 340-06 / Ley 47-25, Ley 10-07, NICSP 1 y NOBACI",
                "Recomendacion": "Aplicar lista de cotejo obligatoria previa al devengado y liberación en tesorería.",
            },
        ],
    },
    "ONAPI": {
        "nombre": "ONAPI (2021-2023)",
        "rnc": "401517231",
        "periodo": "2021-2023",
        "presupuesto": 1620000000.0,
        "nobaci": [
            {
                "Componente": "Ambiente de Control (NOBACI)",
                "Codigo": "ADC-3-001",
                "Nivel_Madurez": "Alto",
                "Puntaje": 82,
                "Observacion": "Estructura organizativa definida y políticas de integridad divulgadas.",
            },
            {
                "Componente": "Actividades de Control",
                "Codigo": "ADC-3-005 / 006",
                "Nivel_Madurez": "Intermedio",
                "Puntaje": 75,
                "Observacion": "Conciliaciones bancarias y registros contables oportunos; reforzar conciliación de activos fijos.",
            },
            {
                "Componente": "Monitoreo y Seguimiento",
                "Codigo": "ADC-3-008",
                "Nivel_Madurez": "Intermedio",
                "Puntaje": 72,
                "Observacion": "Revisión periódica de indicadores; consolidar evidencia de cierre de hallazgos.",
            },
        ],
        "hallazgos": [
            {
                "ID": "H-ONA-01",
                "Area": "Control de Activos y Tesorería",
                "Titulo": "Diferencias en conciliación de inventario de bienes y activos tecnológicos",
                "Riesgo": "MEDIO",
                "Monto_RD": 940000.0,
                "Condicion": "Bienes asignados en registro operativo pendientes de actualización en el mayor de activos fijos.",
                "Criterio": "NICSP 17, Ley 10-07, Ley 18-24 y NOBACI",
                "Recomendacion": "Ejecutar levantamiento físico y cruce mensual entre Bienes/TI, Tesorería y Contabilidad.",
            },
        ],
    },
    "HOSPITAL-MTD": {
        "nombre": "Hospital General Dr. Mario Tolentino Dipp (2024-2025)",
        "rnc": "430381924",
        "periodo": "2024-2025",
        "presupuesto": 2340000000.0,
        "nobaci": [
            {
                "Componente": "Ambiente de Control (NOBACI)",
                "Codigo": "ADC-3-001",
                "Nivel_Madurez": "Básico",
                "Puntaje": 64,
                "Observacion": "Alta rotación operativa y necesidad de formalizar protocolos de recepción clínica.",
            },
            {
                "Componente": "Actividades de Control",
                "Codigo": "ADC-3-005 / 006",
                "Nivel_Madurez": "Básico",
                "Puntaje": 66,
                "Observacion": "Riesgo operativo en control de insumos médicos, turnos, compras y tesorería.",
            },
            {
                "Componente": "Monitoreo y Seguimiento",
                "Codigo": "ADC-3-008",
                "Nivel_Madurez": "Básico",
                "Puntaje": 60,
                "Observacion": "Requiere tablero continuo de seguimiento a auditorías y vencimientos de inventarios.",
            },
        ],
        "hallazgos": [
            {
                "ID": "H-MTD-01",
                "Area": "Activos, Compras y Tesorería",
                "Titulo": "Control de entradas, salidas y caducidad de insumos médicos y fármacos",
                "Riesgo": "CRÍTICO",
                "Monto_RD": 2780000.0,
                "Condicion": "Desfases entre kardex de almacén, despachos a áreas clínicas y conteos físicos selectivos.",
                "Criterio": "NICSP 12, Ley 10-07, Ley 340-06 / Ley 47-25, Ley 18-24 y NOBACI",
                "Recomendacion": "Establecer control FEFO/FIFO estricto, actas de despacho firmadas y arqueos sorpresivos.",
            },
        ],
    },
}

MARCO_LEGAL_POR_JURISDICCION = {
    "DO - NOBACI + NICSP + Ley 47-25 / 340-06": (
        "Constitución RD, Ley 18-24 (CCRD), Ley 10-07 (Control Interno / CGR), NOBACI, Ley 41-08 (Función Pública), "
        "Dec. 523-09, Ley 340-06 / Ley 47-25 (Compras y Contrataciones), Ley 126-01 (Presupuesto/SIGEF), Ley 200-04, NICSP e ISSAI/NIA."
    ),
    "US - FAR + SOX": "Federal Acquisition Regulation (FAR), Sarbanes-Oxley Act (SOX Sec. 302/404), OMB Uniform Guidance y GAGAS.",
    "MX - LAASSP": "Ley de Adquisiciones, Arrendamientos y Servicios del Sector Público (LAASSP), LGCG, CONAC y Sistema Nacional de Fiscalización.",
    "PA - Ley 22": "Ley 22 de Contrataciones Públicas de Panamá, Ley 32 de Contraloría General de la República y normas NICSP.",
    "ES - LCSP + eIDAS": "Ley 9/2017 de Contratos del Sector Público (LCSP), Reglamento eIDAS, Ley General Presupuestaria y normas INTOSAI/NIA.",
}


@st.cache_data(ttl=120, show_spinner=False)
def obtener_pilotos_api(api_base_url: str) -> tuple[dict, str]:
    try:
        resp = requests.get(f"{api_base_url.rstrip('/')}/api/pilotos", timeout=6)
        if resp.status_code == 200:
            data = resp.json()
            if isinstance(data, dict) and data:
                combinado = {}
                for k, v in PILOTOS_FALLBACK.items():
                    combinado[k] = {**v, **(data.get(k, {}) if isinstance(data.get(k), dict) else {})}
                for k, v in data.items():
                    if k not in combinado and isinstance(v, dict):
                        combinado[k] = v
                return combinado, "ONLINE (Render Live)"
    except Exception:
        pass
    return PILOTOS_FALLBACK, "MODO AUTÓNOMO LOCAL (Respaldo Activo)"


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


def leer_tabla_archivo(nombre_archivo: str, contenido: bytes) -> tuple[pd.DataFrame | None, str]:
    ext = os.path.splitext(nombre_archivo.lower())[1]
    if ext == ".csv":
        for sep in [",", ";", "\t", "|"]:
            for enc in ["utf-8-sig", "utf-8", "latin-1"]:
                try:
                    df_try = pd.read_csv(io.BytesIO(contenido), sep=sep, encoding=enc)
                    if df_try.shape[1] >= 1 and len(df_try) > 0:
                        return df_try, f"CSV ({sep} / {enc})"
                except Exception:
                    continue
        return None, "No se pudo parsear el archivo CSV."
    if ext in [".xlsx", ".xls"]:
        try:
            df_try = pd.read_excel(io.BytesIO(contenido))
            return df_try, f"Excel ({ext})"
        except Exception as e:
            return None, f"Error leyendo Excel: {e}"
    if ext == ".pdf":
        filas = []
        texto_paginas = []
        if PDFPLUMBER_AVAILABLE:
            try:
                with pdfplumber.open(io.BytesIO(contenido)) as pdf:
                    for page in pdf.pages[:30]:
                        txt = page.extract_text()
                        if txt:
                            texto_paginas.append(txt)
                        for tabla in page.extract_tables() or []:
                            for fila in tabla:
                                if fila and any(str(c or "").strip() for c in fila):
                                    filas.append([str(c or "").strip() for c in fila])
            except Exception:
                pass
        if len(filas) >= 2:
            encabezado = filas[0]
            ancho = len(encabezado)
            filas_norm = [
                (r + [""] * ancho)[:ancho] if len(r) < ancho else r[:ancho]
                for r in filas[1:]
            ]
            return pd.DataFrame(filas_norm, columns=encabezado), "PDF (Tablas extraídas con pdfplumber)"
        texto_unido = "\n".join(texto_paginas)
        if not texto_unido.strip():
            try:
                raw_txt = contenido.decode("latin-1", errors="ignore")
                for match in re.findall(r"\(([^()]{4,140})\)", raw_txt):
                    if any(ch.isalpha() for ch in match):
                        texto_paginas.append(match)
                texto_unido = "\n".join(texto_paginas)
            except Exception:
                pass
        if texto_unido.strip():
            lineas = [ln.strip() for ln in texto_unido.splitlines() if ln.strip()][:200]
            return pd.DataFrame({"Linea_PDF": lineas}), "PDF (Texto extraído)"
        return None, "PDF sin texto o tablas detectadas."
    return None, f"Extensión no soportada: {ext}"


def auditar_dataframe_multidominio(
    df: pd.DataFrame,
    nombre_archivo: str,
    sha256_hash: str,
    entidad_cod: str,
    pais: str,
    presupuesto_ref: float = 0.0,
) -> dict:
    criterio_legal = MARCO_LEGAL_POR_JURISDICCION.get(pais, "NIA, ISSAI, NICSP y normativa de control interno")
    hallazgos = []
    metricas_area = {
        "Nóminas y RR.HH.": 0.0,
        "Ejecución Presupuestaria": 0.0,
        "Compras y Contrataciones": 0.0,
        "Control de Activos": 0.0,
        "Tesorería y Bancos": 0.0,
        "Tecnología y Legal": 0.0,
    }

    if df is None or df.empty:
        return {
            "archivo": nombre_archivo,
            "sha256": sha256_hash,
            "entidad": entidad_cod,
            "jurisdiccion": pais,
            "fecha_analisis": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "filas": 0,
            "columnas": 0,
            "hallazgos": [],
            "metricas_area": metricas_area,
        }

    cols_originales = [str(c) for c in df.columns]
    cols_lower = {str(c).strip().lower(): str(c) for c in df.columns}

    # 1. Integridad tecnológica y duplicidad
    duplicados = int(df.duplicated().sum())
    if duplicados > 0:
        metricas_area["Tecnología y Legal"] += float(duplicados)
        hallazgos.append({
            "ID": f"TEC-{sha256_hash[:5].upper()}-DUP",
            "Area": "Tecnología y Legal",
            "Titulo": f"Registros idénticos duplicados en dataset ({duplicados} filas)",
            "Riesgo": "ALTO",
            "Monto_RD": 0.0,
            "Condicion": f"Se detectaron {duplicados} filas exactamente repetidas en '{nombre_archivo}' (SHA-256: {sha256_hash[:12]}...).",
            "Criterio": f"NIA 240 / ISSAI 400 / Integridad de datos — {criterio_legal}",
            "Recomendacion": "Depurar duplicidades, auditar logs del sistema origen y validar respaldo documental único.",
        })

    nulos = int(df.isna().sum().sum())
    if nulos > 0:
        metricas_area["Tecnología y Legal"] += float(nulos)
        hallazgos.append({
            "ID": f"TEC-{sha256_hash[:5].upper()}-NUL",
            "Area": "Tecnología y Legal",
            "Titulo": f"Campos vacíos o datos faltantes ({nulos} celdas)",
            "Riesgo": "MEDIO",
            "Monto_RD": 0.0,
            "Condicion": f"Existen {nulos} celdas vacías o incompletas en '{nombre_archivo}'.",
            "Criterio": f"NOBACI / Control Interno de Sistemas — {criterio_legal}",
            "Recomendacion": "Imponer reglas de obligatoriedad en el ERP/sistema y completar los campos faltantes.",
        })

    # Identificación de columnas clave por dominio
    def buscar_col(patrones):
        for pat in patrones:
            for cl, orig in cols_lower.items():
                if pat in cl:
                    return orig
        return None

    col_cedula = buscar_col(["cedula", "cédula", "dni", "identificacion", "identificación"])
    col_empleado = buscar_col(["empleado", "servidor", "nombre", "funcionario", "trabajador"])
    col_cargo = buscar_col(["cargo", "puesto", "funcion", "función", "posicion", "posición"])
    col_salario = buscar_col(["salario", "sueldo", "remuneracion", "remuneración", "bruto", "neto", "nomina", "nómina"])
    col_extras = buscar_col(["extra", "horas_extras", "hora_extra", "sobretiempo"])
    col_asistencia = buscar_col(["asistencia", "marcaje", "dias", "días", "marcado", "turno"])
    col_cuenta = buscar_col(["cuenta", "banco", "iban", "cta", "deposito", "depósito"])
    col_presupuesto = buscar_col(["presupuesto", "apropiado", "vigente", "asignado", "ppto"])
    col_ejecutado = buscar_col(["ejecutado", "devengado", "comprometido", "gasto", "pagado"])
    col_proveedor = buscar_col(["proveedor", "contratista", "suplidor", "vendor", "rnc", "orden", "licitacion", "licitación", "compra"])
    col_activo = buscar_col(["activo", "bien", "codigo_bien", "código_bien", "placa", "inventario", "kardex", "depreciacion", "depreciación"])
    col_tesoreria = buscar_col(["tesoreria", "tesorería", "cheque", "transferencia", "libramiento", "conciliacion", "conciliación", "saldo"])

    # 2. Nóminas y Recursos Humanos
    if col_salario:
        serie_sal = df[col_salario].apply(_limpiar_numero)
        neg_sal = df[serie_sal < 0]
        if not neg_sal.empty:
            monto_neg = float(neg_sal[col_salario].apply(_limpiar_numero).abs().sum())
            metricas_area["Nóminas y RR.HH."] += monto_neg
            hallazgos.append({
                "ID": f"NOM-{sha256_hash[:5].upper()}-NEG",
                "Area": "Nóminas y RR.HH.",
                "Titulo": f"Remuneraciones o salarios negativos ({len(neg_sal)} casos)",
                "Riesgo": "ALTO",
                "Monto_RD": monto_neg,
                "Condicion": f"Se registraron {len(neg_sal)} valores negativos en '{col_salario}' por RD$ {monto_neg:,.2f}.",
                "Criterio": f"Ley 41-08 / Código de Trabajo / NICSP 1 — {criterio_legal}",
                "Recomendacion": "Verificar reversos, descuentos indebidos o errores de cálculo en nómina.",
            })

        total_sal = float(serie_sal[serie_sal > 0].sum())
        if presupuesto_ref > 0 and total_sal > presupuesto_ref:
            exceso_ppto_nom = total_sal - presupuesto_ref
            metricas_area["Nóminas y RR.HH."] += exceso_ppto_nom
            hallazgos.append({
                "ID": f"NOM-{sha256_hash[:5].upper()}-PPTO",
                "Area": "Nóminas y RR.HH.",
                "Titulo": "Nómina analizada supera el presupuesto de referencia",
                "Riesgo": "CRÍTICO",
                "Monto_RD": exceso_ppto_nom,
                "Condicion": f"El total en '{col_salario}' (RD$ {total_sal:,.2f}) excede el presupuesto de referencia (RD$ {presupuesto_ref:,.2f}).",
                "Criterio": f"Ley 126-01 / Ley 10-07 / NOBACI — {criterio_legal}",
                "Recomendacion": "Validar modificaciones presupuestarias aprobadas y disponibilidad de fondos.",
            })

    if col_cedula:
        ced_validas = df[col_cedula].astype(str).str.strip()
        ced_validas = ced_validas[~ced_validas.isin(["", "nan", "None", "000-0000000-0"])]
        dups_ced = ced_validas[ced_validas.duplicated(keep=False)].unique()
        if len(dups_ced) > 0:
            monto_dup_ced = float(df[df[col_cedula].astype(str).str.strip().isin(dups_ced)][col_salario].apply(_limpiar_numero).sum()) if col_salario else 0.0
            metricas_area["Nóminas y RR.HH."] += monto_dup_ced
            hallazgos.append({
                "ID": f"RRHH-{sha256_hash[:5].upper()}-CED",
                "Area": "Nóminas y RR.HH.",
                "Titulo": f"Identificaciones/cédulas repetidas en nómina/RR.HH. ({len(dups_ced)} claves)",
                "Riesgo": "CRÍTICO",
                "Monto_RD": monto_dup_ced,
                "Condicion": f"Se repiten {len(dups_ced)} cédulas/identificaciones en '{col_cedula}' ({', '.join(list(dups_ced)[:5])}).",
                "Criterio": f"Constitución / Ley 41-08 / Dec. 491-07 / NOBACI — {criterio_legal}",
                "Recomendacion": "Cruzar con padrón oficial y sistema de RR.HH. para descartar duplicidad de pagos o pluriempleo indebido.",
            })

    if col_asistencia and col_salario:
        asist_num = df[col_asistencia].apply(_limpiar_numero)
        sal_num = df[col_salario].apply(_limpiar_numero)
        sin_marca = df[(asist_num <= 0) & (sal_num > 0)]
        if not sin_marca.empty:
            monto_sin_marca = float(sin_marca[col_salario].apply(_limpiar_numero).sum())
            metricas_area["Nóminas y RR.HH."] += monto_sin_marca
            hallazgos.append({
                "ID": f"RRHH-{sha256_hash[:5].upper()}-ASIS",
                "Area": "Nóminas y RR.HH.",
                "Titulo": f"Pagos salariales con marcaje/asistencia en cero ({len(sin_marca)} registros)",
                "Riesgo": "CRÍTICO",
                "Monto_RD": monto_sin_marca,
                "Condicion": f"{len(sin_marca)} registros presentan '{col_asistencia}' <= 0 con remuneración activa por RD$ {monto_sin_marca:,.2f}.",
                "Criterio": f"Ley 41-08 (Art. 79) / Dec. 523-09 / NOBACI ADC-3-006 — {criterio_legal}",
                "Recomendacion": "Verificar licencias médicas, permisos autorizados o inasistencia injustificada con RR.HH.",
            })

    if col_extras and col_salario:
        ext_num = df[col_extras].apply(_limpiar_numero)
        sal_num = df[col_salario].apply(_limpiar_numero)
        exceso_ext = df[(ext_num > sal_num * 0.30) & (sal_num > 0)]
        if not exceso_ext.empty:
            monto_ext = float(exceso_ext[col_extras].apply(_limpiar_numero).sum())
            metricas_area["Nóminas y RR.HH."] += monto_ext
            hallazgos.append({
                "ID": f"NOM-{sha256_hash[:5].upper()}-EXT",
                "Area": "Nóminas y RR.HH.",
                "Titulo": f"Horas extras o compensaciones >30% del salario base ({len(exceso_ext)} casos)",
                "Riesgo": "MEDIO",
                "Monto_RD": monto_ext,
                "Condicion": f"Se detectaron {len(exceso_ext)} pagos extraordinarios que superan el 30% del salario por RD$ {monto_ext:,.2f}.",
                "Criterio": f"Ley 41-08 / Dec. 523-09 / NOBACI ADC-3-006.103 — {criterio_legal}",
                "Recomendacion": "Auditar autorización previa, topes legales y soporte de horas laboradas.",
            })

    # 3. Ejecución Presupuestaria
    if col_presupuesto and col_ejecutado:
        ppto_serie = df[col_presupuesto].apply(_limpiar_numero)
        ejec_serie = df[col_ejecutado].apply(_limpiar_numero)
        sobreejec = df[ejec_serie > ppto_serie]
        if not sobreejec.empty:
            dif_ppto = float((sobreejec[col_ejecutado].apply(_limpiar_numero) - sobreejec[col_presupuesto].apply(_limpiar_numero)).sum())
            metricas_area["Ejecución Presupuestaria"] += dif_ppto
            hallazgos.append({
                "ID": f"PPTO-{sha256_hash[:5].upper()}-SOBRE",
                "Area": "Ejecución Presupuestaria",
                "Titulo": f"Sobreejecución presupuestaria detectada ({len(sobreejec)} partidas/renglones)",
                "Riesgo": "CRÍTICO",
                "Monto_RD": dif_ppto,
                "Condicion": f"El monto ejecutado ('{col_ejecutado}') supera al presupuestado ('{col_presupuesto}') en RD$ {dif_ppto:,.2f}.",
                "Criterio": f"Ley 126-01 / Ley 10-07 / NICSP 24 / NOBACI — {criterio_legal}",
                "Recomendacion": "Verificar traspasos o modificaciones presupuestarias formales y controles de compromiso/devengado.",
            })

    # 4. Compras y Contrataciones
    if col_proveedor:
        prov_serie = df[col_proveedor].astype(str).str.strip()
        prov_validos = prov_serie[~prov_serie.isin(["", "nan", "None"])]
        dups_prov = prov_validos[prov_validos.duplicated(keep=False)].unique()
        if len(dups_prov) > 0:
            col_monto_cmp = col_ejecutado or col_presupuesto or col_tesoreria or col_salario
            monto_cmp = float(df[df[col_proveedor].astype(str).str.strip().isin(dups_prov)][col_monto_cmp].apply(_limpiar_numero).sum()) if col_monto_cmp else 0.0
            metricas_area["Compras y Contrataciones"] += monto_cmp
            hallazgos.append({
                "ID": f"CMP-{sha256_hash[:5].upper()}-PROV",
                "Area": "Compras y Contrataciones",
                "Titulo": f"Recurrencia o duplicidad en proveedores/órdenes ({len(dups_prov)} claves)",
                "Riesgo": "ALTO",
                "Monto_RD": monto_cmp,
                "Condicion": f"Se repiten {len(dups_prov)} registros en '{col_proveedor}' con monto acumulado de RD$ {monto_cmp:,.2f}.",
                "Criterio": f"Ley 340-06 / Ley 47-25 / NOBACI — {criterio_legal}",
                "Recomendacion": "Evaluar posible fraccionamiento de compras, modalidad de selección aplicable y actas de entrega.",
            })

    # 5. Control de Activos
    if col_activo:
        act_serie = df[col_activo].astype(str).str.strip()
        act_validos = act_serie[~act_serie.isin(["", "nan", "None"])]
        dups_act = act_validos[act_validos.duplicated(keep=False)].unique()
        if len(dups_act) > 0:
            metricas_area["Control de Activos"] += float(len(dups_act))
            hallazgos.append({
                "ID": f"ACT-{sha256_hash[:5].upper()}-DUP",
                "Area": "Control de Activos",
                "Titulo": f"Códigos o registros de activos/inventarios duplicados ({len(dups_act)})",
                "Riesgo": "ALTO",
                "Monto_RD": 0.0,
                "Condicion": f"Existen {len(dups_act)} identificadores repetidos en '{col_activo}'.",
                "Criterio": f"NICSP 17 / NICSP 12 / Ley 10-07 / NOBACI — {criterio_legal}",
                "Recomendacion": "Conciliar inventario físico con el mayor contable y asignar responsables de custodia.",
            })

    # 6. Tesorería y Bancos
    if col_cuenta:
        cta_serie = df[col_cuenta].astype(str).str.strip()
        cta_validas = cta_serie[~cta_serie.isin(["", "nan", "None", "NO_REGISTRADA"])]
        dups_cta = cta_validas[cta_validas.duplicated(keep=False)].unique()
        if len(dups_cta) > 0:
            col_monto_tes = col_tesoreria or col_salario or col_ejecutado
            monto_tes = float(df[df[col_cuenta].astype(str).str.strip().isin(dups_cta)][col_monto_tes].apply(_limpiar_numero).sum()) if col_monto_tes else 0.0
            metricas_area["Tesorería y Bancos"] += monto_tes
            hallazgos.append({
                "ID": f"TES-{sha256_hash[:5].upper()}-CTA",
                "Area": "Tesorería y Bancos",
                "Titulo": f"Concentración o repetición de cuentas bancarias ({len(dups_cta)} cuentas)",
                "Riesgo": "CRÍTICO",
                "Monto_RD": monto_tes,
                "Condicion": f"{len(dups_cta)} cuentas en '{col_cuenta}' aparecen en múltiples registros por RD$ {monto_tes:,.2f}.",
                "Criterio": f"Ley 10-07 / Dec. 491-07 / NOBACI Tesorería — {criterio_legal}",
                "Recomendacion": "Verificar titularidad de cuentas, autorizaciones de dispersión y conciliaciones bancarias.",
            })

    if col_tesoreria:
        tes_serie = df[col_tesoreria].apply(_limpiar_numero)
        neg_tes = df[tes_serie < 0]
        if not neg_tes.empty:
            monto_neg_tes = float(neg_tes[col_tesoreria].apply(_limpiar_numero).abs().sum())
            metricas_area["Tesorería y Bancos"] += monto_neg_tes
            hallazgos.append({
                "ID": f"TES-{sha256_hash[:5].upper()}-NEG",
                "Area": "Tesorería y Bancos",
                "Titulo": f"Movimientos o saldos negativos en tesorería ({len(neg_tes)} casos)",
                "Riesgo": "ALTO",
                "Monto_RD": monto_neg_tes,
                "Condicion": f"Se detectaron {len(neg_tes)} valores negativos en '{col_tesoreria}' por RD$ {monto_neg_tes:,.2f}.",
                "Criterio": f"NICSP 6 / Ley 10-07 / NOBACI — {criterio_legal}",
                "Recomendacion": "Revisar cheques anulados, notas de débito/crédito y partidas en conciliación.",
            })

    # Análisis numérico general si no hubo coincidencias específicas por nombre de columna
    if not hallazgos:
        for col in cols_originales:
            serie_num = df[col].apply(_limpiar_numero)
            no_cero = serie_num[serie_num != 0]
            if len(no_cero) >= 4:
                media = float(no_cero.abs().mean())
                atipicos = no_cero[no_cero.abs() > media * 4]
                if not atipicos.empty:
                    monto_atip = float(atipicos.abs().sum())
                    metricas_area["Ejecución Presupuestaria"] += monto_atip
                    hallazgos.append({
                        "ID": f"ANA-{sha256_hash[:5].upper()}-OUT",
                        "Area": "Ejecución Presupuestaria",
                        "Titulo": f"Montos atípicos (>4x promedio) en '{col}' ({len(atipicos)} registros)",
                        "Riesgo": "MEDIO",
                        "Monto_RD": monto_atip,
                        "Condicion": f"Promedio de '{col}': {media:,.2f}; se detectaron {len(atipicos)} valores muy superiores.",
                        "Criterio": f"NIA 520 / ISSAI 400 — {criterio_legal}",
                        "Recomendacion": "Inspeccionar soportes, aprobaciones y registros contables de los casos atípicos.",
                    })
                    break

    return {
        "archivo": nombre_archivo,
        "sha256": sha256_hash,
        "entidad": entidad_cod,
        "jurisdiccion": pais,
        "fecha_analisis": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "filas": int(len(df)),
        "columnas": int(len(df.columns)),
        "hallazgos": hallazgos,
        "metricas_area": metricas_area,
    }


def construir_excel_papeles_trabajo(
    entidad_cod: str,
    pais: str,
    info: dict,
    hallazgos_df: pd.DataFrame,
    nobaci_df: pd.DataFrame,
    analisis_doc: dict | None,
) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        resumen_meta = pd.DataFrame(
            [
                {"Campo": "Entidad Auditada", "Valor": entidad_cod},
                {"Campo": "Descripción Oficial", "Valor": info.get("nombre", entidad_cod)},
                {"Campo": "RNC", "Valor": info.get("rnc", "N/A")},
                {"Campo": "Período", "Valor": info.get("periodo", "N/A")},
                {"Campo": "Jurisdicción Normativa", "Valor": pais},
                {"Campo": "Marco Legal", "Valor": MARCO_LEGAL_POR_JURISDICCION.get(pais, "")},
                {"Campo": "Portal Oficial", "Valor": FRONTEND_URL},
                {"Campo": "Fecha de Emisión", "Valor": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
            ]
        )
        resumen_meta.to_excel(writer, sheet_name="Resumen_Expediente", index=False)

        if not hallazgos_df.empty:
            hallazgos_df.to_excel(writer, sheet_name="Hallazgos_Auditoria", index=False)
        else:
            pd.DataFrame(columns=["ID", "Area", "Titulo", "Riesgo", "Monto_RD", "Condicion", "Criterio", "Recomendacion"]).to_excel(
                writer, sheet_name="Hallazgos_Auditoria", index=False
            )

        if not nobaci_df.empty:
            nobaci_df.to_excel(writer, sheet_name="NOBACI_Control_Interno", index=False)
        else:
            pd.DataFrame(columns=["Componente", "Codigo", "Nivel_Madurez", "Puntaje", "Observacion"]).to_excel(
                writer, sheet_name="NOBACI_Control_Interno", index=False
            )

        if analisis_doc:
            pd.DataFrame(
                [
                    {
                        "Archivo": analisis_doc.get("archivo", ""),
                        "SHA256": analisis_doc.get("sha256", ""),
                        "Filas_Analizadas": analisis_doc.get("filas", 0),
                        "Columnas_Analizadas": analisis_doc.get("columnas", 0),
                        "Hallazgos_Detectados": len(analisis_doc.get("hallazgos", [])),
                        "Fecha_Analisis": analisis_doc.get("fecha_analisis", ""),
                    }
                ]
            ).to_excel(writer, sheet_name="Trazabilidad_SHA256", index=False)
    return buf.getvalue()


def construir_informe_word(
    entidad_cod: str,
    pais: str,
    info: dict,
    hallazgos_df: pd.DataFrame,
    nobaci_df: pd.DataFrame,
    analisis_doc: dict | None,
) -> tuple[bytes, str]:
    criterio_marco = MARCO_LEGAL_POR_JURISDICCION.get(pais, "")
    if DOCX_AVAILABLE:
        doc = docx.Document()
        doc.add_heading("BASA V15 — INFORME INTEGRAL DE AUDITORÍA Y CONTROL INTERNO", level=1)
        doc.add_paragraph(f"Entidad: {info.get('nombre', entidad_cod)} ({entidad_cod})")
        doc.add_paragraph(f"RNC: {info.get('rnc', 'N/A')} | Período: {info.get('periodo', 'N/A')}")
        doc.add_paragraph(f"Jurisdicción Normativa: {pais}")
        doc.add_paragraph(f"Marco Legal Aplicable: {criterio_marco}")
        doc.add_paragraph(f"Fecha de emisión: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

        if analisis_doc and analisis_doc.get("sha256"):
            doc.add_heading("Evidencia Analizada y Sello Criptográfico SHA-256", level=2)
            doc.add_paragraph(f"Archivo: {analisis_doc.get('archivo')} | SHA-256: {analisis_doc.get('sha256')}")

        doc.add_heading("Matriz NOBACI / Control Interno", level=2)
        if not nobaci_df.empty:
            for _, r in nobaci_df.iterrows():
                doc.add_paragraph(
                    f"• {r.get('Componente', '')} ({r.get('Codigo', '')}): "
                    f"Nivel {r.get('Nivel_Madurez', '')} ({r.get('Puntaje', '')}/100) — {r.get('Observacion', '')}"
                )
        else:
            doc.add_paragraph("Sin registros NOBACI tabulados.")

        doc.add_heading("Hallazgos Determinados (Nóminas, Presupuesto, Compras, Activos, Tesorería, RR.HH. y TI)", level=2)
        if not hallazgos_df.empty:
            for _, h in hallazgos_df.iterrows():
                monto_val = _limpiar_numero(h.get("Monto_RD", 0))
                doc.add_paragraph(
                    f"[{h.get('ID', '')}] ({h.get('Area', 'General')}) {h.get('Titulo', '')} — Riesgo: {h.get('Riesgo', '')} | Efecto: RD$ {monto_val:,.2f}\n"
                    f"Condición: {h.get('Condicion', '')}\n"
                    f"Criterio: {h.get('Criterio', '')}\n"
                    f"Recomendación: {h.get('Recomendacion', '')}"
                )
        else:
            doc.add_paragraph("Sin hallazgos registrados en la matriz activa.")

        out = io.BytesIO()
        doc.save(out)
        return out.getvalue(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

    lineas = [
        "BASA V15 — INFORME INTEGRAL DE AUDITORÍA Y CONTROL INTERNO",
        f"Entidad: {info.get('nombre', entidad_cod)} ({entidad_cod})",
        f"RNC: {info.get('rnc', 'N/A')} | Período: {info.get('periodo', 'N/A')}",
        f"Jurisdicción: {pais}",
        f"Marco Legal: {criterio_marco}",
        "=" * 60,
    ]
    if not hallazgos_df.empty:
        for _, h in hallazgos_df.iterrows():
            monto_val = _limpiar_numero(h.get("Monto_RD", 0))
            lineas.append(f"[{h.get('ID', '')}] ({h.get('Area', 'General')}) {h.get('Titulo', '')} | Riesgo: {h.get('Riesgo', '')} | Monto: RD$ {monto_val:,.2f}")
            lineas.append(f"Condición: {h.get('Condicion', '')}")
            lineas.append(f"Criterio: {h.get('Criterio', '')}")
            lineas.append(f"Recomendación: {h.get('Recomendacion', '')}")
            lineas.append("-" * 60)
    return "\n".join(lineas).encode("utf-8"), "text/plain; charset=utf-8"


# --- CABECERA PRINCIPAL ---
st.markdown(
    f"""
    <div class="basa-header">
      <h2 style="margin:0;">BASA V15 — AUDIT INTELLIGENCE USA (PRODUCCIÓN AUTÓNOMA 100/100)</h2>
      <p style="margin:6px 0 0 0;">
        Portal Oficial: <a href="{FRONTEND_URL}" target="_blank">{FRONTEND_URL}</a> |
        Backend API: <code>{API_URL}</code> |
        Áreas: Nóminas, Ejecución Presupuestaria, Compras, Control de Activos, Tesorería, RR.HH., Tecnología y Marco Legal
      </p>
    </div>
    """,
    unsafe_allow_html=True,
)

# --- BARRA LATERAL ---
with st.sidebar:
    st.header("Configuración de Auditoría")
    pais = st.selectbox(
        "Jurisdicción Normativa",
        [
            "DO - NOBACI + NICSP + Ley 47-25 / 340-06",
            "US - FAR + SOX",
            "MX - LAASSP",
            "PA - Ley 22",
            "ES - LCSP + eIDAS",
        ],
    )
    st.caption(f"Marco Legal: {MARCO_LEGAL_POR_JURISDICCION.get(pais, '')}")

    pilotos, estado_api = obtener_pilotos_api(API_URL)
    opciones_entidades = list(pilotos.keys()) + ["OTRA ENTIDAD (Personalizada)"]
    seleccion_entidad = st.selectbox("Entidad Piloto / Auditada", opciones_entidades)

    if seleccion_entidad == "OTRA ENTIDAD (Personalizada)":
        entidad_cod = st.text_input("Código o Sigla de la Entidad", value="ENTIDAD-PUB").strip() or "ENTIDAD-PUB"
        nombre_custom = st.text_input("Nombre Oficial de la Entidad", value=entidad_cod).strip() or entidad_cod
        rnc_custom = st.text_input("RNC / Identificación Fiscal", value="000000000").strip() or "000000000"
        periodo_custom = st.text_input("Período Auditado", value="2024-2025").strip() or "2024-2025"
        presupuesto_custom = st.number_input("Presupuesto Vigente (RD$)", min_value=0.0, value=100000000.0, step=1000000.0)
        info = {
            "nombre": nombre_custom,
            "rnc": rnc_custom,
            "periodo": periodo_custom,
            "presupuesto": float(presupuesto_custom),
            "nobaci": PILOTOS_FALLBACK["INFOTEP"]["nobaci"],
            "hallazgos": [],
        }
    else:
        entidad_cod = seleccion_entidad
        info = pilotos.get(entidad_cod, PILOTOS_FALLBACK["INFOTEP"])

    st.divider()
    st.markdown(f"**Acceso Web Directo:**\n[{FRONTEND_URL}]({FRONTEND_URL})")
    if st.button("Actualizar Conexión con API Render"):
        st.cache_data.clear()
        st.rerun()

# --- ESTADO EN SESIÓN ---
estado_key_h = f"hallazgos_df_{entidad_cod}"
estado_key_n = f"nobaci_df_{entidad_cod}"

if estado_key_h not in st.session_state:
    st.session_state[estado_key_h] = pd.DataFrame(info.get("hallazgos", []))

if estado_key_n not in st.session_state:
    st.session_state[estado_key_n] = pd.DataFrame(info.get("nobaci", []))

if "ultimo_analisis_doc" not in st.session_state:
    st.session_state["ultimo_analisis_doc"] = None

hallazgos_actuales_df = st.session_state[estado_key_h]
nobaci_actuales_df = st.session_state[estado_key_n]

monto_observado_total = 0.0
if not hallazgos_actuales_df.empty and "Monto_RD" in hallazgos_actuales_df.columns:
    monto_observado_total = float(hallazgos_actuales_df["Monto_RD"].apply(_limpiar_numero).sum())

presupuesto_val = float(info.get("presupuesto", 0.0) or 0.0)

c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Entidad", entidad_cod)
c2.metric("RNC", info.get("rnc", "N/A"))
c3.metric("Período", info.get("periodo", "N/A"))
c4.metric("Monto Observado", f"RD$ {monto_observado_total:,.2f}")
c5.metric("Estado Backend", estado_api)

if presupuesto_val > 0:
    st.caption(f"Presupuesto de referencia registrado para {info.get('nombre', entidad_cod)}: **RD$ {presupuesto_val:,.2f}**")

# --- PESTAÑAS PRINCIPALES ---
tab1, tab2, tab3 = st.tabs([
    "1. Evaluación NOBACI & Hallazgos CCRD/NICSP",
    "2. Auditoría Documental IA (PDF / Excel / Portales)",
    "3. Emisión de Informes y Exportación",
])

with tab1:
    st.subheader(f"Resultados de Fiscalización: {info.get('nombre', entidad_cod)}")

    st.markdown("#### Matriz de Madurez Control Interno (NOBACI - Contraloría General)")
    if not nobaci_actuales_df.empty:
        nobaci_edit = st.data_editor(
            nobaci_actuales_df,
            use_container_width=True,
            num_rows="dynamic",
            key=f"editor_nobaci_{entidad_cod}",
        )
        st.session_state[estado_key_n] = nobaci_edit

        if "Puntaje" in nobaci_edit.columns:
            puntajes = nobaci_edit["Puntaje"].apply(_limpiar_numero)
            puntajes_validos = puntajes[puntajes > 0]
            if not puntajes_validos.empty:
                st.metric("Promedio de Madurez NOBACI", f"{puntajes_validos.mean():.1f} / 100")
    else:
        st.info("No hay criterios NOBACI cargados para esta entidad.")

    st.markdown("---")
    st.markdown("#### Hallazgos Determinados (Nóminas, Presupuesto, Compras, Activos, Tesorería, RR.HH., TI y Legal)")

    col_f1, col_f2, col_f3 = st.columns([1, 1, 2])
    filtro_riesgo = col_f1.selectbox(
        "Filtrar por Nivel de Riesgo",
        ["TODOS", "CRÍTICO", "ALTO", "MEDIO", "BAJO"],
        key=f"filtro_riesgo_{entidad_cod}",
    )
    filtro_area = col_f2.selectbox(
        "Filtrar por Área Fiscalizada",
        [
            "TODAS",
            "Nóminas y RR.HH.",
            "Ejecución Presupuestaria",
            "Compras y Contrataciones",
            "Control de Activos",
            "Tesorería y Bancos",
            "Tecnología y Legal",
        ],
        key=f"filtro_area_{entidad_cod}",
    )

    df_para_mostrar = hallazgos_actuales_df.copy()
    if not df_para_mostrar.empty:
        if filtro_riesgo != "TODOS" and "Riesgo" in df_para_mostrar.columns:
            df_para_mostrar = df_para_mostrar[df_para_mostrar["Riesgo"].astype(str).str.upper() == filtro_riesgo]
        if filtro_area != "TODAS" and "Area" in df_para_mostrar.columns:
            df_para_mostrar = df_para_mostrar[df_para_mostrar["Area"].astype(str) == filtro_area]

    editados_tab1 = st.data_editor(
        df_para_mostrar,
        use_container_width=True,
        num_rows="dynamic",
        key=f"editor_hallazgos_tab1_{entidad_cod}",
    )

    if filtro_riesgo == "TODOS" and filtro_area == "TODAS":
        st.session_state[estado_key_h] = editados_tab1

    with st.expander("Agregar Nuevo Hallazgo Forense Manualmente"):
        with st.form(f"form_nuevo_hallazgo_{entidad_cod}", clear_on_submit=True):
            h_id = st.text_input("ID del Hallazgo", value=f"H-{entidad_cod[:3].upper()}-{len(st.session_state[estado_key_h]) + 1:02d}")
            h_area = st.selectbox(
                "Área de Fiscalización",
                [
                    "Nóminas y RR.HH.",
                    "Ejecución Presupuestaria",
                    "Compras y Contrataciones",
                    "Control de Activos",
                    "Tesorería y Bancos",
                    "Tecnología y Legal",
                ],
            )
            h_titulo = st.text_input("Título / Resumen del Hallazgo")
            h_riesgo = st.selectbox("Nivel de Riesgo", ["CRÍTICO", "ALTO", "MEDIO", "BAJO"])
            h_monto = st.number_input("Efecto Económico / Monto Observado (RD$)", min_value=0.0, value=0.0, step=10000.0)
            h_condicion = st.text_area("Condición (Hecho evidenciado)")
            h_criterio = st.text_area("Criterio (Ley, Decreto, Norma NOBACI / NICSP / ISSAI / NIA)", value=MARCO_LEGAL_POR_JURISDICCION.get(pais, ""))
            h_recom = st.text_area("Recomendación / Acción Correctiva")
            submitted = st.form_submit_button("Guardar Hallazgo en la Matriz")
            if submitted and h_titulo.strip():
                nuevo_fila = pd.DataFrame(
                    [
                        {
                            "ID": h_id.strip(),
                            "Area": h_area,
                            "Titulo": h_titulo.strip(),
                            "Riesgo": h_riesgo,
                            "Monto_RD": float(h_monto),
                            "Condicion": h_condicion.strip(),
                            "Criterio": h_criterio.strip(),
                            "Recomendacion": h_recom.strip(),
                        }
                    ]
                )
                st.session_state[estado_key_h] = pd.concat([st.session_state[estado_key_h], nuevo_fila], ignore_index=True)
                st.success("Hallazgo agregado a la matriz.")
                st.rerun()

with tab2:
    st.subheader("Carga de Expedientes, Nóminas, Presupuesto, Compras, Activos, Tesorería y RR.HH.")
    archivo = st.file_uploader(
        "Suba documento PDF, CSV o Excel para análisis forense multidominio y sellado SHA-256",
        type=["pdf", "csv", "xlsx", "xls"],
        key=f"uploader_doc_{entidad_cod}",
    )

    if archivo is not None:
        contenido_bytes = archivo.getvalue()
        hash_inmediato = calcular_sha256(contenido_bytes)
        st.caption(f"Hash SHA-256 calculado del archivo cargado: `{hash_inmediato}`")

        df_preview, msg_lectura = leer_tabla_archivo(archivo.name, contenido_bytes)
        st.caption(f"Motor de lectura: **{msg_lectura}**")
        if df_preview is not None and not df_preview.empty:
            st.markdown("##### Vista Previa de Registros")
            st.dataframe(df_preview.head(25), use_container_width=True)

        if st.button("Ejecutar Análisis Forense IA", type="primary", key=f"btn_analizar_{entidad_cod}"):
            resultado_local = auditar_dataframe_multidominio(
                df=df_preview,
                nombre_archivo=archivo.name,
                sha256_hash=hash_inmediato,
                entidad_cod=entidad_cod,
                pais=pais,
                presupuesto_ref=presupuesto_val,
            )
            st.session_state["ultimo_analisis_doc"] = resultado_local

            try:
                files = {"archivo": (archivo.name, contenido_bytes, archivo.type or "application/octet-stream")}
                data = {"entidad_codigo": entidad_cod, "pais": pais[:2]}
                r = requests.post(
                    f"{API_URL.rstrip('/')}/api/auditoria/analizar-documento",
                    data=data,
                    files=files,
                    timeout=15,
                )
                if r.status_code == 200:
                    st.success("Documento procesado y sellado criptográficamente en Render.")
                    st.json(r.json())
                else:
                    st.warning(f"Backend en actualización (HTTP {r.status_code}); análisis multidominio local completado.")
            except Exception:
                st.info(f"Procesado autónomamente en modo local. Hash SHA-256: `{hash_inmediato}`")

            st.markdown("##### Resultado del Motor Forense Multidominio (Integridad, Finanzas y Control)")
            st.json(
                {
                    "archivo": resultado_local["archivo"],
                    "sha256": resultado_local["sha256"],
                    "filas_analizadas": resultado_local["filas"],
                    "columnas_analizadas": resultado_local["columnas"],
                    "hallazgos_detectados": len(resultado_local["hallazgos"]),
                    "metricas_por_area": resultado_local["metricas_area"],
                }
            )

            if resultado_local["hallazgos"]:
                st.dataframe(pd.DataFrame(resultado_local["hallazgos"]), use_container_width=True)

    ultimo_doc = st.session_state.get("ultimo_analisis_doc")
    if ultimo_doc and ultimo_doc.get("hallazgos"):
        if st.button("Incorporar Hallazgos Detectados del Documento a la Matriz Principal", key=f"btn_importar_doc_{entidad_cod}"):
            df_nuevos = pd.DataFrame(ultimo_doc["hallazgos"])
            st.session_state[estado_key_h] = pd.concat([st.session_state[estado_key_h], df_nuevos], ignore_index=True)
            st.success(f"Se incorporaron {len(df_nuevos)} hallazgo(s) a la matriz de auditoría.")
            st.rerun()

    st.markdown("---")
    st.subheader("Consulta Directa de Portales y Transparencia")
    url_portal = st.text_input(
        "URL del Portal Institucional o de Transparencia a verificar",
        value="https://www.transparencia.gob.do/",
        key=f"url_portal_{entidad_cod}",
    )
    if st.button("Verificar Accesibilidad y Contenido del Portal", key=f"btn_portal_{entidad_cod}"):
        try:
            resp_p = requests.get(
                url_portal.strip(),
                headers={"User-Agent": "Mozilla/5.0 (compatible; BASA-Audit-Bot/15.0)"},
                timeout=12,
            )
            tam_kb = len(resp_p.content) / 1024
            st.success(f"Portal accesible — HTTP {resp_p.status_code} | Tamaño de respuesta: {tam_kb:,.1f} KB")
        except Exception as ex:
            st.error(f"No se pudo conectar directamente al portal desde este entorno: {ex}")

with tab3:
    st.subheader("Generación Automática de Entregables Oficiales")
    hallazgos_export_df = st.session_state[estado_key_h]
    nobaci_export_df = st.session_state[estado_key_n]

    st.markdown("##### Revisión Final de Hallazgos antes de Exportar")
    hallazgos_export_df = st.data_editor(
        hallazgos_export_df,
        use_container_width=True,
        num_rows="dynamic",
        key=f"editor_hallazgos_tab3_{entidad_cod}",
    )
    st.session_state[estado_key_h] = hallazgos_export_df

    col_a, col_b, col_c = st.columns(3)

    with col_a:
        st.markdown("**Informe Oficial PDF (Cámara de Cuentas / Contraloría / NICSP):**")
        st.link_button(
            "Descargar Informe Oficial PDF desde API",
            f"{API_URL.rstrip('/')}/api/informes/pdf/{entidad_cod}",
        )

    with col_b:
        st.markdown("**Papeles de Trabajo en Excel (.xlsx):**")
        excel_bytes = construir_excel_papeles_trabajo(
            entidad_cod=entidad_cod,
            pais=pais,
            info=info,
            hallazgos_df=hallazgos_export_df,
            nobaci_df=nobaci_export_df,
            analisis_doc=st.session_state.get("ultimo_analisis_doc"),
        )
        st.download_button(
            label="Descargar Papeles de Trabajo (.xlsx)",
            data=excel_bytes,
            file_name=f"Papeles_Trabajo_{entidad_cod}_BASA_V15.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    with col_c:
        st.markdown("**Informe Forense en Word / Texto:**")
        word_bytes, mime_word = construir_informe_word(
            entidad_cod=entidad_cod,
            pais=pais,
            info=info,
            hallazgos_df=hallazgos_export_df,
            nobaci_df=nobaci_export_df,
            analisis_doc=st.session_state.get("ultimo_analisis_doc"),
        )
        ext_word = "docx" if DOCX_AVAILABLE else "txt"
        st.download_button(
            label=f"Descargar Informe Forense (.{ext_word})",
            data=word_bytes,
            file_name=f"Informe_Forense_{entidad_cod}_BASA_V15.{ext_word}",
            mime=mime_word,
        )

    with st.expander("Exportar Expediente Completo en JSON (Trazabilidad)"):
        expediente_json = json.dumps(
            {
                "entidad_codigo": entidad_cod,
                "info": {k: v for k, v in info.items() if k not in ["nobaci", "hallazgos"]},
                "jurisdiccion": pais,
                "marco_legal": MARCO_LEGAL_POR_JURISDICCION.get(pais, ""),
                "portal": FRONTEND_URL,
                "api_url": API_URL,
                "nobaci": nobaci_export_df.to_dict(orient="records"),
                "hallazgos": hallazgos_export_df.to_dict(orient="records"),
                "ultimo_analisis_documento": st.session_state.get("ultimo_analisis_doc"),
            },
            ensure_ascii=False,
            indent=2,
            default=str,
        )
        st.download_button(
            label="Descargar Expediente JSON (.json)",
            data=expediente_json.encode("utf-8"),
            file_name=f"Expediente_{entidad_cod}_BASA_V15.json",
            mime="application/json",
        )
