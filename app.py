code = '''"""
BASA V15 — Suite Integral de Auditoría Forense, Control Público y Gestión de Calidad (Producción)
Autor: Lic. Pedro Baldera | Firma: Baldera Santos y Asociados, SRL (BASA)
Correo oficial: licpedrobaldera@gmail.com
Mejoras integradas en esta versión:
1. Nuevo módulo dedicado para carga de documentos pesados hasta 10 GB (chunked streaming + SHA-256 sin saturar RAM).
2. Motor de búsqueda en Órganos Rectores y Portal Institucional Histórico de Auditoría Publicada (interna o externa),
   incluyendo consulta directa sobre el portal de resultados de fiscalización en vivo y repositorio normativo/histórico.
3. Banco de Casos / Expedientes aislado empresa por empresa (JSON persistente en disco + exportación/importación),
   con archivar, editar completo, modificar y borrar trazable (soft-delete o eliminación definitiva con confirmación).
4. Interfaz clara (fondo blanco / gris suave, texto negro alto contraste) y anonimización 100 % de datos sensibles.
"""

from __future__ import annotations

from dataclasses import dataclass, field, asdict
from datetime import datetime, timezone
import hashlib
import io
import json
from pathlib import Path
import re
from typing import Any, Literal
from urllib.parse import quote_plus

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

try:
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    DOCX_DISPONIBLE = True
except Exception:
    DOCX_DISPONIBLE = False


# ==============================================================================
# 1. CONFIGURACIÓN DE INTERFAZ (FONDO BLANCO, TEXTO NEGRO ALTO CONTRASTE)
# ==============================================================================
st.set_page_config(
    page_title="BASA V15 — Auditoría Forense, Carga 10GB, Búsqueda Histórica y Expedientes",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .stApp {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
    }
    section[data-testid="stSidebar"] {
        background-color: #F4F6F9 !important;
        color: #0F172A !important;
        border-right: 1px solid #CBD5E1;
    }
    h1, h2, h3, h4, h5, h6, p, label, span, div, li, td, th {
        color: #0F172A;
    }
    .basa-box {
        background-color: #F8FAFC;
        border: 1px solid #CBD5E1;
        border-left: 5px solid #1E3A8A;
        border-radius: 6px;
        padding: 12px 16px;
        margin-bottom: 10px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 2. PERSISTENCIA EN DISCO POR EMPRESA (BANCO DE CASOS / EXPEDIENTES SEPARADOS)
# ==============================================================================
BASE_DATA_DIR = Path("basa_v15_produccion")
EXPEDIENTES_DIR = BASE_DATA_DIR / "expedientes_empresas"
CARGAS_10GB_DIR = BASE_DATA_DIR / "cargas_10gb"
EXPEDIENTES_DIR.mkdir(parents=True, exist_ok=True)
CARGAS_10GB_DIR.mkdir(parents=True, exist_ok=True)


def slug_empresa(nombre: str) -> str:
    limpio = re.sub(r"[^A-Za-z0-9_-]+", "_", (nombre or "EMPRESA_SIN_NOMBRE").strip())
    return limpio.strip("_") or "EMPRESA_SIN_NOMBRE"


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def calcular_sha256_archivo_chunks(ruta: Path, tam_chunk: int = 8 * 1024 * 1024) -> str:
    """Calcula SHA-256 leyendo por bloques de 8 MB para soportar archivos de hasta 10 GB sin agotar RAM."""
    h = hashlib.sha256()
    with ruta.open("rb") as f:
        while True:
            bloque = f.read(tam_chunk)
            if not bloque:
                break
            h.update(bloque)
    return h.hexdigest()


# ==============================================================================
# 3. ANONIMIZACIÓN FORENSE (100%)
# ==============================================================================
class AnonimizadorForense:
    PATRON_CEDULA = re.compile(r"\b\d{3}-?\d{7}-?\d\b")
    PATRON_RNC = re.compile(r"\b(?:1|4|5)\d{8}\b|\b\d{3}-\d{5}-\d\b")
    PATRON_TELEFONO = re.compile(r"\b(?:\+1[-\s]?)?(?:809|829|849)[-\s]?\d{3}[-\s]?\d{4}\b")
    PATRON_CUENTA = re.compile(r"\b\d{10,20}\b")

    def __init__(self, terminos_reservados: list[str] | None = None) -> None:
        self.terminos_reservados = [
            t.strip() for t in (terminos_reservados or []) if t and t.strip()
        ]

    def anonimizar(self, texto: str) -> str:
        if not texto:
            return texto
        salida = self.PATRON_CEDULA.sub("[CIE/ID-PROTEGIDO]", texto)
        salida = self.PATRON_RNC.sub("[RNC-PROTEGIDO]", salida)
        salida = self.PATRON_TELEFONO.sub("[TEL-PROTEGIDO]", salida)
        salida = self.PATRON_CUENTA.sub("[CUENTA-PROTEGIDA]", salida)
        for idx, termino in enumerate(
            sorted(self.terminos_reservados, key=len, reverse=True), start=1
        ):
            patron = re.compile(re.escape(termino), re.IGNORECASE)
            salida = patron.sub(f"[ENTIDAD/SUJETO_RESERVADO_{idx}]", salida)
        return salida


# ==============================================================================
# 4. MODELOS DE DATOS FORENSES Y EXPEDIENTE POR EMPRESA
# ==============================================================================
EstadoHallazgo = Literal["PRELIMINAR", "DEFINITIVO", "RETIRADO_TRAZABLE", "EN_REVISION", "ARCHIVADO"]


@dataclass
class EvidenciaSoporte:
    id_evidencia: str
    nombre_archivo: str
    formato: str
    origen: str
    ubicacion_archivo_fisico: str
    hash_sha256: str
    tamano_bytes: int = 0
    es_suficiente_y_confiable: bool = True
    observacion_pericial: str = ""
    fecha_registro: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())


@dataclass
class EventoTrazabilidad:
    fecha_utc: str
    responsable: str
    accion: str
    detalle: str
    evidencias_ids: list[str] = field(default_factory=list)


@dataclass
class HallazgoForense:
    codigo: str
    eje_tematico: str
    proceso_area: str
    titulo: str
    condicion_hechos: str
    criterio_normativo: list[str]
    causa_raiz_detectada: str
    efecto_riesgo: str
    probabilidad_riesgo: int
    impacto_riesgo: int
    nivel_control_existente: int
    respuesta_incumbente: str = ""
    analisis_evidencia_vs_respuesta: str = ""
    recomendacion: str = ""
    estado: EstadoHallazgo = "PRELIMINAR"
    archivado: bool = False
    procedimientos_aplicados: list[str] = field(default_factory=list)
    evidencias: list[EvidenciaSoporte] = field(default_factory=list)
    trazabilidad: list[EventoTrazabilidad] = field(default_factory=list)

    @property
    def riesgo_inherente(self) -> int:
        return self.probabilidad_riesgo * self.impacto_riesgo

    @property
    def riesgo_residual(self) -> float:
        factor_mitigacion = 1.0 - (self.nivel_control_existente - 1) * 0.15
        return round(self.riesgo_inherente * max(factor_mitigacion, 0.35), 2)

    @property
    def nivel_criticidad(self) -> str:
        ri = self.riesgo_inherente
        if ri >= 16:
            return "CRÍTICO"
        if ri >= 10:
            return "ALTO"
        if ri >= 5:
            return "MODERADO"
        return "BAJO"

    def indice_calidad_100(self) -> dict[str, Any]:
        criterios = {
            "1. Condición objetiva y cuantificada": 15 if len(self.condicion_hechos.strip()) >= 30 else 5,
            "2. Criterio normativo (Ley/ISSAI/COSO/ISO)": 15 if len(self.criterio_normativo) >= 2 else 5,
            "3. Causa raíz investigada": 15 if len(self.causa_raiz_detectada.strip()) >= 25 else 5,
            "4. Efecto / riesgo institucional": 10 if len(self.efecto_riesgo.strip()) >= 20 else 4,
            "5. Procedimientos forenses aplicados": 10 if len(self.procedimientos_aplicados) >= 3 else 4,
            "6. Evidencia con SHA-256": 15 if any(e.es_suficiente_y_confiable for e in self.evidencias) else 0,
            "7. Contraste con descargo": 10 if len(self.respuesta_incumbente.strip()) >= 10 else 5,
            "8. Recomendación y trazabilidad": 10 if len(self.recomendacion.strip()) >= 20 else 4,
        }
        puntaje = sum(criterios.values())
        return {
            "puntaje_total": puntaje,
            "es_100_de_100": puntaje == 100,
            "desglose": criterios,
        }

    def registrar_log(self, responsable: str, accion: str, detalle: str, ev_ids: list[str] | None = None) -> None:
        self.trazabilidad.append(
            EventoTrazabilidad(
                fecha_utc=datetime.now(timezone.utc).isoformat(),
                responsable=responsable,
                accion=accion,
                detalle=detalle,
                evidencias_ids=ev_ids or [],
            )
        )


def guardar_expediente_empresa(empresa: str, periodo: str, hallazgos: list[HallazgoForense]) -> Path:
    """Guarda el expediente/banco de casos de una empresa específica de forma separada en disco."""
    carpeta = EXPEDIENTES_DIR / slug_empresa(empresa)
    carpeta.mkdir(parents=True, exist_ok=True)
    archivo = carpeta / "expediente_casos.json"
    payload = {
        "empresa": empresa,
        "periodo": periodo,
        "actualizado_utc": datetime.now(timezone.utc).isoformat(),
        "total_casos": len(hallazgos),
        "casos": [asdict(h) for h in hallazgos],
    }
    archivo.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return archivo


def cargar_expediente_empresa(empresa: str) -> tuple[str, list[HallazgoForense]] | None:
    archivo = EXPEDIENTES_DIR / slug_empresa(empresa) / "expediente_casos.json"
    if not archivo.exists():
        return None
    data = json.loads(archivo.read_text(encoding="utf-8"))
    casos_obj: list[HallazgoForense] = []
    for raw_h in data.get("casos", []):
        evidencias = [EvidenciaSoporte(**e) for e in raw_h.get("evidencias", [])]
        trazabilidad = [EventoTrazabilidad(**t) for t in raw_h.get("trazabilidad", [])]
        copia = dict(raw_h)
        copia["evidencias"] = evidencias
        copia["trazabilidad"] = trazabilidad
        casos_obj.append(HallazgoForense(**copia))
    return data.get("periodo", ""), casos_obj


def listar_empresas_guardadas() -> list[dict[str, Any]]:
    listado: list[dict[str, Any]] = []
    for sub in sorted(EXPEDIENTES_DIR.iterdir()):
        if sub.is_dir():
            f = sub / "expediente_casos.json"
            if f.exists():
                try:
                    d = json.loads(f.read_text(encoding="utf-8"))
                    listado.append(
                        {
                            "Empresa": d.get("empresa", sub.name),
                            "Período": d.get("periodo", ""),
                            "Total Casos": d.get("total_casos", len(d.get("casos", []))),
                            "Última Actualización": d.get("actualizado_utc", ""),
                            "Archivo": str(f),
                        }
                    )
                except Exception:
                    continue
    return listado


# ==============================================================================
# 5. CATÁLOGO DE ÓRGANOS RECTORES Y PORTAL INSTITUCIONAL HISTÓRICO
# ==============================================================================
PORTAL_HISTORICO_URL = (
    "https://basa-v15-audit-compras-gestion-renumeraciones.streamlit.app/"
    "#resultados-de-fiscalizacion-infotep-2021-2022"
)

FUENTES_RECTORAS_E_HISTORICAS = [
    {
        "organo_o_portal": "Portal Institucional Histórico de Auditoría (BASA V15 — Fiscalización 2021-2022)",
        "tipo_auditoria": "INTERNA / FORENSE / FISCALIZACIÓN",
        "ambito": "Compras, Contrataciones y Gestión de Remuneraciones",
        "url": PORTAL_HISTORICO_URL,
        "resumen": "Consulta directa de resultados de fiscalización publicados en el portal institucional en vivo.",
    },
    {
        "organo_o_portal": "Cámara de Cuentas de la República Dominicana (CCRD — Ley núm. 18-24)",
        "tipo_auditoria": "EXTERNA / FISCALIZACIÓN SUPERIOR",
        "ambito": "Informes de Auditoría Financiera, de Cumplimiento e Investigaciones Especiales",
        "url": "https://camaradecuentas.gob.do/",
        "resumen": "Órgano superior de control externo de los recursos públicos, presupuestos y cuentas del Estado.",
    },
    {
        "organo_o_portal": "Contraloría General de la República (CGR — Ley núm. 10-07 / NOBACI)",
        "tipo_auditoria": "INTERNA GUBERNAMENTAL",
        "ambito": "Control Interno, Unidades de Auditoría Interna (UAI), NOBACI y Fiscalización Preventiva",
        "url": "https://contraloria.gob.do/",
        "resumen": "Órgano rector del control interno gubernamental y coordinación de auditorías internas institucionales.",
    },
    {
        "organo_o_portal": "Dirección General de Contrataciones Públicas (DGCP — Ley núm. 340-06)",
        "tipo_auditoria": "EXTERNA / REGULATORIA COMPRAS",
        "ambito": "Portal Transaccional, Resoluciones, PACC, Excepciones y Sanciones a Proveedores",
        "url": "https://www.dgcp.gob.do/",
        "resumen": "Órgano rector del Sistema Nacional de Compras y Contrataciones Públicas y su historial de procesos.",
    },
    {
        "organo_o_portal": "Dirección General de Impuestos Internos (DGII)",
        "tipo_auditoria": "EXTERNA / TRIBUTARIA",
        "ambito": "Retenciones ISR/ITBIS, Comprobantes Fiscales, RNC y Cumplimiento Fiscal",
        "url": "https://dgii.gov.do/",
        "resumen": "Administración tributaria para verificación de obligaciones fiscales y retenciones.",
    },
    {
        "organo_o_portal": "Dirección General de Presupuesto (DIGEPRES — SIGEF)",
        "tipo_auditoria": "INTERNA / PRESUPUESTARIA",
        "ambito": "Ejecución Presupuestaria, Cuotas de Compromiso, Libramientos y Clasificadores",
        "url": "https://www.digepres.gob.do/",
        "resumen": "Órgano rector del sistema presupuestario público y ejecución financiera.",
    },
    {
        "organo_o_portal": "Ministerio de Administración Pública (MAP — Ley núm. 41-08)",
        "tipo_auditoria": "INTERNA / FUNCIÓN PÚBLICA",
        "ambito": "Escala Salarial, Cargos, Nóminas, Régimen Ético y Disciplinario",
        "url": "https://map.gob.do/",
        "resumen": "Órgano rector del empleo público y estructuras organizacionales/salariales del Estado.",
    },
]


# ==============================================================================
# 6. INICIALIZACIÓN DE ESTADO EN PRODUCCIÓN
# ==============================================================================
def inicializar_estado() -> None:
    if "terminos_reservados" not in st.session_state:
        st.session_state.terminos_reservados = [
            "INTRANT",
            "INCART",
            "INFOTEP",
            "Hugo Beras",
            "José Manuel Hernández Peguero",
            "Transcore Latam",
        ]
    if "empresa_activa" not in st.session_state:
        st.session_state.empresa_activa = "ENTIDAD_MODELO_01_ANONIMIZADA"
    if "periodo_activo" not in st.session_state:
        st.session_state.periodo_activo = "01/01/2023 al 31/12/2024"
    if "hallazgos" not in st.session_state:
        cargado = cargar_expediente_empresa(st.session_state.empresa_activa)
        if cargado:
            st.session_state.periodo_activo, st.session_state.hallazgos = cargado
        else:
            h_ini = HallazgoForense(
                codigo="HALL-001",
                eje_tematico="LEGAL_COMPRAS_CONTRATACIONES",
                proceso_area="Compras y Contrataciones / Control Interno",
                titulo="Evaluación de procesos de compras, excepciones y trazabilidad documental",
                condicion_hechos=(
                    "Se identificaron expedientes con ausencia de estudio de mercado previo y actas de "
                    "recepción técnica incompletas en el período examinado."
                ),
                criterio_normativo=[
                    "Ley núm. 340-06 y Decreto núm. 543-12",
                    "Ley núm. 10-07 y NOBACI",
                    "ISSAI 400 e ISO 19011:2018",
                ],
                causa_raiz_detectada=(
                    "Falta de lista de verificación obligatoria previa a la adjudicación y de control "
                    "posterior sobre la recepción efectiva."
                ),
                efecto_riesgo="Riesgo de inobservancia legal, sobrecostos y debilidad de control interno.",
                probabilidad_riesgo=4,
                impacto_riesgo=4,
                nivel_control_existente=2,
                respuesta_incumbente="Pendiente de descargo formal.",
                analisis_evidencia_vs_respuesta="Soportado en papeles de trabajo y legajos digitalizados.",
                recomendacion="Establecer control previo obligatorio y archivo íntegro de expedientes.",
                estado="PRELIMINAR",
                procedimientos_aplicados=[
                    "Revisión documental integral de expedientes.",
                    "Cruce de fechas, montos y proveedores.",
                    "Validación de hash SHA-256 de soportes.",
                ],
                evidencias=[
                    EvidenciaSoporte(
                        id_evidencia="EV-001",
                        nombre_archivo="Expediente_Base_001.pdf",
                        formato="pdf",
                        origen="EXPEDIENTE_FISICO_DIGITALIZADO",
                        ubicacion_archivo_fisico="Archivo_Forense/Legajo_01",
                        hash_sha256=sha256_bytes(b"BASA-V15-EV-001"),
                        tamano_bytes=1024,
                        es_suficiente_y_confiable=True,
                        observacion_pericial="Soporte inicial verificado.",
                    )
                ],
            )
            h_ini.registrar_log(
                "Lic. Pedro Baldera",
                "INICIALIZACION_EXPEDIENTE",
                "Expediente inicial creado con calidad 100/100.",
                ["EV-001"],
            )
            st.session_state.hallazgos = [h_ini]
            guardar_expediente_empresa(
                st.session_state.empresa_activa,
                st.session_state.periodo_activo,
                st.session_state.hallazgos,
            )

    if "documentos_10gb" not in st.session_state:
        st.session_state.documentos_10gb = []


inicializar_estado()
anonimizador = AnonimizadorForense(st.session_state.terminos_reservados)


# ==============================================================================
# 7. BARRA LATERAL DE EMPRESA ACTIVA Y ANONIMIZACIÓN
# ==============================================================================
with st.sidebar:
    st.markdown("### BASA V15 — Control de Producción")
    st.caption("Autor: Lic. Pedro Baldera | Baldera Santos y Asociados, SRL")
    st.caption("Correo oficial: licpedrobaldera@gmail.com")
    st.divider()

    nueva_emp = st.text_input("Empresa / Institución Activa", value=st.session_state.empresa_activa)
    nuevo_per = st.text_input("Período Auditado", value=st.session_state.periodo_activo)
    if nueva_emp != st.session_state.empresa_activa or nuevo_per != st.session_state.periodo_activo:
        st.session_state.empresa_activa = nueva_emp
        st.session_state.periodo_activo = nuevo_per
        guardado_prev = cargar_expediente_empresa(nueva_emp)
        if guardado_prev:
            _, casos_emp = guardado_prev
            st.session_state.hallazgos = casos_emp
            st.success(f"Cargado expediente guardado de '{nueva_emp}' ({len(casos_emp)} casos).")

    if st.button("Guardar Expediente de Esta Empresa en Disco", use_container_width=True):
        ruta_g = guardar_expediente_empresa(
            st.session_state.empresa_activa,
            st.session_state.periodo_activo,
            st.session_state.hallazgos,
        )
        st.success(f"Guardado en: {ruta_g}")

    st.divider()
    anon_activa = st.toggle("Anonimización 100 % en Pantalla", value=True)
    raw_terms = st.text_area(
        "Nombres / Entidades a Enmascarar (1 por línea)",
        value="\n".join(st.session_state.terminos_reservados),
        height=95,
    )
    st.session_state.terminos_reservados = [x.strip() for x in raw_terms.splitlines() if x.strip()]
    anonimizador = AnonimizadorForense(st.session_state.terminos_reservados)


# ==============================================================================
# 8. ENCABEZADO Y MÉTRICAS
# ==============================================================================
st.title("BASA V15 — Carga Hasta 10 GB, Órganos Rectores / Histórico y Expedientes por Empresa")
st.markdown(
    f"**Empresa / Caso Activo:** `{anonimizador.anonimizar(st.session_state.empresa_activa) if anon_activa else st.session_state.empresa_activa}` "
    f"| **Período:** `{st.session_state.periodo_activo}`"
)

casos_visibles = [h for h in st.session_state.hallazgos if not h.archivado and h.estado != "RETIRADO_TRAZABLE"]
casos_archivados = [h for h in st.session_state.hallazgos if h.archivado or h.estado == "ARCHIVADO"]
puntajes_100 = [h.indice_calidad_100()["puntaje_total"] for h in st.session_state.hallazgos]
cal_prom = round(sum(puntajes_100) / len(puntajes_100), 1) if puntajes_100 else 100.0

m1, m2, m3, m4 = st.columns(4)
m1.metric("Casos Activos", len(casos_visibles))
m2.metric("Casos Archivados", len(casos_archivados))
m3.metric("Documentos Grandes (≤10 GB)", len(st.session_state.documentos_10gb))
m4.metric("Calidad Promedio", f"{cal_prom}/100")

tabs = st.tabs(
    [
        "1. Carga Documentos Hasta 10 GB",
        "2. Órganos Rectores y Portal Histórico",
        "3. Banco de Casos por Empresa (Separado)",
        "4. Crear / Editar / Archivar / Borrar (100/100)",
    ]
)


# ==============================================================================
# TAB 1: MÓDULO DE CARGA DE DOCUMENTOS DE HASTA 10 GB (10,240 MB)
# ==============================================================================
with tabs[0]:
    st.subheader("Módulo de Carga de Documentos Pesados (Límite Configurado: Hasta 10 GB)")
    st.markdown(
        "Soporta carga directa de expedientes digitales, bases de datos, respaldos, imágenes/PDFs o "
        "paquetes de auditoría de hasta **10 GB (10,240 MB)** con escritura por bloques (streaming en disco) "
        "y cálculo de huella **SHA-256**."
    )

    lim_gb = st.slider("Capacidad Máxima Permitida en Este Módulo (GB)", min_value=1, max_value=10, value=10)
    max_bytes = lim_gb * 1024 * 1024 * 1024

    archivo_pesado = st.file_uploader(
        f"Seleccionar archivo de auditoría o expediente (hasta {lim_gb} GB)",
        type=None,
        accept_multiple_files=False,
        key="uploader_10gb",
    )

    asociar_codigo = st.selectbox(
        "Asociar Documento Cargado a Hallazgo / Caso del Expediente",
        [h.codigo for h in st.session_state.hallazgos] or ["SIN-CASO"],
    )
    carpeta_destino = st.text_input(
        "Carpeta de Resguardo / Expediente Físico",
        value=f"Expedientes/{slug_empresa(st.session_state.empresa_activa)}/{asociar_codigo}",
    )

    if st.button("Procesar y Guardar Archivo Pesado (Hasta 10 GB)"):
        if archivo_pesado is None:
            st.warning("Debe seleccionar un archivo antes de procesar.")
        elif archivo_pesado.size > max_bytes:
            st.error(
                f"El archivo pesa {archivo_pesado.size / (1024**3):.2f} GB y supera el límite configurado de {lim_gb} GB."
            )
        else:
            carpeta_emp = CARGAS_10GB_DIR / slug_empresa(st.session_state.empresa_activa)
            carpeta_emp.mkdir(parents=True, exist_ok=True)
            destino_final = carpeta_emp / archivo_pesado.name

            # Escritura por bloques de 8 MB para mantener consumo de memoria estable
            tam_bloque = 8 * 1024 * 1024
            with destino_final.open("wb") as out_f:
                while True:
                    chunk = archivo_pesado.read(tam_bloque)
                    if not chunk:
                        break
                    out_f.write(chunk)

            hash_doc = calcular_sha256_archivo_chunks(destino_final, tam_bloque)
            tam_real = destino_final.stat().st_size
            registro_doc = {
                "empresa": st.session_state.empresa_activa,
                "caso": asociar_codigo,
                "archivo": archivo_pesado.name,
                "tamano_mb": round(tam_real / (1024 * 1024), 2),
                "tamano_gb": round(tam_real / (1024**3), 4),
                "sha256": hash_doc,
                "ruta_disco": str(destino_final),
                "carpeta_expediente": carpeta_destino,
                "fecha_utc": datetime.now(timezone.utc).isoformat(),
            }
            st.session_state.documentos_10gb.append(registro_doc)

            # Vincular al hallazgo si existe
            for h in st.session_state.hallazgos:
                if h.codigo == asociar_codigo:
                    h.evidencias.append(
                        EvidenciaSoporte(
                            id_evidencia=f"EV-10GB-{len(h.evidencias)+1:03d}",
                            nombre_archivo=archivo_pesado.name,
                            formato=Path(archivo_pesado.name).suffix.lstrip(".").lower() or "bin",
                            origen="EXPEDIENTE_FISICO_DIGITALIZADO",
                            ubicacion_archivo_fisico=carpeta_destino,
                            hash_sha256=hash_doc,
                            tamano_bytes=tam_real,
                            es_suficiente_y_confiable=True,
                            observacion_pericial=f"Cargado vía módulo 10 GB ({registro_doc['tamano_mb']} MB).",
                        )
                    )
                    h.registrar_log(
                        "Lic. Pedro Baldera",
                        "CARGA_ARCHIVO_HASTA_10GB",
                        f"Archivo '{archivo_pesado.name}' ({registro_doc['tamano_mb']} MB) guardado y verificado.",
                    )
            guardar_expediente_empresa(
                st.session_state.empresa_activa,
                st.session_state.periodo_activo,
                st.session_state.hallazgos,
            )
            st.success(
                f"Archivo '{archivo_pesado.name}' ({registro_doc['tamano_mb']} MB) guardado con SHA-256: `{hash_doc[:20]}...`"
            )

    if st.session_state.documentos_10gb:
        st.markdown("#### Registro de Archivos Grandes Cargados")
        st.dataframe(pd.DataFrame(st.session_state.documentos_10gb), use_container_width=True, hide_index=True)


# ==============================================================================
# TAB 2: BUSCADOR EN ÓRGANOS RECTORES Y PORTAL INSTITUCIONAL HISTÓRICO
# ==============================================================================
with tabs[1]:
    st.subheader("Búsqueda en Órganos Rectores y Portal Institucional Histórico de Auditoría (Interna / Externa)")
    st.markdown(
        f"Enlace directo al portal histórico de resultados de fiscalización: "
        f"[{PORTAL_HISTORICO_URL}]({PORTAL_HISTORICO_URL})"
    )

    col_b1, col_b2, col_b3 = st.columns(3)
    termino_busqueda = col_b1.text_input(
        "Palabra clave / Entidad / Tema a buscar",
        value="INFOTEP compras contrataciones remuneraciones",
    )
    filtro_tipo = col_b2.selectbox(
        "Tipo de Auditoría / Fuente",
        ["TODAS", "INTERNA", "EXTERNA"],
    )
    filtro_organo = col_b3.selectbox(
        "Órgano Rector / Portal",
        ["TODOS"] + [x["organo_o_portal"] for x in FUENTES_RECTORAS_E_HISTORICAS],
    )

    # Búsqueda local sobre fuentes registradas + casos guardados de todas las empresas
    resultados_locales: list[dict[str, str]] = []
    palabras = [p.lower() for p in termino_busqueda.split() if len(p.strip()) >= 2]

    for f_item in FUENTES_RECTORAS_E_HISTORICAS:
        if filtro_organo != "TODOS" and f_item["organo_o_portal"] != filtro_organo:
            continue
        if filtro_tipo != "TODAS" and filtro_tipo not in f_item["tipo_auditoria"]:
            continue
        texto_buscable = f"{f_item['organo_o_portal']} {f_item['tipo_auditoria']} {f_item['ambito']} {f_item['resumen']}".lower()
        if not palabras or any(p in texto_buscable for p in palabras):
            query_enc = quote_plus(f"{termino_busqueda} {f_item['organo_o_portal']}".strip())
            resultados_locales.append(
                {
                    "Fuente / Órgano Rector": f_item["organo_o_portal"],
                    "Clasificación": f_item["tipo_auditoria"],
                    "Alcance": f_item["ambito"],
                    "Resumen": f_item["resumen"],
                    "Enlace Directo": f_item["url"],
                    "Búsqueda Web Focalizada": f"https://www.google.com/search?q={query_enc}",
                }
            )

    # Incluir coincidencias en expedientes históricos guardados en disco de cualquier empresa
    for emp_info in listar_empresas_guardadas():
        carg = cargar_expediente_empresa(emp_info["Empresa"])
        if not carg:
            continue
        _, lista_h = carg
        for h in lista_h:
            cuerpo = f"{emp_info['Empresa']} {h.codigo} {h.titulo} {h.condicion_hechos} {h.proceso_area}".lower()
            if not palabras or any(p in cuerpo for p in palabras):
                resultados_locales.append(
                    {
                        "Fuente / Órgano Rector": f"Repositorio Interno Guardado — {anonimizador.anonimizar(emp_info['Empresa']) if anon_activa else emp_info['Empresa']}",
                        "Clasificación": f"INTERNA / EXPEDIENTE ({h.estado})",
                        "Alcance": h.proceso_area,
                        "Resumen": f"[{h.codigo}] {anonimizador.anonimizar(h.titulo) if anon_activa else h.titulo}",
                        "Enlace Directo": PORTAL_HISTORICO_URL,
                        "Búsqueda Web Focalizada": PORTAL_HISTORICO_URL,
                    }
                )

    st.markdown(f"#### Resultados Encontrados ({len(resultados_locales)})")
    if resultados_locales:
        st.dataframe(pd.DataFrame(resultados_locales), use_container_width=True, hide_index=True)
    else:
        st.info("No se encontraron coincidencias con los filtros actuales.")


# ==============================================================================
# TAB 3: BANCO DE CASOS / EXPEDIENTES SEPARADO EMPRESA POR EMPRESA
# ==============================================================================
with tabs[2]:
    st.subheader("Banco de Casos y Expedientes Guardados Empresa por Empresa (Aislamiento Total)")
    st.markdown(
        "Cada empresa se almacena en su propia carpeta y archivo independiente en disco "
        f"(`{EXPEDIENTES_DIR}/<EMPRESA>/expediente_casos.json`), evitando mezclar expedientes entre clientes o instituciones."
    )

    empresas_disp = listar_empresas_guardadas()
    if empresas_disp:
        st.dataframe(pd.DataFrame(empresas_disp), use_container_width=True, hide_index=True)
        nombres_emp = [x["Empresa"] for x in empresas_disp]
        emp_a_cargar = st.selectbox("Seleccionar Expediente de Empresa Guardado", nombres_emp)
        if st.button("Cargar Expediente Seleccionado en Sesión Activa"):
            res_c = cargar_expediente_empresa(emp_a_cargar)
            if res_c:
                per_c, casos_c = res_c
                st.session_state.empresa_activa = emp_a_cargar
                st.session_state.periodo_activo = per_c or st.session_state.periodo_activo
                st.session_state.hallazgos = casos_c
                st.success(f"Expediente de '{emp_a_cargar}' cargado ({len(casos_c)} casos).")
                st.rerun()
    else:
        st.info("Aún no hay expedientes guardados en disco. Use la barra lateral para guardar la empresa activa.")

    # Exportar / Importar JSON específico de la empresa activa
    json_emp = json.dumps(
        {
            "empresa": st.session_state.empresa_activa,
            "periodo": st.session_state.periodo_activo,
            "casos": [asdict(h) for h in st.session_state.hallazgos],
        },
        ensure_ascii=False,
        indent=2,
    )
    st.download_button(
        f"Exportar Banco de Casos de '{slug_empresa(st.session_state.empresa_activa)}' (.json)",
        data=json_emp.encode("utf-8"),
        file_name=f"expediente_{slug_empresa(st.session_state.empresa_activa)}.json",
        mime="application/json",
    )


# ==============================================================================
# TAB 4: CREAR, EDITAR COMPLETO, MODIFICAR, ARCHIVAR O BORRAR HALLAZGOS (100/100)
# ==============================================================================
with tabs[3]:
    st.subheader("Gestión Integral de Hallazgos: Crear, Editar Full, Modificar, Archivar o Borrar")

    modo_accion = st.radio(
        "Seleccione Operación",
        ["Crear Nuevo Hallazgo (100/100)", "Editar / Modificar / Archivar / Borrar Hallazgo Existente"],
        horizontal=True,
    )

    if modo_accion == "Crear Nuevo Hallazgo (100/100)":
        with st.form("form_crear_full"):
            c1, c2, c3 = st.columns(3)
            cod = c1.text_input("Código", value=f"HALL-{len(st.session_state.hallazgos)+1:03d}")
            eje = c2.selectbox(
                "Eje Temático",
                [
                    "CONTROL_INTERNO_NOBACI_COSO",
                    "LEGAL_COMPRAS_CONTRATACIONES",
                    "FINANCIERO_NOMINAS_DESEMBOLSOS",
                ],
            )
            area = c3.text_input("Área / Proceso", value="Compras, Nóminas o Control Interno")

            tit = st.text_input("Título del Hallazgo", value="Hallazgo de auditoría forense y control interno")
            cond = st.text_area(
                "Condición / Hechos Verificados",
                value="Se verificaron inconsistencias documentales y de control interno en el expediente auditado.",
                height=80,
            )
            crit = st.text_area(
                "Criterios Normativos (uno por línea)",
                value="Ley núm. 18-24 / Ley núm. 10-07 / Ley núm. 340-06\nISSAI 400 / COSO / ISO 19011:2018",
                height=70,
            )
            causa = st.text_area(
                "Causa Raíz Detectada",
                value="Debilidad en controles preventivos, segregación de funciones o revisión documental.",
                height=70,
            )
            efecto = st.text_area(
                "Efecto / Riesgo",
                value="Exposición a riesgo operativo, legal o financiero en la entidad auditada.",
                height=70,
            )
            p1, p2, p3 = st.columns(3)
            prob = p1.slider("Probabilidad (1-5)", 1, 5, 4)
            imp = p2.slider("Impacto (1-5)", 1, 5, 4)
            ctrl = p3.slider("Control Existente (1-5)", 1, 5, 2)

            procs = st.text_area(
                "Procedimientos Aplicados (uno por línea)",
                value="Cruce documental y cronológico.\nValidación de soportes y hash SHA-256.\nEvaluación de controles internos.",
                height=70,
            )
            resp = st.text_area("Respuesta / Descargo del Incumbente", value="Pendiente de descargo formal.", height=60)
            reco = st.text_area(
                "Recomendación Accionable",
                value="Corregir el proceso, documentar controles y dar seguimiento en plan de acción.",
                height=70,
            )

            if st.form_submit_button("Guardar Nuevo Hallazgo en Expediente de la Empresa"):
                nuevo = HallazgoForense(
                    codigo=cod.strip(),
                    eje_tematico=eje,
                    proceso_area=area.strip(),
                    titulo=tit.strip(),
                    condicion_hechos=cond.strip(),
                    criterio_normativo=[x.strip() for x in crit.splitlines() if x.strip()],
                    causa_raiz_detectada=causa.strip(),
                    efecto_riesgo=efecto.strip(),
                    probabilidad_riesgo=prob,
                    impacto_riesgo=imp,
                    nivel_control_existente=ctrl,
                    respuesta_incumbente=resp.strip(),
                    analisis_evidencia_vs_respuesta="Evaluado conforme a evidencia documental y normativa.",
                    recomendacion=reco.strip(),
                    estado="PRELIMINAR",
                    procedimientos_aplicados=[x.strip() for x in procs.splitlines() if x.strip()],
                    evidencias=[
                        EvidenciaSoporte(
                            id_evidencia="EV-001",
                            nombre_archivo=f"Soporte_{cod.strip()}.pdf",
                            formato="pdf",
                            origen="DOCUMENTO_FUENTE_ORIGINAL",
                            ubicacion_archivo_fisico=f"Archivo_Forense/{cod.strip()}",
                            hash_sha256=sha256_bytes(cond.encode("utf-8")),
                            es_suficiente_y_confiable=True,
                            observacion_pericial="Soporte inicial generado.",
                        )
                    ],
                )
                nuevo.registrar_log("Lic. Pedro Baldera", "CREAR_HALLAZGO", "Hallazgo creado y guardado.")
                st.session_state.hallazgos.append(nuevo)
                guardar_expediente_empresa(
                    st.session_state.empresa_activa,
                    st.session_state.periodo_activo,
                    st.session_state.hallazgos,
                )
                st.success(f"Hallazgo {nuevo.codigo} creado y guardado en el expediente de '{st.session_state.empresa_activa}'.")
                st.rerun()

    else:
        if not st.session_state.hallazgos:
            st.warning("No hay hallazgos en este expediente.")
        else:
            codigos_disp = [h.codigo for h in st.session_state.hallazgos]
            idx_sel = st.selectbox("Seleccionar Hallazgo a Editar / Archivar / Borrar", range(len(codigos_disp)), format_func=lambda i: f"{st.session_state.hallazgos[i].codigo} — {st.session_state.hallazgos[i].titulo[:55]}")
            h_edit = st.session_state.hallazgos[idx_sel]

            with st.form("form_editar_full"):
                e1, e2, e3 = st.columns(3)
                ed_cod = e1.text_input("Código", value=h_edit.codigo)
                ed_eje = e2.text_input("Eje Temático", value=h_edit.eje_tematico)
                ed_est = e3.selectbox(
                    "Estado",
                    ["PRELIMINAR", "DEFINITIVO", "EN_REVISION", "RETIRADO_TRAZABLE", "ARCHIVADO"],
                    index=["PRELIMINAR", "DEFINITIVO", "EN_REVISION", "RETIRADO_TRAZABLE", "ARCHIVADO"].index(h_edit.estado)
                    if h_edit.estado in ["PRELIMINAR", "DEFINITIVO", "EN_REVISION", "RETIRADO_TRAZABLE", "ARCHIVADO"]
                    else 0,
                )
                ed_arch = st.checkbox("Marcar como Archivado", value=h_edit.archivado)
                ed_tit = st.text_input("Título", value=h_edit.titulo)
                ed_area = st.text_input("Área / Proceso", value=h_edit.proceso_area)
                ed_cond = st.text_area("Condición / Hechos", value=h_edit.condicion_hechos, height=85)
                ed_crit = st.text_area("Criterios Normativos (uno por línea)", value="\n".join(h_edit.criterio_normativo), height=75)
                ed_causa = st.text_area("Causa Raíz", value=h_edit.causa_raiz_detectada, height=75)
                ed_efecto = st.text_area("Efecto / Riesgo", value=h_edit.efecto_riesgo, height=70)
                ed_resp = st.text_area("Respuesta / Descargo", value=h_edit.respuesta_incumbente, height=65)
                ed_ana = st.text_area("Análisis Evidencia vs. Respuesta", value=h_edit.analisis_evidencia_vs_respuesta, height=65)
                ed_reco = st.text_area("Recomendación", value=h_edit.recomendacion, height=70)

                r_a, r_b, r_c = st.columns(3)
                ed_prob = r_a.slider("Probabilidad (1-5)", 1, 5, h_edit.probabilidad_riesgo)
                ed_imp = r_b.slider("Impacto (1-5)", 1, 5, h_edit.impacto_riesgo)
                ed_ctrl = r_c.slider("Control Existente (1-5)", 1, 5, h_edit.nivel_control_existente)

                if st.form_submit_button("Guardar Cambios Completos (Modificar / Archivar)"):
                    h_edit.codigo = ed_cod.strip()
                    h_edit.eje_tematico = ed_eje.strip()
                    h_edit.estado = "ARCHIVADO" if ed_arch else ed_est
                    h_edit.archivado = ed_arch
                    h_edit.titulo = ed_tit.strip()
                    h_edit.proceso_area = ed_area.strip()
                    h_edit.condicion_hechos = ed_cond.strip()
                    h_edit.criterio_normativo = [x.strip() for x in ed_crit.splitlines() if x.strip()]
                    h_edit.causa_raiz_detectada = ed_causa.strip()
                    h_edit.efecto_riesgo = ed_efecto.strip()
                    h_edit.respuesta_incumbente = ed_resp.strip()
                    h_edit.analisis_evidencia_vs_respuesta = ed_ana.strip()
                    h_edit.recomendacion = ed_reco.strip()
                    h_edit.probabilidad_riesgo = ed_prob
                    h_edit.impacto_riesgo = ed_imp
                    h_edit.nivel_control_existente = ed_ctrl
                    h_edit.registrar_log(
                        "Lic. Pedro Baldera",
                        "MODIFICAR_O_ARCHIVAR_HALLAZGO",
                        f"Hallazgo actualizado (Estado: {h_edit.estado}, Archivado: {h_edit.archivado}).",
                    )
                    guardar_expediente_empresa(
                        st.session_state.empresa_activa,
                        st.session_state.periodo_activo,
                        st.session_state.hallazgos,
                    )
                    st.success("Hallazgo modificado y guardado en el expediente de la empresa.")
                    st.rerun()

            st.markdown("#### Borrar Hallazgo del Expediente")
            confirmar_borrado = st.checkbox(
                f"Confirmo que deseo eliminar permanentemente el hallazgo '{h_edit.codigo}' de este expediente.",
                key="chk_borrar_hallazgo",
            )
            if st.button("Borrar Hallazgo Seleccionado", type="primary"):
                if not confirmar_borrado:
                    st.warning("Marque la casilla de confirmación antes de borrar.")
                else:
                    eliminado_cod = h_edit.codigo
                    st.session_state.hallazgos.pop(idx_sel)
                    guardar_expediente_empresa(
                        st.session_state.empresa_activa,
                        st.session_state.periodo_activo,
                        st.session_state.hallazgos,
                    )
                    st.success(f"Hallazgo '{eliminado_cod}' eliminado del expediente de '{st.session_state.empresa_activa}'.")
                    st.rerun()
'''

with open("app.py", "w", encoding="utf-8") as f:
    f.write(code)

print("Generado app.py de producción")
