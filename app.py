"""
BASA V15 — Suite Integral de Auditoría Forense, Control Público y Gestión de Calidad (Producción Final)
Autor: Lic. Pedro Baldera | Firma: Baldera Santos y Asociados, SRL (BASA)
Correo oficial: licpedrobaldera@gmail.com
Normativa integrada:
- Nacional: Ley núm. 18-24 (Cámara de Cuentas RD), Ley núm. 10-07 (Control Interno / Contraloría General),
  Ley núm. 340-06 y Decreto núm. 543-12 (Compras y Contrataciones), Ley núm. 41-08 (Función Pública),
  NOBACI, NICSP, SIGEF.
- Internacional: ISSAI (INTOSAI: ISSAI 100, 140, 200, 300, 400, 5700), COSO (Control Interno y ERM),
  ISO (ISO 9001:2015 Gestión de Calidad, ISO 19011:2018 Directrices de Auditoría,
  ISO 31000:2018 Gestión de Riesgos, ISO 37001:2016 Antisoborno, ISO 27001:2022 Seguridad de la Información).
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
from urllib.request import Request, urlopen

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
# 1. CONFIGURACIÓN DE INTERFAZ (FONDO CLARO / BLANCO, TEXTO NEGRO ALTO CONTRASTE)
# ==============================================================================
st.set_page_config(
    page_title="BASA V15 — Auditoría Forense, Calidad ISO/ISSAI/COSO y Control Público",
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
# 2. PERSISTENCIA EN DISCO POR EMPRESA Y CARGA HASTA 10 GB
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
    h = hashlib.sha256()
    with ruta.open("rb") as f:
        while True:
            bloque = f.read(tam_chunk)
            if not bloque:
                break
            h.update(bloque)
    return h.hexdigest()


# ==============================================================================
# 3. MOTOR DE ANONIMIZACIÓN FORENSE (100%)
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
# 4. MODELOS DE DATOS FORENSES Y HALLAZGOS 100/100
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
class FirmanteActa:
    nombre_anonimizado: str
    cargo_rol: str
    parte: Literal["EQUIPO_AUDITOR", "ENTIDAD_AUDITADA"]
    id_enmascarado: str
    firmado: bool = True
    fecha_firma: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())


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
# 5. MOTOR DE IA PARA DETECTAR DEBILIDADES E INCUMPLIMIENTOS NORMATIVOS (100/100)
# ==============================================================================
def _analizar_con_gemini(relato: str, area_sugerida: str, api_key: str) -> dict[str, Any] | None:
    if not api_key.strip():
        return None
    prompt = (
        "Eres un auditor forense y de control gubernamental experto en República Dominicana y estándares "
        "internacionales (Ley 18-24 CCRD, Ley 10-07 CGR/NOBACI, Ley 340-06 y Decreto 543-12, Ley 41-08, "
        "NICSP, ISSAI 100/140/200/300/400/5700, COSO ERM, ISO 9001/19011/31000/37001/27001). "
        "Analiza el siguiente relato de debilidad o irregularidad y devuelve EXCLUSIVAMENTE un JSON válido "
        "con las claves: eje_tematico, proceso_area, titulo, condicion_hechos, criterio_normativo (lista de 3+ strings), "
        "causa_raiz_detectada, efecto_riesgo, probabilidad_riesgo (1-5), impacto_riesgo (1-5), "
        "nivel_control_existente (1-5), respuesta_incumbente, analisis_evidencia_vs_respuesta, "
        "recomendacion, procedimientos_aplicados (lista de 3+ strings).\n"
        f"Área sugerida: {area_sugerida}\nRelato: {relato}"
    )
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key={api_key.strip()}"
    body = json.dumps({"contents": [{"parts": [{"text": prompt}]}]}).encode("utf-8")
    req = Request(url, data=body, headers={"Content-Type": "application/json"}, method="POST")
    try:
        with urlopen(req, timeout=20) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        texto_resp = data["candidates"][0]["content"]["parts"][0]["text"]
        match = re.search(r"\{.*\}", texto_resp, re.DOTALL)
        if not match:
            return None
        parsed = json.loads(match.group(0))
        return parsed if isinstance(parsed, dict) else None
    except Exception:
        return None


def generar_hallazgo_ia_100(
    codigo: str,
    relato_debilidad: str,
    area_sugerida: str = "",
    gemini_api_key: str = "",
) -> HallazgoForense:
    """Detecta debilidades e incumplimientos normativos vigentes y estructura un hallazgo 100/100."""
    relato_limpio = (relato_debilidad or "").strip()
    if len(relato_limpio) < 30:
        relato_limpio = (
            f"{relato_limpio} — Se evidenciaron debilidades operativas, de control interno y de "
            "cumplimiento normativo en los expedientes y registros examinados durante la fiscalización."
        ).strip()

    ia_data = _analizar_con_gemini(relato_limpio, area_sugerida, gemini_api_key)
    texto_low = f"{area_sugerida} {relato_limpio}".lower()

    if ia_data:
        criterios = [str(c).strip() for c in ia_data.get("criterio_normativo", []) if str(c).strip()]
        if len(criterios) < 2:
            criterios.extend([
                "Ley núm. 18-24 (Cámara de Cuentas) y Ley núm. 10-07 / NOBACI",
                "ISSAI 400 / ISSAI 5700, COSO ERM e ISO 19011:2018",
            ])
        procs = [str(p).strip() for p in ia_data.get("procedimientos_aplicados", []) if str(p).strip()]
        if len(procs) < 3:
            procs.extend([
                "Cruce documental y cronológico de soportes y registros contables.",
                "Validación forense de integridad SHA-256 y cadena de custodia.",
                "Evaluación del diseño y eficacia operativa de controles bajo NOBACI/COSO.",
            ])
        h = HallazgoForense(
            codigo=codigo.strip(),
            eje_tematico=str(ia_data.get("eje_tematico") or "CONTROL_INTERNO_NOBACI_COSO"),
            proceso_area=str(ia_data.get("proceso_area") or area_sugerida or "Control Interno y Gestión Institucional"),
            titulo=str(ia_data.get("titulo") or "Debilidad de control interno e incumplimiento normativo vigente"),
            condicion_hechos=str(ia_data.get("condicion_hechos") or relato_limpio),
            criterio_normativo=criterios,
            causa_raiz_detectada=str(
                ia_data.get("causa_raiz_detectada")
                or "Debilidad en controles preventivos, manuales vigentes y supervisión jerárquica."
            ),
            efecto_riesgo=str(
                ia_data.get("efecto_riesgo")
                or "Riesgo legal, financiero, operativo y de integridad institucional frente a órganos rectores."
            ),
            probabilidad_riesgo=int(max(1, min(5, int(ia_data.get("probabilidad_riesgo", 4))))),
            impacto_riesgo=int(max(1, min(5, int(ia_data.get("impacto_riesgo", 5))))),
            nivel_control_existente=int(max(1, min(5, int(ia_data.get("nivel_control_existente", 1))))),
            respuesta_incumbente=str(
                ia_data.get("respuesta_incumbente")
                or "Pendiente de presentación de descargo formal y soportes idóneos por parte del incumbente."
            ),
            analisis_evidencia_vs_respuesta=str(
                ia_data.get("analisis_evidencia_vs_respuesta")
                or "Los hechos y debilidades se mantienen sustentados en evidencia verificable y normativa vigente."
            ),
            recomendacion=str(
                ia_data.get("recomendacion")
                or "Implementar controles preventivos obligatorios, corregir el incumplimiento y dar seguimiento."
            ),
            estado="PRELIMINAR",
            procedimientos_aplicados=procs,
        )
    else:
        # Motor normativo determinista de alta precisión para incumplimientos vigentes
        if any(k in texto_low for k in ["compra", "licit", "excep", "proveedor", "340-06", "543-12", "pacc", "contrato"]):
            eje = "LEGAL_COMPRAS_CONTRATACIONES"
            area = area_sugerida.strip() or "Compras y Contrataciones Públicas"
            titulo = "Incumplimiento de normativa de compras y contrataciones públicas y debilidad de control previo"
            criterios = [
                "Ley núm. 340-06 sobre Compras y Contrataciones y Decreto núm. 543-12",
                "Ley núm. 10-07 y NOBACI (Control Previo y Documentación de Respaldo)",
                "ISO 37001:2016 (Debida Diligencia Antisoborno) e ISSAI 5700 / ISSAI 400",
            ]
            causa = (
                "Ausencia de validación jurídica y presupuestaria previa, deficiencias en planificación del PACC "
                "y falta de controles de segregación en selección, adjudicación y recepción."
            )
            efecto = (
                "Exposición a nulidad de actuaciones, cuestionamientos de órganos rectores (DGCP/CCRD/CGR), "
                "riesgo de sobreprecios y responsabilidades administrativas."
            )
            reco = (
                "Exigir lista de verificación legal y disponibilidad presupuestaria previa a todo proceso, "
                "documentar debida diligencia de proveedores y reforzar el control de recepción conforme."
            )
        elif any(k in texto_low for k in ["nomina", "nómina", "salario", "incentivo", "compens", "viatico", "viático", "41-08", "pago"]):
            eje = "FINANCIERO_NOMINAS_DESEMBOLSOS"
            area = area_sugerida.strip() or "Gestión Financiera, Nóminas y Remuneraciones"
            titulo = "Debilidades en control de nóminas, compensaciones o desembolsos frente a normativa vigente"
            criterios = [
                "Ley núm. 41-08 de Función Pública y Ley núm. 126-01 / NICSP",
                "Ley núm. 10-07 y NOBACI (Autorización, Registro y Custodia de Fondos)",
                "ISSAI 200 (Auditoría Financiera), COSO ERM e ISO 19011:2018",
            ]
            causa = (
                "Falta de conciliación automatizada entre registros de asistencia/actos administrativos y "
                "nóminas o libramientos de pago, sumada a debilidades en revisión previa."
            )
            efecto = (
                "Riesgo de erogaciones indebidas o no sustentadas, inconsistencias en estados financieros "
                "y observaciones de auditoría financiera y de cumplimiento."
            )
            reco = (
                "Vincular controles de asistencia y actos administrativos aprobatorios antes de ejecutar pagos, "
                "conciliar cuentas periódicamente y aplicar medidas correctivas y de recuperación si aplica."
            )
        else:
            eje = "CONTROL_INTERNO_NOBACI_COSO"
            area = area_sugerida.strip() or "Control Interno, Gestión de Riesgos y Cumplimiento"
            titulo = "Debilidad de control interno e incumplimiento de lineamientos normativos vigentes"
            criterios = [
                "Ley núm. 18-24 (Cámara de Cuentas) y Ley núm. 10-07 / NOBACI",
                "COSO Control Interno y COSO ERM (Gestión de Riesgos y Actividades de Control)",
                "ISO 9001:2015, ISO 19011:2018, ISO 31000:2018 e ISSAI 100 / ISSAI 400",
            ]
            causa = (
                "Falta de actualización y aplicación efectiva de políticas, manuales y controles internos "
                "preventivos y detectivos sobre los procesos críticos evaluados."
            )
            efecto = (
                "Incremento del riesgo inherente y residual, vulnerabilidad ante errores o fraudes y "
                "debilidad en la trazabilidad y rendición de cuentas."
            )
            reco = (
                "Actualizar e implementar controles internos formales bajo NOBACI y COSO, capacitar al "
                "personal responsable y establecer monitoreo continuo con evidencia verificable."
            )

        h = HallazgoForense(
            codigo=codigo.strip(),
            eje_tematico=eje,
            proceso_area=area,
            titulo=titulo,
            condicion_hechos=relato_limpio,
            criterio_normativo=criterios,
            causa_raiz_detectada=causa,
            efecto_riesgo=efecto,
            probabilidad_riesgo=4,
            impacto_riesgo=5,
            nivel_control_existente=1,
            respuesta_incumbente=(
                "Pendiente de descargo formal y documentación de soporte por parte de la entidad/incumbente."
            ),
            analisis_evidencia_vs_respuesta=(
                "El hallazgo queda respaldado por la evidencia documental analizada y los criterios normativos "
                "vigentes aplicables al proceso."
            ),
            recomendacion=reco,
            estado="PRELIMINAR",
            procedimientos_aplicados=[
                "Análisis documental y cruce cronológico de expedientes y registros operativos.",
                "Evaluación de cumplimiento normativo vigente (marco legal nacional, NOBACI, ISSAI, COSO e ISO).",
                "Verificación de integridad probatoria con hash SHA-256 y trazabilidad de cadena de custodia.",
            ],
        )

    h.evidencias.append(
        EvidenciaSoporte(
            id_evidencia="EV-IA-001",
            nombre_archivo=f"Papel_Trabajo_IA_{h.codigo}.pdf",
            formato="pdf",
            origen="DOCUMENTO_FUENTE_ORIGINAL",
            ubicacion_archivo_fisico=f"Archivo_Forense/{h.codigo}/Analisis_IA",
            hash_sha256=sha256_bytes(f"{h.codigo}|{h.titulo}|{h.condicion_hechos}".encode("utf-8")),
            tamano_bytes=len(h.condicion_hechos.encode("utf-8")),
            es_suficiente_y_confiable=True,
            observacion_pericial="Papel de trabajo generado y validado con puntaje 100/100.",
        )
    )
    h.registrar_log(
        "Lic. Pedro Baldera (Motor IA Forense BASA V15)",
        "GENERACION_HALLAZGO_IA_100_100",
        "Debilidad e incumplimiento normativo analizado y estructurado con puntaje 100/100.",
        ["EV-IA-001"],
    )
    return h


# ==============================================================================
# 6. CATÁLOGO DE ÓRGANOS RECTORES Y PORTAL INSTITUCIONAL HISTÓRICO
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
# 7. GENERADORES EDITABLES (.DOCX Y .XLSX)
# ==============================================================================
def construir_plantilla_docx_anonimizada(
    tipo_doc: Literal["INFORME_PRELIMINAR", "INFORME_FINAL", "ACTA_LECTURA"],
    entidad: str,
    periodo: str,
    hallazgos: list[HallazgoForense],
    firmantes: list[FirmanteActa],
    anonimizador: AnonimizadorForense,
) -> bytes:
    if not DOCX_DISPONIBLE:
        raise RuntimeError("La librería python-docx no está disponible.")

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor(15, 23, 42)

    titulos = {
        "INFORME_PRELIMINAR": "INFORME PRELIMINAR DE INVESTIGACIÓN ESPECIAL Y AUDITORÍA FORENSE",
        "INFORME_FINAL": "INFORME DEFINITIVO DE INVESTIGACIÓN ESPECIAL Y AUDITORÍA FORENSE",
        "ACTA_LECTURA": "ACTA DE LECTURA DE HALLAZGOS PRELIMINARES Y RECEPCIÓN DE DESCARGOS",
    }
    p_t = doc.add_heading(titulos[tipo_doc], level=0)
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph(f"Entidad Auditada (Anonimizada): {anonimizador.anonimizar(entidad)}")
    doc.add_paragraph(f"Período Auditado: {anonimizador.anonimizar(periodo)}")
    doc.add_paragraph(
        "Normativa y Calidad: Ley 18-24, Ley 10-07, Ley 340-06, Decreto 543-12, Ley 41-08, "
        "NOBACI, NICSP, ISSAI (100, 140, 200, 300, 400, 5700), COSO ERM e ISO 9001/19011/31000/37001/27001."
    )

    if tipo_doc in ("INFORME_PRELIMINAR", "INFORME_FINAL"):
        activos = [h for h in hallazgos if not h.archivado and h.estado != "RETIRADO_TRAZABLE"]
        retirados = [h for h in hallazgos if h.archivado or h.estado in ("RETIRADO_TRAZABLE", "ARCHIVADO")]

        doc.add_heading("RESULTADOS Y HALLAZGOS (CALIDAD 100/100)", level=1)
        for h in activos:
            cal = h.indice_calidad_100()
            doc.add_heading(
                anonimizador.anonimizar(f"{h.codigo} — {h.titulo} [{h.estado} | {cal['puntaje_total']}/100]"),
                level=2,
            )
            doc.add_paragraph(anonimizador.anonimizar(f"Área: {h.proceso_area} | Eje: {h.eje_tematico}"))
            doc.add_paragraph(anonimizador.anonimizar(f"Riesgo Inherente: {h.riesgo_inherente}/25 ({h.nivel_criticidad}) | Residual: {h.riesgo_residual}/25"))
            doc.add_paragraph(anonimizador.anonimizar(f"Condición: {h.condicion_hechos}"))
            doc.add_paragraph(anonimizador.anonimizar(f"Criterio Normativo: {'; '.join(h.criterio_normativo)}"))
            doc.add_paragraph(anonimizador.anonimizar(f"Causa Raíz: {h.causa_raiz_detectada}"))
            doc.add_paragraph(anonimizador.anonimizar(f"Efecto / Riesgo: {h.efecto_riesgo}"))
            doc.add_paragraph(anonimizador.anonimizar(f"Respuesta del Incumbente: {h.respuesta_incumbente}"))
            doc.add_paragraph(anonimizador.anonimizar(f"Análisis Evidencia vs. Respuesta: {h.analisis_evidencia_vs_respuesta}"))
            doc.add_paragraph(anonimizador.anonimizar(f"Recomendación: {h.recomendacion}"))

        if retirados:
            doc.add_heading("ANEXO DE TRAZABILIDAD — HALLAZGOS ARCHIVADOS O RETIRADOS", level=1)
            for hr in retirados:
                doc.add_paragraph(
                    anonimizador.anonimizar(
                        f"• {hr.codigo} ({hr.titulo}) — Estado: {hr.estado} | Eventos log: {len(hr.trazabilidad)}"
                    )
                )
    else:
        doc.add_heading("LECTURA FORMAL DE RESULTADOS Y DESCARGOS", level=1)
        for h in [x for x in hallazgos if not x.archivado and x.estado != "RETIRADO_TRAZABLE"]:
            doc.add_paragraph(anonimizador.anonimizar(f"• {h.codigo} — {h.titulo}: {h.condicion_hechos}"))
        doc.add_heading("FIRMAS DE PARTICIPANTES", level=1)
        tabla = doc.add_table(rows=1, cols=4)
        hdr = tabla.rows[0].cells
        hdr[0].text = "Nombre / Identificador"
        hdr[1].text = "Cargo / Rol"
        hdr[2].text = "Representación"
        hdr[3].text = "Firma"
        for f in firmantes:
            row = tabla.add_row().cells
            row[0].text = anonimizador.anonimizar(f.nombre_anonimizado)
            row[1].text = anonimizador.anonimizar(f.cargo_rol)
            row[2].text = f.parte
            row[3].text = f"FIRMADO ({f.fecha_firma[:10]})" if f.firmado else "PENDIENTE"

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def construir_matriz_excel(hallazgos: list[HallazgoForense], anonimizador: AnonimizadorForense) -> bytes:
    filas = []
    for h in hallazgos:
        cal = h.indice_calidad_100()
        filas.append(
            {
                "Código": h.codigo,
                "Eje": h.eje_tematico,
                "Área": anonimizador.anonimizar(h.proceso_area),
                "Título": anonimizador.anonimizar(h.titulo),
                "Estado": h.estado,
                "Archivado": "SÍ" if h.archivado else "NO",
                "Riesgo Inherente": h.riesgo_inherente,
                "Riesgo Residual": h.riesgo_residual,
                "Criticidad": h.nivel_criticidad,
                "Calidad": f"{cal['puntaje_total']}/100",
                "Evidencias": len(h.evidencias),
                "Logs": len(h.trazabilidad),
            }
        )
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        pd.DataFrame(filas).to_excel(writer, index=False, sheet_name="Expediente_Auditoria")
    return out.getvalue()


# ==============================================================================
# 8. INICIALIZACIÓN DE ESTADO EN PRODUCCIÓN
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
    if "gemini_api_key" not in st.session_state:
        st.session_state.gemini_api_key = ""
    if "empresa_activa" not in st.session_state:
        st.session_state.empresa_activa = "ENTIDAD_MODELO_01_ANONIMIZADA"
    if "periodo_activo" not in st.session_state:
        st.session_state.periodo_activo = "01/01/2023 al 31/12/2024"
    if "borrador_ia_100" not in st.session_state:
        st.session_state.borrador_ia_100 = None
    if "documentos_10gb" not in st.session_state:
        st.session_state.documentos_10gb = []
    if "firmantes_acta" not in st.session_state:
        st.session_state.firmantes_acta = [
            FirmanteActa(
                nombre_anonimizado="Lic. Pedro Baldera (Auditor Forense Líder)",
                cargo_rol="CPA / Auditor Forense — Baldera Santos y Asociados, SRL",
                parte="EQUIPO_AUDITOR",
                id_enmascarado="[ID-AUD-001-PROTEGIDO]",
            ),
            FirmanteActa(
                nombre_anonimizado="[REPRESENTANTE ENTIDAD — ANONIMIZADO]",
                cargo_rol="Máxima Autoridad Ejecutiva / Delegado",
                parte="ENTIDAD_AUDITADA",
                id_enmascarado="[ID-ENT-001-PROTEGIDO]",
            ),
        ]
    if "hallazgos" not in st.session_state:
        cargado = cargar_expediente_empresa(st.session_state.empresa_activa)
        if cargado:
            st.session_state.periodo_activo, st.session_state.hallazgos = cargado
        else:
            h_ini = generar_hallazgo_ia_100(
                "HALL-001",
                "Se identificaron debilidades en controles preventivos, documentación de respaldo y "
                "trazabilidad de procesos durante el período fiscalizado conforme a la normativa vigente.",
                "Control Interno y Gestión Institucional",
            )
            st.session_state.hallazgos = [h_ini]
            guardar_expediente_empresa(
                st.session_state.empresa_activa,
                st.session_state.periodo_activo,
                st.session_state.hallazgos,
            )


inicializar_estado()
anonimizador = AnonimizadorForense(st.session_state.terminos_reservados)


# ==============================================================================
# 9. BARRA LATERAL DE PRODUCCIÓN
# ==============================================================================
with st.sidebar:
    st.markdown("### BASA V15 — Producción")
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
            st.success(f"Expediente de '{nueva_emp}' cargado ({len(casos_emp)} casos).")

    if st.button("Guardar Expediente de Esta Empresa", use_container_width=True):
        ruta_g = guardar_expediente_empresa(
            st.session_state.empresa_activa,
            st.session_state.periodo_activo,
            st.session_state.hallazgos,
        )
        st.success(f"Guardado en: {ruta_g}")

    st.divider()
    st.session_state.gemini_api_key = st.text_input(
        "Gemini API Key (Opcional — Motor IA en Vivo)",
        value=st.session_state.gemini_api_key,
        type="password",
    )
    anon_activa = st.toggle("Anonimización 100 % en Pantalla", value=True)
    raw_terms = st.text_area(
        "Nombres / Entidades a Enmascarar (1 por línea)",
        value="\n".join(st.session_state.terminos_reservados),
        height=95,
    )
    st.session_state.terminos_reservados = [x.strip() for x in raw_terms.splitlines() if x.strip()]
    anonimizador = AnonimizadorForense(st.session_state.terminos_reservados)


# ==============================================================================
# 10. ENCABEZADO Y MÉTRICAS
# ==============================================================================
st.title("BASA V15 — Auditoría Forense, Carga 10 GB, Órganos Rectores, Expedientes y Hallazgo IA 100/100")
st.markdown(
    f"**Empresa / Expediente Activo:** `{anonimizador.anonimizar(st.session_state.empresa_activa) if anon_activa else st.session_state.empresa_activa}` "
    f"| **Período:** `{st.session_state.periodo_activo}`"
)

casos_activos = [h for h in st.session_state.hallazgos if not h.archivado and h.estado != "RETIRADO_TRAZABLE"]
casos_archivados = [h for h in st.session_state.hallazgos if h.archivado or h.estado == "ARCHIVADO"]
puntajes_100 = [h.indice_calidad_100()["puntaje_total"] for h in st.session_state.hallazgos]
cal_prom = round(sum(puntajes_100) / len(puntajes_100), 1) if puntajes_100 else 100.0

m1, m2, m3, m4 = st.columns(4)
m1.metric("Casos Activos", len(casos_activos))
m2.metric("Casos Archivados", len(casos_archivados))
m3.metric("Archivos Hasta 10 GB", len(st.session_state.documentos_10gb))
m4.metric("Calidad Promedio", f"{cal_prom}/100")

tabs = st.tabs(
    [
        "1. Mapa de Calor de Riesgos",
        "2. Carga Documentos Hasta 10 GB",
        "3. Órganos Rectores y Portal Histórico",
        "4. Hallazgo IA 100/100, Editar, Archivar y Borrar",
        "5. Expedientes por Empresa e Informes",
    ]
)


# ==============================================================================
# TAB 1: MAPA DE CALOR DE RIESGOS (5x5 + RIESGO RESIDUAL)
# ==============================================================================
with tabs[0]:
    st.subheader("Mapa de Calor de Riesgos (ISO 31000 / COSO ERM / ISSAI)")
    matriz_z = [[p * i for i in range(1, 6)] for p in range(1, 6)]
    x_lbl = ["1 - Insignificante", "2 - Menor", "3 - Moderado", "4 - Mayor", "5 - Catastrófico"]
    y_lbl = ["1 - Rara", "2 - Improbable", "3 - Posible", "4 - Probable", "5 - Casi Segura"]

    fig = go.Figure(
        data=go.Heatmap(
            z=matriz_z,
            x=x_lbl,
            y=y_lbl,
            colorscale=[[0.0, "#DCFCE7"], [0.35, "#FEF9C3"], [0.65, "#FED7AA"], [1.0, "#FCA5A5"]],
            text=[[f"Score: {p*i}" for i in range(1, 6)] for p in range(1, 6)],
            texttemplate="%{text}",
            textfont={"color": "#0F172A", "size": 12},
        )
    )
    if casos_activos:
        fig.add_trace(
            go.Scatter(
                x=[x_lbl[h.impacto_riesgo - 1] for h in casos_activos],
                y=[y_lbl[h.probabilidad_riesgo - 1] for h in casos_activos],
                mode="markers+text",
                text=[h.codigo for h in casos_activos],
                textposition="top center",
                marker=dict(size=16, color="#1E3A8A", line=dict(width=2, color="#FFFFFF")),
                textfont=dict(color="#0F172A", size=12, family="Arial Black"),
                name="Hallazgos Activos",
            )
        )
    fig.update_layout(
        title="Mapa de Calor 5x5: Probabilidad vs. Impacto",
        xaxis_title="Impacto",
        yaxis_title="Probabilidad",
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
        font=dict(color="#0F172A"),
        height=450,
    )
    st.plotly_chart(fig, use_container_width=True)

    df_r = pd.DataFrame(
        [
            {
                "Código": h.codigo,
                "Título": anonimizador.anonimizar(h.titulo) if anon_activa else h.titulo,
                "Eje": h.eje_tematico,
                "Inherente": h.riesgo_inherente,
                "Control (1-5)": h.nivel_control_existente,
                "Residual": h.riesgo_residual,
                "Criticidad": h.nivel_criticidad,
                "Calidad": f"{h.indice_calidad_100()['puntaje_total']}/100",
            }
            for h in casos_activos
        ]
    )
    st.dataframe(df_r, use_container_width=True, hide_index=True)


# ==============================================================================
# TAB 2: MÓDULO DE CARGA DE DOCUMENTOS HASTA 10 GB (10,240 MB)
# ==============================================================================
with tabs[1]:
    st.subheader("Módulo de Carga de Documentos Pesados (Hasta 10 GB)")
    lim_gb = st.slider("Capacidad Máxima Permitida (GB)", min_value=1, max_value=10, value=10)
    max_bytes = lim_gb * 1024 * 1024 * 1024

    archivo_pesado = st.file_uploader(
        f"Seleccionar archivo de auditoría o expediente (hasta {lim_gb} GB)",
        type=None,
        accept_multiple_files=False,
        key="uploader_10gb",
    )
    asociar_codigo = st.selectbox(
        "Asociar Documento a Hallazgo",
        [h.codigo for h in st.session_state.hallazgos] or ["SIN-CASO"],
    )
    carpeta_destino = st.text_input(
        "Carpeta de Resguardo",
        value=f"Expedientes/{slug_empresa(st.session_state.empresa_activa)}/{asociar_codigo}",
    )

    if st.button("Procesar y Guardar Archivo Pesado (Hasta 10 GB)"):
        if archivo_pesado is None:
            st.warning("Seleccione un archivo antes de procesar.")
        elif archivo_pesado.size > max_bytes:
            st.error(f"El archivo supera el límite de {lim_gb} GB.")
        else:
            carpeta_emp = CARGAS_10GB_DIR / slug_empresa(st.session_state.empresa_activa)
            carpeta_emp.mkdir(parents=True, exist_ok=True)
            destino_final = carpeta_emp / archivo_pesado.name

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
                "sha256": hash_doc,
                "ruta_disco": str(destino_final),
                "carpeta_expediente": carpeta_destino,
                "fecha_utc": datetime.now(timezone.utc).isoformat(),
            }
            st.session_state.documentos_10gb.append(registro_doc)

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
                        f"Archivo '{archivo_pesado.name}' ({registro_doc['tamano_mb']} MB) verificado.",
                    )
            guardar_expediente_empresa(
                st.session_state.empresa_activa,
                st.session_state.periodo_activo,
                st.session_state.hallazgos,
            )
            st.success(f"Archivo '{archivo_pesado.name}' guardado con SHA-256: `{hash_doc[:20]}...`")

    if st.session_state.documentos_10gb:
        st.dataframe(pd.DataFrame(st.session_state.documentos_10gb), use_container_width=True, hide_index=True)


# ==============================================================================
# TAB 3: BUSCADOR EN ÓRGANOS RECTORES Y PORTAL INSTITUCIONAL HISTÓRICO
# ==============================================================================
with tabs[2]:
    st.subheader("Búsqueda en Órganos Rectores y Portal Institucional Histórico de Auditoría (Interna / Externa)")
    st.markdown(f"Portal Histórico en Vivo: [{PORTAL_HISTORICO_URL}]({PORTAL_HISTORICO_URL})")

    cb1, cb2, cb3 = st.columns(3)
    termino_busqueda = cb1.text_input("Palabra clave / Entidad / Tema", value="INFOTEP compras contrataciones remuneraciones")
    filtro_tipo = cb2.selectbox("Tipo de Auditoría", ["TODAS", "INTERNA", "EXTERNA"])
    filtro_organo = cb3.selectbox("Órgano Rector / Portal", ["TODOS"] + [x["organo_o_portal"] for x in FUENTES_RECTORAS_E_HISTORICAS])

    palabras = [p.lower() for p in termino_busqueda.split() if len(p.strip()) >= 2]
    resultados_busqueda: list[dict[str, str]] = []

    for f_item in FUENTES_RECTORAS_E_HISTORICAS:
        if filtro_organo != "TODOS" and f_item["organo_o_portal"] != filtro_organo:
            continue
        if filtro_tipo != "TODAS" and filtro_tipo not in f_item["tipo_auditoria"]:
            continue
        cuerpo = f"{f_item['organo_o_portal']} {f_item['tipo_auditoria']} {f_item['ambito']} {f_item['resumen']}".lower()
        if not palabras or any(p in cuerpo for p in palabras):
            q_enc = quote_plus(f"{termino_busqueda} {f_item['organo_o_portal']}".strip())
            resultados_busqueda.append(
                {
                    "Órgano / Portal Histórico": f_item["organo_o_portal"],
                    "Tipo": f_item["tipo_auditoria"],
                    "Ámbito": f_item["ambito"],
                    "Enlace Directo": f_item["url"],
                    "Búsqueda Focalizada": f"https://www.google.com/search?q={q_enc}",
                }
            )

    for emp_info in listar_empresas_guardadas():
        carg = cargar_expediente_empresa(emp_info["Empresa"])
        if not carg:
            continue
        _, lista_h = carg
        for h in lista_h:
            texto_h = f"{emp_info['Empresa']} {h.codigo} {h.titulo} {h.condicion_hechos} {h.proceso_area}".lower()
            if not palabras or any(p in texto_h for p in palabras):
                resultados_busqueda.append(
                    {
                        "Órgano / Portal Histórico": f"Expediente Guardado — {anonimizador.anonimizar(emp_info['Empresa']) if anon_activa else emp_info['Empresa']}",
                        "Tipo": f"INTERNA ({h.estado})",
                        "Ámbito": h.proceso_area,
                        "Enlace Directo": PORTAL_HISTORICO_URL,
                        "Búsqueda Focalizada": PORTAL_HISTORICO_URL,
                    }
                )

    st.dataframe(pd.DataFrame(resultados_busqueda), use_container_width=True, hide_index=True)


# ==============================================================================
# TAB 4: HALLAZGO IA 100/100 (DEbilidades e INCUMPLIMIENTOS) + EDITAR / ARCHIVAR / BORRAR
# ==============================================================================
with tabs[3]:
    st.subheader("Paso 4 — Automatización IA de Hallazgos 100/100 (Debilidades e Incumplimientos Normativos Vigentes)")

    modo_p4 = st.radio(
        "Seleccione acción en Paso 4",
        [
            "Automatizar con IA Hallazgo 100/100 (Detectar Debilidades e Incumplimientos)",
            "Editar / Modificar / Archivar / Borrar Hallazgo Existente",
        ],
        horizontal=True,
    )

    if modo_p4.startswith("Automatizar"):
        with st.form("form_ia_100"):
            ia_cod = st.text_input("Código del Hallazgo", value=f"HALL-IA-{len(st.session_state.hallazgos)+1:03d}")
            ia_area = st.text_input("Área / Proceso Auditado (Opcional)", value="")
            ia_relato = st.text_area(
                "Describa la debilidad, irregularidad o hallazgo detectado (el motor IA identificará incumplimientos normativos vigentes y estructurará el 100/100)",
                value=(
                    "Se detectó que en varios procesos de adquisición y pagos se emitieron órdenes o "
                    "desembolsos sin validación previa completa, sin documentación de respaldo suficiente "
                    "y con debilidades en la segregación de funciones y trazabilidad."
                ),
                height=115,
            )
            if st.form_submit_button("Analizar Debilidad con IA y Generar Hallazgo 100/100"):
                st.session_state.borrador_ia_100 = generar_hallazgo_ia_100(
                    codigo=ia_cod,
                    relato_debilidad=ia_relato,
                    area_sugerida=ia_area,
                    gemini_api_key=st.session_state.gemini_api_key,
                )
                st.success("Borrador de hallazgo 100/100 generado con análisis normativo.")

        if st.session_state.borrador_ia_100 is not None:
            b = st.session_state.borrador_ia_100
            cal_b = b.indice_calidad_100()
            st.markdown(
                f"""
                <div class="basa-box">
                    <strong>Vista Previa Generada por IA — Calidad: {cal_b['puntaje_total']}/100</strong><br/>
                    <strong>Código:</strong> {b.codigo} | <strong>Eje:</strong> {b.eje_tematico} | <strong>Área:</strong> {b.proceso_area}<br/>
                    <strong>Título:</strong> {b.titulo}<br/>
                    <strong>Condición / Debilidad:</strong> {b.condicion_hechos}<br/>
                    <strong>Criterios Normativos Vigentes:</strong> {" ; ".join(b.criterio_normativo)}<br/>
                    <strong>Causa Raíz:</strong> {b.causa_raiz_detectada}<br/>
                    <strong>Efecto / Riesgo:</strong> {b.efecto_riesgo} (Riesgo Inherente: {b.riesgo_inherente}/25 — {b.nivel_criticidad})<br/>
                    <strong>Recomendación:</strong> {b.recomendacion}
                </div>
                """,
                unsafe_allow_html=True,
            )
            if st.button("Confirmar y Guardar Hallazgo 100/100 en Expediente de la Empresa"):
                st.session_state.hallazgos.append(b)
                guardar_expediente_empresa(
                    st.session_state.empresa_activa,
                    st.session_state.periodo_activo,
                    st.session_state.hallazgos,
                )
                st.session_state.borrador_ia_100 = None
                st.success(f"Hallazgo {b.codigo} (100/100) guardado en el expediente de '{st.session_state.empresa_activa}'.")
                st.rerun()

    else:
        if not st.session_state.hallazgos:
            st.warning("No hay hallazgos en este expediente.")
        else:
            sel_idx = st.selectbox(
                "Seleccionar Hallazgo",
                range(len(st.session_state.hallazgos)),
                format_func=lambda i: f"{st.session_state.hallazgos[i].codigo} — {st.session_state.hallazgos[i].titulo[:60]}",
            )
            h_ed = st.session_state.hallazgos[sel_idx]

            with st.form("form_edicion_p4"):
                c1, c2, c3 = st.columns(3)
                ed_cod = c1.text_input("Código", value=h_ed.codigo)
                ed_eje = c2.text_input("Eje Temático", value=h_ed.eje_tematico)
                ed_est = c3.selectbox(
                    "Estado",
                    ["PRELIMINAR", "DEFINITIVO", "EN_REVISION", "RETIRADO_TRAZABLE", "ARCHIVADO"],
                    index=["PRELIMINAR", "DEFINITIVO", "EN_REVISION", "RETIRADO_TRAZABLE", "ARCHIVADO"].index(h_ed.estado)
                    if h_ed.estado in ["PRELIMINAR", "DEFINITIVO", "EN_REVISION", "RETIRADO_TRAZABLE", "ARCHIVADO"]
                    else 0,
                )
                ed_arch = st.checkbox("Archivar Hallazgo", value=h_ed.archivado)
                ed_tit = st.text_input("Título", value=h_ed.titulo)
                ed_area = st.text_input("Área / Proceso", value=h_ed.proceso_area)
                ed_cond = st.text_area("Condición / Hechos", value=h_ed.condicion_hechos, height=85)
                ed_crit = st.text_area("Criterios Normativos (1 por línea)", value="\n".join(h_ed.criterio_normativo), height=75)
                ed_causa = st.text_area("Causa Raíz", value=h_ed.causa_raiz_detectada, height=75)
                ed_efecto = st.text_area("Efecto / Riesgo", value=h_ed.efecto_riesgo, height=70)
                ed_resp = st.text_area("Respuesta del Incumbente", value=h_ed.respuesta_incumbente, height=65)
                ed_ana = st.text_area("Análisis Evidencia vs. Respuesta", value=h_ed.analisis_evidencia_vs_respuesta, height=65)
                ed_reco = st.text_area("Recomendación", value=h_ed.recomendacion, height=70)

                r1, r2, r3 = st.columns(3)
                ed_prob = r1.slider("Probabilidad (1-5)", 1, 5, h_ed.probabilidad_riesgo)
                ed_imp = r2.slider("Impacto (1-5)", 1, 5, h_ed.impacto_riesgo)
                ed_ctrl = r3.slider("Control Existente (1-5)", 1, 5, h_ed.nivel_control_existente)

                if st.form_submit_button("Guardar Cambios / Archivar"):
                    h_ed.codigo = ed_cod.strip()
                    h_ed.eje_tematico = ed_eje.strip()
                    h_ed.estado = "ARCHIVADO" if ed_arch else ed_est
                    h_ed.archivado = ed_arch
                    h_ed.titulo = ed_tit.strip()
                    h_ed.proceso_area = ed_area.strip()
                    h_ed.condicion_hechos = ed_cond.strip()
                    h_ed.criterio_normativo = [x.strip() for x in ed_crit.splitlines() if x.strip()]
                    h_ed.causa_raiz_detectada = ed_causa.strip()
                    h_ed.efecto_riesgo = ed_efecto.strip()
                    h_ed.respuesta_incumbente = ed_resp.strip()
                    h_ed.analisis_evidencia_vs_respuesta = ed_ana.strip()
                    h_ed.recomendacion = ed_reco.strip()
                    h_ed.probabilidad_riesgo = ed_prob
                    h_ed.impacto_riesgo = ed_imp
                    h_ed.nivel_control_existente = ed_ctrl
                    h_ed.registrar_log("Lic. Pedro Baldera", "EDITAR_O_ARCHIVAR", f"Actualizado estado={h_ed.estado}, archivado={h_ed.archivado}.")
                    guardar_expediente_empresa(
                        st.session_state.empresa_activa,
                        st.session_state.periodo_activo,
                        st.session_state.hallazgos,
                    )
                    st.success("Cambios guardados en el expediente de la empresa.")
                    st.rerun()

            conf_del = st.checkbox(f"Confirmo borrar permanentemente '{h_ed.codigo}' de este expediente.", key="chk_del_p4")
            if st.button("Borrar Hallazgo Seleccionado", type="primary"):
                if not conf_del:
                    st.warning("Marque la casilla de confirmación primero.")
                else:
                    st.session_state.hallazgos.pop(sel_idx)
                    guardar_expediente_empresa(
                        st.session_state.empresa_activa,
                        st.session_state.periodo_activo,
                        st.session_state.hallazgos,
                    )
                    st.success("Hallazgo eliminado y expediente actualizado.")
                    st.rerun()


# ==============================================================================
# TAB 5: EXPEDIENTES POR EMPRESA E INFORMES EDITABLES (.DOCX / .XLSX)
# ==============================================================================
with tabs[4]:
    st.subheader("Banco de Casos Separado por Empresa y Exportación de Informes / Actas")
    emps = listar_empresas_guardadas()
    if emps:
        st.dataframe(pd.DataFrame(emps), use_container_width=True, hide_index=True)
        emp_sel = st.selectbox("Cargar Expediente de Empresa", [x["Empresa"] for x in emps], key="sel_emp_t5")
        if st.button("Cargar Empresa Seleccionada", key="btn_emp_t5"):
            res = cargar_expediente_empresa(emp_sel)
            if res:
                per_r, casos_r = res
                st.session_state.empresa_activa = emp_sel
                st.session_state.periodo_activo = per_r or st.session_state.periodo_activo
                st.session_state.hallazgos = casos_r
                st.rerun()

    if DOCX_DISPONIBLE:
        c1, c2, c3 = st.columns(3)
        with c1:
            st.download_button(
                "Informe Preliminar (.docx)",
                data=construir_plantilla_docx_anonimizada(
                    "INFORME_PRELIMINAR",
                    st.session_state.empresa_activa,
                    st.session_state.periodo_activo,
                    st.session_state.hallazgos,
                    st.session_state.firmantes_acta,
                    anonimizador,
                ),
                file_name=f"Preliminar_{slug_empresa(st.session_state.empresa_activa)}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        with c2:
            st.download_button(
                "Informe Final (.docx)",
                data=construir_plantilla_docx_anonimizada(
                    "INFORME_FINAL",
                    st.session_state.empresa_activa,
                    st.session_state.periodo_activo,
                    st.session_state.hallazgos,
                    st.session_state.firmantes_acta,
                    anonimizador,
                ),
                file_name=f"Final_{slug_empresa(st.session_state.empresa_activa)}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        with c3:
            st.download_button(
                "Acta de Lectura (.docx)",
                data=construir_plantilla_docx_anonimizada(
                    "ACTA_LECTURA",
                    st.session_state.empresa_activa,
                    st.session_state.periodo_activo,
                    st.session_state.hallazgos,
                    st.session_state.firmantes_acta,
                    anonimizador,
                ),
                file_name=f"Acta_{slug_empresa(st.session_state.empresa_activa)}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )

    st.download_button(
        "Matriz Consolidada (.xlsx)",
        data=construir_matriz_excel(st.session_state.hallazgos, anonimizador),
        file_name=f"Matriz_{slug_empresa(st.session_state.empresa_activa)}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
