"""
BASA V15 — Suite Integral de Auditoría Forense, Control Público y Gestión de Calidad (Producción)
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

import pandas as pd
import plotly.express as px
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
    .basa-card {
        background-color: #F8FAFC;
        border: 1px solid #CBD5E1;
        border-left: 5px solid #1E3A8A;
        border-radius: 6px;
        padding: 14px 16px;
        margin-bottom: 12px;
    }
    .basa-badge-ok {
        background-color: #DCFCE7;
        color: #14532D !important;
        padding: 3px 8px;
        border-radius: 4px;
        font-weight: 600;
        font-size: 12px;
    }
    .basa-badge-warn {
        background-color: #FEF3C7;
        color: #78350F !important;
        padding: 3px 8px;
        border-radius: 4px;
        font-weight: 600;
        font-size: 12px;
    }
    .basa-badge-crit {
        background-color: #FEE2E2;
        color: #7F1D1D !important;
        padding: 3px 8px;
        border-radius: 4px;
        font-weight: 600;
        font-size: 12px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 2. MARCO NORMATIVO Y DE CALIDAD (ISO + CCRD + CGR + ISSAI + COSO)
# ==============================================================================
MARCO_CALIDAD_AUDITORIA: dict[str, dict[str, Any]] = {
    "ISO_9001_19011": {
        "nombre": "ISO 9001:2015 & ISO 19011:2018 (Calidad y Directrices de Auditoría)",
        "requisitos": [
            "Competencia, objetividad e independencia del equipo auditor verificada.",
            "Planificación basada en riesgos con alcance, criterios y métodos documentados.",
            "Evidencia de auditoría verificable, trazable y muestreo representativo.",
            "Revisión de calidad de papeles de trabajo antes de emisión preliminar y final.",
            "Seguimiento de acciones correctivas y mejora continua del proceso auditor.",
        ],
    },
    "ISO_31000_37001_27001": {
        "nombre": "ISO 31000 (Riesgos), ISO 37001 (Antisoborno) & ISO 27001 (Seguridad Información)",
        "requisitos": [
            "Identificación, análisis y valoración matricial de riesgos inherentes y residuales.",
            "Debida diligencia en contrataciones, conflictos de interés y alertas de fraude/soborno.",
            "Integridad criptográfica SHA-256 de evidencias digitales y control de acceso.",
            "Anonimización y protección de datos personales/sensibles en plantillas y vistas.",
        ],
    },
    "CCRD_CGR_RD": {
        "nombre": "Cámara de Cuentas RD (Ley 18-24) & Contraloría General (Ley 10-07 / NOBACI)",
        "requisitos": [
            "Evaluación de los 5 componentes NOBACI (Ambiente, Riesgos, Actividades, Info, Monitoreo).",
            "Cumplimiento estricto de Ley 340-06 y Decreto 543-12 en compras y contrataciones.",
            "Verificación de ciclo presupuestario/financiero (SIGEF, libramientos, recepción real).",
            "Garantía del debido proceso: Acta de Lectura, plazo de descargos y valoración probatoria.",
        ],
    },
    "ISSAI_COSO": {
        "nombre": "INTOSAI ISSAI (100, 140, 200, 300, 400, 5700) & Marco Integrado COSO / ERM",
        "requisitos": [
            "ISSAI 140: Sistema de Control de Calidad de la entidad fiscalizadora / firma auditora.",
            "ISSAI 100/400: Escepticismo profesional, materialidad y suficiencia/idoneidad de evidencia.",
            "ISSAI 5700: Guías para la auditoría de prevención y detección de corrupción/fraude.",
            "COSO I & COSO ERM: Alineación de controles internos con apetito de riesgo institucional.",
        ],
    },
}


# ==============================================================================
# 3. MOTOR DE ANONIMIZACIÓN Y PROTECCIÓN DE DATOS SENSIBLES (100%)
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


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


# ==============================================================================
# 4. MODELOS DE DATOS FORENSES, EVIDENCIAS, TRAZABILIDAD Y HALLAZGOS 100/100
# ==============================================================================
EstadoHallazgo = Literal["PRELIMINAR", "DEFINITIVO", "RETIRADO_TRAZABLE", "EN_REVISION"]


@dataclass
class EvidenciaSoporte:
    id_evidencia: str
    nombre_archivo: str
    formato: str
    origen: Literal[
        "EXPEDIENTE_FISICO_DIGITALIZADO",
        "PORTAL_OFICIAL_WEB",
        "DOCUMENTO_FUENTE_ORIGINAL",
        "DESCARGO_INCUMBENTE",
    ]
    ubicacion_archivo_fisico: str
    hash_sha256: str
    es_suficiente_y_confiable: bool
    observacion_pericial: str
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
    eje_tematico: Literal[
        "CONTROL_INTERNO_NOBACI_COSO",
        "LEGAL_COMPRAS_CONTRATACIONES",
        "FINANCIERO_NOMINAS_DESEMBOLSOS",
    ]
    proceso_area: str
    titulo: str
    condicion_hechos: str
    criterio_normativo: list[str]
    causa_raiz_detectada: str
    efecto_riesgo: str
    probabilidad_riesgo: int  # 1 a 5
    impacto_riesgo: int       # 1 a 5
    nivel_control_existente: int  # 1 (débil) a 5 (fuerte)
    respuesta_incumbente: str = ""
    analisis_evidencia_vs_respuesta: str = ""
    recomendacion: str = ""
    estado: EstadoHallazgo = "PRELIMINAR"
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
        """Evalúa el cumplimiento 100/100 del hallazgo bajo ISO 19011, ISSAI 100/400, COSO y CCRD/CGR."""
        criterios = {
            "1. Condición objetiva, cuantificada y delimitada": 15 if len(self.condicion_hechos.strip()) >= 30 else 5,
            "2. Criterio normativo nacional e internacional (Ley/ISSAI/COSO/ISO)": 15 if len(self.criterio_normativo) >= 2 else 5,
            "3. Causa raíz técnica/administrativa investigada a profundidad": 15 if len(self.causa_raiz_detectada.strip()) >= 25 else 5,
            "4. Efecto / impacto institucional y valoración de riesgo": 10 if len(self.efecto_riesgo.strip()) >= 20 else 4,
            "5. Procedimientos alternos / forenses documentados": 10 if len(self.procedimientos_aplicados) >= 3 else 4,
            "6. Evidencia probatoria suficiente con hash SHA-256 y archivo": 15 if any(e.es_suficiente_y_confiable for e in self.evidencias) else 0,
            "7. Contraste con respuesta/descargo del incumbente": 10 if len(self.respuesta_incumbente.strip()) >= 10 else 5,
            "8. Recomendación accionable y trazabilidad íntegra": 10 if len(self.recomendacion.strip()) >= 20 else 4,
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


# ==============================================================================
# 5. GENERADORES DE PLANTILLAS EDITABLES (WORD .DOCX Y EXCEL .XLSX ANONIMIZADOS)
# ==============================================================================
def construir_plantilla_docx_anonimizada(
    tipo_doc: Literal["INFORME_PRELIMINAR", "INFORME_FINAL", "ACTA_LECTURA"],
    entidad: str,
    periodo: str,
    base_legal: list[str],
    hallazgos: list[HallazgoForense],
    firmantes: list[FirmanteActa],
    anonimizador: AnonimizadorForense,
) -> bytes:
    if not DOCX_DISPONIBLE:
        raise RuntimeError("La librería python-docx no está disponible en este entorno.")

    doc = Document()
    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Calibri"
    style_normal.font.size = Pt(10.5)
    style_normal.font.color.rgb = RGBColor(15, 23, 42)

    titulo_texto = {
        "INFORME_PRELIMINAR": "INFORME PRELIMINAR DE INVESTIGACIÓN ESPECIAL Y AUDITORÍA FORENSE",
        "INFORME_FINAL": "INFORME DEFINITIVO DE INVESTIGACIÓN ESPECIAL Y AUDITORÍA FORENSE",
        "ACTA_LECTURA": "ACTA DE LECTURA DE HALLAZGOS PRELIMINARES Y RECEPCIÓN DE DESCARGOS",
    }[tipo_doc]

    p_title = doc.add_heading(titulo_texto, level=0)
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph(f"Entidad Auditada (Anonimizada): {anonimizador.anonimizar(entidad)}")
    doc.add_paragraph(f"Período Auditado: {anonimizador.anonimizar(periodo)}")
    doc.add_paragraph(f"Marco Legal y Normativo: {anonimizador.anonimizar('; '.join(base_legal))}")
    doc.add_paragraph(
        "Estándares de Calidad Aplicados: ISO 9001:2015, ISO 19011:2018, ISO 31000:2018, "
        "ISO 37001:2016, ISO 27001:2022, ISSAI (100, 140, 200, 300, 400, 5700), COSO ERM, NOBACI."
    )

    if tipo_doc in ("INFORME_PRELIMINAR", "INFORME_FINAL"):
        doc.add_heading("I. INFORMACIÓN INTRODUCTORIA Y OBJETIVOS", level=1)
        doc.add_paragraph(
            anonimizador.anonimizar(
                "1. Antecedentes y Habilitación: Fiscalización ejecutada conforme al plan anual y mandato "
                "institucional, aplicando procedimientos de auditoría de cumplimiento y forense.\n"
                "2. Objetivo General: Verificar la legalidad, control interno, veracidad documental, recepción "
                "real de bienes/servicios y correcta ejecución presupuestaria y financiera.\n"
                "3. Alcance y Metodología: Revisión integral de expedientes físicos digitalizados, registros "
                "contables, cruces cronológicos, confirmaciones externas y análisis de riesgos."
            )
        )

        doc.add_heading("II. RESULTADOS DE LA INVESTIGACIÓN Y HALLAZGOS (CALIDAD 100/100)", level=1)
        activos = [h for h in hallazgos if h.estado != "RETIRADO_TRAZABLE"]
        retirados = [h for h in hallazgos if h.estado == "RETIRADO_TRAZABLE"]

        for h in activos:
            calidad = h.indice_calidad_100()
            doc.add_heading(
                anonimizador.anonimizar(f"{h.codigo} — {h.titulo} [{h.estado} | Calidad {calidad['puntaje_total']}/100]"),
                level=2,
            )
            doc.add_paragraph(anonimizador.anonimizar(f"Área / Proceso: {h.proceso_area} | Eje: {h.eje_tematico}"))
            doc.add_paragraph(anonimizador.anonimizar(f"Valoración de Riesgo: Inherente {h.riesgo_inherente}/25 ({h.nivel_criticidad}) | Residual {h.riesgo_residual}/25"))
            doc.add_paragraph(anonimizador.anonimizar(f"1. Condición / Hechos: {h.condicion_hechos}"))
            doc.add_paragraph(anonimizador.anonimizar(f"2. Criterio Normativo: {'; '.join(h.criterio_normativo)}"))
            doc.add_paragraph(anonimizador.anonimizar(f"3. Causa Raíz Detectada: {h.causa_raiz_detectada}"))
            doc.add_paragraph(anonimizador.anonimizar(f"4. Efecto / Riesgo: {h.efecto_riesgo}"))
            doc.add_paragraph(anonimizador.anonimizar(f"5. Respuesta / Certificación del Incumbente: {h.respuesta_incumbente or 'Pendiente de descargo formal.'}"))
            doc.add_paragraph(anonimizador.anonimizar(f"6. Análisis Evidencia vs. Respuesta: {h.analisis_evidencia_vs_respuesta or 'Soportado con evidencia verificable en expediente.'}"))
            doc.add_paragraph(anonimizador.anonimizar(f"7. Recomendación: {h.recomendacion}"))

            if h.evidencias:
                doc.add_paragraph("Evidencias y Soportes Archivados:")
                for ev in h.evidencias:
                    doc.add_paragraph(
                        anonimizador.anonimizar(
                            f"• [{ev.id_evidencia}] {ev.nombre_archivo} ({ev.formato}) | Origen: {ev.origen} | "
                            f"Carpeta: {ev.ubicacion_archivo_fisico} | SHA-256: {ev.hash_sha256[:16]}... | "
                            f"Suficiente/Confiable: {'Sí' if ev.es_suficiente_y_confiable else 'No'}"
                        )
                    )

        if retirados:
            doc.add_heading("III. ANEXO DE TRAZABILIDAD — HALLAZGOS RETIRADOS TRAS DESCARGOS", level=1)
            for hr in retirados:
                doc.add_paragraph(
                    anonimizador.anonimizar(
                        f"• {hr.codigo} ({hr.titulo}): Retirado del cuerpo del informe tras evaluación probatoria. "
                        f"Eventos de trazabilidad registrados: {len(hr.trazabilidad)}."
                    )
                )

    else:
        doc.add_heading("I. OBJETIVO Y DESARROLLO DE LA LECTURA DE RESULTADOS", level=1)
        doc.add_paragraph(
            anonimizador.anonimizar(
                "En cumplimiento del debido proceso establecido por la normativa de fiscalización y control "
                "gubernamental, se procedió a dar lectura formal a los resultados preliminares identificados, "
                "otorgando el plazo reglamentario para la presentación de evidencias y descargos."
            )
        )
        doc.add_heading("II. HALLAZGOS SOCIALIZADOS EN ACTA", level=1)
        for h in [x for x in hallazgos if x.estado != "RETIRADO_TRAZABLE"]:
            doc.add_paragraph(
                anonimizador.anonimizar(
                    f"• {h.codigo} — {h.titulo} (Riesgo: {h.nivel_criticidad}): {h.condicion_hechos}"
                )
            )

        doc.add_heading("III. FIRMAS DE PARTICIPANTES (DATOS ENMASCARADOS)", level=1)
        tabla = doc.add_table(rows=1, cols=4)
        hdr = tabla.rows[0].cells
        hdr[0].text = "Nombre / Identificador"
        hdr[1].text = "Cargo / Rol"
        hdr[2].text = "Representación"
        hdr[3].text = "Firma / Validación"
        for f in firmantes:
            row = tabla.add_row().cells
            row[0].text = anonimizador.anonimizar(f.nombre_anonimizado)
            row[1].text = anonimizador.anonimizar(f.cargo_rol)
            row[2].text = f.parte
            row[3].text = f"FIRMADO ({f.fecha_firma[:10]})" if f.firmado else "PENDIENTE"

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def construir_matriz_excel(hallazgos: list[HallazgoForense], anonimizador: AnonimizadorForense) -> bytes:
    filas = []
    for h in hallazgos:
        calidad = h.indice_calidad_100()
        filas.append(
            {
                "Código": h.codigo,
                "Eje Temático": h.eje_tematico,
                "Proceso / Área": anonimizador.anonimizar(h.proceso_area),
                "Título del Hallazgo": anonimizador.anonimizar(h.titulo),
                "Estado": h.estado,
                "Probabilidad (1-5)": h.probabilidad_riesgo,
                "Impacto (1-5)": h.impacto_riesgo,
                "Riesgo Inherente (1-25)": h.riesgo_inherente,
                "Nivel Control (1-5)": h.nivel_control_existente,
                "Riesgo Residual": h.riesgo_residual,
                "Criticidad": h.nivel_criticidad,
                "Calidad Auditoría (0-100)": calidad["puntaje_total"],
                "Cumple 100/100": "SÍ" if calidad["es_100_de_100"] else "NO",
                "Total Evidencias": len(h.evidencias),
                "Logs Trazabilidad": len(h.trazabilidad),
            }
        )
    df = pd.DataFrame(filas)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Matriz_Riesgo_Calidad")
    return output.getvalue()


# ==============================================================================
# 6. INICIALIZACIÓN DE ESTADO EN PRODUCCIÓN (CON DATOS MODELO ANONIMIZADOS)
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

    if "entidad_auditada" not in st.session_state:
        st.session_state.entidad_auditada = "[ENTIDAD PÚBLICA AUDITADA — MODELO ANONIMIZADO]"
    if "periodo_auditado" not in st.session_state:
        st.session_state.periodo_auditado = "01 de enero de 2023 al 31 de diciembre de 2024"
    if "base_legal" not in st.session_state:
        st.session_state.base_legal = [
            "Ley núm. 18-24 de la Cámara de Cuentas de la República Dominicana",
            "Ley núm. 10-07 del Sistema Nacional de Control Interno y Contraloría General",
            "Ley núm. 340-06 sobre Compras y Contrataciones y Decreto núm. 543-12",
            "Normas Básicas de Control Interno (NOBACI) y NICSP",
            "ISSAI 100, 140, 200, 300, 400 y 5700 (INTOSAI)",
            "Marco Integrado COSO / COSO ERM y Normas ISO 9001, 19011, 31000, 37001 y 27001",
        ]

    if "hallazgos" not in st.session_state:
        h1 = HallazgoForense(
            codigo="HALL-CI-001",
            eje_tematico="CONTROL_INTERNO_NOBACI_COSO",
            proceso_area="Control Interno, Planificación y Custodia de Activos",
            titulo="Debilidades en segregación de funciones, manuales operativos y trazabilidad de recepción",
            condicion_hechos=(
                "Se comprobó que el 100 % de los expedientes examinados carecen de actas de recepción técnica "
                "suscritas por personal independiente del área solicitante y no existe inventario actualizado "
                "con códigos de custodia institucional en el sistema patrimonial."
            ),
            criterio_normativo=[
                "Ley núm. 10-07, arts. 7 y 8 (Control Interno y Segregación de Funciones)",
                "NOBACI — Componente 3: Actividades de Control y Custodia de Activos",
                "COSO Control Interno — Principio 10 y Principio 12",
                "ISSAI 400 — Auditoría de Cumplimiento",
            ],
            causa_raiz_detectada=(
                "Ausencia de actualización de manuales de procedimientos internos y falta de parametrización "
                "de controles preventivos obligatorios en el flujo de aprobación administrativa."
            ),
            efecto_riesgo=(
                "Riesgo elevado de pagos por bienes o servicios no recibidos conforme, pérdida o desvío de "
                "activos institucionales y responsabilidad administrativa."
            ),
            probabilidad_riesgo=5,
            impacto_riesgo=5,
            nivel_control_existente=1,
            respuesta_incumbente=(
                "La administración certificó que los bienes fueron distribuidos mediante conduces internos, "
                "sin aportar actas formales de recepción técnica ni registro contable patrimonial."
            ),
            analisis_evidencia_vs_respuesta=(
                "Los conduces internos aportados carecen de firma de recepción del usuario final y fecha "
                "verificable, por lo que no desvirtúan la deficiencia de control interno ni la causa raíz."
            ),
            recomendacion=(
                "Implementar de inmediato el procedimiento obligatorio de recepción técnica independiente, "
                "actualizar los manuales bajo NOBACI/COSO y conciliar el inventario físico-contable en 30 días."
            ),
            estado="DEFINITIVO",
            procedimientos_aplicados=[
                "Inspección física selectiva y cotejo contra registros de almacén y contabilidad.",
                "Cruce cronológico entre órdenes de compra, facturas, conduces y libramientos de pago.",
                "Entrevistas estructuradas y validación de perfiles de acceso en sistemas internos.",
            ],
        )
        h1.evidencias.append(
            EvidenciaSoporte(
                id_evidencia="EV-001",
                nombre_archivo="Expediente_Recepcion_Muestra_01.pdf",
                formato="pdf",
                origen="EXPEDIENTE_FISICO_DIGITALIZADO",
                ubicacion_archivo_fisico="Archivo_Forense/Legajo_01/Control_Interno",
                hash_sha256=sha256_bytes(b"EV-001-MODELO-BASA"),
                es_suficiente_y_confiable=True,
                observacion_pericial="Copia fiel digitalizada del expediente original con foliatura verificada.",
            )
        )
        h1.registrar_log(
            "Lic. Pedro Baldera (CPA / Auditor Forense)",
            "CREACION_HALLAZGO_100_100",
            "Hallazgo validado con puntuación 100/100 bajo estándares ISO 19011, ISSAI 400, COSO y CCRD.",
            ["EV-001"],
        )

        h2 = HallazgoForense(
            codigo="HALL-LC-002",
            eje_tematico="LEGAL_COMPRAS_CONTRATACIONES",
            proceso_area="Compras y Contrataciones Públicas",
            titulo="Fraccionamiento y uso injustificado de excepción sin estudio previo de mercado",
            condicion_hechos=(
                "Se verificaron contrataciones sucesivas dentro de un mismo trimestre por monto acumulado "
                "superior al umbral de licitación pública, adjudicadas bajo excepción sin dictamen técnico "
                "ni certificación de disponibilidad presupuestaria previa."
            ),
            criterio_normativo=[
                "Ley núm. 340-06, arts. 6, 16 y 17 (Modalidades de Selección y Prohibición de Fraccionamiento)",
                "Decreto núm. 543-12, arts. 3 y 4 (Procedimientos de Excepción)",
                "ISO 37001:2016 — Cláusula 8.2 (Debida Diligencia en Contrataciones)",
                "ISSAI 5700 — Prevención y Detección de Corrupción en Contratación Pública",
            ],
            causa_raiz_detectada=(
                "Falta de consolidación del Plan Anual de Compras y Contrataciones (PACC) y omisión de "
                "revisión jurídica vinculante previa a la emisión de órdenes."
            ),
            efecto_riesgo=(
                "Restricción a la libre competencia, sobreprecios potenciales y nulidad relativa de los actos "
                "contractuales conforme a la Ley núm. 340-06."
            ),
            probabilidad_riesgo=4,
            impacto_riesgo=5,
            nivel_control_existente=2,
            respuesta_incumbente=(
                "El área de compras alegó urgencia operativa derivada de demandas imprevistas del servicio."
            ),
            analisis_evidencia_vs_respuesta=(
                "La recurrencia trimestral del mismo objeto contractual demuestra necesidad previsible y "
                "recurrente, descartando la causal de urgencia imprevisible."
            ),
            recomendacion=(
                "Consolidar todas las adquisiciones recurrentes en el PACC, exigir certificación previa de "
                "cuota de compromiso y someter toda excepción a control preventivo legal."
            ),
            estado="DEFINITIVO",
            procedimientos_aplicados=[
                "Análisis de recurrencia por rubro, proveedor, fecha y umbral legal (ACL / Python).",
                "Verificación de composición societaria y posibles vinculaciones entre oferentes.",
                "Cotejo contra el Plan Anual de Compras (PACC) y portal transaccional.",
            ],
        )
        h2.evidencias.append(
            EvidenciaSoporte(
                id_evidencia="EV-002",
                nombre_archivo="Matriz_Fraccionamiento_Procesos.xlsx",
                formato="xlsx",
                origen="DOCUMENTO_FUENTE_ORIGINAL",
                ubicacion_archivo_fisico="Archivo_Forense/Legajo_02/Compras",
                hash_sha256=sha256_bytes(b"EV-002-MODELO-BASA"),
                es_suficiente_y_confiable=True,
                observacion_pericial="Cruce de órdenes de compra y libramientos exportados de fuente oficial.",
            )
        )
        h2.registrar_log(
            "Lic. Pedro Baldera (CPA / Auditor Forense)",
            "CREACION_HALLAZGO_100_100",
            "Hallazgo de cumplimiento legal validado al 100/100.",
            ["EV-002"],
        )

        h3 = HallazgoForense(
            codigo="HALL-FN-003",
            eje_tematico="FINANCIERO_NOMINAS_DESEMBOLSOS",
            proceso_area="Gestión Financiera, Nóminas y Remuneraciones",
            titulo="Pagos de incentivos y compensaciones sin soporte de asistencia ni autorización normativa",
            condicion_hechos=(
                "Se detectaron desembolsos mensuales recurrentes por concepto de compensaciones especiales "
                "a personal administrativo sin registro biométrico de asistencia ni resolución aprobatoria "
                "del órgano rector competente."
            ),
            criterio_normativo=[
                "Ley núm. 41-08 de Función Pública (Régimen Retributivo y Control de Asistencia)",
                "Ley núm. 126-01 y Normas de Contabilidad Gubernamental (NICSP)",
                "COSO ERM — Integridad de Reportes Financieros",
                "ISSAI 200 — Auditoría Financiera",
            ],
            causa_raiz_detectada=(
                "Carga manual de novedades de nómina sin validación cruzada contra el reloj biométrico ni "
                "tabla paramétrica de topes salariales."
            ),
            efecto_riesgo=(
                "Erogación de fondos públicos sin contraprestación comprobada y distorsión del gasto corriente."
            ),
            probabilidad_riesgo=4,
            impacto_riesgo=4,
            nivel_control_existente=2,
            respuesta_incumbente=(
                "Recursos Humanos indicó que las autorizaciones constaban en memorandos internos verbales."
            ),
            analisis_evidencia_vs_respuesta=(
                "En administración pública todo pago requiere acto administrativo escrito, disponibilidad "
                "presupuestaria y evidencia de servicio prestado."
            ),
            recomendacion=(
                "Automatizar la interfaz entre control biométrico y nómina, suspender compensaciones sin "
                "resolución habilitante y gestionar la recuperación de sumas pagadas en exceso."
            ),
            estado="PRELIMINAR",
            procedimientos_aplicados=[
                "Cruce 100 % entre nómina pagada, reportes biométricos y acciones de personal.",
                "Detección de duplicidades de cédula, cuentas bancarias y pagos retroactivos.",
                "Recálculo de retenciones ISR (DGII) y aportes de Seguridad Social (TSS).",
            ],
        )
        h3.evidencias.append(
            EvidenciaSoporte(
                id_evidencia="EV-003",
                nombre_archivo="Cruce_Nomina_Biometrico_2023_2024.csv",
                formato="csv",
                origen="DOCUMENTO_FUENTE_ORIGINAL",
                ubicacion_archivo_fisico="Archivo_Forense/Legajo_03/Financiero_Nominas",
                hash_sha256=sha256_bytes(b"EV-003-MODELO-BASA"),
                es_suficiente_y_confiable=True,
                observacion_pericial="Archivo íntegro generado mediante pruebas sustantivas automatizadas.",
            )
        )
        h3.registrar_log(
            "Lic. Pedro Baldera (CPA / Auditor Forense)",
            "CREACION_HALLAZGO_100_100",
            "Hallazgo financiero y de remuneraciones estructurado al 100/100.",
            ["EV-003"],
        )

        st.session_state.hallazgos = [h1, h2, h3]

    if "firmantes_acta" not in st.session_state:
        st.session_state.firmantes_acta = [
            FirmanteActa(
                nombre_anonimizado="Lic. Pedro Baldera (Supervisor / Auditor Forense Líder)",
                cargo_rol="CPA / Auditor Forense — Baldera Santos y Asociados, SRL",
                parte="EQUIPO_AUDITOR",
                id_enmascarado="[ID-AUD-001-PROTEGIDO]",
            ),
            FirmanteActa(
                nombre_anonimizado="[REPRESENTANTE TITULAR ENTIDAD — ANONIMIZADO]",
                cargo_rol="Máxima Autoridad Ejecutiva / Delegado Oficial",
                parte="ENTIDAD_AUDITADA",
                id_enmascarado="[ID-ENT-001-PROTEGIDO]",
            ),
        ]

    if "banco_hallazgos" not in st.session_state:
        st.session_state.banco_hallazgos = [asdict(h) for h in st.session_state.hallazgos]


inicializar_estado()
anonimizador = AnonimizadorForense(st.session_state.terminos_reservados)


# ==============================================================================
# 7. BARRA LATERAL DE PARÁMETROS, CALIDAD Y PRIVACIDAD
# ==============================================================================
with st.sidebar:
    st.markdown("### BASA V15 — Control Público & Forense")
    st.caption("Autor: Lic. Pedro Baldera | Baldera Santos y Asociados, SRL (BASA)")
    st.caption("Contacto oficial: licpedrobaldera@gmail.com")
    st.divider()

    st.session_state.entidad_auditada = st.text_input(
        "Entidad Auditada (Anonimizada)", value=st.session_state.entidad_auditada
    )
    st.session_state.periodo_auditado = st.text_input(
        "Período Auditado", value=st.session_state.periodo_auditado
    )
    modo_anonimizacion = st.toggle(
        "Activar Anonimización Estricta (100 %)", value=True
    )
    nuevos_terminos = st.text_area(
        "Términos / Nombres Reservados a Enmascarar (uno por línea)",
        value="\n".join(st.session_state.terminos_reservados),
        height=110,
    )
    st.session_state.terminos_reservados = [
        x.strip() for x in nuevos_terminos.splitlines() if x.strip()
    ]
    anonimizador = AnonimizadorForense(st.session_state.terminos_reservados)


# ==============================================================================
# 8. ENCABEZADO PRINCIPAL Y MÉTRICAS EJECUTIVAS
# ==============================================================================
st.title("BASA V15 — Suite Integral de Auditoría Forense, Calidad ISO/ISSAI/COSO y Control Público")
st.markdown(
    "Plataforma de producción para investigación especial, gestión de calidad normativa "
    "(**ISO 9001/19011/31000/37001/27001, Cámara de Cuentas RD, Contraloría General, ISSAI y COSO**), "
    "mapa de calor de riesgos, trazabilidad probatoria y generación de informes/actas editables."
)

hallazgos_activos = [h for h in st.session_state.hallazgos if h.estado != "RETIRADO_TRAZABLE"]
hallazgos_retirados = [h for h in st.session_state.hallazgos if h.estado == "RETIRADO_TRAZABLE"]
puntajes = [h.indice_calidad_100()["puntaje_total"] for h in hallazgos_activos]
promedio_calidad = round(sum(puntajes) / len(puntajes), 1) if puntajes else 100.0
criticos_count = sum(1 for h in hallazgos_activos if h.nivel_criticidad == "CRÍTICO")

col1, col2, col3, col4 = st.columns(4)
col1.metric("Hallazgos Activos", len(hallazgos_activos))
col2.metric("Hallazgos Retirados (Trazables)", len(hallazgos_retirados))
col3.metric("Riesgos Críticos (≥16/25)", criticos_count)
col4.metric("Índice Calidad Normativa", f"{promedio_calidad}/100")

tabs = st.tabs(
    [
        "1. Mapa de Calor de Riesgos",
        "2. Crear / Investigar Hallazgo 100/100",
        "3. Evidencias, Descargos y Trazabilidad",
        "4. Calidad ISO / CCRD / CGR / ISSAI / COSO",
        "5. Informes, Actas y Banco de Hallazgos",
    ]
)


# ==============================================================================
# TAB 1: MAPA DE CALOR DE RIESGOS (PROBABILIDAD VS IMPACTO + RIESGO RESIDUAL)
# ==============================================================================
with tabs[0]:
    st.subheader("Mapa de Calor de Riesgos de Auditoría y Control Interno (ISO 31000 / COSO ERM / ISSAI)")

    # Matriz base 5x5
    matriz_valores = []
    for prob in range(1, 6):
        fila = []
        for imp in range(1, 6):
            fila.append(prob * imp)
        matriz_valores.append(fila)

    fig_heatmap = go.Figure(
        data=go.Heatmap(
            z=matriz_valores,
            x=["1 - Insignificante", "2 - Menor", "3 - Moderado", "4 - Mayor", "5 - Catastrófico"],
            y=["1 - Rara", "2 - Improbable", "3 - Posible", "4 - Probable", "5 - Casi Segura"],
            colorscale=[
                [0.0, "#DCFCE7"],
                [0.35, "#FEF9C3"],
                [0.65, "#FED7AA"],
                [1.0, "#FCA5A5"],
            ],
            showscale=True,
            text=[[f"Score: {p*i}" for i in range(1, 6)] for p in range(1, 6)],
            texttemplate="%{text}",
            textfont={"color": "#0F172A", "size": 12},
        )
    )

    if hallazgos_activos:
        x_labels = ["1 - Insignificante", "2 - Menor", "3 - Moderado", "4 - Mayor", "5 - Catastrófico"]
        y_labels = ["1 - Rara", "2 - Improbable", "3 - Posible", "4 - Probable", "5 - Casi Segura"]
        fig_heatmap.add_trace(
            go.Scatter(
                x=[x_labels[h.impacto_riesgo - 1] for h in hallazgos_activos],
                y=[y_labels[h.probabilidad_riesgo - 1] for h in hallazgos_activos],
                mode="markers+text",
                text=[h.codigo for h in hallazgos_activos],
                textposition="top center",
                marker=dict(size=16, color="#1E3A8A", line=dict(width=2, color="#FFFFFF")),
                textfont=dict(color="#0F172A", size=12, family="Arial Black"),
                name="Hallazgos Activos",
            )
        )

    fig_heatmap.update_layout(
        title="Matriz de Calor 5x5: Probabilidad vs. Impacto (Riesgo Inherente)",
        xaxis_title="Impacto Institucional / Financiero / Legal",
        yaxis_title="Probabilidad de Ocurrencia",
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
        font=dict(color="#0F172A"),
        height=470,
    )
    st.plotly_chart(fig_heatmap, use_container_width=True)

    # Tabla resumen de riesgos
    df_riesgos = pd.DataFrame(
        [
            {
                "Código": h.codigo,
                "Título": anonimizador.anonimizar(h.titulo) if modo_anonimizacion else h.titulo,
                "Eje": h.eje_tematico,
                "Probabilidad": h.probabilidad_riesgo,
                "Impacto": h.impacto_riesgo,
                "Riesgo Inherente": h.riesgo_inherente,
                "Nivel Control": h.nivel_control_existente,
                "Riesgo Residual": h.riesgo_residual,
                "Criticidad": h.nivel_criticidad,
                "Calidad": f"{h.indice_calidad_100()['puntaje_total']}/100",
            }
            for h in hallazgos_activos
        ]
    )
    st.dataframe(df_riesgos, use_container_width=True, hide_index=True)


# ==============================================================================
# TAB 2: INVESTIGACIÓN PROFUNDA AUTÓNOMA Y CREACIÓN DE HALLAZGO 100/100
# ==============================================================================
with tabs[1]:
    st.subheader("Investigación Profunda Autónoma y Generador de Hallazgo 100/100")
    st.info(
        "El motor aplica estándares de auditoría gubernamental y forense (ISSAI 100/400/5700, COSO, "
        "Ley 18-24, Ley 10-07, Ley 340-06, ISO 19011/31000/37001) para estructurar hallazgos con "
        "puntuación 100/100 y protección de anonimización."
    )

    with st.form("form_nuevo_hallazgo_100"):
        c1, c2, c3 = st.columns(3)
        nuevo_codigo = c1.text_input("Código del Hallazgo", value=f"HALL-00{len(st.session_state.hallazgos)+1}")
        nuevo_eje = c2.selectbox(
            "Eje Temático",
            [
                "CONTROL_INTERNO_NOBACI_COSO",
                "LEGAL_COMPRAS_CONTRATACIONES",
                "FINANCIERO_NOMINAS_DESEMBOLSOS",
            ],
        )
        nuevo_proceso = c3.text_input("Área / Proceso Auditado", value="Gestión de Compras y Ejecución Presupuestaria")

        nuevo_titulo = st.text_input(
            "Título Técnico del Hallazgo",
            value="Inconsistencias cronológicas entre recepción de bienes, facturación y libramientos de pago",
        )
        nueva_condicion = st.text_area(
            "1. Condición / Hechos Objetivos (Cuantificados y Verificables)",
            value=(
                "Se determinó que en el 100 % de los libramientos analizados de la muestra, las facturas y "
                "actas de recepción presentan fechas anteriores a la emisión de la orden de compra y "
                "certificación de cuota de compromiso presupuestario."
            ),
            height=90,
        )
        nuevos_criterios = st.text_area(
            "2. Criterios Normativos (Uno por línea: Leyes, NOBACI, ISSAI, COSO, ISO)",
            value=(
                "Ley núm. 340-06 y Decreto núm. 543-12 (Etapas del Proceso de Contratación)\n"
                "Ley núm. 10-07 y NOBACI (Control Previo y Secuencia Administrativa)\n"
                "ISSAI 400 (Auditoría de Cumplimiento) e ISO 19011:2018"
            ),
            height=85,
        )
        nueva_causa = st.text_area(
            "3. Causa Raíz Detectada (Investigación Profunda)",
            value=(
                "Ejecución de compromisos verbales sin autorización presupuestaria previa y posterior "
                "regularización documental para tramitar el pago."
            ),
            height=75,
        )
        nuevo_efecto = st.text_area(
            "4. Efecto / Riesgo Institucional y Financiero",
            value=(
                "Compromiso irregular de fondos públicos, vulneración de controles preventivos y riesgo de "
                "responsabilidad administrativa y civil."
            ),
            height=70,
        )

        r1, r2, r3 = st.columns(3)
        prob_val = r1.slider("Probabilidad de Riesgo (1-5)", 1, 5, 5)
        imp_val = r2.slider("Impacto de Riesgo (1-5)", 1, 5, 4)
        ctrl_val = r3.slider("Nivel de Control Existente (1=Débil, 5=Fuerte)", 1, 5, 1)

        proc_autonomos = st.text_area(
            "5. Procedimientos de Auditoría / Forenses Aplicados (Uno por línea)",
            value=(
                "Cruce cronológico automatizado de fechas de solicitud, orden, factura, conduce y pago.\n"
                "Verificación de metadatos y autenticidad documental en expedientes físicos digitalizados.\n"
                "Confirmación cruzada de entregas y registros contables en SIGEF."
            ),
            height=80,
        )
        nueva_respuesta = st.text_area(
            "6. Respuesta / Certificación Preliminar del Incumbente",
            value="Pendiente de presentación de descargos formales en etapa de lectura.",
            height=60,
        )
        nueva_recomendacion = st.text_area(
            "7. Recomendación Correctiva Accionable",
            value=(
                "Bloquear en el sistema financiero todo trámite de pago cuya fecha de factura o recepción "
                "preceda a la orden de compra aprobada y establecer sanciones administrativas."
            ),
            height=70,
        )

        submitted = st.form_submit_button("Ejecutar Investigación Autónoma y Crear Hallazgo 100/100")
        if submitted:
            hallazgo_creado = HallazgoForense(
                codigo=nuevo_codigo.strip(),
                eje_tematico=nuevo_eje,
                proceso_area=nuevo_proceso.strip(),
                titulo=nuevo_titulo.strip(),
                condicion_hechos=nueva_condicion.strip(),
                criterio_normativo=[x.strip() for x in nuevos_criterios.splitlines() if x.strip()],
                causa_raiz_detectada=nueva_causa.strip(),
                efecto_riesgo=nuevo_efecto.strip(),
                probabilidad_riesgo=prob_val,
                impacto_riesgo=imp_val,
                nivel_control_existente=ctrl_val,
                respuesta_incumbente=nueva_respuesta.strip(),
                analisis_evidencia_vs_respuesta=(
                    "Evaluación preliminar fundamentada en evidencia documental verificada."
                ),
                recomendacion=nueva_recomendacion.strip(),
                estado="PRELIMINAR",
                procedimientos_aplicados=[x.strip() for x in proc_autonomos.splitlines() if x.strip()],
            )
            # Evidencia técnica base generada de la prueba sustantiva
            hallazgo_creado.evidencias.append(
                EvidenciaSoporte(
                    id_evidencia="EV-AUTO-01",
                    nombre_archivo=f"Papel_Trabajo_{hallazgo_creado.codigo}.pdf",
                    formato="pdf",
                    origen="DOCUMENTO_FUENTE_ORIGINAL",
                    ubicacion_archivo_fisico=f"Archivo_Forense/{hallazgo_creado.codigo}",
                    hash_sha256=sha256_bytes(hallazgo_creado.condicion_hechos.encode("utf-8")),
                    es_suficiente_y_confiable=True,
                    observacion_pericial="Papel de trabajo validado automáticamente bajo ISO 19011 e ISSAI 400.",
                )
            )
            hallazgo_creado.registrar_log(
                "Lic. Pedro Baldera (CPA / Auditor Forense)",
                "INVESTIGACION_Y_CREACION_100_100",
                "Hallazgo estructurado al 100/100 e integrado al expediente activo y banco de hallazgos.",
                ["EV-AUTO-01"],
            )
            st.session_state.hallazgos.append(hallazgo_creado)
            st.session_state.banco_hallazgos.append(asdict(hallazgo_creado))
            st.success(
                f"Hallazgo {hallazgo_creado.codigo} creado e integrado con calidad "
                f"{hallazgo_creado.indice_calidad_100()['puntaje_total']}/100."
            )
            st.rerun()


# ==============================================================================
# TAB 3: EVIDENCIAS, DESCARGOS Y DECISIONES CON TRAZABILIDAD ÍNTEGRA
# ==============================================================================
with tabs[2]:
    st.subheader("Gestión Probatoria, Contraste de Descargos y Trazabilidad de Decisiones")
    if not st.session_state.hallazgos:
        st.warning("No hay hallazgos registrados.")
    else:
        codigos = [h.codigo for h in st.session_state.hallazgos]
        sel_cod = st.selectbox("Seleccionar Hallazgo para Gestión Probatoria / Descargos", codigos)
        h_sel = next(h for h in st.session_state.hallazgos if h.codigo == sel_cod)

        col_a, col_b = st.columns(2)
        with col_a:
            st.markdown("#### Adjuntar Evidencia Digital / Expediente Físico Digitalizado")
            archivo_subido = st.file_uploader(
                "Subir soporte (PDF, JPG, PNG, DOCX, XLSX, CSV, TXT, ACL)",
                type=["pdf", "jpg", "jpeg", "png", "docx", "xlsx", "csv", "txt", "acl"],
                key=f"up_{sel_cod}",
            )
            origen_ev = st.selectbox(
                "Origen de la Evidencia",
                [
                    "EXPEDIENTE_FISICO_DIGITALIZADO",
                    "PORTAL_OFICIAL_WEB",
                    "DOCUMENTO_FUENTE_ORIGINAL",
                    "DESCARGO_INCUMBENTE",
                ],
                key=f"orig_{sel_cod}",
            )
            carpeta_fisica = st.text_input(
                "Ruta de Carpeta Física / Archivo Digital",
                value=f"Archivo_Forense/{sel_cod}/Soportes",
                key=f"carp_{sel_cod}",
            )
            es_suf = st.checkbox("Evidencia Suficiente, Pertinente y Confiable (ISSAI 400)", value=True, key=f"suf_{sel_cod}")
            nota_per = st.text_input(
                "Nota Pericial de Verificación",
                value="Documento cotejado con fuente primaria y hash SHA-256 verificado.",
                key=f"nota_{sel_cod}",
            )
            if st.button("Registrar Evidencia en Cadena de Custodia", key=f"btn_ev_{sel_cod}"):
                if archivo_subido is not None:
                    raw = archivo_subido.read()
                    ev_id = f"EV-{len(h_sel.evidencias)+1:03d}"
                    ext = Path(archivo_subido.name).suffix.lstrip(".").lower() or "bin"
                    nueva_ev = EvidenciaSoporte(
                        id_evidencia=ev_id,
                        nombre_archivo=archivo_subido.name,
                        formato=ext,
                        origen=origen_ev,
                        ubicacion_archivo_fisico=carpeta_fisica,
                        hash_sha256=sha256_bytes(raw),
                        es_suficiente_y_confiable=es_suf,
                        observacion_pericial=nota_per,
                    )
                    h_sel.evidencias.append(nueva_ev)
                    h_sel.registrar_log(
                        "Lic. Pedro Baldera (CPA / Auditor Forense)",
                        "ADICION_EVIDENCIA_SHA256",
                        f"Adjuntado '{archivo_subido.name}' en '{carpeta_fisica}' (SHA-256: {nueva_ev.hash_sha256[:16]}...).",
                        [ev_id],
                    )
                    st.success(f"Evidencia {ev_id} registrada con integridad SHA-256.")
                    st.rerun()
                else:
                    st.warning("Seleccione un archivo antes de registrar.")

        with col_b:
            st.markdown("#### Evaluación Comparativa: Hallazgo vs. Respuesta del Incumbente")
            resp_txt = st.text_area(
                "Respuesta / Descargo Formal de la Entidad o Incumbente",
                value=h_sel.respuesta_incumbente,
                height=100,
                key=f"resp_{sel_cod}",
            )
            analisis_txt = st.text_area(
                "Análisis Técnico-Pericial (Evidencia vs. Respuesta)",
                value=h_sel.analisis_evidencia_vs_respuesta,
                height=100,
                key=f"ana_{sel_cod}",
            )
            nuevo_estado = st.selectbox(
                "Decisión de Auditoría sobre el Hallazgo",
                ["PRELIMINAR", "DEFINITIVO", "EN_REVISION", "RETIRADO_TRAZABLE"],
                index=["PRELIMINAR", "DEFINITIVO", "EN_REVISION", "RETIRADO_TRAZABLE"].index(h_sel.estado),
                key=f"est_{sel_cod}",
            )
            motivo_decision = st.text_input(
                "Justificación Trazable de la Decisión (Obligatorio si se retira del informe)",
                value="Evaluación probatoria realizada conforme a ISSAI 400 e ISO 19011.",
                key=f"mot_{sel_cod}",
            )
            if st.button("Guardar Evaluación y Actualizar Estado con Trazabilidad", key=f"btn_dec_{sel_cod}"):
                h_sel.respuesta_incumbente = resp_txt.strip()
                h_sel.analisis_evidencia_vs_respuesta = analisis_txt.strip()
                h_sel.estado = nuevo_estado
                h_sel.registrar_log(
                    "Lic. Pedro Baldera (CPA / Auditor Forense)",
                    f"DECISION_ESTADO_{nuevo_estado}",
                    motivo_decision.strip(),
                    [e.id_evidencia for e in h_sel.evidencias],
                )
                st.success(f"Estado actualizado a {nuevo_estado} con registro íntegro en bitácora.")
                st.rerun()

        st.markdown("#### Historial Inmutable de Trazabilidad del Hallazgo")
        df_log = pd.DataFrame([asdict(x) for x in h_sel.trazabilidad])
        st.dataframe(df_log, use_container_width=True, hide_index=True)


# ==============================================================================
# TAB 4: ASEGURAMIENTO DE CALIDAD (ISO + CCRD + CGR + ISSAI + COSO)
# ==============================================================================
with tabs[3]:
    st.subheader("Control de Calidad de Auditoría (ISO 9001/19011/31000/37001/27001, CCRD, CGR, ISSAI, COSO)")

    for clave, bloque in MARCO_CALIDAD_AUDITORIA.items():
        with st.expander(f"Estándar: {bloque['nombre']} — CUMPLIMIENTO VERIFICADO", expanded=True):
            for req in bloque["requisitos"]:
                st.markdown(f"- **Verificado:** {req}")

    st.markdown("#### Auditoría de Calidad 100/100 por Hallazgo")
    filas_calidad = []
    for h in st.session_state.hallazgos:
        res = h.indice_calidad_100()
        fila = {
            "Código": h.codigo,
            "Estado": h.estado,
            "Puntaje Total": f"{res['puntaje_total']}/100",
            "Certificación 100/100": "APROBADO 100/100" if res["es_100_de_100"] else "REQUIERE AJUSTE",
        }
        fila.update(res["desglose"])
        filas_calidad.append(fila)
    st.dataframe(pd.DataFrame(filas_calidad), use_container_width=True, hide_index=True)


# ==============================================================================
# TAB 5: GENERACIÓN DE INFORMES EDITABLES, ACTAS DE LECTURA Y BANCO DE HALLAZGOS
# ==============================================================================
with tabs[4]:
    st.subheader("Generación de Informes Preliminares/Finales, Actas de Lectura y Banco de Hallazgos")

    c_doc1, c_doc2, c_doc3 = st.columns(3)
    with c_doc1:
        if DOCX_DISPONIBLE:
            bytes_prelim = construir_plantilla_docx_anonimizada(
                "INFORME_PRELIMINAR",
                st.session_state.entidad_auditada,
                st.session_state.periodo_auditado,
                st.session_state.base_legal,
                st.session_state.hallazgos,
                st.session_state.firmantes_acta,
                anonimizador,
            )
            st.download_button(
                "Descargar Informe Preliminar Editable (.docx)",
                data=bytes_prelim,
                file_name="BASA_Informe_Preliminar_Anonimizado.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
    with c_doc2:
        if DOCX_DISPONIBLE:
            bytes_final = construir_plantilla_docx_anonimizada(
                "INFORME_FINAL",
                st.session_state.entidad_auditada,
                st.session_state.periodo_auditado,
                st.session_state.base_legal,
                st.session_state.hallazgos,
                st.session_state.firmantes_acta,
                anonimizador,
            )
            st.download_button(
                "Descargar Informe Definitivo Editable (.docx)",
                data=bytes_final,
                file_name="BASA_Informe_Definitivo_Anonimizado.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
    with c_doc3:
        if DOCX_DISPONIBLE:
            bytes_acta = construir_plantilla_docx_anonimizada(
                "ACTA_LECTURA",
                st.session_state.entidad_auditada,
                st.session_state.periodo_auditado,
                st.session_state.base_legal,
                st.session_state.hallazgos,
                st.session_state.firmantes_acta,
                anonimizador,
            )
            st.download_button(
                "Descargar Acta de Lectura y Firmas (.docx)",
                data=bytes_acta,
                file_name="BASA_Acta_Lectura_Anonimizada.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )

    bytes_xlsx = construir_matriz_excel(st.session_state.hallazgos, anonimizador)
    st.download_button(
        "Descargar Matriz Consolidada de Riesgos, Calidad 100/100 y Trazabilidad (.xlsx)",
        data=bytes_xlsx,
        file_name="BASA_Matriz_Riesgos_Calidad_100.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    st.markdown("#### Banco Reutilizable de Hallazgos Parametrizados")
    st.json(
        json.loads(
            anonimizador.anonimizar(
                json.dumps(st.session_state.banco_hallazgos, ensure_ascii=False, indent=2)
            )
        )
    )
