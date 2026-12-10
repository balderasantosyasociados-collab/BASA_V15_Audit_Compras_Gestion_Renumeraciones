import os
import hashlib
import uuid
from datetime import datetime
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pypdf import PdfReader
import weasyprint

os.makedirs("uploads", exist_ok=True)
os.makedirs("reports", exist_ok=True)

app = FastAPI(
    title="BASA V15 — Audit Intelligence USA Universal API",
    version="15.0.0-PROD"
)

raw_origins = os.getenv(
    "ALLOWED_ORIGINS",
    "https://audit-intelligence-usa.com,https://www.audit-intelligence-usa.com,http://localhost:8501"
)
origins = [o.strip() for o in raw_origins.split(",") if o.strip()]

app.add_middleware(
    CORSMiddleware,
    allow_origins=origins,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

PILOTOS = {
    "INFOTEP": {
        "nombre": "Instituto Nacional de Formación Técnico Profesional (INFOTEP)",
        "rnc": "401005315",
        "periodo": "2021-2022",
        "tipo": "Auditoría Especializada de Compras y Remuneraciones",
        "normativa": "Ley 340-06 / Dec. 543-12 / NOBACI / NICSP / Ley 18-24",
        "presupuesto": 4850000000.00,
        "nobaci": [
            {"componente": "Ambiente de Control (NOBACI 1.0)", "madurez": 78, "detalle": "Comité designado; brecha en declaraciones juradas de conflicto de interés."},
            {"componente": "Actividades de Control (NOBACI 3.0)", "madurez": 62, "detalle": "Falta de consolidación del PACC y conciliación biométrica en facilitadores."}
        ],
        "hallazgos": [
            {
                "codigo": "H-INF-01",
                "area": "Compras y Contrataciones",
                "riesgo": "ALTO",
                "titulo": "Fraccionamiento en adquisiciones de equipos de cómputo (UNSPSC 43211500)",
                "condicion": "Subdivisión de compras menores consecutivas por RD$ 2,963,000.00 en 24 días.",
                "criterio": "Ley 340-06 / Ley 47-25 y Umbrales Anuales DGCP.",
                "causa": "Ausencia de consolidación previa del PACC.",
                "efecto": "Evasión de licitación competitiva.",
                "impacto": 2963000.00
            },
            {
                "codigo": "H-INF-02",
                "area": "Contabilidad Gubernamental (NICSP)",
                "riesgo": "ALTO",
                "titulo": "Activos capitalizables registrados como gasto corriente",
                "condicion": "Equipamiento tecnológico registrado directamente en gasto corriente sin alta patrimonial.",
                "criterio": "NICSP 17 (Propiedad, Planta y Equipo) y COMNOR DIGECOG.",
                "causa": "Desarticulación entre Almacén y Contabilidad.",
                "efecto": "Subvaluación de activos no corrientes.",
                "impacto": 2963000.00
            }
        ]
    },
    "ONAPI": {
        "nombre": "Oficina Nacional de la Propiedad Industrial (ONAPI)",
        "rnc": "401517231",
        "periodo": "2021-2023",
        "tipo": "Auditoría Especializada (Bienes, Servicios, Obras y Remuneración)",
        "normativa": "Ley 340-06 / Dec. 543-12 / NOBACI / NICSP / Ley 18-24",
        "presupuesto": 1620000000.00,
        "nobaci": [
            {"componente": "Valoración de Riesgos (NOBACI 2.0)", "madurez": 64, "detalle": "Matriz de riesgos sin actualización ante adendas de obras."},
            {"componente": "Actividades de Control (NOBACI 3.0)", "madurez": 59, "detalle": "Adendas de infraestructura aprobadas sin garantía renovada."}
        ],
        "hallazgos": [
            {
                "codigo": "H-ONA-01",
                "area": "Obras e Infraestructura",
                "riesgo": "ALTO",
                "titulo": "Incremento contractual superior al 15% sin actualización de fianza de fiel cumplimiento",
                "condicion": "Proceso ONAPI-CCC-LPN-2023-0002 adjudicado en RD$ 44.9M frente a RD$ 38.5M estimados.",
                "criterio": "Decreto 543-12 / Ley 47-25 y Ley 10-07 (CGR).",
                "causa": "Debilidad en control previo al libramiento de cubicaciones.",
                "efecto": "Desprotección patrimonial por RD$ 6,400,000.00.",
                "impacto": 6400000.00
            }
        ]
    },
    "HOSPITAL-MTD": {
        "nombre": "Hospital General de Especialidades Dr. Mario Tolentino Dipp",
        "rnc": "430381924",
        "periodo": "2024-2025",
        "tipo": "Auditoría de Cumplimiento, Control Interno y NICSP",
        "normativa": "Ley 340-06 / Transición Ley 47-25 / NOBACI / NICSP 12",
        "presupuesto": 2340000000.00,
        "nobaci": [
            {"componente": "Información y Comunicación (NOBACI 4.0)", "madurez": 64, "detalle": "Desfase entre recepción de insumos médicos y registro contable SIGEF."},
            {"componente": "Monitoreo y Evaluación (NOBACI 5.0)", "madurez": 61, "detalle": "Falta de arqueos sorpresa en almacén de farmacia."}
        ],
        "hallazgos": [
            {
                "codigo": "H-HOSP-01",
                "area": "Inventarios y Suministros Médicos (NICSP 12)",
                "riesgo": "ALTO",
                "titulo": "Pagos de insumos quirúrgicos sin acta de recepción definitiva ni kardex valorado",
                "condicion": "Proceso HOSP-MTD-CCC-PEEX-2025-0011 por RD$ 29,350,000.00 sin conciliación de inventario.",
                "criterio": "NICSP 12 (Inventarios), Ley 10-07 y Decreto 52-26.",
                "causa": "Falta de integración entre almacén hospitalario y contabilidad.",
                "efecto": "Riesgo de merma, vencimiento y distorsión en estados financieros.",
                "impacto": 29350000.00
            }
        ]
    }
}

@app.get("/api/health")
def health():
    return {
        "status": "ONLINE",
        "service": "BASA V15 Audit Intelligence USA",
        "frontend_domain": "https://audit-intelligence-usa.com",
        "timestamp_utc": datetime.utcnow().isoformat()
    }

@app.get("/api/pilotos")
def get_pilotos():
    return PILOTOS

@app.post("/api/auditoria/analizar-documento")
async def analizar_documento(
    entidad_codigo: str = Form(...),
    pais: str = Form("DO"),
    archivo: UploadFile = File(...)
):
    raw = await archivo.read()
    sha256 = hashlib.sha256(raw).hexdigest()
    path = f"uploads/{sha256}_{archivo.filename}"
    with open(path, "wb") as f:
        f.write(raw)

    texto = ""
    if archivo.filename.lower().endswith(".pdf"):
        try:
            reader = PdfReader(path)
            for p in reader.pages[:6]:
                texto += p.extract_text() or ""
        except Exception as e:
            texto = f"Error lectura PDF: {e}"

    return {
        "entidad": entidad_codigo,
        "pais": pais,
        "archivo": archivo.filename,
        "hash_sha256": sha256,
        "caracteres_extraidos": len(texto),
        "extracto": texto[:400]
    }

@app.get("/api/informes/pdf/{codigo}")
def generar_informe_pdf(codigo: str):
    data = PILOTOS.get(codigo.upper())
    if not data:
        raise HTTPException(status_code=404, detail="Entidad piloto no encontrada")

    filas_nobaci = "".join([
        f"<tr><td>{n['componente']}</td><td>{n['madurez']}%</td><td>{n['detalle']}</td></tr>"
        for n in data["nobaci"]
    ])
    filas_hallazgos = "".join([
        f"<div style='border-left:4px solid #b91c1c; padding:8px; margin-bottom:10px; background:#f8fafc;'>"
        f"<strong>{h['codigo']} [{h['riesgo']}] — {h['titulo']}</strong><br>"
        f"<b>Condición:</b> {h['condicion']}<br><b>Criterio:</b> {h['criterio']}<br>"
        f"<b>Causa:</b> {h['causa']}<br><b>Efecto:</b> {h['efecto']}<br>"
        f"<b>Impacto Financiero:</b> RD$ {h['impacto']:,.2f}</div>"
        for h in data["hallazgos"]
    ])

    html = f"""<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"><style>
    body {{ font-family: Arial, sans-serif; font-size: 10pt; color: #1f2937; }}
    .banner {{ background: #0f294a; color: white; padding: 16px; border-bottom: 4px solid #c59b27; }}
    table {{ width: 100%; border-collapse: collapse; margin: 12px 0; }}
    th, td {{ border: 1px solid #cbd5e1; padding: 6px; text-align: left; }}
    th {{ background: #0f294a; color: white; }}
    </style></head><body>
    <div class="banner">
      <h2>BASA V15 — INFORME PERICIAL DE AUDITORÍA GUBERNAMENTAL</h2>
      <p>{data['nombre']} | RNC: {data['rnc']} | Período: {data['periodo']}</p>
    </div>
    <p><strong>Plataforma:</strong> https://audit-intelligence-usa.com | <strong>Marco:</strong> {data['normativa']}</p>
    <h3>1. Evaluación de Control Interno (NOBACI - Contraloría General)</h3>
    <table><thead><tr><th>Componente</th><th>Madurez</th><th>Observación</th></tr></thead><tbody>{filas_nobaci}</tbody></table>
    <h3>2. Hallazgos Determinados (Atributos Cámara de Cuentas / ISSAI)</h3>
    {filas_hallazgos}
    <p><small>Plazo legal de réplica (Ley 18-24): 10 días laborables a partir de la notificación.</small></p>
    </body></html>"""

    pdf_file = f"reports/Informe_BASA_V15_{codigo.upper()}.pdf"
    weasyprint.HTML(string=html).write_pdf(pdf_file)
    return FileResponse(pdf_file, media_type="application/pdf", filename=f"Informe_BASA_V15_{codigo.upper()}.pdf")
