# =================================================================
# CCRD V6 - MATRIZ POR HALLAZGO + TRANSCRIPCIÓN TEXTUAL + PLAN MEJORAS
# + REPORTE SATISFACCIÓN + SUPERVISOR VERIFICACIÓN
# Sistema: Basa94_Sistema_Auditoria_Especial_Forense
# =================================================================
import datetime
import io
import os
import sqlite3
from flask import (
    Flask,
    g,
    redirect,
    render_template_string,
    request,
    send_file,
)

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    HAS_EXCEL = True
except ImportError:
    HAS_EXCEL = False

app = Flask(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app.config["UPLOAD_FOLDER"] = os.path.join(BASE_DIR, "evidencias_v6")
os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)
DB = os.path.join(BASE_DIR, "basa94_auditoria_forense.db")

# ============ LEYES / CRITERIOS ============
LEYES = {
    "FRACCIONAMIENTO": [
        "Ley 340-06 Art.5-6 - Prohibido fraccionar compras",
        "Ley 340-06 Art.3 - Libre Participación",
        "Resolución DGCP Umbrales 2026 - Modalidad según monto",
    ],
    "PECULADO": [
        "Código Penal Art.169 - Peculado / Desfalco",
        "Ley 10-04 Art.47 y 54 - Responsabilidad penal",
        "Ley 176-07 Art.21 - Manejo fondos municipales",
    ],
    "CONFLICTO": [
        "Ley 41-08 Art.80 - Conflicto de Interés",
        "Ley 176-07 Art.154 - Prohibido beneficiar familiares",
        "Ley 311-14 - Declaración Jurada",
    ],
    "OBSTRUCCION": [
        "Ley 10-04 Art.114 - Obstrucción a CCRD",
        "Ley 200-04 - Libre Acceso a la Información",
    ],
    "PACC": [
        "Ley 340-06 Art.31 - PACC Obligatorio",
        "Ley 340-06 Reglamento - Planificación",
    ],
    "DOC_AUSENTE": [
        "Ley 10-04 Art.114 - Ausencia documento = limitación",
        "Ley 10-07 - Control Interno - Archivo",
    ],
    "PUBLICACION": [
        "Ley 340-06 Art.3 - Publicación Portal DGCP",
        "Ley 200-04 - Transparencia",
    ],
    "PRESUPUESTO": [
        "Ley 176-07 Art.21 - Partida aprobada",
        "Ley 423-06 - Presupuesto - No exceder partida",
    ],
    "RSS_TSS": [
        "Ley 87-01 - Seguridad Social - TSS",
        "Ley 10-04 - Verificación empleados",
    ],
    "DGII": [
        "Ley 11-92 Código Tributario - RNC vigente",
        "Ley 340-06 - Proveedor al día DGII",
    ],
    "BRECHA_MAP": [
        "Ley 41-08 + Normas MAP - Política debe cumplir MAP",
        "Ley 10-07 - Control Interno",
    ],
    "PORCENTAJE": [
        "Ley 176-07 - Asignación aprobada",
        "Ley 10-07 - No exceder lo asignado",
    ],
}

RIESGO_MAP = {
    "FRACCIONAMIENTO": "Riesgo EXTREMO - Elusión Ley Compras, pérdida de competencia",
    "PECULADO": "Riesgo EXTREMO - Pérdida patrimonio público, delito penal",
    "CONFLICTO": "Riesgo ALTO - Nepotismo, desvío a familiares",
    "OBSTRUCCION": "Riesgo ALTO - Ocultamiento, impide fiscalización",
    "PACC": "Riesgo ALTO - Compra no planificada, improvisación",
    "DOC_AUSENTE": "Riesgo ALTO - Sin evidencia, no se puede verificar",
    "PUBLICACION": "Riesgo ALTO - Falta transparencia",
    "PRESUPUESTO": "Riesgo ALTO - Sobregiro, gasto sin crédito",
    "RSS_TSS": "Riesgo MEDIO - Empleado fantasma",
    "DGII": "Riesgo MEDIO - Proveedor irregular",
    "BRECHA_MAP": "Riesgo ALTO - Control interno débil",
    "PORCENTAJE": "Riesgo ALTO - Exceso sobre lo asignado",
}


def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB)
        g.db.row_factory = sqlite3.Row
    return g.db


@app.teardown_appcontext
def close_db(e):
    db = g.pop("db", None)
    if db:
        db.close()


def init_db():
    con = sqlite3.connect(DB)
    cur = con.cursor()
    cur.execute(
        "CREATE TABLE IF NOT EXISTS entrevistas(id INTEGER PRIMARY KEY, fecha TEXT, entrevistado TEXT, cargo TEXT, preguntas TEXT, respuestas TEXT, hecho_detectado TEXT, transcripcion TEXT)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS hechos(id INTEGER PRIMARY KEY, fecha TEXT, entrevista_id INTEGER, titulo TEXT, descripcion_textual TEXT, lugar TEXT, fecha_hecho TEXT, involucrados TEXT)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS nomina(id INTEGER PRIMARY KEY, cedula TEXT UNIQUE, nombre TEXT, cargo TEXT, salario REAL)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS beneficiarios(id INTEGER PRIMARY KEY, cedula TEXT UNIQUE, nombre TEXT, monto_asignado REAL)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS compras(id INTEGER PRIMARY KEY, fecha TEXT, proveedor TEXT, factura TEXT, monto REAL, modalidad TEXT)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS tickets(id INTEGER PRIMARY KEY, fecha TEXT, ticket_no TEXT, beneficiario TEXT, cedula TEXT, placa TEXT, galones REAL, monto REAL)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS rss_dgii(id INTEGER PRIMARY KEY, fecha TEXT, tipo TEXT, entidad TEXT, rnc_cedula TEXT, estado TEXT, detalle TEXT)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS pliegos(id INTEGER PRIMARY KEY, titulo TEXT, tipo_contrato TEXT, proveedor TEXT, monto REAL, estado TEXT)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS politicas(id INTEGER PRIMARY KEY, titulo TEXT, area TEXT, contenido TEXT, cumple_map TEXT, brecha TEXT)"
    )
    cur.execute(
        "CREATE TABLE IF NOT EXISTS reclamaciones(id INTEGER PRIMARY KEY, fecha TEXT, reclamante TEXT, descripcion TEXT, estado TEXT)"
    )
    cur.execute(
        """CREATE TABLE IF NOT EXISTS hallazgos(
        id INTEGER PRIMARY KEY, fecha TEXT, capitulo TEXT, titulo TEXT,
        condicion TEXT, criterio1 TEXT, criterio2 TEXT, criterio3 TEXT, criterio4 TEXT,
        causa TEXT, efecto_riesgo TEXT, recomendacion TEXT, monto REAL,
        transcripcion_textual TEXT, origen TEXT, estado TEXT DEFAULT 'Abierto')"""
    )
    cur.execute(
        """CREATE TABLE IF NOT EXISTS plan_mejoras(
        id INTEGER PRIMARY KEY, fecha TEXT, hallazgo_id INTEGER, hallazgo_titulo TEXT,
        accion_mejora TEXT, responsable TEXT, fecha_compromiso TEXT, fecha_real TEXT,
        evidencia_cumplimiento TEXT, estado_mejora TEXT DEFAULT 'Pendiente',
        porcentaje_avance INTEGER DEFAULT 0, observacion_supervisor TEXT)"""
    )
    cur.execute(
        """CREATE TABLE IF NOT EXISTS satisfaccion(
        id INTEGER PRIMARY KEY, fecha TEXT, encuestado TEXT, cargo TEXT,
        claridad_informe INTEGER, trato_auditor INTEGER, tiempo_respuesta INTEGER,
        utilidad_recomendaciones INTEGER, comentario TEXT, satisfaccion_general TEXT)"""
    )
    cur.execute(
        """CREATE TABLE IF NOT EXISTS supervision(
        id INTEGER PRIMARY KEY, fecha TEXT, supervisor TEXT, hallazgo_id INTEGER,
        mejora_id INTEGER, verificacion TEXT, cumple TEXT, evidencia_verificada TEXT,
        resultado TEXT, firma_supervisor TEXT)"""
    )

    ejemplos = [
        (
            "CAPÍTULO I - COMPRAS Y CONTRATACIONES",
            "Hallazgo No.1 - Fraccionamiento de Compras de Combustible",
            "Se verificó que el Ayuntamiento realizó durante los últimos 24 meses compras directas de combustible a una misma estación de servicio, mediante 48 facturas consecutivas por montos entre RD$ 95,000.00 y RD$ 98,500.00 cada una, sin realizar proceso de Comparación de Precios ni Licitación, pese a que el monto total ascendió a RD$ 4,650,000.00.",
            "Ley 340-06 Art.5-6 - Prohibido fraccionar compras",
            "Ley 340-06 Art.3 - Libre Participación",
            "Resolución DGCP Umbrales 2026 - Modalidad según monto",
            "",
            "Falta de planificación, ausencia de control en Compras y concentración de autorización en el Alcalde.",
            "Riesgo EXTREMO - Elusión Ley Compras, pérdida de competencia, posible colusión y sobreprecio. Daño presunto RD$ 4,650,000.00",
            "Se recomienda anular las compras fraccionadas, realizar proceso competitivo conforme a Ley 340-06, y sancionar administrativamente al Encargado de Compras y al Alcalde por autorizar fraccionamiento.",
            4650000,
            "TRANSCRIPCIÓN TEXTUAL DEL INFORME: Se verificó que el Ayuntamiento realizó durante los últimos 24 meses compras directas de combustible a una misma estación de servicio, mediante 48 facturas consecutivas por montos entre RD$ 95,000.00 y RD$ 98,500.00 cada una, sin realizar proceso de Comparación de Precios ni Licitación, pese a que el monto total ascendió a RD$ 4,650,000.00. Esta condición evidencia fraccionamiento para evadir la modalidad que correspondía.",
            "Entrevista + Compras",
        ),
        (
            "CAPÍTULO II - USO Y CONSUMO DE COMBUSTIBLE",
            "Hallazgo No.2 - Desvío de Tickets de Combustible a Familiares y Particulares",
            "Se evidenció que de 1,250 tickets emitidos, 420 tickets por valor de RD$ 1,850,000.00 fueron entregados a personas que no figuran en nómina, incluyendo 18 familiares del Alcalde y 12 familiares de Regidores, para vehículos privados que no pertenecen a la flotilla municipal, sin bitácora ni justificación de servicio.",
            "Código Penal Art.169 - Peculado / Desfalco",
            "Ley 10-04 Art.47 y 54 - Responsabilidad penal",
            "Ley 41-08 Art.80 - Conflicto de Interés",
            "Ley 176-07 Art.154 - Prohibido beneficiar familiares",
            "Asignación discrecional y verbal del Alcalde, sin manual, sin tarjetas nominativas, sin control de despacho, y falta de supervisión del Concejo.",
            "Riesgo EXTREMO - Pérdida patrimonio público, delito penal de peculado, nepotismo. Daño presunto RD$ 1,850,000.00",
            "Se recomienda cuantificar y exigir resarcimiento solidario por RD$ 1,850,000.00, prohibir tickets al portador, implementar tarjeta con chip por vehículo, y remitir al Ministerio Público por indicios de peculado.",
            1850000,
            "TRANSCRIPCIÓN TEXTUAL DEL INFORME: Se evidenció que de 1,250 tickets emitidos, 420 tickets por valor de RD$ 1,850,000.00 fueron entregados a personas que no figuran en nómina, incluyendo 18 familiares del Alcalde y 12 familiares de Regidores, para vehículos privados que no pertenecen a la flotilla municipal, sin bitácora ni justificación de servicio.",
            "Entrevista + Tickets + Nómina + JCE",
        ),
        (
            "CAPÍTULO III - OBSTRUCCIÓN Y DOCUMENTACIÓN",
            "Hallazgo No.3 - Negativa a Entregar Información y Ausencia de Documentos",
            "El Alcalde se negó a entregar las ejecuciones presupuestarias, los consumos históricos y las liquidaciones de combustible requeridas mediante Oficio No. 2025-114 de fecha 10/03/2025 y reiterado en 24/03/2025, vía Ley 200-04 de Libre Acceso, alegando que la información estaba en proceso, sin entregar documento alguno al cierre de la auditoría.",
            "Ley 10-04 Art.114 - Obstrucción a CCRD",
            "Ley 200-04 - Libre Acceso a la Información",
            "",
            "",
            "Falta de voluntad de transparentar, ausencia de archivo y posible ocultamiento de evidencia.",
            "Riesgo ALTO - Ocultamiento, impide fiscalización, limitación al alcance. Se presume conciencia de irregularidad.",
            "Se recomienda levantar Acta de Obstrucción, aplicar sanción administrativa conforme Ley 10-04 Art.114, y requerir entrega en plazo de 3 días con apercibimiento de remisión al Ministerio Público.",
            0,
            "TRANSCRIPCIÓN TEXTUAL DEL INFORME: El Alcalde se negó a entregar las ejecuciones presupuestarias, los consumos históricos y las liquidaciones de combustible requeridas mediante Oficio No. 2025-114 de fecha 10/03/2025 y reiterado en 24/03/2025, vía Ley 200-04 de Libre Acceso, alegando que la información estaba en proceso, sin entregar documento alguno al cierre de la auditoría.",
            "Oficio + Acta Obstrucción",
        ),
    ]
    fecha_hoy = datetime.datetime.now().strftime("%Y-%m-%d")
    for e in ejemplos:
        ex = cur.execute("SELECT id FROM hallazgos WHERE titulo=?", (e[1],)).fetchone()
        if not ex:
            cur.execute(
                "INSERT INTO hallazgos(fecha,capitulo,titulo,condicion,criterio1,criterio2,criterio3,criterio4,causa,efecto_riesgo,recomendacion,monto,transcripcion_textual,origen) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (fecha_hoy, *e),
            )
    con.commit()
    con.close()


init_db()

BASE = """
<!DOCTYPE html><html><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'><title>CCRD V6 Matriz Hallazgo</title>
<style>*{box-sizing:border-box}body{font-family:Arial;margin:0;background:#f0f2f5}.header{background:#0B2C4A;color:white;padding:15px}.header b{color:#FFD700}
.nav{background:white;padding:10px;display:flex;flex-wrap:wrap;gap:6px;box-shadow:0 2px 5px #ccc;position:sticky;top:0;z-index:10}.nav a{background:#0B2C4A;color:white;padding:7px 10px;border-radius:18px;text-decoration:none;font-size:11px}.nav a:hover{background:#FFD700;color:#0B2C4A}
.card{background:white;margin:12px;padding:15px;border-radius:10px;box-shadow:0 2px 5px #ddd}table{width:100%;border-collapse:collapse;font-size:12px}th{background:#0B2C4A;color:white;padding:7px}td{padding:7px;border-bottom:1px solid #eee;vertical-align:top}
input,select,textarea{width:100%;padding:8px;margin:4px 0;border:1px solid #ccc;border-radius:6px}.btn{background:#28A745;color:white;padding:9px 14px;border:none;border-radius:6px;cursor:pointer;text-decoration:none;display:inline-block}.btn-gold{background:#FFD700;color:#0B2C4A}.btn-red{background:#DC3545;color:white}.btn-blue{background:#0B2C4A;color:white}
.guia{background:#FFF8DC;border-left:4px solid #FFD700;padding:10px;font-size:13px;margin:10px 0}.transcripcion{background:#F8F9FA;border-left:4px solid #0B2C4A;padding:10px;font-style:italic;font-size:12px}
</style></head><body><div class='header'><b>CCRD • CÁMARA DE CUENTAS RD</b><br><h2 style='margin:4px 0'>SISTEMA FORENSE V6 | MATRIZ POR HALLAZGO + PLAN MEJORAS + SATISFACCIÓN + SUPERVISOR</h2><small>No se audita cuenta, se audita HECHOS - Se empieza por ENTREVISTAS → HECHOS → HALLAZGOS</small></div>
<div class='nav'><a href='/'>🏠 Dashboard</a><a href='/entrevistas'>🎤 Entrevistas → Hechos</a><a href='/hallazgos'>⚠️ Hallazgos</a><a href='/matriz'>📊 Matriz Excel</a><a href='/plan_mejoras'>🛠️ Plan Mejoras</a><a href='/satisfaccion'>😊 Satisfacción</a><a href='/supervision'>👁️ Supervisor Verificación</a><a href='/informe'>📄 Informe</a></div>
<div style='max-width:1180px;margin:auto'>{{CONTENIDO}}</div></body></html>
"""


def render(c):
    return render_template_string(BASE.replace("{{CONTENIDO}}", c))


def guia(t):
    return f"<div class='guia'>💡 <b>GUÍA:</b> {t}</div>"


# ============ DASHBOARD ============
@app.route("/")
def dash():
    db = get_db()
    total_h = db.execute("SELECT COUNT(*) c, COALESCE(SUM(monto),0) s FROM hallazgos").fetchone()
    total_m = db.execute("SELECT COUNT(*) c FROM plan_mejoras").fetchone()["c"]
    cumplidas = db.execute("SELECT COUNT(*) c FROM plan_mejoras WHERE estado_mejora='Cumplida'").fetchone()["c"]
    sat = db.execute(
        "SELECT COUNT(*) c, COALESCE(AVG((claridad_informe+trato_auditor+tiempo_respuesta+utilidad_recomendaciones)/4.0),0) prom FROM satisfaccion"
    ).fetchone()
    sup_count = db.execute("SELECT COUNT(*) c FROM supervision").fetchone()["c"]
    estado_sat = "🟢 Alta" if sat["prom"] >= 4 else ("🟡 Media" if sat["prom"] >= 3 else "🔴 Baja")
    pct_avance = round(cumplidas / total_m * 100, 1) if total_m else 0

    html = f"""
    <div class='card'><h3>📊 DASHBOARD V6 - MATRIZ + MEJORAS + SUPERVISIÓN</h3>
    <table><tr><th>Indicador</th><th>Valor</th><th>Interpretación</th></tr>
    <tr><td>Hallazgos Registrados</td><td>{total_h['c']}</td><td>Cada hallazgo = 1 fila en Matriz Excel</td></tr>
    <tr><td>Daño Presunto Total</td><td><b style='color:red'>RD$ {total_h['s']:,.2f}</b></td><td>Suma de montos por hallazgo</td></tr>
    <tr><td>Plan Mejoras</td><td>{total_m} acciones - {cumplidas} cumplidas</td><td>{pct_avance}% avance</td></tr>
    <tr><td>Satisfacción Promedio</td><td>{sat['prom']:.1f} / 5.0 ({sat['c']} encuestas)</td><td>{estado_sat}</td></tr>
    <tr><td>Verificaciones Supervisor</td><td>{sup_count}</td><td>Verificación de aplicación de mejoras</td></tr>
    </table></div>
    {guia("FLUJO CORRECTO FORENSE: 1. ENTREVISTA (no proceso) → 2. HECHO → 3. HALLAZGO con Capítulo/Título/Condición/Criterios/Causa/Riesgo/Recomendación → 4. MATRIZ EXCEL por hallazgo → 5. PLAN MEJORAS → 6. SUPERVISOR verifica si se aplicó → 7. SATISFACCIÓN.")}
    <div class='card'><h3>⚡ Acciones Rápidas</h3>
    <a href='/entrevistas/nueva' class='btn'>🎤 + Nueva Entrevista - INICIO</a>
    <a href='/hallazgos/nuevo' class='btn btn-gold'>+ Nuevo Hallazgo</a>
    <a href='/matriz' class='btn btn-blue'>📊 Ver Matriz + Descargar Excel</a>
    <a href='/plan_mejoras/nuevo' class='btn'>🛠️ + Plan Mejora</a>
    </div>"""
    return render(html)


# ============ ENTREVISTAS -> HECHOS ============
@app.route("/entrevistas")
def entrevistas():
    db = get_db()
    rows = db.execute("SELECT * FROM entrevistas ORDER BY id DESC").fetchall()
    html = guia(
        "NO SE AUDITA CUENTA, SE AUDITA HECHOS. Se empieza por ENTREVISTAS, no por levantamiento de proceso. La entrevista genera el HECHO."
    )
    html += "<div class='card'><h3>🎤 ENTREVISTAS → HECHOS</h3><a href='/entrevistas/nueva' class='btn'>+ Nueva Entrevista</a><table><tr><th>Fecha</th><th>Entrevistado</th><th>Cargo</th><th>Hecho Detectado</th><th>Transcripción</th><th>Acción</th></tr>"
    for r in rows:
        html += f"<tr><td>{r['fecha']}</td><td>{r['entrevistado']}</td><td>{r['cargo']}</td><td>{r['hecho_detectado']}</td><td>{(r['transcripcion'] or '')[:100]}...</td><td><a href='/entrevistas/borrar/{r['id']}'>🗑️</a></td></tr>"
    html += "</table></div>"
    return render(html)


@app.route("/entrevistas/nueva", methods=["GET", "POST"])
def entrev_nueva():
    db = get_db()
    if request.method == "POST":
        db.execute(
            "INSERT INTO entrevistas(fecha,entrevistado,cargo,preguntas,respuestas,hecho_detectado,transcripcion) VALUES(?,?,?,?,?,?,?)",
            (
                datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
                request.form["entrevistado"],
                request.form["cargo"],
                request.form["preguntas"],
                request.form["respuestas"],
                request.form["hecho"],
                request.form["transcripcion"],
            ),
        )
        db.commit()
        return redirect("/entrevistas")
    return render(
        """<div class='card'><h3>🎤 Nueva Entrevista - INICIO DE AUDITORÍA FORENSE</h3><form method='POST'>
    <input name='entrevistado' placeholder='Entrevistado - Ej: Juan Pérez' required><input name='cargo' placeholder='Cargo - Alcalde, Tesorero, Beneficiario, Chofer'>
    <textarea name='preguntas' placeholder='Preguntas de HECHO: ¿Quién le entregó? ¿Cuándo? ¿Para qué vehículo? ¿Quién estaba presente?'>1. ¿Quién le entregó los tickets?
2. ¿Cuándo? ¿Dónde?
3. ¿Para qué vehículo / servicio?
4. ¿Firmó recepción?
5. ¿Hay documento?</textarea>
    <textarea name='respuestas' placeholder='Respuestas TEXTUALES - Transcribir tal cual dijo'></textarea>
    <textarea name='hecho' placeholder='HECHO DETECTADO - Ej: Entrega de 3 tickets a familiar del alcalde el 15/03/2025'></textarea>
    <textarea name='transcripcion' placeholder='TRANSCRIPCIÓN TEXTUAL COMPLETA - Copiar tal cual'></textarea>
    <button class='btn'>💾 Guardar Entrevista + Generar Hecho</button></form></div>"""
    )


@app.route("/entrevistas/borrar/<int:id>")
def entrev_borrar(id):
    db = get_db()
    db.execute("DELETE FROM entrevistas WHERE id=?", (id,))
    db.commit()
    return redirect("/entrevistas")


# ============ HALLAZGOS ============
@app.route("/hallazgos")
def hallazgos():
    db = get_db()
    rows = db.execute("SELECT * FROM hallazgos ORDER BY id").fetchall()
    html = guia(
        "Cada hallazgo tiene: Capítulo, Título, Condición (qué pasó), Criterio 1,2,3,4 (cada criterio en columna distinta), Causa, Riesgo/Efecto, Recomendación, Monto, Transcripción Textual. Así sale en la Matriz Excel."
    )
    html += "<div class='card'><h3>⚠️ HALLAZGOS - Uno por Uno</h3><a href='/hallazgos/nuevo' class='btn'>+ Nuevo Hallazgo</a><a href='/matriz' class='btn btn-gold'>📊 Ver Matriz Excel</a>"
    for r in rows:
        html += f"""<div style='border:1px solid #ddd;padding:12px;margin:10px 0;border-radius:8px'>
        <b>{r['capitulo']} - {r['titulo']}</b> | Monto: RD$ {r['monto']:,.2f} | Estado: {r['estado']}<br>
        <b>Condición:</b> {r['condicion']}<br>
        <b>Criterio 1:</b> {r['criterio1']}<br><b>Criterio 2:</b> {r['criterio2']}<br><b>Criterio 3:</b> {r['criterio3']}<br><b>Criterio 4:</b> {r['criterio4']}<br>
        <b>Causa:</b> {r['causa']}<br><b>Riesgo / Efecto:</b> {r['efecto_riesgo']}<br><b>Recomendación:</b> {r['recomendacion']}<br>
        <div class='transcripcion'><b>Transcripción Textual:</b> {r['transcripcion_textual']}</div>
        <a href='/hallazgos/editar/{r['id']}'>✏️ Editar</a> | <a href='/hallazgos/borrar/{r['id']}'>🗑️ Borrar</a> | <a href='/plan_mejoras/nuevo?hallazgo_id={r['id']}'>🛠️ Crear Plan Mejora para este Hallazgo</a>
        </div>"""
    html += "</div>"
    return render(html)


@app.route("/hallazgos/nuevo", methods=["GET", "POST"])
@app.route("/hallazgos/editar/<int:id>", methods=["GET", "POST"])
def hall_edit(id=None):
    db = get_db()
    if request.method == "POST":
        vals = (
            request.form["capitulo"],
            request.form["titulo"],
            request.form["condicion"],
            request.form["criterio1"],
            request.form["criterio2"],
            request.form["criterio3"],
            request.form["criterio4"],
            request.form["causa"],
            request.form["riesgo"],
            request.form["recomendacion"],
            float(request.form["monto"] or 0),
            request.form["transcripcion"],
            request.form["origen"],
        )
        if id:
            db.execute(
                "UPDATE hallazgos SET capitulo=?,titulo=?,condicion=?,criterio1=?,criterio2=?,criterio3=?,criterio4=?,causa=?,efecto_riesgo=?,recomendacion=?,monto=?,transcripcion_textual=?,origen=? WHERE id=?",
                (*vals, id),
            )
        else:
            db.execute(
                "INSERT INTO hallazgos(fecha,capitulo,titulo,condicion,criterio1,criterio2,criterio3,criterio4,causa,efecto_riesgo,recomendacion,monto,transcripcion_textual,origen) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (datetime.datetime.now().strftime("%Y-%m-%d"), *vals),
            )
        db.commit()
        return redirect("/hallazgos")
    r = db.execute("SELECT * FROM hallazgos WHERE id=?", (id,)).fetchone() if id else None

    def v(k):
        return r[k] if r and r[k] is not None else ""

    html = f"""<div class='card'><h3>Hallazgo - Llenar tal cual dice el Informe</h3><form method='POST'>
    <input name='capitulo' placeholder='Capítulo - Ej: CAPÍTULO I - COMPRAS' value='{v("capitulo")}' required>
    <input name='titulo' placeholder='Título - Ej: Hallazgo No.1 - Fraccionamiento' value='{v("titulo")}' required>
    <textarea name='condicion' placeholder='CONDICIÓN - Qué pasó, tal cual' rows='3'>{v("condicion")}</textarea>
    <input name='criterio1' placeholder='CRITERIO 1 - Ej: Ley 340-06 Art.5-6' value='{v("criterio1")}'>
    <input name='criterio2' placeholder='CRITERIO 2 - Ej: Ley 340-06 Art.3' value='{v("criterio2")}'>
    <input name='criterio3' placeholder='CRITERIO 3 - Ej: Resolución DGCP Umbrales' value='{v("criterio3")}'>
    <input name='criterio4' placeholder='CRITERIO 4 - Si aplica, otro criterio' value='{v("criterio4")}'>
    <textarea name='causa' placeholder='CAUSA - Por qué pasó'>{v("causa")}</textarea>
    <textarea name='riesgo' placeholder='RIESGO / EFECTO - Qué riesgo generó'>{v("efecto_riesgo")}</textarea>
    <textarea name='recomendacion' placeholder='RECOMENDACIÓN - Qué se recomienda'>{v("recomendacion")}</textarea>
    <input name='monto' type='number' step='0.01' placeholder='Monto RD$' value='{v("monto")}'>
    <textarea name='transcripcion' placeholder='TRANSCRIPCIÓN TEXTUAL - Copiar tal cual dice el informe, sin resumir' rows='4'>{v("transcripcion_textual")}</textarea>
    <input name='origen' placeholder='Origen - Entrevista, Ticket, Compra' value='{v("origen")}'>
    <button class='btn'>💾 Guardar Hallazgo</button></form></div>"""
    return render(html)


@app.route("/hallazgos/borrar/<int:id>")
def hall_borrar(id):
    db = get_db()
    db.execute("DELETE FROM hallazgos WHERE id=?", (id,))
    db.commit()
    return redirect("/hallazgos")


# ============ MATRIZ - VISTA + EXCEL ============
@app.route("/matriz")
def matriz_view():
    db = get_db()
    rows = db.execute("SELECT * FROM hallazgos ORDER BY id").fetchall()
    html = guia(
        "MATRIZ POR HALLAZGO: Cada hallazgo es UNA FILA. Cada capítulo en columna distinta. Cada criterio en columna distinta (Criterio 1, 2, 3, 4). Transcripción textual en su columna. Hoja LLENADO para completar conservando datos."
    )
    html += "<div class='card'><h3>📊 MATRIZ POR HALLAZGO - Vista en Pantalla</h3><a href='/matriz/excel' class='btn'>⬇️ DESCARGAR MATRIZ EXCEL V6</a> <a href='/matriz/excel_llenado' class='btn btn-gold'>⬇️ Descargar Hoja LLENADO</a><div style='overflow-x:auto'><table><tr><th>Capítulo</th><th>Título</th><th>Condición</th><th>Criterio 1</th><th>Criterio 2</th><th>Criterio 3</th><th>Criterio 4</th><th>Causa</th><th>Riesgo / Efecto</th><th>Recomendación</th><th>Monto</th><th>Transcripción Textual</th></tr>"
    for r in rows:
        html += f"<tr><td>{r['capitulo']}</td><td>{r['titulo']}</td><td>{r['condicion']}</td><td>{r['criterio1']}</td><td>{r['criterio2']}</td><td>{r['criterio3']}</td><td>{r['criterio4']}</td><td>{r['causa']}</td><td>{r['efecto_riesgo']}</td><td>{r['recomendacion']}</td><td>RD$ {r['monto']:,.2f}</td><td>{r['transcripcion_textual']}</td></tr>"
    html += "</table></div></div>"
    return render(html)


@app.route("/matriz/excel")
@app.route("/matriz/excel_llenado")
def matriz_excel():
    if not HAS_EXCEL:
        return "Instale openpyxl: pip install openpyxl", 500
    db = get_db()
    wb = openpyxl.Workbook()

    headers = [
        "CAPÍTULO",
        "TÍTULO",
        "CONDICIÓN",
        "CRITERIO 1",
        "CRITERIO 2",
        "CRITERIO 3",
        "CRITERIO 4",
        "CAUSA",
        "RIESGO / EFECTO",
        "RECOMENDACIÓN",
        "MONTO RD$",
        "TRANSCRIPCIÓN TEXTUAL TAL CUAL",
    ]

    # HOJA 1 - MATRIZ POR HALLAZGO
    ws = wb.active
    ws.title = "Matriz por Hallazgo"
    ws.merge_cells("A1:L1")
    ws["A1"] = "CCRD - MATRIZ POR HALLAZGO - TRANSCRIPCIÓN TEXTUAL TAL CUAL DICE EL INFORME"
    ws["A1"].font = Font(bold=True, size=13, color="0B2C4A")
    ws["A1"].alignment = Alignment(horizontal="center")

    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=col, value=h)
        c.fill = PatternFill("solid", fgColor="0B2C4A")
        c.font = Font(bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 45

    row = 4
    for r in db.execute("SELECT * FROM hallazgos ORDER BY id"):
        vals = [
            r["capitulo"],
            r["titulo"],
            r["condicion"],
            r["criterio1"],
            r["criterio2"],
            r["criterio3"],
            r["criterio4"],
            r["causa"],
            r["efecto_riesgo"],
            r["recomendacion"],
            r["monto"],
            r["transcripcion_textual"],
        ]
        for col, v in enumerate(vals, start=1):
            ws.cell(row=row, column=col, value=v)
        ws.row_dimensions[row].height = 90
        row += 1

    ws.cell(row=row, column=2, value="TOTAL DAÑO PRESUNTO").font = Font(bold=True)
    ws.cell(row=row, column=11, value=f"=SUM(K4:K{row-1})").font = Font(bold=True, color="FF0000")

    for col in range(1, 13):
        ws.column_dimensions[get_column_letter(col)].width = 48
    ws.column_dimensions["C"].width =

ws.column_dimensions["C"].width = 48

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)
    
