# Basa94_Sistema_Auditoria_Especial_Forense - VERSIÓN STREAMLIT
# Este archivo es SOLO para Streamlit Cloud
# No se audita cuenta, se audita HECHOS - Se empieza por ENTREVISTAS
import streamlit as st
import pandas as pd
import io
from datetime import datetime

st.set_page_config(page_title="Basa94 - Auditoría Especial Forense", layout="wide", page_icon="⚖️")

st.markdown("""
# ⚖️ Basa94_Sistema_Auditoria_Especial_Forense
### CCRD - Cámara de Cuentas RD | Auditoría Especial Forense
**No se audita cuenta, se audita HECHOS. Se empieza por ENTREVISTAS → HECHOS → HALLAZGOS**
""")

# --- Inicializar datos en sesión ---
if 'hallazgos' not in st.session_state:
    st.session_state.hallazgos = pd.DataFrame([
        {"Capítulo": "CAPÍTULO I - COMPRAS", "Título": "Hallazgo No.1 - Fraccionamiento Combustible",
         "Condición": "Se verificó 48 facturas consecutivas de RD$ 95,000 a RD$ 98,500 a mismo proveedor, total RD$ 4,650,000 sin Comparación ni Licitación.",
         "Criterio 1": "Ley 340-06 Art.5-6 - Prohibido fraccionar", "Criterio 2": "Ley 340-06 Art.3 - Libre Participación",
         "Criterio 3": "Resolución DGCP Umbrales 2026", "Criterio 4": "",
         "Causa": "Falta planificación y concentración autorización en Alcalde",
         "Riesgo / Efecto": "Riesgo EXTREMO - Elusión Ley Compras, posible colusión",
         "Recomendación": "Anular compras, proceso competitivo, sancionar Enc. Compras y Alcalde",
         "Monto RD$": 4650000,
         "Transcripción Textual": "TRANSCRIPCIÓN TEXTUAL: Se verificó que el Ayuntamiento realizó durante 24 meses compras directas de combustible a una misma estación mediante 48 facturas consecutivas por montos entre RD$ 95,000 y RD$ 98,500, sin Comparación ni Licitación, total RD$ 4,650,000."},
        {"Capítulo": "CAPÍTULO II - COMBUSTIBLE", "Título": "Hallazgo No.2 - Desvío Tickets a Familiares",
         "Condición": "De 1,250 tickets, 420 por RD$ 1,850,000 entregados a no nómina, 18 familiares Alcalde, 12 familiares Regidores, vehículos privados.",
         "Criterio 1": "Código Penal Art.169 - Peculado", "Criterio 2": "Ley 10-04 Art.47 y 54 - Responsabilidad penal",
         "Criterio 3": "Ley 41-08 Art.80 - Conflicto Interés", "Criterio 4": "Ley 176-07 Art.154 - Prohibido beneficiar familiares",
         "Causa": "Asignación verbal Alcalde, sin manual, sin tarjeta nominativa",
         "Riesgo / Efecto": "Riesgo EXTREMO - Pérdida patrimonio, delito peculado, nepotismo",
         "Recomendación": "Resarcimiento RD$ 1,850,000, tarjeta chip por vehículo, remitir MP",
         "Monto RD$": 1850000,
         "Transcripción Textual": "TRANSCRIPCIÓN TEXTUAL: Se evidenció que de 1,250 tickets emitidos, 420 tickets por valor de RD$ 1,850,000 fueron entregados a personas que no figuran en nómina, incluyendo 18 familiares del Alcalde y 12 familiares de Regidores."},
        {"Capítulo": "CAPÍTULO III - OBSTRUCCIÓN", "Título": "Hallazgo No.3 - Negativa Entregar Información",
         "Condición": "Alcalde se negó a entregar ejecuciones, consumos y liquidaciones requeridas Oficio 2025-114 del 10/03/2025, reiterado 24/03/2025 vía Ley 200-04.",
         "Criterio 1": "Ley 10-04 Art.114 - Obstrucción CCRD", "Criterio 2": "Ley 200-04 - Libre Acceso Información",
         "Criterio 3": "", "Criterio 4": "",
         "Causa": "Falta voluntad transparentar, ausencia archivo",
         "Riesgo / Efecto": "Riesgo ALTO - Ocultamiento, impide fiscalización",
         "Recomendación": "Acta Obstrucción, sanción Art.114, requerir entrega en 3 días",
         "Monto RD$": 0,
         "Transcripción Textual": "TRANSCRIPCIÓN TEXTUAL: El Alcalde se negó a entregar las ejecuciones presupuestarias, consumos históricos y liquidaciones requeridas mediante Oficio 2025-114 de fecha 10/03/2025 y reiterado en 24/03/2025, vía Ley 200-04."},
    ])

if 'mejoras' not in st.session_state:
    st.session_state.mejoras = pd.DataFrame(columns=["Hallazgo", "Acción Mejora", "Responsable", "Fecha Compromiso", "Estado", "% Avance", "Obs. Supervisor"])

if 'satisfaccion' not in st.session_state:
    st.session_state.satisfaccion = pd.DataFrame(columns=["Encuestado", "Claridad", "Trato", "Tiempo", "Utilidad", "General", "Comentario"])

# --- Menú ---
menu = st.sidebar.radio("MENÚ BASA94", ["🏠 Dashboard", "🎤 Entrevistas → Hechos", "⚠️ Hallazgos", "📊 Matriz Excel", "🛠️ Plan Mejoras", "😊 Satisfacción", "👁️ Supervisor"])

if menu == "🏠 Dashboard":
    st.subheader("📊 Dashboard Basa94")
    total = st.session_state.hallazgos["Monto RD$"].sum()
    c1, c2, c3 = st.columns(3)
    c1.metric("Hallazgos", len(st.session_state.hallazgos))
    c2.metric("Daño Presunto", f"RD$ {total:,.2f}")
    c3.metric("Mejoras", len(st.session_state.mejoras))
    st.info("FLUJO FORENSE CORRECTO: 1. ENTREVISTA → 2. HECHO → 3. HALLAZGO → 4. MATRIZ EXCEL → 5. PLAN MEJORAS → 6. SUPERVISOR VERIFICA")
    st.dataframe(st.session_state.hallazgos[["Capítulo", "Título", "Monto RD$"]], use_container_width=True)

elif menu == "🎤 Entrevistas → Hechos":
    st.subheader("🎤 Entrevista - INICIO DE AUDITORÍA FORENSE")
    st.warning("NO se audita cuenta, se audita HECHOS. NO se empieza por levantamiento de proceso. Se empieza por ENTREVISTAS.")
    with st.form("entrevista"):
        entrevistado = st.text_input("Entrevistado")
        cargo = st.text_input("Cargo - Alcalde, Tesorero, Beneficiario, Chofer")
        preguntas = st.text_area("Preguntas de HECHO", "1. ¿Quién le entregó los tickets?\n2. ¿Cuándo? ¿Dónde?\n3. ¿Para qué vehículo?\n4. ¿Firmó recepción?")
        respuestas = st.text_area("Respuestas TEXTUALES - Tal cual dijo")
        hecho = st.text_area("HECHO DETECTADO")
        transcripcion = st.text_area("TRANSCRIPCIÓN TEXTUAL COMPLETA")
        if st.form_submit_button("💾 Guardar Entrevista + Generar Hecho"):
            st.success(f"✅ Entrevista de {entrevistado} guardada. Hecho: {hecho}")

elif menu == "⚠️ Hallazgos":
    st.subheader("⚠️ Hallazgos - Uno por Uno")
    with st.form("hallazgo"):
        capitulo = st.text_input("Capítulo - Ej: CAPÍTULO I - COMPRAS")
        titulo = st.text_input("Título - Ej: Hallazgo No.1 - Fraccionamiento")
        condicion = st.text_area("CONDICIÓN - Qué pasó, tal cual")
        col1, col2 = st.columns(2)
        crit1 = col1.text_input("CRITERIO 1")
        crit2 = col2.text_input("CRITERIO 2")
        crit3 = col1.text_input("CRITERIO 3")
        crit4 = col2.text_input("CRITERIO 4")
        causa = st.text_area("CAUSA - Por qué pasó")
        riesgo = st.text_area("RIESGO / EFECTO")
        recom = st.text_area("RECOMENDACIÓN")
        monto = st.number_input("Monto RD$", min_value=0.0)
        trans = st.text_area("TRANSCRIPCIÓN TEXTUAL - Tal cual dice el informe")
        if st.form_submit_button("💾 Guardar Hallazgo"):
            nuevo = pd.DataFrame([{"Capítulo": capitulo, "Título": titulo, "Condición": condicion, "Criterio 1": crit1, "Criterio 2": crit2, "Criterio 3": crit3, "Criterio 4": crit4, "Causa": causa, "Riesgo / Efecto": riesgo, "Recomendación": recom, "Monto RD$": monto, "Transcripción Textual": trans}])
            st.session_state.hallazgos = pd.concat([st.session_state.hallazgos, nuevo], ignore_index=True)
            st.success("Hallazgo guardado")
    st.dataframe(st.session_state.hallazgos, use_container_width=True)

elif menu == "📊 Matriz Excel":
    st.subheader("📊 Matriz por Hallazgo - Cada Criterio en Columna Distinta")
    st.dataframe(st.session_state.hallazgos, use_container_width=True)
    # Descargar Excel
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        st.session_state.hallazgos.to_excel(writer, sheet_name="Matriz por Hallazgo", index=False)
        # Hoja LLENADO - con datos + filas vacías
        llenado = pd.concat([st.session_state.hallazgos, pd.DataFrame([{"Capítulo": "[Nuevo Hallazgo - Complete aquí]"}]*20)], ignore_index=True)
        llenado.to_excel(writer, sheet_name="LLENADO - Completar", index=False)
        st.session_state.mejoras.to_excel(writer, sheet_name="Plan de Mejoras", index=False)
        st.session_state.satisfaccion.to_excel(writer, sheet_name="Satisfacción", index=False)
    st.download_button("⬇️ DESCARGAR MATRIZ EXCEL BASA94", data=buffer.getvalue(), file_name="Matriz_Basa94_Auditoria_Forense.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

elif menu == "🛠️ Plan Mejoras":
    st.subheader("🛠️ Plan de Mejoras a Corregir")
    with st.form("mejora"):
        hall = st.selectbox("Hallazgo", st.session_state.hallazgos["Título"].tolist() if len(st.session_state.hallazgos)>0 else ["Sin hallazgos"])
        accion = st.text_area("Acción de Mejora - Qué se va a corregir")
        resp = st.text_input("Responsable")
        fecha = st.date_input("Fecha Compromiso")
        estado = st.selectbox("Estado", ["Pendiente", "En Proceso", "Cumplida", "No Cumplida"])
        avance = st.slider("% Avance", 0, 100, 0)
        obs = st.text_area("Observación Supervisor")
        if st.form_submit_button("💾 Guardar Mejora"):
            nuevo = pd.DataFrame([{"Hallazgo": hall, "Acción Mejora": accion, "Responsable": resp, "Fecha Compromiso": str(fecha), "Estado": estado, "% Avance": avance, "Obs. Supervisor": obs}])
            st.session_state.mejoras = pd.concat([st.session_state.mejoras, nuevo], ignore_index=True)
            st.success("Mejora guardada")
    st.dataframe(st.session_state.mejoras, use_container_width=True)

elif menu == "😊 Satisfacción":
    st.subheader("😊 Reporte de Satisfacción")
    with st.form("sat"):
        enc = st.text_input("Encuestado")
        claridad = st.slider("Claridad Informe", 1, 5, 5)
        trato = st.slider("Trato Auditor", 1, 5, 5)
        tiempo = st.slider("Tiempo Respuesta", 1, 5, 5)
        utilidad = st.slider("Utilidad Recomendaciones", 1, 5, 5)
        general = st.selectbox("Satisfacción General", ["Muy Satisfecho", "Satisfecho", "Neutral", "Insatisfecho"])
        coment = st.text_area("Comentario")
        if st.form_submit_button("💾 Guardar Encuesta"):
            nuevo = pd.DataFrame([{"Encuestado": enc, "Claridad": claridad, "Trato": trato, "Tiempo": tiempo, "Utilidad": utilidad, "General": general, "Comentario": coment}])
            st.session_state.satisfaccion = pd.concat([st.session_state.satisfaccion, nuevo], ignore_index=True)
            st.success("Encuesta guardada")
    st.dataframe(st.session_state.satisfaccion, use_container_width=True)

elif menu == "👁️ Supervisor":
    st.subheader("👁️ Supervisor - Verificación y Aplicación de Mejoras")
    st.info("El supervisor verifica en campo si la mejora realmente se aplicó. No basta decir que se hizo, debe verificar evidencia.")
    supervisor = st.text_input("Nombre Supervisor - Ej: Lic. Pedro Baldera")
    verificacion = st.text_area("QUÉ VERIFICÓ - Ej: Visité estación, verifiqué GPS, revisé manual firmado")
    cumple = st.selectbox("¿Cumple?", ["SI", "NO", "PARCIAL"])
    evidencia = st.text_input("Evidencia Verificada - Foto, documento, acta")
    resultado = st.text_area("RESULTADO")
    if st.button("✅ Registrar Verificación Supervisor"):
        st.success(f"✅ Verificación de {supervisor} registrada. Cumple: {cumple}. Resultado: {resultado}")
