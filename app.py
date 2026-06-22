import streamlit as st
import pandas as pd
import joblib
import time
import random
import os
import datetime
import requests
import plotly.express as px
import matplotlib.pyplot as plt
import io
from pydantic import BaseModel, Field, ValidationError

from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT

# ==========================================
# 0. PAGE CONFIGURATION AND CSS STYLING
# ==========================================
st.set_page_config(page_title="Centro Logistico Puerto San Antonio", layout="wide", initial_sidebar_state="expanded")

st.markdown("""
    <style>
    .stApp { background-color: #12121a; }
    #MainMenu {visibility: hidden;} footer {visibility: hidden;} 
    
    div[data-testid="stSidebar"] * { font-size: 15px !important; }
    div[data-testid="stRadio"] label { font-size: 16px !important; font-weight: bold; }
    
    .kpi-card { background-color: #1b1b26; border: 1px solid #2a2a3b; border-radius: 6px; padding: 15px; height: 100%; }
    .kpi-title { color: #8a8a9e; font-size: 14px; font-weight: 600; text-transform: uppercase; margin-bottom: 5px;}
    .kpi-value { color: #ffffff; font-size: 34px; font-weight: 700; line-height: 1.1; }
    .kpi-sub { color: #4CAF50; font-size: 13px; margin-top: 5px; }
    .kpi-sub.warning { color: #ffb74d; }
    .kpi-sub.danger { color: #ef5350; }
    
    button[data-baseweb="tab"] { font-size: 18px !important; font-weight: bold; }
    div[data-testid="stDataFrame"] { height: 500px !important; }
    </style>
""", unsafe_allow_html=True)

# ==========================================
# 1. STATE MANAGEMENT
# ==========================================
if 'is_running' not in st.session_state: st.session_state.is_running = False
if 'historial' not in st.session_state: st.session_state.historial = []
if 'csv_index' not in st.session_state: st.session_state.csv_index = 0
if 'data_initialized' not in st.session_state: st.session_state.data_initialized = False
if 'traffic_baseline' not in st.session_state: st.session_state.traffic_baseline = 15

# ==========================================
# 2. TRANSLATION DICTIONARY
# ==========================================
lang = st.sidebar.radio("Language / Idioma", ["English", "Español"])

t = {
    "title": "San Antonio Port - Logistic Center" if lang == "English" else "Puerto San Antonio - Centro Logístico",
    "subtitle": "Real-time Telemetry" if lang == "English" else "Telemetría Tiempo Real",
    "start_btn": "START TELEMETRY STREAM" if lang == "English" else "INICIAR FLUJO DE DATOS",
    "stop_btn": "EMERGENCY STOP" if lang == "English" else "PARADA DE EMERGENCIA",
    "reset_btn": "RESET SYSTEM" if lang == "English" else "REINICIAR SISTEMA",
    "status": "System Status" if lang == "English" else "Estado del Sistema",
    "online": "ONLINE" if lang == "English" else "EN LÍNEA",
    "offline": "STANDBY" if lang == "English" else "EN ESPERA",
    "kpi_vehicles": "Live Vehicles" if lang == "English" else "Vehículos Activos",
    "kpi_avg_turnaround": "Avg Turnaround Time" if lang == "English" else "Tiempo Medio Ciclo",
    "kpi_cost": "Financial Penalty Risk" if lang == "English" else "Riesgo Multa Financiera",
    "kpi_weather": "Live Weather" if lang == "English" else "Clima Actual",
    "chart_title": "Expected vs Total Turnaround" if lang == "English" else "Tiempo Interno vs Ciclo Total",
    "chart_title_2": "Turnaround Breakdown" if lang == "English" else "Desglose de Tiempo de Ciclo",
    "table_title": "Gate Activity Log" if lang == "English" else "Registro de Actividad en Pórtico",
    "xai_nominal": "Nominal (No Delay)" if lang == "English" else "Normal (Sin retraso)",
    "download_csv": "Download Logs (CSV)" if lang == "English" else "Descargar Registros (CSV)",
    "download_report": "Executive Report (.docx)" if lang == "English" else "Informe Ejecutivo (.docx)",
    "tab1": "Macro-Logistics (Total Flow)" if lang == "English" else "Macro-Logística (Flujo Total)",
    "tab2": "Automated Terminal Turnaround" if lang == "English" else "Operativa Interna Automatizada"
}

# ==========================================
# 3. LIVE API CLIENT & FORMATTING UTILS
# ==========================================
@st.cache_data(ttl=600) 
def obtener_clima_live():
    api_key = "84153623bbc9f86a569e09f8cf252cfc" 
    url = f"https://api.openweathermap.org/data/2.5/weather?lat=-33.5833&lon=-71.6167&appid={api_key}&lang=es"
    try:
        res = requests.get(url, timeout=5).json()
        clima_str = res['weather'][0]['main']
        if clima_str in ['Rain', 'Drizzle', 'Thunderstorm']: return "Lluvia"
        elif clima_str in ['Mist', 'Fog', 'Haze']: return "Neblina"
        else: return "Despejado"
    except:
        return "Despejado" 

def formatear_tiempo_dinamico(minutos):
    if minutos < 60:
        mins = int(minutos)
        secs = int((minutos - mins) * 60)
        return f"{mins:02d}:{secs:02d} min"
    else:
        horas = int(minutos // 60)
        mins = int((minutos % 60))
        secs = int(((minutos % 60) - mins) * 60)
        return f"{horas:02d}:{mins:02d}:{secs:02d} hrs"

def evaluar_ruta_78(retraso_min, lang):
    if retraso_min < 20:
        estado = "Low Congestion" if lang == "English" else "Baja Congestión"
    elif retraso_min <= 45:
        estado = "Normal Traffic" if lang == "English" else "Tránsito Normal"
    else:
        estado = "High Congestion" if lang == "English" else "Alta Congestión"
    return f"{estado} (+{retraso_min:.0f} min)"

def calcular_demurrage(df_hist):
    total_cost = 0
    for _, row in df_hist.iterrows():
        if row["Turnaround_Time_Raw"] > 180:
            extra_hours = (row["Turnaround_Time_Raw"] - 180) / 60
            total_cost += extra_hours * 150 
    return total_cost

# ==========================================
# 4. STATIC DATA, AI & EXPORT ENGINES
# ==========================================
class TelemetriaCamion(BaseModel):
    patente: str = Field(..., pattern=r"^[A-Z]{4}\d{2}$|^[A-Z]{2}\d{4}$")
    tipo_carga: str = Field(..., pattern="^(Contenedor_20ft|Contenedor_40ft|Granel_Solido|Granel_Liquido|Carga_Refrigerada|Vehiculos_RoRo)$")
    terminal_destino: str = Field(..., pattern="^(STI|DP_World)$")
    tipo_operacion: str = Field(..., pattern="^(Exportacion|Importacion)$")
    tiempo_carguio_minutos: int = Field(..., ge=30, le=45)

def generar_csv_industrial(ruta="telemetria_v5.csv", force_overwrite=False):
    if force_overwrite or not os.path.exists(ruta):
        datos = []
        tipos = ["Contenedor_20ft", "Contenedor_40ft", "Granel_Solido", "Granel_Liquido", "Carga_Refrigerada", "Vehiculos_RoRo"]
        for _ in range(50):
            letras = "".join(random.choices("BCDFGHJKLMNPQRSTVWXYZ", k=4))
            numeros = "".join(random.choices("0123456789", k=2))
            datos.append({
                "patente": f"{letras}{numeros}", "tipo_carga": random.choice(tipos),
                "terminal_destino": random.choice(["STI", "DP_World"]), 
                "tipo_operacion": random.choice(["Exportacion", "Importacion"]),
                "tiempo_carguio_minutos": random.randint(30, 45)
            })
        pd.DataFrame(datos).to_csv(ruta, index=False)

if not st.session_state.data_initialized:
    generar_csv_industrial(force_overwrite=True)
    st.session_state.data_initialized = True

df_fuente = pd.read_csv("telemetria_v5.csv")

@st.cache_resource
def cargar_modelo_ia():
    ruta_base = os.path.dirname(os.path.abspath(__file__))
    ruta_modelo = os.path.join(ruta_base, 'modelo_puerto_rf.joblib')
    if not os.path.exists(ruta_modelo):
        archivos_visibles = os.listdir(ruta_base)
        raise FileNotFoundError(f"No se encontró el archivo. Archivos en la carpeta:\n{archivos_visibles}")
    return joblib.load(ruta_modelo)

try:
    modelo_pipeline = cargar_modelo_ia()
except FileNotFoundError as e:
    st.error("ERROR CRÍTICO: ARCHIVO DE INTELIGENCIA ARTIFICIAL NO ENCONTRADO")
    st.warning(str(e))
    st.info("Asegúrate de que el archivo del modelo esté en esa carpeta y se llame EXACTAMENTE 'modelo_puerto_rf.joblib'")
    st.stop()
except Exception as e:
    st.error(f"ERROR DE LIBRERÍAS:\n{e}")
    st.info("SOLUCIÓN: Ejecuta: pip install scikit-learn joblib")
    st.stop()

def explicar_retraso_contrafactual(pipeline, df_features, idioma) -> str:
    base_pred = pipeline.predict(df_features)[0]
    impactos = {}
    clima_actual = df_features['clima'].iloc[0]
    
    if clima_actual != 'Despejado':
        df_test = df_features.copy()
        df_test['clima'] = 'Despejado'
        clima_str = clima_actual if idioma == "Español" else clima_actual.replace("Lluvia", "Rain").replace("Neblina", "Fog")
        lbl = f"Clima: {clima_str}" if idioma == "Español" else f"Weather: {clima_str}"
        impactos[lbl] = base_pred - pipeline.predict(df_test)[0]
        
    if df_features['camiones_en_patio'].iloc[0] > 60:
        df_test = df_features.copy()
        df_test['camiones_en_patio'] = 30
        lbl = "Saturación de Patio" if idioma == "Español" else "Yard Saturation"
        impactos[lbl] = base_pred - pipeline.predict(df_test)[0]
        
    if not impactos or max(impactos.values()) < 5: return t["xai_nominal"]
    return max(impactos, key=impactos.get)

def generar_reporte_word(df_hist, lang):
    doc = Document()
    
    title = "Executive Logistics Report - San Antonio Port" if lang == "English" else "Informe Ejecutivo Logístico - Puerto San Antonio"
    heading = doc.add_heading(title, 0)
    heading.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    avg_time = df_hist["Turnaround_Time_Raw"].mean()
    sla_compliance = (len(df_hist[df_hist['Turnaround_Time_Raw'] < 200]) / len(df_hist) * 100)
    total_penalty = calcular_demurrage(df_hist)
    
    retrasos = df_hist[df_hist["Delay Reason"] != t["xai_nominal"]]["Delay Reason"]
    retraso_comun = retrasos.mode()[0] if not retrasos.empty else ("Ninguno" if lang=="Español" else "None")
    clima_comun = df_hist["Weather_Raw"].mode()[0] if not df_hist.empty else "N/A"
    
    if lang == "English": clima_comun = clima_comun.replace("Despejado", "Clear").replace("Neblina", "Fog").replace("Lluvia", "Rain")
    
    total_export = len(df_hist[df_hist["Operation_Raw"] == "Exportacion"])
    total_import = len(df_hist[df_hist["Operation_Raw"] == "Importacion"])
    if total_export == 0 and total_import == 0: total_export, total_import = 1, 1

    doc.add_heading("Key Performance Indicators (KPIs)" if lang == "English" else "Indicadores Clave (KPIs)", level=1)
    if lang == "English":
        doc.add_paragraph(f"Total Vehicles Processed: {len(df_hist)} Units")
        doc.add_paragraph(f"Average Turnaround Time: {formatear_tiempo_dinamico(avg_time)}")
        doc.add_paragraph(f"Estimated Financial Penalty: ${total_penalty:,.2f} USD")
        doc.add_paragraph(f"SLA Compliance (<200m): {sla_compliance:.1f}%")
        doc.add_paragraph(f"Predominant Weather: {clima_comun}")
    else:
        doc.add_paragraph(f"Total Vehículos Procesados: {len(df_hist)} Unidades")
        doc.add_paragraph(f"Tiempo de Ciclo Promedio: {formatear_tiempo_dinamico(avg_time)}")
        doc.add_paragraph(f"Riesgo Estimado de Multa: ${total_penalty:,.2f} USD")
        doc.add_paragraph(f"Cumplimiento SLA (<200m): {sla_compliance:.1f}%")
        doc.add_paragraph(f"Clima Predominante: {clima_comun}")
        
    doc.add_heading("Operational Breakdown" if lang == "English" else "Desglose Operativo", level=1)
    
    fig, ax = plt.subplots(figsize=(4, 4))
    labels = ['Import', 'Export'] if lang == "English" else ['Importación', 'Exportación']
    ax.pie([total_import, total_export], labels=labels, autopct='%1.1f%%', startangle=90, colors=['#00bcd4', '#ffb74d'])
    ax.axis('equal')
    img_stream_pie = io.BytesIO()
    plt.savefig(img_stream_pie, format='png', bbox_inches='tight', dpi=120)
    img_stream_pie.seek(0)
    doc.add_picture(img_stream_pie, width=Inches(4.0))
    plt.close(fig) 
    
    doc.add_heading("Shift Summary & Economic Impact" if lang == "English" else "Resumen del Turno e Impacto Económico", level=1)
    if lang == "English":
        doc.add_paragraph(f"During this window, the gateway processed {len(df_hist)} vehicles. Operations were divided into {total_import} unloading (Import) and {total_export} loading (Export) tasks. The AI detected that the primary factor causing operational delays was: {retraso_comun}.")
        doc.add_paragraph(f"Economic Analysis: These operational bottlenecks directly translated into an estimated economic impact of ${total_penalty:,.2f} USD in simulated demurrage penalties due to SLA breaches, affecting the overall efficiency of the automated terminal.")
    else:
        doc.add_paragraph(f"Durante esta ventana operativa, el pórtico procesó {len(df_hist)} vehículos. Las operaciones se dividieron en {total_import} de descarga (Importación) y {total_export} de carga (Exportación). La Inteligencia Artificial detectó que el factor principal causante de retrasos operativos fue: {retraso_comun}.")
        doc.add_paragraph(f"Análisis Económico: Estos cuellos de botella operativos se tradujeron directamente en un impacto económico estimado de ${total_penalty:,.2f} USD en multas simuladas por incumplimiento de Acuerdos de Nivel de Servicio (SLA), afectando la eficiencia global del terminal automatizado.")

    doc.add_heading("Vehicle Log Data" if lang == "English" else "Registro Detallado de Vehículos", level=1)
    
    table = doc.add_table(rows=1, cols=7)
    table.style = 'Light Shading Accent 1'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "Plate" if lang == "English" else "Patente"
    hdr_cells[1].text = "Operation" if lang == "English" else "Operación"
    hdr_cells[2].text = "Cargo" if lang == "English" else "Cargamento"
    hdr_cells[3].text = "Terminal"
    hdr_cells[4].text = "Delay Reason" if lang == "English" else "Motivo Retraso"
    hdr_cells[5].text = "Port Time" if lang == "English" else "Tiempo Interno"
    hdr_cells[6].text = "Turnaround" if lang == "English" else "Ciclo Total"
    
    for _, row in df_hist.iterrows():
        row_cells = table.add_row().cells
        row_cells[0].text = str(row["Plate"])
        row_cells[1].text = str(row["Operation"])
        row_cells[2].text = str(row["Cargo"])
        row_cells[3].text = str(row["Terminal"])
        row_cells[4].text = str(row["Delay Reason"])
        row_cells[5].text = str(row["Port Time (Formatted)"])
        row_cells[6].text = str(row["Turnaround Time (Formatted)"])

    doc_stream = io.BytesIO()
    doc.save(doc_stream)
    doc_stream.seek(0)
    return doc_stream.getvalue()

# ==========================================
# 5. MAIN UI STRUCTURE
# ==========================================
st.markdown(f"<h1 style='color: white; margin-top: -30px;'>{t['title']}</h1>", unsafe_allow_html=True)
st.markdown(f"<p style='color: #8a8a9e; margin-bottom: 20px;'>{t['subtitle']}</p>", unsafe_allow_html=True)

col_btn1, col_btn2, col_btn3 = st.columns(3)
with col_btn1:
    if st.button(t["start_btn"], type="primary", use_container_width=True): st.session_state.is_running = True
with col_btn2:
    if st.button(t["stop_btn"], use_container_width=True): st.session_state.is_running = False
with col_btn3:
    if st.button(t["reset_btn"], use_container_width=True):
        st.session_state.is_running = False
        st.session_state.historial = []
        st.session_state.csv_index = 0
        st.session_state.data_initialized = False
        st.session_state.traffic_baseline = 15
        st.rerun()

st.markdown("---")

# ==========================================
# 6. SIDEBAR CONTROLS
# ==========================================
estado_color = "#4CAF50" if st.session_state.is_running else "#ef5350"
estado_texto = t["online"] if st.session_state.is_running else t["offline"]

st.sidebar.markdown("### Telemetry Monitor")
st.sidebar.markdown(f"""
<div style='color:#8a8a9e; line-height: 1.8;'>
    <b>{t['status']}:</b> <span style='color:{estado_color}; font-weight:bold;'>{estado_texto}</span><br>
    <b>API Weather:</b> <span style='color:#00bcd4;'>CONNECTED</span><br>
    <b>Queue Pointer:</b> ROW {st.session_state.csv_index} / 50
</div>
""", unsafe_allow_html=True)

if len(st.session_state.historial) > 0:
    st.sidebar.markdown("---")
    st.sidebar.markdown("#### Data Export" if lang == "English" else "#### Exportación")
    
    df_export = pd.DataFrame(st.session_state.historial)
    csv_data = df_export.to_csv(index=False).encode('utf-8')
    st.sidebar.download_button(label=t["download_csv"], data=csv_data, file_name="telemetria_export.csv", mime="text/csv", use_container_width=True)
    
    reporte_docx = generar_reporte_word(df_export, lang)
    st.sidebar.download_button(label=t["download_report"], data=reporte_docx, file_name="Executive_Report.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)

# ==========================================
# 7. ASYNCHRONOUS PROCESSING
# ==========================================
clima_live = obtener_clima_live()

if st.session_state.is_running and st.session_state.csv_index < len(df_fuente):
    fila = df_fuente.iloc[st.session_state.csv_index]
    st.session_state.csv_index += 1
    
    try:
        registro_sanitizado = TelemetriaCamion(**fila.to_dict())
        datos_seguros = registro_sanitizado.model_dump()
        
        hora_live = datetime.datetime.now().hour
        camiones_patio_simulados = random.randint(20, 150)
        
        df_modelo = pd.DataFrame([{
            "terminal_destino": datos_seguros["terminal_destino"],
            "tipo_operacion": datos_seguros["tipo_operacion"],
            "tiempo_carguio_minutos": datos_seguros["tiempo_carguio_minutos"],
            "hora_llegada": hora_live,
            "camiones_en_patio": camiones_patio_simulados,
            "clima": clima_live
        }])
        
        tiempo_puerto = modelo_pipeline.predict(df_modelo)[0]
        
        cargamento = datos_seguros["tipo_carga"]
        if cargamento in ["Granel_Solido", "Granel_Liquido"]: tiempo_puerto += 45
        elif cargamento == "Carga_Refrigerada": tiempo_puerto += 25
        elif cargamento == "Vehiculos_RoRo": tiempo_puerto -= 15
            
        traffic_drift = random.randint(-2, 2)
        st.session_state.traffic_baseline += traffic_drift
        
        if clima_live == "Lluvia":
            st.session_state.traffic_baseline = max(25, min(st.session_state.traffic_baseline, 80))
        else:
            st.session_state.traffic_baseline = max(5, min(st.session_state.traffic_baseline, 45))
            
        retraso_carretera_puro = st.session_state.traffic_baseline
        estado_acceso = evaluar_ruta_78(retraso_carretera_puro, lang)
        
        lead_time_total = tiempo_puerto + retraso_carretera_puro
        
        causa_base = explicar_retraso_contrafactual(modelo_pipeline, df_modelo, lang)
        if "Saturación" in causa_base or "Saturation" in causa_base:
            lbl_trucks = "camiones" if lang == "Español" else "trucks"
            causa_extendida = f"{causa_base} ({camiones_patio_simulados} {lbl_trucks})"
        else:
            causa_extendida = causa_base

        op_str = datos_seguros["tipo_operacion"]
        if lang == "English": op_str = op_str.replace("Exportacion", "Export").replace("Importacion", "Import")
        
        carg_str = cargamento.replace('_', ' ')
        if lang == "English":
            carg_str = carg_str.replace("Contenedor", "Container").replace("Granel Solido", "Solid Bulk").replace("Granel Liquido", "Liquid Bulk").replace("Carga Refrigerada", "Reefer Cargo").replace("Vehiculos RoRo", "Ro-Ro Vehicles")
            
        weather_str = clima_live
        if lang == "English": weather_str = weather_str.replace("Despejado", "Clear").replace("Neblina", "Fog").replace("Lluvia", "Rain")

        st.session_state.historial.append({
            "Time": pd.Timestamp.now().strftime("%H:%M:%S"),
            "Plate": datos_seguros["patente"],
            "Operation_Raw": datos_seguros["tipo_operacion"],
            "Operation": op_str,
            "Cargo": carg_str,
            "Terminal": datos_seguros["terminal_destino"],
            "Weather_Raw": clima_live,
            "Weather": weather_str,
            "Yard Trucks": camiones_patio_simulados,
            "Access Status": estado_acceso,
            "Delay Reason": causa_extendida,
            "Port_Time_Raw": float(tiempo_puerto),
            "Turnaround_Time_Raw": float(lead_time_total),
            "Port Time (Formatted)": formatear_tiempo_dinamico(tiempo_puerto),
            "Turnaround Time (Formatted)": formatear_tiempo_dinamico(lead_time_total)
        })
    except Exception as e:
        st.sidebar.error(f"Row error: {e}")

# ==========================================
# 8. TABS & DASHBOARD RENDERING
# ==========================================
if len(st.session_state.historial) > 0:
    df_historial = pd.DataFrame(st.session_state.historial)
    avg_lead_time_raw = df_historial["Turnaround_Time_Raw"].mean()
    riesgo_financiero = calcular_demurrage(df_historial)
    clima_ui = df_historial["Weather"].iloc[-1]
    
    tab1, tab2 = st.tabs([t["tab1"], t["tab2"]])
    
    # ----------------------------------------------------
    # TAB 1: MACRO-LOGISTICS (HIGHWAY + PORT)
    # ----------------------------------------------------
    with tab1:
        c1, c2, c3, c4 = st.columns(4)
        with c1: st.markdown(f"""<div class="kpi-card"><div class="kpi-title">{t['kpi_vehicles']}</div><div class="kpi-value">{len(df_historial)}</div></div>""", unsafe_allow_html=True)
        with c2: st.markdown(f"""<div class="kpi-card"><div class="kpi-title">{t['kpi_avg_turnaround']}</div><div class="kpi-value" style="font-size:26px; padding-top:8px;">{formatear_tiempo_dinamico(avg_lead_time_raw)}</div></div>""", unsafe_allow_html=True)
        with c3: st.markdown(f"""<div class="kpi-card"><div class="kpi-title">{t['kpi_cost']}</div><div class="kpi-value" style="font-size:26px; padding-top:8px; color: #ef5350;">${riesgo_financiero:,.0f} USD</div></div>""", unsafe_allow_html=True)
        with c4: st.markdown(f"""<div class="kpi-card"><div class="kpi-title">{t['kpi_weather']}</div><div class="kpi-value" style="font-size:26px; padding-top:8px; color: #00bcd4;">{clima_ui}</div></div>""", unsafe_allow_html=True)
        
        st.markdown("<br>", unsafe_allow_html=True)

        col_chart, col_table = st.columns([1.3, 1.2])
        with col_chart:
            st.markdown(f"<h4 style='color: #d8d8e6;'>{t['chart_title']}</h4>", unsafe_allow_html=True)
            if len(df_historial) > 1:
                lbl_port = "Tiempo Interno (Min)" if lang == "Español" else "Internal Time (Min)"
                lbl_lead = "Tiempo de Ciclo Total (Min)" if lang == "Español" else "Total Turnaround Time (Min)"
                lbl_highway = "Retraso Carretera (Min)" if lang == "Español" else "Highway Delay (Min)"
                
                df_plot = df_historial.rename(columns={"Port_Time_Raw": lbl_port, "Turnaround_Time_Raw": lbl_lead})
                fig = px.line(df_plot.tail(15), x="Time", y=[lbl_port, lbl_lead], color_discrete_sequence=["#00bcd4", "#ffb74d"])
                fig.update_layout(template="plotly_dark", paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(27,27,38,1)', margin=dict(l=0, r=0, t=10, b=0), xaxis_title=None, yaxis_title="Minutes", legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1), legend_title=None)
                st.plotly_chart(fig, use_container_width=True, config={'displayModeBar': False})
                
                st.markdown(f"<h4 style='color: #d8d8e6; margin-top: 15px;'>{t['chart_title_2']}</h4>", unsafe_allow_html=True)
                df_plot[lbl_highway] = df_plot[lbl_lead] - df_plot[lbl_port]
                fig2 = px.bar(df_plot.tail(15), x="Time", y=[lbl_port, lbl_highway], color_discrete_sequence=["#00bcd4", "#e91e63"])
                fig2.update_layout(template="plotly_dark", paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(27,27,38,1)', margin=dict(l=0, r=0, t=10, b=0), xaxis_title=None, yaxis_title="Minutes", legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1), legend_title=None)
                st.plotly_chart(fig2, use_container_width=True, config={'displayModeBar': False})
            else:
                st.markdown("<div style='height: 300px; display: flex; align-items: center; justify-content: center; color: #8a8a9e; background-color: #1b1b26;'>Awaiting data...</div>", unsafe_allow_html=True)

        with col_table:
            st.markdown(f"<h4 style='color: #d8d8e6;'>{t['table_title']}</h4>", unsafe_allow_html=True)
            
            f_col1, f_col2 = st.columns(2)
            terminales_disp = ["All"] + list(df_historial["Terminal"].unique())
            operaciones_disp = ["All"] + list(df_historial["Operation"].unique())
            
            filtro_term = f_col1.selectbox("Filter Terminal:" if lang == "English" else "Filtrar Terminal:", terminales_disp)
            filtro_op = f_col2.selectbox("Filter Operation:" if lang == "English" else "Filtrar Operación:", operaciones_disp)
            
            df_mostrar = df_historial.copy()
            if filtro_term != "All": df_mostrar = df_mostrar[df_mostrar["Terminal"] == filtro_term]
            if filtro_op != "All": df_mostrar = df_mostrar[df_mostrar["Operation"] == filtro_op]
            
            df_mostrar = df_mostrar[["Time", "Plate", "Operation", "Cargo", "Terminal", "Access Status", "Delay Reason", "Turnaround Time (Formatted)"]].tail(20).iloc[::-1]
            if lang == "Español":
                df_mostrar = df_mostrar.rename(columns={"Time": "Hora", "Plate": "Patente", "Operation": "Operación", "Cargo": "Cargamento", "Access Status": "Estado Accesos (Ruta 78)", "Delay Reason": "Motivo Retraso", "Turnaround Time (Formatted)": "Tiempo de Ciclo Total"})
            st.dataframe(df_mostrar, hide_index=True, use_container_width=True)

    # ----------------------------------------------------
    # TAB 2: TERMINAL TURNAROUND
    # ----------------------------------------------------
    with tab2:
        st.markdown("<br>", unsafe_allow_html=True)
        rubric_text = "Predicción del tiempo exacto que un camión tardará en ingresar, cargar y salir de un terminal portuario automatizado." if lang == "Español" else "Prediction of the exact time a truck will take to enter, load, and exit the automated port terminal."
        st.info(rubric_text)
        
        vehiculos_disponibles = df_historial["Plate"].tolist()[::-1] 
        patente_seleccionada = st.selectbox("Select Vehicle for Audit:" if lang == "English" else "Seleccione Vehículo a Auditar:", vehiculos_disponibles)
        
        target_truck = df_historial[df_historial["Plate"] == patente_seleccionada].iloc[0]
        
        st.markdown(f"### Vehicle Audit: **{target_truck['Plate']}** ({target_truck['Operation']} | {target_truck['Cargo']})")
        
        total_port_mins = target_truck['Port_Time_Raw']
        ingreso_mins = total_port_mins * 0.15 
        carga_mins = total_port_mins * 0.65   
        salida_mins = total_port_mins * 0.20  
        
        col_t1, col_t2, col_t3, col_t4 = st.columns(4)
        col_t1.metric("1. Gate Entry & Security" if lang=="English" else "1. Ingreso y Seguridad", formatear_tiempo_dinamico(ingreso_mins))
        col_t2.metric(f"2. {target_truck['Operation']}" if lang=="English" else f"2. Operación ({target_truck['Operation']})", formatear_tiempo_dinamico(carga_mins))
        col_t3.metric("3. Clearance & Exit" if lang=="English" else "3. Despacho y Salida", formatear_tiempo_dinamico(salida_mins))
        col_t4.metric("TOTAL TERMINAL TIME" if lang=="English" else "TIEMPO TOTAL TERMINAL", target_truck['Port Time (Formatted)'])
        
        st.markdown("---")
        xai_title = "AI Diagnostic Rationale" if lang == "English" else "Razonamiento de Diagnóstico IA (XAI)"
        st.markdown(f"#### {xai_title}")
        if target_truck["Delay Reason"] == t["xai_nominal"]:
            st.success("The predictive model calculates standard turnaround times. No internal bottlenecks or weather anomalies detected." if lang == "English" else "El modelo predictivo calcula tiempos de ciclo estándar. No se detectan cuellos de botella internos ni anomalías climáticas.")
        else:
            st.warning(f"**Bottleneck Detected / Cuello de Botella Detectado:** {target_truck['Delay Reason']}\n\nThe mathematical model has artificially extended the estimated turnaround time because the current real-time variables indicate structural or environmental limitations within the terminal operations." if lang == "English" else f"**Cuello de Botella Detectado:** {target_truck['Delay Reason']}\n\nEl modelo matemático ha extendido el tiempo de ciclo estimado debido a que las variables en tiempo real indican limitaciones estructurales o ambientales en la operativa del terminal.")

else:
    st.info("System Standby. Telemetry log is empty. Press 'Start'." if lang == "English" else "Sistema en espera. Registro vacío. Presiona 'Iniciar Flujo de Datos'.")

# ==========================================
# 9. ASYNCHRONOUS TRIGGER EVENT
# ==========================================
if st.session_state.is_running and st.session_state.csv_index < len(df_fuente):
    time.sleep(5) 
    st.rerun() 
elif st.session_state.csv_index >= len(df_fuente) and st.session_state.is_running:
    st.session_state.is_running = False
    st.warning("Simulation of 50 trucks completed." if lang == "English" else "Simulación de 50 camiones completada.")