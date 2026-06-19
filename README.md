import streamlit as st
import pandas as pd
from datetime import datetime
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email.utils import formatdate
from email import encoders
import os
from pathlib import Path

# Configuración de la página
st.set_page_config(
    page_title="Seguimiento de Obra",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilos personalizados
st.markdown("""
    <style>
    .header-title {
        text-align: center;
        color: #1f77b4;
        margin-bottom: 20px;
    }
    .section-header {
        color: #ff7f0e;
        border-bottom: 2px solid #ff7f0e;
        padding-bottom: 10px;
        margin-top: 20px;
    }
    </style>
    """, unsafe_allow_html=True)

# Título principal
st.markdown("<h1 class='header-title'>📋 Seguimiento de Obra - Instalaciones Eléctricas</h1>", unsafe_allow_html=True)

# Mostrar logo si existe
logo_path = "logo.png"
if os.path.exists(logo_path):
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.image(logo_path, width=200)

# Inicializar sesión
if 'registros' not in st.session_state:
    st.session_state.registros = []
    # Cargar datos existentes si existen
    if os.path.exists('registros_obra.xlsx'):
        df = pd.read_excel('registros_obra.xlsx')
        st.session_state.registros = df.to_dict('records')

# ========== DEFINICIONES ==========
TAREAS_DISPONIBLES = [
    "Trazado y marcado de cajas, tubos y cuadros",
    "Ejecución rozas en paredes y techos",
    "Montaje de soportes",
    "Colocación tubos y conductos",
    "Tendido de cables",
    "Identificación y etiquetado",
    "Conexionado de cables en bornes o regletas",
    "Instalación y conexionado de mecanismos",
    "Fijación de carril DIN y mecanismos en cuadro eléctrico",
    "Cableado interno del cuadro eléctrico",
    "Configuración de equipos domóticos y/o automáticos",
    "Conexionado de sensores/actuadores de equipos domóticos/automáticos",
    "Pruebas de continuidad",
    "Pruebas de aislamiento",
    "Verificación de tierras",
    "Programación del automatismo",
    "Pruebas de funcionamiento"
]

ESTADOS_TAREA = [
    "Avance de la tarea en torno al 25% aprox.",
    "Avance de la tarea en torno al 50% aprox.",
    "Avance de la tarea en torno al 75% aprox.",
    "OK, finalizado sin errores",
    "Finalizado, pero con errores pendientes de corregir",
    "Finalizado y corregidos los errores"
]

# ========== FORMULARIO DE REGISTRO ==========
st.markdown("<h2 class='section-header'>📝 Nuevo Registro de Obra</h2>", unsafe_allow_html=True)

with st.form(key='formulario_obra'):
    col1, col2 = st.columns(2)
    
    with col1:
        tarea = st.selectbox(
            "Seleccionar Tarea:",
            TAREAS_DISPONIBLES,
            key="select_tarea"
        )
        
        estado = st.selectbox(
            "Estado de la Tarea:",
            ESTADOS_TAREA,
            key="select_estado"
        )
    
    with col2:
        trabajador = st.text_input(
            "Nombre del Trabajador:",
            placeholder="Introduce el nombre completo",
            key="input_trabajador"
        )
        
        fecha = st.date_input(
            "Fecha del Registro:",
            value=datetime.now(),
            key="input_fecha"
        )
    
    observaciones = st.text_area(
        "Observaciones (opcional):",
        placeholder="Añade cualquier observación relevante...",
        height=100,
        key="input_observaciones"
    )
    
    # Botones
    col_btn1, col_btn2, col_btn3 = st.columns(3)
    
    with col_btn1:
        submit_button = st.form_submit_button(
            label="✅ Registrar Tarea",
            use_container_width=True
        )
    
    with col_btn2:
        clear_button = st.form_submit_button(
            label="🗑️ Limpiar Formulario",
            use_container_width=True
        )
    
    if submit_button:
        if not trabajador.strip():
            st.error("❌ El nombre del trabajador es obligatorio")
        else:
            nuevo_registro = {
                "Fecha": fecha.strftime("%d/%m/%Y"),
                "Hora": datetime.now().strftime("%H:%M:%S"),
                "Tarea": tarea,
                "Estado": estado,
                "Trabajador": trabajador,
                "Observaciones": observaciones
            }
            st.session_state.registros.append(nuevo_registro)
            st.success(f"✅ Registro guardado correctamente para {trabajador}")
            st.rerun()

# ========== VISUALIZACIÓN DE REGISTROS ==========
st.markdown("<h2 class='section-header'>📊 Registros de Obra</h2>", unsafe_allow_html=True)

if st.session_state.registros:
    df_registros = pd.DataFrame(st.session_state.registros)
    
    # Filtros
    col_f1, col_f2, col_f3 = st.columns(3)
    with col_f1:
        filter_tarea = st.multiselect(
            "Filtrar por Tarea:",
            options=df_registros['Tarea'].unique(),
            default=[]
        )
    with col_f2:
        filter_estado = st.multiselect(
            "Filtrar por Estado:",
            options=df_registros['Estado'].unique(),
            default=[]
        )
    with col_f3:
        filter_trabajador = st.multiselect(
            "Filtrar por Trabajador:",
            options=df_registros['Trabajador'].unique(),
            default=[]
        )
    
    # Aplicar filtros
    df_filtrada = df_registros.copy()
    if filter_tarea:
        df_filtrada = df_filtrada[df_filtrada['Tarea'].isin(filter_tarea)]
    if filter_estado:
        df_filtrada = df_filtrada[df_filtrada['Estado'].isin(filter_estado)]
    if filter_trabajador:
        df_filtrada = df_filtrada[df_filtrada['Trabajador'].isin(filter_trabajador)]
    
    # Mostrar tabla
    st.dataframe(
        df_filtrada,
        use_container_width=True,
        hide_index=True
    )
    
    st.info(f"📌 Total de registros: {len(df_filtrada)}")
else:
    st.info("📭 No hay registros aún. ¡Añade el primer registro!")

# ========== EXPORTAR A EXCEL ==========
st.markdown("<h2 class='section-header'>📥 Descargar Datos</h2>", unsafe_allow_html=True)

if st.session_state.registros:
    df_export = pd.DataFrame(st.session_state.registros)
    
    # Generar archivo Excel
    excel_file = "registros_obra.xlsx"
    df_export.to_excel(excel_file, index=False, sheet_name="Registros")
    
    col1, col2 = st.columns(2)
    
    with col1:
        with open(excel_file, 'rb') as file:
            st.download_button(
                label="📥 Descargar Excel",
                data=file.read(),
                file_name=f"registros_obra_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
    
    with col2:
        if st.button("📧 Enviar por Email", use_container_width=True):
            st.session_state.enviar_email = True

# ========== ENVÍO DE EMAIL ==========
if 'enviar_email' in st.session_state and st.session_state.enviar_email:
    st.markdown("<h2 class='section-header'>✉️ Enviar Email</h2>", unsafe_allow_html=True)
    
    with st.form(key='formulario_email'):
        email_remitente = st.text_input(
            "Email del Remitente (tuyo):",
            placeholder="tu_email@example.com"
        )
        
        password_app = st.text_input(
            "Contraseña de Aplicación:",
            type="password",
            placeholder="Contraseña específica para Streamlit"
        )
        
        email_destinatario = st.text_input(
            "Email del Destinatario (profesor):",
            placeholder="profesor@example.com"
        )
        
        asunto = st.text_input(
            "Asunto del Email:",
            value=f"Registros de Obra - {datetime.now().strftime('%d/%m/%Y')}"
        )
        
        mensaje = st.text_area(
            "Mensaje (opcional):",
            value="Se adjunta el archivo de registros de obra.",
            height=100
        )
        
        submit_email = st.form_submit_button("📤 Enviar Email")
    
    if submit_email:
        if not email_remitente or not password_app or not email_destinatario:
            st.error("❌ Completa todos los campos requeridos")
        else:
            try:
                # Configurar servidor SMTP
                servidor_smtp = "smtp.gmail.com"
                puerto_smtp = 587
                
                # Crear mensaje
                msg = MIMEMultipart()
                msg['From'] = email_remitente
                msg['To'] = email_destinatario
                msg['Date'] = formatdate(localtime=True)
                msg['Subject'] = asunto
                
                # Cuerpo del mensaje
                body = mensaje
                msg.attach(MIMEText(body, 'plain'))
                
                # Adjuntar archivo Excel
                if os.path.exists("registros_obra.xlsx"):
                    with open("registros_obra.xlsx", 'rb') as attachment:
                        part = MIMEBase('application', 'octet-stream')
                        part.set_payload(attachment.read())
                        encoders.encode_base64(part)
                        part.add_header(
                            'Content-Disposition',
                            f'attachment; filename= registros_obra_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
                        )
                        msg.attach(part)
                
                # Enviar email
                with smtplib.SMTP(servidor_smtp, puerto_smtp) as server:
                    server.starttls()
                    server.login(email_remitente, password_app)
                    server.send_message(msg)
                
                st.success(f"✅ Email enviado correctamente a {email_destinatario}")
                st.session_state.enviar_email = False
                
            except smtplib.SMTPAuthenticationError:
                st.error("❌ Error de autenticación. Verifica el email y la contraseña de aplicación.")
            except Exception as e:
                st.error(f"❌ Error al enviar email: {str(e)}")

# ========== PIE DE PÁGINA ==========
st.markdown("---")
st.markdown("""
    <div style='text-align: center; color: #888; font-size: 12px; margin-top: 30px;'>
    <p>Fundación Masaveu - Seguimiento de Obra de Instalaciones Eléctricas</p>
    <p>Pedro Masaveu, 18 | Oviedo | 33007 | Telf: 985 231 966</p>
    </div>
    """, unsafe_allow_html=True)
