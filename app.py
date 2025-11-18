import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
import io
import os

# Configuración de la página
st.set_page_config(page_title="CRM Alquiler de Camionetas", layout="wide", page_icon="🚐")

# Nombre del archivo para persistencia
DATA_FILE = 'datos_crm.csv'

# Función para cargar datos desde archivo
def cargar_datos():
    if os.path.exists(DATA_FILE):
        try:
            df = pd.read_csv(DATA_FILE)
            return df
        except:
            return pd.DataFrame(columns=[
                'ID', 'Tipo_Cliente', 'Fecha_Servicio', 'Empresa', 'RUC', 
                'Tiempo_Servicio_Dias', 'Precio', 'Conductor', 'Modelo', 
                'Nombre_Contacto', 'Email', 'Telefono', 'Score_Credito', 
                'Cantidad_Trabajadores'
            ])
    else:
        return pd.DataFrame(columns=[
            'ID', 'Tipo_Cliente', 'Fecha_Servicio', 'Empresa', 'RUC', 
            'Tiempo_Servicio_Dias', 'Precio', 'Conductor', 'Modelo', 
            'Nombre_Contacto', 'Email', 'Telefono', 'Score_Credito', 
            'Cantidad_Trabajadores'
        ])

# Función para guardar datos en archivo
def guardar_datos(df):
    df.to_csv(DATA_FILE, index=False)

# Inicializar session state para almacenar datos
if 'datos' not in st.session_state:
    st.session_state.datos = cargar_datos()
    if not st.session_state.datos.empty:
        st.session_state.contador_id = st.session_state.datos['ID'].max() + 1
    else:
        st.session_state.contador_id = 1

# Función para agregar servicio
def agregar_servicio(datos_servicio):
    nuevo_registro = pd.DataFrame([datos_servicio])
    st.session_state.datos = pd.concat([st.session_state.datos, nuevo_registro], ignore_index=True)
    st.session_state.contador_id += 1
    guardar_datos(st.session_state.datos)

# Función para eliminar servicio
def eliminar_servicio(id_servicio):
    st.session_state.datos = st.session_state.datos[st.session_state.datos['ID'] != id_servicio]
    guardar_datos(st.session_state.datos)

# Función para actualizar servicio
def actualizar_servicio(id_servicio, datos_actualizados):
    idx = st.session_state.datos[st.session_state.datos['ID'] == id_servicio].index[0]
    for key, value in datos_actualizados.items():
        st.session_state.datos.at[idx, key] = value
    guardar_datos(st.session_state.datos)

# Función para exportar a Excel
def exportar_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Servicios')
    return output.getvalue()

# Título principal
st.title("🚐 CRM - Alquiler de Camionetas")

# Mostrar información de persistencia
if not st.session_state.datos.empty:
    st.success(f"✅ Datos cargados: {len(st.session_state.datos)} servicios registrados")

# Crear pestañas
tab1, tab2, tab3, tab4 = st.tabs(["📝 Nuevo Servicio", "📊 Dashboard", "📋 Gestión de Datos", "✏️ Editar Datos"])

# TAB 1: NUEVO SERVICIO
with tab1:
    st.header("Registrar Nuevo Servicio")
    
    tipo_cliente = st.radio("Tipo de Cliente:", ["Cliente Nuevo", "Cliente Antiguo"], horizontal=True)
    
    col1, col2 = st.columns(2)
    
    with col1:
        fecha_servicio = st.date_input("Fecha de Servicio", datetime.today())
        tiempo_servicio = st.number_input("Tiempo de Servicio (días)", min_value=1, value=1)
        precio = st.number_input("Precio ($)", min_value=0.0, value=0.0, step=10.0)
    
    with col2:
        conductor = st.selectbox("¿Conductor o Sin Conductor?", ["Con Conductor", "Sin Conductor"])
        
        if tipo_cliente == "Cliente Nuevo":
            modelo = st.selectbox("Modelo", ["Camioneta", "Miniban"])
    
    if tipo_cliente == "Cliente Nuevo":
        st.subheader("Información del Cliente")
        
        col3, col4 = st.columns(2)
        
        with col3:
            empresa = st.text_input("Empresa")
            ruc = st.text_input("RUC")
            nombre_contacto = st.text_input("Nombre de Contacto")
            email = st.text_input("Email")
        
        with col4:
            telefono = st.text_input("Teléfono")
            score_credito = st.slider("Score de Crédito", 0, 1000, 500)
            cantidad_trabajadores = st.number_input("Cantidad de Trabajadores", min_value=0, value=0)
            modelo_form = modelo if tipo_cliente == "Cliente Nuevo" else ""
    else:
        # Para cliente antiguo, seleccionar de clientes existentes
        clientes_existentes = st.session_state.datos[st.session_state.datos['Tipo_Cliente'] == 'Cliente Nuevo']['Empresa'].unique()
        
        if len(clientes_existentes) > 0:
            cliente_seleccionado = st.selectbox("Seleccionar Cliente", clientes_existentes)
            # Obtener datos del cliente
            datos_cliente = st.session_state.datos[st.session_state.datos['Empresa'] == cliente_seleccionado].iloc[-1]
            
            st.info(f"**Cliente:** {datos_cliente['Empresa']} | **RUC:** {datos_cliente['RUC']} | **Contacto:** {datos_cliente['Nombre_Contacto']}")
            
            empresa = datos_cliente['Empresa']
            ruc = datos_cliente['RUC']
            nombre_contacto = datos_cliente['Nombre_Contacto']
            email = datos_cliente['Email']
            telefono = datos_cliente['Telefono']
            score_credito = datos_cliente['Score_Credito']
            cantidad_trabajadores = datos_cliente['Cantidad_Trabajadores']
            modelo_form = datos_cliente['Modelo']
        else:
            st.warning("No hay clientes registrados. Por favor, registre primero un Cliente Nuevo.")
            empresa = ruc = nombre_contacto = email = telefono = modelo_form = ""
            score_credito = cantidad_trabajadores = 0
    
    if st.button("💾 Registrar Servicio", type="primary", use_container_width=True):
        if tipo_cliente == "Cliente Nuevo":
            if not empresa or not ruc or not nombre_contacto:
                st.error("Por favor, complete todos los campos obligatorios del cliente.")
            else:
                datos_servicio = {
                    'ID': st.session_state.contador_id,
                    'Tipo_Cliente': tipo_cliente,
                    'Fecha_Servicio': fecha_servicio,
                    'Empresa': empresa,
                    'RUC': ruc,
                    'Tiempo_Servicio_Dias': tiempo_servicio,
                    'Precio': precio,
                    'Conductor': conductor,
                    'Modelo': modelo_form,
                    'Nombre_Contacto': nombre_contacto,
                    'Email': email,
                    'Telefono': telefono,
                    'Score_Credito': score_credito,
                    'Cantidad_Trabajadores': cantidad_trabajadores
                }
                agregar_servicio(datos_servicio)
                st.success(f"✅ Servicio registrado exitosamente para {empresa}!")
                st.balloons()
        else:
            if len(clientes_existentes) > 0:
                datos_servicio = {
                    'ID': st.session_state.contador_id,
                    'Tipo_Cliente': tipo_cliente,
                    'Fecha_Servicio': fecha_servicio,
                    'Empresa': empresa,
                    'RUC': ruc,
                    'Tiempo_Servicio_Dias': tiempo_servicio,
                    'Precio': precio,
                    'Conductor': conductor,
                    'Modelo': modelo_form,
                    'Nombre_Contacto': nombre_contacto,
                    'Email': email,
                    'Telefono': telefono,
                    'Score_Credito': score_credito,
                    'Cantidad_Trabajadores': cantidad_trabajadores
                }
                agregar_servicio(datos_servicio)
                st.success(f"✅ Nuevo servicio registrado para {empresa}!")
                st.balloons()

# TAB 2: DASHBOARD
with tab2:
    st.header("📊 Dashboard de Análisis")
    
    if not st.session_state.datos.empty:
        df = st.session_state.datos.copy()
        df['Fecha_Servicio'] = pd.to_datetime(df['Fecha_Servicio'])
        df['Mes'] = df['Fecha_Servicio'].dt.to_period('M').astype(str)
        df['Año'] = df['Fecha_Servicio'].dt.year
        df['Precio'] = pd.to_numeric(df['Precio'], errors='coerce')
        
        # Métricas principales
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.metric("Total Ingresos", f"${df['Precio'].sum():,.2f}")
        with col2:
            st.metric("Total Servicios", len(df))
        with col3:
            st.metric("Clientes Únicos", df['Empresa'].nunique())
        with col4:
            st.metric("Precio Promedio", f"${df['Precio'].mean():,.2f}")
        
        st.markdown("---")
        
        # Gráfico 1: Ingresos por Mes
        st.subheader("📈 Gráfico 1: Ingresos por Mes")
        ingresos_mes = df.groupby('Mes')['Precio'].sum().reset_index()
        
        fig1 = px.bar(ingresos_mes, x='Mes', y='Precio', 
                     title='Ingresos Mensuales',
                     labels={'Precio': 'Ingresos ($)', 'Mes': 'Mes'},
                     color='Precio',
                     color_continuous_scale='Blues')
        fig1.update_layout(height=400)
        st.plotly_chart(fig1, use_container_width=True)
        
        # Gráfico 2: Cantidad de Servicios por Mes y Año
        st.subheader("📊 Gráfico 2: Cantidad de Servicios por Mes y Año")
        servicios_mes_año = df.groupby(['Año', 'Mes']).size().reset_index(name='Cantidad')
        
        fig2 = px.line(servicios_mes_año, x='Mes', y='Cantidad', color='Año',
                      title='Cantidad de Servicios por Mes y Año',
                      labels={'Cantidad': 'Número de Servicios', 'Mes': 'Mes'},
                      markers=True)
        fig2.update_layout(height=400)
        st.plotly_chart(fig2, use_container_width=True)
        
        # Gráficos adicionales
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("🚐 Servicios por Tipo de Modelo")
            modelo_count = df['Modelo'].value_counts()
            fig3 = px.pie(values=modelo_count.values, names=modelo_count.index, 
                         title='Distribución por Modelo')
            st.plotly_chart(fig3, use_container_width=True)
        
        with col2:
            st.subheader("👨‍✈️ Servicios Con/Sin Conductor")
            conductor_count = df['Conductor'].value_counts()
            fig4 = px.pie(values=conductor_count.values, names=conductor_count.index,
                         title='Distribución Con/Sin Conductor')
            st.plotly_chart(fig4, use_container_width=True)
        
    else:
        st.info("No hay datos registrados aún. Registre servicios en la pestaña 'Nuevo Servicio'.")

# TAB 3: GESTIÓN DE DATOS
with tab3:
    st.header("📋 Gestión y Exportación de Datos")
    
    if not st.session_state.datos.empty:
        df_display = st.session_state.datos.copy()
        
        # Filtros
        st.subheader("🔍 Filtros")
        col1, col2, col3 = st.columns(3)
        
        with col1:
            empresas = ['Todas'] + list(df_display['Empresa'].unique())
            filtro_empresa = st.selectbox("Filtrar por Empresa", empresas)
        
        with col2:
            modelos = ['Todos'] + list(df_display['Modelo'].unique())
            filtro_modelo = st.selectbox("Filtrar por Modelo", modelos)
        
        with col3:
            conductores = ['Todos'] + list(df_display['Conductor'].unique())
            filtro_conductor = st.selectbox("Filtrar por Conductor", conductores)
        
        # Aplicar filtros
        if filtro_empresa != 'Todas':
            df_display = df_display[df_display['Empresa'] == filtro_empresa]
        if filtro_modelo != 'Todos':
            df_display = df_display[df_display['Modelo'] == filtro_modelo]
        if filtro_conductor != 'Todos':
            df_display = df_display[df_display['Conductor'] == filtro_conductor]
        
        # Mostrar tabla
        st.subheader("📊 Tabla de Servicios")
        st.dataframe(df_display, use_container_width=True, height=400)
        
        # Botones de exportación
        col1, col2 = st.columns(2)
        
        with col1:
            excel_data = exportar_excel(df_display)
            st.download_button(
                label="📥 Descargar Excel",
                data=excel_data,
                file_name=f"servicios_camionetas_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        
        with col2:
            csv_data = df_display.to_csv(index=False).encode('utf-8')
            st.download_button(
                label="📥 Descargar CSV",
                data=csv_data,
                file_name=f"servicios_camionetas_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )
        
    else:
        st.info("No hay datos para mostrar.")

# TAB 4: EDITAR DATOS
with tab4:
    st.header("✏️ Editar y Eliminar Datos")
    
    if not st.session_state.datos.empty:
        # Seleccionar registro para editar o eliminar
        ids_disponibles = st.session_state.datos['ID'].tolist()
        empresas_display = st.session_state.datos['Empresa'].tolist()
        opciones = [f"ID {id_} - {empresa}" for id_, empresa in zip(ids_disponibles, empresas_display)]
        
        seleccion = st.selectbox("Seleccionar Servicio", opciones)
        id_seleccionado = int(seleccion.split(" - ")[0].replace("ID ", ""))
        
        registro = st.session_state.datos[st.session_state.datos['ID'] == id_seleccionado].iloc[0]
        
        st.subheader("Datos Actuales")
        
        col1, col2 = st.columns(2)
        
        with col1:
            nueva_fecha = st.date_input("Fecha de Servicio", pd.to_datetime(registro['Fecha_Servicio']))
            nuevo_tiempo = st.number_input("Tiempo de Servicio (días)", min_value=1, value=int(registro['Tiempo_Servicio_Dias']))
            nuevo_precio = st.number_input("Precio ($)", min_value=0.0, value=float(registro['Precio']), step=10.0)
            nuevo_conductor = st.selectbox("Conductor", ["Con Conductor", "Sin Conductor"], 
                                          index=0 if registro['Conductor'] == "Con Conductor" else 1)
        
        with col2:
            nueva_empresa = st.text_input("Empresa", value=registro['Empresa'])
            nuevo_ruc = st.text_input("RUC", value=registro['RUC'])
            nuevo_contacto = st.text_input("Nombre de Contacto", value=registro['Nombre_Contacto'])
            nuevo_email = st.text_input("Email", value=registro['Email'])
        
        col3, col4 = st.columns(2)
        
        with col3:
            nuevo_telefono = st.text_input("Teléfono", value=registro['Telefono'])
            nuevo_score = st.slider("Score de Crédito", 0, 1000, int(registro['Score_Credito']))
        
        with col4:
            nuevo_modelo = st.selectbox("Modelo", ["Camioneta", "Miniban"],
                                       index=0 if registro['Modelo'] == "Camioneta" else 1)
            nuevos_trabajadores = st.number_input("Cantidad de Trabajadores", min_value=0, value=int(registro['Cantidad_Trabajadores']))
        
        col1, col2 = st.columns(2)
        
        with col1:
            if st.button("💾 Actualizar Registro", type="primary", use_container_width=True):
                datos_actualizados = {
                    'Fecha_Servicio': nueva_fecha,
                    'Tiempo_Servicio_Dias': nuevo_tiempo,
                    'Precio': nuevo_precio,
                    'Conductor': nuevo_conductor,
                    'Empresa': nueva_empresa,
                    'RUC': nuevo_ruc,
                    'Nombre_Contacto': nuevo_contacto,
                    'Email': nuevo_email,
                    'Telefono': nuevo_telefono,
                    'Score_Credito': nuevo_score,
                    'Modelo': nuevo_modelo,
                    'Cantidad_Trabajadores': nuevos_trabajadores
                }
                actualizar_servicio(id_seleccionado, datos_actualizados)
                st.success("✅ Registro actualizado exitosamente!")
                st.rerun()
        
        with col2:
            if st.button("🗑️ Eliminar Registro", type="secondary", use_container_width=True):
                eliminar_servicio(id_seleccionado)
                st.success("✅ Registro eliminado exitosamente!")
                st.rerun()
    else:
        st.info("No hay datos para editar.")

# Footer
st.markdown("---")
st.markdown("**CRM Alquiler de Camionetas** | Desarrollado con Streamlit 🚐 | 💾 Datos guardados automáticamente")
