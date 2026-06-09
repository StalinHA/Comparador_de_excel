import streamlit as st
import pandas as pd
import io
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border, Side, Font, Alignment
import tempfile
import os
import re
from datetime import datetime

# Configuración de la página - DEBE SER EL PRIMER COMANDO STREAMLIT
st.set_page_config(
    page_title="Actualizador de Precios - Perú Compras",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilos CSS personalizados
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(90deg, #1e3c72 0%, #2a5298 100%);
        padding: 2rem;
        border-radius: 10px;
        color: white;
        text-align: center;
        margin-bottom: 2rem;
    }
    .success-box {
        background-color: #d4edda;
        padding: 1rem;
        border-radius: 5px;
        border-left: 5px solid #28a745;
        margin: 1rem 0;
    }
    .warning-box {
        background-color: #fff3cd;
        padding: 1rem;
        border-radius: 5px;
        border-left: 5px solid #ffc107;
        margin: 1rem 0;
    }
    .info-box {
        background-color: #d1ecf1;
        padding: 1rem;
        border-radius: 5px;
        border-left: 5px solid #17a2b8;
        margin: 1rem 0;
    }
    .stButton > button {
        width: 100%;
        font-weight: bold;
    }
    .metric-card {
        background-color: #f8f9fa;
        padding: 1rem;
        border-radius: 10px;
        text-align: center;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
</style>
""", unsafe_allow_html=True)

# Inicializar session state
if 'precios_base' not in st.session_state:
    st.session_state.precios_base = {}
if 'historial_precios' not in st.session_state:
    st.session_state.historial_precios = []
if 'ultima_actualizacion' not in st.session_state:
    st.session_state.ultima_actualizacion = None

def limpiar_numero_parte(valor):
    """
    Limpia y normaliza el número de parte para coincidencia exacta
    """
    if pd.isna(valor) or valor is None:
        return None
    # Convertir a string y eliminar espacios extremos
    parte = str(valor).strip()
    # Eliminar caracteres especiales no deseados (opcional, según necesidad)
    # parte = re.sub(r'[^\w\s\-/]', '', parte)
    return parte

def validar_precio(precio):
    """
    Valida y convierte un precio a número
    """
    try:
        if pd.isna(precio):
            return None
        # Si es string, limpiar
        if isinstance(precio, str):
            # Eliminar caracteres no numéricos excepto punto y coma
            precio_limpio = re.sub(r'[^\d.,\-]', '', precio)
            # Reemplazar coma por punto
            precio_limpio = precio_limpio.replace(',', '.')
            # Manejar múltiples puntos
            if precio_limpio.count('.') > 1:
                partes = precio_limpio.split('.')
                precio_limpio = ''.join(partes[:-1]) + '.' + partes[-1]
            precio_num = float(precio_limpio)
        else:
            precio_num = float(precio)
        
        # Validar que sea un precio positivo razonable
        if precio_num < 0:
            return None
        if precio_num > 999999999:
            return None
            
        return round(precio_num, 2)
    except (ValueError, TypeError):
        return None

def cargar_precios_base(df_precios):
    """
    Carga los precios base desde un DataFrame con validación mejorada
    """
    precios_dict = {}
    errores = []
    
    # Mostrar todas las columnas disponibles para debug
    st.info(f"Columnas encontradas: {', '.join(df_precios.columns)}")
    
    # Buscar columnas que contengan palabras clave
    col_parte = None
    col_precio = None
    
    palabras_parte = ['parte', 'código', 'codigo', 'número', 'numero', 'id', 'item', 'referencia', 'sku']
    palabras_precio = ['precio', 'costo', 'valor', 'monto', 'price', 'cost']
    
    for col in df_precios.columns:
        col_lower = col.lower()
        if not col_parte and any(palabra in col_lower for palabra in palabras_parte):
            col_parte = col
        if not col_precio and any(palabra in col_lower for palabra in palabras_precio):
            col_precio = col
    
    # Si no se encontraron, usar las primeras dos columnas
    if col_parte is None and len(df_precios.columns) > 0:
        col_parte = df_precios.columns[0]
        st.warning(f"No se encontró columna de 'Número de Parte', usando primera columna: {col_parte}")
    
    if col_precio is None and len(df_precios.columns) > 1:
        col_precio = df_precios.columns[1]
        st.warning(f"No se encontró columna de 'Precio', usando segunda columna: {col_precio}")
    
    if col_parte is None or col_precio is None:
        return None, ["No se pudieron identificar las columnas de número de parte y precio"]
    
    # Cargar los datos
    for idx, row in df_precios.iterrows():
        parte = limpiar_numero_parte(row[col_parte])
        if parte and parte != 'nan' and parte != 'None':
            precio = validar_precio(row[col_precio])
            if precio is not None:
                precios_dict[parte] = precio
            else:
                errores.append(f"Fila {idx + 2}: Precio inválido para '{parte}'")
    
    return precios_dict, errores

def actualizar_precios_excel(excel_file, precios_dict, fila_inicio=10, col_parte=9, col_precio=13):
    """
    Actualiza los precios en el Excel manteniendo formato y estilos
    Usa openpyxl para preservar completamente el formato original
    """
    tmp_path = None
    try:
        # Crear archivo temporal
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_file:
            tmp_path = tmp_file.name
            tmp_file.write(excel_file.getvalue())
        
        # Cargar workbook manteniendo todos los estilos
        workbook = load_workbook(tmp_path, data_only=True)
        sheet = workbook.active
        
        # Contadores
        actualizados = 0
        no_encontrados = []
        errores = []
        
        # Recorrer desde la fila especificada hasta el final
        for row in range(fila_inicio, sheet.max_row + 1):
            try:
                # Obtener número de parte (columna I)
                parte_cell = sheet.cell(row, col_parte)
                numero_parte = limpiar_numero_parte(parte_cell.value) if parte_cell.value else None
                
                # Celda de precio (columna M)
                precio_cell = sheet.cell(row, col_precio)
                
                if numero_parte and numero_parte in precios_dict:
                    # Actualizar el precio manteniendo el formato de celda
                    nuevo_precio = precios_dict[numero_parte]
                    precio_cell.value = nuevo_precio
                    actualizados += 1
                elif numero_parte:
                    no_encontrados.append(numero_parte)
                    
            except Exception as e:
                errores.append(f"Fila {row}: {str(e)}")
                continue
        
        # Guardar el workbook
        workbook.save(tmp_path)
        workbook.close()
        
        # Leer el archivo actualizado
        with open(tmp_path, 'rb') as file:
            updated_file = file.read()
        
        return updated_file, actualizados, no_encontrados, errores
        
    except Exception as e:
        return None, 0, [], [f"Error general: {str(e)}"]
    
    finally:
        # Limpiar archivo temporal
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.unlink(tmp_path)
            except:
                pass

def mostrar_resumen_actualizacion(actualizados, no_encontrados, errores):
    """
    Muestra un resumen detallado de la actualización
    """
    col1, col2, col3 = st.columns(3)
    
    with col1:
        st.markdown("""
        <div class="metric-card">
            <h3>✅ Actualizados</h3>
            <h2 style="color: #28a745;">{}</h2>
        </div>
        """.format(actualizados), unsafe_allow_html=True)
    
    with col2:
        st.markdown("""
        <div class="metric-card">
            <h3>⚠️ No Encontrados</h3>
            <h2 style="color: #ffc107;">{}</h2>
        </div>
        """.format(len(no_encontrados)), unsafe_allow_html=True)
    
    with col3:
        st.markdown("""
        <div class="metric-card">
            <h3>❌ Errores</h3>
            <h2 style="color: #dc3545;">{}</h2>
        </div>
        """.format(len(errores)), unsafe_allow_html=True)
    
    # Mostrar detalles
    if no_encontrados:
        with st.expander(f"📋 Ver números de parte no encontrados ({len(no_encontrados)})"):
            # Mostrar en columnas para mejor visualización
            cols = st.columns(3)
            for idx, parte in enumerate(no_encontrados[:100]):  # Limitar a 100
                cols[idx % 3].code(parte)
            if len(no_encontrados) > 100:
                st.warning(f"Y {len(no_encontrados) - 100} más...")
    
    if errores:
        with st.expander(f"⚠️ Ver errores ({len(errores)})"):
            for error in errores[:20]:
                st.error(error)

# ============ INTERFAZ PRINCIPAL ============

# Header personalizado
st.markdown("""
<div class="main-header">
    <h1>💰 Actualizador de Precios</h1>
    <p style="font-size: 1.2rem;">Formato Oficial - Perú Compras</p>
    <p>Mantiene formato y estilos originales | Coincidencia exacta carácter por carácter</p>
</div>
""", unsafe_allow_html=True)

# Sidebar
with st.sidebar:
    st.image("https://cdn-icons-png.flaticon.com/512/3135/3135715.png", width=80)
    st.markdown("## 📌 Instrucciones")
    
    with st.expander("📖 Cómo usar", expanded=True):
        st.markdown("""
        **1. Cargar Precios Base** 📚
        - Sube Excel con números de parte y precios
        - Se buscarán automáticamente las columnas
        
        **2. Actualizar Precios** 📝
        - Sube el Excel de Perú Compras
        - Los precios se actualizarán automáticamente
        - Desde fila 10, columna M
        
        **3. Descargar** 💾
        - Obtén el archivo con formato original
        - Los estilos se mantienen intactos
        """)
    
    st.markdown("---")
    st.markdown("### ⚙️ Configuración")
    
    fila_inicio = st.number_input("Fila de inicio (columna M)", min_value=1, max_value=100, value=10, help="Desde qué fila comenzar a actualizar precios")
    
    st.markdown("---")
    st.markdown("### 📋 Formato Requerido")
    st.markdown("""
    **Excel Principal:**
    - Columna I: Número de parte
    - Columna M: Precio (desde fila {})
    
    **Excel Precios Base:**
    - Columna con números de parte
    - Columna con precios
    """.format(fila_inicio))
    
    st.markdown("---")
    st.markdown("### ℹ️ Estado")
    if st.session_state.precios_base:
        st.success(f"✅ {len(st.session_state.precios_base)} precios cargados")
        if st.session_state.ultima_actualizacion:
            st.info(f"Última actualización: {st.session_state.ultima_actualizacion}")
    else:
        st.warning("⚠️ Sin precios cargados")
    
    if st.button("🗑️ Limpiar todo", type="secondary"):
        st.session_state.precios_base = {}
        st.session_state.historial_precios = []
        st.session_state.ultima_actualizacion = None
        st.success("Datos limpiados correctamente")
        st.rerun()

# Pestañas principales
tab1, tab2, tab3 = st.tabs(["📚 Cargar Precios Base", "📝 Actualizar Precios", "📊 Historial"])

# TAB 1: Cargar Precios Base
with tab1:
    st.markdown("## 📚 Cargar Base de Datos de Precios")
    st.markdown("Suba un archivo Excel con los números de parte y sus precios correspondientes")
    
    col1, col2 = st.columns([2, 1])
    
    with col1:
        archivo_precios = st.file_uploader(
            "Seleccionar archivo Excel",
            type=['xlsx', 'xls', 'csv'],
            key="precios_base_uploader",
            help="Formatos soportados: .xlsx, .xls, .csv"
        )
    
    with col2:
        st.markdown("### Ejemplo de formato:")
        ejemplo_df = pd.DataFrame({
            'Número de Parte': ['PARTE-001', 'PARTE-002', 'PARTE-003'],
            'Precio': [100.50, 250.00, 375.75]
        })
        st.dataframe(ejemplo_df, use_container_width=True)
    
    if archivo_precios is not None:
        try:
            # Leer según extensión
            if archivo_precios.name.endswith('.csv'):
                df_precios = pd.read_csv(archivo_precios)
            else:
                df_precios = pd.read_excel(archivo_precios)
            
            st.markdown("---")
            st.subheader("📄 Vista previa del archivo")
            st.dataframe(df_precios.head(10), use_container_width=True)
            
            col1, col2 = st.columns(2)
            with col1:
                if st.button("✅ Cargar Precios Base", type="primary", use_container_width=True):
                    with st.spinner("Cargando precios..."):
                        precios_dict, errores = cargar_precios_base(df_precios)
                        
                        if precios_dict:
                            st.session_state.precios_base = precios_dict
                            st.session_state.ultima_carga = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                            
                            st.success(f"✅ Precios cargados exitosamente!")
                            st.metric("Total de registros", len(precios_dict))
                            
                            if errores:
                                with st.expander(f"⚠️ {len(errores)} advertencias"):
                                    for error in errores[:10]:
                                        st.warning(error)
                            
                            # Mostrar muestra
                            with st.expander("Ver muestra de precios cargados"):
                                muestra = dict(list(precios_dict.items())[:20])
                                df_muestra = pd.DataFrame(list(muestra.items()), columns=['Número de Parte', 'Precio'])
                                st.dataframe(df_muestra, use_container_width=True)
                        else:
                            st.error("No se pudieron cargar los precios. Verifique el formato del archivo.")
            
            with col2:
                if st.button("🔄 Recargar desde archivo", use_container_width=True):
                    st.rerun()
                    
        except Exception as e:
            st.error(f"❌ Error al leer el archivo: {str(e)}")
            st.info("Asegúrese de que el archivo no esté corrupto y tenga el formato correcto.")

# TAB 2: Actualizar Precios
with tab2:
    st.markdown("## 📝 Actualizar Precios - Perú Compras")
    
    # Verificar precios base
    if not st.session_state.precios_base:
        st.markdown("""
        <div class="warning-box">
            ⚠️ <strong>No hay precios base cargados</strong><br>
            Por favor, vaya a la pestaña "Cargar Precios Base" y cargue un archivo con los precios primero.
        </div>
        """, unsafe_allow_html=True)
    else:
        st.markdown(f"""
        <div class="info-box">
            ✅ <strong>Precios base disponibles:</strong> {len(st.session_state.precios_base)} registros<br>
            📍 <strong>Configuración actual:</strong> Actualizar desde fila {fila_inicio}, columna M (precios) basado en columna I (número de parte)
        </div>
        """, unsafe_allow_html=True)
        
        archivo_principal = st.file_uploader(
            "📂 Seleccionar archivo Excel de Perú Compras",
            type=['xlsx'],
            key="principal_uploader",
            help="Solo archivos .xlsx con el formato estándar de Perú Compras"
        )
        
        if archivo_principal is not None:
            # Mostrar información del archivo
            file_details = {
                "Nombre": archivo_principal.name,
                "Tamaño": f"{archivo_principal.size / 1024:.2f} KB",
                "Tipo": archivo_principal.type
            }
            
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("Nombre", file_details["Nombre"])
            with col2:
                st.metric("Tamaño", file_details["Tamaño"])
            with col3:
                st.metric("Tipo", file_details["Tipo"])
            
            # Vista previa mejorada
            try:
                df_vista = pd.read_excel(archivo_principal)
                st.markdown("---")
                st.subheader("🔍 Vista previa del archivo original")
                
                # Mostrar columnas relevantes
                if len(df_vista) >= fila_inicio:
                    preview_start = max(0, fila_inicio - 1)
                    preview_end = min(preview_start + 15, len(df_vista))
                    
                    preview_data = []
                    for idx in range(preview_start, preview_end):
                        parte_valor = df_vista.iloc[idx, 8] if df_vista.shape[1] > 8 else "N/A"
                        precio_valor = df_vista.iloc[idx, 12] if df_vista.shape[1] > 12 else "N/A"
                        
                        preview_data.append({
                            'Fila': idx + 1,
                            'Número de Parte (Col I)': parte_valor,
                            'Precio Actual (Col M)': precio_valor,
                            'Tiene Precio Base': '✅' if str(parte_valor).strip() in st.session_state.precios_base else '❌'
                        })
                    
                    df_preview = pd.DataFrame(preview_data)
                    st.dataframe(df_preview, use_container_width=True)
                    
                    # Estadísticas rápidas
                    total_partes = sum(1 for idx in range(fila_inicio - 1, len(df_vista)) 
                                     if idx < len(df_vista) and str(df_vista.iloc[idx, 8]).strip() not in ['nan', 'None', ''])
                    partes_con_precio = sum(1 for idx in range(fila_inicio - 1, len(df_vista))
                                          if idx < len(df_vista) and str(df_vista.iloc[idx, 8]).strip() in st.session_state.precios_base)
                    
                    col1, col2 = st.columns(2)
                    with col1:
                        st.metric("Total de partes a procesar", total_partes)
                    with col2:
                        st.metric("Partes con precio disponible", partes_con_precio, 
                                 delta=f"{partes_con_precio/total_partes*100:.1f}%" if total_partes > 0 else "0%")
                else:
                    st.warning(f"El archivo tiene menos de {fila_inicio} filas")
                
                # Botones de acción
                col1, col2, col3 = st.columns([1, 1, 1])
                
                with col1:
                    if st.button("🔄 Verificar Coincidencias", use_container_width=True):
                        with st.spinner("Verificando..."):
                            partes_excel = set()
                            for idx in range(fila_inicio - 1, min(fila_inicio + 99, len(df_vista))):
                                parte = str(df_vista.iloc[idx, 8]).strip() if df_vista.shape[1] > 8 else ""
                                if parte and parte != 'nan':
                                    partes_excel.add(parte)
                            
                            encontradas = partes_excel.intersection(set(st.session_state.precios_base.keys()))
                            no_encontradas = partes_excel - encontradas
                            
                            st.info(f"✅ Coincidencias encontradas: {len(encontradas)} de {len(partes_excel)}")
                            
                            if no_encontradas:
                                with st.expander(f"⚠️ Números de parte sin precio ({len(no_encontradas)})"):
                                    for parte in list(no_encontradas)[:20]:
                                        st.code(parte)
                
                with col2:
                    if st.button("💰 Actualizar Precios", type="primary", use_container_width=True):
                        with st.spinner("Procesando archivo y actualizando precios..."):
                            archivo_actualizado, actualizados, no_encontrados, errores = actualizar_precios_excel(
                                archivo_principal,
                                st.session_state.precios_base,
                                fila_inicio=fila_inicio
                            )
                            
                            if archivo_actualizado:
                                # Guardar en historial
                                st.session_state.historial_precios.append({
                                    'fecha': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                    'archivo': archivo_principal.name,
                                    'actualizados': actualizados,
                                    'no_encontrados': len(no_encontrados),
                                    'errores': len(errores)
                                })
                                st.session_state.ultima_actualizacion = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                                
                                # Mostrar resumen
                                st.markdown("### 📊 Resumen de actualización")
                                mostrar_resumen_actualizacion(actualizados, no_encontrados, errores)
                                
                                # Botón de descarga
                                st.markdown("---")
                                st.markdown("### 💾 Descargar archivo actualizado")
                                
                                nombre_descarga = f"PeruCompras_Actualizado_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                                
                                st.download_button(
                                    label="📥 Descargar Excel Actualizado",
                                    data=archivo_actualizado,
                                    file_name=nombre_descarga,
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    use_container_width=True
                                )
                                
                                st.success("✅ ¡Proceso completado exitosamente! El archivo mantiene su formato original.")
                            else:
                                st.error("❌ Error al procesar el archivo")
                
                with col3:
                    if st.button("🔄 Reset", use_container_width=True):
                        st.rerun()
                        
            except Exception as e:
                st.error(f"❌ Error al leer el archivo: {str(e)}")
                st.info("Asegúrese de que el archivo sea un Excel válido y no esté corrupto")

# TAB 3: Historial
with tab3:
    st.markdown("## 📊 Historial de Actualizaciones")
    
    if st.session_state.historial_precios:
        df_historial = pd.DataFrame(st.session_state.historial_precios)
        st.dataframe(df_historial, use_container_width=True)
        
        # Estadísticas del historial
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("Total actualizaciones", len(df_historial))
        with col2:
            st.metric("Total precios actualizados", df_historial['actualizados'].sum())
        with col3:
            st.metric("Promedio por actualización", f"{df_historial['actualizados'].mean():.1f}")
        
        if st.button("🗑️ Limpiar historial"):
            st.session_state.historial_precios = []
            st.rerun()
    else:
        st.info("No hay historial de actualizaciones aún. Realice una actualización para ver el historial aquí.")

# Footer
st.markdown("---")
st.markdown("""
<div style='text-align: center; padding: 1rem; color: #666;'>
    <p>✅ Mantiene formato y estilos originales del Excel</p>
    <p>🎯 Coincidencia exacta carácter por carácter | Desde fila 10, columna M</p>
    <p>📧 Soporte: Para cualquier problema, verifique que los números de parte coincidan exactamente</p>
    <hr>
    <p style='font-size: 0.8rem;'>© 2024 - Actualizador de Precios Perú Compras | Versión 2.0</p>
</div>
""", unsafe_allow_html=True)