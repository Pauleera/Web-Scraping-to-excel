import streamlit as st
import pandas as pd
import numpy as np
from bs4 import BeautifulSoup
import io
from datetime import datetime

# Configuración de la página
st.set_page_config(
    page_title="HTML a Excel",
    layout="wide"
)

# Título de la aplicación
st.title("📊 Procesador HTML a Excel")
st.markdown("Sube uno o más archivos HTML para extraer datos de tablas y convertirlos a formato Excel")

# Función para procesar el HTML
def process_html(html_content):
    """
    Procesa el contenido HTML y extrae los datos de la tabla
    """
    soup = BeautifulSoup(html_content, "lxml")
    
    # Extraer las filas de la tabla
    table_rows = soup.find_all("tr")
    data = []
    
    for row in table_rows:
        cells = row.find_all("td")
        if len(cells) >= 7:  # Asegurar que haya suficientes columnas
            nombre = cells[3].get_text(strip=True) if len(cells) > 3 else ""
            email = cells[4].get_text(strip=True) if len(cells) > 4 else ""
            telefono = cells[5].get_text(strip=True) if len(cells) > 5 else ""
            codigo_tr = cells[6].get_text(strip=True) if len(cells) > 6 else ""
            programa = cells[7].get_text(strip=True) if len(cells) > 7 else ""
            e_g = cells[8].get_text(strip=True) if len(cells) > 8 else ""
            lead = cells[9].get_text(strip=True) if len(cells) > 9 else ""
            
            data.append([nombre, email, telefono, codigo_tr, programa, e_g, lead])
    
    return data

# Función para convertir DataFrame a Excel
def to_excel(df):
    """
    Convierte el DataFrame a formato Excel en memoria
    """
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Datos_Interesados')
    processed_data = output.getvalue()
    return processed_data

# Interfaz principal
uploaded_files = st.file_uploader(
    "Sube tus archivos HTML", 
    type=['html', 'htm'],
    accept_multiple_files=True,
    help="Puedes seleccionar múltiples archivos HTML"
)

if uploaded_files:
    try:
        all_data = []
        
        # Procesar cada archivo
        with st.spinner(f'Procesando {len(uploaded_files)} archivo(s) HTML...'):
            for uploaded_file in uploaded_files:
                html_content = uploaded_file.read().decode('utf-8')
                file_data = process_html(html_content)
                all_data.extend(file_data)
        
        if all_data:
            # Crear DataFrame con todos los datos
            df = pd.DataFrame(all_data, columns=[
                "Nombre", "E-mail", "Teléfono", "Código Trazabilidad", 
                "Programa", "Estado gestión", "Lead"
            ])
            df['Programa'] = df['Programa'].replace('', np.nan)
            df = df.dropna(subset=['Programa'])

            df = df.reset_index(drop=True)
            print("**Aqui el df")
            print(df.info())
            
            st.success(f"✅ Procesados {len(uploaded_files)} archivo(s). Se encontraron {len(df)} registros.")
            
            # Mostrar estadísticas
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("Total de registros", len(df))
            with col2:
                st.metric("Archivos procesados", len(uploaded_files))
            with col3:
                st.metric("Emails válidos", df['E-mail'].str.contains('@').sum())
            
            # Vista previa de los datos
            st.subheader("📋 Tabla de resultados")
            st.info("💡 **Para copiar**: Presiona **Ctrl+A** para seleccionar toda la tabla, luego **Ctrl+C** para copiar")
            
            st.dataframe(df, use_container_width=True)
            
            # Generar archivo Excel
            excel_data = to_excel(df)
            
            # Generar nombre de archivo con timestamp
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"datos_interesados_{timestamp}.xlsx"
            
            # Botón de descarga
            st.download_button(
                label="📁 Descargar en archivo Excel",
                data=excel_data,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True
            )

            agrupados = df.groupby('Programa').size()
            st.subheader("📋 Conteo de Programas")
            st.bar_chart(agrupados)
        
        else:
            st.warning("⚠️ No se encontraron datos válidos en los archivos HTML.")
    
    except Exception as e:
        st.error(f"❌ Error al procesar los archivos: {str(e)}")

    

else:
    st.info("👆 Sube uno o más archivos HTML para comenzar el procesamiento")

# Footer

# Crear el gráfico de barras horizontal


st.markdown("---")