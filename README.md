# Actualizador de Precios - Perú Compras

[![Streamlit App](https://static.streamlit.io/badges/streamlit_badge_black_white.svg)](https://share.streamlit.io)

Aplicación profesional para actualizar precios en archivos Excel del formato Perú Compras, manteniendo TODO el formato y estilo original.

## 🚀 Características

- ✅ **Preserva formato original** - Usa openpyxl para mantener exactamente el mismo estilo
- ✅ **Coincidencia exacta** - Carácter por carácter, sin omitir ningún caracter
- ✅ **Actualización selectiva** - Solo modifica la columna M desde la fila 10
- ✅ **Validación inteligente** - Detecta automáticamente columnas de números de parte y precios
- ✅ **Historial de cambios** - Registro de todas las actualizaciones realizadas
- ✅ **Interfaz profesional** - Diseño intuitivo y fácil de usar
- ✅ **Manejo de errores** - Reporte detallado de problemas encontrados

## 📋 Requisitos del Sistema

- Python 3.8 o superior
- 1GB de RAM mínimo (recomendado 2GB)
- 500MB de espacio en disco

## 🛠️ Instalación Local

```bash
# Clonar el repositorio
git clone https://github.com/tu-usuario/precios-peru-compras.git
cd precios-peru-compras

# Crear entorno virtual
python -m venv venv
source venv/bin/activate  # Linux/Mac
venv\Scripts\activate     # Windows

# Instalar dependencias
pip install -r requirements.txt

# Ejecutar la aplicación
streamlit run app.py