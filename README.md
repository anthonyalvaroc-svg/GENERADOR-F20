# Generador Automático de Informes F20 (Suministro e Instalación de Aterramiento)

Aplicación web en Streamlit para automatizar la generación del **Formato de Informe Final de MC (F20)** a partir de un archivo `.zip` con fotografías de campo.

## Características
- **Detección automática desde .ZIP:** Extrae Nombre del Sitio, Código Siterra, Dirección, Coordenadas, Fechas y Días de ejecución desde metadatos EXIF, marcas de Timestamp Camera y nombres de archivos.
- **Datos fijos de proveedor:** Conserva intactos los datos del contratista en la Sección II (`C9`, `H9`, `C10`, `H10`, `K10`).
- **Clasificación en 7 etapas:** Ordena automáticamente las fotografías y permite combinar 2 fotos por cuadro antes de exportar el `.xlsx`.

## Despliegue en Streamlit Community Cloud
1. Sube estos archivos a un repositorio en GitHub.
2. Conecta el repositorio en [share.streamlit.io](https://share.streamlit.io).
3. En **Settings -> Secrets**, agrega:
   ```toml
   GEMINI_API_KEY = "tu_clave_api_de_gemini"
   ```
