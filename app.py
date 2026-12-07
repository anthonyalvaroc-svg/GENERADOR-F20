import streamlit as st
import zipfile, io, json, os
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from PIL import Image, ImageOps, ExifTags
from google import genai
from google.genai import types
from pydantic import BaseModel

st.set_page_config(page_title="Generador F20 - Aterramiento", layout="wide")
st.title("⚡ Automatización F20: Detección Automática desde .ZIP")

client = genai.Client()

class DatosDetectados(BaseModel):
    nombre_sitio: str
    codigo_siterra: str
    direccion_coordenadas: str
    distrito: str
    provincia: str
    departamento: str
    tipo_torre: str
    altura_torre: str
    tipo_sitio: str
    ticket_atencion: str
    fecha_inicio: str
    fecha_termino: str
    hora_apertura: str
    hora_cierre: str
    dias_ejecucion: int

class FotoItem(BaseModel):
    incluir: bool
    archivo: str
    bloque: int
    codigo: str
    descripcion: str
    combinar_con_siguiente: bool

class RespuestaCompleta(BaseModel):
    datos_sitio: DatosDetectados
    v1_lineas: list[str]
    v2_lineas: list[str]
    fotos: list[FotoItem]

def extraer_exif_basico(img: Image.Image) -> str:
    info = []
    exif = img.getexif()
    if exif:
        for tag_id, val in exif.items():
            tag = ExifTags.TAGS.get(tag_id, tag_id)
            if tag in ("DateTimeOriginal", "DateTime", "GPSInfo"):
                info.append(f"{tag}: {val}")
    return " | ".join(info)

zip_file = st.file_uploader("📂 Sube el archivo .ZIP de la intervención (detectará sitio, fechas, dirección y fotos)", type=["zip"])

if zip_file and st.button("🚀 Analizar .ZIP y Autocompletar Todo"):
    with st.spinner("Extrayendo metadatos, leyendo Timestamp Camera y seleccionando fotos clave (14 a 30)..."):
        zip_bytes = zip_file.read()
        imagenes_dict = {}
        textos_internos = []
        
        prompt_parts = [
            f"Actúa como ingeniero de telecomunicaciones. Nombre del archivo ZIP subido: '{zip_file.name}'. "
            "Actividad: SUMINISTRO E INSTALACIÓN DE ATERRAMIENTO (CABLE DE BAJADA, ATERRAMIENTOS, BARRAS). "
            "1) DETECTA AUTOMÁTICAMENTE desde el nombre del ZIP, notas internas, metadatos EXIF y marcas de agua de Timestamp Camera en las fotos: "
            "Nombre del Sitio, Código Siterra, Dirección y Coordenadas, Distrito, Provincia, Departamento, Tipo de Torre, Altura, Tipo de Sitio, Ticket, "
            "Fecha Inicio (foto más antigua), Fecha Término (foto más reciente), Horas y Días de ejecución. Si algún dato no aparece, pon '[COMPLETAR]'. "
            "2) SELECCIÓN PUNTUAL DE FOTOS (MÍNIMO 14 FOTOS Y MÁXIMO 30 FOTOS): "
            "Evalúa la complejidad y variedad de frentes de trabajo del ZIP. Si los trabajos lo ameritan (varios pozos, barras, bajadas, soldaduras), "
            "selecciona entre 14 y 30 fotos puntuales con incluir=True; descarta fotos repetidas o borrosas con incluir=False. "
            "Clasifica en los 7 bloques: 1=Panorámica Site, 2=Site General, 3=Equipos, 4=Antes, 5=Proceso Instalación, "
            "6=Después (Aterramientos y Barras), 7=Finales Panorámicas. "
            "Usa códigos numéricos correlativos por bloque (1.01, 1.02, 2.01...) y descripciones técnicas breves en MAYÚSCULAS. "
            "IMPORTANTE: En el campo 'archivo', pon EXACTAMENTE el nombre de archivo tal como te lo entrego. "
            "Cuando dos fotos complementen una misma partida o detalle (ej. vista general + detalle de unión/barra), marca combinar_con_siguiente=True "
            "en la primera de ellas para colocar 2 fotos lado a lado en el mismo cuadro. "
            "3) REDACTA V1 (3 párrafos en MAYÚSCULAS) y V2 (3 párrafos en MAYÚSCULAS)."
        ]

        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as z:
            for name in sorted(z.namelist()):
                if "__MACOSX" in name or name.split("/")[-1].startswith("._") or name.endswith("/"):
                    continue
                if name.lower().endswith((".txt", ".csv", ".json")):
                    try:
                        textos_internos.append(f"Nota ({name}): " + z.read(name).decode("utf-8", errors="ignore"))
                    except Exception:
                        pass
                elif name.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
                    raw = z.read(name)
                    imagenes_dict[name] = raw
                    base_name = os.path.basename(name)
                    imagenes_dict[base_name] = raw
                    
                    pil_img = Image.open(io.BytesIO(raw))
                    exif_str = extraer_exif_basico(pil_img)
                    
                    img = ImageOps.exif_transpose(pil_img)
                    img.thumbnail((380, 380))
                    buf = io.BytesIO()
                    img.convert("RGB").save(buf, format="JPEG", quality=50)
                    
                    prompt_parts.append(f"Archivo: {base_name} | Metadatos EXIF: {exif_str}")
                    prompt_parts.append(types.Part.from_bytes(data=buf.getvalue(), mime_type="image/jpeg"))

        if textos_internos:
            prompt_parts.append("Archivos de texto encontrados en el ZIP:\n" + "\n".join(textos_internos))

        st.session_state["imagenes_dict"] = imagenes_dict

        resp = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt_parts,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=RespuestaCompleta,
                temperature=0.1
            )
        )
        st.session_state["resultado"] = json.loads(resp.text)

if "resultado" in st.session_state:
    res = st.session_state["resultado"]
    ds = res["datos_sitio"]
    
    st.success("✅ Datos extraídos automáticamente. Verifica o ajusta cualquier campo si es necesario:")
    
    with st.expander("📋 Sección I, III y IV: Datos Detectados del Sitio y Fechas (Editable)", expanded=True):
        c1, c2, c3 = st.columns(3)
        sitio = c1.text_input("Nombre del Sitio", ds["nombre_sitio"])
        siterra = c2.text_input("Código Siterra", ds["codigo_siterra"])
        ticket = c3.text_input("N° Ticket Atención", ds["ticket_atencion"])
        
        direccion = st.text_input("Dirección y Coordenadas", ds["direccion_coordenadas"])
        
        c4, c5, c6 = st.columns(3)
        distrito = c4.text_input("Distrito", ds["distrito"])
        provincia = c5.text_input("Provincia", ds["provincia"])
        departamento = c6.text_input("Departamento", ds["departamento"])
        
        c7, c8, c9 = st.columns(3)
        t_torre = c7.text_input("Tipo de Torre", ds["tipo_torre"])
        altura = c8.text_input("Altura Torre", ds["altura_torre"])
        t_sitio = c9.text_input("Tipo de Sitio", ds["tipo_sitio"])
        
        c10, c11, c12, c13, c14 = st.columns(5)
        f_inicio = c10.text_input("Fecha Inicio", ds["fecha_inicio"])
        f_termino = c11.text_input("Fecha Término", ds["fecha_termino"])
        dias = c12.number_input("Días Ejecución", value=max(1, int(ds["dias_ejecucion"])), min_value=1)
        h_apertura = c13.text_input("Hora Apertura", ds["hora_apertura"])
        h_cierre = c14.text_input("Hora Cierre", ds["hora_cierre"])
        
        st.info("ℹ️ **Sección II (Datos del Proveedor):** Se mantendrán automáticamente los datos fijos de tu plantilla base (`C9`, `H9`, `C10`, `H10`, `K10`).")

    st.subheader("📝 Sección V: Textos Técnicos")
    v1_edit = st.text_area("V1. Antecedentes y Acciones Correctivas", "\n".join(res["v1_lineas"]), height=120)
    v2_edit = st.text_area("V2. Acciones Preventivas Futuras", "\n".join(res["v2_lineas"]), height=100)

    st.subheader("🖼️ Sección VI: Selección de Fotos Puntuales (14 a 30 fotos)")
    max_fotos = st.slider("Tope máximo de fotos puntuales a incluir en el Excel:", min_value=14, max_value=30, value=24)
    fotos_editadas = st.data_editor(res["fotos"], num_rows="dynamic", use_container_width=True)

    if st.button("📥 Generar y Descargar Excel F20 Final"):
        wb = openpyxl.load_workbook("plantilla_f20.xlsx")
        ws = wb.active
        ws._images.clear()
        ws.title = f"F20 - {sitio}"[:31]

        ws["C4"], ws["J4"] = sitio, siterra
        ws["C5"] = direccion
        ws["C6"], ws["G6"], ws["J6"] = distrito, provincia, departamento
        ws["C7"], ws["G7"], ws["J7"] = t_torre, altura, t_sitio

        ws["D12"], ws["H12"], ws["J12"], ws["L12"] = f_inicio, ticket, h_apertura, h_cierre
        ws["D14"], ws["H14"], ws["J14"] = f_inicio, f_termino, dias

        for idx, linea in enumerate(v1_edit.split("\n")[:3]):
            ws[f"A{17+idx}"] = linea.strip().upper()
        for idx, linea in enumerate(v2_edit.split("\n")[:3]):
            ws[f"A{21+idx}"] = linea.strip().upper()

        fotos_activas = [f for f in fotos_editadas if f.get("incluir", True)][:max_fotos]
        if len(fotos_activas) < 14 and len(fotos_editadas) >= 14:
            fotos_activas = fotos_editadas[:14]

        cuadros = []
        i = 0
        while i < len(fotos_activas):
            actual = fotos_activas[i]
            if actual.get("combinar_con_siguiente") and i + 1 < len(fotos_activas):
                siguiente = fotos_activas[i + 1]
                cuadros.append({
                    "codigo": str(actual["codigo"]).upper(),
                    "descripcion": str(actual["descripcion"]).upper(),
                    "archivos": [actual["archivo"], siguiente["archivo"]]
                })
                i += 2
            else:
                cuadros.append({
                    "codigo": str(actual["codigo"]).upper(),
                    "descripcion": str(actual["descripcion"]).upper(),
                    "archivos": [actual["archivo"]]
                })
                i += 1

        for merge in list(ws.merged_cells.ranges):
            if merge.min_row >= 27:
                ws.unmerge_cells(str(merge))
        if ws.max_row >= 27:
            ws.delete_rows(27, ws.max_row - 26)

        thin = Side(border_style="thin", color="000000")
        border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
        fill_item = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        font_item = Font(name="Calibri", size=9, bold=True)

        imagenes_lookup = {k.lower(): v for k, v in st.session_state["imagenes_dict"].items()}

        fila_actual = 27
        for idx in range(0, len(cuadros), 2):
            par = cuadros[idx:idx+2]
            ws.row_dimensions[fila_actual].height = 24
            ws.row_dimensions[fila_actual + 1].height = 115
            ws.row_dimensions[fila_actual + 2].height = 115

            for lado, cuadro in enumerate(par):
                col_item = "A" if lado == 0 else "G"
                col_desc_ini = "B" if lado == 0 else "H"
                col_desc_fin = "F" if lado == 0 else "L"
                col_img_fin = "F" if lado == 0 else "L"

                ws[f"{col_item}{fila_actual}"] = cuadro["codigo"]
                ws[f"{col_item}{fila_actual}"].fill = fill_item
                ws[f"{col_item}{fila_actual}"].font = font_item
                ws[f"{col_item}{fila_actual}"].alignment = Alignment(horizontal="center", vertical="center")

                ws[f"{col_desc_ini}{fila_actual}"] = cuadro["descripcion"]
                ws[f"{col_desc_ini}{fila_actual}"].fill = fill_item
                ws[f"{col_desc_ini}{fila_actual}"].font = font_item
                ws[f"{col_desc_ini}{fila_actual}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

                ws.merge_cells(f"{col_desc_ini}{fila_actual}:{col_desc_fin}{fila_actual}")
                ws.merge_cells(f"{col_item}{fila_actual+1}:{col_img_fin}{fila_actual+2}")

                imgs_pil = []
                for arch in cuadro["archivos"]:
                    clave = os.path.basename(str(arch)).strip().lower()
                    if clave in imagenes_lookup:
                        im = ImageOps.exif_transpose(Image.open(io.BytesIO(imagenes_lookup[clave]))).convert("RGB")
                        imgs_pil.append(im)

                if imgs_pil:
                    if len(imgs_pil) == 2:
                        h_target = 600
                        r1 = imgs_pil[0].resize((int(imgs_pil[0].width * h_target / imgs_pil[0].height), h_target))
                        r2 = imgs_pil[1].resize((int(imgs_pil[1].width * h_target / imgs_pil[1].height), h_target))
                        final_im = Image.new("RGB", (r1.width + r2.width + 10, h_target), (255, 255, 255))
                        final_im.paste(r1, (0, 0))
                        final_im.paste(r2, (r1.width + 10, 0))
                    else:
                        final_im = imgs_pil[0]

                    final_im.thumbnail((420, 290))
                    img_buf = io.BytesIO()
                    final_im.save(img_buf, format="JPEG", quality=85)
                    xl_img = XLImage(img_buf)
                    ws.add_image(xl_img, f"{col_item}{fila_actual+1}")

            for r in range(fila_actual, fila_actual + 3):
                for c in range(1, 13):
                    ws.cell(row=r, column=c).border = border_all

            fila_actual += 3

        fila_actual += 1
        ws[f"A{fila_actual}"] = f"ELABORADO POR (CONTRATISTA - {ws['C9'].value})"
        ws[f"G{fila_actual}"] = "CONFORMIDAD / SUPERVISIÓN"
        ws[f"A{fila_actual}"].font = font_item
        ws[f"G{fila_actual}"].font = font_item
        ws[f"A{fila_actual}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"G{fila_actual}"].alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(f"A{fila_actual}:F{fila_actual}")
        ws.merge_cells(f"G{fila_actual}:L{fila_actual}")
        
        ws.row_dimensions[fila_actual + 1].height = 50
        ws[f"A{fila_actual+1}"] = f"_________________________________________\n{ws['H10'].value}\n{ws['C9'].value}"
        ws[f"G{fila_actual+1}"] = "_________________________________________\nSUPERVISOR / CLIENTE\nFIRMA Y SELLO"
        ws[f"A{fila_actual+1}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws[f"G{fila_actual+1}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.merge_cells(f"A{fila_actual+1}:F{fila_actual+1}")
        ws.merge_cells(f"G{fila_actual+1}:L{fila_actual+1}")

        for r in [fila_actual, fila_actual + 1]:
            for c in range(1, 13):
                ws.cell(row=r, column=c).border = border_all

        excel_out = io.BytesIO()
        wb.save(excel_out)
        nombre_salida = f"F20_{siterra}_{sitio.replace(' ', '_')}.xlsx"
        
        st.download_button(
            label=f"⬇️ Descargar {nombre_salida}",
            data=excel_out.getvalue(),
            file_name=nombre_salida,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
