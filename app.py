import streamlit as st
import zipfile, io, json, os, subprocess, tempfile
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.pagebreak import Break
from PIL import Image, ImageOps, ExifTags
from google import genai
from google.genai import types
from pydantic import BaseModel

st.set_page_config(page_title="Generador F20 - Aterramiento", layout="wide")
st.title("⚡ Automatización F20: Detección Automática, Excel y PDF")

api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
if not api_key:
    st.error("❌ Falta configurar GEMINI_API_KEY en Settings -> Secrets.")
    st.stop()

client = genai.Client(api_key=api_key)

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
    bloque: int
    codigo: str
    descripcion: str
    combinar_con_siguiente: bool
    archivo: str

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

def buscar_imagen_bytes(nombre_buscado: str, imagenes_dict: dict) -> bytes | None:
    if not nombre_buscado:
        return None
    if nombre_buscado in imagenes_dict:
        return imagenes_dict[nombre_buscado]
    base_buscado = os.path.basename(nombre_buscado).strip().lower()
    for ruta_real, raw_bytes in imagenes_dict.items():
        if os.path.basename(ruta_real).strip().lower() == base_buscado:
            return raw_bytes
    for ruta_real, raw_bytes in imagenes_dict.items():
        if base_buscado in ruta_real.lower():
            return raw_bytes
    return None

def conservar_solo_logos_superiores(ws):
    """Mantiene logos anclados en las filas superiores (1 a 3) y elimina fotos viejas de abajo."""
    imagenes_a_conservar = []
    for img in ws._images:
        fila_ancla = 0
        try:
            if hasattr(img.anchor, "_from"):
                fila_ancla = img.anchor._from.row + 1
            elif isinstance(img.anchor, str):
                fila_ancla = int("".join(filter(str.isdigit, img.anchor)))
        except Exception:
            fila_ancla = 1
        if fila_ancla <= 3:
            imagenes_a_conservar.append(img)
    ws._images = imagenes_a_conservar

def ancho_columnas_px(ws, col_letras: list[str]) -> int:
    total = 0
    for col in col_letras:
        w = ws.column_dimensions[col].width
        if w is None:
            w = 8.43
        total += int(w * 7.5)
    return max(total, 260)

def alto_filas_px(ws, filas: list[int]) -> int:
    total = 0
    for f in filas:
        h = ws.row_dimensions[f].height
        if h is None:
            h = 15
        total += int(h * 1.333)
    return max(total, 240)

def insertar_imagen_centrada(ws, img_bytes: bytes, col_idx_0based: int, row_idx_0based: int, box_w_px: int, box_h_px: int, margen_px: int = 24):
    avail_w = max(80, box_w_px - 2 * margen_px)
    avail_h = max(80, box_h_px - 2 * margen_px)
    pil_im = Image.open(io.BytesIO(img_bytes))
    orig_w, orig_h = pil_im.size
    scale = min(avail_w / orig_w, avail_h / orig_h)
    new_w = max(10, int(orig_w * scale))
    new_h = max(10, int(orig_h * scale))
    
    offset_x = max(margen_px, (box_w_px - new_w) // 2)
    offset_y = max(margen_px, (box_h_px - new_h) // 2)

    xl_img = XLImage(io.BytesIO(img_bytes))
    xl_img.width = new_w
    xl_img.height = new_h

    marker = AnchorMarker(
        col=col_idx_0based,
        colOff=pixels_to_EMU(offset_x),
        row=row_idx_0based,
        rowOff=pixels_to_EMU(offset_y)
    )
    size = XDRPositiveSize2D(pixels_to_EMU(new_w), pixels_to_EMU(new_h))
    xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
    ws.add_image(xl_img)

def construir_excel_bytes(
    sitio, siterra, ticket, direccion, distrito, provincia, departamento,
    t_torre, altura, t_sitio, f_inicio, f_termino, dias, h_apertura, h_cierre,
    v1_edit, v2_edit, fotos_editadas, imagenes_dict
) -> bytes:
    wb = openpyxl.load_workbook("plantilla_f20.xlsx")
    ws = wb.active
    conservar_solo_logos_superiores(ws)
    ws.title = f"F20 - {sitio}"[:31]

    # Sección I
    ws["C4"], ws["J4"] = sitio, siterra
    ws["C5"] = direccion
    ws["C6"], ws["G6"], ws["J6"] = distrito, provincia, departamento
    ws["C7"], ws["G7"], ws["J7"] = t_torre, altura, t_sitio

    # Sección II se mantiene intacta desde plantilla_f20.xlsx (C9, H9, C10, H10, K10)

    # Sección III y IV
    ws["D12"], ws["H12"], ws["J12"], ws["L12"] = f_inicio, ticket, h_apertura, h_cierre
    ws["D14"], ws["H14"], ws["J14"] = f_inicio, f_termino, dias

    # Sección V
    for idx, linea in enumerate(v1_edit.split("\n")[:3]):
        ws[f"A{17+idx}"] = linea.strip().upper()
    for idx, linea in enumerate(v2_edit.split("\n")[:3]):
        ws[f"A{21+idx}"] = linea.strip().upper()

    # Filtrar fotos marcadas para incluir
    fotos_activas = [f for f in fotos_editadas if f.get("incluir", True)]

    # Agrupar en cuadros (combinando 2 fotos lado a lado si combinar_con_siguiente=True)
    cuadros = []
    i = 0
    while i < len(fotos_activas):
        actual = fotos_activas[i]
        if actual.get("combinar_con_siguiente") and i + 1 < len(fotos_activas):
            siguiente = fotos_activas[i + 1]
            cuadros.append({
                "codigo": str(actual["codigo"]).strip().upper(),
                "descripcion": str(actual["descripcion"]).strip().upper(),
                "archivos": [actual["archivo"], siguiente["archivo"]]
            })
            i += 2
        else:
            cuadros.append({
                "codigo": str(actual["codigo"]).strip().upper(),
                "descripcion": str(actual["descripcion"]).strip().upper(),
                "archivos": [actual["archivo"]]
            })
            i += 1

    # Limpiar filas inferiores desde la 27 para evitar filas vacías
    for merge in list(ws.merged_cells.ranges):
        if merge.min_row >= 27:
            ws.unmerge_cells(str(merge))
    if ws.max_row >= 27:
        ws.delete_rows(27, ws.max_row - 26)

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_item = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    font_item = Font(name="Calibri", size=9, bold=True)

    ancho_izq_px = ancho_columnas_px(ws, ["A", "B", "C", "D", "E", "F"])
    ancho_der_px = ancho_columnas_px(ws, ["G", "H", "I", "J", "K", "L"])

    # Reiniciar saltos de página manuales y controlar altura acumulada para evitar cortes
    ws.row_breaks = []
    altura_superior_pt = sum((ws.row_dimensions[r].height or 16) for r in range(1, 27))
    ALTURA_MAX_PAGINA_PT = 760  # Capacidad útil A4 vertical con ajuste a 1 página de ancho
    altura_acumulada_pt = altura_superior_pt
    ALTURA_BLOQUE_FOTOS_PT = 120 + 120 + 26  # 266 pt por bloque completo (2 filas foto + 1 fila actividad)

    fila_actual = 27
    for idx in range(0, len(cuadros), 2):
        # Si el bloque completo de 3 filas no cabe en la página actual, insertar salto de página ANTES del bloque
        if altura_acumulada_pt + ALTURA_BLOQUE_FOTOS_PT > ALTURA_MAX_PAGINA_PT and fila_actual > 27:
            ws.row_breaks.append(Break(id=fila_actual - 1))
            altura_acumulada_pt = 0

        par = cuadros[idx:idx+2]
        ws.row_dimensions[fila_actual].height = 120
        ws.row_dimensions[fila_actual + 1].height = 120
        ws.row_dimensions[fila_actual + 2].height = 26
        alto_box_px = alto_filas_px(ws, [fila_actual, fila_actual + 1])

        for lado, cuadro in enumerate(par):
            col_item = "A" if lado == 0 else "G"
            col_desc_ini = "B" if lado == 0 else "H"
            col_desc_fin = "F" if lado == 0 else "L"
            col_img_fin = "F" if lado == 0 else "L"
            col_idx_0 = 0 if lado == 0 else 6
            box_w = ancho_izq_px if lado == 0 else ancho_der_px

            ws.merge_cells(f"{col_item}{fila_actual}:{col_img_fin}{fila_actual+1}")

            fila_desc = fila_actual + 2
            ws[f"{col_item}{fila_desc}"] = cuadro["codigo"]
            ws[f"{col_item}{fila_desc}"].fill = fill_item
            ws[f"{col_item}{fila_desc}"].font = font_item
            ws[f"{col_item}{fila_desc}"].alignment = Alignment(horizontal="center", vertical="center")

            ws[f"{col_desc_ini}{fila_desc}"] = cuadro["descripcion"]
            ws[f"{col_desc_ini}{fila_desc}"].fill = fill_item
            ws[f"{col_desc_ini}{fila_desc}"].font = font_item
            ws[f"{col_desc_ini}{fila_desc}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.merge_cells(f"{col_desc_ini}{fila_desc}:{col_desc_fin}{fila_desc}")

            imgs_pil = []
            for arch in cuadro["archivos"]:
                raw_bytes = buscar_imagen_bytes(arch, imagenes_dict)
                if raw_bytes:
                    im = ImageOps.exif_transpose(Image.open(io.BytesIO(raw_bytes))).convert("RGB")
                    imgs_pil.append(im)

            if imgs_pil:
                if len(imgs_pil) == 2:
                    h_target = 650
                    r1 = imgs_pil[0].resize((int(imgs_pil[0].width * h_target / imgs_pil[0].height), h_target))
                    r2 = imgs_pil[1].resize((int(imgs_pil[1].width * h_target / imgs_pil[1].height), h_target))
                    final_im = Image.new("RGB", (r1.width + r2.width + 18, h_target), (255, 255, 255))
                    final_im.paste(r1, (0, 0))
                    final_im.paste(r2, (r1.width + 18, 0))
                else:
                    final_im = imgs_pil[0]

                final_im.thumbnail((950, 750))
                img_buf = io.BytesIO()
                final_im.save(img_buf, format="JPEG", quality=88)
                insertar_imagen_centrada(
                    ws, img_buf.getvalue(),
                    col_idx_0based=col_idx_0,
                    row_idx_0based=fila_actual - 1,
                    box_w_px=box_w,
                    box_h_px=alto_box_px,
                    margen_px=24
                )

        if len(par) == 1:
            ws.merge_cells(f"G{fila_actual}:L{fila_actual+2}")

        for r in range(fila_actual, fila_actual + 3):
            for c in range(1, 13):
                ws.cell(row=r, column=c).border = border_all

        altura_acumulada_pt += ALTURA_BLOQUE_FOTOS_PT
        fila_actual += 3

    # Verificar que el bloque de firmas (aprox 85 pt) no quede partido entre dos hojas
    ALTURA_FIRMAS_PT = 85
    if altura_acumulada_pt + ALTURA_FIRMAS_PT > ALTURA_MAX_PAGINA_PT:
        ws.row_breaks.append(Break(id=fila_actual - 1))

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

    # Configuración de página cuadrada y sin bordes laterales vacíos al imprimir o exportar a PDF
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.2
    ws.page_margins.right = 0.2
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.25
    ws.page_margins.header = 0.1
    ws.page_margins.footer = 0.1

    excel_out = io.BytesIO()
    wb.save(excel_out)
    return excel_out.getvalue()

def convertir_excel_a_pdf(excel_bytes: bytes) -> bytes | None:
    with tempfile.TemporaryDirectory() as tmpdir:
        xlsx_path = os.path.join(tmpdir, "informe_f20.xlsx")
        with open(xlsx_path, "wb") as f:
            f.write(excel_bytes)
        try:
            subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", tmpdir, xlsx_path],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE
            )
            pdf_path = os.path.join(tmpdir, "informe_f20.pdf")
            if os.path.exists(pdf_path):
                with open(pdf_path, "rb") as f:
                    return f.read()
        except Exception as e:
            st.error(f"Error al convertir a PDF (verifica que packages.txt esté en GitHub): {e}")
    return None

# --- INTERFAZ ---
col_top1, col_top2 = st.columns([3, 1])
with col_top1:
    zip_file = st.file_uploader("📂 Sube el archivo .ZIP de la intervención", type=["zip"])
with col_top2:
    max_fotos = st.slider("Cantidad máxima de fotos puntuales", min_value=14, max_value=50, value=28)

if zip_file and st.button("🚀 Analizar .ZIP y Seleccionar Fotos Puntuales"):
    with st.spinner(f"Extrayendo datos y seleccionando entre 14 y {max_fotos} fotos clave..."):
        zip_bytes = zip_file.read()
        imagenes_dict = {}
        textos_internos = []
        
        prompt_parts = [
            f"Actúa como ingeniero especialista en telecomunicaciones. Nombre del archivo ZIP: '{zip_file.name}'. "
            "Actividad: SUMINISTRO E INSTALACIÓN DE ATERRAMIENTO (CABLE DE BAJADA, ATERRAMIENTOS, BARRAS). "
            "1) DETECTA AUTOMÁTICAMENTE desde el nombre del ZIP, notas internas, metadatos EXIF y marcas de agua de Timestamp Camera: "
            "Nombre del Sitio, Código Siterra, Dirección y Coordenadas, Distrito, Provincia, Departamento, Tipo de Torre, Altura, Tipo de Sitio, Ticket, "
            "Fecha Inicio, Fecha Término, Horas y Días de ejecución. Si algún dato no aparece, pon '[COMPLETAR]'. "
            f"2) SELECCIÓN PUNTUAL DE FOTOS (MÍNIMO 14 FOTOS, MÁXIMO {max_fotos} FOTOS): "
            "Evalúa todas las fotos disponibles y selecciona OBLIGATORIAMENTE al menos 14 fotos puntuales (y hasta un máximo de "
            f"{max_fotos} si la variedad de trabajos lo amerita), descartando fotos borrosas o repetidas. "
            "Ordénalas en los 7 bloques: 1=Panorámica Site, 2=Site General, 3=Equipos, 4=Antes, 5=Proceso Instalación, "
            "6=Después (Aterramientos y Barras), 7=Finales Panorámicas. "
            "Usa códigos correlativos numéricos cortos (1.01, 1.02, 2.01...) y descripciones técnicas en MAYÚSCULAS. "
            "Si dos fotos consecutivas complementan la misma partida, marca combinar_con_siguiente=true (incluir=true en ambas). "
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
                    pil_img = Image.open(io.BytesIO(raw))
                    exif_str = extraer_exif_basico(pil_img)
                    
                    img = ImageOps.exif_transpose(pil_img)
                    img.thumbnail((360, 360))
                    buf = io.BytesIO()
                    img.convert("RGB").save(buf, format="JPEG", quality=48)
                    
                    prompt_parts.append(f"Archivo: {name} | Metadatos EXIF: {exif_str}")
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
        resultado = json.loads(resp.text)

        # Garantizar en Python que se cumpla el mínimo de 14 fotos (si el ZIP tiene >= 14 fotos)
        fotos_ia = resultado.get("fotos", [])
        for f in fotos_ia:
            f["incluir"] = True
        
        archivos_ya_listados = {os.path.basename(f["archivo"]).lower() for f in fotos_ia}
        if len(fotos_ia) < 14 and len(imagenes_dict) > len(fotos_ia):
            for ruta_zip in sorted(imagenes_dict.keys()):
                if len(fotos_ia) >= 14:
                    break
                if os.path.basename(ruta_zip).lower() not in archivos_ya_listados:
                    fotos_ia.append({
                        "incluir": True,
                        "bloque": 5,
                        "codigo": f"5.{len(fotos_ia)+1:02d}",
                        "descripcion": "EVIDENCIA COMPLEMENTARIA DE INTERVENCIÓN EN CAMPO",
                        "combinar_con_siguiente": False,
                        "archivo": ruta_zip
                    })
                    archivos_ya_listados.add(os.path.basename(ruta_zip).lower())

        resultado["fotos"] = fotos_ia[:max_fotos]
        st.session_state["resultado"] = resultado

if "resultado" in st.session_state:
    res = st.session_state["resultado"]
    ds = res["datos_sitio"]
    
    st.success(f"✅ Datos extraídos y {len(res['fotos'])} fotos puntuales seleccionadas (de {len(st.session_state['imagenes_dict'])} totales en el ZIP).")
    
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
        
        st.info("ℹ️ **Sección II (Datos del Proveedor) y Logo ATP:** Se conservarán automáticamente de tu plantilla base.")

    st.subheader("📝 Sección V: Textos Técnicos")
    v1_edit = st.text_area("V1. Antecedentes y Acciones Correctivas", "\n".join(res["v1_lineas"]), height=120)
    v2_edit = st.text_area("V2. Acciones Preventivas Futuras", "\n".join(res["v2_lineas"]), height=100)

    st.subheader("🖼️ Sección VI: Fotos Puntuales Seleccionadas (14 a 50 fotos)")
    fotos_editadas = st.data_editor(
        res["fotos"],
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "incluir": st.column_config.CheckboxColumn("Incluir", default=True),
            "bloque": st.column_config.NumberColumn("Bloque (1-7)", min_value=1, max_value=7, step=1),
            "codigo": st.column_config.TextColumn("Ítem"),
            "descripcion": st.column_config.TextColumn("Descripción (MAYÚSCULAS)"),
            "combinar_con_siguiente": st.column_config.CheckboxColumn("Juntar 2 fotos"),
            "archivo": st.column_config.TextColumn("Archivo en ZIP")
        }
    )

    total_incluidas = sum(1 for f in fotos_editadas if f.get("incluir", True))
    st.caption(f"Total de fotografías marcadas para incluir en el reporte: **{total_incluidas}**")

    col_btn1, col_btn2 = st.columns(2)
    with col_btn1:
        if st.button("📊 Generar y Descargar Excel F20 (.xlsx)", use_container_width=True):
            excel_bytes = construir_excel_bytes(
                sitio, siterra, ticket, direccion, distrito, provincia, departamento,
                t_torre, altura, t_sitio, f_inicio, f_termino, dias, h_apertura, h_cierre,
                v1_edit, v2_edit, fotos_editadas, st.session_state["imagenes_dict"]
            )
            nombre_xlsx = f"F20_{siterra}_{sitio.replace(' ', '_')}.xlsx"
            st.download_button(
                label=f"⬇️ Descargar {nombre_xlsx}",
                data=excel_bytes,
                file_name=nombre_xlsx,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

    with col_btn2:
        if st.button("📄 Generar y Descargar PDF Cuadrado (Sin Cortes)", use_container_width=True):
            with st.spinner("Generando PDF cuadrado sin cortes en cuadros ni bordes vacíos..."):
                excel_bytes = construir_excel_bytes(
                    sitio, siterra, ticket, direccion, distrito, provincia, departamento,
                    t_torre, altura, t_sitio, f_inicio, f_termino, dias, h_apertura, h_cierre,
                    v1_edit, v2_edit, fotos_editadas, st.session_state["imagenes_dict"]
                )
                pdf_bytes = convertir_excel_a_pdf(excel_bytes)
                if pdf_bytes:
                    nombre_pdf = f"F20_{siterra}_{sitio.replace(' ', '_')}.pdf"
                    st.download_button(
                        label=f"⬇️ Descargar {nombre_pdf}",
                        data=pdf_bytes,
                        file_name=nombre_pdf,
                        mime="application/pdf",
                        use_container_width=True
                    )
