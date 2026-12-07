import streamlit as st
import zipfile, io, os, json, subprocess, tempfile
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.pagebreak import Break, RowBreak
from PIL import Image, ImageOps, ExifTags
from google import genai
from google.genai import types
from pydantic import BaseModel

st.set_page_config(page_title="Generador F20 - Aterramiento", layout="wide")
st.title("⚡ Automatización F20: Informe Puntual (Excel y PDF)")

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

def buscar_bytes_imagen(nombre_buscado: str, imagenes_dict: dict) -> bytes | None:
    if not nombre_buscado:
        return None
    if nombre_buscado in imagenes_dict:
        return imagenes_dict[nombre_buscado]
    base_buscada = os.path.basename(nombre_buscado).strip().lower()
    for k, v in imagenes_dict.items():
        if os.path.basename(k).strip().lower() == base_buscada:
            return v
    return None

def obtener_ancho_columna_px(ws, col_letter: str) -> float:
    width = ws.column_dimensions[col_letter].width
    if width is None:
        width = 8.43
    return width * 7.0 + 5.0

def insertar_imagen_centrada(ws, pil_img: Image.Image, col_inicio: str, col_fin: str, fila_top: int, fila_bottom: int, margen_px: int = 24):
    cols = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
    idx_ini = cols.index(col_inicio)
    idx_fin = cols.index(col_fin)
    
    ancho_total_px = sum(obtener_ancho_columna_px(ws, cols[c]) for c in range(idx_ini, idx_fin + 1))
    alto_total_px = 0.0
    for r in range(fila_top, fila_bottom + 1):
        h_pt = ws.row_dimensions[r].height or 15.0
        alto_total_px += h_pt * (96.0 / 72.0)

    max_w = max(40, int(ancho_total_px - margen_px * 2))
    max_h = max(40, int(alto_total_px - margen_px * 2))

    img_resized = pil_img.copy()
    img_resized.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)

    img_buf = io.BytesIO()
    img_resized.save(img_buf, format="JPEG", quality=88)
    xl_img = XLImage(img_buf)

    offset_x_px = max(margen_px, (ancho_total_px - img_resized.width) / 2.0)
    offset_y_px = max(margen_px, (alto_total_px - img_resized.height) / 2.0)

    marker = AnchorMarker(
        col=idx_ini,
        colOff=pixels_to_EMU(offset_x_px),
        row=fila_top - 1,
        rowOff=pixels_to_EMU(offset_y_px)
    )
    size = XDRPositiveSize2D(
        cx=pixels_to_EMU(img_resized.width),
        cy=pixels_to_EMU(img_resized.height)
    )
    xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
    ws.add_image(xl_img)

def conservar_solo_logos_superiores(ws, fila_limite: int = 4):
    imagenes_a_conservar = []
    for img in ws._images:
        anchor = getattr(img, "anchor", None)
        fila_img = None
        if hasattr(anchor, "_from") and anchor._from is not None:
            fila_img = anchor._from.row
        elif isinstance(anchor, str):
            digits = "".join(c for c in anchor if c.isdigit())
            if digits:
                fila_img = int(digits) - 1
        if fila_img is not None and fila_img < fila_limite:
            imagenes_a_conservar.append(img)
    ws._images = imagenes_a_conservar

def construir_excel_bytes(
    sitio, siterra, ticket, direccion, distrito, provincia, departamento,
    t_torre, altura, t_sitio, f_inicio, f_termino, dias, h_apertura, h_cierre,
    v1_edit, v2_edit, fotos_editadas, imagenes_dict
) -> bytes:
    wb = openpyxl.load_workbook("plantilla_f20.xlsx")
    ws = wb.active
    conservar_solo_logos_superiores(ws, fila_limite=4)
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

    fotos_filtradas = [f for f in fotos_editadas if f.get("incluir", True)]

    cuadros = []
    i = 0
    contador_por_bloque = {}
    while i < len(fotos_filtradas):
        actual = fotos_filtradas[i]
        b = int(actual.get("bloque", 1))
        contador_por_bloque[b] = contador_por_bloque.get(b, 0) + 1
        codigo_limpio = f"{b}.{contador_por_bloque[b]:02d}"
        desc_mayus = str(actual.get("descripcion", "")).strip().upper()

        if actual.get("combinar_con_siguiente") and i + 1 < len(fotos_filtradas):
            siguiente = fotos_filtradas[i + 1]
            cuadros.append({
                "codigo": codigo_limpio,
                "descripcion": desc_mayus,
                "archivos": [actual["archivo"], siguiente["archivo"]]
            })
            i += 2
        else:
            cuadros.append({
                "codigo": codigo_limpio,
                "descripcion": desc_mayus,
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
    font_firma = Font(name="Calibri", size=9, bold=False)

    ws.row_breaks = RowBreak()

    altura_superior_pt = sum((ws.row_dimensions[r].height or 16.0) for r in range(1, 27))
    ALTURA_MAX_PAGINA_PT = 740.0
    ALTURA_BLOQUE_FOTOS_PT = 266.0
    ALTURA_FIRMAS_PT = 85.0
    altura_acumulada_hoja = altura_superior_pt

    fila_actual = 27
    for idx in range(0, len(cuadros), 2):
        if altura_acumulada_hoja + ALTURA_BLOQUE_FOTOS_PT > ALTURA_MAX_PAGINA_PT and fila_actual > 27:
            ws.row_breaks.append(Break(id=fila_actual - 1))
            altura_acumulada_hoja = 0.0

        par = cuadros[idx:idx+2]
        ws.row_dimensions[fila_actual].height = 120
        ws.row_dimensions[fila_actual + 1].height = 120
        ws.row_dimensions[fila_actual + 2].height = 26

        for lado, cuadro in enumerate(par):
            col_ini = "A" if lado == 0 else "G"
            col_desc_ini = "B" if lado == 0 else "H"
            col_fin = "F" if lado == 0 else "L"
            fila_desc = fila_actual + 2

            ws.merge_cells(f"{col_ini}{fila_actual}:{col_fin}{fila_actual+1}")

            ws[f"{col_ini}{fila_desc}"] = cuadro["codigo"]
            ws[f"{col_ini}{fila_desc}"].fill = fill_item
            ws[f"{col_ini}{fila_desc}"].font = font_item
            ws[f"{col_ini}{fila_desc}"].alignment = Alignment(horizontal="center", vertical="center")

            ws[f"{col_desc_ini}{fila_desc}"] = cuadro["descripcion"]
            ws[f"{col_desc_ini}{fila_desc}"].fill = fill_item
            ws[f"{col_desc_ini}{fila_desc}"].font = font_item
            ws[f"{col_desc_ini}{fila_desc}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.merge_cells(f"{col_desc_ini}{fila_desc}:{col_fin}{fila_desc}")

            imgs_pil = []
            for arch in cuadro["archivos"]:
                raw_bytes = buscar_bytes_imagen(arch, imagenes_dict)
                if raw_bytes:
                    im = ImageOps.exif_transpose(Image.open(io.BytesIO(raw_bytes))).convert("RGB")
                    imgs_pil.append(im)

            if imgs_pil:
                if len(imgs_pil) == 2:
                    h_target = 600
                    r1 = imgs_pil[0].resize((int(imgs_pil[0].width * h_target / imgs_pil[0].height), h_target))
                    r2 = imgs_pil[1].resize((int(imgs_pil[1].width * h_target / imgs_pil[1].height), h_target))
                    final_im = Image.new("RGB", (r1.width + r2.width + 16, h_target), (255, 255, 255))
                    final_im.paste(r1, (0, 0))
                    final_im.paste(r2, (r1.width + 16, 0))
                else:
                    final_im = imgs_pil[0]

                insertar_imagen_centrada(ws, final_im, col_ini, col_fin, fila_actual, fila_actual + 1, margen_px=24)

        if len(par) == 1:
            ws.merge_cells(f"G{fila_actual}:L{fila_actual+2}")

        for r in range(fila_actual, fila_actual + 3):
            for c in range(1, 13):
                ws.cell(row=r, column=c).border = border_all

        altura_acumulada_hoja += ALTURA_BLOQUE_FOTOS_PT
        fila_actual += 3

    if altura_acumulada_hoja + ALTURA_FIRMAS_PT > ALTURA_MAX_PAGINA_PT:
        ws.row_breaks.append(Break(id=fila_actual - 1))

    ws.row_dimensions[fila_actual].height = 10
    fila_actual += 1

    ws.row_dimensions[fila_actual].height = 22
    ws[f"A{fila_actual}"] = f"ELABORADO POR (CONTRATISTA - {ws['C9'].value})"
    ws[f"G{fila_actual}"] = "CONFORMIDAD / SUPERVISIÓN"
    ws[f"A{fila_actual}"].font = font_item
    ws[f"G{fila_actual}"].font = font_item
    ws[f"A{fila_actual}"].fill = fill_item
    ws[f"G{fila_actual}"].fill = fill_item
    ws[f"A{fila_actual}"].alignment = Alignment(horizontal="center", vertical="center")
    ws[f"G{fila_actual}"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(f"A{fila_actual}:F{fila_actual}")
    ws.merge_cells(f"G{fila_actual}:L{fila_actual}")

    ws.row_dimensions[fila_actual + 1].height = 50
    ws[f"A{fila_actual+1}"] = f"_________________________________________\n{ws['H10'].value}\n{ws['C9'].value}"
    ws[f"G{fila_actual+1}"] = "_________________________________________\nSUPERVISOR / CLIENTE\nFIRMA Y SELLO"
    ws[f"A{fila_actual+1}"].font = font_firma
    ws[f"G{fila_actual+1}"].font = font_firma
    ws[f"A{fila_actual+1}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws[f"G{fila_actual+1}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.merge_cells(f"A{fila_actual+1}:F{fila_actual+1}")
    ws.merge_cells(f"G{fila_actual+1}:L{fila_actual+1}")

    for r in [fila_actual, fila_actual + 1]:
        for c in range(1, 13):
            ws.cell(row=r, column=c).border = border_all

    ws.print_area = f"A1:L{fila_actual + 1}"
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.30
    ws.page_margins.bottom = 0.30
    ws.page_margins.header = 0.15
    ws.page_margins.footer = 0.15
    ws.print_options.horizontalCentered = True

    excel_out = io.BytesIO()
    wb.save(excel_out)
    return excel_out.getvalue()

def convertir_excel_a_pdf(excel_bytes: bytes) -> bytes | None:
    with tempfile.TemporaryDirectory() as tmpdir:
        xlsx_path = os.path.join(tmpdir, "informe.xlsx")
        pdf_path = os.path.join(tmpdir, "informe.pdf")
        with open(xlsx_path, "wb") as f:
            f.write(excel_bytes)
        try:
            subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", tmpdir, xlsx_path],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE
            )
            if os.path.exists(pdf_path):
                with open(pdf_path, "rb") as f:
                    return f.read()
        except Exception as e:
            st.error(f"No se pudo convertir a PDF en este servidor: {e}")
    return None

zip_file = st.file_uploader("📂 Sube el archivo .ZIP de la intervención (seleccionará entre 14 y 50 fotos puntuales)", type=["zip"])

if zip_file and st.button("🚀 Analizar .ZIP y Seleccionar Fotos Puntuales"):
    with st.spinner("Extrayendo metadatos, leyendo Timestamp Camera y seleccionando las evidencias puntuales..."):
        zip_bytes = zip_file.read()
        imagenes_dict = {}
        textos_internos = []
        
        prompt_parts = [
            f"Actúa como ingeniero especialista en telecomunicaciones. Nombre del archivo ZIP: '{zip_file.name}'. "
            "Actividad: SUMINISTRO E INSTALACIÓN DE ATERRAMIENTO (CABLE DE BAJADA, ATERRAMIENTOS, BARRAS). "
            "1) DETECTA AUTOMÁTICAMENTE desde el nombre del ZIP, notas internas, EXIF y marcas de Timestamp Camera: "
            "Nombre del Sitio, Código Siterra, Dirección y Coordenadas, Distrito, Provincia, Departamento, Tipo de Torre, Altura, Tipo de Sitio, Ticket, "
            "Fecha Inicio (foto más antigua), Fecha Término (foto más reciente), Horas y Días. Si algún dato no aparece, pon '[COMPLETAR]'. "
            "2) SELECCIÓN PUNTUAL DE FOTOS (MÍNIMO 14 Y MÁXIMO 50 FOTOS SI EL TRABAJO LO AMERITA): "
            "Evalúa la complejidad y frentes de trabajo del ZIP. Si el archivo tiene 14 o más fotos, DEBES devolver OBLIGATORIAMENTE como mínimo 14 fotos con incluir=True y hasta un máximo de 50 fotos si hay múltiples frentes (varios pozos, barras, bajadas, soldaduras, mediciones). "
            "Descarta solo fotos borrosas, oscuras o idénticas. "
            "Clasifícalas estrictamente en los 7 bloques: 1=Panorámica del Site, 2=Site General, 3=Equipos, 4=Antes, 5=Proceso de Instalación, "
            "6=Después (Aterramientos y Barras Instaladas), 7=Finales Panorámicas. "
            "Usa exactamente la ruta/nombre del archivo indicado en 'Archivo: ...'. "
            "Marca 'combinar_con_siguiente=True' cuando 2 fotos consecutivas complementen la misma partida o detalle técnico (ej. detalle de unión + vista general de barra/aterramiento) para colocarlas juntas en un mismo cuadro. "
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
                    img.convert("RGB").save(buf, format="JPEG", quality=45)
                    
                    prompt_parts.append(f"Archivo: {name} | Metadatos EXIF: {exif_str}")
                    prompt_parts.append(types.Part.from_bytes(data=buf.getvalue(), mime_type="image/jpeg"))

        if textos_internos:
            prompt_parts.append("Archivos de texto en el ZIP:\n" + "\n".join(textos_internos))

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

        fotos_ia = resultado.get("fotos", [])
        archivos_en_lista = {os.path.basename(f["archivo"]).lower() for f in fotos_ia}
        
        for ruta_zip in sorted(imagenes_dict.keys()):
            if os.path.basename(ruta_zip).lower() not in archivos_en_lista:
                fotos_ia.append({
                    "incluir": False,
                    "archivo": ruta_zip,
                    "bloque": 5,
                    "codigo": "5.99",
                    "descripcion": "EVIDENCIA ADICIONAL DE INSTALACIÓN DE ATERRAMIENTO",
                    "combinar_con_siguiente": False
                })

        incluidas = [f for f in fotos_ia if f.get("incluir", True)]
        if len(incluidas) < 14 and len(fotos_ia) >= 14:
            for f in fotos_ia:
                if not f.get("incluir", True):
                    f["incluir"] = True
                    if len([x for x in fotos_ia if x.get("incluir", True)]) >= 14:
                        break
        elif len(incluidas) > 50:
            contador = 0
            for f in fotos_ia:
                if f.get("incluir", True):
                    contador += 1
                    if contador > 50:
                        f["incluir"] = False

        fotos_ia.sort(key=lambda x: int(x.get("bloque", 5)))
        resultado["fotos"] = fotos_ia
        st.session_state["resultado"] = resultado

if "resultado" in st.session_state:
    res = st.session_state["resultado"]
    ds = res["datos_sitio"]
    
    st.success("✅ Datos extraídos y fotografías puntuales seleccionadas. Ajusta cualquier detalle si deseas:")
    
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

    st.subheader("🖼️ Sección VI: Fotos Puntuales (Mínimo 14 - Máximo 50)")
    total_disponibles = len(res["fotos"])
    
    if total_disponibles > 14:
        max_permitido = min(50, total_disponibles)
        max_fotos = st.slider(
            "Cantidad máxima de fotos puntuales a incluir en el informe:",
            min_value=14,
            max_value=max_permitido,
            value=max_permitido
        )
    else:
        max_fotos = total_disponibles
        st.info(f"ℹ️ El archivo contiene {total_disponibles} fotografía(s) disponible(s).")

    fotos_para_tabla = []
    activas = 0
    for f in res["fotos"]:
        item = dict(f)
        if item.get("incluir", True):
            if activas < max_fotos:
                activas += 1
            else:
                item["incluir"] = False
        fotos_para_tabla.append(item)

    fotos_editadas = st.data_editor(
        fotos_para_tabla,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "incluir": st.column_config.CheckboxColumn("Incluir", default=True),
            "bloque": st.column_config.NumberColumn("Bloque (1-7)", min_value=1, max_value=7, step=1),
            "codigo": st.column_config.TextColumn("Ítem"),
            "descripcion": st.column_config.TextColumn("Actividad / Partida (Abajo de la foto)"),
            "combinar_con_siguiente": st.column_config.CheckboxColumn("Juntar 2 fotos en cuadro", default=False),
            "archivo": st.column_config.TextColumn("Archivo en ZIP")
        }
    )

    total_marcadas = sum(1 for f in fotos_editadas if f.get("incluir", True))
    st.caption(f"📸 Total de fotos seleccionadas para insertar en el informe: **{total_marcadas}**")

    col_btn1, col_btn2 = st.columns(2)
    nombre_base = f"F20_{siterra}_{sitio.replace(' ', '_')}"

    with col_btn1:
        if st.button("📥 Generar Excel F20 Final", use_container_width=True):
            excel_bytes = construir_excel_bytes(
                sitio, siterra, ticket, direccion, distrito, provincia, departamento,
                t_torre, altura, t_sitio, f_inicio, f_termino, dias, h_apertura, h_cierre,
                v1_edit, v2_edit, fotos_editadas, st.session_state["imagenes_dict"]
            )
            st.download_button(
                label=f"⬇️ Descargar {nombre_base}.xlsx",
                data=excel_bytes,
                file_name=f"{nombre_base}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

    with col_btn2:
        if st.button("📄 Generar PDF Cuadrado (Sin Cortes)", use_container_width=True):
            with st.spinner("Generando PDF cuadrado y paginado sin cortes..."):
                excel_bytes = construir_excel_bytes(
                    sitio, siterra, ticket, direccion, distrito, provincia, departamento,
                    t_torre, altura, t_sitio, f_inicio, f_termino, dias, h_apertura, h_cierre,
                    v1_edit, v2_edit, fotos_editadas, st.session_state["imagenes_dict"]
                )
                pdf_bytes = convertir_excel_a_pdf(excel_bytes)
                if pdf_bytes:
                    st.download_button(
                        label=f"⬇️ Descargar {nombre_base}.pdf",
                        data=pdf_bytes,
                        file_name=f"{nombre_base}.pdf",
                        mime="application/pdf",
                        use_container_width=True
                    )
