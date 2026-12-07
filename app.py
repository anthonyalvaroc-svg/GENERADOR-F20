import streamlit as st
import zipfile, io, json, os, subprocess, tempfile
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
st.title("⚡ Automatización F20: Detección Automática desde .ZIP")

api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
client = genai.Client(api_key=api_key) if api_key else genai.Client()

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
    base_buscado = os.path.basename(nombre_buscado).strip().lower()
    for ruta_zip, raw_bytes in imagenes_dict.items():
        if os.path.basename(ruta_zip).strip().lower() == base_buscado:
            return raw_bytes
    for ruta_zip, raw_bytes in imagenes_dict.items():
        if base_buscado in ruta_zip.lower():
            return raw_bytes
    return None

def conservar_solo_logos_superiores(ws, fila_limite: int = 4):
    """Conserva las imagenes ubicadas arriba de fila_limite (ej. logo ATP) y elimina fotos de bloques antiguos."""
    imagenes_filtradas = []
    for img in getattr(ws, "_images", []):
        fila_anchor = None
        anchor = getattr(img, "anchor", None)
        if hasattr(anchor, "_from") and hasattr(anchor._from, "row"):
            fila_anchor = anchor._from.row + 1
        elif isinstance(anchor, str):
            digits = "".join(ch for ch in anchor if ch.isdigit())
            if digits:
                fila_anchor = int(digits)
        if fila_anchor is not None and fila_anchor < fila_limite:
            imagenes_filtradas.append(img)
    ws._images = imagenes_filtradas

def ancho_columnas_px(ws, cols: list[str]) -> int:
    total_px = 0
    for c in cols:
        w = ws.column_dimensions[c].width
        if w is None:
            w = 10.0
        total_px += int(w * 7.2)
    return max(total_px, 280)

def insertar_imagen_centrada(ws, pil_img: Image.Image, col_ini_idx: int, row_ini_idx: int, box_w_px: int, box_h_px: int, margen_px: int = 24):
    max_w = max(80, box_w_px - (margen_px * 2))
    max_h = max(80, box_h_px - (margen_px * 2))
    img_copy = pil_img.copy()
    img_copy.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
    w_final, h_final = img_copy.size

    offset_x_px = max(margen_px, (box_w_px - w_final) // 2)
    offset_y_px = max(margen_px, (box_h_px - h_final) // 2)

    img_buf = io.BytesIO()
    img_copy.save(img_buf, format="JPEG", quality=88)
    xl_img = XLImage(img_buf)

    marker = AnchorMarker(
        col=col_ini_idx,
        colOff=pixels_to_EMU(offset_x_px),
        row=row_ini_idx,
        rowOff=pixels_to_EMU(offset_y_px)
    )
    size = XDRPositiveSize2D(cx=pixels_to_EMU(w_final), cy=pixels_to_EMU(h_final))
    xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
    ws.add_image(xl_img)

def construir_excel_bytes(
    sitio, siterra, ticket, direccion, distrito, provincia, departamento,
    t_torre, altura, t_sitio, f_inicio, f_termino, dias, h_apertura, h_cierre,
    v1_edit, v2_edit, fotos_editadas, imagenes_dict
) -> bytes:
    wb = openpyxl.load_workbook("plantilla_f20.xlsx")
    ws = wb.active
    conservar_solo_logos_superiores(ws, fila_limite=4)
    ws.title = f"F20 - {sitio}"[:31]

    # Configurar impresion / PDF cuadrado sin espacios vacios laterales
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.30
    ws.page_margins.bottom = 0.30
    ws.page_margins.header = 0.15
    ws.page_margins.footer = 0.15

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

    fotos_activas = [f for f in fotos_editadas if f.get("incluir", True)]

    cuadros = []
    i = 0
    while i < len(fotos_activas):
        actual = fotos_activas[i]
        if actual.get("combinar_con_siguiente") and i + 1 < len(fotos_activas):
            siguiente = fotos_activas[i + 1]
            cuadros.append({
                "bloque": actual.get("bloque", 1),
                "descripcion": str(actual.get("descripcion", "")).upper(),
                "archivos": [actual["archivo"], siguiente["archivo"]]
            })
            i += 2
        else:
            cuadros.append({
                "bloque": actual.get("bloque", 1),
                "descripcion": str(actual.get("descripcion", "")).upper(),
                "archivos": [actual["archivo"]]
            })
            i += 1

    conteo_bloque = {}
    for c in cuadros:
        b = int(c["bloque"])
        conteo_bloque[b] = conteo_bloque.get(b, 0) + 1
        c["codigo"] = f"{b}.{conteo_bloque[b]:02d}"

    for merge in list(ws.merged_cells.ranges):
        if merge.min_row >= 27:
            ws.unmerge_cells(str(merge))
    if ws.max_row >= 27:
        ws.delete_rows(27, ws.max_row - 26)

    # Inicializar RowBreak limpio para evitar AttributeError en openpyxl
    ws.row_breaks = RowBreak()

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_item = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    font_item = Font(name="Calibri", size=8.5, bold=True)

    box_w_izq = ancho_columnas_px(ws, ["A", "B", "C", "D", "E", "F"])
    box_w_der = ancho_columnas_px(ws, ["G", "H", "I", "J", "K", "L"])
    alto_fila_img_pt = 120
    alto_fila_desc_pt = 26
    box_h_px = int((alto_fila_img_pt * 2) * 1.333)

    # Control de saltos de pagina para no cortar bloques de fotos ni cuadros de actividad
    altura_superior_pt = sum((ws.row_dimensions[r].height or 16) for r in range(1, 27))
    alto_pagina_util_pt = 770.0
    alto_acumulado_pt = altura_superior_pt
    alto_bloque_fotos_pt = (alto_fila_img_pt * 2) + alto_fila_desc_pt

    fila_actual = 27
    for idx in range(0, len(cuadros), 2):
        # Si el bloque de 3 filas no cabe completo en la hoja actual, insertar salto antes
        if alto_acumulado_pt + alto_bloque_fotos_pt > alto_pagina_util_pt and fila_actual > 27:
            ws.row_breaks.append(Break(id=fila_actual - 1))
            alto_acumulado_pt = 0.0

        par = cuadros[idx:idx+2]
        ws.row_dimensions[fila_actual].height = alto_fila_img_pt
        ws.row_dimensions[fila_actual + 1].height = alto_fila_img_pt
        ws.row_dimensions[fila_actual + 2].height = alto_fila_desc_pt

        for lado, cuadro in enumerate(par):
            col_item = "A" if lado == 0 else "G"
            col_item_idx = 0 if lado == 0 else 6
            col_desc_ini = "B" if lado == 0 else "H"
            col_desc_fin = "F" if lado == 0 else "L"
            col_img_fin = "F" if lado == 0 else "L"
            box_w_actual = box_w_izq if lado == 0 else box_w_der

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
                raw_img = buscar_bytes_imagen(arch, imagenes_dict)
                if raw_img:
                    im = ImageOps.exif_transpose(Image.open(io.BytesIO(raw_img))).convert("RGB")
                    imgs_pil.append(im)

            if imgs_pil:
                if len(imgs_pil) == 2:
                    h_target = 600
                    r1 = imgs_pil[0].resize((int(imgs_pil[0].width * h_target / imgs_pil[0].height), h_target))
                    r2 = imgs_pil[1].resize((int(imgs_pil[1].width * h_target / imgs_pil[1].height), h_target))
                    final_im = Image.new("RGB", (r1.width + r2.width + 18, h_target), (255, 255, 255))
                    final_im.paste(r1, (0, 0))
                    final_im.paste(r2, (r1.width + 18, 0))
                else:
                    final_im = imgs_pil[0]

                insertar_imagen_centrada(
                    ws=ws,
                    pil_img=final_im,
                    col_ini_idx=col_item_idx,
                    row_ini_idx=fila_actual - 1,
                    box_w_px=box_w_actual,
                    box_h_px=box_h_px,
                    margen_px=24
                )

        if len(par) == 1:
            ws.merge_cells(f"G{fila_actual}:L{fila_actual+2}")

        for r in range(fila_actual, fila_actual + 3):
            for c in range(1, 13):
                ws.cell(row=r, column=c).border = border_all

        fila_actual += 3
        alto_acumulado_pt += alto_bloque_fotos_pt

    # Verificar que el bloque de firmas tampoco quede partido entre dos hojas
    alto_firmas_pt = 92.0
    if alto_acumulado_pt + alto_firmas_pt > alto_pagina_util_pt:
        ws.row_breaks.append(Break(id=fila_actual - 1))

    ws.row_dimensions[fila_actual].height = 12
    fila_actual += 1
    ws.row_dimensions[fila_actual].height = 22
    ws[f"A{fila_actual}"] = f"ELABORADO POR (CONTRATISTA - {ws['C9'].value})"
    ws[f"G{fila_actual}"] = "CONFORMIDAD / SUPERVISIÓN"
    ws[f"A{fila_actual}"].font = font_item
    ws[f"G{fila_actual}"].font = font_item
    ws[f"A{fila_actual}"].alignment = Alignment(horizontal="center", vertical="center")
    ws[f"G{fila_actual}"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(f"A{fila_actual}:F{fila_actual}")
    ws.merge_cells(f"G{fila_actual}:L{fila_actual}")

    ws.row_dimensions[fila_actual + 1].height = 52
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
    return excel_out.getvalue()

def convertir_excel_a_pdf(excel_bytes: bytes) -> bytes:
    with tempfile.TemporaryDirectory() as tmpdir:
        xlsx_path = os.path.join(tmpdir, "informe.xlsx")
        pdf_path = os.path.join(tmpdir, "informe.pdf")
        with open(xlsx_path, "wb") as f:
            f.write(excel_bytes)
        subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", tmpdir, xlsx_path],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE
        )
        with open(pdf_path, "rb") as f:
            return f.read()

zip_file = st.file_uploader("📂 Sube el archivo .ZIP de la intervención (detectará sitio, fechas, dirección y fotos)", type=["zip"])

if zip_file and st.button("🚀 Analizar .ZIP y Autocompletar Todo"):
    with st.spinner("Extrayendo metadatos, leyendo Timestamp Camera y seleccionando entre 14 y 50 fotos puntuales..."):
        zip_bytes = zip_file.read()
        imagenes_dict = {}
        textos_internos = []
        nombres_validos = []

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
                    nombres_validos.append(name)

        prompt_parts = [
            f"Actúa como ingeniero de telecomunicaciones. Nombre del archivo ZIP subido: '{zip_file.name}'. "
            "Actividad: SUMINISTRO E INSTALACIÓN DE ATERRAMIENTO (CABLE DE BAJADA, ATERRAMIENTOS, BARRAS). "
            "1) DETECTA AUTOMÁTICAMENTE desde el nombre del ZIP, notas internas, metadatos EXIF y marcas de agua de Timestamp Camera: "
            "Nombre del Sitio, Código Siterra, Dirección y Coordenadas, Distrito, Provincia, Departamento, Tipo de Torre, Altura, Tipo de Sitio, Ticket, "
            "Fecha Inicio, Fecha Término, Horas y Días de ejecución. Si algún dato no aparece, pon '[COMPLETAR]'. "
            "2) SELECCIÓN PUNTUAL OBLIGATORIA (MÍNIMO 14 FOTOS, MÁXIMO 50 FOTOS): "
            f"El ZIP contiene {len(nombres_validos)} fotos válidas. Debes incluir OBLIGATORIAMENTE entre 14 y 50 fotografías puntuales en la lista 'fotos' "
            "(si hay menos de 14 en el ZIP, incluye todas). Descarta solo fotos borrosas o duplicadas idénticas. "
            "Clasifícalas en los 7 bloques: 1=Panorámica Site, 2=Site General, 3=Equipos, 4=Antes, 5=Proceso Instalación, "
            "6=Después (Aterramientos y Barras), 7=Finales Panorámicas. "
            "3) COMBINAR 2 FOTOS: Usa 'combinar_con_siguiente=True' cuando dos fotos complementan la misma partida o detalle técnico. "
            "4) Usa el nombre exacto del archivo en 'archivo' y redacta V1, V2 y descripciones en MAYÚSCULAS."
        ]

        for name in nombres_validos:
            pil_img = Image.open(io.BytesIO(imagenes_dict[name]))
            exif_str = extraer_exif_basico(pil_img)
            img = ImageOps.exif_transpose(pil_img)
            img.thumbnail((340, 340))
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

        # Garantizar minimo 14 fotos (y maximo 50) si el ZIP tiene suficientes imagenes
        fotos_ia = resultado.get("fotos", [])
        for f in fotos_ia:
            f["incluir"] = True
            f["descripcion"] = str(f.get("descripcion", "")).upper()

        usados = {os.path.basename(f.get("archivo", "")).lower() for f in fotos_ia}
        if len(fotos_ia) < 14 and len(nombres_validos) > len(fotos_ia):
            for nv in nombres_validos:
                if os.path.basename(nv).lower() not in usados:
                    fotos_ia.append({
                        "incluir": True,
                        "archivo": nv,
                        "bloque": 5,
                        "codigo": "5.00",
                        "descripcion": "EVIDENCIA FOTOGRAFICA DE TRABAJOS DE ATERRAMIENTO EN CAMPO",
                        "combinar_con_siguiente": False
                    })
                    usados.add(os.path.basename(nv).lower())
                if len(fotos_ia) >= min(18, len(nombres_validos)):
                    break

        resultado["fotos"] = fotos_ia[:50]
        st.session_state["resultado"] = resultado

if "resultado" in st.session_state:
    res = st.session_state["resultado"]
    ds = res["datos_sitio"]

    st.success("✅ Datos extraídos automáticamente. Revisa o ajusta los campos antes de generar:")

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

        st.info("ℹ️ **Sección II (Proveedor) y Logo ATP:** Se conservan intactos desde `plantilla_f20.xlsx`.")

    st.subheader("📝 Sección V: Textos Técnicos")
    v1_edit = st.text_area("V1. Antecedentes y Acciones Correctivas", "\n".join(res["v1_lineas"]), height=110)
    v2_edit = st.text_area("V2. Acciones Preventivas Futuras", "\n".join(res["v2_lineas"]), height=95)

    st.subheader("🖼️ Sección VI: Fotos Puntuales (Mínimo 14 - Máximo 50)")
    total_disponibles = len(res["fotos"])
    max_fotos = st.slider(
        "Cantidad máxima de fotos puntuales a incluir en el informe:",
        min_value=min(14, max(1, total_disponibles)),
        max_value=min(50, max(14, total_disponibles)),
        value=min(50, max(14, total_disponibles))
    )
    st.caption("Marca/desmarca 'incluir' o activa 'combinar_con_siguiente' para colocar 2 fotos lado a lado en un mismo cuadro.")
    fotos_editadas = st.data_editor(res["fotos"][:max_fotos], num_rows="dynamic", use_container_width=True)

    col_btn1, col_btn2 = st.columns(2)
    nombre_base = f"F20_{siterra}_{sitio.replace(' ', '_')}"

    with col_btn1:
        if st.button("📥 Generar Excel F20 (.xlsx)", use_container_width=True):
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
        if st.button("📄 Generar PDF Cuadrado sin Cortes (.pdf)", use_container_width=True):
            with st.spinner("Generando PDF ajustado a 1 página de ancho y sin cortes en bloques..."):
                excel_bytes = construir_excel_bytes(
                    sitio, siterra, ticket, direccion, distrito, provincia, departamento,
                    t_torre, altura, t_sitio, f_inicio, f_termino, dias, h_apertura, h_cierre,
                    v1_edit, v2_edit, fotos_editadas, st.session_state["imagenes_dict"]
                )
                try:
                    pdf_bytes = convertir_excel_a_pdf(excel_bytes)
                    st.download_button(
                        label=f"⬇️ Descargar {nombre_base}.pdf",
                        data=pdf_bytes,
                        file_name=f"{nombre_base}.pdf",
                        mime="application/pdf",
                        use_container_width=True
                    )
                except Exception as e:
                    st.error(f"Error al convertir a PDF (asegúrate de tener packages.txt en GitHub): {e}")
