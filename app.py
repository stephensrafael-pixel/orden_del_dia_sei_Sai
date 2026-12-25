import streamlit as st
import openpyxl
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.utils import column_index_from_string
from PIL import Image
import io
import os
import subprocess
import shutil
import tempfile
from datetime import datetime

st.set_page_config(
    page_title="ORDEN DEL DÍA – SEI_AEROCIVIL",
    page_icon="🚒",
    layout="wide"
)

# Estilos personalizados: fondo azul oscuro, títulos amarillos, textos blancos, entradas en texto negro
st.markdown("""
    <style>
    .stApp {
        background-color: #0A192F;
        color: #FFFFFF;
    }
    h1, h2, h3, h4, .titulo-amarillo {
        color: #FFD700 !important;
        font-weight: bold;
    }
    label, p, .stMarkdown, .stRadio label, .stCheckbox label, .stExpander summary span {
        color: #FFFFFF !important;
    }
    input, textarea, select {
        color: #000000 !important;
        background-color: #FFFFFF !important;
    }
    div[data-baseweb="select"] > div {
        background-color: #FFFFFF !important;
        color: #000000 !important;
    }
    div[data-baseweb="select"] span {
        color: #000000 !important;
    }
    div[data-baseweb="base-input"] > input,
    div[data-baseweb="base-input"] > textarea {
        color: #000000 !important;
        background-color: #FFFFFF !important;
        -webkit-text-fill-color: #000000 !important;
    }
    .stButton > button {
        background-color: #FFD700;
        color: #0A192F !important;
        font-weight: bold;
        border-radius: 8px;
        border: none;
        padding: 0.5rem 1.2rem;
    }
    .stButton > button:hover {
        background-color: #FFC107;
        color: #000000 !important;
    }
    </style>
""", unsafe_allow_html=True)

COMPANIAS = ["", "ALPHA", "BRAVO", "CHARLIE"]

OFICIALES_SERVICIO = [
    "",
    "VALERY HEREDIO HUDSON H",
    "TONY HENRY DIAZ TERAN",
    "JOHN FREDY RUA OROZCO",
    "JOHN BRYRON GALLEGO RIOS",
    "LEONARD A. FERNANDEZ FORBES",
    "TYRON L. POWELL CASTILLO",
    "Otros"
]

MAQUINISTAS = [
    "",
    "VALERY HEREDIO HUDSON HERNANDEZ",
    "PATRICK GOODFREY STEPHENS PETERSON",
    "ERICK LEONCIO FORBES HOOKER",
    "LUIS DEIVIS CARVAJAL ARRIETA",
    "JOSHUA ALEXANDER MYLES",
    "SALVANDO FRANCISCO LEVER SILVA",
    "REMO CANZIUS SMITH",
    "ERNESTO DONALD KINGSBERRY DOWNS",
    "JASON ELIEZER PEREZ LOPERA",
    "RAFAEL F. STEPHENS JOHNSON",
    "JOHN MARCK GARCIA DE LA OSSA",
    "LEONARD AUGUSTO FERNANDEZ FORBES",
    "Otros"
]

PERSONAL_GUARDIA_Y_TRIP = [
    "",
    "VALERY HEREDIO HUDSON HERNANDEZ",
    "PATRICK GOODFREY STEPHENS PETERSON",
    "ERICK LEONCIO FORBES HOOKER",
    "LUIS DEIVIS CARVAJAL ARRIETA",
    "JOSHUA ALEXANDER MYLES",
    "JOHN FREDY RUA OROZCO",
    "ARLIS HANK WILLIAM WALTER",
    "TONY HENRY DIAZ TERAN",
    "LEONARD AUGUSTO FERNANDEZ FORBES",
    "SALVANDO FRANCISCO LEVER SILVA",
    "ANDRES DAVID CUELLAR TORRES",
    "JORDAN LEE HOOKER HENRY",
    "JAIME LUIS OVIEDO VILLALBA",
    "REMO CANZIUS SMITH",
    "CARLOS ANDRES RIVERA GARCIA",
    "HAROLD ENRIQUE MITCHELL MANUEL",
    "JOHN BRYRON GALLEGO RIOS",
    "ERNESTO DONALD KINGSBERRY DOWNS",
    "JASON ELIEZER PEREZ LOPERA",
    "RAFAEL F. STEPHENS JOHNSON",
    "JOHN MARCK GARCIA DE LA OSSA",
    "JOHN MARK HENRY ACOSTA",
    "TYRON LEMESIO POWELL CASTILLO",
    "MARIA VOLODIA ESPITIA TOVAR",
    "Otros"
]

MAQUINAS = ["", "806", "706", "778", "Otros"]
DIAS = [""] + [f"{d:02d}" for d in range(1, 32)]
MESES = [""] + [f"{m:02d}" for m in range(1, 13)]


def selector_con_otros(label, opciones, key_prefix, default_val=""):
    default_idx = opciones.index(default_val) if default_val in opciones else 0
    seleccion = st.selectbox(label, opciones, index=default_idx, key=f"{key_prefix}_sel")
    if seleccion == "Otros":
        valor_manual = st.text_input(f"Especifique ({label}):", key=f"{key_prefix}_otro")
        return valor_manual.strip()
    return seleccion


def escribir_en_celda_segura(ws, row, col, valor):
    if valor is None or str(valor).strip() == "":
        return
    if isinstance(col, str):
        col = column_index_from_string(col)
    cell = ws.cell(row=row, column=col)
    for merged_range in ws.merged_cells.ranges:
        if cell.coordinate in merged_range:
            ws.cell(row=merged_range.min_row, column=merged_range.min_col, value=valor)
            return
    cell.value = valor


def escribir_coord(ws, coord, valor):
    if valor is None or str(valor).strip() == "":
        return
    cell = ws[coord]
    escribir_en_celda_segura(ws, cell.row, cell.column, valor)


def insertar_firma_en_excel(ws, image_bytes, coord):
    if image_bytes is None:
        return
    pil_img = Image.open(io.BytesIO(image_bytes))
    pil_img.thumbnail((180, 65))
    img_byte_arr = io.BytesIO()
    pil_img.save(img_byte_arr, format="PNG")
    img_byte_arr.seek(0)
    xl_img = OpenpyxlImage(img_byte_arr)
    ws.add_image(xl_img, coord)


def generar_excel(datos, plantilla_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(plantilla_bytes))
    ws = wb.active

    # 1. Información General
    escribir_coord(ws, "I6", datos["aeropuerto"])
    escribir_coord(ws, "I7", datos["orden_no"])
    escribir_coord(ws, "Y7", datos["dia"])
    escribir_coord(ws, "AB7", datos["mes"])
    escribir_coord(ws, "AF7", datos["anio"])

    # 2. Compañías
    escribir_coord(ws, "G9", datos["compania_izq"])
    escribir_coord(ws, "AB9", datos["compania_der"])

    # 3. Horarios
    escribir_coord(ws, "H10", datos["hora_inicio_izq"])
    escribir_coord(ws, "H11", datos["hora_final_izq"])
    escribir_coord(ws, "AC10", datos["hora_inicio_der"])
    escribir_coord(ws, "AC11", datos["hora_final_der"])

    # 4. Oficial de Servicio
    escribir_coord(ws, "L13", datos["oficial_izq"])
    escribir_coord(ws, "AG13", datos["oficial_der"])

    # 5. Servicio de Guardia (5 casillas por lado: 16 a 20)
    celdas_guardia_izq = ["D16", "D17", "D18", "D19", "D20"]
    celdas_guardia_der = ["Y16", "Y17", "Y18", "Y19", "Y20"]
    for coord, nombre in zip(celdas_guardia_izq, datos["guardia_izq"]):
        escribir_coord(ws, coord, nombre)
    for coord, nombre in zip(celdas_guardia_der, datos["guardia_der"]):
        escribir_coord(ws, coord, nombre)

    # 6. Tripulaciones (#1, #2, #3 - Día y Nocturno)
    mapa_trip_izq = [
        {"maq": "J23", "maquinista": "E24", "trips": ["E25", "E26", "E27", "E28"]},
        {"maq": "J30", "maquinista": "E31", "trips": ["E32", "E33", "E34", "E35"]},
        {"maq": "J37", "maquinista": "E38", "trips": ["E39", "E40", "E41", "E42"]},
    ]
    mapa_trip_der = [
        {"maq": "AE23", "maquinista": "Z24", "trips": ["Z25", "Z26", "Z27", "Z28"]},
        {"maq": "AE30", "maquinista": "Z31", "trips": ["Z32", "Z33", "Z34", "Z35"]},
        {"maq": "AE37", "maquinista": "Z38", "trips": ["Z39", "Z40", "Z41", "Z42"]},
    ]

    for bloque, spec in zip(datos["tripulaciones_izq"], mapa_trip_izq):
        escribir_coord(ws, spec["maq"], bloque["maquina"])
        escribir_coord(ws, spec["maquinista"], bloque["maquinista"])
        for coord_t, nombre_t in zip(spec["trips"], bloque["trips"]):
            escribir_coord(ws, coord_t, nombre_t)

    for bloque, spec in zip(datos["tripulaciones_der"], mapa_trip_der):
        escribir_coord(ws, spec["maq"], bloque["maquina"])
        escribir_coord(ws, spec["maquinista"], bloque["maquinista"])
        for coord_t, nombre_t in zip(spec["trips"], bloque["trips"]):
            escribir_coord(ws, coord_t, nombre_t)

    # 7. Servicios Máquina No
    escribir_coord(ws, "I44", datos["serv_maq_izq"])
    escribir_coord(ws, "AD44", datos["serv_maq_der"])

    # 8. Refuerzos (2 casillas por lado)
    escribir_coord(ws, "B47", datos["refuerzos_izq"][0])
    escribir_coord(ws, "B48", datos["refuerzos_izq"][1])
    escribir_coord(ws, "W47", datos["refuerzos_der"][0])
    escribir_coord(ws, "W48", datos["refuerzos_der"][1])

    # 9. Cambio de Turno
    # Día: Sale (B51, B52) | Reemplaza (M51, M52)
    escribir_coord(ws, "B51", datos["cambio_izq"][0]["sale"])
    escribir_coord(ws, "M51", datos["cambio_izq"][0]["entra"])
    escribir_coord(ws, "B52", datos["cambio_izq"][1]["sale"])
    escribir_coord(ws, "M52", datos["cambio_izq"][1]["entra"])

    # Nocturno: Sale (X51, W52) | Reemplaza (AH51, AH52)
    escribir_coord(ws, "X51", datos["cambio_der"][0]["sale"])
    escribir_coord(ws, "AH51", datos["cambio_der"][0]["entra"])
    escribir_coord(ws, "W52", datos["cambio_der"][1]["sale"])
    escribir_coord(ws, "AH52", datos["cambio_der"][1]["entra"])

    # 10. Novedades (B55 y B56)
    escribir_coord(ws, "B55", datos["novedades_1"])
    escribir_coord(ws, "B56", datos["novedades_2"])

    # 11. Firmas Digitales
    insertar_firma_en_excel(ws, datos["firma_oficial_dia"], "F59")
    insertar_firma_en_excel(ws, datos["firma_oficial_tarde"], "F61")
    insertar_firma_en_excel(ws, datos["firma_lider_estacion"], "AA61")

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


def convertir_excel_a_pdf(excel_bytes):
    """Convierte XLSX a PDF si LibreOffice está disponible; si no, devuelve None."""
    ejecutable = shutil.which("libreoffice") or shutil.which("soffice")
    if not ejecutable:
        return None

    with tempfile.TemporaryDirectory() as tmpdir:
        xlsx_path = os.path.join(tmpdir, "orden_del_dia.xlsx")
        pdf_path = os.path.join(tmpdir, "orden_del_dia.pdf")
        with open(xlsx_path, "wb") as archivo:
            archivo.write(excel_bytes)

        try:
            subprocess.run(
                [ejecutable, "--headless", "--convert-to", "pdf",
                 "--outdir", tmpdir, xlsx_path],
                check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                timeout=60,
            )
        except (subprocess.SubprocessError, OSError):
            return None

        if os.path.isfile(pdf_path):
            with open(pdf_path, "rb") as archivo_pdf:
                return archivo_pdf.read()
    return None


def mostrar_imagen_si_existe(rutas_posibles, **kwargs):
    for ruta in rutas_posibles:
        if os.path.exists(ruta):
            st.image(ruta, **kwargs)
            return


# ==========================================
# ENCABEZADO E IMÁGENES INSTITUCIONALES
# ==========================================
col_titulo, col_img_maq, col_img_logo = st.columns([3.5, 1.2, 0.8])

with col_titulo:
    st.title("ORDEN DEL DÍA – SEI_AEROCIVIL")
    st.markdown("Sistema digital para el diligenciamiento del formato **MSER 5.0-12-001** (Servicio de Extinción de Incendios).")

with col_img_maq:
    mostrar_imagen_si_existe(["Maq-Naffco.jpg", "Maq-Naffco.jpeg", "Maq-Naffco.png"], width=210)

with col_img_logo:
    mostrar_imagen_si_existe(["aerologo.jpeg", "aerologo.jpg", "aerologo.png"], width=125)

plantilla_bytes = None
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
nombre_plantilla = os.path.join(BASE_DIR, "FORMATO ORDEN DEL DIA EXCEL-1.xlsx")
if os.path.exists(nombre_plantilla):
    with open(nombre_plantilla, "rb") as f:
        plantilla_bytes = f.read()
else:
    st.warning(f"⚠️ No se encontró `{nombre_plantilla}` en la raíz del repositorio. Súbelo aquí para continuar:")
    archivo_subido = st.file_uploader("Subir plantilla Excel (.xlsx)", type=["xlsx"])
    if archivo_subido:
        plantilla_bytes = archivo_subido.read()

st.divider()

# ==========================================
# INFORMACIÓN GENERAL
# ==========================================
st.subheader("📋 Información General")
c1, c2, c3, c4, c5 = st.columns([3, 2, 1, 1, 1])
with c1:
    aeropuerto = st.text_input("AEROPUERTO:", value="Gustavo Rojas Pinilla")
with c2:
    orden_no = st.text_input("Orden del día No:", value="")
with c3:
    dia = st.selectbox("DÍA:", DIAS, index=0)
with c4:
    mes = st.selectbox("MES:", MESES, index=0)
with c5:
    anio = st.text_input("AÑO:", value=str(datetime.now().year))


# ==========================================
# TURNOS (DÍA, NOCTURNO E IMAGEN LATERAL)
# ==========================================

col_listas_izq, col_listas_der, col_img_lateral = st.columns(
    [5, 5, 2]
)

# Máquinas predeterminadas
maquinas_defecto = ["706", "806", "778"]


# ==========================================
# FUNCIÓN AUXILIAR PARA VALIDAR MÁQUINAS
# ==========================================

def obtener_maquina_predeterminada(valor, opciones):
    opciones = list(opciones)

    if valor in opciones:
        return opciones.index(valor)

    return 0


# ==========================================
# TURNO DÍA
# ==========================================

with col_listas_izq:

    st.subheader("⬅️ Turno Día")

    compania_izq = st.selectbox(
        "Compañía (Día):",
        COMPANIAS,
        key="comp_izq"
    )

    h_col1, h_col2 = st.columns(2)

    with h_col1:
        hora_inicio_izq = st.text_input(
            "Hora de inicio (Día):",
            value="8:00",
            key="hora_inicio_izq"
        )

    with h_col2:
        hora_final_izq = st.text_input(
            "Hora Final (Día):",
            value="16:00",
            key="hora_final_izq"
        )

    oficial_izq = selector_con_otros(
        "Oficial de Servicio (Día):",
        OFICIALES_SERVICIO,
        "of_izq"
    )

    st.markdown("**Servicio de guardia (Día):**")

    guardia_izq = []

    for i in range(1, 6):

        guardia_izq.append(
            selector_con_otros(
                f"Guardia {i} (Día):",
                PERSONAL_GUARDIA_Y_TRIP,
                f"g_izq_{i}"
            )
        )

    st.markdown("---")
    st.markdown("### 🚒 Tripulaciones (Día)")

    tripulaciones_izq = []

    for b in range(1, 4):

        with st.expander(
            f"Tripulación Máquina #{b} (Día)",
            expanded=(b == 1)
        ):

            opciones_maquinas = list(MAQUINAS)

            maq = selector_con_otros(
                f"Máquina No (Bloque {b} Día):",
                opciones_maquinas,
                f"maq_izq_{b}",
                default_val=maquinas_defecto[b - 1]
                if maquinas_defecto[b - 1] in opciones_maquinas
                else None
            )

            maquinista = selector_con_otros(
                f"MAQUINISTA (Bloque {b} Día):",
                MAQUINISTAS,
                f"maquinista_izq_{b}"
            )

            trips = []

            for t in range(1, 5):

                trips.append(
                    selector_con_otros(
                        f"Trip {t} (Bloque {b} Día):",
                        PERSONAL_GUARDIA_Y_TRIP,
                        f"trip_izq_{b}_{t}"
                    )
                )

            tripulaciones_izq.append({
                "maquina": maq,
                "maquinista": maquinista,
                "trips": trips
            })

    st.markdown("---")

    serv_maq_izq = st.text_input(
        "Servicios Máquina No:",
        value="(0800-1200) 706 (1200-1600) 806",
        key="serv_maq_izq"
    )

    st.markdown("**Refuerzos (Día):**")

    ref_izq_1 = st.text_input(
        "Refuerzo 1 (Día):",
        key="ref_izq_1",
        placeholder="Nombre(s) fila 1..."
    )

    ref_izq_2 = st.text_input(
        "Refuerzo 2 (Día):",
        key="ref_izq_2",
        placeholder="Nombre(s) fila 2..."
    )


# ==========================================
# TURNO NOCTURNO
# ==========================================

with col_listas_der:

    st.subheader("➡️ Turno Nocturno")

    compania_der = st.selectbox(
        "Compañía (Nocturno):",
        COMPANIAS,
        key="comp_der"
    )

    h_col3, h_col4 = st.columns(2)

    with h_col3:
        hora_inicio_der = st.text_input(
            "Hora de inicio (Nocturno):",
            value="16:00",
            key="hora_inicio_der"
        )

    with h_col4:
        hora_final_der = st.text_input(
            "Hora Final (Nocturno):",
            value="8:00",
            key="hora_final_der"
        )

    oficial_der = selector_con_otros(
        "Oficial de Servicio (Nocturno):",
        OFICIALES_SERVICIO,
        "of_der"
    )

    st.markdown("**Servicio de guardia (Nocturno):**")

    guardia_der = []

    for i in range(1, 6):

        guardia_der.append(
            selector_con_otros(
                f"Guardia {i} (Nocturno):",
                PERSONAL_GUARDIA_Y_TRIP,
                f"g_der_{i}"
            )
        )

    st.markdown("---")
    st.markdown("### 🚒 Tripulaciones (Nocturno)")

    tripulaciones_der = []

    for b in range(1, 4):

        with st.expander(
            f"Tripulación Máquina #{b} (Nocturno)",
            expanded=(b == 1)
        ):

            opciones_maquinas = list(MAQUINAS)

            maq = selector_con_otros(
                f"Máquina No (Bloque {b} Nocturno):",
                opciones_maquinas,
                f"maq_der_{b}",
                default_val=maquinas_defecto[b - 1]
                if maquinas_defecto[b - 1] in opciones_maquinas
                else None
            )

            maquinista = selector_con_otros(
                f"MAQUINISTA (Bloque {b} Nocturno):",
                MAQUINISTAS,
                f"maquinista_der_{b}"
            )

            trips = []

            for t in range(1, 5):

                trips.append(
                    selector_con_otros(
                        f"Trip {t} (Bloque {b} Nocturno):",
                        PERSONAL_GUARDIA_Y_TRIP,
                        f"trip_der_{b}_{t}"
                    )
                )

            tripulaciones_der.append({
                "maquina": maq,
                "maquinista": maquinista,
                "trips": trips
            })

    st.markdown("---")

    serv_maq_der = st.text_input(
        "Servicios Máquina No:",
        value="(1600-0000) 706 (0000-0800) 806",
        key="serv_maq_der"
    )

    st.markdown("**Refuerzos (Nocturno):**")

    ref_der_1 = st.text_input(
        "Refuerzo 1 (Nocturno):",
        key="ref_der_1",
        placeholder="Nombre(s) fila 1..."
    )

    ref_der_2 = st.text_input(
        "Refuerzo 2 (Nocturno):",
        key="ref_der_2",
        placeholder="Nombre(s) fila 2..."
    )


# ==========================================
# IMAGEN LATERAL
# ==========================================

with col_img_lateral:

    mostrar_imagen_si_existe(
        [
            "thMetapubInt_600X600_65464.jpg",
            "thMetapubInt_600X600_65464.jpeg",
            "thMetapubInt_600X600_65464.png"
        ],
        use_container_width=True
    )

# ==========================================
# CAMBIO DE TURNO
# ==========================================
st.subheader("🔄 CAMBIO DE TURNO (Hasta 3 personas por casilla)")
ct_izq_col, ct_der_col = st.columns(2)

cambio_izq = []
with ct_izq_col:
    st.markdown("**Cambios de Turno - Día**")
    for fila in range(1, 3):
        c_sale, c_entra = st.columns(2)
        with c_sale:
            sale = st.text_area(f"Bombero Aeronáutico {fila} (Sale - Día):", height=85, key=f"ct_izq_sale_{fila}", placeholder="Hasta 3 nombres...")
        with c_entra:
            entra = st.text_area(f"Con Bombero Aeronáutico {fila} (Reemplaza - Día):", height=85, key=f"ct_izq_entra_{fila}", placeholder="Hasta 3 nombres...")
        cambio_izq.append({"sale": sale.strip(), "entra": entra.strip()})

cambio_der = []
with ct_der_col:
    st.markdown("**Cambios de Turno - Nocturno**")
    for fila in range(1, 3):
        c_sale, c_entra = st.columns(2)
        with c_sale:
            sale = st.text_area(f"Bombero Aeronáutico {fila} (Sale - Nocturno):", height=85, key=f"ct_der_sale_{fila}", placeholder="Hasta 3 nombres...")
        with c_entra:
            entra = st.text_area(f"Con Bombero Aeronáutico {fila} (Reemplaza - Nocturno):", height=85, key=f"ct_der_entra_{fila}", placeholder="Hasta 3 nombres...")
        cambio_der.append({"sale": sale.strip(), "entra": entra.strip()})

# ==========================================
# NOVEDADES
# ==========================================
st.subheader("📝 Novedades")
novedades_1 = st.text_area("Novedades - Línea 1:", height=80, placeholder="Registre aquí las novedades (Fila 1)...")
novedades_2 = st.text_area("Novedades - Línea 2 (Opcional):", height=80, placeholder="Continuación de novedades (Fila 2)...")

# ==========================================
# FIRMAS DIGITALES
# ==========================================
st.subheader("✍️ Firmas Digitales")

if "mostrar_firma_dia" not in st.session_state:
    st.session_state.mostrar_firma_dia = False
if "mostrar_firma_tarde" not in st.session_state:
    st.session_state.mostrar_firma_tarde = False
if "mostrar_firma_lider" not in st.session_state:
    st.session_state.mostrar_firma_lider = False

f_col1, f_col2, f_col3 = st.columns(3)
firma_dia_bytes = None
firma_tarde_bytes = None
firma_lider_bytes = None

with f_col1:
    st.markdown("**Elaboró (Día):**")
    if st.button("Oficial de Servicio Dia", key="btn_firma_dia"):
        st.session_state.mostrar_firma_dia = not st.session_state.mostrar_firma_dia
    if st.session_state.mostrar_firma_dia:
        up_dia = st.file_uploader("Adjuntar firma Oficial Día:", type=["png", "jpg", "jpeg"], key="up_dia")
        if up_dia:
            firma_dia_bytes = up_dia.read()
            st.image(firma_dia_bytes, width=180, caption="Firma Oficial Día")

with f_col2:
    st.markdown("**Elaboró (Tarde):**")
    if st.button("Oficial de Servicio Tarde", key="btn_firma_tarde"):
        st.session_state.mostrar_firma_tarde = not st.session_state.mostrar_firma_tarde
    if st.session_state.mostrar_firma_tarde:
        up_tarde = st.file_uploader("Adjuntar firma Oficial Tarde:", type=["png", "jpg", "jpeg"], key="up_tarde")
        if up_tarde:
            firma_tarde_bytes = up_tarde.read()
            st.image(firma_tarde_bytes, width=180, caption="Firma Oficial Tarde")

with f_col3:
    st.markdown("**VoBo:**")
    if st.button("Líder de Estación", key="btn_firma_lider"):
        st.session_state.mostrar_firma_lider = not st.session_state.mostrar_firma_lider
    if st.session_state.mostrar_firma_lider:
        up_lider = st.file_uploader("Adjuntar firma Líder de Estación:", type=["png", "jpg", "jpeg"], key="up_lider")
        if up_lider:
            firma_lider_bytes = up_lider.read()
            st.image(firma_lider_bytes, width=180, caption="Firma Líder de Estación")

st.divider()

# ==========================================
# BOTÓN GENERAR Y DESCARGA
# ==========================================
if "xlsx_generado" not in st.session_state:
    st.session_state.xlsx_generado = None
if "pdf_generado" not in st.session_state:
    st.session_state.pdf_generado = None

if st.button("generar xlsx", type="primary"):
    if plantilla_bytes is None:
        st.error("❌ Debes cargar primero la plantilla Excel `FORMATO ORDEN DEL DIA EXCEL-1.xlsx`.")
    else:
        datos_recolectados = {
            "aeropuerto": aeropuerto,
            "orden_no": orden_no,
            "dia": dia,
            "mes": mes,
            "anio": anio,
            "compania_izq": compania_izq,
            "compania_der": compania_der,
            "hora_inicio_izq": hora_inicio_izq,
            "hora_final_izq": hora_final_izq,
            "hora_inicio_der": hora_inicio_der,
            "hora_final_der": hora_final_der,
            "oficial_izq": oficial_izq,
            "oficial_der": oficial_der,
            "guardia_izq": guardia_izq,
            "guardia_der": guardia_der,
            "tripulaciones_izq": tripulaciones_izq,
            "tripulaciones_der": tripulaciones_der,
            "serv_maq_izq": serv_maq_izq,
            "serv_maq_der": serv_maq_der,
            "refuerzos_izq": [ref_izq_1.strip(), ref_izq_2.strip()],
            "refuerzos_der": [ref_der_1.strip(), ref_der_2.strip()],
            "cambio_izq": cambio_izq,
            "cambio_der": cambio_der,
            "novedades_1": novedades_1.strip(),
            "novedades_2": novedades_2.strip(),
            "firma_oficial_dia": firma_dia_bytes,
            "firma_oficial_tarde": firma_tarde_bytes,
            "firma_lider_estacion": firma_lider_bytes
        }
        try:
            with st.spinner("Generando documento con los datos diligenciados..."):
                st.session_state.xlsx_generado = generar_excel(
                    datos_recolectados, plantilla_bytes
                )
                st.session_state.pdf_generado = convertir_excel_a_pdf(
                    st.session_state.xlsx_generado
                )
            st.success("✅ ¡Archivo generado con éxito! Ya puedes descargarlo abajo.")
            if st.session_state.pdf_generado is None:
                st.info(
                    "El Excel está listo. La conversión a PDF requiere que "
                    "LibreOffice esté instalado en el servidor."
                )
        except Exception as error:
            st.session_state.xlsx_generado = None
            st.session_state.pdf_generado = None
            st.error(f"No se pudo generar el documento: {error}")

if st.session_state.xlsx_generado is not None:
    st.markdown("### 📥 Opciones de Descarga")
    formato_descarga = st.radio(
        "Seleccione el formato de descarga:",
        ["XLSX (Excel)", "PDF"],
        horizontal=True
    )
    nombre_base = f"ORDEN_DEL_DIA_SEI_AEROCIVIL_{dia or 'DD'}_{mes or 'MM'}_{anio or 'AAAA'}"

    if formato_descarga == "XLSX (Excel)":
        st.download_button(
            label="⬇️ Descargar archivo en XLSX",
            data=st.session_state.xlsx_generado,
            file_name=f"{nombre_base}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        if st.session_state.pdf_generado is not None:
            st.download_button(
                label="⬇️ Descargar archivo en PDF",
                data=st.session_state.pdf_generado,
                file_name=f"{nombre_base}.pdf",
                mime="application/pdf"
            )
        else:
            st.warning("⚠️ Para descargar en PDF asegúrate de tener LibreOffice instalado en el servidor (incluido automáticamente en Streamlit Cloud mediante `packages.txt`). Mientras tanto puedes descargar el archivo en XLSX.")

