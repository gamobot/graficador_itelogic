import zipfile
import csv
import io
import os
import time
import shutil
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.axis import TextAxis
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.legend import Legend
import math
import streamlit as st

# =========================
# CONFIGURACIÓN DE PÁGINA
# =========================
st.set_page_config(
    page_title="Graficador Huawei UPS — ITELOGIC",
    page_icon="iso_cyan.png",
    layout="centered"
)

# =========================
# CSS PERSONALIZADO
# =========================
st.markdown("""
<style>
    /* Fondo general */
    .stApp {
        background-color: #0D0D0D;
    }

    /* Contenedor principal */
    .block-container {
        max-width: 780px;
        padding-top: 2rem;
        padding-bottom: 3rem;
    }

    /* Títulos */
    h1, h2, h3 {
        color: #29ABE2 !important;
    }

    /* Divider */
    hr {
        border-color: #29ABE2 !important;
        opacity: 0.3;
    }

    /* Botón primario */
    .stButton > button[kind="primary"],
    .stDownloadButton > button[kind="primary"] {
        background-color: #29ABE2 !important;
        color: #0D0D0D !important;
        font-weight: 600;
        border: none;
        border-radius: 8px;
    }
    .stButton > button[kind="primary"]:hover,
    .stDownloadButton > button[kind="primary"]:hover {
        background-color: #1A8FBF !important;
    }

    /* File uploader */
    .stFileUploader {
        border: 1.5px dashed #29ABE2;
        border-radius: 10px;
        padding: 0.5rem;
    }

    /* Info y success */
    .stAlert {
        border-radius: 8px;
    }

    /* Input numérico */
    .stNumberInput input {
        border-color: #29ABE2 !important;
    }

    /* Text input */
    .stTextInput input {
        border-color: #29ABE2 !important;
    }

    /* Caption */
    .stCaption {
        color: #888888 !important;
    }

    /* Footer oculto */
    footer { visibility: hidden; }
</style>
""", unsafe_allow_html=True)

# =========================
# HEADER
# =========================
col_logo, col_title = st.columns([1, 4])
with col_logo:
    st.image("iso_cyan.png", width=80)
with col_title:
    st.image("ITELOGIC_1_.png", width=200)

st.markdown("### Graficador Huawei UPS")
st.markdown("Sube tu archivo de datos para generar los gráficos de potencia, voltaje y corriente.")
st.divider()

# =========================
# ACUMULADORES
# =========================
def init_acumuladores():
    return (
        defaultdict(float),  # totals_kva
        defaultdict(float),  # totals_kw
        defaultdict(list),   # volt_input
        defaultdict(list),   # volt_bypass
        defaultdict(list),   # volt_output
        defaultdict(list),   # curr_input
        defaultdict(list),   # curr_bypass
        defaultdict(list),   # curr_output
    )

LOCATIONS_POWER = {'ECM Summary', 'Resumen de ECM'}

def build_dicts(totals_kva, totals_kw, volt_input, volt_bypass, volt_output,
                curr_input, curr_bypass, curr_output):
    MEASUREMENTS = {
        'Sys. ph. A output appearance power': totals_kva,
        'Sys. ph. B output appearance power': totals_kva,
        'Sys. ph. C output appearance power': totals_kva,
        'Sys. ph. A output active power':     totals_kw,
        'Sys. ph. B output active power':     totals_kw,
        'Sys. ph. C output active power':     totals_kw,
        'Potencia aparente de salida de fase del sistema A': totals_kva,
        'Potencia aparente de salida de fase del sistema B': totals_kva,
        'Potencia aparente de salida de fase del sistema C': totals_kva,
        'Potencia activa de salida de fase del sistema A':   totals_kw,
        'Potencia activa de salida de fase del sistema B':   totals_kw,
        'Potencia activa de salida de fase del sistema C':   totals_kw,
    }
    VOLT_MEASUREMENTS = {
        'Ph. A input volt.':           volt_input,
        'Ph. B input volt.':           volt_input,
        'Ph. C input volt.':           volt_input,
        'Bypass ph. A input volt.':    volt_bypass,
        'Bypass ph. B input volt.':    volt_bypass,
        'Bypass ph. C input volt.':    volt_bypass,
        'Rack ph. A output volt.':     volt_output,
        'Rack ph. B output volt.':     volt_output,
        'Rack ph. C output volt.':     volt_output,
        'Tensión de entrada de fase A':     volt_input,
        'Tensión de entrada de fase B':     volt_input,
        'Tensión de entrada de fase C':     volt_input,
        'Tensión entrada de fase A de BPM': volt_bypass,
        'Tensión entrada de fase B de BPM': volt_bypass,
        'Tensión entrada de fase C de BPM': volt_bypass,
        'Tensión salida fase A del bast':   volt_output,
        'Tensión salida fase B del bast':   volt_output,
        'Tensión salida fase C del bast':   volt_output,
        'Ph. A input curr.':           curr_input,
        'Ph. B input curr.':           curr_input,
        'Ph. C input curr.':           curr_input,
        'Bypass A input curr.':        curr_bypass,
        'Bypass B input curr.':        curr_bypass,
        'Bypass C input curr.':        curr_bypass,
        'Rack ph. A output curr.':     curr_output,
        'Rack ph. B output curr.':     curr_output,
        'Rack ph. C output curr.':     curr_output,
        'Corriente de entrada de fase A':               curr_input,
        'Corriente de entrada de fase B':               curr_input,
        'Corriente de entrada de fase C':               curr_input,
        'Corriente de entrada de fase de derivación A': curr_bypass,
        'Corriente de entrada de fase de derivación B': curr_bypass,
        'Corriente de entrada de fase de derivación C': curr_bypass,
        'Corriente salida fase A del bast':             curr_output,
        'Corriente salida fase B del bast':             curr_output,
        'Corriente salida fase C del bast':             curr_output,
    }
    return MEASUREMENTS, VOLT_MEASUREMENTS


# =========================
# FUNCIONES AUXILIARES
# =========================
def _procesar_lineas(infile, MEASUREMENTS, VOLT_MEASUREMENTS):
    for line in infile:
        line = line.strip()
        if line.startswith('"') and line.endswith('"'):
            line = line[1:-1]
        row = next(csv.reader([line], delimiter=',', quotechar='"'))
        cleaned = [v.strip().replace('\t', '').replace('""', '').strip('"') for v in row]
        try:
            location      = cleaned[0]
            measurement   = cleaned[2]
            timestamp_str = cleaned[4]
            val           = float(cleaned[5])
            if location in LOCATIONS_POWER and measurement in MEASUREMENTS:
                MEASUREMENTS[measurement][timestamp_str] += val
            elif measurement in VOLT_MEASUREMENTS:
                VOLT_MEASUREMENTS[measurement][timestamp_str].append(val)
        except Exception:
            continue


def preparar_archivo(path):
    nombre = os.path.basename(path).lower()
    if nombre == 'perfmg_minute.csv':
        return 'csv_minute', path
    if nombre == 'perfmg_minute.zip':
        return 'zip_minute', path
    if nombre.endswith('.tgz'):
        try:
            with zipfile.ZipFile(path) as test:
                test.namelist()
            return 'tgz', path
        except zipfile.BadZipFile:
            nuevo_path = path.replace('.tgz', '.zip')
            shutil.copy2(path, nuevo_path)
            return 'tgz', nuevo_path
    return 'tgz', path


def apply_layout3(chart):
    manual = ManualLayout(layoutTarget='inner', xMode='edge', yMode='edge',
                          x=0.05, y=0.1, w=0.85, h=0.75)
    chart.plot_area.layout = Layout(manualLayout=manual)
    legend = Legend()
    legend.position = 'b'
    legend.overlay = False
    chart.legend = legend
    chart.plot_visOnly = True


def make_chart(ws, title):
    c = LineChart()
    data = Reference(ws, min_col=2, max_col=ws.max_column, min_row=1, max_row=ws.max_row)
    cats = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)
    c.add_data(data, titles_from_data=True)
    c.set_categories(cats)
    c.varyColors = False
    c.title = title
    apply_layout3(c)
    c.x_axis = TextAxis()
    c.x_axis.delete = False
    c.y_axis.delete = False
    c.height = 15
    c.width = 30
    return c


def procesar(file_bytes, filename, requisite_ups, nominal_kva, status):
    (totals_kva, totals_kw, volt_input, volt_bypass, volt_output,
     curr_input, curr_bypass, curr_output) = init_acumuladores()

    MEASUREMENTS, VOLT_MEASUREMENTS = build_dicts(
        totals_kva, totals_kw, volt_input, volt_bypass, volt_output,
        curr_input, curr_bypass, curr_output
    )

    tmp_path = f'/tmp/{filename}'
    with open(tmp_path, 'wb') as f:
        f.write(file_bytes)

    tipo, zip_path = preparar_archivo(tmp_path)
    status.update(label="Leyendo archivo...", state="running")

    if tipo == 'csv_minute':
        with open(zip_path, newline='', encoding='utf-8-sig') as infile:
            _procesar_lineas(infile, MEASUREMENTS, VOLT_MEASUREMENTS)

    elif tipo == 'zip_minute':
        with zipfile.ZipFile(zip_path) as zf:
            with zf.open('perfmg_minute.csv') as f:
                infile = io.TextIOWrapper(f, newline='', encoding='utf-8-sig')
                _procesar_lineas(infile, MEASUREMENTS, VOLT_MEASUREMENTS)

    else:
        with zipfile.ZipFile(zip_path) as outer_zip:
            try:
                with outer_zip.open('set_para.csv') as f:
                    reader = csv.reader(io.TextIOWrapper(f, encoding='utf-8-sig'))
                    for row in reader:
                        if row and row[0].strip() in ('Requisite UPSs', 'UPSs Requeridas'):
                            requisite_ups = float(row[1].strip())
                        if row and row[0].strip() in ('Requisite modules', 'Módulos Requeridos'):
                            n = float(row[1].strip())
                            nominal_kva = n * 100 * requisite_ups
            except Exception:
                pass

            with outer_zip.open('perfmg_minute.zip') as inner_file:
                inner_bytes = inner_file.read()
                with zipfile.ZipFile(io.BytesIO(inner_bytes)) as inner_zip:
                    with inner_zip.open('perfmg_minute.csv') as f:
                        infile = io.TextIOWrapper(f, newline='', encoding='utf-8-sig')
                        _procesar_lineas(infile, MEASUREMENTS, VOLT_MEASUREMENTS)

    status.update(label="Generando Excel...", state="running")
    timestamps = sorted(totals_kva.keys())
    SQRT3 = math.sqrt(3)

    def avg_sqrt3(d, ts):
        vals = d.get(ts, [])
        if not vals:
            return 0
        return (sum(vals) / len(vals)) * SQRT3

    wb = Workbook()

    ws1 = wb.active
    ws1.title = 'Potencia'
    ws1.append(['Tiempo', 'Potencia Aparente [kVA]', 'Potencia Activa [kW]', 'Potencia Nominal [kVA]'])
    for ts in timestamps:
        ws1.append([ts, totals_kva.get(ts, 0), totals_kw.get(ts, 0), nominal_kva])

    ws2 = wb.create_sheet('Voltaje')
    ws2.append(['Tiempo', 'Tensión Entrada [V]', 'Tensión Bypass [V]', 'Tensión Salida [V]'])
    for ts in timestamps:
        ws2.append([ts, avg_sqrt3(volt_input, ts), avg_sqrt3(volt_bypass, ts), avg_sqrt3(volt_output, ts)])

    ws3 = wb.create_sheet('Corriente')
    ws3.append(['Tiempo', 'Corriente Entrada [A]', 'Corriente Bypass [A]', 'Corriente Salida [A]'])
    for ts in timestamps:
        ws3.append([
            ts,
            avg_sqrt3(curr_input,  ts) * requisite_ups,
            avg_sqrt3(curr_bypass, ts) * requisite_ups,
            avg_sqrt3(curr_output, ts) * requisite_ups,
        ])

    status.update(label="Generando gráficos...", state="running")
    ws1.add_chart(make_chart(ws1, 'Potencia Salida UPS [kVA - kW]'), 'F5')
    ws2.add_chart(make_chart(ws2, 'Tensión UPS [V]'), 'F5')
    chart3 = make_chart(ws3, 'Corriente UPS [A]')
    chart3.y_axis.scaling.min = 0
    ws3.add_chart(chart3, 'F5')

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output, len(timestamps), requisite_ups, nominal_kva


# =========================
# INTERFAZ STREAMLIT
# =========================
uploaded_file = st.file_uploader(
    "📂 Selecciona el archivo de datos",
    type=["tgz", "zip", "csv"],
    help="Formatos aceptados: .tgz, .zip, perfmg_minute.zip, perfmg_minute.csv"
)

if uploaded_file:
    st.success(f"✅ Archivo cargado: **{uploaded_file.name}**")
    st.divider()

    st.subheader("⚙️ Parámetros del sistema")
    st.caption("Si el archivo contiene set_para.csv, estos valores se sobreescribirán automáticamente.")

    col1, col2 = st.columns(2)
    with col1:
        requisite_ups = st.number_input(
            "Cantidad de UPS en sala",
            min_value=1, max_value=2, value=1, step=1
        )
    with col2:
        modulos = st.number_input(
            "Módulos por UPS",
            min_value=1, max_value=16, value=8, step=1
        )

    nominal_kva = modulos * 100 * requisite_ups
    st.info(f"⚡ Potencia nominal calculada: **{nominal_kva} kVA**")
    st.divider()

    st.subheader("💾 Nombre del archivo de salida")
    nombre_archivo = st.text_input(
        "Nombre del archivo",
        value="Graficos_Huawei",
        help="Sin extensión, se agrega .xlsx automáticamente"
    )
    st.divider()

    if st.button("▶️ Generar gráficos", type="primary", use_container_width=True):
        start_time = time.time()
        try:
            with st.status("Procesando archivo...", expanded=True) as status:
                output, n_registros, ups_final, nominal_final = procesar(
                    uploaded_file.read(),
                    uploaded_file.name,
                    requisite_ups,
                    nominal_kva,
                    status
                )
                elapsed = round(time.time() - start_time, 1)
                status.update(label=f"✅ Completado en {elapsed} segundos", state="complete")

            col_a, col_b, col_c = st.columns(3)
            col_a.metric("Registros procesados", n_registros)
            col_b.metric("UPS detectadas", int(ups_final))
            col_c.metric("Potencia nominal", f"{nominal_final} kVA")

            st.divider()
            st.download_button(
                label="📥 Descargar Excel",
                data=output,
                file_name=f"{nombre_archivo}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary"
            )

        except Exception as e:
            st.error(f"❌ Error al procesar el archivo:\n\n{str(e)}")

st.divider()
st.caption("© ITELOGIC — Graficador Huawei UPS")
