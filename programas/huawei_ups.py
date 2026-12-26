import csv
import io
import math
import zipfile
from collections import defaultdict
 
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.axis import TextAxis
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.legend import Legend
 
# =========================
# 1. MEDICIONES
# =========================
LOCATIONS_POWER = {'ECM Summary', 'Resumen de ECM'}
PHASES = "ABC"
POWER, VOLT, CURR = {}, {}, {}
 
for p in PHASES:
    POWER[f'Sys. ph. {p} output appearance power'] = 'kva'
    POWER[f'Sys. ph. {p} output active power'] = 'kw'
    POWER[f'Potencia aparente de salida de fase del sistema {p}'] = 'kva'
    POWER[f'Potencia activa de salida de fase del sistema {p}'] = 'kw'
 
    VOLT[f'Ph. {p} input volt.'] = 'input'
    VOLT[f'Bypass ph. {p} input volt.'] = 'bypass'
    VOLT[f'Rack ph. {p} output volt.'] = 'output'
    VOLT[f'Tensión de entrada de fase {p}'] = 'input'
    VOLT[f'Tensión entrada de fase {p} de BPM'] = 'bypass'
    VOLT[f'Tensión salida fase {p} del bast'] = 'output'
 
    CURR[f'Ph. {p} input curr.'] = 'input'
    CURR[f'Bypass {p} input curr.'] = 'bypass'
    CURR[f'Rack ph. {p} output curr.'] = 'output'
    CURR[f'Corriente de entrada de fase {p}'] = 'input'
    CURR[f'Corriente de entrada de fase de derivación {p}'] = 'bypass'
    CURR[f'Corriente salida fase {p} del bast'] = 'output'
 
# Colores de los gráficos en la página
COLORES = {
    "Potencia Aparente [kVA]": "#1E88E5",   # azul
    "Potencia Activa [kW]": "#43A047",      # verde
    "Potencia Nominal [kVA]": "#E53935",    # rojo
    "Tensión Entrada [V]": "#1E88E5",
    "Tensión Bypass [V]": "#FB8C00",        # naranja
    "Tensión Salida [V]": "#43A047",
    "Corriente Entrada [A]": "#1E88E5",
    "Corriente Bypass [A]": "#FB8C00",
    "Corriente Salida [A]": "#43A047",
}
 
SHEETS = {
    "Potencia": "Potencia Salida UPS [kVA - kW]",
    "Voltaje": "Tensión UPS [V]",
    "Corriente": "Corriente UPS [A]",
}
 
 
# =========================
# 2. LECTURA DE ARCHIVOS
# =========================
def procesar_lineas(infile):
    kva, kw = defaultdict(float), defaultdict(float)
    volt = {k: defaultdict(list) for k in ('input', 'bypass', 'output')}
    curr = {k: defaultdict(list) for k in ('input', 'bypass', 'output')}
 
    for line in infile:
        try:
            line = line.strip()
            if line.startswith('"') and line.endswith('"'):
                line = line[1:-1]
            row = next(csv.reader([line], delimiter=',', quotechar='"'))
            cleaned = [v.strip().replace('\t', '').replace('""', '').strip('"') for v in row]
            location, measurement = cleaned[0], cleaned[2]
            ts, val = cleaned[4], float(cleaned[5])
        except Exception:
            continue
 
        if location in LOCATIONS_POWER and measurement in POWER:
            (kva if POWER[measurement] == 'kva' else kw)[ts] += val
        elif measurement in VOLT:
            volt[VOLT[measurement]][ts].append(val)
        elif measurement in CURR:
            curr[CURR[measurement]][ts].append(val)
 
    return dict(kva), dict(kw), volt, curr
 
 
def leer_set_para(zf):
    """Devuelve (cantidad de UPS, potencia nominal), o None si no se puede."""
    ups, modulos = 1, None
    try:
        with zf.open('set_para.csv') as f:
            for row in csv.reader(io.TextIOWrapper(f, encoding='utf-8-sig')):
                if not row:
                    continue
                if row[0].strip() in ('Requisite UPSs', 'UPSs Requeridas'):
                    ups = float(row[1].strip())
                if row[0].strip() in ('Requisite modules', 'Módulos Requeridos'):
                    modulos = float(row[1].strip())
    except Exception:
        return None
    return None if modulos is None else (ups, modulos * 100 * ups)
 
 
def leer_csv(binary):
    return procesar_lineas(io.TextIOWrapper(binary, newline='', encoding='utf-8-sig'))
 
 
@st.cache_data(show_spinner="Leyendo datos de rendimiento...")
def leer_archivo(nombre, contenido):
    """Acepta perfmg_minute.csv, perfmg_minute.zip o el paquete .tgz/.zip."""
    buffer = io.BytesIO(contenido)
 
    if nombre.lower().endswith('.csv'):
        return leer_csv(buffer), None
 
    # Los .tgz de Huawei son en realidad archivos ZIP
    with zipfile.ZipFile(buffer) as zf:
        # Algunas descargas traen el .tgz dentro de un .zip: abrir esa capa
        nombres = zf.namelist()
        if 'perfmg_minute.zip' not in nombres and 'perfmg_minute.csv' not in nombres:
            paquetes = [n for n in nombres if n.lower().endswith('.tgz')]
            if len(paquetes) == 1:
                return leer_archivo(paquetes[0], zf.read(paquetes[0]))
 
        if 'perfmg_minute.csv' in zf.namelist():
            with zf.open('perfmg_minute.csv') as f:
                return leer_csv(f), None
 
        params = leer_set_para(zf)
        with zipfile.ZipFile(io.BytesIO(zf.read('perfmg_minute.zip'))) as inner:
            with inner.open('perfmg_minute.csv') as f:
                return leer_csv(f), params
 
 
# =========================
# 3. PROCESAR DATOS
# =========================
def crear_tablas(datos, ups, nominal):
    kva, kw, volt, curr = datos
    timestamps = sorted(kva)
 
    def avg_sqrt3(d, ts):
        vals = d.get(ts, [])
        return sum(vals) / len(vals) * math.sqrt(3) if vals else 0
 
    potencia = pd.DataFrame({
        "Tiempo": timestamps,
        "Potencia Aparente [kVA]": [kva[t] for t in timestamps],
        "Potencia Activa [kW]": [kw.get(t, 0) for t in timestamps],
        "Potencia Nominal [kVA]": [nominal] * len(timestamps),
    })
    voltaje = pd.DataFrame({
        "Tiempo": timestamps,
        **{f"Tensión {n} [V]": [avg_sqrt3(volt[k], t) for t in timestamps]
           for k, n in (('input', 'Entrada'), ('bypass', 'Bypass'), ('output', 'Salida'))},
    })
    corriente = pd.DataFrame({
        "Tiempo": timestamps,
        **{f"Corriente {n} [A]": [avg_sqrt3(curr[k], t) * ups for t in timestamps]
           for k, n in (('input', 'Entrada'), ('bypass', 'Bypass'), ('output', 'Salida'))},
    })
    return {"Potencia": potencia, "Voltaje": voltaje, "Corriente": corriente}
 
 
def con_saltos(x, y, umbral):
    """Salto vertical solo cuando una variable pasa de apagada a encendida o viceversa."""
    xs, ys = x[:1], y[:1]
    for i in range(1, len(y)):
        if (y[i - 1] <= umbral) != (y[i] <= umbral):
            xs.append(x[i])
            ys.append(y[i - 1])
        xs.append(x[i])
        ys.append(y[i])
    return xs, ys
 
 
# =========================
# 4. EXCEL
# =========================
def make_chart(ws, title):
    c = LineChart()
    data = Reference(ws, min_col=2, max_col=ws.max_column, min_row=1, max_row=ws.max_row)
    cats = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)
    c.add_data(data, titles_from_data=True)
    c.set_categories(cats)
    c.varyColors = False
    c.title = title
    c.plot_area.layout = Layout(manualLayout=ManualLayout(
        layoutTarget='inner', xMode='edge', yMode='edge', x=0.05, y=0.1, w=0.85, h=0.75))
    c.legend = Legend()
    c.legend.position = 'b'
    c.legend.overlay = False
    c.plot_visOnly = True
    c.x_axis = TextAxis()
    c.x_axis.delete = False
    c.y_axis.delete = False
    c.height = 15
    c.width = 30
    return c
 
 
@st.cache_data(show_spinner="Generando Excel...")
def crear_excel(tablas):
    wb = Workbook()
    wb.remove(wb.active)
    for nombre, df in tablas.items():
        ws = wb.create_sheet(nombre)
        ws.append(list(df.columns))
        for fila in df.itertuples(index=False):
            ws.append(list(fila))
        chart = make_chart(ws, SHEETS[nombre])
        if nombre == "Corriente":
            chart.y_axis.scaling.min = 0
        ws.add_chart(chart, "F5")
 
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()
 
 
# =========================
# 5. INTERFAZ WEB
# =========================
st.title("Graficador Huawei")
 
archivo = st.file_uploader(
    "Sube el archivo de datos (HistoryData, FaultData, perfmg_minute.zip o perfmg_minute.csv)",
    type=["tgz", "zip", "csv"],
)
if archivo is None:
    st.stop()
 
try:
    datos, params = leer_archivo(archivo.name, archivo.getvalue())
 
    if params is None:
        col1, col2 = st.columns(2)
        ups = col1.number_input("Cantidad de UPS en sala", min_value=1, max_value=2, value=1)
        modulos = col2.number_input("Cantidad de módulos por UPS", min_value=1, max_value=16, value=8)
        nominal = modulos * 100 * ups
    else:
        ups, nominal = params
 
    if not datos[0]:
        st.warning("No se encontraron datos de potencia en este archivo.")
        st.stop()
 
    tablas = crear_tablas(datos, ups, nominal)
 
    st.download_button(
        "Descargar Excel",
        data=crear_excel(tablas),
        file_name="graficos.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.caption(f"Registros procesados: {len(tablas['Potencia'])}")
 
    for tab, (nombre, df) in zip(st.tabs(list(tablas)), tablas.items()):
        with tab:
            columnas = list(df.columns[1:])
            # Bajo este valor una variable se considera apagada (2 % del máximo)
            umbral = df[columnas].max().max() * 0.02
            fig = go.Figure()
            for col in columnas:
                linea = dict(color=COLORES[col])
                if col == "Potencia Nominal [kVA]":
                    linea.update(dash="dash", width=1.5)
                x, y = con_saltos(df["Tiempo"].tolist(), df[col].tolist(), umbral)
                fig.add_scatter(x=x, y=y, mode="lines", line=linea, name=col,
                                legendgroup=col, hoverinfo="skip")
                # Puntos invisibles: muestran al pasar el mouse solo los datos reales
                fig.add_scatter(x=df["Tiempo"], y=df[col], mode="markers", name=col,
                                marker=dict(color=COLORES[col], opacity=0),
                                legendgroup=col, showlegend=False)
            fig.update_layout(title=SHEETS[nombre])
            fig.update_layout(
                height=550, hovermode="x unified", yaxis_title=None,
                legend=dict(orientation="h", y=-0.25, title=None),
            )
            fig.update_xaxes(type="category", nticks=12)
            if nombre == "Corriente":
                fig.update_yaxes(rangemode="tozero")
            st.plotly_chart(fig, use_container_width=True)
 
except KeyError as e:
    st.error(f"Falta un archivo dentro del paquete: {e}")
except Exception as e:
    st.error(f"No se pudo procesar el archivo: {e}")
