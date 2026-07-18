"""Dashboard interactivo para analizar los precios guardados en precios_ipsa.xlsx.

Ejecución desde la terminal:
    streamlit run dashboard_ipsa.py
"""

from pathlib import Path
import os
import subprocess
import sys
import unicodedata

import pandas as pd
import plotly.graph_objects as go
import streamlit as st


# El Excel se busca siempre junto a este programa, aunque la terminal esté en otra carpeta.
CARPETA_PROYECTO = Path(__file__).resolve().parent
RUTA_EXCEL = CARPETA_PROYECTO / "precios_ipsa.xlsx"
RUTA_DESCARGADOR = CARPETA_PROYECTO / "descargar_ipsa.py"
HOJA_PRECIOS = "Precios"


st.set_page_config(
    page_title="Dashboard S&P IPSA",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Un poco de estilo para dar una apariencia limpia sin agregar más librerías.
st.markdown(
    """
    <style>
    .block-container {padding-top: 1.5rem; padding-bottom: 2rem;}
    [data-testid="stMetric"] {
        background-color: rgba(30, 136, 229, 0.06);
        border: 1px solid rgba(30, 136, 229, 0.18);
        padding: 12px; border-radius: 10px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def simplificar_texto(texto):
    """Quita tildes, espacios y signos para comparar nombres de columnas."""
    texto = unicodedata.normalize("NFKD", str(texto))
    texto = "".join(letra for letra in texto if not unicodedata.combining(letra))
    return "".join(letra for letra in texto.lower() if letra.isalnum())


def adaptar_columnas(datos):
    """Reconoce encabezados habituales en español o inglés y los normaliza."""
    equivalencias = {
        "fecha": ["fecha", "date", "datetime"],
        "apertura": ["apertura", "open"],
        "maximo": ["maximo", "high"],
        "minimo": ["minimo", "low"],
        "cierre": ["cierre", "close", "preciocierre"],
        "cierre_ajustado": ["cierreajustado", "adjclose", "adjustedclose"],
        "volumen": ["volumen", "volume"],
        "ticker": ["ticker", "simbolo", "symbol"],
        "empresa": ["nombredelaempresa", "nombreempresa", "empresa", "companyname"],
    }
    columnas_reales = {simplificar_texto(columna): columna for columna in datos.columns}
    cambios = {}

    for nombre_final, alternativas in equivalencias.items():
        for alternativa in alternativas:
            if alternativa in columnas_reales:
                cambios[columnas_reales[alternativa]] = nombre_final
                break

    return datos.rename(columns=cambios)


@st.cache_data(show_spinner="Leyendo y preparando el archivo Excel...")
def cargar_datos(ruta, fecha_modificacion):
    """Lee, limpia y ordena el Excel. La fecha permite renovar la caché al cambiarlo."""
    del fecha_modificacion  # Solo se usa para invalidar la caché de Streamlit.
    datos = pd.read_excel(ruta, sheet_name=HOJA_PRECIOS, engine="openpyxl")
    datos = adaptar_columnas(datos)

    obligatorias = ["fecha", "cierre", "ticker"]
    faltantes = [columna for columna in obligatorias if columna not in datos.columns]
    if faltantes:
        raise ValueError(
            "Faltan columnas indispensables en la hoja Precios: "
            + ", ".join(faltantes)
        )

    # Convierte valores incorrectos en nulos para poder descartarlos de forma segura.
    datos["fecha"] = pd.to_datetime(datos["fecha"], errors="coerce")
    columnas_numericas = [
        "apertura", "maximo", "minimo", "cierre", "cierre_ajustado", "volumen"
    ]
    for columna in columnas_numericas:
        if columna in datos.columns:
            datos[columna] = pd.to_numeric(datos[columna], errors="coerce")

    datos["ticker"] = datos["ticker"].astype("string").str.strip()
    if "empresa" not in datos.columns:
        datos["empresa"] = datos["ticker"]
    else:
        datos["empresa"] = datos["empresa"].fillna(datos["ticker"]).astype(str)

    datos = datos.dropna(subset=["fecha", "ticker", "cierre"])
    datos = datos.drop_duplicates(subset=["ticker", "fecha"], keep="last")
    return datos.sort_values(["ticker", "fecha"]).reset_index(drop=True)


def formato_precio(valor):
    """Muestra precios con separadores fáciles de leer."""
    return f"$ {valor:,.2f}"


def mostrar_error_y_detener(titulo, detalle):
    """Presenta un error entendible y evita que continúe el resto del dashboard."""
    st.error(titulo)
    st.info(detalle)
    st.stop()


def ultima_fecha_bursatil_esperada():
    """Estima la última sesión cerrada usando días hábiles de lunes a viernes.

    Antes de las 18:00 se usa el día hábil anterior para evitar pedir datos de
    una sesión que todavía podría estar abierta. Yahoo será quien determine la
    última fecha realmente disponible, incluidos los feriados bursátiles.
    """
    ahora = pd.Timestamp.now(tz="America/Santiago")
    fecha = ahora.normalize()

    if ahora.hour < 18:
        fecha -= pd.Timedelta(days=1)
    while fecha.weekday() >= 5:
        fecha -= pd.Timedelta(days=1)
    return fecha.tz_localize(None)


def ultima_fecha_del_excel(ruta):
    """Lee solamente la columna de fecha para comprobar la vigencia del Excel."""
    encabezados = pd.read_excel(ruta, sheet_name=HOJA_PRECIOS, nrows=0, engine="openpyxl")
    encabezados = adaptar_columnas(encabezados)
    if "fecha" not in encabezados.columns:
        return None

    # Se vuelve a leer únicamente la columna real correspondiente a la fecha.
    columna_real = next(
        columna for columna in pd.read_excel(
            ruta, sheet_name=HOJA_PRECIOS, nrows=0, engine="openpyxl"
        ).columns
        if simplificar_texto(columna) in {"fecha", "date", "datetime"}
    )
    fechas = pd.read_excel(
        ruta, sheet_name=HOJA_PRECIOS, usecols=[columna_real], engine="openpyxl"
    )[columna_real]
    fechas = pd.to_datetime(fechas, errors="coerce").dropna()
    return fechas.max().normalize() if not fechas.empty else None


def actualizar_excel_si_es_necesario():
    """Ejecuta el descargador si el Excel no llega a la última sesión esperada."""
    fecha_esperada = ultima_fecha_bursatil_esperada()
    fecha_excel = None

    if RUTA_EXCEL.exists():
        try:
            fecha_excel = ultima_fecha_del_excel(RUTA_EXCEL)
        except Exception:
            # La carga normal mostrará después un mensaje más específico si el
            # archivo está dañado o no tiene la estructura requerida.
            fecha_excel = None

    if fecha_excel is not None and fecha_excel >= fecha_esperada:
        return None

    if not RUTA_DESCARGADOR.exists():
        return "No se encontró descargar_ipsa.py; se utilizarán los últimos datos disponibles."

    entorno = os.environ.copy()
    entorno["IPSA_ACTUALIZAR_HASTA_HOY"] = "1"
    try:
        resultado = subprocess.run(
            [sys.executable, str(RUTA_DESCARGADOR)],
            cwd=str(CARPETA_PROYECTO),
            env=entorno,
            capture_output=True,
            text=True,
            timeout=900,
            check=False,
        )
        if resultado.returncode != 0:
            detalle = resultado.stderr.strip() or resultado.stdout.strip()
            if len(detalle) > 500:
                detalle = detalle[-500:]
            return f"No fue posible actualizar los precios: {detalle}"

        # El descargador continúa si falla un ticker. Se informa ese caso aunque
        # el proceso general haya terminado correctamente.
        if "Acciones fallidas (0):" not in resultado.stdout:
            resumen = next(
                (
                    linea.strip()
                    for linea in resultado.stdout.splitlines()
                    if linea.startswith("Acciones fallidas")
                ),
                "Una o más acciones no pudieron actualizarse.",
            )
            cargar_datos.clear()
            return f"La actualización terminó parcialmente. {resumen}"

        # El descargador reemplazó el Excel: se descarta cualquier copia en caché.
        cargar_datos.clear()
        return None
    except subprocess.TimeoutExpired:
        return "La actualización tardó más de 15 minutos y fue cancelada."
    except Exception as error:
        return f"No fue posible ejecutar la actualización automática: {error}"


# -----------------------------------------------------------------------------
# CARGA DEL EXCEL Y MANEJO DE ERRORES PRINCIPALES
# -----------------------------------------------------------------------------
if "actualizacion_comprobada" not in st.session_state:
    with st.spinner("Comprobando si existen precios más recientes..."):
        st.session_state["aviso_actualizacion"] = actualizar_excel_si_es_necesario()
    st.session_state["actualizacion_comprobada"] = True

st.title("📈 Dashboard de acciones del S&P IPSA")
st.caption("Análisis interactivo de precios históricos de la Bolsa de Santiago")

if st.session_state.get("aviso_actualizacion"):
    st.warning(
        st.session_state["aviso_actualizacion"]
        + " El dashboard continuará con la última información disponible."
    )

if not RUTA_EXCEL.exists():
    mostrar_error_y_detener(
        "No se encontró el archivo precios_ipsa.xlsx.",
        f"Guarda el Excel en esta carpeta y vuelve a cargar la página: {CARPETA_PROYECTO}",
    )

try:
    datos = cargar_datos(str(RUTA_EXCEL), RUTA_EXCEL.stat().st_mtime)
except ValueError as error:
    mostrar_error_y_detener("La estructura del Excel no es válida.", str(error))
except Exception as error:
    texto = str(error)
    if "Worksheet named" in texto:
        texto = f"El Excel no contiene una hoja llamada '{HOJA_PRECIOS}'."
    mostrar_error_y_detener("No fue posible leer precios_ipsa.xlsx.", texto)

if datos.empty:
    mostrar_error_y_detener(
        "La hoja Precios no contiene registros utilizables.",
        "Comprueba que existan fechas, tickers y precios de cierre.",
    )


# -----------------------------------------------------------------------------
# MENÚ LATERAL
# -----------------------------------------------------------------------------
st.sidebar.header("Filtros del análisis")
tickers = sorted(datos["ticker"].dropna().unique().tolist())
ticker_seleccionado = st.sidebar.selectbox("Acción o ticker", tickers)

historial_completo = datos[datos["ticker"] == ticker_seleccionado].copy()
fecha_minima = historial_completo["fecha"].min().date()
fecha_maxima = historial_completo["fecha"].max().date()

fecha_inicial = st.sidebar.date_input(
    "Fecha inicial", value=fecha_minima, min_value=fecha_minima, max_value=fecha_maxima
)
fecha_final = st.sidebar.date_input(
    "Fecha final", value=fecha_maxima, min_value=fecha_minima, max_value=fecha_maxima
)

media_corta = st.sidebar.number_input(
    "Media móvil corta (días)", min_value=2, max_value=500, value=50, step=1
)
media_larga = st.sidebar.number_input(
    "Media móvil larga (días)", min_value=3, max_value=1000, value=200, step=1
)

if fecha_inicial > fecha_final:
    mostrar_error_y_detener(
        "El rango de fechas no es válido.",
        "La fecha inicial debe ser anterior o igual a la fecha final.",
    )
if media_corta >= media_larga:
    st.sidebar.warning("Normalmente la media corta debe ser menor que la media larga.")

# Las medias usan el historial anterior al filtro para no perder información útil.
historial_completo["media_corta"] = historial_completo["cierre"].rolling(
    int(media_corta), min_periods=int(media_corta)
).mean()
historial_completo["media_larga"] = historial_completo["cierre"].rolling(
    int(media_larga), min_periods=int(media_larga)
).mean()

inicio = pd.Timestamp(fecha_inicial)
fin = pd.Timestamp(fecha_final) + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1)
filtrados = historial_completo[
    historial_completo["fecha"].between(inicio, fin)
].copy()

if filtrados.empty:
    mostrar_error_y_detener(
        "No existen datos para este ticker en el rango elegido.",
        "Prueba ampliando las fechas desde el menú lateral.",
    )

# Comparación opcional: solo se activa si el Excel contiene una serie del índice.
posibles_indices = {"^IPSA", "IPSA", "SP-IPSA.SN"}
indices_disponibles = [ticker for ticker in tickers if ticker.upper() in posibles_indices]
comparar_ipsa = st.sidebar.checkbox(
    "Comparar con el IPSA", value=False, disabled=not bool(indices_disponibles)
)
if not indices_disponibles:
    st.sidebar.info("La comparación con el IPSA todavía no está disponible en el Excel.")


# -----------------------------------------------------------------------------
# CÁLCULOS FINANCIEROS
# -----------------------------------------------------------------------------
filtrados["retorno_diario"] = filtrados["cierre"].pct_change(fill_method=None)
filtrados["retorno_acumulado"] = (1 + filtrados["retorno_diario"]).cumprod() - 1
filtrados["maximo_acumulado"] = filtrados["cierre"].cummax()
filtrados["drawdown"] = filtrados["cierre"] / filtrados["maximo_acumulado"] - 1

primer_precio = filtrados["cierre"].iloc[0]
ultimo_precio = filtrados["cierre"].iloc[-1]
retorno_periodo = ultimo_precio / primer_precio - 1 if primer_precio else float("nan")
volatilidad = filtrados["retorno_diario"].std() * (252 ** 0.5)
volumen_promedio = filtrados["volumen"].mean() if "volumen" in filtrados else float("nan")
nombre_empresa = filtrados["empresa"].iloc[-1]

st.subheader(nombre_empresa)
st.caption(f"Ticker: {ticker_seleccionado} · Datos hasta {filtrados['fecha'].max():%d-%m-%Y}")

fila1 = st.columns(4)
fila1[0].metric("Último precio", formato_precio(ultimo_precio))
fila1[1].metric("Retorno del período", f"{retorno_periodo:.2%}")
fila1[2].metric("Máximo del período", formato_precio(filtrados["cierre"].max()))
fila1[3].metric("Mínimo del período", formato_precio(filtrados["cierre"].min()))

fila2 = st.columns(4)
fila2[0].metric("Volatilidad anualizada", f"{volatilidad:.2%}" if pd.notna(volatilidad) else "N/D")
fila2[1].metric("Drawdown máximo", f"{filtrados['drawdown'].min():.2%}")
fila2[2].metric(
    "Volumen promedio", f"{volumen_promedio:,.0f}" if pd.notna(volumen_promedio) else "N/D"
)
fila2[3].metric("Sesiones analizadas", f"{len(filtrados):,}")

if len(historial_completo) < media_larga:
    st.warning(
        f"{ticker_seleccionado} tiene {len(historial_completo)} registros; se necesitan "
        f"al menos {media_larga} para calcular la media móvil larga."
    )


# -----------------------------------------------------------------------------
# GRÁFICO PRINCIPAL: PRECIO Y MEDIAS MÓVILES
# -----------------------------------------------------------------------------
st.subheader("Precio y medias móviles")
figura_precio = go.Figure()
figura_precio.add_trace(
    go.Scatter(
        x=filtrados["fecha"], y=filtrados["cierre"], name="Precio de cierre",
        line=dict(color="#1565C0", width=2),
        hovertemplate="Fecha: %{x|%d-%m-%Y}<br>Cierre: $%{y:,.2f}<extra></extra>",
    )
)
figura_precio.add_trace(
    go.Scatter(
        x=filtrados["fecha"], y=filtrados["media_corta"],
        name=f"Media móvil {media_corta}", line=dict(color="#FB8C00", width=1.6),
        hovertemplate="Fecha: %{x|%d-%m-%Y}<br>Media: $%{y:,.2f}<extra></extra>",
    )
)
figura_precio.add_trace(
    go.Scatter(
        x=filtrados["fecha"], y=filtrados["media_larga"],
        name=f"Media móvil {media_larga}", line=dict(color="#7B1FA2", width=1.6),
        hovertemplate="Fecha: %{x|%d-%m-%Y}<br>Media: $%{y:,.2f}<extra></extra>",
    )
)

if comparar_ipsa and indices_disponibles:
    indice = datos[datos["ticker"] == indices_disponibles[0]].copy()
    indice = indice[indice["fecha"].between(inicio, fin)]
    if not indice.empty:
        indice["base_100"] = indice["cierre"] / indice["cierre"].iloc[0] * 100
        accion_base_100 = filtrados["cierre"] / filtrados["cierre"].iloc[0] * 100
        figura_precio.add_trace(
            go.Scatter(
                x=filtrados["fecha"], y=accion_base_100, name=f"{ticker_seleccionado} (base 100)",
                visible="legendonly", line=dict(color="#00897B", dash="dot"),
            )
        )
        figura_precio.add_trace(
            go.Scatter(
                x=indice["fecha"], y=indice["base_100"], name="IPSA (base 100)",
                visible="legendonly", line=dict(color="#455A64", dash="dot"),
            )
        )

figura_precio.update_layout(
    height=520, hovermode="x unified", template="plotly_white",
    margin=dict(l=20, r=20, t=30, b=20), legend=dict(orientation="h", y=1.08),
    xaxis=dict(
        title="Fecha",
        rangeselector=dict(
            buttons=[
                dict(count=1, label="1 mes", step="month", stepmode="backward"),
                dict(count=3, label="3 meses", step="month", stepmode="backward"),
                dict(count=6, label="6 meses", step="month", stepmode="backward"),
                dict(count=1, label="1 año", step="year", stepmode="backward"),
                dict(step="all", label="Todo"),
            ]
        ),
        rangeslider=dict(visible=True),
    ),
    yaxis_title="Precio (CLP)",
)
st.plotly_chart(figura_precio, width="stretch")


# -----------------------------------------------------------------------------
# GRÁFICOS COMPLEMENTARIOS
# -----------------------------------------------------------------------------
columna_izquierda, columna_derecha = st.columns(2)

with columna_izquierda:
    st.subheader("Retorno acumulado")
    figura_retorno = go.Figure(
        go.Scatter(
            x=filtrados["fecha"], y=filtrados["retorno_acumulado"],
            fill="tozeroy", name="Retorno acumulado", line=dict(color="#00897B"),
            hovertemplate="Fecha: %{x|%d-%m-%Y}<br>Retorno: %{y:.2%}<extra></extra>",
        )
    )
    figura_retorno.update_layout(
        template="plotly_white", height=350, margin=dict(l=20, r=20, t=20, b=20),
        hovermode="x unified", yaxis_tickformat=".0%", xaxis_title="Fecha",
    )
    st.plotly_chart(figura_retorno, width="stretch")

with columna_derecha:
    st.subheader("Drawdown")
    figura_drawdown = go.Figure(
        go.Scatter(
            x=filtrados["fecha"], y=filtrados["drawdown"],
            fill="tozeroy", name="Drawdown", line=dict(color="#D32F2F"),
            hovertemplate="Fecha: %{x|%d-%m-%Y}<br>Drawdown: %{y:.2%}<extra></extra>",
        )
    )
    figura_drawdown.update_layout(
        template="plotly_white", height=350, margin=dict(l=20, r=20, t=20, b=20),
        hovermode="x unified", yaxis_tickformat=".0%", xaxis_title="Fecha",
    )
    st.plotly_chart(figura_drawdown, width="stretch")

st.subheader("Volumen transado")
if "volumen" in filtrados.columns and filtrados["volumen"].notna().any():
    figura_volumen = go.Figure(
        go.Bar(
            x=filtrados["fecha"], y=filtrados["volumen"], name="Volumen",
            marker_color="#78909C",
            hovertemplate="Fecha: %{x|%d-%m-%Y}<br>Volumen: %{y:,.0f}<extra></extra>",
        )
    )
    figura_volumen.add_hline(
        y=volumen_promedio, line_dash="dash", line_color="#EF6C00",
        annotation_text="Promedio",
    )
    figura_volumen.update_layout(
        template="plotly_white", height=340, margin=dict(l=20, r=20, t=20, b=20),
        hovermode="x unified", xaxis_title="Fecha", yaxis_title="Número de acciones",
    )
    st.plotly_chart(figura_volumen, width="stretch")
else:
    st.info("El archivo no contiene información de volumen para este ticker.")


# -----------------------------------------------------------------------------
# TABLA Y DESCARGA
# -----------------------------------------------------------------------------
st.subheader("Últimos 20 registros")
columnas_tabla = [
    columna for columna in
    ["fecha", "apertura", "maximo", "minimo", "cierre", "cierre_ajustado", "volumen"]
    if columna in filtrados.columns
]
nombres_visibles = {
    "fecha": "Fecha", "apertura": "Apertura", "maximo": "Máximo",
    "minimo": "Mínimo", "cierre": "Cierre", "cierre_ajustado": "Cierre ajustado",
    "volumen": "Volumen",
}
tabla = filtrados.sort_values("fecha", ascending=False).head(20)[columnas_tabla].copy()
tabla = tabla.rename(columns=nombres_visibles)
st.dataframe(
    tabla,
    width="stretch",
    hide_index=True,
    column_config={"Fecha": st.column_config.DateColumn(format="DD-MM-YYYY")},
)

csv_descarga = filtrados.drop(
    columns=["maximo_acumulado"], errors="ignore"
).rename(columns=nombres_visibles).to_csv(index=False).encode("utf-8-sig")
st.download_button(
    label="⬇️ Descargar datos filtrados en CSV",
    data=csv_descarga,
    file_name=f"{ticker_seleccionado}_{fecha_inicial}_{fecha_final}.csv",
    mime="text/csv",
)

st.divider()
st.caption(
    "Fuente: precios_ipsa.xlsx · Los cálculos son informativos y no constituyen "
    "una recomendación de inversión."
)
