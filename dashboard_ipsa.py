"""Dashboard interactivo para analizar los precios guardados en precios_ipsa.xlsx.

Ejecución desde la terminal:
    streamlit run dashboard_ipsa.py
"""

from pathlib import Path
import html
import os
import subprocess
import sys
import unicodedata
from urllib.parse import urlparse

import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import yfinance as yf

from config.markets import MERCADOS, MERCADO_IPSA, MERCADO_SP500
from services.market_data import (
    descargar_precios_yahoo,
    obtener_precios,
    obtener_universo,
    obtener_universo_sp500,
)


# El Excel se busca siempre junto a este programa, aunque la terminal esté en otra carpeta.
CARPETA_PROYECTO = Path(__file__).resolve().parent
RUTA_EXCEL = CARPETA_PROYECTO / "precios_ipsa.xlsx"
RUTA_DESCARGADOR = CARPETA_PROYECTO / "descargar_ipsa.py"
HOJA_PRECIOS = "Precios"


st.set_page_config(
    page_title="Investment Dashboard",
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


def formato_precio(valor, moneda=""):
    """Muestra precios con separadores fáciles de leer."""
    return f"$ {valor:,.2f}" + (f" {moneda}" if moneda else "")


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


def actualizar_excel_si_es_necesario(forzar=False):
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

    if not forzar and fecha_excel is not None and fecha_excel >= fecha_esperada:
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


def calcular_metricas_comparacion(precios, tasa_libre_riesgo):
    """Calcula las métricas históricas de una serie de precios ordenada."""
    precios = precios.dropna().sort_index()
    observaciones = len(precios)
    if observaciones < 2:
        return None

    retornos = precios.pct_change(fill_method=None).dropna()
    precio_inicial = precios.iloc[0]
    ultimo_precio = precios.iloc[-1]
    retorno_total = ultimo_precio / precio_inicial - 1
    periodos = observaciones - 1
    retorno_anualizado = (
        (ultimo_precio / precio_inicial) ** (252 / periodos) - 1
        if precio_inicial > 0 and ultimo_precio > 0
        else float("nan")
    )
    volatilidad = retornos.std() * (252 ** 0.5)
    sharpe = (
        (retorno_anualizado - tasa_libre_riesgo) / volatilidad
        if pd.notna(volatilidad) and volatilidad > 0
        else float("nan")
    )
    drawdown = precios / precios.cummax() - 1

    return {
        "Precio inicial": precio_inicial,
        "Último precio": ultimo_precio,
        "Retorno total": retorno_total,
        "Retorno anualizado": retorno_anualizado,
        "Volatilidad anualizada": volatilidad,
        "Sharpe Ratio": sharpe,
        # Se expresa como magnitud positiva para facilitar el ranking.
        "Drawdown máximo": abs(drawdown.min()),
        "Mejor retorno diario": retornos.max(),
        "Peor retorno diario": retornos.min(),
        "Observaciones": observaciones,
    }


def figura_series(tabla, titulo_eje, formato_hover, formato_eje=None):
    """Crea un gráfico de líneas para varias acciones sin repetir configuración."""
    figura = go.Figure()
    for ticker in tabla.columns:
        figura.add_trace(
            go.Scatter(
                x=tabla.index,
                y=tabla[ticker],
                name=ticker,
                mode="lines",
                hovertemplate=(
                    f"Ticker: {ticker}<br>Fecha: %{{x|%d-%m-%Y}}<br>"
                    + formato_hover
                    + "<extra></extra>"
                ),
            )
        )
    figura.update_layout(
        template="plotly_white",
        height=460,
        hovermode="x unified",
        margin=dict(l=20, r=20, t=20, b=20),
        xaxis_title="Fecha",
        yaxis_title=titulo_eje,
        legend=dict(orientation="h", y=1.08),
    )
    if formato_eje:
        figura.update_yaxes(tickformat=formato_eje)
    return figura


def mostrar_comparador(datos, tickers, mercado, universo):
    """Construye el módulo de comparación usando únicamente fechas comunes."""
    st.sidebar.header("Filtros del comparador")
    seleccion_inicial = tickers[: min(3, len(tickers))]
    seleccionados = st.sidebar.multiselect(
        "Acciones a comparar (entre 2 y 6)",
        options=tickers,
        default=seleccion_inicial,
        max_selections=6,
        key="comparador_tickers",
    )
    tasa_porcentaje = st.sidebar.number_input(
        "Tasa libre de riesgo anual (%) — editable",
        min_value=0.0,
        max_value=100.0,
        value=5.0,
        step=0.25,
        help=(
            "Se utiliza una tasa anual simplificada únicamente para comparar "
            "el Sharpe Ratio de las acciones seleccionadas."
        ),
        key="comparador_tasa_libre",
    )
    st.sidebar.caption(
        "La tasa libre de riesgo es una simplificación editable para fines comparativos."
    )

    st.header("Comparador de acciones")
    st.caption(
        "Compara rendimiento y riesgo histórico en las mismas fechas bursátiles. "
        "Estas métricas no constituyen recomendaciones de inversión."
    )
    st.info("En esta versión, la comparación se realiza entre acciones del mismo mercado.")

    if len(seleccionados) < 2:
        st.error("Selecciona al menos dos acciones para realizar la comparación.")
        return

    if mercado == MERCADO_IPSA:
        fecha_minima = datos["fecha"].min().date()
        fecha_maxima = datos["fecha"].max().date()
    else:
        fecha_maxima = pd.Timestamp.today().date()
        fecha_minima = (pd.Timestamp.today() - pd.DateOffset(years=5)).date()
    fecha_inicial = st.sidebar.date_input(
        "Fecha inicial de comparación",
        value=fecha_minima,
        min_value=fecha_minima,
        max_value=fecha_maxima,
        key="comparador_fecha_inicial",
    )
    fecha_final = st.sidebar.date_input(
        "Fecha final de comparación",
        value=fecha_maxima,
        min_value=fecha_minima,
        max_value=fecha_maxima,
        key="comparador_fecha_final",
    )

    if fecha_inicial > fecha_final:
        st.error("La fecha inicial debe ser anterior o igual a la fecha final.")
        return

    incluir_benchmark = False
    tickers_consulta = list(seleccionados)
    if mercado == MERCADO_SP500:
        incluir_benchmark = st.sidebar.checkbox(
            "Comparar también con el índice S&P 500 (^GSPC)", value=False,
            help="^GSPC representa el índice S&P 500; no es una acción ni un ETF.",
        )
        if incluir_benchmark:
            tickers_consulta.append("^GSPC")

    if st.sidebar.button("🔄 Actualizar precios", key="actualizar_precios_comparador"):
        if mercado == MERCADO_IPSA:
            with st.spinner("Actualizando precios del IPSA..."):
                st.session_state["aviso_actualizacion"] = actualizar_excel_si_es_necesario(forzar=True)
                cargar_datos.clear()
            st.rerun()
        st.session_state["nonce_precios_comparador"] = st.session_state.get("nonce_precios_comparador", 0) + 1
    nonce = st.session_state.get("nonce_precios_comparador", 0)
    with st.spinner("Descargando precios necesarios para la comparación..."):
        datos_seleccionados, fallidos = obtener_precios(
            mercado, tickers_consulta, fecha_inicial, fecha_final, datos, nonce
        )
    if fallidos:
        st.warning("No se obtuvieron datos para: " + ", ".join(fallidos))
    if datos_seleccionados.empty:
        st.error("No se obtuvieron precios para la selección y el rango indicados.")
        return

    columnas_panel = tickers_consulta if incluir_benchmark else seleccionados
    precios_comunes = datos_seleccionados.pivot_table(
        index="fecha", columns="ticker", values="cierre", aggfunc="last"
    ).reindex(columns=columnas_panel).dropna(how="any")
    if precios_comunes.empty:
        st.error("Las acciones seleccionadas no tienen fechas comunes disponibles.")
        return
    if precios_comunes.empty:
        st.error("El rango seleccionado está vacío para las acciones elegidas.")
        return
    if len(precios_comunes) < 2:
        st.error(
            "El rango tiene menos de dos observaciones comunes. Amplía las fechas "
            "para poder calcular retornos y riesgo."
        )
        return

    tasa_libre_riesgo = tasa_porcentaje / 100
    metricas = {}
    for ticker in precios_comunes.columns:
        resultado = calcular_metricas_comparacion(
            precios_comunes[ticker], tasa_libre_riesgo
        )
        if resultado is None:
            st.error(f"{ticker} no tiene datos suficientes en el rango seleccionado.")
            return
        metricas[ticker] = resultado

    tabla_metricas = pd.DataFrame.from_dict(metricas, orient="index")
    tabla_metricas.index.name = "Ticker"

    sin_sharpe = tabla_metricas.index[
        tabla_metricas["Sharpe Ratio"].isna()
    ].tolist()
    if sin_sharpe:
        st.warning(
            "No fue posible calcular el Sharpe Ratio por volatilidad cero o datos "
            "insuficientes para: " + ", ".join(sin_sharpe)
        )

    # Todas las series parten exactamente en 100 en la primera fecha común.
    base_100 = precios_comunes.divide(precios_comunes.iloc[0]).multiply(100)
    retornos_diarios = precios_comunes.pct_change(fill_method=None).dropna(how="any")
    retornos_acumulados = precios_comunes.divide(precios_comunes.iloc[0]).subtract(1)
    drawdowns = precios_comunes.divide(precios_comunes.cummax()).subtract(1)

    st.subheader("Resumen comparativo")
    st.dataframe(
        tabla_metricas.reset_index(),
        width="stretch",
        hide_index=True,
        column_config={
            "Precio inicial": st.column_config.NumberColumn(format="$ %.2f"),
            "Último precio": st.column_config.NumberColumn(format="$ %.2f"),
            "Retorno total": st.column_config.NumberColumn(format="percent"),
            "Retorno anualizado": st.column_config.NumberColumn(format="percent"),
            "Volatilidad anualizada": st.column_config.NumberColumn(format="percent"),
            "Sharpe Ratio": st.column_config.NumberColumn(format="%.2f"),
            "Drawdown máximo": st.column_config.NumberColumn(format="percent"),
            "Mejor retorno diario": st.column_config.NumberColumn(format="percent"),
            "Peor retorno diario": st.column_config.NumberColumn(format="percent"),
            "Observaciones": st.column_config.NumberColumn(format="%d"),
        },
    )

    st.subheader("Evolución comparada — Base 100")
    st.caption(
        "Todas las acciones comienzan en 100 en la primera fecha común. Un valor "
        "de 120 representa un alza de 20%; un valor de 90, una caída de 10%."
    )
    st.plotly_chart(
        figura_series(base_100, "Índice base 100", "Base 100: %{y:.2f}"),
        width="stretch",
    )

    st.subheader("Retornos acumulados")
    st.plotly_chart(
        figura_series(
            retornos_acumulados,
            "Retorno acumulado",
            "Retorno: %{y:.2%}",
            ".0%",
        ),
        width="stretch",
    )

    columna_volatilidad, columna_drawdown = st.columns(2)
    with columna_volatilidad:
        st.subheader("Volatilidad anualizada")
        figura_volatilidad = go.Figure(
            go.Bar(
                x=tabla_metricas.index,
                y=tabla_metricas["Volatilidad anualizada"],
                marker_color="#1565C0",
                hovertemplate="Ticker: %{x}<br>Volatilidad: %{y:.2%}<extra></extra>",
            )
        )
        figura_volatilidad.update_layout(
            template="plotly_white", height=390,
            margin=dict(l=20, r=20, t=20, b=20),
            xaxis_title="Ticker", yaxis_title="Volatilidad anualizada",
        )
        figura_volatilidad.update_yaxes(tickformat=".0%")
        st.plotly_chart(figura_volatilidad, width="stretch")

    with columna_drawdown:
        st.subheader("Drawdown comparado")
        st.plotly_chart(
            figura_series(drawdowns, "Drawdown", "Drawdown: %{y:.2%}", ".0%"),
            width="stretch",
        )

    st.subheader("Matriz de correlaciones de retornos diarios")
    if retornos_diarios.empty:
        st.warning("No hay suficientes retornos diarios para calcular correlaciones.")
    else:
        correlaciones = retornos_diarios.corr().clip(-1, 1)
        figura_correlacion = go.Figure(
            go.Heatmap(
                z=correlaciones.values,
                x=correlaciones.columns,
                y=correlaciones.index,
                zmin=-1,
                zmax=1,
                colorscale="RdBu",
                reversescale=True,
                text=correlaciones.round(2).values,
                texttemplate="%{text:.2f}",
                hovertemplate=(
                    "%{y} / %{x}<br>Correlación de retornos: %{z:.2f}<extra></extra>"
                ),
                colorbar=dict(title="Correlación"),
            )
        )
        figura_correlacion.update_layout(
            template="plotly_white", height=500,
            margin=dict(l=20, r=20, t=20, b=20),
        )
        st.plotly_chart(figura_correlacion, width="stretch")
        st.caption(
            "Correlación cercana a 1: se mueven de forma similar · "
            "Cercana a 0: existe poca relación · Cercana a -1: se mueven en "
            "direcciones opuestas. La matriz utiliza retornos diarios, no precios."
        )

    st.subheader("Ranking del período")
    st.caption(
        "Resultados basados exclusivamente en métricas históricas del período "
        "seleccionado; no constituyen recomendaciones de inversión."
    )
    mejor_retorno = tabla_metricas["Retorno total"].idxmax()
    menor_volatilidad = tabla_metricas["Volatilidad anualizada"].idxmin()
    menor_drawdown = tabla_metricas["Drawdown máximo"].idxmin()
    ranking_columnas = st.columns(4)
    ranking_columnas[0].metric(
        "Mayor retorno", mejor_retorno,
        f"{tabla_metricas.loc[mejor_retorno, 'Retorno total']:.2%}",
    )
    ranking_columnas[1].metric(
        "Menor volatilidad", menor_volatilidad,
        f"{tabla_metricas.loc[menor_volatilidad, 'Volatilidad anualizada']:.2%}",
    )
    if tabla_metricas["Sharpe Ratio"].notna().any():
        mejor_sharpe = tabla_metricas["Sharpe Ratio"].idxmax()
        ranking_columnas[2].metric(
            "Mejor Sharpe Ratio", mejor_sharpe,
            f"{tabla_metricas.loc[mejor_sharpe, 'Sharpe Ratio']:.2f}",
        )
    else:
        ranking_columnas[2].metric("Mejor Sharpe Ratio", "No disponible")
    ranking_columnas[3].metric(
        "Menor drawdown máximo", menor_drawdown,
        f"{tabla_metricas.loc[menor_drawdown, 'Drawdown máximo']:.2%}",
    )

    st.subheader("Descargas")
    descarga_1, descarga_2 = st.columns(2)
    with descarga_1:
        st.download_button(
            "⬇️ Descargar tabla comparativa en CSV",
            tabla_metricas.reset_index().to_csv(index=False).encode("utf-8-sig"),
            file_name=f"comparacion_{MERCADOS[mercado]['codigo'].lower()}_{fecha_inicial}_{fecha_final}.csv",
            mime="text/csv",
        )
    with descarga_2:
        base_descarga = base_100.reset_index().rename(columns={"fecha": "Fecha"})
        st.download_button(
            "⬇️ Descargar precios base 100 en CSV",
            base_descarga.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"base_100_{MERCADOS[mercado]['codigo'].lower()}_{fecha_inicial}_{fecha_final}.csv",
            mime="text/csv",
        )

    st.divider()
    st.caption(
        f"Fuente: {MERCADOS[mercado]['fuente_precios']} · Comparación realizada sobre fechas comunes. "
        "Los resultados son informativos y no constituyen una recomendación de inversión."
    )


def extraer_url(valor):
    """Obtiene una URL desde un texto o desde los diccionarios usados por Yahoo."""
    if isinstance(valor, str):
        candidata = valor.strip()
    elif isinstance(valor, dict):
        candidata = str(
            valor.get("url") or valor.get("originalUrl") or valor.get("link") or ""
        ).strip()
    else:
        candidata = ""

    if candidata:
        esquema = urlparse(candidata).scheme.lower()
        if esquema in {"http", "https"}:
            return candidata
    return ""


def obtener_imagen_noticia(contenido):
    """Busca una imagen en formatos nuevos y antiguos de yfinance."""
    miniatura = contenido.get("thumbnail")
    if not isinstance(miniatura, dict):
        return ""

    imagen = extraer_url(miniatura.get("originalUrl"))
    if imagen:
        return imagen

    resoluciones = miniatura.get("resolutions", [])
    if isinstance(resoluciones, list):
        for resolucion in resoluciones:
            imagen = extraer_url(resolucion)
            if imagen:
                return imagen
    return ""


def convertir_fecha_noticia(valor):
    """Convierte fechas ISO o Unix; una fecha inválida se conserva como nula."""
    if valor is None or valor == "":
        return pd.NaT
    try:
        if isinstance(valor, (int, float)):
            fecha = pd.to_datetime(valor, unit="s", utc=True, errors="coerce")
        else:
            fecha = pd.to_datetime(valor, utc=True, errors="coerce")
        if pd.isna(fecha):
            return pd.NaT
        return fecha.tz_convert("America/Santiago")
    except (TypeError, ValueError, OverflowError):
        return pd.NaT


def normalizar_noticia(noticia):
    """Adapta una noticia de Ticker.news o Search.news a un formato común."""
    if not isinstance(noticia, dict):
        return None

    contenido = noticia.get("content")
    if not isinstance(contenido, dict):
        contenido = noticia

    proveedor = contenido.get("provider", {})
    fuente = (
        proveedor.get("displayName", "") if isinstance(proveedor, dict) else proveedor
    )
    fuente = str(fuente or contenido.get("publisher") or "Fuente no indicada").strip()
    titular = str(contenido.get("title") or "").strip()
    resumen = str(
        contenido.get("summary") or contenido.get("description") or ""
    ).strip()

    enlace = ""
    for campo in ("canonicalUrl", "clickThroughUrl", "link", "previewUrl"):
        enlace = extraer_url(contenido.get(campo))
        if enlace:
            break

    valor_fecha = (
        contenido.get("pubDate")
        or contenido.get("displayTime")
        or contenido.get("providerPublishTime")
    )

    if not titular:
        return None
    return {
        "titular": titular,
        "fuente": fuente,
        "fecha": convertir_fecha_noticia(valor_fecha),
        "resumen": resumen,
        "imagen": obtener_imagen_noticia(contenido),
        "enlace": enlace,
    }


def quitar_noticias_duplicadas(noticias):
    """Elimina noticias que repiten enlace o titular, conservando la primera."""
    resultado = []
    enlaces_vistos = set()
    titulares_vistos = set()
    for noticia in noticias:
        enlace = noticia["enlace"].strip().lower()
        titular = simplificar_texto(noticia["titular"])
        if (enlace and enlace in enlaces_vistos) or titular in titulares_vistos:
            continue
        if enlace:
            enlaces_vistos.add(enlace)
        titulares_vistos.add(titular)
        resultado.append(noticia)
    return resultado


@st.cache_data(ttl=1800, show_spinner=False)
def consultar_noticias(ticker, nombre_empresa):
    """Consulta Yahoo, con Search como respaldo, y guarda el resultado 30 minutos."""
    momento_consulta = pd.Timestamp.now(tz="America/Santiago")
    errores = []
    noticias_crudas = []
    mecanismo = "Ticker.news"

    try:
        instrumento = yf.Ticker(ticker)
        # Se consulta primero la propiedad solicitada. Si hay menos de 20, se
        # intenta ampliar para permitir las cuatro cantidades del selector.
        noticias_crudas = instrumento.news or []
        if len(noticias_crudas) < 20:
            ampliadas = instrumento.get_news(count=20) or []
            if len(ampliadas) > len(noticias_crudas):
                noticias_crudas = ampliadas
    except Exception as error:
        errores.append(f"Consulta por ticker: {error}")
        noticias_crudas = []

    if not noticias_crudas and hasattr(yf, "Search"):
        mecanismo = "yfinance.Search"
        try:
            busqueda = yf.Search(
                nombre_empresa,
                news_count=20,
                max_results=1,
                timeout=20,
                raise_errors=False,
            )
            noticias_crudas = getattr(busqueda, "news", []) or []
        except Exception as error:
            errores.append(f"Búsqueda por nombre: {error}")

    normalizadas = []
    for noticia in noticias_crudas:
        try:
            normalizada = normalizar_noticia(noticia)
            if normalizada:
                normalizadas.append(normalizada)
        except Exception:
            # Una noticia mal formada no impide mostrar las restantes.
            continue

    normalizadas = quitar_noticias_duplicadas(normalizadas)
    normalizadas.sort(
        key=lambda noticia: (
            pd.notna(noticia["fecha"]),
            noticia["fecha"] if pd.notna(noticia["fecha"]) else pd.Timestamp.min.tz_localize("UTC"),
        ),
        reverse=True,
    )
    return normalizadas, momento_consulta, mecanismo, errores


def mostrar_tarjeta_noticia(noticia):
    """Presenta una noticia sin asumir que tenga imagen, resumen o enlace."""
    with st.container(border=True):
        columna_imagen, columna_texto = st.columns([1, 3])
        with columna_imagen:
            if noticia["imagen"]:
                try:
                    st.image(noticia["imagen"], width="stretch")
                except Exception:
                    # Una imagen externa caída no debe romper la tarjeta.
                    pass
        with columna_texto:
            st.markdown(f"#### {noticia['titular']}")
            if pd.notna(noticia["fecha"]):
                texto_fecha = noticia["fecha"].strftime("%d-%m-%Y · %H:%M")
            else:
                texto_fecha = "Fecha no disponible"
            st.caption(f"{noticia['fuente']} · {texto_fecha} (hora de Chile)")
            if noticia["resumen"]:
                st.write(noticia["resumen"])
            if noticia["enlace"]:
                enlace_seguro = html.escape(noticia["enlace"], quote=True)
                st.markdown(
                    f'<a href="{enlace_seguro}" target="_blank" '
                    'rel="noopener noreferrer">Leer noticia completa ↗</a>',
                    unsafe_allow_html=True,
                )
            else:
                st.caption("La fuente no proporcionó un enlace a la noticia completa.")


def mostrar_noticias(datos, tickers, mercado=MERCADO_IPSA):
    """Construye el módulo de noticias sin afectar precios ni otros módulos."""
    empresas = (
        datos[["ticker", "empresa"]]
        .drop_duplicates("ticker")
        .set_index("ticker")["empresa"]
        .to_dict()
    )

    st.sidebar.header("Filtros de noticias")
    ticker = st.sidebar.selectbox(
        "Empresa o ticker",
        tickers,
        format_func=lambda valor: f"{valor} — {empresas.get(valor, valor)}",
        key="noticias_ticker",
    )
    cantidad = st.sidebar.selectbox(
        "Cantidad de noticias", [5, 10, 15, 20], index=1, key="noticias_cantidad"
    )
    periodo = st.sidebar.selectbox(
        "Período de publicación",
        ["Últimas 24 horas", "Últimos 7 días", "Últimos 30 días", "Todas las disponibles"],
        index=3,
        key="noticias_periodo",
    )
    palabras = st.sidebar.text_input(
        "Palabras en el titular o resumen",
        placeholder="Ej.: resultados, dividendos",
        key="noticias_palabras",
    )

    nombre_empresa = empresas.get(ticker, ticker)
    st.header(f"Noticias de empresas — {mercado}")

    if st.sidebar.button("🔄 Actualizar noticias", key="actualizar_noticias"):
        # Solo se borra la caché de esta consulta; precios y Excel no se modifican.
        consultar_noticias.clear()
        st.rerun()

    try:
        with st.spinner("Consultando noticias recientes..."):
            noticias, ultima_consulta, mecanismo, errores = consultar_noticias(
                ticker, nombre_empresa
            )
    except Exception as error:
        noticias = []
        ultima_consulta = pd.Timestamp.now(tz="America/Santiago")
        mecanismo = "Yahoo Finance"
        errores = [str(error)]

    ahora = pd.Timestamp.now(tz="America/Santiago")
    limites = {
        "Últimas 24 horas": ahora - pd.Timedelta(hours=24),
        "Últimos 7 días": ahora - pd.Timedelta(days=7),
        "Últimos 30 días": ahora - pd.Timedelta(days=30),
    }
    filtradas = noticias
    if periodo in limites:
        limite = limites[periodo]
        filtradas = [
            noticia for noticia in filtradas
            if pd.notna(noticia["fecha"]) and noticia["fecha"] >= limite
        ]

    consulta_texto = simplificar_texto(palabras)
    if consulta_texto:
        filtradas = [
            noticia for noticia in filtradas
            if consulta_texto in simplificar_texto(
                noticia["titular"] + " " + noticia["resumen"]
            )
        ]
    filtradas = filtradas[:cantidad]

    encabezado_1, encabezado_2, encabezado_3 = st.columns([2, 1, 1])
    encabezado_1.metric("Empresa", nombre_empresa)
    encabezado_2.metric("Ticker", ticker)
    encabezado_3.metric("Noticias encontradas", len(filtradas))
    st.caption(
        f"Última consulta: {ultima_consulta:%d-%m-%Y %H:%M} (hora de Chile) · "
        f"Fuente consultada: {mecanismo}"
    )
    st.info(
        "Las noticias se obtienen desde fuentes externas y pueden presentar "
        "retrasos o cobertura limitada."
    )

    if errores and not noticias:
        st.warning(
            "Yahoo Finance no pudo completar la consulta en este momento. "
            "Puedes reintentar con el botón Actualizar noticias."
        )

    if not filtradas:
        if noticias:
            st.warning("No hay noticias que coincidan con los filtros seleccionados.")
        else:
            st.warning("No se encontraron noticias recientes para esta empresa.")
        return

    for noticia in filtradas:
        mostrar_tarjeta_noticia(noticia)


# Nombres alternativos usados por Yahoo para las principales cuentas financieras.
CUENTAS = {
    "ingresos": ["Total Revenue", "Operating Revenue", "Revenue"],
    "costo_ventas": ["Cost Of Revenue", "Reconciled Cost Of Revenue"],
    "utilidad_bruta": ["Gross Profit"],
    "gastos_operacionales": ["Operating Expense", "Total Expenses"],
    "utilidad_operacional": ["Operating Income", "Total Operating Income As Reported"],
    "ebitda": ["EBITDA", "Normalized EBITDA"],
    "ebit": ["EBIT"],
    "gastos_financieros": ["Interest Expense", "Interest Expense Non Operating"],
    "resultado_antes_impuestos": ["Pretax Income"],
    "impuestos": ["Tax Provision"],
    "utilidad_neta": ["Net Income", "Net Income Common Stockholders", "Net Income Including Noncontrolling Interests"],
    "efectivo": ["Cash And Cash Equivalents", "Cash Cash Equivalents And Short Term Investments", "Cash Financial"],
    "activos_corrientes": ["Current Assets"],
    "activos": ["Total Assets"],
    "pasivos_corrientes": ["Current Liabilities"],
    "pasivos": ["Total Liabilities", "Total Liabilities Net Minority Interest"],
    "deuda_corta": ["Current Debt", "Short Term Debt", "Current Debt And Capital Lease Obligation"],
    "deuda_larga": ["Long Term Debt", "Long Term Debt And Capital Lease Obligation"],
    "deuda_total": ["Total Debt"],
    "patrimonio": ["Stockholders Equity", "Total Equity Gross Minority Interest", "Common Stock Equity"],
    "capital_invertido": ["Invested Capital"],
    "flujo_operacional": ["Operating Cash Flow", "Total Cash From Operating Activities", "Cash Flows From Used In Operating Activities Direct"],
    "capex": ["Capital Expenditure", "Capital Expenditures"],
    "flujo_inversion": ["Investing Cash Flow"],
    "flujo_financiamiento": ["Financing Cash Flow"],
    "flujo_libre": ["Free Cash Flow"],
    "efectivo_final": ["End Cash Position"],
    "emision_deuda": ["Issuance Of Debt", "Long Term Debt Issuance"],
    "pago_deuda": ["Repayment Of Debt", "Long Term Debt Payments"],
    "dividendos": ["Cash Dividends Paid", "Common Stock Dividend Paid"],
}

PRINCIPALES_RESULTADOS = [
    ("Ingresos", "ingresos"), ("Costo de ventas", "costo_ventas"),
    ("Utilidad bruta", "utilidad_bruta"), ("Gastos operacionales", "gastos_operacionales"),
    ("Resultado operacional", "utilidad_operacional"), ("EBITDA", "ebitda"),
    ("EBIT", "ebit"), ("Gastos financieros", "gastos_financieros"),
    ("Resultado antes de impuestos", "resultado_antes_impuestos"),
    ("Impuestos", "impuestos"), ("Utilidad neta", "utilidad_neta"),
]
PRINCIPALES_BALANCE = [
    ("Efectivo", "efectivo"), ("Activos corrientes", "activos_corrientes"),
    ("Activos totales", "activos"), ("Pasivos corrientes", "pasivos_corrientes"),
    ("Pasivos totales", "pasivos"), ("Deuda de corto plazo", "deuda_corta"),
    ("Deuda de largo plazo", "deuda_larga"), ("Deuda total", "deuda_total"),
    ("Patrimonio", "patrimonio"), ("Capital invertido", "capital_invertido"),
]
PRINCIPALES_FLUJO = [
    ("Flujo operacional", "flujo_operacional"), ("CapEx", "capex"),
    ("Flujo de inversión", "flujo_inversion"), ("Flujo de financiamiento", "flujo_financiamiento"),
    ("Flujo de caja libre", "flujo_libre"), ("Efectivo final", "efectivo_final"),
    ("Emisión de deuda", "emision_deuda"), ("Pago de deuda", "pago_deuda"),
    ("Dividendos pagados", "dividendos"),
]


def preparar_estado_financiero(tabla):
    """Limpia un estado de Yahoo sin inventar datos ni mezclar períodos."""
    if not isinstance(tabla, pd.DataFrame) or tabla.empty:
        return pd.DataFrame()
    tabla = tabla.copy()
    tabla = tabla.loc[~tabla.index.duplicated(keep="first")]
    columnas = pd.to_datetime(tabla.columns, errors="coerce")
    validas = ~pd.isna(columnas)
    tabla = tabla.loc[:, validas]
    tabla.columns = columnas[validas]
    tabla = tabla.loc[:, ~tabla.columns.duplicated(keep="first")]
    tabla = tabla.reindex(sorted(tabla.columns, reverse=True), axis=1)
    return tabla.apply(lambda serie: pd.to_numeric(serie, errors="coerce"))


def buscar_cuenta(tabla, nombres):
    """Devuelve una serie buscando varias denominaciones con o sin espacios."""
    if tabla.empty:
        return pd.Series(dtype="float64")
    indice = {simplificar_texto(nombre): nombre for nombre in tabla.index}
    for nombre in nombres:
        real = indice.get(simplificar_texto(nombre))
        if real is not None:
            valores = tabla.loc[real]
            if isinstance(valores, pd.DataFrame):
                valores = valores.iloc[0]
            return pd.to_numeric(valores, errors="coerce")
    return pd.Series(index=tabla.columns, dtype="float64")


def cuenta(tabla, clave):
    return buscar_cuenta(tabla, CUENTAS[clave])


def deuda_financiera(balance):
    """Prioriza deuda total y luego suma deuda corriente y de largo plazo."""
    total = cuenta(balance, "deuda_total")
    if total.notna().any():
        return total
    corta, larga = cuenta(balance, "deuda_corta"), cuenta(balance, "deuda_larga")
    return corta.add(larga, fill_value=0).where(corta.notna() | larga.notna())


def flujo_caja_libre(flujo):
    """Usa FCF de Yahoo o calcula flujo operacional + CapEx negativo."""
    libre = cuenta(flujo, "flujo_libre")
    if libre.notna().any():
        return libre
    operacional, capex = cuenta(flujo, "flujo_operacional"), cuenta(flujo, "capex")
    return operacional.add(capex, fill_value=0).where(operacional.notna() & capex.notna())


@st.cache_data(ttl=21600, show_spinner=False)
def consultar_estados_financieros(simbolo, frecuencia):
    """Descarga estados e información de mercado y los conserva seis horas."""
    instrumento = yf.Ticker(simbolo)
    sufijo = "quarterly_" if frecuencia == "Trimestral" else ""
    freq_api = "quarterly" if frecuencia == "Trimestral" else "yearly"
    errores = []

    def obtener(propiedad, metodo):
        try:
            tabla = getattr(instrumento, sufijo + propiedad)
        except Exception as error:
            errores.append(str(error))
            tabla = pd.DataFrame()
        if not isinstance(tabla, pd.DataFrame) or tabla.empty:
            try:
                tabla = getattr(instrumento, metodo)(freq=freq_api)
            except Exception as error:
                errores.append(str(error))
                tabla = pd.DataFrame()
        return preparar_estado_financiero(tabla)

    resultados = obtener("income_stmt", "get_income_stmt")
    balance = obtener("balance_sheet", "get_balance_sheet")
    flujo = obtener("cashflow", "get_cashflow")
    info = {}
    try:
        info = instrumento.get_info() or {}
    except Exception as error:
        errores.append(str(error))
        try:
            info = instrumento.info or {}
        except Exception:
            info = {}
    try:
        rapido = instrumento.fast_info
        if not info.get("marketCap"):
            info["marketCap"] = getattr(rapido, "market_cap", None)
        if not info.get("currency"):
            info["currency"] = getattr(rapido, "currency", None)
    except Exception:
        pass
    return resultados, balance, flujo, info, pd.Timestamp.now(tz="America/Santiago"), errores


def escalar_tabla(tabla, divisor):
    return tabla / divisor if not tabla.empty else tabla


def tabla_principales(tabla, definiciones, divisor, incluir_fcf=False):
    """Arma una tabla traducida solo con cuentas realmente disponibles."""
    filas = {}
    for etiqueta, clave in definiciones:
        serie = flujo_caja_libre(tabla) if incluir_fcf and clave == "flujo_libre" else cuenta(tabla, clave)
        if serie.notna().any():
            filas[etiqueta] = serie / divisor
    return pd.DataFrame(filas).T


def mostrar_tabla_financiera(tabla, divisor):
    """Muestra períodos como columnas con formato numérico legible."""
    if tabla.empty:
        st.info("No hay datos disponibles para esta tabla.")
        return
    visible = escalar_tabla(tabla, divisor).copy()
    visible.columns = [fecha.strftime("%d-%m-%Y") for fecha in visible.columns]
    visible.index.name = "Concepto"
    st.dataframe(visible.style.format("{:,.2f}", na_rep="N/D"), width="stretch")


def grafico_financiero(series, divisor, titulo, unidad):
    """Crea un gráfico solo si existe al menos una serie con datos."""
    figura = go.Figure()
    for etiqueta, serie in series:
        serie = serie.dropna().sort_index()
        if serie.empty:
            continue
        figura.add_trace(go.Bar(x=serie.index, y=serie / divisor, name=etiqueta))
    if not figura.data:
        return None
    figura.update_layout(
        title=titulo, template="plotly_white", barmode="group", height=410,
        margin=dict(l=20, r=20, t=50, b=20), xaxis_title="Período", yaxis_title=unidad,
        legend=dict(orientation="h", y=1.12), hovermode="x unified",
    )
    return figura


def valor_reciente(serie, posicion=0):
    valores = serie.dropna()
    return valores.iloc[posicion] if len(valores) > posicion else float("nan")


def division_segura(numerador, denominador, positivo_denominador=False):
    if pd.isna(numerador) or pd.isna(denominador) or denominador == 0:
        return float("nan")
    if positivo_denominador and denominador <= 0:
        return float("nan")
    return numerador / denominador


def calcular_ratios_financieros(resultados, balance, info):
    """Calcula ratios con los períodos más recientes y documenta aproximaciones."""
    neta, ingresos, ebitda = cuenta(resultados, "utilidad_neta"), cuenta(resultados, "ingresos"), cuenta(resultados, "ebitda")
    patrimonio, activos = cuenta(balance, "patrimonio"), cuenta(balance, "activos")
    deuda = deuda_financiera(balance)
    actual_neta, actual_ingresos, actual_ebitda = map(valor_reciente, [neta, ingresos, ebitda])
    actual_patrimonio, actual_activos = map(valor_reciente, [patrimonio, activos])
    anterior_patrimonio, anterior_activos = valor_reciente(patrimonio, 1), valor_reciente(activos, 1)
    aprox_roe, aprox_roa = pd.isna(anterior_patrimonio), pd.isna(anterior_activos)
    prom_patrimonio = actual_patrimonio if aprox_roe else (actual_patrimonio + anterior_patrimonio) / 2
    prom_activos = actual_activos if aprox_roa else (actual_activos + anterior_activos) / 2
    market_cap, enterprise_value = info.get("marketCap"), info.get("enterpriseValue")
    misma_moneda = not (
        info.get("financialCurrency") and info.get("currency")
        and info.get("financialCurrency") != info.get("currency")
    )
    pe_calculado = division_segura(market_cap, actual_neta, True) if misma_moneda and actual_neta > 0 else float("nan")
    return {
        "ROE": division_segura(actual_neta, prom_patrimonio),
        "ROA": division_segura(actual_neta, prom_activos),
        "Margen EBITDA": division_segura(actual_ebitda, actual_ingresos),
        "Margen neto": division_segura(actual_neta, actual_ingresos),
        "Deuda/Patrimonio": division_segura(valor_reciente(deuda), actual_patrimonio),
        "EV/EBITDA": division_segura(enterprise_value, actual_ebitda, True) if misma_moneda and actual_ebitda > 0 else float("nan"),
        "P/E calculado": pe_calculado,
        "P/E Yahoo": pd.to_numeric(info.get("trailingPE"), errors="coerce"),
        "aprox_roe": aprox_roe,
        "aprox_roa": aprox_roa,
        "monedas_compatibles": misma_moneda,
    }


def mostrar_estados_financieros(datos, tickers):
    """Construye las seis pestañas del módulo de estados y ratios."""
    empresas = datos[["ticker", "empresa"]].drop_duplicates("ticker").set_index("ticker")["empresa"].to_dict()
    st.sidebar.header("Filtros financieros")
    simbolo = st.sidebar.selectbox(
        "Empresa o ticker", tickers,
        format_func=lambda valor: f"{valor} — {empresas.get(valor, valor)}",
        key="finanzas_ticker",
    )
    frecuencia = st.sidebar.selectbox("Frecuencia", ["Anual", "Trimestral"], key="finanzas_frecuencia")
    unidades = {"Pesos": 1, "Miles": 1_000, "Millones": 1_000_000, "Miles de millones": 1_000_000_000}
    unidad = st.sidebar.selectbox("Unidad de presentación", list(unidades), index=2, key="finanzas_unidad")
    divisor = unidades[unidad]
    if st.sidebar.button("🔄 Actualizar estados financieros", key="actualizar_finanzas"):
        consultar_estados_financieros.clear()
        st.rerun()

    st.header("Estados financieros y ratios")
    try:
        with st.spinner("Consultando estados financieros..."):
            resultados, balance, flujo, info, consulta, errores = consultar_estados_financieros(simbolo, frecuencia)
    except Exception as error:
        st.error(f"No fue posible consultar Yahoo Finance: {error}")
        st.info("Los demás módulos del dashboard continúan disponibles desde la navegación lateral.")
        return

    if resultados.empty and balance.empty and flujo.empty:
        st.warning("Yahoo Finance no entregó estados financieros para este ticker.")
        return

    moneda_financiera = info.get("financialCurrency") or "No identificada"
    moneda_mercado = info.get("currency") or "No identificada"
    periodos = max(len(resultados.columns), len(balance.columns), len(flujo.columns))
    cab1, cab2, cab3, cab4 = st.columns(4)
    cab1.metric("Empresa", empresas.get(simbolo, simbolo))
    cab2.metric("Frecuencia", frecuencia)
    cab3.metric("Moneda reportada", moneda_financiera)
    cab4.metric("Períodos disponibles", periodos)
    st.caption(f"Última consulta: {consulta:%d-%m-%Y %H:%M} (hora de Chile) · Unidad: {unidad}")
    if errores and (resultados.empty or balance.empty or flujo.empty):
        st.warning("Yahoo entregó información parcial; se muestran solamente los datos disponibles.")

    es_financiera = (
        "financial" in str(info.get("sector", "")).lower()
        or "bank" in str(info.get("industry", "")).lower()
        or any(texto in empresas.get(simbolo, "").lower() for texto in ["banco", "bank", "itaú", "itau"])
    )
    if es_financiera:
        st.info("En bancos y compañías financieras, EBITDA, deuda financiera y EV/EBITDA pueden no ser métricas comparables con empresas no financieras.")

    ratios = calcular_ratios_financieros(resultados, balance, info)
    tabs = st.tabs(["Resumen", "Estado de Resultados", "Balance", "Flujo de Caja", "Ratios", "Datos originales"])

    with tabs[0]:
        st.subheader("Resumen del período más reciente")
        resumen = [
            ("Ingresos", cuenta(resultados, "ingresos"), moneda_financiera),
            ("EBITDA", cuenta(resultados, "ebitda"), moneda_financiera),
            ("Utilidad operacional", cuenta(resultados, "utilidad_operacional"), moneda_financiera),
            ("Utilidad neta", cuenta(resultados, "utilidad_neta"), moneda_financiera),
            ("Activos totales", cuenta(balance, "activos"), moneda_financiera),
            ("Patrimonio", cuenta(balance, "patrimonio"), moneda_financiera),
            ("Deuda financiera", deuda_financiera(balance), moneda_financiera),
            ("Efectivo y equivalentes", cuenta(balance, "efectivo"), moneda_financiera),
            ("Flujo operacional", cuenta(flujo, "flujo_operacional"), moneda_financiera),
            ("CapEx", cuenta(flujo, "capex"), moneda_financiera),
            ("Flujo de caja libre", flujo_caja_libre(flujo), moneda_financiera),
        ]
        columnas = st.columns(4)
        for indice, (etiqueta, serie, moneda) in enumerate(resumen):
            actual, anterior = valor_reciente(serie), valor_reciente(serie, 1)
            texto = "No disponible" if pd.isna(actual) else f"{actual/divisor:,.2f} {moneda}"
            variacion = division_segura(actual - anterior, abs(anterior))
            delta = None if pd.isna(variacion) else f"{variacion:.2%} vs. período anterior"
            columnas[indice % 4].metric(etiqueta, texto, delta)
        for etiqueta, campo in [("Capitalización bursátil", "marketCap"), ("Enterprise value", "enterpriseValue")]:
            valor = pd.to_numeric(info.get(campo), errors="coerce")
            texto = "No disponible" if pd.isna(valor) else f"{valor/divisor:,.2f} {moneda_mercado}"
            columnas[len(resumen) % 4].metric(etiqueta, texto)
            resumen.append((etiqueta, pd.Series(dtype=float), moneda_mercado))
        if moneda_financiera != "No identificada" and moneda_mercado != "No identificada" and moneda_financiera != moneda_mercado:
            st.caption(f"Los estados están en {moneda_financiera} y los valores de mercado en {moneda_mercado}; no se realizó conversión de moneda.")

    with tabs[1]:
        modo = st.radio("Conceptos a mostrar", ["Principales cuentas", "Todos los conceptos disponibles"], horizontal=True, key="modo_resultados")
        tabla = tabla_principales(resultados, PRINCIPALES_RESULTADOS, divisor) if modo == "Principales cuentas" else escalar_tabla(resultados, divisor)
        mostrar_tabla_financiera(tabla * divisor, divisor)
        figura = grafico_financiero([
            ("Ingresos", cuenta(resultados, "ingresos")), ("EBITDA", cuenta(resultados, "ebitda")),
            ("Utilidad operacional", cuenta(resultados, "utilidad_operacional")),
            ("Utilidad neta", cuenta(resultados, "utilidad_neta")),
        ], divisor, "Evolución de resultados", f"{unidad} de {moneda_financiera}")
        if figura: st.plotly_chart(figura, width="stretch")

    with tabs[2]:
        modo = st.radio("Conceptos a mostrar", ["Principales cuentas", "Todos los conceptos disponibles"], horizontal=True, key="modo_balance")
        tabla = tabla_principales(balance, PRINCIPALES_BALANCE, divisor) if modo == "Principales cuentas" else escalar_tabla(balance, divisor)
        mostrar_tabla_financiera(tabla * divisor, divisor)
        figura = grafico_financiero([
            ("Activos", cuenta(balance, "activos")), ("Pasivos", cuenta(balance, "pasivos")),
            ("Patrimonio", cuenta(balance, "patrimonio")), ("Deuda", deuda_financiera(balance)),
            ("Efectivo", cuenta(balance, "efectivo")),
        ], divisor, "Estructura financiera", f"{unidad} de {moneda_financiera}")
        if figura: st.plotly_chart(figura, width="stretch")

    with tabs[3]:
        modo = st.radio("Conceptos a mostrar", ["Principales cuentas", "Todos los conceptos disponibles"], horizontal=True, key="modo_flujo")
        tabla = tabla_principales(flujo, PRINCIPALES_FLUJO, divisor, True) if modo == "Principales cuentas" else escalar_tabla(flujo, divisor)
        mostrar_tabla_financiera(tabla * divisor, divisor)
        figura = grafico_financiero([
            ("Flujo operacional", cuenta(flujo, "flujo_operacional")), ("CapEx", cuenta(flujo, "capex")),
            ("Flujo de caja libre", flujo_caja_libre(flujo)),
        ], divisor, "Flujos de caja", f"{unidad} de {moneda_financiera}")
        if figura: st.plotly_chart(figura, width="stretch")

    with tabs[4]:
        st.subheader("Ratios del período más reciente")
        explicaciones = {
            "ROE": "Rentabilidad generada sobre el patrimonio.", "ROA": "Rentabilidad generada sobre los activos.",
            "Margen EBITDA": "Rentabilidad operacional antes de depreciación y amortización.",
            "Margen neto": "Porcentaje de los ingresos que termina como utilidad.",
            "Deuda/Patrimonio": "Relación entre deuda financiera y patrimonio.",
            "EV/EBITDA": "Valoración de la empresa respecto de su EBITDA.", "P/E": "Precio pagado por cada unidad de utilidad.",
        }
        claves = ["ROE", "ROA", "Margen EBITDA", "Margen neto", "Deuda/Patrimonio", "EV/EBITDA"]
        columnas = st.columns(4)
        for indice, clave in enumerate(claves):
            valor = ratios[clave]
            texto = "N/D" if pd.isna(valor) else (f"{valor:.2%}" if clave in ["ROE", "ROA", "Margen EBITDA", "Margen neto"] else f"{valor:.2f}x")
            with columnas[indice % 4]:
                st.metric(clave, texto); st.caption(explicaciones[clave])
        pe_calc, pe_yahoo = ratios["P/E calculado"], ratios["P/E Yahoo"]
        pe = pe_calc if pd.notna(pe_calc) else pe_yahoo
        origen_pe = "Calculado" if pd.notna(pe_calc) else ("Yahoo trailingPE" if pd.notna(pe_yahoo) else "No disponible")
        comparacion_pe = (
            f" · Yahoo trailingPE: {pe_yahoo:.2f}x" if pd.notna(pe_yahoo) else ""
        )
        with columnas[len(claves) % 4]:
            st.metric("P/E", "N/D" if pd.isna(pe) else f"{pe:.2f}x"); st.caption(f"{explicaciones['P/E']} Origen: {origen_pe}{comparacion_pe}.")
        if ratios["aprox_roe"] or ratios["aprox_roa"]:
            st.caption("Aproximación: al faltar un período anterior se utilizó el saldo más reciente para el promedio de activos o patrimonio.")
        if not ratios["monedas_compatibles"]:
            st.warning("EV/EBITDA y P/E calculado se muestran como N/D porque los estados y los datos de mercado están en monedas diferentes.")
        st.warning("Los ratios dependen de la disponibilidad, clasificación y moneda de los datos entregados por Yahoo Finance. Deben validarse con los estados financieros oficiales antes de tomar decisiones de inversión.")

    with tabs[5]:
        for titulo, tabla, archivo in [
            ("Estado de Resultados", resultados, "estado_resultados"), ("Balance", balance, "balance"),
            ("Flujo de Caja", flujo, "flujo_caja"),
        ]:
            st.subheader(titulo); mostrar_tabla_financiera(tabla, 1)
            st.download_button(f"⬇️ Descargar {titulo} en CSV", tabla.rename_axis("Concepto").reset_index().to_csv(index=False).encode("utf-8-sig"), f"{archivo}_{simbolo}_{frecuencia}.csv", "text/csv", key=f"descarga_{archivo}")
        tabla_ratios = pd.DataFrame({"Ratio": ["ROE", "ROA", "Margen EBITDA", "Margen neto", "Deuda/Patrimonio", "EV/EBITDA", "P/E calculado", "P/E Yahoo"], "Valor": [ratios[k] for k in ["ROE", "ROA", "Margen EBITDA", "Margen neto", "Deuda/Patrimonio", "EV/EBITDA", "P/E calculado", "P/E Yahoo"]]})
        st.download_button("⬇️ Descargar tabla de ratios en CSV", tabla_ratios.to_csv(index=False).encode("utf-8-sig"), f"ratios_{simbolo}_{frecuencia}.csv", "text/csv", key="descarga_ratios")


# -----------------------------------------------------------------------------
# MERCADO, NAVEGACIÓN Y CARGA DEL UNIVERSO
# -----------------------------------------------------------------------------
st.sidebar.header("Mercado")
mercado = st.sidebar.selectbox("Mercado", list(MERCADOS), key="mercado_seleccionado")
st.sidebar.header("Navegación")
seccion = st.sidebar.radio(
    "Sección del dashboard",
    ["Análisis individual", "Comparador de acciones", "Noticias", "Estados financieros"],
    key="seccion_dashboard",
)

st.title("📈 Investment Dashboard")
st.caption(f"Mercado seleccionado: {mercado}")

if mercado == MERCADO_IPSA:
    if "actualizacion_comprobada" not in st.session_state:
        with st.spinner("Comprobando si existen precios más recientes del IPSA..."):
            st.session_state["aviso_actualizacion"] = actualizar_excel_si_es_necesario()
        st.session_state["actualizacion_comprobada"] = True
    if st.session_state.get("aviso_actualizacion"):
        st.warning(st.session_state["aviso_actualizacion"] + " Se usarán los últimos datos disponibles.")
    if not RUTA_EXCEL.exists():
        mostrar_error_y_detener("No se encontró precios_ipsa.xlsx.", "El mercado S&P 500 sigue disponible desde el selector lateral.")
    try:
        datos = cargar_datos(str(RUTA_EXCEL), RUTA_EXCEL.stat().st_mtime)
        universo, aviso_universo = obtener_universo(mercado, str(RUTA_EXCEL))
    except Exception as error:
        mostrar_error_y_detener("No fue posible cargar los datos del IPSA.", str(error))
else:
    nonce_universo = st.session_state.get("nonce_universo_sp500", 0)
    if st.sidebar.button("🔄 Actualizar composición del índice", key="actualizar_composicion"):
        obtener_universo_sp500.clear()
        st.session_state["nonce_universo_sp500"] = nonce_universo + 1
        st.rerun()
    with st.spinner("Cargando la composición vigente del S&P 500..."):
        universo, aviso_universo = obtener_universo(mercado, forzar=nonce_universo)
    datos = pd.DataFrame(columns=["fecha", "ticker", "cierre", "empresa", "volumen"])

if aviso_universo:
    st.warning(aviso_universo)
fecha_composicion = universo["fecha_composicion"].iloc[0] if not universo.empty else "No identificada"
st.sidebar.caption(f"Composición actualizada: {fecha_composicion} · {len(universo)} acciones")

universo_filtrado = universo.copy()
if mercado == MERCADO_SP500:
    st.sidebar.header("Filtros del S&P 500")
    sectores = ["Todos los sectores"] + sorted(universo["sector"].dropna().unique().tolist())
    sector = st.sidebar.selectbox("Sector", sectores, key="filtro_sector")
    if sector != "Todos los sectores":
        universo_filtrado = universo_filtrado[universo_filtrado["sector"] == sector]
    industrias = ["Todas las industrias"] + sorted(universo_filtrado["industria"].dropna().unique().tolist())
    industria = st.sidebar.selectbox("Industria", industrias, key="filtro_industria")
    if industria != "Todas las industrias":
        universo_filtrado = universo_filtrado[universo_filtrado["industria"] == industria]
    busqueda = st.sidebar.text_input("Buscar por empresa o ticker", key="filtro_busqueda").strip()
    if busqueda:
        mascara = universo_filtrado["empresa"].str.contains(busqueda, case=False, na=False) | universo_filtrado["ticker"].str.contains(busqueda, case=False, na=False)
        universo_filtrado = universo_filtrado[mascara]

tickers = sorted(universo_filtrado["ticker"].dropna().unique().tolist())
if not tickers:
    st.warning("Los filtros no dejaron empresas disponibles. Ajusta sector, industria o búsqueda.")
    st.stop()

# Los módulos reciben el mismo universo, independientemente del origen de precios.
datos_catalogo = universo_filtrado[["ticker", "empresa", "sector", "industria", "mercado", "moneda"]].copy()

if seccion == "Comparador de acciones":
    mostrar_comparador(datos, tickers, mercado, universo_filtrado)
    st.stop()
if seccion == "Noticias":
    mostrar_noticias(datos_catalogo, tickers, mercado)
    st.stop()
if seccion == "Estados financieros":
    mostrar_estados_financieros(datos_catalogo, tickers)
    st.stop()


# -----------------------------------------------------------------------------
# MENÚ LATERAL
# -----------------------------------------------------------------------------
st.sidebar.header("Filtros del análisis")
ticker_seleccionado = st.sidebar.selectbox("Acción seleccionada", tickers)
metadata = universo_filtrado[universo_filtrado["ticker"] == ticker_seleccionado].iloc[0]
if mercado == MERCADO_IPSA:
    fecha_minima = datos[datos["ticker"] == ticker_seleccionado]["fecha"].min().date()
    fecha_maxima = datos[datos["ticker"] == ticker_seleccionado]["fecha"].max().date()
else:
    fecha_maxima = pd.Timestamp.today().date()
    fecha_minima = (pd.Timestamp.today() - pd.DateOffset(years=5)).date()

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

if st.sidebar.button("🔄 Actualizar precios", key="actualizar_precios_individual"):
    if mercado == MERCADO_IPSA:
        with st.spinner("Actualizando precios del IPSA..."):
            st.session_state["aviso_actualizacion"] = actualizar_excel_si_es_necesario(forzar=True)
            cargar_datos.clear()
        st.rerun()
    st.session_state["nonce_precios_individual"] = st.session_state.get("nonce_precios_individual", 0) + 1
nonce_precios = st.session_state.get("nonce_precios_individual", 0)

# Para S&P 500 se solicita solo la acción elegida. Se agrega historial previo
# suficiente para que las medias móviles no comiencen artificialmente vacías.
inicio_descarga = pd.Timestamp(fecha_inicial) - pd.Timedelta(days=int(media_larga) * 2)
inicio_descarga = max(inicio_descarga, pd.Timestamp(fecha_minima)).date()
with st.spinner(f"Cargando precios de {ticker_seleccionado}..."):
    historial_completo, fallidos = obtener_precios(
        mercado, [ticker_seleccionado], inicio_descarga, fecha_final, datos, nonce_precios
    )
if historial_completo.empty:
    mostrar_error_y_detener(
        f"No se obtuvieron precios para {ticker_seleccionado}.",
        "Yahoo Finance puede estar limitando temporalmente las consultas. Intenta actualizar nuevamente.",
    )
historial_completo["empresa"] = metadata["empresa"]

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

# Benchmark opcional. Para Estados Unidos se usa el índice ^GSPC explícitamente.
benchmark = MERCADOS[mercado]["benchmark"]
comparar_indice = st.sidebar.checkbox(
    f"Comparar con {'S&P 500 (^GSPC)' if mercado == MERCADO_SP500 else 'IPSA'}",
    value=False,
    disabled=mercado == MERCADO_IPSA,
)
if mercado == MERCADO_IPSA:
    st.sidebar.info("La comparación con el IPSA estará disponible cuando el Excel incluya la serie del índice.")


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
moneda_precio = metadata.get("moneda", MERCADOS[mercado]["moneda"])

st.subheader(nombre_empresa)
st.caption(
    f"Ticker: {ticker_seleccionado} · Mercado: {mercado} · Moneda: {moneda_precio} · "
    f"Sector: {metadata.get('sector', 'No disponible')} · Industria: {metadata.get('industria', 'No disponible')} · "
    f"Última fecha: {filtrados['fecha'].max():%d-%m-%Y}"
)

fila1 = st.columns(4)
fila1[0].metric("Último precio", formato_precio(ultimo_precio, moneda_precio))
fila1[1].metric("Retorno del período", f"{retorno_periodo:.2%}")
fila1[2].metric("Máximo del período", formato_precio(filtrados["cierre"].max(), moneda_precio))
fila1[3].metric("Mínimo del período", formato_precio(filtrados["cierre"].min(), moneda_precio))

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

if comparar_indice and mercado == MERCADO_SP500:
    with st.spinner("Cargando benchmark S&P 500 (^GSPC)..."):
        indice, _ = descargar_precios_yahoo(
            (benchmark,), str(fecha_inicial), str(fecha_final), nonce_precios
        )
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
                x=indice["fecha"], y=indice["base_100"], name="S&P 500 ^GSPC (base 100)",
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
    yaxis_title=f"Precio ({moneda_precio})",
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
    f"Fuente: {MERCADOS[mercado]['fuente_precios']} · Los datos provienen de fuentes externas "
    "y deben validarse antes de tomar decisiones de inversión."
)
