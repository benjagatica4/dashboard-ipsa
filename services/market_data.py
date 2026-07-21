"""Capa común de universos y precios para IPSA y S&P 500."""

from io import StringIO
from pathlib import Path

import pandas as pd
import requests
import streamlit as st
import yfinance as yf

from config.markets import MERCADO_IPSA, MERCADO_SP500


URL_SP500 = "https://en.wikipedia.org/wiki/List_of_S%26P_500_companies"
RUTA_BASE = Path(__file__).resolve().parents[1]
RUTA_RESPALDO_SP500 = RUTA_BASE / "data" / "sp500_components.csv"


def normalizar_simbolo_yahoo(simbolo, mercado):
    """Adapta símbolos conocidos sin alterar indiscriminadamente otros mercados."""
    simbolo = str(simbolo).strip().upper()
    if mercado == MERCADO_SP500 and "." in simbolo:
        # Yahoo representa clases estadounidenses como BRK-B y BF-B.
        partes = simbolo.split(".")
        if len(partes) == 2 and all(partes):
            return "-".join(partes)
    return simbolo


def _normalizar_universo_sp500(tabla, fecha_actualizacion, fuente):
    columnas = {
        "Symbol": "ticker_original",
        "Security": "empresa",
        "GICS Sector": "sector",
        "GICS Sub-Industry": "industria",
    }
    tabla = tabla.rename(columns=columnas)
    requeridas = list(columnas.values())
    if not set(requeridas).issubset(tabla.columns):
        raise ValueError("La fuente del S&P 500 cambió sus columnas.")
    universo = tabla[requeridas].dropna(subset=["ticker_original", "empresa"]).copy()
    universo["ticker"] = universo["ticker_original"].map(
        lambda valor: normalizar_simbolo_yahoo(valor, MERCADO_SP500)
    )
    universo["mercado"] = MERCADO_SP500
    universo["moneda"] = "USD"
    universo["fecha_composicion"] = str(fecha_actualizacion)
    universo["fuente_universo"] = fuente
    return universo.drop_duplicates("ticker").sort_values("ticker").reset_index(drop=True)


@st.cache_data(ttl=86400, show_spinner=False)
def obtener_universo_sp500(forzar=0):
    """Consulta la composición y usa el CSV completo local ante cualquier fallo."""
    del forzar
    try:
        respuesta = requests.get(
            URL_SP500,
            headers={"User-Agent": "InvestmentDashboard/1.0 (educational project)"},
            timeout=20,
        )
        respuesta.raise_for_status()
        tablas = pd.read_html(StringIO(respuesta.text), attrs={"id": "constituents"})
        if not tablas:
            raise ValueError("No se encontró la tabla de componentes.")
        return _normalizar_universo_sp500(
            tablas[0], pd.Timestamp.today().date(), "Wikipedia (consulta diaria)"
        ), None
    except Exception as error:
        respaldo = pd.read_csv(RUTA_RESPALDO_SP500)
        fecha = respaldo.get("fecha_composicion", pd.Series(["No identificada"])).iloc[0]
        universo = _normalizar_universo_sp500(respaldo, fecha, "Respaldo local")
        return universo, f"No se pudo actualizar la composición; se usa el respaldo local. Motivo: {error}"


def obtener_universo_ipsa(ruta_excel):
    """Obtiene ticker y empresa del Excel que ya utiliza el proyecto."""
    try:
        empresas = pd.read_excel(ruta_excel, sheet_name="Empresas IPSA", engine="openpyxl")
        mapa = {str(c).lower().strip(): c for c in empresas.columns}
        ticker_col = next(c for k, c in mapa.items() if "ticker" in k or "símbolo" in k)
        empresa_col = next(c for k, c in mapa.items() if "empresa" in k or "nombre" in k)
        universo = empresas[[ticker_col, empresa_col]].rename(
            columns={ticker_col: "ticker", empresa_col: "empresa"}
        )
    except Exception:
        precios = pd.read_excel(ruta_excel, sheet_name="Precios", engine="openpyxl")
        universo = precios[["Ticker", "Nombre de la empresa"]].drop_duplicates().rename(
            columns={"Ticker": "ticker", "Nombre de la empresa": "empresa"}
        )
    universo["ticker_original"] = universo["ticker"]
    universo["sector"] = "No disponible"
    universo["industria"] = "No disponible"
    universo["mercado"] = MERCADO_IPSA
    universo["moneda"] = "CLP"
    universo["fecha_composicion"] = pd.Timestamp.fromtimestamp(Path(ruta_excel).stat().st_mtime).date().isoformat()
    universo["fuente_universo"] = "precios_ipsa.xlsx"
    return universo.sort_values("ticker").reset_index(drop=True)


def obtener_universo(mercado, ruta_excel=None, forzar=0):
    if mercado == MERCADO_SP500:
        return obtener_universo_sp500(forzar)
    return obtener_universo_ipsa(ruta_excel), None


@st.cache_data(ttl=3600, show_spinner=False)
def descargar_precios_yahoo(tickers, fecha_inicio, fecha_fin, forzar=0):
    """Descarga únicamente los tickers y el rango solicitados."""
    del forzar
    tablas, fallidos = [], []
    fin_exclusivo = (pd.Timestamp(fecha_fin) + pd.Timedelta(days=1)).strftime("%Y-%m-%d")
    for ticker in tuple(tickers):
        try:
            tabla = yf.download(
                ticker, start=str(fecha_inicio), end=fin_exclusivo,
                auto_adjust=False, progress=False, threads=False, timeout=30,
            )
            if tabla.empty:
                fallidos.append(ticker)
                continue
            if isinstance(tabla.columns, pd.MultiIndex):
                tabla.columns = tabla.columns.get_level_values(0)
            tabla = tabla.reset_index().rename(columns={
                "Date": "fecha", "Open": "apertura", "High": "maximo",
                "Low": "minimo", "Close": "cierre", "Adj Close": "cierre_ajustado",
                "Volume": "volumen",
            })
            tabla["ticker"] = ticker
            tablas.append(tabla)
        except Exception:
            fallidos.append(ticker)
    if not tablas:
        return pd.DataFrame(), fallidos
    datos = pd.concat(tablas, ignore_index=True)
    datos["fecha"] = pd.to_datetime(datos["fecha"], errors="coerce").dt.tz_localize(None)
    return datos.sort_values(["ticker", "fecha"]).reset_index(drop=True), fallidos


def obtener_precios(mercado, tickers, fecha_inicio, fecha_fin, datos_ipsa=None, forzar=0):
    """Oculta a los módulos si el origen es Excel o Yahoo Finance."""
    tickers = tuple(tickers)
    if mercado == MERCADO_IPSA:
        datos = datos_ipsa[datos_ipsa["ticker"].isin(tickers)].copy()
        inicio, fin = pd.Timestamp(fecha_inicio), pd.Timestamp(fecha_fin)
        return datos[datos["fecha"].between(inicio, fin)], []
    return descargar_precios_yahoo(tickers, fecha_inicio, fecha_fin, forzar)

