"""Descarga precios históricos de las acciones que componen el S&P IPSA.

Primera versión sencilla y comentada para ejecutar desde VS Code.
"""

from io import StringIO
import os
from pathlib import Path

import pandas as pd
import requests
import yfinance as yf


# -----------------------------------------------------------------------------
# CONFIGURACIÓN DEL PERIODO
# -----------------------------------------------------------------------------
# "fechas" cumple la solicitud: desde 01-01-2025 hasta 01-07-2026, inclusive.
# Para descargar los últimos años, cambia MODO_PERIODO a "años" y modifica
# CANTIDAD_ANOS a 1, 3, 5 o 10.
MODO_PERIODO = "fechas"
CANTIDAD_ANOS = 5
FECHA_INICIO_FIJA = "2025-01-01"
FECHA_FIN_FIJA = "2026-07-01"

# El dashboard activa esta variable solo cuando necesita actualizar el Excel.
# Así se conserva el rango fijo cuando este archivo se ejecuta manualmente.
ACTUALIZAR_HASTA_HOY = os.getenv("IPSA_ACTUALIZAR_HASTA_HOY") == "1"

if ACTUALIZAR_HASTA_HOY:
    FECHA_INICIO = FECHA_INICIO_FIJA
    FECHA_FIN_INCLUSIVE = pd.Timestamp.today().normalize().strftime("%Y-%m-%d")
elif MODO_PERIODO == "años":
    FECHA_FIN_INCLUSIVE = pd.Timestamp.today().normalize()
    FECHA_INICIO = (FECHA_FIN_INCLUSIVE - pd.DateOffset(years=CANTIDAD_ANOS)).strftime(
        "%Y-%m-%d"
    )
    FECHA_FIN_INCLUSIVE = FECHA_FIN_INCLUSIVE.strftime("%Y-%m-%d")
else:
    FECHA_INICIO = FECHA_INICIO_FIJA
    FECHA_FIN_INCLUSIVE = FECHA_FIN_FIJA

# Yahoo interpreta "end" como una fecha no incluida. Por eso se suma un día.
FECHA_FIN_YAHOO = (
    pd.Timestamp(FECHA_FIN_INCLUSIVE) + pd.Timedelta(days=1)
).strftime("%Y-%m-%d")

URL_COMPONENTES = "https://es.finance.yahoo.com/quote/%5EIPSA/components/"
CARPETA_SALIDA = Path(__file__).resolve().parent


# Lista de respaldo vigente en 2026. Solo se usa si Yahoo no entrega la tabla.
# Los símbolos de la Bolsa de Santiago terminan en ".SN" dentro de Yahoo Finance.
EMPRESAS_RESPALDO = [
    ("AGUAS-A.SN", "Aguas Andinas S.A., Serie A"),
    ("CHILE.SN", "Banco de Chile"),
    ("BCI.SN", "Banco de Crédito e Inversiones"),
    ("ITAUCL.SN", "Banco Itaú Chile"),
    ("BSANTANDER.SN", "Banco Santander-Chile"),
    ("CAP.SN", "CAP S.A."),
    ("CENCOSUD.SN", "Cencosud S.A."),
    ("CENCOMALLS.SN", "Cencosud Shopping S.A."),
    ("COLBUN.SN", "Colbún S.A."),
    ("CCU.SN", "Compañía Cervecerías Unidas S.A."),
    ("VAPORES.SN", "Compañía Sud Americana de Vapores S.A."),
    ("ANDINA-B.SN", "Embotelladora Andina S.A., Serie B"),
    ("ENTEL.SN", "Empresa Nacional de Telecomunicaciones S.A."),
    ("CMPC.SN", "Empresas CMPC S.A."),
    ("COPEC.SN", "Empresas Copec S.A."),
    ("ENELAM.SN", "Enel Américas S.A."),
    ("ENELCHILE.SN", "Enel Chile S.A."),
    ("ECL.SN", "Engie Energía Chile S.A."),
    ("FALABELLA.SN", "Falabella S.A."),
    ("IAM.SN", "Inversiones Aguas Metropolitanas S.A."),
    ("ILC.SN", "Inversiones La Construcción S.A."),
    ("LTM.SN", "LATAM Airlines Group S.A."),
    ("PARAUCO.SN", "Parque Arauco S.A."),
    ("MALLPLAZA.SN", "Plaza S.A."),
    ("QUINENCO.SN", "Quiñenco S.A."),
    ("RIPLEY.SN", "Ripley Corp S.A."),
    ("SALFACORP.SN", "Salfacorp S.A."),
    ("SMU.SN", "SMU S.A."),
    ("SQM-B.SN", "Sociedad Química y Minera de Chile S.A., Serie B"),
    ("CONCHATORO.SN", "Viña Concha y Toro S.A."),
]


def obtener_componentes_ipsa():
    """Intenta leer ticker y nombre desde Yahoo; si falla, usa el respaldo."""
    print("Buscando los componentes actuales del IPSA en Yahoo Finance...")

    try:
        encabezados = {"User-Agent": "Mozilla/5.0"}
        respuesta = requests.get(URL_COMPONENTES, headers=encabezados, timeout=20)
        respuesta.raise_for_status()
        tablas = pd.read_html(StringIO(respuesta.text))

        for tabla in tablas:
            # Yahoo puede mostrar los encabezados en español o en inglés.
            columnas = {str(col).strip().lower(): col for col in tabla.columns}
            col_ticker = next(
                (original for texto, original in columnas.items()
                 if "símbolo" in texto or "symbol" in texto),
                None,
            )
            col_nombre = next(
                (original for texto, original in columnas.items()
                 if "nombre" in texto or "company name" in texto),
                None,
            )

            if col_ticker is not None and col_nombre is not None:
                empresas = tabla[[col_ticker, col_nombre]].copy()
                empresas.columns = ["Ticker", "Nombre de la empresa"]
                empresas = empresas.dropna().drop_duplicates("Ticker")
                empresas["Ticker"] = empresas["Ticker"].astype(str).str.strip()
                empresas["Nombre de la empresa"] = (
                    empresas["Nombre de la empresa"].astype(str).str.strip()
                )
                if not empresas.empty:
                    print(f"Yahoo entregó {len(empresas)} componentes.")
                    return empresas, "Yahoo Finance"

        raise ValueError("Yahoo no mostró una tabla con símbolo y nombre.")

    except Exception as error:
        print("\nAVISO: no fue posible obtener automáticamente los componentes.")
        print(f"Motivo: {error}")
        print("El programa continuará con la lista alternativa incluida en el código.\n")
        empresas = pd.DataFrame(
            EMPRESAS_RESPALDO, columns=["Ticker", "Nombre de la empresa"]
        )
        return empresas, "lista de respaldo"


def descargar_precios(empresas):
    """Descarga cada acción por separado y continúa si una de ellas falla."""
    tablas_precios = []
    correctas = []
    fallidas = []

    for numero, empresa in empresas.reset_index(drop=True).iterrows():
        ticker = empresa["Ticker"]
        nombre = empresa["Nombre de la empresa"]
        print(f"[{numero + 1}/{len(empresas)}] Descargando {ticker} - {nombre}...")

        try:
            datos = yf.download(
                ticker,
                start=FECHA_INICIO,
                end=FECHA_FIN_YAHOO,
                auto_adjust=False,
                progress=False,
                threads=False,
                timeout=30,
            )

            if datos.empty:
                raise ValueError("Yahoo no devolvió precios")

            # Algunas versiones de yfinance crean columnas de dos niveles.
            if isinstance(datos.columns, pd.MultiIndex):
                datos.columns = datos.columns.get_level_values(0)

            datos = datos.reset_index()
            traduccion = {
                "Date": "Fecha",
                "Open": "Apertura",
                "High": "Máximo",
                "Low": "Mínimo",
                "Close": "Cierre",
                "Adj Close": "Cierre ajustado",
                "Volume": "Volumen",
            }
            datos = datos.rename(columns=traduccion)

            # Si Yahoo no entrega cierre ajustado, se conserva la columna vacía.
            if "Cierre ajustado" not in datos.columns:
                datos["Cierre ajustado"] = pd.NA

            datos["Ticker"] = ticker
            datos["Nombre de la empresa"] = nombre
            columnas_finales = [
                "Fecha", "Apertura", "Máximo", "Mínimo", "Cierre",
                "Cierre ajustado", "Volumen", "Ticker", "Nombre de la empresa",
            ]
            tablas_precios.append(datos[columnas_finales])
            correctas.append(ticker)

        except Exception as error:
            print(f"    ERROR en {ticker}: {error}. Se continúa con la siguiente.")
            fallidas.append(ticker)

    if not tablas_precios:
        raise RuntimeError("No se pudo descargar información para ningún ticker.")

    precios = pd.concat(tablas_precios, ignore_index=True)
    precios["Fecha"] = pd.to_datetime(precios["Fecha"]).dt.tz_localize(None)
    precios = precios.sort_values(["Ticker", "Fecha"]).reset_index(drop=True)
    return precios, correctas, fallidas


def guardar_archivos(precios, empresas):
    """Crea un CSV y un Excel con dos hojas en la carpeta del programa."""
    ruta_csv = CARPETA_SALIDA / "precios_ipsa.csv"
    ruta_excel = CARPETA_SALIDA / "precios_ipsa.xlsx"

    empresas = empresas.sort_values("Ticker").reset_index(drop=True)
    precios.to_csv(ruta_csv, index=False, encoding="utf-8-sig")

    with pd.ExcelWriter(ruta_excel, engine="openpyxl") as escritor:
        precios.to_excel(escritor, sheet_name="Precios", index=False)
        empresas.to_excel(escritor, sheet_name="Empresas IPSA", index=False)

        # Pequeñas mejoras de lectura sin complicar el programa.
        for hoja in escritor.book.worksheets:
            hoja.freeze_panes = "A2"
            hoja.auto_filter.ref = hoja.dimensions

    return ruta_csv, ruta_excel


def main():
    """Coordina todos los pasos del programa."""
    print("=" * 65)
    print("DESCARGA DE PRECIOS HISTÓRICOS DEL S&P IPSA")
    print(f"Periodo: {FECHA_INICIO} a {FECHA_FIN_INCLUSIVE} (inclusive)")
    print("=" * 65)

    empresas, fuente = obtener_componentes_ipsa()
    precios, correctas, fallidas = descargar_precios(empresas)
    ruta_csv, ruta_excel = guardar_archivos(precios, empresas)

    print("\n" + "=" * 65)
    print("RESUMEN FINAL")
    print(f"Fuente de componentes: {fuente}")
    print(f"Acciones correctas ({len(correctas)}): {', '.join(correctas)}")
    print(f"Acciones fallidas ({len(fallidas)}): {', '.join(fallidas) or 'Ninguna'}")
    print(f"Filas guardadas: {len(precios):,}")
    print(f"CSV:   {ruta_csv}")
    print(f"Excel: {ruta_excel}")
    print("=" * 65)


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"\nEl programa no pudo finalizar: {error}")
        raise SystemExit(1)
