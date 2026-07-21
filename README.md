# Investment Dashboard

Plataforma multimercado desarrollada con Python y Streamlit para estudiar acciones
de **Chile — IPSA** y **Estados Unidos — S&P 500** desde una sola aplicación.

## Módulos

- **Análisis individual:** precios, medias móviles, retorno, volatilidad, drawdown,
  volumen, tabla y descarga CSV.
- **Comparador de acciones:** entre 2 y 6 empresas del mismo mercado, base 100,
  retornos, Sharpe Ratio, drawdown, correlaciones y ranking.
- **Noticias:** titulares recientes, filtros, imágenes y enlaces a sus fuentes.
- **Estados financieros:** resultados, balance, flujo de caja, ratios y descargas.

## Mercados y fuentes

### Chile — IPSA

La composición y los precios se leen desde `precios_ipsa.xlsx`. El archivo se
actualiza mediante `descargar_ipsa.py` y Yahoo Finance.

### Estados Unidos — S&P 500

La composición se consulta diariamente desde la tabla pública de Wikipedia y se
respalda con `data/sp500_components.csv`. Los símbolos con clases se adaptan al
formato de Yahoo Finance, por ejemplo `BRK.B` a `BRK-B`.

Los precios del S&P 500 se descargan desde Yahoo Finance **bajo demanda**. La
aplicación nunca descarga las aproximadamente 500 acciones al arrancar: solicita
solo la acción elegida o las 2–6 seleccionadas en el comparador.

## Arquitectura

```text
dashboard_ipsa.py          Punto de entrada de Streamlit y módulos visuales
config/
  markets.py               Configuración de mercados, monedas y benchmarks
services/
  market_data.py           Capa común de universos y precios
data/
  sp500_components.csv     Respaldo local de la composición del S&P 500
descargar_ipsa.py          Actualización de precios del IPSA
precios_ipsa.xlsx          Fuente local del mercado chileno
requirements.txt           Dependencias reproducibles
```

La capa `services/market_data.py` oculta a la interfaz si los precios proceden del
Excel local o de Yahoo Finance. Esto permite agregar otras fuentes o mercados sin
duplicar los módulos del dashboard.

## Caché y actualización

- Composición del S&P 500: 24 horas.
- Precios históricos de Yahoo Finance: 1 hora.
- Noticias: 30 minutos.
- Estados financieros: 6 horas.

Los botones de actualización invalidan solamente el tipo de información asociado.
La actualización es bajo demanda: ocurre al entrar, cambiar ticker o rango, vencer
la caché o presionar el botón correspondiente. No depende de que un computador
personal permanezca encendido.

## Ejecución local

Se recomienda Python 3.9 o superior.

```bash
python3 -m pip install -r requirements.txt
python3 -m streamlit run dashboard_ipsa.py
```

Después abre `http://localhost:8501`. Para detener el servidor, presiona
`Control + C` en la terminal.

## Streamlit Community Cloud

El punto de entrada continúa siendo `dashboard_ipsa.py`, por lo que el despliegue
existente no necesita cambiar de archivo. En un despliegue nuevo:

1. Conecta el repositorio en [share.streamlit.io](https://share.streamlit.io/).
2. Selecciona la rama `main`.
3. Indica `dashboard_ipsa.py` como archivo principal.
4. Presiona **Deploy**.

## Limitaciones

- Yahoo Finance y la fuente de componentes pueden sufrir retrasos, cambios de
  estructura o límites temporales.
- La composición de respaldo refleja la fecha indicada dentro del CSV.
- No se convierten monedas automáticamente.
- Las comparaciones se realizan solo entre acciones del mismo mercado.
- Los ratios financieros dependen de la clasificación disponible en Yahoo.
- Los resultados son educativos y no constituyen recomendaciones de inversión.

Los datos provienen de fuentes externas y deben validarse antes de tomar decisiones
de inversión.
