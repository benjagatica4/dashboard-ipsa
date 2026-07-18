# Dashboard S&P IPSA

Dashboard interactivo desarrollado con Python y Streamlit para analizar precios
históricos de las acciones que componen el índice S&P IPSA de Chile.

## Funcionalidades

- Selección de acción y rango de fechas.
- Medias móviles configurables.
- Precio, retorno, volatilidad anualizada y drawdown.
- Gráficos interactivos de precio, retorno acumulado, volumen y drawdown.
- Tabla con los últimos registros y descarga en formato CSV.
- Actualización automática desde Yahoo Finance cuando el Excel está desactualizado.
- Continuidad con los últimos datos disponibles si Yahoo Finance no responde.

## Archivos principales

- `dashboard_ipsa.py`: aplicación interactiva de Streamlit.
- `descargar_ipsa.py`: descarga y guarda los precios desde Yahoo Finance.
- `precios_ipsa.xlsx`: datos usados por el dashboard.
- `precios_ipsa.csv`: copia de los precios en formato CSV.
- `requirements.txt`: dependencias necesarias para ejecutar el proyecto.

## Ejecución local

Se necesita Python 3.9 o superior.

1. Instala las dependencias:

   ```bash
   python3 -m pip install -r requirements.txt
   ```

2. Inicia el dashboard:

   ```bash
   python3 -m streamlit run dashboard_ipsa.py
   ```

3. Abre en el navegador:

   ```text
   http://localhost:8501
   ```

Para detener el servidor, presiona `Control + C` en la terminal.

## Actualizar los precios manualmente

```bash
python3 descargar_ipsa.py
```

El dashboard también comprueba automáticamente si existen datos más recientes y,
cuando corresponde, ejecuta el descargador antes de mostrar los gráficos.

## Publicación en Streamlit Community Cloud

1. Entra en [share.streamlit.io](https://share.streamlit.io/).
2. Conecta tu cuenta de GitHub.
3. Selecciona este repositorio y la rama `main`.
4. Usa `dashboard_ipsa.py` como archivo principal.
5. Presiona **Deploy**.

La aplicación recibirá una dirección pública terminada en `.streamlit.app`.

## Aviso

La información se presenta con fines educativos y no constituye una recomendación
de inversión. Los datos dependen de la disponibilidad de Yahoo Finance.

