"""Definiciones de los mercados disponibles."""

MERCADO_IPSA = "Chile — IPSA"
MERCADO_SP500 = "Estados Unidos — S&P 500"

MERCADOS = {
    MERCADO_IPSA: {
        "codigo": "IPSA",
        "moneda": "CLP",
        "zona_horaria": "America/Santiago",
        "benchmark": "^IPSA",
        "fuente_precios": "precios_ipsa.xlsx",
    },
    MERCADO_SP500: {
        "codigo": "SP500",
        "moneda": "USD",
        "zona_horaria": "America/New_York",
        "benchmark": "^GSPC",
        "fuente_precios": "Yahoo Finance bajo demanda",
    },
}

