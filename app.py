# =============================================================================
#  SEGUIMIENTO DE ÍNDICES DE DESASTRES - PERÚ
#
#  Páginas:
#    /                     Portada (4 botones)
#    /indices-mensuales    Índices climáticos mensuales      <- ICEM.xlsx
#    /indice-desastres     Índice de Desastres (ID)          <- IRD_RESULTADO.xlsx
#    /inform-risk          Índice INFORM Risk                <- inform.xlsx
#    /latam                Estadísticas de América Latina    <- EMDAT_LATAM.xlsx
#    /estimacion-costos    Estimación de costos de desastres    <- BASE_FEN_CONSOLIDADA.xlsx
#    /pronostico-climatico Pronóstico climático (SENAMHI)    <- se lee solo de la web del SENAMHI
#                                                             (respaldo: senamhi_pronostico_nacional_2.xlsx)
#  Archivos junto a app.py: ICEM.xlsx, IRD_RESULTADO.xlsx, inform.xlsx, EMDAT_LATAM.xlsx,
#                           BASE_FEN_CONSOLIDADA.xlsx, senamhi_pronostico_nacional_2.xlsx, portada.jpg
#                           y (opcional) fen_cache.pkl
#  En Render, comando de inicio:  gunicorn app:server --preload --timeout 180
#
#  Pega todo en UNA celda de JupyterLab y ejecútala. Se abre en: http://127.0.0.1:8050
#  Librerías (una sola vez, en otra celda):
#      !pip install -U dash plotly pandas openpyxl
#
#  Secciones:
#    1. CONFIGURACIÓN   -> archivos, colores, textos y definiciones (cambia aquí)
#         1.1 General   1.2 Portada   1.3 Índices climáticos   1.4 Índice de Desastres (ID)
#         1.5 INFORM Risk   1.6 América Latina   1.7 Estimación de costos   1.8 Pronóstico climático
#         1.9 Dengue   1.10 Emergencias (SINPAD)   1.11 Alertas de la portada
#    2. FORMATO         -> números y textos
#    3. DATOS           -> lectura de los Excel y cálculos (mismo orden que la sección 1)
#    4. GRÁFICOS        -> una función por gráfico (mismo orden)
#    5. DISEÑO          -> íconos, piezas comunes, portada, una función por página y estilos CSS
#    6. INTERACTIVIDAD  -> navegación y callbacks de cada página
#    7. EJECUTAR
# =============================================================================

import hashlib
import io
import json
import math
import os
import pickle
import re
import sys
import threading
import time
import unicodedata
import urllib.parse
import urllib.request

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import plotly.io as pio
from dash import Dash, Input, Output, State, ctx, dcc, html, no_update
from flask import send_from_directory


# =============================================================================
# 1. CONFIGURACIÓN
# =============================================================================
# ---- 1.1 General ----------------------------------------------------------------
# Los Excel están en la misma carpeta que app.py (raíz del repositorio de GitHub)
CARPETA = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()

# Colores de la página. Si cambias uno, cámbialo también en CSS (sección 5).
C = {
    "pacifico": "#0b3a66", "pacifico_medio": "#1f6fb2", "niebla": "#edf3f9",
    "superficie": "#ffffff", "borde": "#d5e2ef", "tinta": "#0f2f50",
    "tinta_2": "#3f6488", "tinta_3": "#6f8cab", "rejilla": "#e6eef6",
    "contexto": "#a7bcd2", "mejora": "#2a78d6", "empeora": "#e34948", "azul_suave": "#e3eefa",
}
COLOR_ROJO_PPT, COLOR_AZUL_PPT = "#d62f2f", "#0b2a5b"     # rojo y azul de la presentación
# Cuartiles (colores de la presentación): 1 = valores más bajos ... 4 = valores más altos
COLORES_CUARTIL = {1: "#F2F089", 2: "#FD8D3C", 3: "#E31A1C", 4: "#800026"}
BORDE_MAPA = "#696969"

# Cómo se arman los cuartiles de los mapas y rankings (para que coincidan con la presentación):
#   "excel_inc" = CUARTIL.INC de Excel   "excel_exc" = CUARTIL.EXC de Excel
#   "grupos"    = grupos de igual tamaño contados desde el valor más alto
FUENTE = "Archivo"
URL_FUENTES = "https://fonts.googleapis.com/css2?family=Archivo:wdth,wght@62..125,300..800&display=swap"
SEPARADOR_DECIMAL = ","
SEPARADOR_MILES = "\u00a0"   # espacio que no se corta al final de una línea: 136 679 (pon "" para escribir todo junto)

# Mapa del Perú: si no está en la carpeta, se descarga y se guarda ahí
URL_GEOJSON = ("https://raw.githubusercontent.com/juaneladio/peru-geojson/"
               "master/peru_departamental_simple.geojson")
RUTA_GEOJSON = os.path.join(CARPETA, "peru_departamental.geojson")
CLAVE_GEOJSON = "properties.NOMBDEP"

# ---- 1.2 Portada ------------------------------------------------------------------
# "lista": True = el tablero ya funciona; False = muestra "En preparación".
TITULO_PORTADA = "Seguimiento de Indicadores e Índices de Desastres"
SUBTITULO_PORTADA = ("Tableros para seguir las amenazas climáticas, los índices de desastres, "
                     "la situación de América Latina y el costo de los desastres.")
ARCHIVO_PORTADA = "portada.jpg"      # imagen de fondo de la portada (junto a app.py)
# Fecha de actualización de cada tablero. None = se pone SOLA: es la fecha en que se guardó por última vez
#   su Excel (la que Excel anota dentro del archivo al guardarlo; no cambia al subirlo a GitHub).
#   Si quieres otra fecha, escríbela a mano, por ejemplo "24/11/2026".
#   "Datos hasta" tampoco se escribe: sale solo del último dato de cada Excel.
ACTUALIZADO = {
    "clima": None,
    "id": None,
    "inform": None,
    "latam": None,
    "costos": None,
    "pronostico": None,
    "dengue": None,
    "sinpad": None,
}
RUTA_CLIMA = "/indices-mensuales"
RUTA_ID = "/indice-desastres"
RUTA_INFORM = "/inform-risk"
RUTA_LATAM = "/latam"
RUTA_COSTOS = "/estimacion-costos"
RUTA_PRONOSTICO = "/pronostico-climatico"
RUTA_DENGUE = "/dengue"
RUTA_SINPAD = "/emergencias-sinpad"
SECCIONES = [
    {"ruta": RUTA_CLIMA, "icono": "ola", "lista": True,
     "titulo": "Índices climáticos mensuales",
     "descripcion": "Índices mensuales que miden si el mar está en condición cálida, neutra o fría.",
     "etiquetas": ["ICEN", "ITCP", "LABCOS", "ENOS"]},
    {"ruta": RUTA_PRONOSTICO, "icono": "nube", "lista": True,
     "titulo": "Pronóstico climático",
     "descripcion": "Precipitaciones y temperaturas previstas por el SENAMHI a nivel nacional.",
     "etiquetas": ["SENAMHI", "Lluvias", "Temperatura"]},
    {"ruta": RUTA_SINPAD, "icono": "alerta", "lista": True,
     "titulo": "Emergencias registradas",
     "descripcion": "Emergencias registradas por el INDECI en el SINPAD, por peligro, nivel y ubicación.",
     "etiquetas": ["SINPAD", "INDECI", "Nivel de emergencia"]},
    {"ruta": RUTA_DENGUE, "icono": "virus", "lista": True,
     "titulo": "Seguimiento del dengue",
     "descripcion": "Casos y defunciones por dengue a nivel nacional, departamental y distrital (Ministerio de Salud).",
     "etiquetas": ["Ministerio de Salud", "Dengue", "Semana epidemiológica"]},
    {"ruta": RUTA_ID, "icono": "medidor", "lista": True,
     "titulo": "Índices de desastres",
     "descripcion": "Indicadores e índices del riesgo de desastres a nivel nacional e internacional.",
     "etiquetas": ["ID", "INFORM Risk"]},
    {"ruta": RUTA_LATAM, "icono": "globo", "lista": True,
     "titulo": "Estadísticas de América Latina",
     "descripcion": "Frecuencia, costo económico y tipo de desastres en 26 países de la región.",
     "etiquetas": ["EM-DAT", "Frecuencia", "Costo % PBI"]},
    {"ruta": RUTA_COSTOS, "icono": "moneda", "lista": True,
     "titulo": "Estimación de costos de desastres naturales",
     "descripcion": "Cuánto costarían los daños del Fenómeno El Niño 2026-2027 según la trayectoria "
                    "proyectada del ICEN.",
     "etiquetas": ["FEN", "Costos", "ICEN"],
     "construccion": True,    # True = tarjeta naranja «En construcción» (igual se puede entrar)
     "oculta": True},         # True = no sale en la portada (la página sigue funcionando en su dirección)
]

# ---- 1.3 Índices climáticos mensuales (archivo ICEM.xlsx) -----------------------
ARCHIVO_CLIMA = os.path.join(CARPETA, "ICEM.xlsx")
HOJA_CLIMA = 0                       # 0 = primera hoja del Excel
COL_CLIMA_ANIO, COL_CLIMA_MES = "yyyy", "mm"
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto",
         "Septiembre", "Octubre", "Noviembre", "Diciembre"]
COLORES_CALIDOS = ["#f03b20", "#fd8d3c", "#fecc5c", "#ffffb2"]   # de más fuerte a más débil
COLORES_FRIOS = ["#bdd7e7", "#6baed6", "#3182bd"]                # de más débil a más fuerte
COLOR_NEUTRO = "#ffffff"
COLOR_CALIDO, COLOR_FRIO = "#f03b20", "#3182bd"
# Cada índice: columna del Excel, nombre, decimales, unidad, definición y criterio (tus tablas de "CRITERIO").
#   El ORDEN de esta lista es el orden de los filtros y de las tarjetas.
#   unidad: se muestra en los ejes, las tarjetas y el criterio ("" = sin unidad)
#   calidas: (magnitud, umbral) de la más fuerte a la más débil -> cálida si valor > umbral
#   frias:   (magnitud, umbral) de la más débil a la más fuerte -> fría si valor < umbral
#   incluye_limite=True cuando el criterio usa ≥ y ≤ (como el MEI v2)
INDICES_CLIMA = {
    "ICEN": {"columna": "ICE", "nombre": "Índice Costero El Niño", "decimales": 2, "unidad": "°C",
             "definicion": ("Mide las anomalías de temperatura superficial del mar en la región Niño 1+2, situada "
                            "frente a Ecuador y el norte del Perú. Mediante un promedio de tres meses, permite al "
                            "ENFEN diagnosticar la presencia y magnitud de las condiciones de El Niño y La Niña "
                            "costeras."),
             "calidas": [("Extraordinaria", 3.5), ("Fuerte", 2.1), ("Moderada", 1.3), ("Débil", 0.5)],
             "frias": [("Débil", -0.7), ("Moderada", -1.1), ("Fuerte", -1.3)]},
    "ITCP": {"columna": "ITCP", "nombre": "Índice Térmico Costero Peruano", "decimales": 1, "unidad": "°C",
             "definicion": ("Evalúa las variaciones de temperatura del mar en el ecosistema de afloramiento costero "
                            "peruano, una zona marina donde ascienden aguas profundas, frías y ricas en nutrientes. "
                            "Permite caracterizar el estado térmico de este ecosistema, fundamental para la "
                            "productividad marina y pesquera, pero no mide directamente la abundancia de peces ni la "
                            "biodiversidad."),
             "calidas": [("Cálida", 0.4)], "frias": [("Fría", -0.6)]},
    "LABCOS": {"columna": "LABCOS", "nombre": "Índice de Laboratorios Costeros", "decimales": 1,
               "decimales_criterio": 2, "unidad": "°C",
               "definicion": ("Mide las variaciones de la temperatura superficial del mar en la franja costera del "
                              "Perú, mediante registros de estaciones distribuidas a lo largo del litoral, desde Paita "
                              "hasta Ilo. Integra estas mediciones para identificar si las aguas próximas a la costa "
                              "peruana presentan condiciones más cálidas o más frías de lo habitual."),
               "calidas": [("Muy fuerte", 2.77), ("Fuerte", 1.37), ("Moderada", 0.78), ("Débil", 0.27)],
               "frias": [("Débil", -0.78), ("Moderada", -1.10), ("Fuerte", -1.31)]},
    # ENOS: índice estandarizado (sin unidad), criterio del MEI v2 (±0,5). En el Excel la columna puede
    #   llamarse ENOS o EHNOS: se aceptan las dos.
    "ENOS": {"columna": "ENOS", "otras_columnas": ["EHNOS"], "nombre": "Índice ENOS", "decimales": 2, "unidad": "",
             "definicion": ("Índice estandarizado que sigue las fases de El Niño-Oscilación del Sur (ENOS) en el "
                            "Pacífico tropical. Combina cinco variables del océano y la atmósfera: presión al nivel "
                            "del mar, temperatura superficial del mar, vientos zonales y meridionales, y radiación "
                            "de onda larga saliente."),
              "calidas": [("Cálida", 0.5)], "frias": [("Fría", -0.5)], "incluye_limite": True},
}
FUENTE_CLIMA = "Fuente: IMARPE (SIOFEN)."
# Texto debajo del título de los gráficos según la unidad del índice
UNIDAD_TEXTO_CLIMA = {"°C": "(Anomalía en grados Celsius, °C)", "": "(Índice estandarizado, sin unidad)"}
# Mapa de cada índice (al lado del criterio): archivo .jpg junto a app.py
IMAGENES_CLIMA = {"ICEN": "ICEN.jpeg", "ITCP": "ITCP.jpeg", "LABCOS": "LABCOS.jpeg", "ENOS": "ENOS.jpeg"}
FUENTE_CLIMA_CORTA = "Fuente: IMARPE (SIOFEN)."   # la que va debajo de cada gráfico

# ---- 1.4 Índice de Desastres (archivo IRD_RESULTADO.xlsx, hoja IRD_ANUAL) --------
ARCHIVO_ID = os.path.join(CARPETA, "IRD_RESULTADO.xlsx")
HOJA_ID = "IRD_ANUAL"
COL_ANIO, COL_DPTO = "ANIO", "DPTO"
COL_ID, COL_FREC, COL_SEV, COL_INCIDENCIAS = "IRD", "I_FREC", "I_DANO", "NUM_INCIDENCIAS"
# Indicadores del filtro (columna -> textos). Al cambiarlo cambian ranking, mapa, evolución y mapa de calor.
INDICADORES_ID = {
    COL_ID: {"nombre": "Índice de Desastres (ID)", "corto": "ID", "tope": 10, "decimales": 1,
             "unidad": "(Puntaje de 0 a 10)"},
    COL_FREC: {"nombre": "Frecuencia de los desastres", "corto": "Frecuencia", "tope": 1, "decimales": 2,
               "unidad": "(Índice de 0 a 1)"},
    COL_SEV: {"nombre": "Severidad de los daños", "corto": "Severidad", "tope": 1, "decimales": 2,
              "unidad": "(Índice de 0 a 1)"},
}
# Los 4 pilares de la severidad (25 % cada uno), como en la ficha metodológica
PILARES = {
    "Humana": {"columna": "S_HUMANA", "tarjeta": "Pilar humano", "color": "#D7262B", "icono": "persona",
               "detalle": "Fallecidos, desaparecidos y lesionados"},
    "Social": {"columna": "S_SOCIAL", "tarjeta": "Pilar social", "color": "#B5541C", "icono": "casa",
               "detalle": "Damnificados, afectados y viviendas"},
    "Infraestructura": {"columna": "S_INFRAESTRUCTURA", "tarjeta": "Pilar infraestructura", "color": "#2160C4", "icono": "puente",
                        "detalle": "Educación, salud, vías y canales de riego"},
    "Productiva": {"columna": "S_PRODUCTIVA", "tarjeta": "Pilar productivo", "color": "#2E7D32", "icono": "brote",
                   "detalle": "Cultivos y ganado"},
}
DEFINICION_ID = ("Mide la severidad de los daños ocasionados por desastres naturales en un departamento durante "
                 "un periodo determinado. ID = 10 × Frecuencia de los desastres × Severidad de los daños (pilares "
                 "humano, social, infraestructura y productivo, 25 % cada uno).")
NOTA_ESCALAS_ID = "El ID va de 0 a 10; la frecuencia, la severidad de los daños y sus pilares van de 0 a 1."
FUENTE_ID = "Fuente: INDECI. Elaboración: DRF-VMH."
METODO_CUARTIL_ID = "excel_inc"
NACIONAL = "PERÚ (promedio)"
NOMBRES_VISIBLES = {"ANCASH": "Áncash", "APURIMAC": "Apurímac", "HUANUCO": "Huánuco",
                    "JUNIN": "Junín", "SAN MARTIN": "San Martín", "MADRE DE DIOS": "Madre de Dios"}
EVENTOS = {2017: "El Niño Costero", 2023: "Ciclón Yaku"}   # anotaciones en la evolución
MS_POR_ANIO = 1400  # velocidad del botón "Reproducir"

# ---- 1.5 INFORM Risk (archivo inform.xlsx) -----------------------------------------
ARCHIVO_INFORM = os.path.join(CARPETA, "inform.xlsx")
HOJA_INFORM = 0
ANIO_INFORM = 2026
PAIS_INICIAL_INFORM = "PER"
DEFINICION_INFORM = ("Mide, en una escala de 0 a 10, el riesgo de que ocurran crisis humanitarias y desastres que "
                     "superen la capacidad de respuesta nacional. INFORM Risk = (Amenaza y exposición)^1/3 × "
                     "(Vulnerabilidad)^1/3 × (Falta de capacidad de respuesta)^1/3. A mayor valor, mayor riesgo.")
FUENTE_INFORM = "Fuente: Comisión Europea (2026), INFORM Risk. Elaboración: DRF-VMH."
# Indicadores del filtro (columna del Excel -> nombre). "Amenazas naturales" = riesgo de desastres naturales.
INDICADORES_INFORM = {
    "INFORM RISK": "INFORM Risk",
    "HAZARD & EXPOSURE": "Amenaza y exposición",
    "VULNERABILITY": "Vulnerabilidad",
    "LACK OF COPING CAPACITY": "Falta de capacidad de respuesta",
}
DIMENSIONES_INFORM = {   # los 3 componentes de la fórmula (tarjetas y Gráfico 4)
    "HAZARD & EXPOSURE": ("Amenaza y exposición", "#D7262B"),
    "VULNERABILITY": ("Vulnerabilidad", "#1F4E9A"),
    "LACK OF COPING CAPACITY": ("Falta de capacidad de respuesta", "#C0661C"),
}
# Gráfico 4: qué hay dentro de cada componente (columna del Excel -> (componente, nombre))
SUBCOMPONENTES_INFORM = {
    "Earthquake": ("Amenaza y exposición", "Terremoto"), "River Flood": ("Amenaza y exposición", "Inundación fluvial"),
    "Tsunami": ("Amenaza y exposición", "Tsunami"), "Tropical Cyclone": ("Amenaza y exposición", "Ciclón tropical"),
    "Coastal flood": ("Amenaza y exposición", "Inundación costera"), "Drought": ("Amenaza y exposición", "Sequía"),
    "Epidemic": ("Amenaza y exposición", "Epidemia"),
    "Development & Deprivation": ("Vulnerabilidad", "Desarrollo y privaciones"),
    "Inequality": ("Vulnerabilidad", "Desigualdad"),
    "Economic Dependency": ("Vulnerabilidad", "Dependencia económica"),
    "Uprooted people": ("Vulnerabilidad", "Población desplazada"),
    "Health Conditions": ("Vulnerabilidad", "Condiciones de salud"),
    "Food Security": ("Vulnerabilidad", "Inseguridad alimentaria"),
    "DRR": ("Falta de capacidad de respuesta", "Gestión del riesgo de desastres"),
    "Governance": ("Falta de capacidad de respuesta", "Gobernanza"),
    "Communication": ("Falta de capacidad de respuesta", "Comunicación"),
    "Physical infrastructure": ("Falta de capacidad de respuesta", "Infraestructura física"),
    "Access to health care": ("Falta de capacidad de respuesta", "Acceso a la salud"),
}
# Clases del INFORM (umbrales de la clase de riesgo del Excel) y sus colores
CLASES_INFORM = [  # (nombre, desde, color)
    ("Muy bajo", 0.0, "#FBF7CF"), ("Bajo", 2.35, "#F2F089"), ("Medio", 3.55, "#FD8D3C"),
    ("Alto", 5.35, "#E31A1C"), ("Muy alto", 6.75, "#800026")]
# El INFORM Risk usa solo 4 clases, como en la presentación (Muy bajo se junta con Bajo).
# Sus 3 componentes siguen con las 5 clases de arriba.
CLASES_INFORM_RISK = [
    ("Bajo", 0.0, "#F2F089"), ("Medio", 3.55, "#FD8D3C"), ("Alto", 5.35, "#E31A1C"), ("Muy alto", 6.75, "#800026")]
# Los 21 países de América Latina y el Caribe del Gráfico N.º 10 de la presentación
PAISES_INFORM = {
    "HTI": "Haití", "VEN": "Venezuela", "GTM": "Guatemala", "ECU": "Ecuador", "HND": "Honduras",
    "COL": "Colombia", "PER": "Perú", "MEX": "México", "BOL": "Bolivia", "BRA": "Brasil",
    "SLV": "El Salvador", "DOM": "Rep. Dominicana", "NIC": "Nicaragua", "PAN": "Panamá",
    "CRI": "Costa Rica", "GUY": "Guyana", "ARG": "Argentina", "CUB": "Cuba", "PRY": "Paraguay",
    "CHL": "Chile", "URY": "Uruguay"}
# Solo en el mapa (casi todos los países de la región)
PAISES_INFORM_MAPA = {"JAM": "Jamaica", "BLZ": "Belice", "SUR": "Surinam", "TTO": "Trinidad y Tobago",
                      "BHS": "Bahamas", "BRB": "Barbados", "ATG": "Antigua y Barbuda", "DMA": "Dominica",
                      "GRD": "Granada", "KNA": "San Cristóbal y Nieves", "LCA": "Santa Lucía",
                      "VCT": "San Vicente y las Granadinas"}
GRUPOS_INFORM = {  # Gráfico 3 (como el Gráfico N.º 11 de la presentación)
    "Economías avanzadas": {"JPN": "Japón", "GBR": "Reino Unido", "DEU": "Alemania", "CAN": "Canadá",
                            "USA": "EE. UU."},
    "Economías emergentes": {"CHN": "China", "IDN": "Indonesia", "IND": "India", "TUR": "Turquía",
                             "ZAF": "Sudáfrica"},
    "América Latina": {"CHL": "Chile", "BRA": "Brasil", "MEX": "México", "PER": "Perú", "COL": "Colombia"},
}
COLORES_GRUPO_INFORM = {"Economías avanzadas": "#A9B6CC", "Economías emergentes": "#7193C9",
                        "América Latina": "#D71E25"}

# ---- 1.6 Estadísticas de América Latina (archivo EMDAT_LATAM.xlsx, ya procesado) ---
ARCHIVO_LATAM = os.path.join(CARPETA, "EMDAT_LATAM.xlsx")
PAIS_INICIAL = "Perú"
ULTIMO_ANIO_COSTO = 2025     # EM-DAT todavía no tiene costos de 2026
CORTE_PERIODOS = 2002        # Gráfico de dos periodos: 1980-2002 y 2003-2026
FUENTE_LATAM = "Fuente: EM-DAT. Elaboración: DRF-VMH."
ARTICULOS = {"Perú": "el Perú"}  # para los títulos: «en el Perú»
# Los 2 filtros del tablero. Al cambiarlo cambian tarjetas, títulos y los 6 gráficos.
INDICADORES_LATAM = {"eventos": "Número de desastres", "costo_pbi": "Costo económico (% del PBI)"}
# Cuartiles como en los mapas de la presentación (Mapa N.º 1: grupos; Mapa N.º 2: CUARTIL.EXC)
METODO_CUARTIL_LATAM = {"eventos": "grupos", "costo_pbi": "excel_exc"}
TEXTOS_LATAM = {   # términos de la presentación
    "eventos": {"que_mide": "Número de desastres naturales registrados en cada país o territorio."},
    "costo_pbi": {"que_mide": "Monto de los daños económicos ocasionados por los desastres, ajustado por "
                              "inflación, como porcentaje del PBI."},
}
COLORES_SUBGRUPO = {"Biológico": "#156082", "Climatológico": "#7F7F7F", "Geofísico": "#F2AA84",   # Gráfico 4
                    "Hidrológico": "#D9D9D9", "Meteorológico": "#94DCF8"}
COLORES_TIPO = {"Hidrológico": "#2160C4", "Geofísico": "#D7262B", "Meteorológico": "#3BA9B9",     # Tarjetas y
                "Biológico": "#8C93A3", "Climatológico": "#F0A04B"}                                # Gráficos 5 y 6
ORDEN_SUBGRUPOS_PAIS = ["Hidrológico", "Geofísico", "Meteorológico", "Biológico", "Climatológico"]
ICONOS_TIPO = {"Hidrológico": "ola", "Geofísico": "sismo", "Meteorológico": "nube",
               "Biológico": "virus", "Climatológico": "sol"}
NOMBRES_CORTOS = {"Movimiento de masa (húmedo)": "Mov. de masa (húmedo)",
                  "Movimiento de masa (seco)": "Mov. de masa (seco)"}
COLOR_PERIODO_1, COLOR_PERIODO_2 = "#7F7F7F", "#C00000"
COLOR_DISPERSION, COLOR_TENDENCIA = "#0B2A5B", "#C00000"


# ---- 1.7 Estimación de costos de desastres naturales (BASE_FEN_CONSOLIDADA.xlsx) ----------------------
# El modelo (el mismo de fen_motor.py, copiado en la sección 3.6) se estima al abrir el tablero: unos 20 s la
# primera vez. El resultado se guarda en fen_cache.pkl y las siguientes veces abre al instante; si cambias la
# base, se vuelve a estimar solo. Puedes subir fen_cache.pkl a GitHub para que el servidor no tenga que estimar.
ARCHIVO_FEN = os.path.join(CARPETA, "BASE_FEN_CONSOLIDADA.xlsx")
ARCHIVO_CACHE_FEN = os.path.join(CARPETA, "fen_cache.pkl")
FORMA_FEN = "lin_lluv"                      # forma del efecto del ICEN (la elegida por validación)
SIMULADOR_DESDE, SIMULADOR_HASTA = "2026-10", "2027-12"   # meses que se pueden simular
SORTEOS_FEN = 300                           # sorteos de los coeficientes para el rango probable
FUENTE_COSTOS = ("Fuente: INDECI (SINPAD 2003-2025), ENFEN (ICEN), BCRP (IPC) y CAF (costos unitarios). "
                 "Elaboración: DRF-VMH.")
DEFINICION_COSTOS = ("Escribe el ICEN proyectado de cada mes y el modelo calcula cuánto costarían los daños por "
                     "lluvias y sequías del Fenómeno El Niño, frente a una temporada normal (ICEN = 0).")
SECTOR_INICIAL = "Total"
ICEN_MIN, ICEN_MAX = -1.5, 5.0          # rango permitido del ICEN (°C)
COLOR_NORMAL, COLOR_FEN = "#9DB4CC", COLOR_ROJO_PPT
COLOR_TEMPORADA_NINO = "#F2AA84"         # temporadas pasadas con ICEN máximo ≥ 1 °C
TOP_DEPARTAMENTOS = 12


# ---- 1.8 Pronóstico climático (SENAMHI) --------------------------------------------------------------------
# El pronóstico se lee del Excel senamhi_pronostico_nacional_2.xlsx (junto a app.py). Para actualizarlo, sube
#   a GitHub el Excel nuevo con ese mismo nombre.
#   LEER_WEB_SENAMHI = True haría que el tablero intente leer también la página del SENAMHI (hoy está apagado).
LEER_WEB_SENAMHI = False
URL_SENAMHI = "https://www.senamhi.gob.pe/?p=pronostico-meteorologico"
ACTUALIZAR_PRONOSTICO_HORAS = 3
REINTENTAR_PRONOSTICO_MINUTOS = 10
ARCHIVOS_PRONOSTICO = [os.path.join(CARPETA, "senamhi_pronostico_nacional_2.xlsx")]
HOJA_PRONOSTICO = "Pronostico"
FUENTE_PRONOSTICO = "Fuente: SENAMHI, pronóstico del tiempo por localidad. Elaboración: DRF-VMH."
# Mapas de provincias y distritos (si no están en la carpeta, se descargan y se guardan ahí)
URL_GEOJSON_PROV = ("https://raw.githubusercontent.com/juaneladio/peru-geojson/"
                    "master/peru_provincial_simple.geojson")
URL_GEOJSON_DIST = ("https://raw.githubusercontent.com/juaneladio/peru-geojson/"
                    "master/peru_distrital_simple.geojson")
RUTA_GEOJSON_PROV = os.path.join(CARPETA, "peru_provincial.geojson")
RUTA_GEOJSON_DIST = os.path.join(CARPETA, "peru_distrital.geojson")
# Las tarjetas de arriba cuentan DISTRITOS: con temperaturas altas (máxima de 30 °C a más) y bajas (mínima de 5 °C
#   o menos). HELADA: mínima de 0 °C o menos.
TEMPERATURA_ALTA, TEMPERATURA_BAJA, HELADA = 30, 5, 0
# Los 2 botones del tablero (Precipitaciones y Temperaturas). Para cada uno:
#   clases: (nombre, color, nombre corto) de la primera a la última
#   extremo: qué localidad manda en la provincia del mapa ("max" = la clase más alta; "intenso" = la más
#            alejada de lo normal, sea temperatura alta o baja)
#   neutra: clase que se pinta en gris (sin lluvia, o sin temperaturas altas ni bajas). En blanco: sin datos.
MODOS_PRONOSTICO = {
    "lluvia": {"boton": "Precipitaciones", "icono": "gota", "color": "#2F6FB5", "extremo": "max", "neutra": 0,
               "tema": "precipitaciones", "columna": "Intensidad",
               "clases": [("Sin lluvia", "#DDE2E8", "Sin lluvia"),
                          ("Lluvia ligera o llovizna", "#9ECAE1", "Ligera"),
                          ("Lluvia moderada", "#3182BD", "Moderada"),
                          ("Lluvia fuerte o tormenta", "#3F007D", "Fuerte o tormenta")]},
    "temperatura": {"boton": "Temperaturas", "icono": "termometro", "color": "#E6550D", "extremo": "intenso",
                    "neutra": 2, "tema": "temperaturas", "columna": "Temperatura",
                    "clases": [("Heladas: temperatura mínima de 0 °C o menos", "#08306B", "Heladas"),
                               ("Temperatura baja: mínima de 1 a 5 °C", "#6BAED6", "Temperatura baja"),
                               ("Sin temperaturas altas ni bajas", "#DDE2E8", "Normal"),
                               ("Temperatura alta: máxima de 30 a 32 °C", "#FD8D3C", "Temperatura alta"),
                               ("Temperatura alta: máxima de 33 °C a más", "#A63603", "Temperatura alta")]},
}
# Las 4 tarjetas de arriba (cuentan distritos): título, ícono, color y el botón que activan al hacer clic
TARJETAS_PRONOSTICO = {
    "lluvia": ("Distritos con precipitación pronosticada", "gota", "#2F6FB5", "lluvia"),
    "altas": (f"Distritos con temperatura máxima de {TEMPERATURA_ALTA} °C a más", "termometro", "#E6550D", "temperatura"),
    "bajas": (f"Distritos con temperatura mínima de {TEMPERATURA_BAJA} °C o menos", "copo", "#2171B5", "temperatura"),
    "seco": ("Distritos sin precipitación pronosticada", "sol", "#D98C00", "lluvia"),
}
# Si la página del SENAMHI no trae el texto del pronóstico, la lluvia se lee del ícono (0 sin lluvia, 1 ligera,
#   2 moderada, 3 fuerte o tormenta). Se armó comparando los íconos con los textos de días anteriores.
LLUVIA_POR_ICONO = {"icon001.png": 0, "icon002.png": 0, "icon003.png": 0, "icon004.png": 0, "icon005.png": 2,
                    "icon006.png": 1, "icon007.png": 1, "icon008.png": 2, "icon009.png": 2, "icon010.png": 3,
                    "icon011.png": 3, "icon013.png": 1, "icon021.png": 0, "icon035.png": 2, "icon036.png": 1}
ICONOS_DESPEJADO = {"icon001.png", "icon002.png"}
UMBRALES_CALOR = [30, 33]           # temperatura máxima: calor (30 a 32 °C) y calor intenso (33 °C a más)
COLOR_SIN_LOCALIDAD = "#FFFFFF"     # provincias sin datos (en blanco)
# Localidades del SENAMHI cuyo nombre no es el de su distrito: (departamento, localidad) -> (departamento,
#   distrito, provincia). La provincia solo hace falta si hay dos distritos con el mismo nombre.
ALIAS_LOCALIDADES = {
    ("AMAZONAS", "PEDRO RUIZ"): ("AMAZONAS", "JAZAN", None),
    ("ANCASH", "CHAVIN"): ("ANCASH", "CHAVIN DE HUANTAR", None),
    ("AREQUIPA", "IMATA"): ("AREQUIPA", "SAN ANTONIO DE CHUCA", None),
    ("AYACUCHO", "PAUCARAY"): ("AYACUCHO", "SANTIAGO DE PAUCARAY", None),
    ("AYACUCHO", "PAUZA"): ("AYACUCHO", "PAUSA", None),
    ("AYACUCHO", "VILCASHUAMAN"): ("AYACUCHO", "VILCAS HUAMAN", None),
    ("CAJAMARCA", "CHANCAY BANOS"): ("CAJAMARCA", "CHANCAYBANOS", None),
    ("CAJAMARCA", "GRANJA PORCON"): ("CAJAMARCA", "CAJAMARCA", None),
    ("CUSCO", "HIDROELECTRICA"): ("CUSCO", "SANTA TERESA", None),
    ("CUSCO", "MACHU PICCHU"): ("CUSCO", "MACHUPICCHU", None),
    ("CUSCO", "QUIMBIRI"): ("CUSCO", "KIMBIRI", None),
    ("CUSCO", "QUINCEMIL"): ("CUSCO", "CAMANTI", None),
    ("CUSCO", "SORAYPAMPA"): ("CUSCO", "MOLLEPATA", None),
    ("CUSCO", "YAURI-ESPINAR"): ("CUSCO", "ESPINAR", None),
    ("HUANUCO", "CARPISH"): ("HUANUCO", "CHINCHAO", None),
    ("HUANUCO", "LA DIVISORIA"): ("HUANUCO", "HERMILIO VALDIZAN", None),
    ("ICA", "BERNALES"): ("ICA", "HUMAY", None),
    ("ICA", "CHINCHA"): ("ICA", "CHINCHA ALTA", None),
    ("JUNIN", "PICHANAKI"): ("JUNIN", "PICHANAQUI", None),
    ("LIMA", "CASAPALCA"): ("LIMA", "CHICLA", None),
    ("LIMA", "LIMA ESTE"): ("LIMA", "ATE", None),
    ("LIMA", "LIMA OESTE / CALLAO"): ("CALLAO", "CALLAO", None),
    ("LORETO", "EL ESTRECHO"): ("LORETO", "PUTUMAYO", None),
    ("LORETO", "SANTA ROSA"): ("LORETO", "YAVARI", None),
    ("LORETO", "SANTA RITA DE CASTILLA"): ("LORETO", "PARINARI", None),
    ("PIURA", "MALACASI"): ("PIURA", "SALITRAL", "MORROPON"),
    ("PUNO", "MAZOCRUZ"): ("PUNO", "SANTA ROSA", "EL COLLAO"),
    ("SAN MARTIN", "NARANJILLO"): ("SAN MARTIN", "AWAJUN", None),
    ("SAN MARTIN", "PACAYZAPA"): ("SAN MARTIN", "ALONSO DE ALVARADO", None),
    ("SAN MARTIN", "PONGO DE CAYNARACHI"): ("SAN MARTIN", "CAYNARACHI", None),
    ("SAN MARTIN", "TINGO DE PONAZA"): ("SAN MARTIN", "TINGO DE PONASA", None),
    ("TACNA", "LA YARADA"): ("TACNA", "TACNA", None),
    ("TUMBES", "PUERTO PIZARRO"): ("TUMBES", "TUMBES", None),
    ("UCAYALI", "PUERTO ESPERANZA"): ("UCAYALI", "PURUS", None),
}

# ---- 1.9 Dengue (salas situacionales del CDC-MINSA) -----------------------------------------------------
# El tablero lee el Excel que tu PC sube a GitHub cada día (junto a app.py):
#   · dengue_diario_actual.xlsx (sala situacional de dengue, DIARIA): totales del Perú, de cada departamento y de
#     cada distrito (con su provincia), curva semanal del Perú y de cada departamento (2023 en adelante).
#   · CDC_Dengue_actual.xlsx (sala de metaxénicas, SEMANAL; ya no se actualiza desde el 27/12/2026): solo se usa
#     para lo que la sala diaria no trae (casos 2021-2022 y defunciones 2023-2025, para comparar con el año
#     anterior) y, si la sala diaria dejara de actualizarse, de respaldo. No lo borres de GitHub.
# Si falta uno, el tablero funciona con el otro. Si hay varios de un mismo tipo, usa el de corte más reciente.
PATRON_DENGUE = "cdc_dengue"
PATRONES_DENGUE_DIARIO = ("dengue_diario", "dengue_cdc_corte")
DENGUE_PROVINCIAS_DISTRITOS = False   # True = provincias y distritos del Excel semanal si la sala diaria no los trae
# Distritos creados después del mapa (INEI) o con otro nombre en él: nombre del CDC -> ubigeo del CDC.
# Los que no tienen forma en el mapa no se dibujan, pero sí cuentan en su provincia, su departamento y el ranking.
UBIGEO_DISTRITOS_CDC = {
    "APURIMAC|CHINCHEROS|AHUAYRO": "030612", "APURIMAC|GRAU|MARISCAL GAMARRA": "030703",
    "AYACUCHO|HUANTA|CANAYRE": "050409", "AYACUCHO|LA MAR|ANCHIHUAY": "050510", "CALLAO|CALLAO|MI PERU": "070107",
    "CUSCO|LA CONVENCION|VILLA VIRGEN": "080912", "CUSCO|LA CONVENCION|VILLA KINTIARINA": "080913",
    "CUSCO|LA CONVENCION|MEGANTONI": "080914", "CUSCO|LA CONVENCION|KUMPIRUSHIATO": "080915",
    "CUSCO|LA CONVENCION|UNION ASHANINKA": "080918", "HUANUCO|HUANUCO|SAN PABLO DE PILLAO": "100113",
    "HUANUCO|LEONCIO PRADO|PUCAYACU": "100607", "HUANUCO|LEONCIO PRADO|CASTILLO GRANDE": "100608",
    "HUANUCO|LEONCIO PRADO|PUEBLO NUEVO": "100609", "HUANUCO|LEONCIO PRADO|SANTO DOMINGO DE ANDA": "100610",
    "HUANUCO|MARANON|LA MORADA": "100704", "HUANUCO|MARANON|SANTA ROSA DE ALTO YANAJANCA": "100705",
    "JUNIN|HUANCAYO|SAN PEDRO DE SANO": "120132", "JUNIN|SATIPO|VIZCATAN DEL ENE": "120609",
    "LA LIBERTAD|TRUJILLO|ALTO TRUJILLO": "130112", "LA LIBERTAD|GRAN CHIMU|MARMOT": "131103",
    "LIMA|LIMA|PUEBLO LIBRE": "150121", "LORETO|MARISCAL RAMON CASTILLA|SANTA ROSA DE LORETO": "160405",
    "LORETO|PUTUMAYO|PUTUMAYO": "160801", "PASCO|OXAPAMPA|CONSTITUCION": "190308",
    "PIURA|PIURA|LA UNION": "200110", "PIURA|PIURA|VEINTISEIS DE OCTUBRE": "200115",
    "SAN MARTIN|TOCACHE|SANTA LUCIA": "221006", "UCAYALI|PADRE ABAD|NESHUYA": "250304",
    "UCAYALI|PADRE ABAD|ALEXANDER VON HUMBOLDT": "250305", "UCAYALI|PADRE ABAD|HUIPOCA": "250306",
    "UCAYALI|PADRE ABAD|BOQUERON": "250307"}
DIAS_DIARIA_VIGENTE = 10   # si la sala diaria lleva más días sin corte nuevo y el Excel semanal es más reciente (p. ej.
                           # el CDC volvió a la sala semanal), el tablero usa solo el semanal, con provincias y distritos
CDC_MINSA = "Centro Nacional de Epidemiología, Prevención y Control de Enfermedades del Ministerio de Salud"
FUENTE_DENGUE = f"Fuente: {CDC_MINSA} – Sala situacional de enfermedades metaxénicas. Elaboración: DRF-VMH."
FUENTE_DENGUE_DIARIO = f"Fuente: {CDC_MINSA} – Sala situacional de dengue. Elaboración: DRF-VMH."
FUENTE_DENGUE_AMBAS = (f"Fuente: {CDC_MINSA} – Sala situacional de dengue (diaria); provincias y distritos: Sala "
                       "situacional de enfermedades metaxénicas (semanal). Elaboración: DRF-VMH.")
COLORES_DENGUE = {"confirmado": "#B42318", "probable": "#F5A48B", "anterior": "#1F6FB2", "otros": "#C3CDD8",
                  "sin signos": "#F5A48B", "con signos": "#D9452B", "grave": "#6B0A0A",
                  "femenino": "#C2185B", "masculino": "#1F6FB2"}
INDICADORES_DENGUE = {"casos": ("Casos", "personas"), "defunciones": ("Defunciones", "alerta")}
NIVELES_MAPA_DENGUE = {"division": ("Departamentos", "mapa"), "distritos": ("Distritos", "cuadricula")}


# ---- 1.10 Emergencias (SINPAD del INDECI) --------------------------------------------------------------
# Tu PC (Programador de tareas: 8:00, 12:00, 16:00 y 20:00) lee el SINPAD y sube el historial
# sinpad_emergencias.csv a GitHub (main), junto a este app.py. El tablero lo lee de esta carpeta al arrancar y,
# cada SINPAD_REVISAR_MINUTOS, revisa en GitHub si ya hay uno más nuevo (así se ve aunque Render no vuelva a
# publicar). Si no está el CSV, usa el Excel más reciente que empiece con sinpad_emergencias.
URL_SINPAD = "https://raw.githubusercontent.com/rotput/dashboard_ri_ird/main/sinpad_emergencias.csv"
# Hora de la última consulta al SINPAD: sale del mensaje con que tu PC sube el archivo («SINPAD 04/12/2026 17:41»)
URL_SINPAD_SUBIDA = "https://api.github.com/repos/rotput/dashboard_ri_ird/commits?path=sinpad_emergencias.csv&per_page=1"
SINPAD_REVISAR_MINUTOS = 30
ARCHIVO_SINPAD_CSV = os.path.join(CARPETA, "sinpad_emergencias.csv")
PATRON_SINPAD_EXCEL = "sinpad_emergencias"          # cualquier Excel que empiece así (el más reciente)
FUENTE_SINPAD = "Fuente: INDECI, SINPAD (lista de emergencias). Elaboración: DRF-VMH."
PERIODOS_SINPAD = {"dia": "Día", "semana": "Semana", "mes": "Mes"}
PERIODO_INICIAL_SINPAD = "mes"
# Colores de cada nivel de emergencia (como los registra el SINPAD: Nivel 1 a Nivel 5). Una sola gama de azules,
#   del más claro (nivel 1) al más oscuro (nivel 5), igual que el resto del tablero.
COLORES_NIVEL = {1: "#BFD6EE", 2: "#86B3DE", 3: "#4A86C5", 4: "#1D5A9E", 5: "#0B2A5B"}
# Mapa por número de emergencias: (desde, nombre en la leyenda, color)
CLASES_CONTEO_SINPAD = [(1, "1 emergencia", "#DCE9F6"), (2, "2 a 4", "#A7C8E8"), (5, "5 a 9", "#5F98D0"),
                        (10, "10 a 19", "#2566AA"), (20, "20 a más", "#0B2A5B")]
MODOS_SINPAD = {"conteo": ("N.º de emergencias", "ranking"), "nivel": ("Nivel más alto", "alerta")}
TOP_PELIGROS = 10
# Nombres del SINPAD que no son los del mapa: (departamento, provincia) -> provincia del mapa
ALIAS_PROVINCIAS_SINPAD = {
    ("LIMA", "LIMA METROPOLITANA"): "LIMA", ("ICA", "NASCA"): "NAZCA",
    ("CALLAO", "PROV. CONST. DEL CALLAO"): "CALLAO", ("CALLAO", "PROVINCIA CONSTITUCIONAL DEL CALLAO"): "CALLAO",
    ("LORETO", "PUTUMAYO"): "MAYNAS",       # provincia creada en 2014 (en el mapa sigue dentro de Maynas)
}

# ---- 1.11 Alertas de la portada ---------------------------------------------------------------------------
# Seis alertas, dos por base (SINPAD, SENAMHI y dengue). Se calculan con los mismos datos que usan los tableros, así
#   que cambian solas cuando se actualizan los datos. Se ven tres a la vez y suben de una en una: la de
#   arriba sale y entra una nueva por abajo (con el cursor encima, se detienen).
#   Cada alerta muestra un dato que ya está en su tablero (una tarjeta o un gráfico). Al hacer clic, el tablero se
#   abre en esa misma vista, baja hasta ese elemento y lo resalta un momento.
#   Roja = supera su umbral · azul = informativa (no lo supera) · gris = la base lleva días sin actualizarse.
ALERTAS_SEGUNDOS = 5                 # segundos entre un movimiento y el siguiente
ALERTAS_VISIBLES = 3                 # alertas a la vista (van subiendo de una en una)
UMBRAL_SINPAD_DIA = 10               # SINPAD, Día: roja con 10 emergencias o más en el día (o alguna de nivel 4 o 5)
UMBRAL_SINPAD_MES_GRAVES = 10        # SINPAD, Mes: roja con 10 emergencias o más de nivel 4 y 5 en el mes
UMBRAL_LLUVIA_FUERTE = 1             # roja si al menos 1 distrito tiene lluvia fuerte o tormenta pronosticada
#   Temperaturas: roja si hay heladas (mínima de HELADA °C o menos) o máximas de UMBRALES_CALOR[-1] °C a más
UMBRAL_DENGUE_VECES = 1.5            # roja si los casos de la semana son 1,5 veces o más los del año anterior
ALERTA_DIAS_SIN_DATOS = {"sinpad": 2, "dengue": 14,    # días sin datos nuevos para marcar la alerta en gris
                         "dengue_diario": 5}            # (con la sala diaria del dengue: fines de semana y feriados)


# =============================================================================
# 2. FORMATO
# =============================================================================
def es_vacio(valor):
    if valor is None:
        return True
    try:
        return math.isnan(float(valor))
    except (TypeError, ValueError):
        return False


def numero(valor, decimales=0):
    """1234567.8 -> '1 234 567,8' (separadores de SEPARADOR_MILES y SEPARADOR_DECIMAL)"""
    if es_vacio(valor):
        return "—"
    texto = f"{float(valor):,.{decimales}f}"
    return texto.replace(",", "§").replace(".", SEPARADOR_DECIMAL).replace("§", SEPARADOR_MILES)


def variacion_pct(actual, anterior):
    if es_vacio(actual) or es_vacio(anterior) or float(anterior) == 0:
        return None
    return (float(actual) - float(anterior)) / float(anterior) * 100


def con_signo(valor, decimales=0):
    if es_vacio(valor):
        return "—"
    signo = "+" if valor > 0 else ("−" if valor < 0 else "")
    return f"{signo}{numero(abs(valor), decimales)}"


def hex_a_rgba(color_hex, alfa):
    color_hex = color_hex.lstrip("#")
    r, g, b = (int(color_hex[i:i + 2], 16) for i in (0, 2, 4))
    return f"rgba({r},{g},{b},{alfa})"


def nombre_visible(dpto):
    if dpto == NACIONAL:
        return "Perú"
    return NOMBRES_VISIBLES.get(dpto, dpto.title().replace(" De ", " de "))


def clases_cuartil(serie, metodo="excel_inc"):
    """Clase de 1 (valores más bajos) a 4 (más altos) de cada valor y los 3 cortes.
    metodo: "excel_inc" (CUARTIL.INC), "excel_exc" (CUARTIL.EXC) o "grupos" (grupos iguales desde arriba)."""
    s = pd.Series(serie, dtype=float)
    v = np.sort(s.dropna().to_numpy())
    n = len(v)
    if n == 0:
        return pd.Series(1, index=s.index), [np.nan] * 3
    if metodo == "grupos":
        tamanio = math.ceil(n / 4)
        orden = s.rank(ascending=False, method="first")
        clase = (4 - (orden - 1) // tamanio).clip(1, 4).astype(int)
        cortes = [s[clase >= q].min() for q in (2, 3, 4)]
        return clase, cortes
    if metodo == "excel_exc":
        posiciones = [p * (n + 1) for p in (0.25, 0.5, 0.75)]
    else:
        posiciones = [1 + p * (n - 1) for p in (0.25, 0.5, 0.75)]
    cortes = []
    for pos in posiciones:
        pos = min(max(pos, 1), n)
        i = int(math.floor(pos))
        cortes.append(v[i - 1] + ((pos - i) * (v[i] - v[i - 1]) if i < n else 0.0))
    clase = 1 + sum((s >= c - 1e-12).astype(int) for c in cortes)
    return clase.astype(int), cortes


def textos_clases(valores, clases, formato, tope=None):
    """Leyenda de cada clase: «4,0 – 10,0», «2,9 – 4,0» ... (mínimo y máximo de los valores de la clase).
    formato: función que convierte un número en texto. tope=None -> la clase 4 dice «… a más»."""
    textos = {}
    for q in COLORES_CUARTIL:
        sub = pd.Series(valores)[pd.Series(clases).to_numpy() == q]
        if sub.empty:
            textos[q] = "—"
        elif q == 4:
            textos[q] = f"{formato(sub.min())} a más" if tope is None else f"{formato(sub.min())} – {formato(tope)}"
        else:
            textos[q] = f"{formato(sub.min())} – {formato(sub.max())}"
    return textos


# =============================================================================
# 3. DATOS
# =============================================================================
# ---- 3.1 Índices climáticos ---------------------------------------------------
def a_numero(serie):
    """'4.7*' -> 4.7 ; '0,35' -> 0.35 ; vacío -> NaN"""
    texto = serie.astype(str).str.strip().str.replace("*", "", regex=False).str.replace(",", ".", regex=False)
    return pd.to_numeric(texto, errors="coerce") + 0.0   # + 0.0 convierte -0.0 en 0.0


def cargar_clima():
    """Una fila por mes. Si el Excel no está, devuelve None (la página queda «En preparación»)."""
    if not os.path.exists(ARCHIVO_CLIMA):
        return None
    df = pd.read_excel(ARCHIVO_CLIMA, sheet_name=HOJA_CLIMA)
    df.columns = df.columns.astype(str).str.strip()
    df = df.rename(columns={COL_CLIMA_ANIO: "anio", COL_CLIMA_MES: "mes"})
    df["anio"] = pd.to_numeric(df["anio"], errors="coerce")
    df["mes"] = pd.to_numeric(df["mes"], errors="coerce")
    df = df.dropna(subset=["anio", "mes"]).astype({"anio": int, "mes": int})
    for clave, cfg in INDICES_CLIMA.items():
        nombres = [cfg["columna"]] + cfg.get("otras_columnas", [])
        columna = next((c for c in nombres if c in df.columns), cfg["columna"])
        original = df[columna]
        df[clave] = a_numero(original)
        df[clave + "_prelim"] = original.astype(str).str.contains(r"\*", regex=True)
    df["fecha"] = pd.to_datetime(dict(year=df["anio"], month=df["mes"], day=1))
    df = df.sort_values("fecha").reset_index(drop=True)
    df["etiqueta"] = [f"{MESES[m - 1][:3]} {a}" for a, m in zip(df["anio"], df["mes"])]
    return df


def segmentos_clima(cfg):
    """Categorías de izquierda (más cálida) a derecha (más fría), con su color y su rango."""
    calidas, frias = cfg["calidas"], cfg["frias"]
    varias = len(calidas) > 1
    neutro = dict(grupo="Neutro", magnitud="Neutro", color=COLOR_NEUTRO,
                  desde=frias[0][1], hasta=calidas[-1][1])
    extra_c = calidas[0][1] - calidas[1][1] if varias else neutro["hasta"] - neutro["desde"]
    extra_f = frias[-2][1] - frias[-1][1] if len(frias) > 1 else neutro["hasta"] - neutro["desde"]
    segmentos = []
    for i, (magnitud, umbral) in enumerate(calidas):
        hasta = calidas[i - 1][1] if i else umbral + extra_c
        segmentos.append(dict(grupo="Condición cálida", magnitud=magnitud, color=COLORES_CALIDOS[i],
                              desde=umbral, hasta=hasta, abierto=(i == 0)))
    segmentos.append(dict(neutro, abierto=False))
    colores_frios = COLORES_FRIOS[-len(frias):]
    for j, (magnitud, umbral) in enumerate(frias):
        desde = frias[j + 1][1] if j + 1 < len(frias) else umbral - extra_f
        segmentos.append(dict(grupo="Condición fría", magnitud=magnitud, color=colores_frios[j],
                              desde=desde, hasta=umbral, abierto=(j == len(frias) - 1)))
    for seg in segmentos:
        seg["texto"] = seg["grupo"] if not varias or seg["grupo"] == "Neutro" else f"{seg['grupo']} {seg['magnitud'].lower()}"
    return segmentos


def clasificar_clima(valor, cfg):
    """Posición (0 = más cálida) de la categoría del valor, o None si no hay dato."""
    if es_vacio(valor):
        return None
    incluye = cfg.get("incluye_limite", False)
    for i, (_, umbral) in enumerate(cfg["calidas"]):
        if valor > umbral or (incluye and valor == umbral):
            return i
    n_calidas = len(cfg["calidas"])
    for j in range(len(cfg["frias"]) - 1, -1, -1):  # de la más fuerte a la más débil
        umbral = cfg["frias"][j][1]
        if valor < umbral or (incluye and valor == umbral):
            return n_calidas + 1 + j
    return n_calidas  # neutro


def valor_clima(valor, decimales):
    return "—" if es_vacio(valor) else numero(round(float(valor), decimales) + 0.0, decimales)


def umbral_texto(valor, decimales=1):
    texto = f"{valor:+.{decimales}f}".replace(".", SEPARADOR_DECIMAL)
    return texto.replace("-", "−")


def valor_con_unidad(valor, cfg):
    """0.35 -> '0,35 °C' (la unidad sale de INDICES_CLIMA)."""
    texto = valor_clima(valor, cfg["decimales"])
    return texto if texto == "—" or not cfg.get("unidad") else f"{texto} {cfg['unidad']}"


def intervalo_texto(seg, cfg):
    incluye, dec = cfg.get("incluye_limite", False), cfg.get("decimales_criterio", 1)
    if seg["grupo"] == "Condición cálida" and seg["abierto"]:
        return f"{'≥' if incluye else '>'} {umbral_texto(seg['desde'], dec)}"
    if seg["grupo"] == "Condición fría" and seg["abierto"]:
        return f"{'≤' if incluye else '<'} {umbral_texto(seg['hasta'], dec)}"
    return f"{umbral_texto(seg['desde'], dec)} a {umbral_texto(seg['hasta'], dec)}"


# ---- 3.2 Índice de Desastres (ID) ----------------------------------------------
def col_cuartil(col):
    return f"CUARTIL_{col}"


def col_puesto(col):
    return f"PUESTO_{col}"


def cargar_id():
    """Una fila por departamento y año, con el cuartil y el puesto de cada indicador en su año. Si no está, None."""
    if not os.path.exists(ARCHIVO_ID):
        return None
    df = pd.read_excel(ARCHIVO_ID, sheet_name=HOJA_ID)
    df.columns = df.columns.astype(str).str.strip()
    df[COL_DPTO] = df[COL_DPTO].astype(str).str.strip().str.upper()
    df[COL_ANIO] = pd.to_numeric(df[COL_ANIO], errors="coerce")
    df = df.dropna(subset=[COL_ANIO]).astype({COL_ANIO: int})
    for col in [COL_ID, COL_FREC, COL_SEV, COL_INCIDENCIAS] + [p["columna"] for p in PILARES.values()]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    for col in INDICADORES_ID:
        df[col_cuartil(col)] = 1
        for _, filas in df.groupby(COL_ANIO).groups.items():
            df.loc[filas, col_cuartil(col)] = clases_cuartil(df.loc[filas, col], METODO_CUARTIL_ID)[0]
        df[col_puesto(col)] = df.groupby(COL_ANIO)[col].rank(ascending=False, method="min")
    df["NOMBRE"] = df[COL_DPTO].map(nombre_visible)
    return df.sort_values([COL_ANIO, COL_DPTO]).reset_index(drop=True)


def cargar_geojson():
    if os.path.exists(RUTA_GEOJSON):
        with open(RUTA_GEOJSON, encoding="utf-8") as archivo:
            return json.load(archivo)
    with urllib.request.urlopen(URL_GEOJSON, timeout=30) as respuesta:
        texto = respuesta.read().decode("utf-8")
    try:  # se guarda para no descargarlo otra vez
        with open(RUTA_GEOJSON, "w", encoding="utf-8") as archivo:
            archivo.write(texto)
    except OSError:
        pass
    return json.loads(texto)


def centroides(geojson, clave="NOMBDEP"):
    """Centro aproximado de cada departamento (para las etiquetas del mapa)."""
    resultado = {}
    for feature in geojson["features"]:
        geom = feature["geometry"]
        poligonos = geom["coordinates"] if geom["type"] == "MultiPolygon" else [geom["coordinates"]]
        mejor, mejor_area = None, -1.0
        for poligono in poligonos:
            anillo = np.asarray(poligono[0], dtype=float)
            x, y = anillo[:, 0], anillo[:, 1]
            cruz = x * np.roll(y, -1) - np.roll(x, -1) * y
            area = cruz.sum() / 2
            if area != 0 and abs(area) > mejor_area:
                cx = ((x + np.roll(x, -1)) * cruz).sum() / (6 * area)
                cy = ((y + np.roll(y, -1)) * cruz).sum() / (6 * area)
                mejor, mejor_area = (float(cx), float(cy)), abs(area)
        resultado[feature["properties"][clave]] = mejor
    return resultado


def lista_anios(df):
    return sorted(int(a) for a in df[COL_ANIO].unique())


def serie_id(df, dpto):
    """Una fila por año. Perú: promedio de los departamentos (incidencias: suma)."""
    if dpto == NACIONAL:
        indices = [COL_ID, COL_FREC, COL_SEV] + [p["columna"] for p in PILARES.values()]
        serie = df.groupby(COL_ANIO).agg({**{c: "mean" for c in indices}, COL_INCIDENCIAS: "sum"})
    else:
        serie = df.loc[df[COL_DPTO] == dpto].set_index(COL_ANIO)
    return serie.reindex(lista_anios(df))


def corte_id(df, anio, col):
    """Los departamentos en un año, del valor más alto al más bajo."""
    return df.loc[df[COL_ANIO] == anio].sort_values(col, ascending=False).reset_index(drop=True)


def formato_id(col):
    dec = INDICADORES_ID[col]["decimales"]
    return lambda v: numero(v, dec)


# ---- 3.3 INFORM Risk -------------------------------------------------------------
def cargar_inform():
    """Una fila por país (191). La segunda fila del Excel (las escalas) se salta. Si no está, None."""
    if not os.path.exists(ARCHIVO_INFORM):
        return None
    df = pd.read_excel(ARCHIVO_INFORM, sheet_name=HOJA_INFORM, skiprows=[1])
    df.columns = df.columns.astype(str).str.strip()
    columnas = (list(INDICADORES_INFORM) + list(SUBCOMPONENTES_INFORM)
                + ["Rank", "Human"])
    for col in columnas:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df["ISO3"] = df["ISO3"].astype(str).str.strip()
    nombres = {**PAISES_INFORM, **PAISES_INFORM_MAPA,
               **{iso: n for grupo in GRUPOS_INFORM.values() for iso, n in grupo.items()}}
    df["NOMBRE"] = df["ISO3"].map(nombres).fillna(df["COUNTRY"])
    return df.set_index("ISO3")


def clases_inform(col=None):
    """Clases de riesgo del indicador: 4 para el INFORM Risk y 5 para sus componentes."""
    return CLASES_INFORM_RISK if col == "INFORM RISK" else CLASES_INFORM


def clase_inform(valor, col=None):
    """(nombre, color) de la clase de riesgo de un puntaje de 0 a 10."""
    if es_vacio(valor):
        return "Sin dato", C["contexto"]
    clases = clases_inform(col)
    nombre, color = clases[0][0], clases[0][2]
    for n, desde, c in clases:
        if valor >= desde:
            nombre, color = n, c
    return nombre, color


def tabla_alc(inform):
    """Los 21 países de América Latina y el Caribe del ranking."""
    return inform.loc[[iso for iso in PAISES_INFORM if iso in inform.index]]


# ---- 3.4 América Latina (EM-DAT) ---------------------------------------------------
def cargar_latam():
    """Lee EMDAT_LATAM.xlsx (hojas «eventos» y «pbi»). Si no está, devuelve None."""
    if not os.path.exists(ARCHIVO_LATAM):
        return None
    eventos = pd.read_excel(ARCHIVO_LATAM, sheet_name="eventos")
    pbi = pd.read_excel(ARCHIVO_LATAM, sheet_name="pbi").set_index("pais")
    return {"eventos": eventos, "pbi": pbi}


def eventos_periodo(latam, a0, a1):
    e = latam["eventos"]
    return e[e["anio"].between(a0, a1)]


def resumen_paises(latam, a0, a1):
    """Una fila por país: desastres, fallecidos, afectados, daño (miles US$) y costo (% del PBI)."""
    paises = latam["eventos"].drop_duplicates("pais").set_index("pais")[["iso3", "zona"]]
    tabla = eventos_periodo(latam, a0, a1).groupby("pais").agg(
        eventos=("id", "size"), fallecidos=("fallecidos", "sum"), afectados=("afectados", "sum"),
        dano_miles=("dano_miles_usd", "sum"))
    tabla = paises.join(tabla).fillna({"eventos": 0, "fallecidos": 0, "afectados": 0, "dano_miles": 0})
    tabla["costo_pbi"] = tabla["dano_miles"] / (latam["pbi"]["pbi_millones_usd"] * 1000) * 100
    return tabla


def valor_latam(valor, indicador):
    return f"{numero(valor, 1)} %" if indicador == "costo_pbi" else numero(valor, 0)


def texto_periodo(a0, a1):
    return f"{a0}–{a1}" if a0 != a1 else str(a0)


def nombre_corto(tipo):
    return NOMBRES_CORTOS.get(tipo, tipo)


def porcentaje_corto(v):
    """Etiquetas de % del PBI: 0 -> '' ; 0,03 -> '<0,1 %'."""
    if v <= 0:
        return ""
    return "<0,1 %" if v < 0.05 else f"{numero(v, 1)} %"




# ---- 3.5 Estimación de costos (simulador) ----------------------------------------------
COSTOS_ERROR = ""   # si la estimación falla, aquí queda el motivo (se muestra en la página)


def firma_costos():
    """Huella de la base y de la configuración: si cambia, se vuelve a estimar el modelo."""
    with open(ARCHIVO_FEN, "rb") as archivo:
        contenido = hashlib.md5(archivo.read()).hexdigest()
    return f"{contenido}-{FORMA_FEN}-{SIMULADOR_DESDE}-{SIMULADOR_HASTA}-{SORTEOS_FEN}"


def cargar_costos():
    """Lee el modelo de la caché (fen_cache.pkl) o lo estima con BASE_FEN_CONSOLIDADA.xlsx.
    Si falta la base o algo falla, devuelve None y la página explica el motivo."""
    global COSTOS_ERROR
    if not os.path.exists(ARCHIVO_FEN):
        COSTOS_ERROR = f"No se encontró {os.path.basename(ARCHIVO_FEN)} junto a app.py."
        return None
    try:
        firma = firma_costos()
        try:
            with open(ARCHIVO_CACHE_FEN, "rb") as archivo:
                guardado = pickle.load(archivo)
            if guardado.get("firma") == firma:
                return guardado
        except Exception:   # caché ausente o de otra versión de pandas/numpy: se vuelve a estimar
            pass
        costos = preparar_costos()
        costos["firma"] = firma
        try:
            with open(ARCHIVO_CACHE_FEN, "wb") as archivo:
                pickle.dump(costos, archivo)
        except OSError:
            pass
        return costos
    except Exception as error:
        COSTOS_ERROR = f"No se pudo estimar el modelo: {type(error).__name__}: {error}"
        return None


def preparar_costos():
    """Lee la base, estima el modelo (total y 7 sectores) y separa sus piezas:
    costo = exp(parte fija de cada zona y mes + coeficientes del ICEN × ICEN)."""
    base = cargar_base_fen(ARCHIVO_FEN)
    pm = base["pm"]
    mod = estimar_fen(pm, FORMA_FEN)
    periodos = [str(p) for p in pd.period_range(SIMULADOR_DESDE, SIMULADOR_HASTA, freq="M")]
    cero = {p: 0.0 for p in periodos}
    rng = np.random.default_rng(20261015)
    modelos = {}
    for clave, nombre in [("total", "Total")] + list(SECTORES_FEN.items()):
        fit = mod[clave]
        filas = filas_escenario(pm, None, cero)
        X = diseno_nuevo(fit, filas)
        ic = [fit.nombres.index(c) for c in fit.clima]
        io = [j for j in range(len(fit.nombres)) if j not in ic]
        celdas = set(fit.D["zona"] + "·" + fit.D["mes"].astype(str))
        vivo = (filas["unidad"].isin(set(fit.D["unidad"]))
                & (filas["zona"] + "·" + filas["mes"].astype(str)).isin(celdas)).to_numpy()
        V = fit.V_dk[np.ix_(ic, ic)]
        V = (V + V.T) / 2
        w, Q = np.linalg.eigh(V)
        V = (Q * np.clip(w, 0, None)) @ Q.T
        zonas = np.array([c.split("_", 1)[1] for c in fit.clima])
        modelos[nombre] = {
            "eta": np.where(vivo, X[:, io] @ fit.beta[io], -50.0), "periodo": filas["periodo"].astype(str).to_numpy(),
            "dpto": filas["dpto"].astype(str).to_numpy(), "lluvioso": filas["lluvioso"].to_numpy(float),
            "zona_de": (filas["zona"].to_numpy()[:, None] == zonas[None, :]).astype(float),
            "tipos": [c.split("_", 1)[0] for c in fit.clima], "beta": fit.beta[ic],
            "sorteos": rng.multivariate_normal(fit.beta[ic], V, size=SORTEOS_FEN, method="eigh", check_valid="ignore")}
    # Temporadas pasadas (oct-set): costo observado de cada mes, total y por sector
    obs = pm[pm["temporada"].isin(TEMPORADAS_FEN)]
    historico = obs.groupby(["temporada", "mes"]).agg(
        Total=("costo_total_caf", "sum"), **{nombre: (f"costo_{s}_caf", "sum") for s, nombre in SECTORES_FEN.items()})
    historico = historico.reset_index()
    historico["icen_max"] = historico["temporada"].map(base["icen_max"])
    inicial = {p: float(base["trayectoria"].get(p, 0.0)) for p in periodos}
    return {"info": {"mes_base_soles": base["mes_base"], "forma": FORMA_FEN, "unidades": int(pm["unidad"].nunique()),
                     "panel_desde": str(pm["periodo"].min()), "panel_hasta": str(pm["periodo"].max())},
            "forma": FORMA_FEN, "sigma": float(mod["sigma"]), "periodos": periodos, "inicial": inicial,
            "en_supuestos": [i for i, p in enumerate(periodos) if p in base["trayectoria"]],
            "maximos": {p: float(base["max_mes"][int(p[5:7])]) for p in periodos},
            "cuando": {p: str(base["cuando_max"][int(p[5:7])]) for p in periodos},
            "modelos": modelos, "historico": historico}


def matriz_clima(m, x, forma):
    """Columnas del ICEN en el modelo (parte cálida y fría por macrozona) para un ICEN por fila."""
    calido, frio = np.clip(x, 0, None), np.clip(-x, 0, None)
    if forma == "log":
        calido = np.log1p(calido)
    columnas = []
    for tipo in m["tipos"]:
        if tipo == "cal":     # parte cálida (en "lin_lluv": solo meses de lluvia, dic-abr)
            columnas.append(calido * (m["lluvioso"] if forma == "lin_lluv" else 1.0))
        elif tipo == "cas":   # parte cálida en meses secos ("lin_lluv")
            columnas.append(calido * (1 - m["lluvioso"]))
        else:                 # parte fría
            columnas.append(frio)
    return np.column_stack(columnas) * m["zona_de"]


def simular(costos, sector, icen, sorteos=False):
    """Costo esperado de cada unidad × mes con el ICEN de cada mes ({periodo: °C}).
    costo = exp(parte fija + coeficientes del ICEN × ICEN). Con sorteos: una fila por sorteo de coeficientes."""
    m = costos["modelos"][sector]
    X = matriz_clima(m, np.array([icen[p] for p in m["periodo"]], float), costos["forma"])
    if sorteos:
        return np.exp(np.clip(m["eta"][None, :] + m["sorteos"] @ X.T, -50, 50))
    return np.exp(np.clip(m["eta"] + X @ m["beta"], -50, 50))


def icen_usado(costos, icen, tope):
    """Con tope, cada mes usa el menor valor entre tu ICEN y el máximo ya observado en ese mes (2003-2025)."""
    return {p: min(v, costos["maximos"][p]) if tope else v for p, v in icen.items()}


def resumen_simulacion(costos, sector, icen, horizonte=None):
    """Totales, rango de incertidumbre, costo por mes y por departamento del escenario.
    horizonte: lista de meses que se suman (por defecto, todos)."""
    m = costos["modelos"][sector]
    horizonte = horizonte or costos["periodos"]
    dentro = np.isin(m["periodo"], horizonte)
    cero = {p: 0.0 for p in costos["periodos"]}
    esperado, normal = simular(costos, sector, icen), simular(costos, sector, cero)
    k_esperado = simular(costos, sector, icen, sorteos=True)[:, dentro].sum(axis=1)
    k_normal = simular(costos, sector, cero, sorteos=True)[:, dentro].sum(axis=1)
    filas = pd.DataFrame({"periodo": m["periodo"], "dpto": m["dpto"], "esperado": esperado, "normal": normal})
    sub = filas[dentro]
    return {"total": sub["esperado"].sum(), "normal": sub["normal"].sum(),
            "fen": sub["esperado"].sum() - sub["normal"].sum(),
            "fen_p10": np.percentile(k_esperado - k_normal, 10), "fen_p90": np.percentile(k_esperado - k_normal, 90),
            "sorteos_total": k_esperado, "horizonte": list(horizonte),
            "por_mes": filas.groupby("periodo")[["esperado", "normal"]].sum().reindex(costos["periodos"]),
            "por_dpto": sub.groupby("dpto")[["esperado", "normal"]].sum()}


def monto(millones, moneda="S/"):
    """Montos en millones: 999 -> 'S/ 999 millones'; 10311 -> 'S/ 10,3 mil millones'."""
    if es_vacio(millones):
        return "—"
    if abs(millones) >= 1000:
        return f"{moneda} {numero(millones / 1000, 1)} mil millones"
    return f"{moneda} {numero(millones, 0)} millones"


def soles(valor):
    return monto(valor, "S/")


def mes_corto(periodo):
    """'2026-10' -> 'Oct 2026'"""
    anio, mes = str(periodo)[:7].split("-")
    return f"{MESES[int(mes) - 1][:3]} {anio}"


def mes_texto(periodo):
    """'2026-09' -> 'septiembre 2026'"""
    anio, mes = str(periodo)[:7].split("-")
    return f"{MESES[int(mes) - 1].lower()} {anio}"


def temporada_texto(temporada):
    """2017 -> '2016-17'"""
    return f"{int(temporada) - 1}-{str(int(temporada))[-2:]}"


# ---- 3.6 Motor del modelo FEN (copiado de fen_motor.py; así app.py no necesita otro archivo) -----------
# PPML de panel: efectos fijos de unidad y de zona × mes, tendencia por zona, control de registro e ICEN
# cálido y frío por macrozona. Mismo modelo de FEN_replica.py.
ZONAS_FEN = ["costa_norte", "costa_centro", "costa_sur", "sierra_norte", "sierra_centro", "sierra_sur", "selva"]
SECTORES_FEN = {"vivienda": "Vivienda", "educacion": "Educación (locales escolares)",
                "salud": "Salud (establecimientos)", "carreteras": "Carreteras y caminos rurales",
                "puentes": "Puentes", "cultivos": "Cultivos (agricultura)", "pecuario": "Ganado"}
TEMPORADAS_FEN = list(range(2004, 2026))          # temporadas completas oct-set 2003-04 ... 2024-25
Z = ZONAS_FEN
TEMPORADAS = TEMPORADAS_FEN


def disenar(df: pd.DataFrame, continuas: list[str], efectos: list[str | tuple]) -> tuple[np.ndarray, list[str]]:
    """Matriz X = [intercepto, continuas, dummies de efectos fijos (sin la primera categoría)].
    Un efecto fijo puede ser una columna o una tupla de columnas (interacción)."""
    cols, nombres = [np.ones(len(df))], ["const"]
    for c in continuas:
        cols.append(df[c].to_numpy(dtype=float))
        nombres.append(c)
    for e in efectos:
        if isinstance(e, tuple):
            key = df[list(e)].astype(str).agg("·".join, axis=1)
            nom = "·".join(e)
        else:
            key = df[e].astype(str)
            nom = e
        cats = pd.Categorical(key)
        codes = cats.codes
        for j, cat in enumerate(cats.categories[1:], start=1):
            cols.append((codes == j).astype(float))
            nombres.append(f"FE[{nom}={cat}]")
    return np.column_stack(cols), nombres


def quitar_separados(y: np.ndarray, grupos: list[np.ndarray]) -> np.ndarray:
    """Para Poisson con efectos fijos: elimina observaciones de grupos cuyo y es todo cero
    (separación; Correia, Guimarães y Zylkin 2019). Devuelve máscara de observaciones válidas."""
    ok = np.ones(len(y), dtype=bool)
    cambio = True
    while cambio:
        cambio = False
        for g in grupos:
            s = pd.Series(y[ok]).groupby(g[ok]).transform("sum").to_numpy()
            mal = s <= 0
            if mal.any():
                idx = np.where(ok)[0][mal]
                ok[idx] = False
                cambio = True
    return ok


class Ajuste:
    def __init__(self, **kw):
        self.__dict__.update(kw)

    def coef(self, nombre):
        return self.beta[self.nombres.index(nombre)]


def _familia(fam, alpha=0.0):
    if fam == "poisson":
        return (lambda mu: mu), (lambda mu: mu)                          # V(mu), peso IRLS = mu^2/V
    if fam == "gamma":
        return (lambda mu: mu ** 2), (lambda mu: np.ones_like(mu))
    if fam == "nb2":
        return (lambda mu: mu + alpha * mu ** 2), (lambda mu: mu / (1 + alpha * mu))
    raise ValueError(fam)


def ajustar(y, X, familia="poisson", nombres=None, alpha=0.0, beta0=None, maxit=200, tol=1e-10, offset=None):
    """IRLS con enlace log (poisson, gamma o nb2)."""
    y = np.asarray(y, float)
    off = np.zeros(len(y)) if offset is None else np.asarray(offset, float)
    n, k = X.shape
    V, Wf = _familia(familia, alpha)
    if beta0 is None:
        beta = np.zeros(k)
        beta[0] = np.log(max(np.mean(y), 1e-12))
    else:
        beta = beta0.copy()
    dev_old = devianza(y, np.exp(np.clip(X @ beta + off, -50, 50)), familia, alpha)
    for it in range(maxit):
        eta = np.clip(X @ beta + off, -50, 50)
        mu = np.exp(eta)
        w = Wf(mu)
        z = eta - off + (y - mu) / mu
        XtW = X.T * w
        A = XtW @ X
        try:
            b_new = np.linalg.solve(A + 1e-12 * np.eye(k), XtW @ z)
        except np.linalg.LinAlgError:
            b_new = np.linalg.lstsq(A, XtW @ z, rcond=None)[0]
        # paso amortiguado si la deviance sube
        # paso amortiguado: se reduce a la mitad mientras la deviance no baje (IRLS monótono)
        d_eta = X @ (b_new - beta)
        paso = min(1.0, 5.0 / max(np.max(np.abs(d_eta)), 1e-12))     # no mover η más de 5 por iteración
        b_try = beta + paso * (b_new - beta)
        dev = devianza(y, np.exp(np.clip(X @ b_try + off, -50, 50)), familia, alpha)
        while (not np.isfinite(dev) or dev > dev_old + 1e-9 * abs(dev_old)) and paso > 1e-6:
            paso /= 2
            b_try = beta + paso * (b_new - beta)
            dev = devianza(y, np.exp(np.clip(X @ b_try + off, -50, 50)), familia, alpha)
        b_new = b_try
        conv = abs(dev_old - dev) / (abs(dev) + 0.1) < tol
        beta, dev_old = b_new, dev
        if conv:
            break
    eta = np.clip(X @ beta + off, -50, 50)
    mu = np.exp(eta)
    w = Wf(mu)
    H = (X.T * w) @ X
    u = (y - mu) * mu / V(mu)                     # score_i = x_i * u_i
    fit = Ajuste(beta=beta, mu=mu, eta=eta, u=u, H=H, X=X, y=y, nombres=nombres or [f"x{j}" for j in range(k)],
                 familia=familia, dev=dev_old, iter=it + 1, alpha=alpha)
    if familia == "gamma":
        fit.phi = float(np.sum(((y - mu) / mu) ** 2) / max(n - k, 1))
    return fit


def devianza(y, mu, familia, alpha=0.0):
    mu = np.clip(mu, 1e-300, None)
    if familia == "poisson":
        t = np.where(y > 0, y * np.log(np.where(y > 0, y, 1) / mu), 0.0)
        return float(2 * np.sum(t - (y - mu)))
    if familia == "gamma":
        return float(2 * np.sum(-np.log(y / mu) + (y - mu) / mu))
    if familia == "nb2":
        a = alpha
        t1 = np.where(y > 0, y * np.log(np.where(y > 0, y, 1) / mu), 0.0)
        t2 = (y + 1 / a) * np.log((1 + a * y) / (1 + a * mu))
        return float(2 * np.sum(t1 - t2))
    raise ValueError(familia)


def _Hinv(fit):
    return np.linalg.pinv(fit.H)


def vcov_hc(fit):
    S = (fit.X.T * fit.u ** 2) @ fit.X
    Hi = _Hinv(fit)
    return Hi @ S @ Hi


def vcov_cluster(fit, grupos):
    g = pd.Categorical(grupos).codes
    G = g.max() + 1
    sc = fit.X * fit.u[:, None]
    h = np.zeros((G, sc.shape[1]))
    np.add.at(h, g, sc)
    S = h.T @ h * G / (G - 1)
    Hi = _Hinv(fit)
    fit.gl_cl = G - 1
    return Hi @ S @ Hi


def vcov_dk(fit, tiempo, L=None):
    """Driscoll-Kraay (1998): suma los scores de todas las unidades en cada período y aplica
    Newey-West (Bartlett) sobre el tiempo. Robusto a choques comunes (el ICEN es el mismo para
    todas las unidades en un mes) y a autocorrelación."""
    tcodes = pd.Categorical(tiempo, ordered=True).codes
    T = tcodes.max() + 1
    if L is None:
        L = int(np.floor(4 * (T / 100) ** (2 / 9)))
    sc = fit.X * fit.u[:, None]
    h = np.zeros((T, sc.shape[1]))
    np.add.at(h, tcodes, sc)
    S = h.T @ h
    for l in range(1, L + 1):
        G = h[l:].T @ h[:-l]
        S += (1 - l / (L + 1)) * (G + G.T)
    Hi = _Hinv(fit)
    fit.L_dk = L
    return Hi @ S @ Hi


def robustecer(fit, tiempo=None, cluster=None, L=None):
    fit.V_hc = vcov_hc(fit)
    if tiempo is not None:
        fit.V_dk = vcov_dk(fit, tiempo, L)
    if cluster is not None:
        fit.V_cl = vcov_cluster(fit, cluster)
    return fit


def agregar_clima(D: pd.DataFrame, forma: str = "lin", tau: float | None = None, var: str = "ICEN",
                  extra: str | None = None, zonas=Z, pref="") -> list[str]:
    """Agrega columnas de clima por zona y devuelve sus nombres.
    forma='lin'      : parte cálida (índice+) y parte fría (índice−).
    forma='lin_lluv' : parte cálida separada en meses de lluvia (dic-abr, 'cal_') y meses secos ('cas_'), y parte fría.
    forma='log'      : log(1 + índice+) y parte fría."""
    x = D[var]
    xp, xn = x.clip(lower=0), (-x).clip(lower=0)
    if forma == "log":
        xp = np.log1p(xp)
    cols = []
    for z in zonas:
        m = (D["zona"] == z).astype(float)
        if forma == "lin_lluv":
            D[f"{pref}cal_{z}"] = xp * m * D["lluvioso"]
            D[f"{pref}cas_{z}"] = xp * m * (1 - D["lluvioso"])
            cols += [f"{pref}cal_{z}", f"{pref}cas_{z}"]
        else:
            D[f"{pref}cal_{z}"] = xp * m
            cols.append(f"{pref}cal_{z}")
        D[f"{pref}fri_{z}"] = xn * m
        cols.append(f"{pref}fri_{z}")
        if extra:
            D[f"{pref}ext_{z}"] = D[extra] * m
            cols.append(f"{pref}ext_{z}")
    return cols


def agregar_tendencias(D: pd.DataFrame, zonas=Z) -> list[str]:
    for z in zonas:
        D[f"tend_{z}"] = D["t"] * (D["zona"] == z)
    return [f"tend_{z}" for z in zonas]


def ppml_panel(pm: pd.DataFrame, y: str = "costo_total_caf", forma="lin", tau=None, var="ICEN", extra=None,
               efectos=("unidad", ("zona", "mes")), tendencias=True, registro=True, cl=True):
    D = pm.copy()
    clima = agregar_clima(D, forma, tau, var, extra)
    cont = clima + (agregar_tendencias(D) if tendencias else []) + (["log_registro"] if registro else [])
    yv = D[y].to_numpy(dtype=float)
    ok = np.isfinite(yv) & D[cont].notna().all(axis=1).to_numpy()
    D, yv = D[ok].reset_index(drop=True), yv[ok]
    grupos = [D[e].astype(str).to_numpy() if not isinstance(e, tuple) else D[list(e)].astype(str).agg("·".join, axis=1).to_numpy()
              for e in efectos]
    ok = quitar_separados(yv, grupos)
    D, yv = D[ok].reset_index(drop=True), yv[ok]
    X, nm = disenar(D, cont, list(efectos))
    keep = X.any(axis=0)
    keep[0] = True
    X, nm = X[:, keep], [n for n, k in zip(nm, keep) if k]
    clima = [c for c in clima if c in nm]
    fit = ajustar(yv, X, "poisson", nm)
    robustecer(fit, tiempo=D["periodo"].astype(str).to_numpy(), cluster=D["temporada"].to_numpy() if cl else None)
    fit.D, fit.clima, fit.cont, fit.efectos, fit.yname = D, clima, cont, efectos, y
    fit.forma, fit.tau, fit.var, fit.extra = forma, tau, var, extra
    fit.tendencias, fit.registro = tendencias, registro
    return fit


def loso_cv(pm, forma="lin", tau=None, var="ICEN", extra=None, temporadas=TEMPORADAS, y="costo_total_caf"):
    """Validación cruzada dejando fuera una temporada completa: deviance Poisson fuera de muestra y
    error del total nacional de la temporada (en log)."""
    full = ppml_panel(pm, y, forma, tau, var, extra, cl=False)
    D, X, b0 = full.D, full.X, full.beta
    yv = full.y
    dev, lr, filas = 0.0, [], []
    for h in temporadas:
        tr = (D["temporada"] != h).to_numpy()
        te = ~tr
        if te.sum() == 0:
            continue
        keep = X[tr].any(axis=0)
        keep[0] = True
        fh = ajustar(yv[tr], X[tr][:, keep], "poisson", beta0=b0[keep])
        m = np.exp(np.clip(X[te][:, keep] @ fh.beta, -50, 50))
        dev += devianza(yv[te], m, "poisson")
        lr.append(np.log(m.sum() / yv[te].sum()))
        filas.append({"temporada": h, "observado": yv[te].sum(), "predicho_fuera_de_muestra": m.sum()})
    return {"dev_cv": dev, "rmse_log": float(np.sqrt(np.mean(np.square(lr)))), "sesgo_log": float(np.mean(lr)),
            "detalle": pd.DataFrame(filas), "dev_in": full.dev}


def filas_escenario(pm: pd.DataFrame, ind: pd.DataFrame, trayectoria: dict, enos: float | dict | None = None,
                    base_temporada: int = 2025) -> pd.DataFrame:
    """Una fila por unidad × mes de la trayectoria, con la tendencia y el registro de la temporada base."""
    base = pm[pm["temporada"] == base_temporada][["unidad", "dpto", "region", "zona", "mes", "t", "log_registro"]]
    out = []
    for per, icen in trayectoria.items():
        per = pd.Period(per, "M")
        r = base[base["mes"] == per.month].copy()
        r["periodo"] = per
        r["ICEN"] = float(icen)
        r["lluvioso"] = float(per.month in (12, 1, 2, 3, 4))
        if enos is not None:
            r["ENOS"] = float(enos[str(per)] if isinstance(enos, dict) else enos)
        out.append(r)
    return pd.concat(out, ignore_index=True)


def diseno_nuevo(fit, Dn: pd.DataFrame) -> np.ndarray:
    """Construye X para filas nuevas con exactamente las columnas del modelo estimado."""
    Dn = Dn.copy()
    agregar_clima(Dn, fit.forma, fit.tau, fit.var, fit.extra)
    if fit.tendencias:
        agregar_tendencias(Dn)
    X = np.zeros((len(Dn), len(fit.nombres)))
    claves = {}
    for j, n in enumerate(fit.nombres):
        if n == "const":
            X[:, j] = 1.0
        elif n.startswith("FE["):
            k, v = n[3:-1].split("=", 1)
            if k not in claves:
                cols = k.split("·")
                claves[k] = Dn[cols].astype(str).agg("·".join, axis=1).to_numpy() if len(cols) > 1 else Dn[k].astype(str).to_numpy()
            X[:, j] = (claves[k] == v).astype(float)
        else:
            X[:, j] = Dn[n].to_numpy(dtype=float)
    return X



def cargar_base_fen(ruta):
    """Lee de BASE_FEN_CONSOLIDADA.xlsx el panel mensual, la trayectoria del ICEN y el mes de los precios."""
    H = pd.read_excel(ruta, sheet_name=["panel_mes", "supuestos_proyeccion", "ipc"])
    pm = H["panel_mes"]
    pm["periodo"] = pd.PeriodIndex(pm["periodo"].astype(str), freq="M")
    sup = H["supuestos_proyeccion"]
    fila = sup.index[sup.iloc[:, 0].astype(str) == "periodo"][0]
    sup = sup.iloc[fila + 1:, :2].dropna()
    trayectoria = {str(p).strip(): float(v) for p, v in sup.itertuples(index=False)}
    obs = pm[pm["periodo"] <= pd.Period("2025-12", "M")]
    max_mes = obs.groupby("mes")["ICEN"].max()
    cuando = obs.loc[obs.groupby("mes")["ICEN"].idxmax(), ["mes", "periodo"]].set_index("mes")["periodo"].astype(str)
    icen_max = (pm[pm["temporada"].isin(TEMPORADAS_FEN) & pm["mes"].isin([12, 1, 2, 3, 4])]
                .groupby("temporada")["ICEN"].max())
    return {"pm": pm, "trayectoria": trayectoria, "max_mes": max_mes, "cuando_max": cuando, "icen_max": icen_max,
            "mes_base": str(H["ipc"]["periodo"].iloc[-1])}


def estimar_fen(pm, forma):
    """Modelo del costo total y de cada sector, y el error típico de una temporada (validación dejando una fuera)."""
    modelos = {"total": ppml_panel(pm, forma=forma)}
    for s in SECTORES_FEN:
        modelos[s] = ppml_panel(pm, y=f"costo_{s}_caf", forma=forma, cl=False)
    modelos["sigma"] = loso_cv(pm, forma)["rmse_log"]
    return modelos


# ---- 3.7 Pronóstico climático (SENAMHI) ---------------------------------------------------------------
DIAS_SEMANA = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
OTRAS_LOCALIDADES = "Otras localidades"   # localidades que no se pudieron ubicar en el mapa


def ahora_lima():
    """Fecha y hora de Lima (el servidor de Render está en hora UTC; el Perú no cambia de hora)."""
    return pd.Timestamp.now(tz="UTC").tz_localize(None) - pd.Timedelta(hours=5)


def normalizar(texto):
    """'Sta. Rita de Castilla' -> 'SANTA RITA DE CASTILLA' (mayúsculas, sin tildes)."""
    s = str(texto if texto is not None else "").strip().upper().replace("STA.", "SANTA").replace("STO.", "SANTO")
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s)


def descargar_geojson(url, ruta):
    """Lee el mapa de la carpeta; si no está, lo descarga y lo guarda ahí."""
    if os.path.exists(ruta):
        with open(ruta, encoding="utf-8") as archivo:
            return json.load(archivo)
    with urllib.request.urlopen(url, timeout=60) as respuesta:
        texto = respuesta.read().decode("utf-8")
    try:
        with open(ruta, "w", encoding="utf-8") as archivo:
            archivo.write(texto)
    except OSError:
        pass
    return json.loads(texto)


def simplificar_provincias(geo, decimales=2):
    """Mapa de provincias más liviano (coordenadas con 2 decimales, ~1 km) para que el tablero cargue rápido.
    Una sola figura por provincia."""
    rasgos = {}
    for f in geo["features"]:
        p, g = f["properties"], f.get("geometry")
        if not g:
            continue
        poligonos = g["coordinates"] if g["type"] == "MultiPolygon" else [g["coordinates"]]
        nuevos = []
        for poligono in poligonos:
            anillos = []
            for anillo in poligono:
                puntos = []
                for x, y in anillo:
                    punto = [round(x, decimales), round(y, decimales)]
                    if not puntos or puntos[-1] != punto:
                        puntos.append(punto)
                if len(puntos) >= 4:
                    anillos.append(puntos)
                elif not anillos:   # el borde exterior es muy pequeño: se omite el polígono
                    break
            if anillos:
                nuevos.append(anillos)
        if not nuevos:
            continue
        clave = str(p.get("FIRST_IDPR") or p.get("IDPROV"))
        if clave in rasgos:   # la misma provincia en otra pieza: se junta (el mapa solo pintaría la primera)
            rasgos[clave]["geometry"]["coordinates"] += nuevos
            continue
        nombre = p.get("NOMBPROV", "")
        rasgos[clave] = {"type": "Feature", "geometry": {"type": "MultiPolygon", "coordinates": nuevos},
                         "properties": {"IDPROV": clave, "NOMBPROV": CORREGIR_PROVINCIAS.get(nombre, nombre),
                                        "NOMBDEP": normalizar(p.get("FIRST_NOMB") or p.get("NOMBDEP"))}}
    return {"type": "FeatureCollection", "features": list(rasgos.values())}


# Nombres mal escritos en el mapa de provincias (Piura y Víctor Fajardo vienen en dos piezas, una con error)
CORREGIR_PROVINCIAS = {"PUIRA": "PIURA", "VICTOR FAFARDO": "VICTOR FAJARDO"}


_MAPAS_PRONOSTICO = {"provincias": None, "distritos": None, "lugares": {}}   # se calculan una sola vez


def geo_provincias():
    if _MAPAS_PRONOSTICO["provincias"] is None:
        _MAPAS_PRONOSTICO["provincias"] = simplificar_provincias(descargar_geojson(URL_GEOJSON_PROV, RUTA_GEOJSON_PROV))
    return _MAPAS_PRONOSTICO["provincias"]


def ubicar_localidades(pares):
    """(departamento, localidad) -> distrito, provincia y punto del mapa. Las que no se encuentran quedan
    fuera del mapa (pero sí salen en el detalle). Lo ya ubicado se guarda para la próxima vez."""
    lugares = _MAPAS_PRONOSTICO["lugares"]
    faltan = [par for par in pares if par not in lugares]
    if faltan:
        if _MAPAS_PRONOSTICO["distritos"] is None:
            dist = descargar_geojson(URL_GEOJSON_DIST, RUTA_GEOJSON_DIST)
            dist = {"features": [f for f in dist["features"] if f.get("geometry")]}   # algunos no traen forma
            centros = centroides(dist, "IDDIST")
            por_nombre = {}
            for f in dist["features"]:
                p = f["properties"]
                dep, capital = normalizar(p["NOMBDEP"]), p.get("NOM_CAP") or ""
                nombres = [p["NOMBDIST"], re.sub(r"\s*/\d+|\s*\(.*\)", "", capital)]
                nombres += re.findall(r"\((.*?)\)", capital)          # «ESPINAR (YAURI)» -> también «YAURI»
                if p["NOMBDIST"] == p["NOMBPROV"]:
                    nombres.append(p["NOMBPROV"])
                for n in nombres:
                    por_nombre.setdefault((dep, normalizar(n)), []).append(p)
            _MAPAS_PRONOSTICO["distritos"] = (por_nombre, centros)
        por_nombre, centros = _MAPAS_PRONOSTICO["distritos"]
        for dep, loc in faltan:
            dep_d, nombre, provincia = ALIAS_LOCALIDADES.get((dep, loc), (dep, loc, None))
            candidatos = por_nombre.get((dep_d, nombre), [])
            if provincia:
                candidatos = [p for p in candidatos if normalizar(p["NOMBPROV"]) == provincia] or candidatos
            if candidatos and centros.get(candidatos[0]["IDDIST"]):
                p = candidatos[0]
                lon, lat = centros[p["IDDIST"]]
                lugares[(dep, loc)] = {"idprov": str(p["IDPROV"]), "provincia": p["NOMBPROV"].title(),
                                       "distrito": p["NOMBDIST"].title(), "lon": lon, "lat": lat}
            else:
                lugares[(dep, loc)] = {}
    return {par: lugares.get(par, {}) for par in pares}


def fecha_pronostico(texto, hoy=None):
    """'martes, 24 de noviembre' -> fecha (el año es el actual; en diciembre-enero se ajusta)."""
    m = re.search(r"(\d{1,2})\s+de\s+([A-Za-záéíóúÁÉÍÓÚ]+)", str(texto))
    meses = [normalizar(x) for x in MESES]
    if not m or normalizar(m.group(2)) not in meses:
        return pd.NaT
    hoy = hoy or ahora_lima()
    mes = meses.index(normalizar(m.group(2))) + 1
    anio = hoy.year + (1 if mes == 1 and hoy.month == 12 else 0) - (1 if mes == 12 and hoy.month == 1 else 0)
    return pd.Timestamp(year=anio, month=mes, day=int(m.group(1)))


def dia_corto(fecha):
    """2026-11-24 -> 'Mar 24 nov'"""
    return f"{DIAS_SEMANA[fecha.weekday()][:3]} {fecha.day} {MESES[fecha.month - 1][:3].lower()}"


def dia_largo(fecha):
    """2026-11-24 -> 'martes 24 de noviembre'"""
    return f"{DIAS_SEMANA[fecha.weekday()].lower()} {fecha.day} de {MESES[fecha.month - 1].lower()}"


def nivel_lluvia(descripcion):
    """0 sin lluvia · 1 ligera o llovizna · 2 moderada · 3 fuerte o tormenta (según el texto del SENAMHI)."""
    t = descripcion.lower()
    if re.search(r"lluvias? (fuertes?|intensas?)|tormenta|granizo|chubascos? fuertes?", t):
        return 3
    if re.search(r"lluvias? moderadas?|chubascos? moderados?", t):
        return 2
    resto = re.sub(r"tendencia a (lluvias?|chubascos?|lloviznas?)", "", t)
    resto = re.sub(r"(lluvias?|chubascos?) liger[ao]s?|lloviznas?( liger[ao]s?)?", "", resto)
    if re.search(r"lluvia|chubasco", resto):     # «con lluvia» sin decir la intensidad: moderada
        return 2
    if re.search(r"lluvia|chubasco|llovizna", t):
        return 1
    return 0


def clase_temperatura(tmax, tmin):
    """0 helada · 1 frío · 2 templado · 3 calor · 4 calor intenso."""
    if tmin <= HELADA:
        return 0
    if tmin <= TEMPERATURA_BAJA:
        return 1
    if tmax >= UMBRALES_CALOR[-1]:
        return 4
    if tmax >= TEMPERATURA_ALTA:
        return 3
    return 2


def mas_intensa(clases):
    """La clase más alejada de lo normal (2); si empatan temperatura alta y baja, la baja."""
    return max(clases, key=lambda k: (abs(k - 2), -k))


# ---- Lectura automática de la página del SENAMHI (mismo código del archivo de scraping) ----------------
SELECTOR_DETALLE_SENAMHI = 'a[href*="pronostico-detalle"]'


def _numero_web(texto):
    m = re.search(r"-?\d+(?:[.,]\d+)?", texto or "")
    return float(m.group(0).replace(",", ".")) if m else None


def _texto_web(tag):
    return " ".join(tag.get_text(" ", strip=True).split()) if tag else ""


def _primero_web(nodo, *selectores):
    """El primer selector que encuentre algo, en el orden dado."""
    for selector in selectores:
        tag = nodo.select_one(selector)
        if tag:
            return tag
    return None


def _de_la_fila(nodo, fila):
    """True si el nodo es de esta fila y no de otra fila de localidad metida dentro de ella."""
    for ancestro in nodo.parents:
        if ancestro is fila:
            return True
        if ancestro.name == "tr" and ancestro.select_one(SELECTOR_DETALLE_SENAMHI):
            return False
    return False


def _descripcion_web(bloque):
    """Texto del pronóstico de un día: su recuadro, el título del ícono o, si no, el texto más largo del bloque."""
    texto = _texto_web(_primero_web(bloque, "div.col-sm-5", "p"))
    if texto:
        return texto
    imagen = bloque.select_one("img")
    for atributo in ("title", "alt", "data-original-title"):
        valor = (imagen.get(atributo) or "").strip() if imagen else ""
        if len(valor) > 15:
            return valor
    largos = [t for t in bloque.stripped_strings if len(t) > 15 and re.search(r"[A-Za-z]{4}", t)
              and not re.search(r"\d{1,2}\s+de\s+[a-z]+", t.lower())]
    return max(largos, key=len) if largos else ""


def descargar_pronostico_web(intentos=3, espera=40):
    """Lee la tabla nacional del pronóstico en la página del SENAMHI. Devuelve una fila por localidad y día."""
    import requests
    from bs4 import BeautifulSoup
    cabeceras = {"User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
                                "Chrome/128.0.0.0 Safari/537.36"), "Referer": URL_SENAMHI}
    error = None
    for intento in range(intentos):
        try:
            respuesta = requests.get(URL_SENAMHI, headers=cabeceras, timeout=espera)
            respuesta.raise_for_status()
            break
        except Exception as e:
            error = e
            time.sleep(2 * (intento + 1))
    else:
        raise error
    if not respuesta.encoding or respuesta.encoding.lower() == "iso-8859-1":
        respuesta.encoding = respuesta.apparent_encoding or "utf-8"
    try:
        sopa = BeautifulSoup(respuesta.text, "lxml")
    except Exception:
        sopa = BeautifulSoup(respuesta.text, "html.parser")
    registros = []
    for tr in sopa.select("table tr"):
        enlace = next((a for a in tr.select(SELECTOR_DETALLE_SENAMHI) if _de_la_fila(a, tr)), None)
        if not enlace:
            continue
        url = urllib.parse.urljoin("https://www.senamhi.gob.pe/", enlace.get("href", "").strip())
        consulta = urllib.parse.parse_qs(urllib.parse.urlparse(url).query)
        celdas = [td for td in tr.find_all("td") if _de_la_fila(td, tr)]
        textos = [t for t in celdas[0].stripped_strings if t] if celdas else []
        if not textos:
            continue
        if " - " in textos[0]:   # formato nuevo: «BAGUA GRANDE - AMAZONAS»
            localidad, departamento = [x.strip() for x in textos[0].rsplit(" - ", 1)]
        else:
            departamento, localidad = (textos[0], textos[1]) if len(textos) >= 2 else ("", textos[0])
        for bloque in [b for b in tr.select("div.row.m-3") if _de_la_fila(b, tr)]:
            tmax = _primero_web(bloque, "h1.text-danger", "span.text-danger", ".text-danger")
            tmin = _primero_web(bloque, "h1.text-primary", "span.text-primary", ".text-primary")
            imagen = bloque.select_one("img")
            registros.append({
                "cod_dp": consulta.get("dp", [""])[0].zfill(2),
                "departamento": departamento.upper(),
                "cod_localidad": consulta.get("localidad", [""])[0].zfill(4),
                "localidad": localidad.upper(),
                "fecha_texto": _texto_web(_primero_web(bloque, "div.col-sm-3", "strong")),
                "temp_max_c": _numero_web(tmax.get_text(strip=True)) if tmax else None,
                "temp_min_c": _numero_web(tmin.get_text(strip=True)) if tmin else None,
                "descripcion": _descripcion_web(bloque),
                "icono": ((imagen.get("src") or imagen.get("data-src") or "") if imagen else "").split("/")[-1],
                "url_detalle": url})
    tabla = pd.DataFrame(registros)
    if tabla.empty:
        raise ValueError("La página del SENAMHI no trajo pronósticos (¿cambió su diseño?).")
    return tabla


def archivo_pronostico():
    return next((r for r in ARCHIVOS_PRONOSTICO if os.path.exists(r)), None)


def preparar_pronostico(crudo, origen, actualizado):
    """Una fila por localidad y día, con la clase de cada botón y su lugar en el mapa."""
    df = crudo.copy()
    df.columns = df.columns.astype(str).str.strip()
    # Las descargas viejas repetían filas: la primera de cada localidad y día es la que vale
    df = df.drop_duplicates(subset=["cod_dp", "cod_localidad", "fecha_texto"], keep="first").copy()
    # Formato nuevo del SENAMHI: «BAGUA GRANDE - AMAZONAS» en departamento y la fecha en localidad
    partes = df["departamento"].astype(str).str.rsplit(" - ", n=1)
    arreglar = (partes.str.len() == 2) & df["localidad"].astype(str).str.contains(r"\d{1,2} DE ", case=False)
    df.loc[arreglar, "localidad"] = partes[arreglar].str[0].str.strip()
    df.loc[arreglar, "departamento"] = partes[arreglar].str[1].str.strip()
    df["dpto"] = df["departamento"].map(normalizar)
    df["clave_loc"] = df["localidad"].map(normalizar)
    df["localidad"] = df["localidad"].astype(str).str.strip().str.title()
    df["tmax"] = pd.to_numeric(df["temp_max_c"], errors="coerce")
    df["tmin"] = pd.to_numeric(df["temp_min_c"], errors="coerce")
    df["descripcion"] = df["descripcion"].fillna("").astype(str).str.strip().str.replace(" ,", ",")
    df["fecha"] = [fecha_pronostico(t) for t in df["fecha_texto"]]
    df = df.dropna(subset=["fecha", "tmax", "tmin"]).reset_index(drop=True)
    icono = df["icono"].astype(str).str.strip() if "icono" in df else pd.Series("", index=df.index)
    sin_texto = df["descripcion"] == ""
    df["c_lluvia"] = np.where(sin_texto, icono.map(LLUVIA_POR_ICONO).fillna(0),
                              df["descripcion"].map(nivel_lluvia)).astype(int)
    df["c_temperatura"] = [clase_temperatura(a, b) for a, b in zip(df["tmax"], df["tmin"])]
    despejado = (df["descripcion"].str.lower().str.contains("despejado|brillo solar")
                 | (sin_texto & icono.isin(ICONOS_DESPEJADO)))
    df["c_seco"] = np.where(df["c_lluvia"] > 0, 2, np.where(despejado, 0, 1))
    try:
        lugares = ubicar_localidades(set(zip(df["dpto"], df["clave_loc"])))
        geo_prov = geo_provincias()
    except Exception:   # sin mapas: el tablero funciona igual, sin colores por provincia
        lugares, geo_prov = {}, {"type": "FeatureCollection", "features": []}
    for col in ("idprov", "provincia", "distrito", "lon", "lat"):
        df[col] = [lugares.get(k, {}).get(col) for k in zip(df["dpto"], df["clave_loc"])]
    df["provincia"] = df["provincia"].fillna("")
    df["distrito"] = df["distrito"].fillna(df["localidad"])
    return {"datos": df, "fechas": [pd.Timestamp(f) for f in sorted(df["fecha"].unique())], "geo_prov": geo_prov,
            "nombres_prov": {f["properties"]["IDPROV"]: f["properties"]["NOMBPROV"].title()
                             for f in geo_prov["features"]},
            "sin_mapa": sorted(df.loc[df["idprov"].isna(), "localidad"].unique()),
            "origen": origen, "actualizado": actualizado}


def cargar_pronostico(web=True, intentos=3, espera=40):
    """Primero la página del SENAMHI; si no responde, el último Excel de la carpeta. Si no hay nada, None."""
    if web:
        try:
            crudo = descargar_pronostico_web(intentos=intentos, espera=espera)
            _PRONOSTICO["error"] = ""
            return preparar_pronostico(crudo, "web", ahora_lima().strftime("%d/%m/%Y %H:%M"))
        except Exception as error:
            _PRONOSTICO["error"] = f"{type(error).__name__}: {error}"
    ruta = archivo_pronostico()
    if ruta is None:
        return None
    crudo = pd.read_excel(ruta, sheet_name=HOJA_PRONOSTICO)
    consulta = pd.to_datetime(crudo.get("fecha_consulta"), errors="coerce") if "fecha_consulta" in crudo else None
    if consulta is not None and consulta.notna().any():
        actualizado = consulta.max().strftime("%d/%m/%Y %H:%M")
    else:
        actualizado = fecha_excel(ruta) or "—"
    return preparar_pronostico(crudo, "excel", actualizado)


# Pronóstico que se muestra y su actualización automática (en segundo plano, sin hacer esperar a nadie)
_PRONOSTICO = {"datos": None, "revisado": 0.0, "actualizando": False, "error": ""}
_CANDADO_PRONOSTICO = threading.Lock()


def iniciar_pronostico():
    """Al encender el tablero: un intento rápido en la web del SENAMHI y, si falla, el Excel."""
    _PRONOSTICO["datos"] = cargar_pronostico(web=LEER_WEB_SENAMHI, intentos=1, espera=10)
    _PRONOSTICO["revisado"] = time.time()
    return _PRONOSTICO["datos"]


def pronostico_vigente():
    return _PRONOSTICO["datos"]


def revisar_pronostico():
    """Si el pronóstico ya está viejo, pide uno nuevo a la web del SENAMHI en segundo plano."""
    if not LEER_WEB_SENAMHI:
        return
    datos = _PRONOSTICO["datos"]
    al_dia = (datos is not None and datos["origen"] == "web"
              and datos["fechas"] and datos["fechas"][0].date() >= ahora_lima().date())
    espera = ACTUALIZAR_PRONOSTICO_HORAS * 3600 if al_dia else REINTENTAR_PRONOSTICO_MINUTOS * 60
    if time.time() - _PRONOSTICO["revisado"] < espera:
        return
    with _CANDADO_PRONOSTICO:
        if _PRONOSTICO["actualizando"]:
            return
        _PRONOSTICO["actualizando"] = True
    threading.Thread(target=_actualizar_pronostico, daemon=True).start()


def _actualizar_pronostico():
    try:
        crudo = descargar_pronostico_web()
        _PRONOSTICO["datos"] = preparar_pronostico(crudo, "web", ahora_lima().strftime("%d/%m/%Y %H:%M"))
        _PRONOSTICO["error"] = ""
    except Exception as error:   # se queda el pronóstico anterior; se reintenta más tarde
        _PRONOSTICO["error"] = f"{type(error).__name__}: {error}"
    finally:
        _PRONOSTICO["revisado"] = time.time()
        _PRONOSTICO["actualizando"] = False


def pronostico_del(pron, dia, dpto):
    """Filas del día elegido (y del departamento, si se eligió uno)."""
    d = pron["datos"]
    d = d[d["fecha"] == pd.Timestamp(dia)]
    return d if dpto in (None, NACIONAL) else d[d["dpto"] == dpto]


def por_distrito(d):
    """Una fila por distrito (si un distrito tiene varias localidades, manda la más extrema)."""
    t = d.groupby(["dpto", "provincia", "distrito"], as_index=False).agg(
        c_lluvia=("c_lluvia", "max"), tmax=("tmax", "max"), tmin=("tmin", "min"),
        despejado=("c_seco", lambda s: bool((s == 0).all())))
    t["c_temperatura"] = [clase_temperatura(a, b) for a, b in zip(t["tmax"], t["tmin"])]
    t["c_seco"] = np.where(t["c_lluvia"] > 0, 2, np.where(t["despejado"], 0, 1))
    return t



# ---- 3.8 Dengue (sala situacional del CDC-MINSA) -------------------------------------------------------------
_MAPA_DISTRITOS = {"geo": None}


def _simplificar_geometria(g, decimales):
    """Polígonos con menos decimales (más livianos). None si no queda nada que dibujar."""
    if not g:
        return None
    poligonos = g["coordinates"] if g["type"] == "MultiPolygon" else [g["coordinates"]]
    nuevos = []
    for poligono in poligonos:
        anillos = []
        for anillo in poligono:
            puntos = []
            for x, y in anillo:
                punto = [round(x, decimales), round(y, decimales)]
                if not puntos or puntos[-1] != punto:
                    puntos.append(punto)
            if len(puntos) >= 4:
                anillos.append(puntos)
            elif not anillos:
                break
        if anillos:
            nuevos.append(anillos)
    return {"type": "MultiPolygon", "coordinates": nuevos} if nuevos else None


def _titulo(texto):
    """'SAN VICENTE DE CAÑETE' -> 'San Vicente de Cañete'"""
    t = str(texto).strip().title()
    for palabra in (" De ", " Del ", " La ", " Las ", " Los ", " Y ", " El "):
        t = t.replace(palabra, palabra.lower())
    return t


def geo_distritos():
    """Mapa de distritos (con 3 decimales), con el ubigeo en IDDIST. Se arma una sola vez."""
    if _MAPA_DISTRITOS["geo"] is None:
        dist = descargar_geojson(URL_GEOJSON_DIST, RUTA_GEOJSON_DIST)
        rasgos = []
        for f in dist["features"]:
            p, geom = f["properties"], _simplificar_geometria(f.get("geometry"), 3)
            if geom:
                rasgos.append({"type": "Feature", "geometry": geom, "properties": {
                    "IDDIST": str(p["IDDIST"]).zfill(6), "NOMBDIST": _titulo(p["NOMBDIST"]),
                    "NOMBPROV": _titulo(p["NOMBPROV"]), "NOMBDEP": normalizar(p["NOMBDEP"])}})
        _MAPA_DISTRITOS["geo"] = {"type": "FeatureCollection", "features": rasgos}
    return _MAPA_DISTRITOS["geo"]


def _minus(texto):
    return normalizar(texto).lower()


def _columna_dengue(df, *palabras, empieza=None, excluir=()):
    """Nombre de la columna que tiene esas palabras (sin tildes ni mayúsculas), o None."""
    for c in df.columns:
        n = _minus(c)
        if (empieza is None or n.startswith(empieza)) and all(p in n for p in palabras) \
                and not any(e in n for e in excluir):
            return c
    return None


def _numeros(df, columna):
    return pd.to_numeric(df[columna], errors="coerce") if columna else pd.Series(np.nan, index=df.index)


def info_dengue(ruta):
    """Fecha de corte, de actualización y de descarga: segunda fila de la hoja «Leeme» del Excel del scraper."""
    try:
        from openpyxl import load_workbook
        libro = load_workbook(ruta, read_only=True)
        texto = str(libro["Leeme"]["A2"].value or "")
        libro.close()
    except Exception:
        return {"corte": "", "actualizacion": "", "descarga": None}

    def buscar(patron):
        m = re.search(patron, texto)
        return m.group(1).strip() if m else ""
    descarga = buscar(r"Descarga:\s*([\d/]+)")
    return {"corte": buscar(r"Fecha de corte:\s*(.*?)\.\s*Actualizaci"),
            "actualizacion": buscar(r"Actualizaci[oó]n:\s*(.*?)\.\s*Descarga"),
            "descarga": pd.to_datetime(descarga, dayfirst=True, errors="coerce") if descarga else None}


def archivo_dengue():
    """El Excel CDC_Dengue*.xlsx de la carpeta; si hay varios, el de descarga más reciente."""
    nombres = [n for n in os.listdir(CARPETA)
               if n.lower().startswith(PATRON_DENGUE) and n.lower().endswith(".xlsx") and not n.startswith("~$")]
    if not nombres:
        return None
    def orden(nombre):
        descarga = info_dengue(os.path.join(CARPETA, nombre))["descarga"]
        return (descarga if descarga is not None and not pd.isna(descarga) else pd.Timestamp(0), nombre)
    return os.path.join(CARPETA, max(nombres, key=orden))


def _hoja_dengue(libro, nombre):
    """Hoja del Excel del scraper (título en la fila 1, nota en la 2, encabezados en la 4). Vacía si no hay datos."""
    if nombre not in libro.sheet_names:
        return pd.DataFrame()
    d = pd.read_excel(libro, sheet_name=nombre, header=3)
    if d.empty or str(d.columns[0]).startswith("Sin datos"):
        return pd.DataFrame()
    d.columns = [str(c).strip() for c in d.columns]
    return d


def etiqueta_ambito(amb, nacional):
    if amb == nacional:
        return "Todo el Perú"
    if "DIRIS" in amb:
        return "DIRIS " + amb.replace("DIRIS", "").strip().title()
    return nombre_visible(amb)


def cargar_dengue():
    """Los dos Excel del CDC (diario y semanal) -> tablas listas para el tablero. Si falta uno o no se puede leer,
    se usa el otro; si faltan los dos, None."""
    semanal = diario = None
    ruta = archivo_dengue()
    if ruta is not None:
        try:
            semanal = preparar_dengue(ruta)
        except Exception as error:
            print(f"Dengue: no se pudo leer {os.path.basename(ruta)} ({type(error).__name__}: {error})")
    ruta_diaria = archivo_dengue_diario()
    if ruta_diaria is not None:
        try:
            diario = leer_dengue_diario(ruta_diaria)
        except Exception as error:
            print(f"Dengue: no se pudo leer {os.path.basename(ruta_diaria)} ({type(error).__name__}: {error})")
    if diario is None:
        return semanal
    if semanal is not None:   # respaldo: la sala diaria dejó de actualizarse y el reporte semanal es más reciente
        hoy = ahora_lima().normalize()
        if (hoy - diario["corte"]).days > DIAS_DIARIA_VIGENTE and fecha_datos(semanal) > diario["corte"]:
            print(f"Dengue: la sala diaria no se actualiza desde el {diario['corte']:%d/%m/%Y}; se usa el reporte "
                  "semanal", flush=True)
            return semanal
    try:
        return combinar_dengue(semanal, diario)
    except Exception as error:
        print(f"Dengue: no se pudo usar la sala diaria ({type(error).__name__}: {error})")
        return semanal


def preparar_dengue(ruta):
    libro = pd.ExcelFile(ruta)
    info = info_dengue(ruta)

    # Casos y defunciones por semana epidemiológica (hoja «Semanal»)
    sem = _hoja_dengue(libro, "Semanal")
    if sem.empty or "Ámbito" not in sem.columns:
        return None

    def serie(indicador, *palabras):
        return _numeros(sem, _columna_dengue(sem, *palabras, empieza=indicador, excluir=("total",) if palabras else ()))
    t = pd.DataFrame({"amb": sem["Ámbito"].map(normalizar), "anio": pd.to_numeric(sem["Año"], errors="coerce"),
                      "se": pd.to_numeric(sem["Semana"], errors="coerce"),
                      "inicio": pd.to_datetime(sem.get("Inicio de semana"), errors="coerce"),
                      "fin": pd.to_datetime(sem.get("Fin de semana"), errors="coerce")})
    for clave, indicador in (("casos", "caso"), ("def", "defunc")):
        t[f"{clave}_conf"] = serie(indicador, "confirm")
        t[f"{clave}_prob"] = serie(indicador, "probable")
        t[f"{clave}_sin"] = serie(indicador, "sin signos")
        t[f"{clave}_con"] = serie(indicador, "con signos")
        t[f"{clave}_grave"] = serie(indicador, "grave")
        total = _columna_dengue(sem, "total", empieza=indicador)
        if total:
            t[clave] = _numeros(sem, total)
        elif t[f"{clave}_conf"].notna().any() or t[f"{clave}_prob"].notna().any():
            t[clave] = t[f"{clave}_conf"].fillna(0) + t[f"{clave}_prob"].fillna(0)
            t.loc[t[f"{clave}_conf"].isna() & t[f"{clave}_prob"].isna(), clave] = np.nan
        else:
            t[clave] = serie(indicador)
    t = t.dropna(subset=["anio", "se"])
    t[["anio", "se"]] = t[["anio", "se"]].astype(int)
    t = t.drop_duplicates(subset=["amb", "anio", "se"]).sort_values(["amb", "anio", "se"]).reset_index(drop=True)

    # Ámbito nacional: «PERÚ» (o el que tenga más casos) y la última semana con datos
    ambitos = list(dict.fromkeys(t["amb"]))
    nacional = next((a for a in ambitos if "PERU" in a or "NACIONAL" in a), None) \
        or t.groupby("amb")["casos"].sum().idxmax()
    n = t[(t["amb"] == nacional) & t["casos"].notna()]
    anio = int(n["anio"].max())
    se = int(n[n["anio"] == anio]["se"].max())
    fila_se = n[(n["anio"] == anio) & (n["se"] == se)].iloc[0]

    # Departamentos del mapa
    try:
        geo_dist = geo_distritos()
    except Exception:
        geo_dist = {"type": "FeatureCollection", "features": []}
    deps_mapa = {f["properties"]["NOMBDEP"] for f in geo_dist["features"]}
    lugar_ubigeo = {f["properties"]["IDDIST"]: f["properties"] for f in geo_dist["features"]}

    # Casos, incidencia, defunciones y letalidad por territorio (hoja «Por_territorio»)
    ter = _hoja_dengue(libro, "Por_territorio")
    if not ter.empty and "Territorio" in ter.columns:
        ter = pd.DataFrame({
            "amb": ter["Ámbito"].map(normalizar),
            "anio": pd.to_numeric(ter.get("Año de análisis"), errors="coerce"),
            "territorio": ter["Territorio"].astype(str).str.strip(),
            "casos": _numeros(ter, _columna_dengue(ter, "caso", excluir=("tasa", "incid", "letal"))),
            "incidencia": _numeros(ter, _columna_dengue(ter, "incid") or _columna_dengue(ter, "tasa")),
            "defunciones": _numeros(ter, _columna_dengue(ter, "defunc") or _columna_dengue(ter, "fallec")),
            "letalidad": _numeros(ter, _columna_dengue(ter, "letal"))})
        ter["clave"] = ter["territorio"].map(normalizar)
    else:
        ter = pd.DataFrame(columns=["amb", "anio", "territorio", "casos", "incidencia", "defunciones", "letalidad", "clave"])

    # Distritos (hoja «Distritos»): casos, incidencia y defunciones con su ubigeo
    dis = _hoja_dengue(libro, "Distritos")
    if not dis.empty and "Ubigeo" in dis.columns:
        ubigeo = dis["Ubigeo"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip().str.zfill(6)
        dis = pd.DataFrame({
            "anio": pd.to_numeric(dis.get("Año de análisis"), errors="coerce"),
            "ubigeo": ubigeo,
            "dpto": dis["Departamento"].map(normalizar) if "Departamento" in dis.columns else "",
            # el CDC escribe «Ð» en vez de «Ñ» (FERREÐAFE)
            "distrito": (dis["Distrito"].astype(str).str.strip().str.replace("Ð", "Ñ").str.replace("ð", "ñ").str.title()
                         .str.replace(" De ", " de ").str.replace(" Del ", " del ") if "Distrito" in dis.columns else ""),
            "casos": _numeros(dis, _columna_dengue(dis, "caso", excluir=("tasa", "incid"))),
            "incidencia": _numeros(dis, _columna_dengue(dis, "incid") or _columna_dengue(dis, "tasa")),
            "defunciones": _numeros(dis, _columna_dengue(dis, "defunc") or _columna_dengue(dis, "fallec"))})
        if dis["anio"].notna().any():
            dis = dis[dis["anio"] == dis["anio"].max()]
        lugar = dis["ubigeo"].map(lugar_ubigeo)
        dis["provincia"] = [l["NOMBPROV"] if isinstance(l, dict) else "" for l in lugar]
        dis["distrito"] = [l["NOMBDIST"] if isinstance(l, dict) else d for d, l in zip(dis["distrito"], lugar)]
        dis["dpto"] = [d if d else (l["NOMBDEP"] if isinstance(l, dict) else "")
                       for d, l in zip(dis["dpto"].replace("NAN", ""), lugar)]
        dis = dis.reset_index(drop=True)
    else:
        dis = pd.DataFrame(columns=["anio", "ubigeo", "dpto", "distrito", "casos", "incidencia", "defunciones", "provincia"])

    # Edad y sexo (hoja «Edad_sexo»)
    eda = _hoja_dengue(libro, "Edad_sexo")
    if not eda.empty and "Grupo de edad" in eda.columns:
        eda = pd.DataFrame({
            "amb": eda["Ámbito"].map(normalizar), "anio": pd.to_numeric(eda.get("Año de análisis"), errors="coerce"),
            "indicador": eda["Indicador"].astype(str) if "Indicador" in eda.columns else "Casos",
            "agrupacion": eda["Agrupación"].astype(str) if "Agrupación" in eda.columns else "",
            "grupo": eda["Grupo de edad"].astype(str),
            "femenino": _numeros(eda, _columna_dengue(eda, "femen")).abs(),
            "masculino": _numeros(eda, _columna_dengue(eda, "mascul")).abs()})
    else:
        eda = pd.DataFrame(columns=["amb", "anio", "indicador", "agrupacion", "grupo", "femenino", "masculino"])

    # Ámbitos para elegir: Perú, cada departamento (aunque la descarga sea solo nacional: el mapa y la tabla de
    # distritos sí se pueden ver por departamento) y, al final, Lima Metropolitana y sus DIRIS si vinieron.
    con_semanal = set(ambitos)
    deps = {a for a in con_semanal if a in deps_mapa}
    deps |= {clave_territorio(c) for c in ter.loc[ter["amb"] == nacional, "clave"]} & deps_mapa
    deps |= set(dis["dpto"]) & deps_mapa
    otros = sorted(a for a in con_semanal if a != nacional and a not in deps_mapa)
    ambitos = [nacional] + sorted(deps) + otros
    # Población que usa el CDC (hoja «Casos_defunciones») e incidencia nacional (hoja «Indicadores»)
    cd = _hoja_dengue(libro, "Casos_defunciones")
    col_pob = _columna_dengue(cd, "poblac") if not cd.empty else None
    poblacion = ({normalizar(t): p for t, p in zip(cd["Territorio"], _numeros(cd, col_pob)) if not pd.isna(p)}
                 if col_pob and "Territorio" in cd.columns else {})
    ind = _hoja_dengue(libro, "Indicadores")
    inc_nacional = None
    if not ind.empty and "Indicador" in ind.columns and str(anio) in ind.columns:
        filas = ind[ind["Indicador"].map(_minus).str.contains("incid")]
        if "Periodo" in ind.columns:
            filas = filas.sort_values("Periodo", key=lambda x: ~x.map(_minus).str.contains("acum"))
        valores = pd.to_numeric(filas[str(anio)], errors="coerce").dropna()
        inc_nacional = float(valores.iloc[0]) if not valores.empty else None
    deps_tabla = departamentos_dengue(ter, dis, nacional, deps_mapa, poblacion)
    return {"semanal": t, "territorio": ter, "distritos": dis, "edad": eda, "geo_dist": geo_dist, "deps": deps_tabla,
            "deps_mapa": deps_mapa, "nacional": nacional, "ambitos": ambitos, "con_semanal": con_semanal,
            "inc_nacional": inc_nacional, "pob_cdc": bool(poblacion),
            "anio": anio, "se": se,
            "inicio_se": fila_se["inicio"], "fin_se": fila_se["fin"], "corte": info["corte"],
            "actualizacion": info["actualizacion"] or (info["descarga"].strftime("%d/%m/%Y")
                                                      if info["descarga"] is not None else fecha_excel(ruta)),
            "archivo": os.path.basename(ruta)}


def departamentos_dengue(ter, dis, nacional, deps_mapa, poblacion=None):
    """Una fila por departamento: casos, defunciones, incidencia, población y mortalidad.
    Población: la que usa el CDC (hoja «Casos_defunciones»); si no viene, la implícita en su incidencia
    (casos / incidencia × 100 000). Mortalidad = defunciones por cada 100 000 habitantes."""
    poblacion = poblacion or {}
    t = ter[ter["amb"] == nacional].copy()
    if t.empty:   # sin «Por_territorio»: se suman los distritos (sin incidencia)
        t = dis.groupby("dpto", as_index=False)[["casos", "defunciones"]].sum().rename(columns={"dpto": "clave"})
        t["incidencia"] = np.nan
    t["dep"] = t["clave"].map(clave_territorio)
    t = t[t["dep"].isin(deps_mapa)]
    implicita = np.where(t["incidencia"] > 0, t["casos"] / t["incidencia"] * 100000, np.nan)
    t["poblacion"] = [poblacion.get(c, i) for c, i in zip(t["clave"], implicita)]
    d = t.groupby("dep").agg(casos=("casos", "sum"), defunciones=("defunciones", "sum"),
                             poblacion=("poblacion", lambda x: x.sum(min_count=1)))
    d["incidencia"] = np.where(d["casos"] == 0, 0.0, d["casos"] / d["poblacion"] * 100000)
    d["mortalidad"] = np.where(d["defunciones"] == 0, 0.0, d["defunciones"] / d["poblacion"] * 100000)
    d["nombre"] = [nombre_visible(x) for x in d.index]
    return d


# ---- Sala situacional DIARIA del dengue (dengue_diario_actual.xlsx, del scraper scraper_dengue_diario.py) ----
COLUMNAS_SEMANAL_DENGUE = ["amb", "anio", "se", "inicio", "fin", "casos", "casos_conf", "casos_prob", "casos_sin",
                           "casos_con", "casos_grave", "def", "def_conf", "def_prob", "def_sin", "def_con", "def_grave"]


def _resumen_diario(libro):
    """Hoja «Resumen» -> {dato (en minúsculas, sin tildes): valor}."""
    r = pd.read_excel(libro, sheet_name="Resumen")
    return {_minus(d): v for d, v in zip(r.iloc[:, 0], r.iloc[:, 1]) if not pd.isna(d)}


def _dato_diario(resumen, *palabras):
    return next((v for k, v in resumen.items() if all(p in k for p in palabras)), None)


def corte_dengue_diario(ruta):
    """Fecha de corte del Excel diario (hoja «Resumen»), o None."""
    try:
        with pd.ExcelFile(ruta) as libro:
            corte = pd.to_datetime(_resumen_diario(libro).get("corte"), dayfirst=True, errors="coerce")
        return None if pd.isna(corte) else corte
    except Exception:
        return None


def archivo_dengue_diario():
    """El Excel de la sala diaria (dengue_diario_actual.xlsx o dengue_CDC_corte_*.xlsx); si hay varios, el de corte
    más reciente."""
    nombres = [n for n in os.listdir(CARPETA) if n.lower().startswith(PATRONES_DENGUE_DIARIO)
               and n.lower().endswith(".xlsx") and not n.startswith("~$")]
    if not nombres:
        return None
    def orden(nombre):
        ruta = os.path.join(CARPETA, nombre)
        return (corte_dengue_diario(ruta) or pd.Timestamp(0), os.path.getmtime(ruta))
    return os.path.join(CARPETA, max(nombres, key=orden))


def leer_dengue_diario(ruta):
    """Excel de la sala diaria -> curva semanal del Perú, curva semanal y totales de cada departamento, y fechas."""
    libro = pd.ExcelFile(ruta)
    res = _resumen_diario(libro)
    corte = pd.to_datetime(res.get("corte"), dayfirst=True, errors="coerce")
    if pd.isna(corte):
        raise ValueError("la hoja «Resumen» no trae la fecha de corte")
    hojas = libro.sheet_names
    if "Chequeos" in hojas:   # cuadres que hace el scraper: si alguno falla, queda anotado en los logs
        ch = pd.read_excel(libro, sheet_name="Chequeos")
        malos = ch[~ch.iloc[:, -1].astype(str).map(_minus).str.startswith("si")] if not ch.empty else ch
        for fila in malos.itertuples(index=False):
            print(f"Dengue diario: no cuadra «{fila[0]}»", flush=True)
    num = lambda d, c: pd.to_numeric(d[c], errors="coerce") if c in d.columns else pd.Series(np.nan, index=d.index)

    sem = pd.read_excel(libro, sheet_name="Semanal_nacional")
    s = pd.DataFrame({"anio": num(sem, "Año"), "se": num(sem, "Semana"),
                      "inicio": pd.to_datetime(sem["Inicio"], errors="coerce") if "Inicio" in sem.columns else pd.NaT,
                      "fin": pd.to_datetime(sem["Fin"], errors="coerce") if "Fin" in sem.columns else pd.NaT,
                      "casos": num(sem, "Casos"), "casos_conf": num(sem, "Confirmados"),
                      "casos_prob": num(sem, "Probables"), "def": num(sem, "Defunciones"),
                      "nota": sem["Nota"].fillna("").astype(str) if "Nota" in sem.columns else ""})
    s = s.dropna(subset=["anio", "se"])
    s[["anio", "se"]] = s[["anio", "se"]].astype(int)
    faltan = s["inicio"].isna()
    s.loc[faltan, "inicio"] = [inicio_se(a, w) for a, w in zip(s.loc[faltan, "anio"], s.loc[faltan, "se"])]
    s["fin"] = s["fin"].fillna(s["inicio"] + pd.Timedelta(days=6))
    anio = int(s.loc[s["casos"].notna(), "anio"].max())

    dep = pd.read_excel(libro, sheet_name="Departamentos")
    deps = pd.DataFrame({"dep": dep["Departamento"].map(normalizar).map(clave_territorio),
                         "casos": num(dep, "Casos"), "confirmados": num(dep, "Confirmados"),
                         "probables": num(dep, "Probables"), "defunciones": num(dep, "Total defunciones"),
                         "def_dengue": num(dep, "Defunciones por dengue"),
                         "def_investigacion": num(dep, "Defunciones en investigación"),
                         "poblacion": num(dep, "Población (CDC)")})
    deps = deps.groupby("dep").sum(min_count=1)

    # Curva semanal de cada departamento: de «Tendencia_departamentos» (2023 en adelante) si está; si no, de la
    # matriz del año en curso. Las defunciones por semana, de la matriz (año en curso).
    partes = []
    for hoja, col in (("Casos_dep_semana", "casos"), ("Defunciones_dep_semana", "def")):
        if hoja in hojas:
            h = pd.read_excel(libro, sheet_name=hoja)
            partes.append(pd.DataFrame({"amb": h.iloc[:, 0].map(normalizar).map(clave_territorio),
                                        "se": pd.to_numeric(h.iloc[:, 1], errors="coerce"),
                                        col: pd.to_numeric(h.iloc[:, 2], errors="coerce")}).dropna(subset=["se"]))
    if partes:
        ds = partes[0]
        for p in partes[1:]:
            ds = ds.merge(p, on=["amb", "se"], how="outer")
        ds = ds.groupby(["amb", "se"], as_index=False).sum(min_count=1)
        ds["se"] = ds["se"].astype(int)
        ds["anio"] = anio
        fechas = s[s["anio"] == anio].set_index("se")[["inicio", "fin"]]
        ds = ds.join(fechas, on="se")
    else:
        ds = pd.DataFrame(columns=["amb", "anio", "se", "inicio", "fin", "casos", "def"])
    if "Tendencia_departamentos" in hojas:
        td = pd.read_excel(libro, sheet_name="Tendencia_departamentos")
        td = pd.DataFrame({"amb": td["Departamento"].map(normalizar).map(clave_territorio),
                           "anio": num(td, "Año"), "se": num(td, "Semana"),
                           "inicio": pd.to_datetime(td["Inicio"], errors="coerce"),
                           "fin": pd.to_datetime(td["Fin"], errors="coerce"), "casos": num(td, "Casos"),
                           "casos_conf": num(td, "Confirmados"), "casos_prob": num(td, "Probables")}).dropna(subset=["anio", "se"])
        td[["anio", "se"]] = td[["anio", "se"]].astype(int)
        defs = ds[["amb", "anio", "se", "def"]] if "def" in ds.columns else None
        ds = td if defs is None else td.merge(defs, on=["amb", "anio", "se"], how="left")

    dis = distritos_desde_diaria(pd.read_excel(libro, sheet_name="Distritos"), anio) if "Distritos" in hojas else None

    inc = pd.to_numeric(_dato_diario(res, "100 mil", "nacional"), errors="coerce")
    descargado = str(_dato_diario(res, "descarg") or "").strip()
    return {"corte": corte, "anio": anio, "semanal": s, "dep_semanal": ds, "deps": deps, "distritos": dis,
            "inc_nacional": None if pd.isna(inc) else float(inc),
            "descargado": descargado.split(" ")[0] if descargado else corte.strftime("%d/%m/%Y"),
            "archivo": os.path.basename(ruta)}


def _clave_lugar(*partes):
    return "|".join(re.sub(r"[^A-Z0-9]+", " ", normalizar(str(p).replace("Ð", "Ñ"))).strip() for p in partes)


def distritos_desde_diaria(tabla, anio):
    """Hoja «Distritos» de la sala diaria (departamento, provincia y distrito por nombre) -> tabla de distritos del
    tablero, con el ubigeo del mapa. Los distritos nuevos o renombrados salen de UBIGEO_DISTRITOS_CDC; si alguno no
    se encuentra, se le pone el código de su provincia (cuenta en la provincia, pero no se dibuja)."""
    if tabla is None or tabla.empty:
        return None
    geo = geo_distritos()["features"]
    por_nombre, por_dist, por_prov = {}, {}, {}
    for f in geo:
        p = f["properties"]
        prov = "PIURA" if normalizar(p["NOMBPROV"]) == "PUIRA" else p["NOMBPROV"]
        dist = "PUEBLO LIBRE" if normalizar(p["NOMBDIST"]) == "MAGDALENA VIEJA" else p["NOMBDIST"]
        por_nombre[_clave_lugar(p["NOMBDEP"], prov, dist)] = p["IDDIST"]
        por_dist.setdefault(_clave_lugar(p["NOMBDEP"], dist), []).append(p["IDDIST"])
        por_prov[_clave_lugar(p["NOMBDEP"], prov)] = p["IDDIST"][:4]
    num = lambda c: pd.to_numeric(tabla[c], errors="coerce") if c in tabla.columns else pd.Series(np.nan, index=tabla.index)
    ubigeos, sueltos, libres = [], [], {}
    for dep, prov, dist in zip(tabla["Departamento"], tabla["Provincia"], tabla["Distrito"]):
        k = _clave_lugar(dep, prov, dist)
        u = UBIGEO_DISTRITOS_CDC.get(k) or por_nombre.get(k)
        if not u and len(por_dist.get(_clave_lugar(dep, dist), [])) == 1:
            u = por_dist[_clave_lugar(dep, dist)][0]
        if not u:   # código de su provincia + 99, 98, ... (no existe en el mapa: no se dibuja)
            prefijo = por_prov.get(_clave_lugar(dep, prov), "9999")
            libres[prefijo] = libres.get(prefijo, 100) - 1
            u = f"{prefijo}{libres[prefijo]:02d}"
            sueltos.append(k)
        ubigeos.append(str(u).zfill(6))
    if sueltos:
        print(f"Dengue diario: {len(sueltos)} distritos sin ubigeo en el mapa: {', '.join(sueltos[:10])}", flush=True)
    dis = pd.DataFrame({
        "anio": anio, "ubigeo": ubigeos, "dpto": tabla["Departamento"].map(normalizar).map(clave_territorio),
        "distrito": tabla["Distrito"].astype(str).str.replace("Ð", "Ñ").map(_titulo),
        "provincia": tabla["Provincia"].astype(str).str.replace("Ð", "Ñ").map(_titulo),
        "casos": num("Casos"), "incidencia": num("Casos x 100 mil hab."), "defunciones": num("Defunciones"),
        "sin_alarma": num("Sin signos de alarma"), "con_alarma": num("Con signos de alarma"), "grave": num("Grave")})
    return dis.groupby(["ubigeo"], as_index=False).agg({
        "anio": "first", "dpto": "first", "distrito": "first", "provincia": "first", "casos": "sum",
        "incidencia": "first", "defunciones": "sum", "sin_alarma": "sum", "con_alarma": "sum", "grave": "sum"})


def dengue_vacio():
    """Lo mínimo para armar la página solo con la sala diaria (sin el Excel semanal de metaxénicas)."""
    try:
        geo_dist = geo_distritos()
    except Exception:
        geo_dist = {"type": "FeatureCollection", "features": []}
    return {"semanal": pd.DataFrame(columns=COLUMNAS_SEMANAL_DENGUE),
            "territorio": pd.DataFrame(columns=["amb", "anio", "territorio", "casos", "incidencia", "defunciones",
                                                "letalidad", "clave"]),
            "distritos": pd.DataFrame(columns=["anio", "ubigeo", "dpto", "distrito", "casos", "incidencia",
                                               "defunciones", "provincia"]),
            "edad": pd.DataFrame(columns=["amb", "anio", "indicador", "agrupacion", "grupo", "femenino", "masculino"]),
            "geo_dist": geo_dist, "deps_mapa": {f["properties"]["NOMBDEP"] for f in geo_dist["features"]},
            "nacional": "PERU", "ambitos": ["PERU"], "con_semanal": {"PERU"}, "anio": None, "archivo": None}


def combinar_dengue(base, d):
    """Sala diaria + sala semanal de metaxénicas (base; puede ser None). La diaria manda en todo lo que trae: curva
    del Perú (casos desde 2023 y defunciones del año), totales, población y curva semanal de cada departamento. De la
    semanal quedan las provincias, los distritos y los años que la diaria no trae."""
    semanal_previa = base is not None
    base = base if semanal_previa else dengue_vacio()
    nac, deps_mapa = base["nacional"], base["deps_mapa"]
    llave = ["amb", "anio", "se"]
    nuevo = pd.concat([d["semanal"].drop(columns="nota").assign(amb=nac), d["dep_semanal"]], ignore_index=True)
    nuevo = nuevo.drop_duplicates(subset=llave, keep="first").set_index(llave)
    viejo = base["semanal"].set_index(llave)
    # defunciones semanales de años que la diaria no trae: se quedan las de la sala semanal
    falta = nuevo["def"].isna() & nuevo.index.isin(viejo.index)
    if falta.any():
        nuevo.loc[falta, "def"] = pd.to_numeric(viejo.loc[nuevo.index[falta], "def"], errors="coerce").values
    resto = viejo[~viejo.index.isin(nuevo.index)]
    columnas = [c for c in COLUMNAS_SEMANAL_DENGUE if c not in llave]
    t = pd.concat([resto.reindex(columns=columnas), nuevo.reindex(columns=columnas)]).reset_index()
    t[["anio", "se"]] = t[["anio", "se"]].astype(int)
    t = t.sort_values(llave).reset_index(drop=True)

    # Semanas: se_corte = la del corte (puede estar incompleta); se = la última completa (gráficos y alertas);
    # se_preliminar = la primera que la sala marca como preliminar
    anio = d["anio"]
    sd = d["semanal"][d["semanal"]["anio"] == anio]
    sd = sd[sd["casos"].notna()]
    se_corte = int(sd["se"].max())
    completas = sd[sd["fin"] <= d["corte"]]
    se = int(completas["se"].max()) if not completas.empty else se_corte
    prel = sd[(sd["se"] <= se) & sd["nota"].map(_minus).str.contains("prelim")]
    se_prel = int(prel["se"].min()) if not prel.empty else se
    fila_se = sd[sd["se"] == se].iloc[0]

    # Departamentos: totales, población del CDC, incidencia y mortalidad
    dp = d["deps"][d["deps"].index.isin(deps_mapa)].copy()
    dp["incidencia"] = np.where(dp["casos"] == 0, 0.0, dp["casos"] / dp["poblacion"] * 100000)
    dp["mortalidad"] = np.where(dp["defunciones"] == 0, 0.0, dp["defunciones"] / dp["poblacion"] * 100000)
    dp["nombre"] = [nombre_visible(x) for x in dp.index]
    ter = pd.DataFrame({"amb": nac, "anio": anio, "territorio": dp["nombre"].values, "casos": dp["casos"].values,
                        "incidencia": dp["incidencia"].values, "defunciones": dp["defunciones"].values,
                        "letalidad": np.where(dp["casos"] > 0, dp["defunciones"] / dp["casos"].where(dp["casos"] > 0)
                                              * 100, np.nan),
                        "clave": dp.index})

    # Provincias y distritos: los de la sala semanal, si son del mismo año (con su propia fecha)
    dis, fin_distritos = base["distritos"], None
    if d.get("distritos") is not None and not d["distritos"].empty:   # la sala diaria ya trae los distritos
        dis = d["distritos"]
    elif semanal_previa and not dis.empty:
        if base["anio"] == anio and DENGUE_PROVINCIAS_DISTRITOS:
            fin_distritos = fecha_datos(base)
        else:   # la sala diaria no publica provincias ni distritos: solo departamentos
            dis = dengue_vacio()["distritos"]
    con_semanal = set(base["con_semanal"]) | set(d["dep_semanal"]["amb"]) | {nac}
    otros = [a for a in base["ambitos"] if a != nac and a not in deps_mapa]
    deps = sorted((set(base["ambitos"]) & deps_mapa) | set(dp.index))
    den = dict(base)
    den.update({
        "semanal": t, "territorio": ter, "distritos": dis, "deps": dp, "ambitos": [nac] + deps + otros,
        "con_semanal": con_semanal, "inc_nacional": d["inc_nacional"] or tasa_nacional(dp, "casos"), "pob_cdc": True,
        "anio": anio, "se": se, "se_corte": se_corte, "se_preliminar": se_prel,
        "inicio_se": fila_se["inicio"], "fin_se": fila_se["fin"], "fecha_corte": d["corte"],
        "corte": f"{d['corte']:%d/%m/%Y}", "actualizacion": d["descargado"], "diaria": True,
        "fin_distritos": fin_distritos, "archivo": d["archivo"],
        "archivo_semanal": base["archivo"] if semanal_previa else None})
    return den


def fuente_dengue(den):
    """Texto de la fuente según los Excel que se usaron (sala diaria, semanal o las dos)."""
    if not den.get("diaria"):
        return FUENTE_DENGUE
    return FUENTE_DENGUE_AMBAS if den.get("fin_distritos") is not None else FUENTE_DENGUE_DIARIO


def rango_corto(inicio, fin):
    """'6 al 12 dic' o '29 nov al 5 dic'"""
    if inicio.month == fin.month:
        return f"{inicio.day} al {fin.day} {MESES_CORTOS[fin.month - 1]}"
    return f"{inicio.day} {MESES_CORTOS[inicio.month - 1]} al {fin.day} {MESES_CORTOS[fin.month - 1]}"


def tasa_nacional(deps, columna):
    """Incidencia o mortalidad del país, con la población implícita de los departamentos."""
    pob = deps["poblacion"].sum(min_count=1)
    if pd.isna(pob) or pob <= 0:
        return None
    return float(deps[columna].sum() / pob * 100000)


def inicio_se(anio, se):
    """Domingo en que empieza la semana epidemiológica (la semana 1 tiene al menos 4 días de enero)."""
    enero = pd.Timestamp(year=int(anio), month=1, day=1)
    dia = (enero.weekday() + 1) % 7
    return enero - pd.Timedelta(days=dia) + pd.Timedelta(days=7 if dia > 3 else 0) + pd.Timedelta(weeks=int(se) - 1)


MESES_CORTOS = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "set", "oct", "nov", "dic"]


def fecha_corta(fecha, con_anio=True):
    """2026-11-08 -> '8 nov 2026'"""
    return f"{fecha.day} {MESES_CORTOS[fecha.month - 1]}" + (f" {fecha.year}" if con_anio else "")


def dpto_de_ambito(den, amb):
    """Departamento del mapa que corresponde al ámbito (las DIRIS y Lima Metropolitana -> Lima)."""
    if amb == den["nacional"]:
        return NACIONAL
    if amb in den["deps_mapa"]:
        return amb
    if "DIRIS" in amb or amb.startswith("LIMA"):
        return "LIMA"
    if "CALLAO" in amb:
        return "CALLAO"
    return None


def clave_territorio(clave):
    """Nombre de un departamento del CDC -> nombre del mapa."""
    if clave.startswith("LIMA"):
        return "LIMA"
    if "CALLAO" in clave:
        return "CALLAO"
    return clave


def ambito_semanal(den, amb):
    """Ámbito con curva semanal: el elegido si la descarga lo trae; si no, el total nacional."""
    return amb if amb in den["con_semanal"] else den["nacional"]


def fila_territorio(den, amb):
    """Casos, incidencia, defunciones y letalidad del departamento (hoja «Por_territorio», ámbito nacional)."""
    ter = den["territorio"]
    ter = ter[(ter["amb"] == den["nacional"]) & (ter["clave"].map(clave_territorio) == amb)]
    if ter.empty:
        return None
    if len(ter) == 1:
        return ter.iloc[0]
    return pd.Series({"casos": ter["casos"].sum(), "defunciones": ter["defunciones"].sum(),
                      "incidencia": np.nan, "letalidad": np.nan})


def resumen_dengue(den, amb):
    """Números de las tarjetas: año en curso hasta la fecha de corte (con la sala diaria, la semana en curso entra
    aunque esté incompleta) y el año anterior hasta la misma semana. casos_se: la última semana completa.
    Si la descarga no trae la curva semanal del departamento, sus números salen de «Por_territorio»."""
    anio, se = den["anio"], den["se"]
    se_hasta = den.get("se_corte", se)
    r = {k: None for k in ("casos", "casos_conf", "casos_prob", "casos_sin", "casos_con", "casos_grave", "def",
                           "casos_ant", "def_ant", "casos_se", "casos_se_previa", "incidencia")}
    if amb not in den["con_semanal"]:
        r["semanal"] = False
        fila = fila_territorio(den, amb)
        dis = den["distritos"][den["distritos"]["dpto"] == amb]
        if fila is not None:
            casos, defunciones, r["incidencia"] = fila["casos"], fila["defunciones"], fila["incidencia"]
        elif not dis.empty:
            casos, defunciones = dis["casos"].sum(), dis["defunciones"].sum()
        else:
            casos = defunciones = None
        r["casos"] = None if casos is None or pd.isna(casos) else float(casos)
        r["def"] = None if defunciones is None or pd.isna(defunciones) else float(defunciones)
        r["letalidad"] = (r["def"] / r["casos"] * 100) if r["casos"] and r["def"] is not None else None
        return r
    r["semanal"] = True
    s = den["semanal"]
    s = s[s["amb"] == amb]
    act = s[(s["anio"] == anio) & (s["se"] <= se_hasta)]
    ant = s[(s["anio"] == anio - 1) & (s["se"] <= se_hasta)]
    def suma(d, col):
        return float(d[col].sum()) if d[col].notna().any() else None
    semana = act[act["se"] == se]
    previa = act[act["se"] == se - 1]
    r.update({k: suma(act, k) for k in ("casos", "casos_conf", "casos_prob", "casos_sin", "casos_con", "casos_grave", "def")})
    r.update({"casos_ant": suma(ant, "casos") if not ant.empty else None,
              "def_ant": suma(ant, "def") if not ant.empty else None,
              "casos_se": suma(semana, "casos") if not semana.empty else None,
              "casos_se_previa": suma(previa, "casos") if not previa.empty else None})
    fila = fila_territorio(den, amb) if amb != den["nacional"] else None
    if fila is not None:
        r["incidencia"] = fila["incidencia"]
    r["letalidad"] = (r["def"] / r["casos"] * 100) if r["casos"] and r["def"] is not None else None
    return r

# ---- 3.9 Emergencias (SINPAD) ---------------------------------------------------------------------------
_SINPAD = {"datos": None, "revisado": 0.0, "actualizando": False, "error": "", "firma": None}
_CANDADO_SINPAD = threading.Lock()


def _columna_sinpad(df, *palabras):
    """La columna cuyo nombre tiene todas esas palabras (sin tildes ni mayúsculas), o None."""
    for c in df.columns:
        nombre = normalizar(c).lower()
        if all(p in nombre for p in palabras):
            return df[c]
    return None


def leer_texto_sinpad(texto):
    """CSV del historial. Su primera línea dice cuándo se consultó el SINPAD: «# Consulta SINPAD: 27/11/2026 18:00»."""
    texto = texto.lstrip("﻿")
    consulta = None
    if texto.startswith("#"):
        primera, texto = (texto.split("\n", 1) + [""])[:2]
        consulta = primera.split(":", 1)[1].strip() if ":" in primera else None
    return pd.read_csv(io.StringIO(texto)), consulta


def preparar_sinpad(crudo, origen, actualizado):
    """Una fila por emergencia: código, peligro, lugar (con su provincia del mapa), fecha y nivel."""
    df = crudo.copy()
    df.columns = df.columns.astype(str).str.strip()
    if "Provincia" in df.columns and "Distrito" in df.columns:          # historial (columnas separadas)
        dep, prov, dist = df["Departamento"], df["Provincia"], df["Distrito"]
    else:                                                               # Excel del scraper: «DEP/PROV/DIST»
        u = _columna_sinpad(df, "departamento").astype(str).str.split("/", n=2, expand=True)
        u = u.reindex(columns=[0, 1, 2])
        dep, prov, dist = u[0], u[1], u[2]
    fecha = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
    for c in [c for c in df.columns if normalizar(c).lower().startswith("fecha")]:   # la 1.ª: «Fecha y Hora de Evento»
        texto_fecha = df[c].astype(str).str.strip()
        for formato in ("%d/%m/%Y %H:%M", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%d/%m/%Y",
                        "%Y-%m-%d"):
            fecha = fecha.fillna(pd.to_datetime(texto_fecha, format=formato, errors="coerce"))
    estado = _columna_sinpad(df, "estado")
    t = pd.DataFrame({
        "codigo": pd.to_numeric(_columna_sinpad(df, "codigo"), errors="coerce"),
        "peligro": _columna_sinpad(df, "peligro").fillna("").astype(str).str.strip().str.upper(),
        "dep_sinpad": dep.fillna("").astype(str).str.strip(),
        "provincia": prov.fillna("").astype(str).str.strip(),
        "distrito": dist.fillna("").astype(str).str.strip(),
        "fecha": fecha,
        "nivel": pd.to_numeric(_columna_sinpad(df, "nivel").astype(str).str.extract(r"(\d)")[0], errors="coerce"),
        "estado": estado.fillna("").astype(str).str.strip().str.upper() if estado is not None else "",
    })
    t = t.dropna(subset=["codigo", "fecha"]).drop_duplicates(subset="codigo", keep="first").copy()
    t["codigo"] = t["codigo"].astype("int64")
    t["nivel"] = t["nivel"].fillna(0).astype(int)
    t["dpto"] = [("LIMA" if d.startswith("LIMA") else d) for d in t["dep_sinpad"].map(normalizar)]
    t["dia"] = t["fecha"].dt.normalize()
    t["peligro_txt"] = t["peligro"].str.capitalize()
    t["provincia_txt"] = t["provincia"].str.title().str.replace(" De ", " de ").str.replace(" Del ", " del ")
    t["distrito_txt"] = t["distrito"].str.title().str.replace(" De ", " de ").str.replace(" Del ", " del ")
    try:
        geo_prov = geo_provincias()
    except Exception:   # sin mapa: el tablero funciona igual, sin colores por provincia
        geo_prov = {"type": "FeatureCollection", "features": []}
    claves = {(f["properties"]["NOMBDEP"], normalizar(f["properties"]["NOMBPROV"])): f["properties"]["IDPROV"]
              for f in geo_prov["features"]}
    def id_provincia(dep, prov):
        prov = normalizar(prov)
        return claves.get((dep, ALIAS_PROVINCIAS_SINPAD.get((dep, prov), prov)))
    t["idprov"] = [id_provincia(d, p) for d, p in zip(t["dpto"], t["provincia"])]
    t = t.sort_values(["fecha", "codigo"], ascending=False).reset_index(drop=True)
    if t.empty:
        return None
    return {"datos": t, "geo_prov": geo_prov,
            "nombres_prov": {f["properties"]["IDPROV"]: f["properties"]["NOMBPROV"].title()
                             for f in geo_prov["features"]},
            "sin_mapa": int(t["idprov"].isna().sum()), "origen": origen, "actualizado": actualizado,
            "desde": t["dia"].min(), "hasta": t["fecha"].max()}


def _pedir_github(url, tiempo=15):
    """Lee una dirección de GitHub. Si el repositorio fuera privado, en Render se pone la variable de entorno
    GITHUB_TOKEN (un token de solo lectura)."""
    cabeceras = {"User-Agent": "dashboard-ri-ird", "Cache-Control": "no-cache"}
    if os.environ.get("GITHUB_TOKEN"):
        cabeceras["Authorization"] = f"token {os.environ['GITHUB_TOKEN']}"
    with urllib.request.urlopen(urllib.request.Request(url, headers=cabeceras), timeout=tiempo) as respuesta:
        return respuesta.read().decode("utf-8-sig")


def descargar_sinpad():
    """Historial que tu PC sube a GitHub (main)."""
    return _pedir_github(URL_SINPAD)


def hora_consulta_sinpad():
    """Fecha y hora (Lima) en que tu PC consultó el SINPAD por última vez, según el último cambio del archivo en
    GitHub (su mensaje dice «SINPAD 04/12/2026 17:41»). None si GitHub no responde."""
    try:
        cambio = json.loads(_pedir_github(URL_SINPAD_SUBIDA, tiempo=8))[0]["commit"]
        m = re.search(r"(\d{2}/\d{2}/\d{4} \d{2}:\d{2})", cambio.get("message", ""))
        if m:
            return m.group(1)
        return (pd.Timestamp(cambio["committer"]["date"]) - pd.Timedelta(hours=5)).strftime("%d/%m/%Y %H:%M")
    except Exception:
        return None


def hora_archivo(ruta):
    """Fecha y hora (Lima) en que se guardó el archivo en esta carpeta."""
    return (pd.Timestamp(os.path.getmtime(ruta), unit="s") - pd.Timedelta(hours=5)).strftime("%d/%m/%Y %H:%M")


def archivo_sinpad_local():
    """sinpad_emergencias.csv o, si no está, el Excel más reciente que empiece con sinpad_emergencias."""
    if os.path.exists(ARCHIVO_SINPAD_CSV):
        return ARCHIVO_SINPAD_CSV
    excels = sorted(n for n in os.listdir(CARPETA)
                    if n.lower().startswith(PATRON_SINPAD_EXCEL) and n.lower().endswith(".xlsx"))
    return os.path.join(CARPETA, excels[-1]) if excels else None


def cargar_sinpad():
    """Al arrancar: el historial de esta carpeta (rápido, sin internet). Si no hay archivo, el de GitHub.
    Si no hay nada, None (la tarjeta de la portada sale «En preparación»)."""
    ruta = archivo_sinpad_local()
    if ruta is None:
        try:
            texto = descargar_sinpad()
            crudo, consulta = leer_texto_sinpad(texto)
            datos = preparar_sinpad(crudo, "github", consulta or hora_consulta_sinpad() or "—")
            if datos is not None:
                _SINPAD["error"], _SINPAD["firma"] = "", hashlib.md5(texto.encode("utf-8")).hexdigest()
            return datos
        except Exception as error:
            _SINPAD["error"] = f"{type(error).__name__}: {error}"
            return None
    try:
        if ruta.endswith(".csv"):
            with open(ruta, "rb") as archivo:     # tal cual (igual que llega de GitHub), para comparar después
                texto = archivo.read().decode("utf-8-sig")
            _SINPAD["firma"] = hashlib.md5(texto.encode("utf-8")).hexdigest()
            crudo, consulta = leer_texto_sinpad(texto)
            consulta = consulta or hora_consulta_sinpad() or hora_archivo(ruta)
        else:
            crudo = pd.read_excel(ruta)
            m = re.search(r"(\d{8})_(\d{4})", os.path.basename(ruta))   # sinpad_emergencias_20261127_160903.xlsx
            consulta = (pd.to_datetime(m.group(1) + m.group(2), format="%Y%m%d%H%M").strftime("%d/%m/%Y %H:%M")
                        if m else fecha_excel(ruta))
        return preparar_sinpad(crudo, "archivo", consulta or "—")
    except Exception as error:
        _SINPAD["error"] += f" | archivo: {type(error).__name__}: {error}"
        return None


def iniciar_sinpad():
    _SINPAD["datos"] = cargar_sinpad()
    _SINPAD["revisado"] = time.time()
    return _SINPAD["datos"]


def sinpad_vigente():
    return _SINPAD["datos"]


def revisar_sinpad():
    """Cada SINPAD_REVISAR_MINUTOS revisa en GitHub si hay un historial más nuevo (en segundo plano)."""
    if time.time() - _SINPAD["revisado"] < SINPAD_REVISAR_MINUTOS * 60:
        return
    with _CANDADO_SINPAD:
        if _SINPAD["actualizando"]:
            return
        _SINPAD["actualizando"] = True
    threading.Thread(target=_actualizar_sinpad, daemon=True).start()


def _actualizar_sinpad():
    try:
        texto = descargar_sinpad()
        firma = hashlib.md5(texto.encode("utf-8")).hexdigest()
        if firma != _SINPAD["firma"]:
            crudo, consulta = leer_texto_sinpad(texto)
            nuevo = preparar_sinpad(crudo, "github",
                                    consulta or hora_consulta_sinpad() or ahora_lima().strftime("%d/%m/%Y %H:%M"))
            if nuevo is not None:
                _SINPAD["datos"], _SINPAD["firma"] = nuevo, firma
        _SINPAD["error"] = ""
    except Exception as error:   # se queda el historial anterior; se reintenta más tarde
        _SINPAD["error"] = f"{type(error).__name__}: {error}"
    finally:
        _SINPAD["revisado"] = time.time()
        _SINPAD["actualizando"] = False


def periodo_rango(periodo, valor):
    """Inicio (incluido) y fin (excluido) del día, la semana (lunes a domingo) o el mes que contiene esa fecha."""
    fecha = pd.Timestamp(valor).normalize()
    if periodo == "mes":
        inicio = fecha.replace(day=1)
        return inicio, inicio + pd.offsets.MonthBegin(1)
    if periodo == "semana":
        inicio = fecha - pd.Timedelta(days=fecha.weekday())
        return inicio, inicio + pd.Timedelta(days=7)
    return fecha, fecha + pd.Timedelta(days=1)


def fecha_texto(fecha, con_dia=False, con_anio=True):
    """2026-11-27 -> '27 de noviembre de 2026' (o 'viernes 27 de noviembre de 2026')."""
    texto = f"{fecha.day} de {MESES[fecha.month - 1].lower()}" + (f" de {fecha.year}" if con_anio else "")
    return f"{DIAS_SEMANA[fecha.weekday()].lower()} {texto}" if con_dia else texto


def periodo_texto(periodo, valor):
    """Para los títulos: 'noviembre de 2026', 'semana del 23 al 29 de noviembre de 2026' o 'viernes 27 de ...'."""
    inicio, fin = periodo_rango(periodo, valor)
    if periodo == "mes":
        return f"{MESES[inicio.month - 1].lower()} de {inicio.year}"
    if periodo == "semana":
        ultimo = fin - pd.Timedelta(days=1)
        if inicio.month == ultimo.month:
            return f"semana del {inicio.day} al {fecha_texto(ultimo)}"
        return f"semana del {fecha_texto(inicio, con_anio=inicio.year != ultimo.year)} al {fecha_texto(ultimo)}"
    return fecha_texto(inicio, con_dia=True)


def opciones_periodo(sin, periodo):
    """Opciones del selector de fecha (la más reciente primero)."""
    d0, d1 = sin["desde"], sin["hasta"].normalize()
    opciones = []
    if periodo == "mes":
        for p in pd.period_range(d0, d1, freq="M")[::-1]:
            inicio, fin = p.start_time, p.end_time.normalize()
            etiqueta = f"{MESES[p.month - 1]} {p.year}"
            if inicio < d0:
                etiqueta += f" (desde el {d0:%d/%m})"
            elif fin > d1:
                etiqueta += f" (hasta el {d1:%d/%m})"
            opciones.append({"label": etiqueta, "value": inicio.strftime("%Y-%m-%d")})
    elif periodo == "semana":
        lunes = d0 - pd.Timedelta(days=d0.weekday())
        for inicio in pd.date_range(lunes, d1, freq="7D")[::-1]:
            ultimo = inicio + pd.Timedelta(days=6)
            mes_i, mes_f = MESES[inicio.month - 1][:3].lower(), MESES[ultimo.month - 1][:3].lower()
            etiqueta = f"{inicio.day} {mes_i} – {ultimo.day} {mes_f} {ultimo.year}"
            if ultimo > d1:
                etiqueta += " (en curso)"
            opciones.append({"label": etiqueta, "value": inicio.strftime("%Y-%m-%d")})
    else:
        for dia in pd.date_range(d0, d1)[::-1]:
            opciones.append({"label": fecha_texto(dia, con_dia=True).capitalize(), "value": dia.strftime("%Y-%m-%d")})
    return opciones


def filtrar_sinpad(d, niveles, peligros, dpto):
    """Filtros de la barra lateral. Sin nivel marcado = todos los niveles; sin peligro elegido = todos."""
    if niveles and set(niveles) != set(COLORES_NIVEL):
        d = d[d["nivel"].isin(niveles)]
    if peligros:
        d = d[d["peligro"].isin(peligros)]
    if dpto not in (None, NACIONAL):
        d = d[d["dpto"] == dpto]
    return d


def sinpad_del(sin, periodo, valor, niveles, peligros, dpto):
    """Emergencias del periodo elegido, con los filtros."""
    inicio, fin = periodo_rango(periodo, valor)
    d = sin["datos"]
    return filtrar_sinpad(d[(d["fecha"] >= inicio) & (d["fecha"] < fin)], niveles, peligros, dpto)


# ---- 3.10 Alertas de la portada (SINPAD, SENAMHI y dengue) -----------------------------------------------
def _plural(n, singular, plural):
    return f"{numero(n)} {singular if n == 1 else plural}"


def _enumerar(nombres):
    """['Piura', 'Ica'] -> 'Piura e Ica'; ['Piura', 'Tumbes', 'Lambayeque'] -> 'Piura, Tumbes y Lambayeque'"""
    nombres = [str(x) for x in nombres]
    if len(nombres) < 2:
        return "".join(nombres)
    ultimo = nombres[-1]
    y = "e" if re.match(r"(?i)(i|í|hi)(?!e)", ultimo) else "y"
    return ", ".join(nombres[:-1]) + f" {y} " + ultimo


def _alerta(base, etiqueta, titulo, detalle, roja, href, fecha, aviso=None):
    """Una alerta. roja=True: supera su umbral. aviso: la base lleva días sin actualizarse (se muestra en gris y el
    aviso reemplaza a la fecha)."""
    estado = "desactualizada" if aviso else ("roja" if roja else "informativa")
    return {"base": base, "etiqueta": etiqueta, "titulo": titulo, "detalle": detalle, "href": href,
            "fecha": aviso or fecha, "estado": estado}


def alertas_sinpad(sin):
    """1) Tarjeta "Emergencias registradas" en la vista Día (último día con registros).
    2) Tarjeta "Emergencias de nivel 4 y 5" en la vista Mes (mes en curso)."""
    if sin is None:
        return []
    hasta = sin["hasta"]
    aviso = (f"Sin datos desde {hasta:%d/%m}"
             if ahora_lima() - hasta > pd.Timedelta(days=ALERTA_DIAS_SIN_DATOS["sinpad"]) else None)

    dia = opciones_periodo(sin, "dia")[0]["value"]
    d = sinpad_del(sin, "dia", dia, [], [], NACIONAL)
    n, graves = len(d), int((d["nivel"] >= 4).sum())
    n_dist, n_dep = (d.groupby(["dpto", "provincia", "distrito"]).ngroups, d["dpto"].nunique()) if n else (0, 0)
    f = pd.Timestamp(dia)
    cuando = "Hoy" if f.normalize() == ahora_lima().normalize() else f"{f.day} {MESES_CORTOS[f.month - 1]}"
    hora = f" · hasta {hasta:%H:%M} h" if f.normalize() == hasta.normalize() else ""
    a1 = _alerta("sinpad", "SINPAD · Emergencias del día", _plural(n, "emergencia registrada", "emergencias registradas"),
                 (f"En {_plural(n_dist, 'distrito', 'distritos')} de {_plural(n_dep, 'departamento', 'departamentos')}"
                  if n else "Sin emergencias registradas en el día"),
                 graves > 0 or n >= UMBRAL_SINPAD_DIA, f"{RUTA_SINPAD}?periodo=dia&ir=sin-kpi-total-valor",
                 cuando + hora, aviso)

    mes = opciones_periodo(sin, "mes")[0]["value"]
    d = sinpad_del(sin, "mes", mes, [], [], NACIONAL)
    n, graves = len(d), int((d["nivel"] >= 4).sum())
    f = pd.Timestamp(mes)
    nombre_mes = MESES_LARGOS[f.month - 1]
    a2 = _alerta("sinpad", "SINPAD · Emergencias del mes",
                 f"{_plural(graves, 'emergencia', 'emergencias')} de nivel 4 y 5",
                 f"De {_plural(n, 'emergencia', 'emergencias')} en {nombre_mes}",
                 graves >= UMBRAL_SINPAD_MES_GRAVES, f"{RUTA_SINPAD}?periodo=mes&ir=sin-kpi-nivel-valor",
                 nombre_mes.capitalize(), aviso)
    return [a1, a2]


def alertas_pronostico(pron):
    """Tarjetas del pronóstico de hoy (o del primer día disponible): 1) "Distritos con precipitación pronosticada"
    y 2) heladas, que se ven en la tarjeta de temperaturas bajas. Si el pronóstico ya venció, sale en gris."""
    if pron is None:
        return []
    hoy = ahora_lima().normalize()
    fechas = list(pron["fechas"])
    siguientes = [f for f in fechas if f >= hoy]
    aviso = None if siguientes else f"Vencido el {fechas[-1]:%d/%m}"
    f = siguientes[0] if siguientes else fechas[-1]
    dia = f.strftime("%Y-%m-%d")
    t = por_distrito(pronostico_del(pron, dia, NACIONAL))
    cuando = "Hoy" if f == hoy else dia_corto(f)
    con_lluvia, fuertes = int((t["c_lluvia"] > 0).sum()), int((t["c_lluvia"] == 3).sum())
    moderada = int((t["c_lluvia"] == 2).sum())
    a1 = _alerta("pronostico", "SENAMHI · Precipitaciones", f"Lluvias en {_plural(con_lluvia, 'distrito', 'distritos')}",
                 f"Fuerte o tormenta: {fuertes} · moderada: {moderada}", fuertes >= UMBRAL_LLUVIA_FUERTE,
                 f"{RUTA_PRONOSTICO}?dia={dia}&modo=lluvia&ir=pron-kpi-lluvia", cuando, aviso)

    heladas, bajas = int((t["tmin"] <= HELADA).sum()), int((t["tmin"] <= TEMPERATURA_BAJA).sum())
    a2 = _alerta("pronostico", "SENAMHI · Temperaturas bajas",
                 f"Heladas en {_plural(heladas, 'distrito', 'distritos')}",
                 f"Mínima de {TEMPERATURA_BAJA} °C o menos en {_plural(bajas, 'distrito', 'distritos')}", heladas > 0,
                 f"{RUTA_PRONOSTICO}?dia={dia}&modo=temperatura&ir=pron-kpi-bajas", cuando, aviso)
    return [a1, a2]


def alertas_dengue(den):
    """1) Gráfico N.º 1: casos de la última semana completa (en la sala semanal, la última semana es preliminar y se
    usa la anterior; en la diaria, la última semana completa antes del corte). 2) Tarjeta "Defunciones" del año."""
    if den is None:
        return []
    anio, se, nac = den["anio"], den["se"], den["nacional"]
    hasta = fecha_datos(den)
    aviso = (f"Sin datos desde {hasta:%d/%m}"
             if ahora_lima() - hasta > pd.Timedelta(days=ALERTA_DIAS_SIN_DATOS[
                 "dengue_diario" if den.get("diaria") else "dengue"]) else None)
    fecha = f"Datos al {hasta:%d/%m}"
    s = den["semanal"]
    s = s[(s["amb"] == nac) & s["casos"].notna()]
    act, ant = s[s["anio"] == anio].set_index("se"), s[s["anio"] == anio - 1].set_index("se")
    ref = se if den.get("diaria") or (se - 1) not in act.index else se - 1
    v = float(act.at[ref, "casos"])
    inicio = act.at[ref, "inicio"]
    inicio = inicio_se(anio, ref) if pd.isna(inicio) else pd.Timestamp(inicio)
    semana = "Del " + rango_corto(inicio, inicio + pd.Timedelta(days=6))
    v_ant = float(ant.at[ref, "casos"]) if ref in ant.index else None
    v_previa = float(act.at[ref - 1, "casos"]) if (ref - 1) in act.index else None
    maximo = float(act.loc[act.index <= ref, "casos"].max())
    roja = (v_ant is not None and v >= v_ant * UMBRAL_DENGUE_VECES) or (v_previa is not None and v > v_previa)
    a1 = _alerta("dengue", "Dengue · Casos por semana", f"{_plural(v, 'caso', 'casos')} en una semana",
                 semana + (" · la más alta del año" if v >= maximo else ""), roja,
                 f"{RUTA_DENGUE}?ver=casos&ir=dengue-graf-1", fecha, aviso)

    r = resumen_dengue(den, nac)
    defs, defs_ant = r["def"] or 0, r["def_ant"]
    a2 = _alerta("dengue", "Dengue · Defunciones", f"{_plural(defs, 'defunción', 'defunciones')} en {anio}",
                 cambio_texto(defs, defs_ant, str(anio - 1)) if defs_ant else f"Acumulado de {anio}",
                 defs > 0 and (defs_ant is None or defs > defs_ant),
                 f"{RUTA_DENGUE}?ver=defunciones&ir=dengue-kpi-defunciones-valor", fecha, aviso)
    return [a1, a2]


def alertas_portada(pronostico, dengue, sinpad):
    """Las seis alertas en orden intercalado (SINPAD, SENAMHI, dengue, SINPAD, ...): así, las tres que se ven a la
    vez siempre son de bases distintas. Si una base falla, sus alertas no salen y la portada sigue funcionando."""
    listas = []
    for funcion, datos in ((alertas_sinpad, sinpad), (alertas_pronostico, pronostico), (alertas_dengue, dengue)):
        try:
            listas.append(funcion(datos))
        except Exception as error:
            print(f"[alertas] {funcion.__name__}: {type(error).__name__}: {error}", flush=True)
            listas.append([])
    return [lista[i] for i in range(2) for lista in listas if len(lista) > i]

# =============================================================================
# 4. GRÁFICOS  (una función por gráfico; todas devuelven una figura de Plotly)
# =============================================================================
# ---- 4.0 Estilo común de todos los gráficos ----------------------------------------
FUENTE_PLOTLY = f"{FUENTE}, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif"

pio.templates["tablero"] = go.layout.Template(layout=dict(
    font=dict(family=FUENTE_PLOTLY, size=12, color=C["tinta_2"]),
    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
    separators=SEPARADOR_DECIMAL + SEPARADOR_MILES,
    margin=dict(l=8, r=8, t=8, b=8),
    hoverlabel=dict(bgcolor=C["superficie"], bordercolor=C["borde"],
                    font=dict(family=FUENTE_PLOTLY, size=12, color=C["tinta"])),
    xaxis=dict(automargin=True, showgrid=False, zeroline=False, ticks="", showline=True,
               linecolor=C["borde"], tickfont=dict(color=C["tinta_3"], size=11),
               title=dict(font=dict(color=C["tinta_3"], size=11))),
    yaxis=dict(automargin=True, gridcolor=C["rejilla"], zeroline=False, ticks="", showline=False,
               tickfont=dict(color=C["tinta_3"], size=11),
               title=dict(font=dict(color=C["tinta_3"], size=11))),
    legend=dict(orientation="h", x=0, xanchor="left", y=1.02, yanchor="bottom",
                font=dict(color=C["tinta_2"], size=11), bgcolor="rgba(0,0,0,0)"),
    colorway=[p["color"] for p in PILARES.values()], bargap=0.22, barcornerradius=3,
))
pio.templates.default = "tablero"

CONFIG_GRAFICO = {"displaylogo": False, "responsive": True,
                  "modeBarButtonsToRemove": ["select2d", "lasso2d", "autoScale2d", "toggleSpikelines"],
                  "toImageButtonOptions": {"format": "png", "scale": 2}}
CONFIG_MINI = {"displayModeBar": False}


def figura_vacia(mensaje):
    fig = go.Figure()
    fig.add_annotation(text=mensaje, x=0.5, y=0.5, xref="paper", yref="paper",
                       showarrow=False, font=dict(size=13, color=C["tinta_3"]))
    fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)
    return fig


def marcar_anio(fig, anio):
    fig.add_vline(x=anio, line=dict(color=C["pacifico_medio"], width=1, dash="dot"), layer="below")


def colores_clase(clases):
    return [COLORES_CUARTIL.get(int(q), C["contexto"]) if not es_vacio(q) else C["contexto"] for q in clases]


def contorno(seleccion, ancho=2.5):
    """Borde azul oscuro solo en la barra elegida."""
    return dict(color=[COLOR_AZUL_PPT if s else "rgba(0,0,0,0)" for s in seleccion],
                width=[ancho if s else 0 for s in seleccion])


def grafico_sparkline(serie, anio, decimales=0):
    fig = go.Figure()
    fig.add_scatter(x=serie.index, y=serie.values, mode="lines",
                    line=dict(color=C["pacifico_medio"], width=1.6, shape="spline", smoothing=0.6),
                    fill="tozeroy", fillcolor=hex_a_rgba(C["pacifico_medio"], 0.10),
                    hovertemplate=f"%{{x}}: %{{y:,.{decimales}f}}<extra></extra>")
    if anio in serie.index and not es_vacio(serie.loc[anio]):
        fig.add_scatter(x=[anio], y=[serie.loc[anio]], mode="markers", hoverinfo="skip",
                        marker=dict(size=8, color=C["pacifico"], line=dict(color="white", width=1.5)))
    fig.update_layout(height=52, margin=dict(l=0, r=0, t=4, b=0), showlegend=False, hovermode="x",
                      xaxis=dict(visible=False), yaxis=dict(visible=False, rangemode="tozero"))
    return fig


def grafico_media_luna(valor, limites, colores, etiquetas=None, extremos=("BAJO", "ALTO"), decimales=1):
    """Velocímetro en media luna, con el mismo dibujo que el de los índices climáticos.
    limites: [desde, corte 1, ..., hasta]; colores: uno por tramo (de izquierda a derecha).
    etiquetas: nombre de cada tramo; si no se dan, se escriben los cortes."""
    desde, hasta = float(limites[0]), float(limites[-1])
    r_in = 0.36
    fig = go.Figure()

    def angulo(v):
        return 180 - (min(max(float(v), desde), hasta) - desde) / (hasta - desde) * 180

    def arco(a1, a2, radio, puntos=30):
        ang = np.radians(np.linspace(a1, a2, puntos))
        return list(radio * np.cos(ang)), list(radio * np.sin(ang))

    for k, color in enumerate(colores):
        a1, a2 = angulo(limites[k]), angulo(limites[k + 1])
        if a1 - a2 < 0.2:
            continue
        xo, yo = arco(a1, a2, 1)
        xi, yi = arco(a2, a1, r_in)
        fig.add_scatter(x=xo + xi + [xo[0]], y=yo + yi + [yo[0]], fill="toself", mode="lines", fillcolor=color,
                        line=dict(color="#4d4d4d", width=0.8), hoverinfo="skip")
        if etiquetas:
            medio = np.radians((a1 + a2) / 2)
            fig.add_annotation(x=1.13 * np.cos(medio), y=1.13 * np.sin(medio), text=etiquetas[k], showarrow=False,
                               textangle=90 - (a1 + a2) / 2, font=dict(size=8, color=C["tinta"]))
    if not etiquetas:  # números en los cortes
        for v in limites:
            a = np.radians(angulo(v))
            fig.add_annotation(x=1.12 * np.cos(a), y=1.12 * np.sin(a), text=numero(v, decimales), showarrow=False,
                               font=dict(size=9, color=C["tinta_2"]))
    xh, yh = arco(180, 0, r_in)
    fig.add_scatter(x=xh, y=yh, fill="toself", mode="lines", fillcolor="#ffffff",
                    line=dict(color="#4d4d4d", width=0.8), hoverinfo="skip")
    fig.add_shape(type="line", x0=-1, x1=1, y0=0, y1=0, line=dict(color="#4d4d4d", width=1))
    if not es_vacio(valor):
        a = np.radians(angulo(valor))
        largo = r_in * 0.86
        fig.add_annotation(x=largo * np.cos(a), y=largo * np.sin(a), ax=0, ay=0, xref="x", yref="y", axref="x",
                           ayref="y", text="", showarrow=True, arrowhead=2, arrowsize=1, arrowwidth=2.6,
                           arrowcolor="#111111")
        fig.add_scatter(x=[0], y=[0], mode="markers", hoverinfo="skip", marker=dict(size=9, color="#111111"))
    fig.add_annotation(x=-1, y=-0.02, text=f"<b>{extremos[0]}</b>", showarrow=False, xanchor="left", yanchor="top",
                       font=dict(size=9.5, color=C["tinta"]))
    fig.add_annotation(x=1, y=-0.02, text=f"<b>{extremos[1]}</b>", showarrow=False, xanchor="right", yanchor="top",
                       font=dict(size=9.5, color=C["tinta"]))
    fig.update_layout(showlegend=False, margin=dict(l=2, r=2, t=2, b=2),
                      xaxis=dict(visible=False, range=[-1.24, 1.24], fixedrange=True),
                      yaxis=dict(visible=False, range=[-0.17, 1.27], fixedrange=True, scaleanchor="x", scaleratio=1))
    return fig


# ---- 4.1 Índices climáticos ---------------------------------------------------------
def grafico_velocimetro_clima(cfg, valor):
    segs = segmentos_clima(cfg)
    n, r_in = len(segs), 0.36
    paso = 180 / n
    fig = go.Figure()

    def arco(a1, a2, radio, puntos=24):
        ang = np.radians(np.linspace(a1, a2, puntos))
        return list(radio * np.cos(ang)), list(radio * np.sin(ang))

    for k, seg in enumerate(segs):  # sectores de igual tamaño, cálido a la izquierda
        a1, a2 = 180 - k * paso, 180 - (k + 1) * paso
        xo, yo = arco(a1, a2, 1)
        xi, yi = arco(a2, a1, r_in)
        fig.add_scatter(x=xo + xi + [xo[0]], y=yo + yi + [yo[0]], fill="toself", mode="lines",
                        fillcolor=seg["color"], line=dict(color="#4d4d4d", width=0.8), hoverinfo="skip")
        medio = np.radians((a1 + a2) / 2)
        etiqueta = "NEUTRO" if seg["grupo"] == "Neutro" else seg["magnitud"].upper()
        etiqueta = {"MUY FUERTE": "MUY<br>FUERTE", "EXTRAORDINARIA": "EXTRA-<br>ORDINARIA"}.get(etiqueta, etiqueta)
        fig.add_annotation(x=1.12 * np.cos(medio), y=1.12 * np.sin(medio), text=etiqueta, showarrow=False,
                           textangle=90 - (a1 + a2) / 2, font=dict(size=8, color=C["tinta"]))
    xh, yh = arco(180, 0, r_in)  # centro blanco
    fig.add_scatter(x=xh, y=yh, fill="toself", mode="lines", fillcolor="#ffffff",
                    line=dict(color="#4d4d4d", width=0.8), hoverinfo="skip")
    fig.add_shape(type="line", x0=-1, x1=1, y0=0, y1=0, line=dict(color="#4d4d4d", width=1))

    k = clasificar_clima(valor, cfg)
    if k is not None:  # aguja: dentro del sector de su categoría
        seg = segs[k]
        fraccion = (seg["hasta"] - float(valor)) / (seg["hasta"] - seg["desde"])
        fraccion = min(max(fraccion, 0.06), 0.94)
        angulo = np.radians(180 - (k + fraccion) * paso)
        largo = r_in * 0.86
        fig.add_annotation(x=largo * np.cos(angulo), y=largo * np.sin(angulo), ax=0, ay=0,
                           xref="x", yref="y", axref="x", ayref="y", text="", showarrow=True,
                           arrowhead=2, arrowsize=1, arrowwidth=2.6, arrowcolor="#111111")
        fig.add_scatter(x=[0], y=[0], mode="markers", hoverinfo="skip",
                        marker=dict(size=9, color="#111111"))
    fig.add_annotation(x=-1, y=-0.02, text="<b>CÁLIDA</b>", showarrow=False, xanchor="left", yanchor="top",
                       font=dict(size=9.5, color=C["tinta"]))
    fig.add_annotation(x=1, y=-0.02, text="<b>FRÍA</b>", showarrow=False, xanchor="right", yanchor="top",
                       font=dict(size=9.5, color=C["tinta"]))
    fig.update_layout(showlegend=False, margin=dict(l=2, r=2, t=2, b=2),
                      xaxis=dict(visible=False, range=[-1.24, 1.24], fixedrange=True),
                      yaxis=dict(visible=False, range=[-0.17, 1.27], fixedrange=True,
                                 scaleanchor="x", scaleratio=1))
    return fig


def limites_neutro(cfg):
    return cfg["frias"][0][1], cfg["calidas"][-1][1]


def picos(serie, ventana, umbral, maximos=True, cuantos=3):
    """Meses que son el pico de su episodio (máximo o mínimo en ±ventana meses)."""
    s = serie if maximos else -serie
    techo = s.rolling(2 * ventana + 1, center=True, min_periods=1).max()
    candidatos = s[(s == techo) & (s > (umbral if maximos else -umbral))].sort_values(ascending=False)
    elegidos = []
    for i in candidatos.index:  # un solo pico por episodio (evita empates vecinos)
        if all(abs(i - j) > ventana for j in elegidos):
            elegidos.append(i)
    return elegidos[:cuantos]


def grafico_evolucion_clima(clima, clave, idx):
    cfg = INDICES_CLIMA[clave]
    dec = cfg["decimales"]
    lim_frio, lim_calido = limites_neutro(cfg)
    unidad = cfg.get("unidad", "")
    sufijo = f" {unidad}" if unidad else ""
    datos = clima[["fecha", "etiqueta", clave, clave + "_prelim"]].dropna(subset=[clave])
    t = datos["fecha"].to_numpy(dtype="datetime64[ns]").astype("int64")
    v = datos[clave].to_numpy(dtype=float)
    xs, ys = [], []
    for i in range(len(v)):  # se agrega el punto donde la curva cruza el cero
        if i and v[i - 1] * v[i] < 0:
            f = v[i - 1] / (v[i - 1] - v[i])
            xs.append(t[i - 1] + f * (t[i] - t[i - 1]))
            ys.append(0.0)
        xs.append(t[i])
        ys.append(v[i])
    xs = pd.to_datetime(np.array(xs).astype("int64"))
    ys = np.array(ys)
    fig = go.Figure()
    fig.add_scatter(x=xs, y=np.maximum(ys, 0), mode="lines", fill="tozeroy", line=dict(width=0),
                    fillcolor=hex_a_rgba(COLOR_CALIDO, 0.62), hoverinfo="skip", showlegend=False)
    fig.add_scatter(x=xs, y=np.minimum(ys, 0), mode="lines", fill="tozeroy", line=dict(width=0),
                    fillcolor=hex_a_rgba(COLOR_FRIO, 0.62), hoverinfo="skip", showlegend=False)
    segs = segmentos_clima(cfg)
    custom = [[e, valor_con_unidad(x, cfg), segs[clasificar_clima(x, cfg)]["texto"], " (preliminar)" if p else ""]
              for e, x, p in zip(datos["etiqueta"], v, datos[clave + "_prelim"])]
    fig.add_scatter(x=datos["fecha"], y=v, mode="lines", line=dict(color=C["tinta"], width=1.4),
                    customdata=custom, showlegend=False,
                    hovertemplate="<b>%{customdata[0]}</b>: %{customdata[1]}%{customdata[3]}"
                                  "<br>%{customdata[2]}<extra></extra>")
    for y, texto, color, ancla in [(lim_calido, f"Umbral cálido {umbral_texto(lim_calido, cfg.get('decimales_criterio', 1))} {unidad}",
                                    COLOR_CALIDO, "bottom"),
                                   (lim_frio, f"Umbral frío {umbral_texto(lim_frio, cfg.get('decimales_criterio', 1))} {unidad}",
                                    COLOR_FRIO, "top")]:
        fig.add_hline(y=y, line=dict(color=color, width=1.2, dash="dash"), layer="below")
        fig.add_annotation(x=0, xref="paper", y=y, text=texto, showarrow=False, xanchor="left", yanchor=ancla,
                           font=dict(size=10.5, color=color), bgcolor=hex_a_rgba(C["superficie"], 0.8))
    fig.add_hline(y=0, line=dict(color=C["tinta_3"], width=1), layer="below")

    serie = datos[clave]
    for i in picos(serie, 9, lim_calido, True, 3) + picos(serie, 9, lim_frio, False, 2):
        if i == idx:
            continue
        arriba = serie[i] > 0
        fig.add_annotation(x=datos.loc[i, "fecha"], y=serie[i], ax=0, ay=-26 if arriba else 26,
                           text=f"{valor_con_unidad(serie[i], cfg)} · {datos.loc[i, 'etiqueta']}", showarrow=True,
                           arrowhead=0, arrowwidth=1, arrowcolor=C["tinta_3"],
                           font=dict(size=10, color=C["tinta_2"]), bgcolor=hex_a_rgba(C["superficie"], 0.8))
    fila = clima.loc[idx]
    if not es_vacio(fila[clave]):
        fig.add_scatter(x=[fila["fecha"]], y=[fila[clave]], mode="markers", hoverinfo="skip", showlegend=False,
                        marker=dict(size=14, color=C["superficie"], line=dict(color=C["tinta"], width=3)))
        cerca_del_final = fila["fecha"] > datos["fecha"].max() - pd.DateOffset(months=18)
        fig.add_annotation(x=fila["fecha"], y=fila[clave], ax=-60 if cerca_del_final else 0,
                           ay=-34 if fila[clave] >= 0 else 34,
                           text=f"<b>{valor_con_unidad(fila[clave], cfg)} · {fila['etiqueta']}</b>", showarrow=True,
                           arrowhead=0, arrowwidth=1.4, arrowcolor=C["tinta"],
                           font=dict(size=12, color=C["superficie"]), bgcolor=C["tinta"], borderpad=4)
    fig.add_vline(x=fila["fecha"], line=dict(color=C["pacifico_medio"], width=1, dash="dot"), layer="below")
    bajo, alto = min(np.nanmin(v), lim_frio), max(np.nanmax(v), lim_calido)
    pad = (alto - bajo) * 0.1
    fig.update_layout(
        hovermode="closest", margin=dict(l=4, r=4, t=36, b=4),
        yaxis=dict(title=clave, range=[bajo - pad, alto + pad * 1.8], zeroline=False, ticksuffix=sufijo),
        xaxis=dict(showgrid=False, tickformat="%Y", dtick="M24",
                   range=[datos["fecha"].min() - pd.DateOffset(months=2), datos["fecha"].max() + pd.DateOffset(months=4)]))
    return fig


def grafico_estacional_clima(clima, clave, idx):
    cfg = INDICES_CLIMA[clave]
    dec = cfg["decimales"]
    lim_frio, lim_calido = limites_neutro(cfg)
    anio_sel = int(clima.loc[idx, "anio"])
    tabla = clima.pivot_table(index="anio", columns="mes", values=clave, aggfunc="first").reindex(columns=range(1, 13))
    anio_max = int(tabla.max(axis=1).idxmax())
    fig = go.Figure()
    fig.add_hrect(y0=lim_frio, y1=lim_calido, fillcolor=C["niebla"], opacity=1, line_width=0, layer="below")
    fig.add_annotation(x=12.4, y=(lim_frio + lim_calido) / 2, text="Neutro", showarrow=False, xanchor="left",
                       font=dict(size=10, color=C["tinta_3"]))

    def linea(anio, color, ancho, marcadores=False, opacidad=1.0):
        fila = tabla.loc[anio]
        custom = [[anio, MESES[m - 1], valor_con_unidad(x, cfg)] for m, x in fila.items()]
        fig.add_scatter(x=list(range(1, 13)), y=fila.values, mode="lines+markers" if marcadores else "lines",
                        line=dict(color=color, width=ancho, shape="spline", smoothing=0.5), opacity=opacidad,
                        marker=dict(size=7, color=color), customdata=custom, showlegend=False,
                        hovertemplate="<b>%{customdata[1]} %{customdata[0]}</b>: %{customdata[2]}<extra></extra>")
        validos = fila.dropna()
        if marcadores or anio == anio_max:
            fig.add_annotation(x=validos.index[-1], y=validos.iloc[-1], text=f"<b>{anio}</b>", showarrow=False,
                               xanchor="left", xshift=8, font=dict(size=12, color=color))

    for anio in tabla.index:
        if anio not in (anio_sel, anio_max):
            linea(anio, "#b9c9d9", 1.2, opacidad=0.8)
    if anio_max != anio_sel:
        linea(anio_max, COLOR_CALIDO, 2.4)
    linea(anio_sel, C["tinta"], 3.4, marcadores=True)
    valor = clima.loc[idx, clave]
    if not es_vacio(valor):
        fig.add_scatter(x=[clima.loc[idx, "mes"]], y=[valor], mode="markers", hoverinfo="skip", showlegend=False,
                        marker=dict(size=16, color="rgba(0,0,0,0)", line=dict(color=C["pacifico_medio"], width=3)))
    fig.update_layout(hovermode="closest", margin=dict(l=4, r=40, t=8, b=4),
                      xaxis=dict(tickvals=list(range(1, 13)), ticktext=[m[:3] for m in MESES], range=[0.7, 13.2],
                                 showgrid=False),
                      yaxis=dict(title=clave, zeroline=True, zerolinecolor=C["contexto"],
                                 ticksuffix=f" {cfg['unidad']}" if cfg.get("unidad") else ""))
    return fig


def grafico_calendario_clima(clima, clave, idx):
    cfg = INDICES_CLIMA[clave]
    segs, dec = segmentos_clima(cfg), cfg["decimales"]
    anios = sorted(clima["anio"].unique(), reverse=True)
    tabla = clima.pivot_table(index="anio", columns="mes", values=clave, aggfunc="first")
    tabla = tabla.reindex(index=anios, columns=range(1, 13))
    z = [[clasificar_clima(v, cfg) for v in fila] for fila in tabla.to_numpy()]
    texto = [[valor_clima(v, 1) if not es_vacio(v) else "" for v in fila] for fila in tabla.to_numpy()]
    custom = [[[f"{MESES[m - 1]} {a}", valor_con_unidad(v, cfg),
                segs[c]["texto"] if c is not None else "Sin dato"]
               for m, v, c in zip(range(1, 13), fila, zfila)]
              for a, fila, zfila in zip(anios, tabla.to_numpy(), z)]
    n = len(segs)
    escala = []
    for i, seg in enumerate(segs):
        escala += [[i / n, seg["color"]], [(i + 1) / n, seg["color"]]]
    fig = go.Figure(go.Heatmap(
        z=z, x=list(range(1, 13)), y=anios, text=texto, texttemplate="%{text}",
        textfont=dict(size=10), customdata=custom, colorscale=escala, zmin=-0.5, zmax=n - 0.5,
        showscale=False, xgap=2, ygap=2, hoverongaps=False,
        hovertemplate="<b>%{customdata[0]}</b>: %{customdata[1]}<br>%{customdata[2]}<extra></extra>"))
    fila = clima.loc[idx]
    fig.add_shape(type="rect", x0=fila["mes"] - 0.5, x1=fila["mes"] + 0.5, y0=fila["anio"] - 0.5,
                  y1=fila["anio"] + 0.5, line=dict(color=C["tinta"], width=2.5), fillcolor="rgba(0,0,0,0)")
    fig.update_layout(margin=dict(l=4, r=4, t=4, b=4), plot_bgcolor=C["niebla"],
                      xaxis=dict(tickvals=list(range(1, 13)), ticktext=[m[:3] for m in MESES], side="top",
                                 showline=False, tickfont=dict(size=11)),
                      yaxis=dict(tickvals=anios, autorange="reversed", showgrid=False, tickfont=dict(size=11)))
    return fig




# ---- 4.2 Índice de Desastres (ID) ---------------------------------------------------
def grafico_velocimetro_id(valor, previo, cortes, referencia=None):
    """Tarjeta principal: ID de 0 a 10, con los colores de los cuartiles del año."""
    if es_vacio(valor):
        return figura_vacia("Sin dato")
    tope = INDICADORES_ID[COL_ID]["tope"]
    limites = [0] + [float(c) for c in cortes] + [tope]
    gauge = dict(shape="angular", bgcolor=C["rejilla"], borderwidth=0,
                 axis=dict(range=[0, tope], tickvals=list(range(0, tope + 1, 2)), tickwidth=1,
                           tickcolor=C["borde"], tickfont=dict(size=10, color=C["tinta_3"])),
                 bar=dict(color=C["tinta"], thickness=0.22),
                 steps=[dict(range=[limites[i], limites[i + 1]], color=COLORES_CUARTIL[i + 1]) for i in range(4)])
    if referencia is not None:  # marca azul = promedio del Perú
        gauge["threshold"] = dict(line=dict(color=C["pacifico_medio"], width=3), thickness=0.9, value=referencia)
    hay_previo = not es_vacio(previo)
    indicador = go.Indicator(mode="gauge+number+delta" if hay_previo else "gauge+number", value=valor,
                             gauge=gauge, domain=dict(x=[0, 1], y=[0, 1]),
                             number=dict(valueformat=".1f", font=dict(size=34, color=COLOR_AZUL_PPT)))
    if hay_previo:  # ▲ rojo si sube, ▼ azul si baja
        indicador.delta = dict(reference=float(previo), valueformat=".1f", position="bottom",
                               increasing=dict(color=C["empeora"], symbol="▲ "),
                               decreasing=dict(color=C["mejora"], symbol="▼ "), font=dict(size=13))
    fig = go.Figure(indicador)
    fig.update_layout(margin=dict(l=22, r=22, t=14, b=0))
    return fig


def grafico_ranking_id(corte, dpto_sel, col):
    """Gráfico 1: departamentos de mayor a menor, en colores de cuartil."""
    datos = corte.sort_values(col)  # el mayor queda arriba
    dec = INDICADORES_ID[col]["decimales"]
    sel = (datos[COL_DPTO] == dpto_sel).to_numpy()
    fig = go.Figure(go.Bar(
        y=datos[COL_DPTO], x=datos[col], orientation="h",
        marker=dict(color=colores_clase(datos[col_cuartil(col)]), line=contorno(sel)),
        text=[numero(v, dec) for v in datos[col]], textposition="outside", cliponaxis=False,
        textfont=dict(size=10.5, color=COLOR_AZUL_PPT), customdata=datos[["NOMBRE"]].to_numpy(),
        hovertemplate="<b>%{customdata[0]}</b>: %{text}<extra></extra>"))
    fig.update_layout(bargap=0.2, showlegend=False, margin=dict(l=4, r=8, t=4, b=4),
                      xaxis=dict(visible=False, range=[0, corte[col].max() * 1.15]),
                      yaxis=dict(tickvals=list(datos[COL_DPTO]), showgrid=False, showline=True, linecolor=C["borde"],
                                 ticktext=[f"<b>{n}</b>" if s else n for n, s in zip(datos["NOMBRE"], sel)],
                                 tickfont=dict(size=10.5, color=C["tinta"])))
    return fig


def grafico_mapa_id(corte, geojson, centros, dpto_sel, col):
    """Gráfico 2: mapa departamental en colores de cuartil."""
    info = INDICADORES_ID[col]
    textos = textos_clases(corte[col], corte[col_cuartil(col)], formato_id(col), tope=info["tope"])
    fig = go.Figure()
    hover = ("<b>%{customdata[0]}</b><br>" + info["corto"] + ": %{customdata[1]}"
             "<br>Puesto: %{customdata[2]} de " + str(len(corte)) + "<extra></extra>")
    for q in sorted(COLORES_CUARTIL, reverse=True):
        sub = corte[corte[col_cuartil(col)] == q]
        color = COLORES_CUARTIL[q]
        fig.add_trace(go.Choropleth(
            geojson=geojson, featureidkey=CLAVE_GEOJSON, locations=sub[COL_DPTO], z=[q] * len(sub),
            colorscale=[[0, color], [1, color]], showscale=False, name=textos[q], showlegend=True,
            marker=dict(line=dict(color=BORDE_MAPA, width=0.6)),
            customdata=[[n, numero(v, info["decimales"]), int(p)]
                        for n, v, p in zip(sub["NOMBRE"], sub[col], sub[col_puesto(col)])],
            hovertemplate=hover))
    if dpto_sel != NACIONAL:  # contorno del seleccionado
        fig.add_trace(go.Choropleth(
            geojson=geojson, featureidkey=CLAVE_GEOJSON, locations=[dpto_sel], z=[1],
            colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]], showscale=False,
            showlegend=False, hoverinfo="skip", marker=dict(line=dict(color=COLOR_AZUL_PPT, width=2.8))))
    filas = corte.set_index(COL_DPTO)
    top3 = [d for d in corte[COL_DPTO].head(3) if d in centros]  # insignias 1, 2 y 3
    fig.add_trace(go.Scattergeo(
        lon=[centros[d][0] for d in top3], lat=[centros[d][1] for d in top3],
        text=[str(int(filas.loc[d, col_puesto(col)])) for d in top3],
        mode="markers+text", textposition="middle center", showlegend=False, hoverinfo="skip",
        marker=dict(size=19, color=C["superficie"], line=dict(color=C["tinta"], width=1.5)),
        textfont=dict(size=11, color=C["tinta"], family=FUENTE_PLOTLY)))
    if dpto_sel in centros and dpto_sel in filas.index:  # nombre del seleccionado
        lon, lat = centros[dpto_sel]
        fig.add_trace(go.Scattergeo(
            lon=[lon], lat=[lat], text=[f"<b>{filas.loc[dpto_sel, 'NOMBRE']}</b>"], mode="text",
            textposition="bottom center" if dpto_sel in top3 else "middle center",
            showlegend=False, hoverinfo="skip",
            textfont=dict(size=12, color=C["tinta"], family=FUENTE_PLOTLY,
                          shadow="0 0 3px #fff, 0 0 3px #fff, 0 0 2px #fff")))
    fig.update_geos(fitbounds="locations", visible=False, bgcolor="rgba(0,0,0,0)", projection_type="mercator")
    fig.update_layout(margin=dict(l=0, r=0, t=0, b=0), dragmode=False,
                      legend=dict(orientation="v", x=0.02, y=0.04, yanchor="bottom",
                                  font=dict(size=12, color=C["tinta"])))
    return aligerar_mapa(fig)


def grafico_evolucion_id(serie_nac, anio, col, serie_dpto=None, nombre_dpto=""):
    """Gráfico 3: evolución del promedio del Perú (y del departamento elegido), con tendencia y eventos."""
    info = INDICADORES_ID[col]
    dec = info["decimales"]
    fig = go.Figure()
    if serie_dpto is not None:
        principal, nombre = serie_dpto[col], nombre_dpto
        fig.add_scatter(x=serie_nac.index, y=serie_nac[col], name="Promedio del Perú", mode="lines",
                        line=dict(color=C["contexto"], width=2),
                        hovertemplate="Promedio del Perú: %{y:.2f}<extra></extra>")
    else:
        principal, nombre = serie_nac[col], "Promedio del Perú"
    fig.add_scatter(x=principal.index, y=principal, name=nombre, mode="lines+markers+text",
                    line=dict(color=COLOR_AZUL_PPT, width=2.6), marker=dict(size=6, color=COLOR_AZUL_PPT),
                    text=[numero(v, dec) for v in principal], textposition="top center",
                    textfont=dict(size=10.5, color=COLOR_AZUL_PPT),
                    hovertemplate=f"{nombre}: %{{y:.2f}}<extra></extra>")
    validos = principal.dropna()
    if len(validos) > 2:  # tendencia lineal
        x = validos.index.astype(float).to_numpy()
        pendiente, intercepto = np.polyfit(x, validos.to_numpy(dtype=float), 1)
        fig.add_scatter(x=validos.index, y=intercepto + pendiente * x, mode="lines", hoverinfo="skip",
                        name=f"Tendencia ({con_signo(pendiente, 3)} por año)",
                        line=dict(color=C["pacifico_medio"], width=1.6, dash="dot"))
    eventos = [a for a in EVENTOS if a in principal.index and not es_vacio(principal.loc[a])]
    fig.add_scatter(x=eventos, y=[principal.loc[a] for a in eventos], mode="markers", showlegend=False,
                    hoverinfo="skip", marker=dict(size=10, color=COLOR_ROJO_PPT, line=dict(color="white", width=1.5)))
    for a in eventos:
        fig.add_annotation(x=a, y=principal.loc[a], text=EVENTOS[a], ax=-44, ay=-46, showarrow=True, arrowhead=0,
                           arrowwidth=1, arrowcolor=COLOR_ROJO_PPT, font=dict(size=10.5, color=COLOR_ROJO_PPT),
                           bgcolor=hex_a_rgba(C["superficie"], 0.9))
    if anio in principal.index and not es_vacio(principal.loc[anio]):
        fig.add_scatter(x=[anio], y=[principal.loc[anio]], mode="markers", showlegend=False, hoverinfo="skip",
                        marker=dict(size=14, color="rgba(0,0,0,0)", line=dict(color=C["pacifico_medio"], width=3)))
    marcar_anio(fig, anio)
    tope = np.nanmax([principal.max(), serie_nac[col].max()])
    fig.update_layout(hovermode="x unified", margin=dict(l=4, r=4, t=36, b=4),
                      legend=dict(y=1.04, traceorder="normal"),
                      xaxis=dict(dtick=2, tick0=int(principal.index.min()), tickfont=dict(size=10.5)),
                      yaxis=dict(range=[0, tope * 1.3], tickformat=f".{dec}f"))
    return fig


def grafico_relacion_id(base, dpto_sel, anio, col):
    """Gráfico 4: frecuencia de los desastres contra severidad de los daños, año a año (con «Reproducir»).
    Burbuja = departamento; tamaño = ID; color = cuartil del indicador; curvas = mismo ID.
    Devuelve un dict (Dash lo acepta) porque así los cuadros de la animación se arman rápido."""
    anios = lista_anios(base)
    max_y = base[COL_SEV].max() * 1.12
    tam_ref = base[COL_ID].max() / 34 ** 2
    cq = col_cuartil(col)

    def trazas_del_anio(a):
        d = base[base[COL_ANIO] == a].sort_values(COL_DPTO)
        etiquetados = set(d.nlargest(3, col)[COL_DPTO]) if dpto_sel == NACIONAL else {dpto_sel}
        principal = dict(
            type="scatter", x=d[COL_FREC].tolist(), y=d[COL_SEV].tolist(), ids=d[COL_DPTO].tolist(),
            mode="markers+text", textposition="top center", showlegend=False,
            text=[n if k in etiquetados else "" for k, n in zip(d[COL_DPTO], d["NOMBRE"])],
            textfont=dict(size=10.5, color=C["tinta"]),
            marker=dict(size=d[COL_ID].clip(lower=0.05).tolist(), sizemode="area", sizeref=tam_ref, sizemin=5,
                        opacity=0.9, line=dict(color=BORDE_MAPA, width=0.8), color=colores_clase(d[cq])),
            customdata=[[k, n, numero(i, 1)] for k, n, i in zip(d[COL_DPTO], d["NOMBRE"], d[COL_ID])],
            hovertemplate=("<b>%{customdata[1]}</b> (" + str(a) + ")<br>Frecuencia: %{x:.2f}"
                           "<br>Severidad de los daños: %{y:.2f}<br>ID: %{customdata[2]}<extra></extra>"))
        sel = d[d[COL_DPTO] == dpto_sel]
        anillo = dict(type="scatter", x=sel[COL_FREC].tolist(), y=sel[COL_SEV].tolist(), mode="markers",
                      hoverinfo="skip", showlegend=False,
                      marker=dict(size=[max(np.sqrt(v / tam_ref), 5) + 9 for v in sel[COL_ID]],
                                  symbol="circle-open", color=COLOR_AZUL_PPT, line=dict(width=2.5)))
        return [principal, anillo]

    leyenda = [go.Scatter(x=[None], y=[None], mode="markers", name=f"Cuartil {q}",
                          marker=dict(size=11, color=COLORES_CUARTIL[q], line=dict(color=BORDE_MAPA, width=0.8)))
               for q in sorted(COLORES_CUARTIL, reverse=True)]
    fig = go.Figure(data=trazas_del_anio(anio) + leyenda)
    for valor_id in (2, 4, 6):  # curvas de igual ID: severidad = ID / (10 x frecuencia)
        xs = np.linspace(max(valor_id / 10 / max_y, 0.02), 1.02, 60)
        fig.add_scatter(x=xs, y=valor_id / (10 * xs), mode="lines", hoverinfo="skip", showlegend=False,
                        line=dict(color=C["contexto"], width=1, dash="dash"))
        fig.add_annotation(x=1.02, y=valor_id / 10.2, text=f"ID = {valor_id}", showarrow=False, xanchor="left",
                           font=dict(size=10, color=C["tinta_3"]))
    for x, y, texto, xa, ya in [(1.0, max_y, "Frecuente y severo", "right", "top"),
                                (0.0, 0.0, "Poco frecuente y leve", "left", "bottom")]:
        fig.add_annotation(x=x, y=y, text=texto, showarrow=False, xanchor=xa, yanchor=ya,
                           font=dict(size=11, color=C["tinta_3"]))
    animar = dict(frame=dict(duration=900, redraw=False), fromcurrent=True,
                  transition=dict(duration=600, easing="cubic-in-out"))
    pausar = dict(frame=dict(duration=0, redraw=False), mode="immediate", transition=dict(duration=0))
    fig.update_layout(
        margin=dict(l=4, r=40, t=36, b=80), legend=dict(y=1.04),
        xaxis=dict(title="Frecuencia de los desastres (0 a 1)", range=[0, 1.02], showgrid=True, gridcolor=C["rejilla"]),
        yaxis=dict(title="Severidad de los daños (0 a 1)", range=[0, max_y]),
        updatemenus=[dict(type="buttons", direction="left", x=0, xanchor="left", y=-0.16, yanchor="top",
                          showactive=False, pad=dict(t=0, r=8), bgcolor=C["superficie"],
                          bordercolor=C["borde"], font=dict(size=11, color=C["tinta"]),
                          buttons=[dict(label="▶ Reproducir", method="animate", args=[None, animar]),
                                   dict(label="❚❚ Pausa", method="animate", args=[[None], pausar])])],
        sliders=[dict(active=anios.index(anio) if anio in anios else 0,
                      x=0.28, len=0.72, y=-0.12, yanchor="top", pad=dict(t=0, b=0),
                      currentvalue=dict(prefix="Año ", font=dict(size=12, color=C["tinta"]), xanchor="right"),
                      tickcolor=C["borde"], font=dict(size=9, color=C["tinta_3"]),
                      bgcolor=C["rejilla"], activebgcolor=C["pacifico_medio"], bordercolor=C["borde"],
                      steps=[dict(label=str(a) if (a - anios[0]) % 4 == 0 or a == anios[-1] else "",
                                  method="animate", args=[[str(a)], pausar]) for a in anios])])
    figura = fig.to_plotly_json()
    figura["frames"] = [dict(name=str(a), traces=[0, 1], data=trazas_del_anio(a)) for a in anios]
    return figura


def grafico_calor_id(base, dpto_sel, anio, col):
    """Gráfico 5: departamento x año en colores de cuartil. Arriba los más oscuros (cuartil promedio más alto)."""
    cuartiles = base.pivot_table(index=COL_DPTO, columns=COL_ANIO, values=col_cuartil(col))
    valores = base.pivot_table(index=COL_DPTO, columns=COL_ANIO, values=col)
    orden = (pd.DataFrame({"q": cuartiles.mean(axis=1), "v": valores.mean(axis=1)})
             .sort_values(["q", "v"], ascending=False).index)
    cuartiles, valores = cuartiles.loc[orden], valores.loc[orden]
    anios = list(cuartiles.columns)
    escala = []
    for i, q in enumerate(sorted(COLORES_CUARTIL)):  # escala de 4 bloques de color
        escala += [[i / 4, COLORES_CUARTIL[q]], [(i + 1) / 4, COLORES_CUARTIL[q]]]
    dec = INDICADORES_ID[col]["decimales"]
    custom = [[[nombre_visible(d), numero(v, dec)] for v in fila] for d, fila in zip(orden, valores.to_numpy())]
    fig = go.Figure(go.Heatmap(
        z=cuartiles.to_numpy(), x=anios, y=[nombre_visible(d) for d in orden], customdata=custom,
        zmin=0.5, zmax=4.5, colorscale=escala, xgap=2, ygap=2, hoverongaps=False, showscale=False,
        hovertemplate="<b>%{customdata[0]}</b>, %{x}<br>" + INDICADORES_ID[col]["corto"]
                      + ": %{customdata[1]}<br>Cuartil: %{z}<extra></extra>"))
    for q in sorted(COLORES_CUARTIL, reverse=True):  # leyenda
        fig.add_scatter(x=[None], y=[None], mode="markers", name=f"Cuartil {q}",
                        marker=dict(symbol="square", size=12, color=COLORES_CUARTIL[q]))
    marco = dict(type="rect", line=dict(color=COLOR_AZUL_PPT, width=2.2), fillcolor="rgba(0,0,0,0)")
    if dpto_sel in list(orden):
        i = list(orden).index(dpto_sel)
        fig.add_shape(**marco, x0=anios[0] - 0.5, x1=anios[-1] + 0.5, y0=i - 0.5, y1=i + 0.5)
    if anio in anios:
        fig.add_shape(**marco, x0=anio - 0.5, x1=anio + 0.5, y0=-0.5, y1=len(orden) - 0.5)
    fig.update_layout(margin=dict(l=4, r=4, t=56, b=4), legend=dict(y=1.09, x=1, xanchor="right"),
                      xaxis=dict(dtick=1, tickfont=dict(size=10.5), showline=False, side="top"),
                      yaxis=dict(autorange="reversed", tickfont=dict(size=11, color=C["tinta"]), showgrid=False))
    return fig


# ---- 4.3 INFORM Risk ------------------------------------------------------------------
def grafico_escala_inform(valor):
    """Tarjeta: escala de 0 a 10 con los colores de las clases y una marca en el valor (como la presentación)."""
    fig = go.Figure()
    limites = [c[1] for c in CLASES_INFORM] + [10]
    for (nombre, desde, color), hasta in zip(CLASES_INFORM, limites[1:]):
        fig.add_shape(type="rect", x0=desde, x1=hasta, y0=0, y1=1, fillcolor=color, line=dict(width=0))
    if not es_vacio(valor):
        fig.add_scatter(x=[valor], y=[1.45], mode="markers", hoverinfo="skip",
                        marker=dict(symbol="triangle-down", size=13, color=COLOR_AZUL_PPT))
    fig.update_layout(margin=dict(l=4, r=4, t=2, b=2), showlegend=False,
                      xaxis=dict(range=[0, 10], tickvals=[0, 10], showline=False, tickfont=dict(size=10),
                                 fixedrange=True),
                      yaxis=dict(visible=False, range=[-0.1, 1.9], fixedrange=True))
    return fig


def leyenda_clases_inform(fig, presentes=None, col=None):
    """Agrega a la figura la leyenda de las clases del INFORM (de mayor a menor riesgo)."""
    for nombre, _, color in reversed(clases_inform(col)):
        if presentes is None or nombre in presentes:
            fig.add_bar(x=[None], y=[None], name=nombre, marker_color=color, orientation="h")


def grafico_ranking_inform(alc, iso_sel, col):
    """Gráfico 1: los 21 países de mayor a menor, con el color de su clase de riesgo."""
    datos = alc.sort_values(col)
    clases = [clase_inform(v, col) for v in datos[col]]
    sel = (datos.index == iso_sel)
    fig = go.Figure(go.Bar(
        y=datos["NOMBRE"], x=datos[col], orientation="h", showlegend=False,
        marker=dict(color=[c[1] for c in clases], line=contorno(sel)),
        text=[numero(v, 1) for v in datos[col]], textposition="outside", cliponaxis=False,
        textfont=dict(size=10.5, color=COLOR_AZUL_PPT), customdata=[[c[0]] for c in clases],
        hovertemplate="<b>%{y}</b>: %{text} · %{customdata[0]}<extra></extra>"))
    leyenda_clases_inform(fig, {c[0] for c in clases}, col)
    fig.update_layout(bargap=0.2, barmode="overlay", margin=dict(l=4, r=8, t=30, b=4), legend=dict(y=1.02),
                      xaxis=dict(visible=False, range=[0, 10]),
                      yaxis=dict(showgrid=False, showline=True, linecolor=C["borde"], tickvals=list(datos["NOMBRE"]),
                                 ticktext=[f"<b>{n}</b>" if s else n for n, s in zip(datos["NOMBRE"], sel)],
                                 tickfont=dict(size=10.5, color=C["tinta"])))
    return fig


def grafico_mapa_inform(inform, iso_sel, col):
    """Gráfico 2: mapa de la región con el nivel de riesgo (clases del INFORM)."""
    region = inform.loc[[i for i in list(PAISES_INFORM) + list(PAISES_INFORM_MAPA) if i in inform.index]]
    clases = pd.Series([clase_inform(v, col)[0] for v in region[col]], index=region.index)
    fig = go.Figure()
    for nombre, _, color in reversed(clases_inform(col)):
        sub = region[clases == nombre]
        if sub.empty:
            continue
        fig.add_trace(go.Choropleth(
            locations=sub.index, z=[1] * len(sub), locationmode="ISO-3", showscale=False, name=nombre,
            showlegend=True,
            colorscale=[[0, color], [1, color]], marker=dict(line=dict(color="#ffffff", width=0.7)),
            customdata=[[n, numero(v, 1)] for n, v in zip(sub["NOMBRE"], sub[col])],
            hovertemplate="<b>%{customdata[0]}</b>: %{customdata[1]}<extra>" + nombre + "</extra>"))
    if iso_sel in region.index:
        fig.add_trace(go.Choropleth(
            locations=[iso_sel], z=[1], locationmode="ISO-3", showscale=False, showlegend=False, hoverinfo="skip",
            colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]],
            marker=dict(line=dict(color=COLOR_AZUL_PPT, width=2.4))))
    fig.update_geos(projection_type="mercator", resolution=50, showframe=False, showcoastlines=False,
                    showcountries=True, countrycolor="#ffffff", showland=True, landcolor="#e4ebf2",
                    showocean=False, showlakes=False, bgcolor="rgba(0,0,0,0)",
                    lonaxis=dict(range=[-118, -33]), lataxis=dict(range=[-56, 33]))
    fig.update_layout(margin=dict(l=0, r=0, t=0, b=0), dragmode=False,
                      legend=dict(orientation="v", x=0.02, y=0.05, yanchor="bottom", traceorder="normal",
                                  font=dict(size=12, color=C["tinta"]), bgcolor=hex_a_rgba(C["superficie"], 0.85)))
    return aligerar_mapa(fig)


def grafico_grupos_inform(inform, iso_sel, col):
    """Gráfico 3: América Latina frente a economías avanzadas y emergentes (como el Gráfico N.º 11)."""
    grupos, nombres, valores, colores, sel = [], [], [], [], []
    for grupo, paises in GRUPOS_INFORM.items():
        paises = dict(paises)
        if grupo == "América Latina" and iso_sel not in paises and iso_sel in PAISES_INFORM:
            paises[iso_sel] = PAISES_INFORM[iso_sel]
        orden = sorted((iso for iso in paises if iso in inform.index), key=lambda i: inform.loc[i, col])
        for iso in orden:
            grupos.append(grupo)
            nombres.append(paises[iso])
            valores.append(inform.loc[iso, col])
            colores.append(COLORES_GRUPO_INFORM[grupo])
            sel.append(iso == iso_sel)
    fig = go.Figure(go.Bar(
        x=[grupos, nombres], y=valores, marker=dict(color=colores, line=contorno(sel)),
        text=[numero(v, 1) for v in valores], textposition="outside", cliponaxis=False,
        textfont=dict(size=11, color=COLOR_AZUL_PPT), hovertemplate="<b>%{x}</b>: %{text}<extra></extra>"))
    fig.update_layout(bargap=0.3, showlegend=False, margin=dict(l=4, r=4, t=10, b=4),
                      xaxis=dict(tickfont=dict(size=10.5, color=C["tinta"]), tickangle=-45),
                      yaxis=dict(range=[0, max(valores) * 1.2], title="Puntaje de 0 a 10"))
    return fig


def grafico_componentes_inform(inform, iso_sel):
    """Gráfico 4: qué hay dentro de cada componente del INFORM Risk en el país.
    Los tres componentes van en el mismo sentido: a mayor puntaje, mayor riesgo."""
    fila = inform.loc[iso_sel]
    columnas = [c for c in SUBCOMPONENTES_INFORM if c in inform.columns]
    grupos = [SUBCOMPONENTES_INFORM[c][0] for c in columnas]
    nombres = [SUBCOMPONENTES_INFORM[c][1] for c in columnas]
    colores = {texto: color for texto, color in DIMENSIONES_INFORM.values()}
    valores = [fila[c] for c in columnas]
    fig = go.Figure()
    fig.add_bar(y=[grupos, nombres], x=valores, orientation="h", name=fila["NOMBRE"], showlegend=False,
                marker_color=[colores[g] for g in grupos], text=[numero(v, 1) for v in valores],
                textposition="outside", cliponaxis=False, textfont=dict(size=11, color=COLOR_AZUL_PPT),
                hovertemplate="<b>%{y}</b>: %{x:.1f}<extra></extra>")
    fig.update_layout(bargap=0.3, margin=dict(l=4, r=8, t=10, b=4), showlegend=False,
                      xaxis=dict(range=[0, 10.8], showgrid=True, gridcolor=C["rejilla"], showline=False,
                                 title="Puntaje de 0 a 10"),
                      yaxis=dict(autorange="reversed", tickfont=dict(size=11, color=C["tinta"])))
    return fig


# ---- 4.4 América Latina ------------------------------------------------------------------
def clases_latam(tabla, ind):
    return clases_cuartil(tabla[ind], METODO_CUARTIL_LATAM[ind])[0]


def grafico_ranking_latam(tabla, pais_sel, ind):
    """Gráfico 1: ranking de países en colores de cuartil."""
    datos = tabla.assign(q=clases_latam(tabla, ind)).sort_values(ind)
    sel = datos.index == pais_sel
    fig = go.Figure(go.Bar(
        y=datos.index, x=datos[ind], orientation="h",
        marker=dict(color=[COLORES_CUARTIL[q] for q in datos["q"]], line=contorno(sel)),
        text=[valor_latam(v, ind) for v in datos[ind]], textposition="outside", cliponaxis=False,
        textfont=dict(size=10.5, color=COLOR_AZUL_PPT),
        hovertemplate="<b>%{y}</b>: %{text}<extra></extra>"))
    fig.update_layout(margin=dict(l=4, r=8, t=4, b=4), bargap=0.22, showlegend=False,
                      xaxis=dict(visible=False, range=[0, max(datos[ind].max(), 1e-9) * 1.16]),
                      yaxis=dict(tickvals=list(datos.index),
                                 ticktext=[f"<b>{p}</b>" if p == pais_sel else p for p in datos.index],
                                 tickfont=dict(size=10.5, color=C["tinta"]), showline=True, linecolor=C["borde"]))
    return fig


def grafico_mapa_latam(tabla, pais_sel, ind):
    """Gráfico 2: mapa de América Latina (mismos colores que el ranking)."""
    datos = tabla.assign(q=clases_latam(tabla, ind))
    textos = textos_clases(datos[ind], datos["q"], lambda v: valor_latam(v, ind))
    fig = go.Figure()
    for q in sorted(COLORES_CUARTIL, reverse=True):
        sub = datos[datos["q"] == q]
        color = COLORES_CUARTIL[q]
        fig.add_trace(go.Choropleth(
            locations=sub["iso3"], z=[q] * len(sub), locationmode="ISO-3", showscale=False,
            colorscale=[[0, color], [1, color]], name=textos[q],
            showlegend=True, marker=dict(line=dict(color="#ffffff", width=0.7)),
            customdata=[[p, valor_latam(v, ind)] for p, v in zip(sub.index, sub[ind])],
            hovertemplate="<b>%{customdata[0]}</b>: %{customdata[1]}<extra></extra>"))
    if pais_sel in datos.index:
        fig.add_trace(go.Choropleth(
            locations=[datos.loc[pais_sel, "iso3"]], z=[1], locationmode="ISO-3", showscale=False,
            colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]], showlegend=False, hoverinfo="skip",
            marker=dict(line=dict(color=COLOR_AZUL_PPT, width=2.4))))
    fig.update_geos(projection_type="mercator", resolution=50, showframe=False, showcoastlines=False,
                    showcountries=True, countrycolor="#ffffff", showland=True, landcolor="#e4ebf2",
                    showocean=False, showlakes=False, bgcolor="rgba(0,0,0,0)",
                    lonaxis=dict(range=[-118, -33]), lataxis=dict(range=[-56, 33]))
    fig.update_layout(margin=dict(l=0, r=0, t=0, b=0), dragmode=False,
                      legend=dict(orientation="v", x=0.02, y=0.05, yanchor="bottom",
                                  font=dict(size=12, color=C["tinta"]),
                                  bgcolor=hex_a_rgba(C["superficie"], 0.85)))
    return aligerar_mapa(fig)


def grafico_periodos_latam(latam, pais_sel):
    e = latam["eventos"]
    antes = e[e["anio"] <= CORTE_PERIODOS].groupby("pais").size()
    despues = e[e["anio"] > CORTE_PERIODOS].groupby("pais").size()
    tabla = pd.DataFrame({"antes": antes, "despues": despues}).fillna(0)
    tabla = tabla.loc[tabla.sum(axis=1).sort_values(ascending=False).index]   # mismo orden que el Gráfico 1
    etiquetados = set(tabla.index[:5]) | {pais_sel}   # cifras solo en los 5 primeros y el país elegido
    a0, a1 = int(e["anio"].min()), int(e["anio"].max())
    fig = go.Figure()
    for col, nombre, color in [("antes", f"{a0}-{CORTE_PERIODOS}", COLOR_PERIODO_1),
                               ("despues", f"{CORTE_PERIODOS + 1}-{a1}", COLOR_PERIODO_2)]:
        fig.add_bar(x=tabla.index, y=tabla[col], name=nombre,
                    marker=dict(color=color, line=dict(color=[COLOR_AZUL_PPT if p == pais_sel else color
                                                              for p in tabla.index],
                                                       width=[2.5 if p == pais_sel else 0 for p in tabla.index])),
                    text=[numero(v, 0) if p in etiquetados else "" for p, v in tabla[col].items()],
                    textposition="outside", cliponaxis=False, textangle=0, constraintext="none",
                    textfont=dict(size=10, color=C["tinta_2"]),
                    hovertemplate="<b>%{x}</b> " + nombre + ": %{y}<extra></extra>")
    fig.update_layout(barmode="group", bargap=0.25, bargroupgap=0.05, margin=dict(l=4, r=4, t=36, b=4),
                      legend=dict(y=1.04),
                      xaxis=dict(tickangle=-45, tickvals=list(tabla.index),
                                 ticktext=[f"<b>{p}</b>" if p == pais_sel else p for p in tabla.index],
                                 tickfont=dict(size=10.5, color=C["tinta"])),
                      yaxis=dict(title="N.º de desastres", range=[0, tabla.values.max() * 1.15]))
    return fig


def anual_latam(latam, a0, a1):
    """Número de desastres y costo (miles de millones de US$) de cada año en la región."""
    e = eventos_periodo(latam, a0, min(a1, ULTIMO_ANIO_COSTO))
    anual = e.groupby("anio").agg(n=("id", "size"), costo=("dano_miles_usd", "sum"))
    anual["costo"] = anual["costo"] / 1e6
    return anual


def nota_correlacion_latam(latam, a0, a1):
    """Nota del Gráfico 3 (costo): la correlación va aquí y no dentro del gráfico."""
    anual = anual_latam(latam, a0, a1)
    if len(anual) < 3:
        return ""
    r = np.corrcoef(anual["n"], anual["costo"])[0, 1]
    return [html.Strong("Nota: "), f"correlación entre el número de desastres y el costo anual: {numero(r, 2)}. "
            "La línea punteada es la tendencia.", html.Br()]


def grafico_dispersion_latam(latam, a0, a1):
    anual = anual_latam(latam, a0, a1)
    if len(anual) < 3:
        return figura_vacia("Elige un periodo más largo para ver la relación.")
    fig = go.Figure()
    fig.add_scatter(x=anual["n"], y=anual["costo"], mode="markers", showlegend=False,
                    marker=dict(size=11, color=COLOR_DISPERSION, opacity=0.9, line=dict(color="#ffffff", width=1)),
                    customdata=[[a, numero(c, 1)] for a, c in zip(anual.index, anual["costo"])],
                    hovertemplate="<b>%{customdata[0]}</b><br>%{x} desastres<br>"
                                  "US$ %{customdata[1]} mil millones<extra></extra>")
    pendiente, intercepto = np.polyfit(anual["n"], anual["costo"], 1)
    xs = np.array([anual["n"].min(), anual["n"].max()])
    fig.add_scatter(x=xs, y=intercepto + pendiente * xs, mode="lines", hoverinfo="skip", showlegend=False,
                    line=dict(color=COLOR_TENDENCIA, width=2, dash="dash"))
    for anio in anual["costo"].nlargest(3).index:
        fig.add_annotation(x=anual.loc[anio, "n"], y=anual.loc[anio, "costo"], text=str(anio), showarrow=False,
                           yshift=14, font=dict(size=11, color=C["tinta"]))
    fig.update_layout(margin=dict(l=4, r=4, t=8, b=4), hovermode="closest",
                      xaxis=dict(title="N.º de desastres anuales", showgrid=True, gridcolor=C["rejilla"]),
                      yaxis=dict(title="Costo anual (miles de millones de US$)", rangemode="tozero"))
    return fig


def grafico_tipos_zona(latam, a0, a1, zona, pais_sel, medida):
    e = eventos_periodo(latam, a0, a1)
    e = e[e["zona"] == zona]
    if medida == "eventos":
        tabla = e.pivot_table(index="pais", columns="subgrupo", values="id", aggfunc="count", fill_value=0)
    else:
        tabla = e.pivot_table(index="pais", columns="subgrupo", values="dano_miles_usd", aggfunc="sum", fill_value=0)
    paises = sorted(latam["eventos"].loc[latam["eventos"]["zona"] == zona, "pais"].unique())
    tabla = tabla.reindex(index=paises, columns=list(COLORES_SUBGRUPO), fill_value=0)
    total = tabla.sum(axis=1).replace(0, np.nan)
    partes = tabla.div(total, axis=0) * 100
    fig = go.Figure()
    for sub, color in COLORES_SUBGRUPO.items():
        oscuro = sub in ("Biológico", "Climatológico")
        fig.add_bar(x=partes.index, y=partes[sub], name=sub, marker=dict(color=color, line=dict(color="#ffffff", width=0.6)),
                    text=[f"{numero(v, 1)}%" if v >= 4 else "" for v in partes[sub].fillna(0)], textposition="inside",
                    insidetextanchor="middle", textangle=0,
                    textfont=dict(size=9.5, color="#ffffff" if oscuro else C["tinta"]),
                    hovertemplate="<b>%{x}</b> · " + sub + ": %{y:.1f} %<extra></extra>")
    fig.update_layout(barmode="stack", bargap=0.28, margin=dict(l=4, r=4, t=8, b=4),
                      legend=dict(orientation="h", y=-0.12, yanchor="top", x=0.5, xanchor="center",
                                  traceorder="normal", font=dict(size=12)),
                      xaxis=dict(tickangle=-35 if len(paises) > 8 else 0, tickvals=list(partes.index),
                                 ticktext=[f"<b>{p}</b>" if p == pais_sel else p for p in partes.index],
                                 tickfont=dict(size=10.5, color=C["tinta"])),
                      yaxis=dict(range=[0, 100], ticksuffix=" %"))
    return fig


def grafico_tipos_pais(latam, pais, a0, a1, medida):
    e = eventos_periodo(latam, a0, a1)
    e = e[e["pais"] == pais]
    pares = latam["eventos"][["subgrupo", "tipo"]].drop_duplicates()
    if medida == "eventos":
        valores = e.groupby("tipo").size()
    else:
        pbi = latam["pbi"].loc[pais, "pbi_millones_usd"] * 1000
        valores = e.groupby("tipo")["dano_miles_usd"].sum() / pbi * 100
    pares = pares.assign(valor=pares["tipo"].map(valores).fillna(0).astype(float))
    pares["orden"] = pares["subgrupo"].map({s: i for i, s in enumerate(ORDEN_SUBGRUPOS_PAIS)})
    pares = pares.sort_values(["orden", "valor"], ascending=[True, False])
    pares["nombre"] = pares["tipo"].map(nombre_corto)
    fig = go.Figure()
    for sub in ORDEN_SUBGRUPOS_PAIS:
        d = pares[pares["subgrupo"] == sub]
        textos = [numero(v, 0) for v in d["valor"]] if medida == "eventos" else [porcentaje_corto(v) for v in d["valor"]]
        fig.add_bar(y=d["nombre"], x=d["valor"], orientation="h", name=sub, marker_color=COLORES_TIPO[sub],
                    text=textos, textposition="outside", cliponaxis=False,
                    textfont=dict(size=11, color=COLOR_AZUL_PPT), customdata=textos,
                    hovertemplate="<b>%{y}</b> (" + sub + "): %{customdata}<extra></extra>")
    tope = pares["valor"].max() or 1
    fig.update_layout(margin=dict(l=4, r=4, t=4, b=4), bargap=0.3, barmode="overlay",
                      legend=dict(orientation="h", y=-0.04, yanchor="top", x=0.5, xanchor="center",
                                  traceorder="normal", font=dict(size=12)),
                      xaxis=dict(visible=False, range=[0, tope * 1.15]),
                      yaxis=dict(categoryorder="array", categoryarray=list(pares["nombre"]), autorange="reversed",
                                 tickfont=dict(size=11.5, color=C["tinta"]), showline=True, linecolor=C["borde"],
                                 showgrid=False))
    return fig


def grafico_anual_pais(latam, pais, a0, a1, medida):
    """Número: barras por tipo. Costo: miles de millones de US$ con los años más costosos."""
    costo = medida != "eventos"
    if costo:
        a1 = min(a1, ULTIMO_ANIO_COSTO)
        if a0 > a1:
            return figura_vacia(f"EM-DAT aún no tiene costos de {a0}.")
    e = eventos_periodo(latam, a0, a1)
    e = e[e["pais"] == pais]
    if costo:
        tabla = e.pivot_table(index="anio", columns="subgrupo", values="dano_miles_usd", aggfunc="sum") / 1e6
    else:
        tabla = e.pivot_table(index="anio", columns="subgrupo", values="id", aggfunc="count")
    tabla = tabla.reindex(index=range(a0, a1 + 1), columns=ORDEN_SUBGRUPOS_PAIS).fillna(0)
    fig = go.Figure()
    formato = ":,.2f" if costo else ":,.0f"
    for sub in ORDEN_SUBGRUPOS_PAIS:
        fig.add_bar(x=tabla.index, y=tabla[sub], name=sub, marker=dict(color=COLORES_TIPO[sub], line=dict(width=0)),
                    hovertemplate=sub + f": %{{y{formato}}}" + (" mil millones de US$" if costo else "") + "<extra></extra>")
    total = tabla.sum(axis=1)
    if costo:  # los 3 años más costosos, con el desastre que más costó
        for anio in total[total > 0].nlargest(3).index:
            fila = e[e["anio"] == anio].nlargest(1, "dano_miles_usd").iloc[0]
            fig.add_annotation(x=anio, y=total[anio], yshift=12, showarrow=False,
                               text=f"<b>{anio}</b> · {nombre_corto(fila['tipo'])}",
                               font=dict(size=10.5, color=COLOR_AZUL_PPT), bgcolor=hex_a_rgba(C["superficie"], 0.85))
        titulo_y = "Miles de millones de US$"
    else:
        titulo_y = "N.º de desastres"
    fig.update_layout(barmode="stack", bargap=0.18, hovermode="x unified", margin=dict(l=4, r=4, t=36, b=4),
                      legend=dict(y=1.04, traceorder="normal"),
                      xaxis=dict(dtick=5 if a1 - a0 > 20 else (2 if a1 - a0 > 10 else 1), tickfont=dict(size=10.5)),
                      yaxis=dict(title=titulo_y, rangemode="tozero"))
    if costo:
        fig.update_yaxes(range=[0, max(total.max(), 1) * 1.15])
    return fig




# ---- 4.5 Estimación de costos (simulador) ----------------------------------------------------
def eje_soles(titulo="Millones de S/"):
    return dict(title=titulo, rangemode="tozero", tickformat=",.0f")


def grafico_costo_mes(costos, res, icen):
    """Gráfico 1: costo esperado por mes (temporada normal + efecto del FEN) y el ICEN de cada mes."""
    meses = res["horizonte"]
    etiquetas = [mes_corto(p) for p in meses]
    pm_ = res["por_mes"].loc[meses]
    fen = pm_["esperado"] - pm_["normal"]
    fig = go.Figure()
    fig.add_bar(x=etiquetas, y=pm_["normal"], name="Temporada normal", marker_color=COLOR_NORMAL,
                hovertemplate="%{x} · normal: S/ %{y:,.0f} M<extra></extra>")
    fig.add_bar(x=etiquetas, y=fen, name="Efecto del FEN", marker_color=COLOR_FEN,
                hovertemplate="%{x} · efecto del FEN: S/ %{y:,.0f} M<extra></extra>")
    fig.add_scatter(x=etiquetas, y=pm_["esperado"], mode="text", text=[f"S/ {numero(v, 0)}" for v in pm_["esperado"]],
                    textposition="top center", textfont=dict(size=11, color=COLOR_AZUL_PPT), showlegend=False,
                    hoverinfo="skip", cliponaxis=False)
    fig.add_scatter(x=etiquetas, y=[icen[p] for p in meses], name="ICEN usado (°C)", yaxis="y2",
                    mode="lines+markers+text", text=[numero(icen[p], 1) for p in meses], textposition="top center",
                    line=dict(color=COLOR_AZUL_PPT, width=2.4), marker=dict(size=8, color=COLOR_AZUL_PPT),
                    textfont=dict(size=11, color=COLOR_AZUL_PPT), hovertemplate="%{x} · ICEN: %{y:.1f} °C<extra></extra>")
    fig.add_scatter(x=etiquetas, y=[costos["maximos"][p] for p in meses], name="Máximo observado (°C)", yaxis="y2",
                    mode="markers", marker=dict(symbol="line-ew", size=26, line=dict(color=C["tinta_3"], width=2.5)),
                    hovertemplate="%{x} · máximo observado: %{y:.2f} °C<extra></extra>")
    tope_y = max(pm_["esperado"].max(), 1) * 1.25
    fig.update_layout(barmode="relative", bargap=0.35 if len(meses) < 10 else 0.2, hovermode="x unified",
                      margin=dict(l=4, r=4, t=36, b=4), legend=dict(y=1.04, traceorder="normal"),
                      xaxis=dict(type="category", tickangle=-45 if len(meses) > 9 else 0),
                      yaxis=dict(eje_soles(), range=[min(0, fen.min() * 1.2), tope_y]),
                      yaxis2=dict(overlaying="y", side="right", range=[ICEN_MIN, ICEN_MAX + 1], showgrid=False, dtick=1,
                                  ticksuffix=" °C", tickfont=dict(color=COLOR_AZUL_PPT, size=11), zeroline=False))
    return fig


def grafico_curva_icen(costos, sector, periodo, icen_mes, tope):
    """Gráfico 2: curva del costo del mes según el ICEN, con su banda de incertidumbre (P10-P90)."""
    m = costos["modelos"][sector]
    filas = m["periodo"] == periodo
    sub = dict(m, eta=m["eta"][filas], lluvioso=m["lluvioso"][filas], zona_de=m["zona_de"][filas])
    xs = np.round(np.arange(ICEN_MIN, ICEN_MAX + 0.001, 0.1), 2)
    media, bajo, alto = [], [], []
    for x in xs:
        X = matriz_clima(sub, np.full(filas.sum(), x), costos["forma"])
        media.append(np.exp(np.clip(sub["eta"] + X @ sub["beta"], -50, 50)).sum())
        k = np.exp(np.clip(sub["eta"][None, :] + sub["sorteos"] @ X.T, -50, 50)).sum(axis=1)
        bajo.append(np.percentile(k, 10))
        alto.append(np.percentile(k, 90))
    maximo = costos["maximos"][periodo]
    usado = min(icen_mes, maximo) if tope else icen_mes
    X = matriz_clima(sub, np.full(filas.sum(), usado), costos["forma"])
    valor = np.exp(np.clip(sub["eta"] + X @ sub["beta"], -50, 50)).sum()
    fig = go.Figure()
    fig.add_vrect(x0=maximo, x1=ICEN_MAX, fillcolor=hex_a_rgba(COLOR_FEN, 0.07), line_width=0, layer="below")
    fig.add_annotation(x=(maximo + ICEN_MAX) / 2, y=1, yref="paper", yanchor="top", showarrow=False,
                       text="Fuera de lo observado<br>(el modelo extrapola)", font=dict(size=11, color=COLOR_FEN))
    fig.add_vline(x=maximo, line=dict(color=C["tinta_3"], width=1.5, dash="dash"))
    fig.add_annotation(x=maximo, y=1, yref="paper", yanchor="top", xanchor="right", showarrow=False, align="right",
                       text=f"Máximo observado<br>{numero(maximo, 2)} °C ", font=dict(size=10.5, color=C["tinta_3"]))
    fig.add_scatter(x=xs, y=alto, mode="lines", line=dict(width=0), hoverinfo="skip", showlegend=False)
    fig.add_scatter(x=xs, y=bajo, mode="lines", line=dict(width=0), fill="tonexty", name="Rango probable (P10-P90)",
                    fillcolor=hex_a_rgba(C["pacifico_medio"], 0.18), hoverinfo="skip")
    fig.add_scatter(x=xs, y=media, mode="lines", name="Costo esperado", line=dict(color=COLOR_AZUL_PPT, width=3),
                    hovertemplate="ICEN %{x:.1f} °C → S/ %{y:,.0f} M<extra></extra>")
    fig.add_scatter(x=[usado], y=[valor], mode="markers", showlegend=False, hoverinfo="skip",
                    marker=dict(size=15, color=COLOR_FEN, line=dict(color="white", width=2.5)))
    fig.add_annotation(x=usado, y=valor, ax=-70, ay=-42, showarrow=True, arrowhead=0, arrowcolor=COLOR_FEN,
                       text=f"<b>ICEN {numero(usado, 1)} °C → {monto(valor)}</b>", bgcolor=COLOR_FEN,
                       font=dict(size=12, color="white"), borderpad=5)
    zona_vista = xs <= max(usado, maximo) + 0.6   # escala que deja ver el punto elegido
    tope_y = max(np.array(media)[zona_vista].max() * 1.8, valor * 1.3, 1)
    fig.update_layout(hovermode="x unified", margin=dict(l=4, r=4, t=36, b=4), legend=dict(y=1.04),
                      xaxis=dict(title="ICEN del mes (°C)", range=[ICEN_MIN, ICEN_MAX], dtick=0.5, ticksuffix=" °C",
                                 showgrid=True, gridcolor=C["rejilla"]),
                      yaxis=dict(eje_soles(), range=[0, tope_y]))
    return fig


def grafico_probabilidad(costos, sector, res):
    """Gráfico 3: curva S del costo total de la temporada (probabilidad de quedar por debajo de cada monto)."""
    rng = np.random.default_rng(2026)
    k = res["sorteos_total"]
    if sector == "Total":  # se suma el error típico de una temporada (validación del modelo)
        s = costos["sigma"]
        k = (k[:, None] * np.exp(rng.normal(-s ** 2 / 2, s, size=(len(k), 20)))).ravel()
    v = np.sort(k)
    prob = np.arange(1, len(v) + 1) / len(v) * 100
    fig = go.Figure()
    fig.add_scatter(x=v, y=prob, mode="lines", line=dict(color=COLOR_AZUL_PPT, width=3), name="Costo total",
                    showlegend=False, hovertemplate="S/ %{x:,.0f} M o menos: %{y:.0f} %<extra></extra>")
    for p, texto in [(10, "1 de cada 10"), (50, "La mitad"), (90, "9 de cada 10")]:
        x = np.percentile(v, p)
        fig.add_scatter(x=[x], y=[p], mode="markers", showlegend=False, hoverinfo="skip",
                        marker=dict(size=11, color=COLOR_FEN, line=dict(color="white", width=2)))
        derecha = p == 90   # la última etiqueta va a la izquierda del punto para no salirse
        fig.add_annotation(x=x, y=p, text=f"<b>{texto}</b>: menos de {monto(x)}", xanchor="right" if derecha else "left",
                           showarrow=False, xshift=-10 if derecha else 10, font=dict(size=11.5, color=COLOR_AZUL_PPT),
                           bgcolor=hex_a_rgba(C["superficie"], 0.85))
    fig.add_vline(x=res["normal"], line=dict(color=C["tinta_3"], width=1.5, dash="dash"))
    fig.add_annotation(x=res["normal"], y=103, xanchor="left", yanchor="bottom", showarrow=False, xshift=4,
                       text=f"Temporada normal: {monto(res['normal'])}", font=dict(size=10.5, color=C["tinta_3"]))
    fig.update_layout(margin=dict(l=4, r=4, t=30, b=4), hovermode="closest",
                      xaxis=dict(title="Costo total de la temporada (millones de S/)", tickformat=",.0f",
                                 range=[0, np.percentile(v, 97)], showgrid=True, gridcolor=C["rejilla"]),
                      yaxis=dict(title="Probabilidad de que cueste menos (%)", range=[0, 112], ticksuffix=" %",
                                 tickvals=[0, 20, 40, 60, 80, 100]))
    return fig


def grafico_departamentos(res):
    """Gráfico 4: departamentos con mayor costo esperado (temporada normal + efecto del FEN)."""
    d = res["por_dpto"].sort_values("esperado", ascending=False).head(TOP_DEPARTAMENTOS).iloc[::-1]
    nombres = [nombre_visible(str(x).upper()) for x in d.index]
    fen = d["esperado"] - d["normal"]
    fig = go.Figure()
    fig.add_bar(y=nombres, x=d["normal"], orientation="h", name="Temporada normal", marker_color=COLOR_NORMAL,
                hovertemplate="%{y} · normal: S/ %{x:,.0f} M<extra></extra>")
    fig.add_bar(y=nombres, x=fen, orientation="h", name="Efecto del FEN", marker_color=COLOR_FEN,
                hovertemplate="%{y} · efecto del FEN: S/ %{x:,.0f} M<extra></extra>")
    fig.add_scatter(y=nombres, x=d["esperado"], mode="text", text=[f"  S/ {numero(v, 0)}" for v in d["esperado"]],
                    textposition="middle right", textfont=dict(size=11, color=COLOR_AZUL_PPT), showlegend=False,
                    hoverinfo="skip", cliponaxis=False)
    fig.update_layout(barmode="relative", bargap=0.25, margin=dict(l=4, r=8, t=36, b=4), legend=dict(y=1.04),
                      xaxis=dict(visible=False, range=[0, d["esperado"].max() * 1.2]),
                      yaxis=dict(tickfont=dict(size=11.5, color=C["tinta"])))
    return fig


def grafico_temporadas(costos, sector, res):
    """Gráfico 5: costo de cada temporada pasada (oct-set) en los mismos meses del año y el escenario simulado."""
    meses_anio = sorted({int(p[5:7]) for p in res["horizonte"]})
    h = costos["historico"]
    t = (h[h["mes"].isin(meses_anio)].groupby("temporada").agg(costo=(sector, "sum"), icen_max=("icen_max", "first"))
         .reset_index().sort_values("temporada"))
    x = [temporada_texto(a) for a in t["temporada"]] + ["Escenario<br>simulado"]
    y = list(t["costo"]) + [res["total"]]
    colores = [COLOR_TEMPORADA_NINO if n >= 1 else COLOR_NORMAL for n in t["icen_max"]] + [COLOR_FEN]
    umbral = sorted(y)[-4] if len(y) >= 4 else 0
    fig = go.Figure(go.Bar(x=x, y=y, marker_color=colores, showlegend=False,
                           text=[numero(v, 0) if (i == len(y) - 1 or v >= umbral) else "" for i, v in enumerate(y)],
                           textposition="outside", cliponaxis=False, textfont=dict(size=11, color=COLOR_AZUL_PPT),
                           hovertemplate="%{x}: S/ %{y:,.0f} M<extra></extra>"))
    for nombre, color in [("Temporada pasada", COLOR_NORMAL), ("Temporada con El Niño (ICEN máx. ≥ 1 °C)",
                                                                COLOR_TEMPORADA_NINO), ("Escenario simulado", COLOR_FEN)]:
        fig.add_bar(x=[None], y=[None], name=nombre, marker_color=color)
    fig.update_layout(bargap=0.25, margin=dict(l=4, r=4, t=36, b=4), legend=dict(y=1.06),
                      xaxis=dict(type="category", tickangle=-45, tickfont=dict(size=10.5)),
                      yaxis=dict(eje_soles(), range=[0, max(y) * 1.15]))
    return fig


# ---- 4.6 Pronóstico climático ------------------------------------------------------------------------
def texto_en_lineas(texto, ancho=58):
    """Corta un texto largo en líneas (para el recuadro que aparece al pasar el cursor)."""
    lineas, linea = [], ""
    for palabra in str(texto).split():
        if linea and len(linea) + len(palabra) + 1 > ancho:
            lineas.append(linea)
            linea = palabra
        else:
            linea = f"{linea} {palabra}".strip()
    return "<br>".join(lineas + [linea])


def texto_sobre(color):
    """Blanco sobre colores oscuros y azul oscuro sobre colores claros."""
    r, g, b = (int(color.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
    return "#ffffff" if (0.299 * r + 0.587 * g + 0.114 * b) < 150 else C["tinta"]


def lugar_texto(fila, con_dpto=True):
    partes = [fila["provincia"]] if fila["provincia"] else []
    if con_dpto:
        partes.append(nombre_visible(fila["dpto"]))
    return ", ".join(partes)


def grafico_mapa_pronostico(pron, dia, modo, dpto, geo_dptos):
    """Gráfico 1: cada provincia con el color de su localidad más extrema (en gris, lo normal; en blanco,
    blanco y las provincias sin localidad con pronóstico, en gris)."""
    cfg = MODOS_PRONOSTICO[modo]
    col, clases = f"c_{modo}", cfg["clases"]
    d = pronostico_del(pron, dia, dpto)
    rasgos = pron["geo_prov"]["features"]
    if dpto != NACIONAL:
        rasgos = [f for f in rasgos if f["properties"]["NOMBDEP"] == dpto]
    geo = {"type": "FeatureCollection", "features": rasgos}
    con_mapa = d.dropna(subset=["idprov"])
    por_prov = con_mapa.groupby("idprov").agg(
        clase=(col, mas_intensa if cfg["extremo"] == "intenso" else cfg["extremo"]), n=("localidad", "size"), tmax=("tmax", "max"), tmin=("tmin", "min"),
        distritos=("distrito", lambda s: ", ".join(list(dict.fromkeys(s))[:4]) + (" …" if s.nunique() > 4 else "")))
    fig = go.Figure()
    ids = [f["properties"]["IDPROV"] for f in rasgos]
    sin = [i for i in ids if i not in por_prov.index]
    if sin:
        fig.add_trace(go.Choropleth(
            geojson=geo, featureidkey="properties.IDPROV", locations=sin, z=[1] * len(sin), showscale=False,
            colorscale=[[0, COLOR_SIN_LOCALIDAD], [1, COLOR_SIN_LOCALIDAD]], name="Sin datos",
            showlegend=True, legendrank=2000, marker=dict(line=dict(color="#c3cdd8", width=0.6)),
            customdata=[pron["nombres_prov"].get(i, "") for i in sin],
            hovertemplate="<b>%{customdata}</b><br>Sin datos del SENAMHI<extra></extra>"))
    orden = list(enumerate(clases))
    orden = orden[::-1]   # en la leyenda, de la clase más alta a la más baja
    for k, (nombre, color, _) in orden:
        sub = por_prov[por_prov["clase"] == k]
        if sub.empty:
            continue
        fig.add_trace(go.Choropleth(
            geojson=geo, featureidkey="properties.IDPROV", locations=list(sub.index), z=[1] * len(sub),
            showscale=False, colorscale=[[0, color], [1, color]], name=nombre, showlegend=True,
            marker=dict(line=dict(color="#ffffff", width=0.6)),
            customdata=[[pron["nombres_prov"].get(i, ""), int(r["n"]), int(r["tmax"]), int(r["tmin"]), r["distritos"]]
                        for i, r in sub.iterrows()],
            hovertemplate=("<b>%{customdata[0]}</b> · " + nombre +
                           "<br>Distritos: %{customdata[4]}<br>Máx. %{customdata[2]} °C · mín. %{customdata[3]} °C"
                           "<extra></extra>")))
    deps = [f["properties"]["NOMBDEP"] for f in geo_dptos["features"]
            if dpto == NACIONAL or f["properties"]["NOMBDEP"] == dpto]
    fig.add_trace(go.Choropleth(   # bordes de los departamentos
        geojson=geo_dptos, featureidkey=CLAVE_GEOJSON, locations=deps, z=[1] * len(deps), showscale=False,
        colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]], showlegend=False, hoverinfo="skip",
        marker=dict(line=dict(color="#4f6377", width=1.1))))
    fig.update_geos(fitbounds="locations", visible=False, bgcolor="rgba(0,0,0,0)", projection_type="mercator")
    fig.update_layout(margin=dict(l=0, r=0, t=0, b=0), dragmode=False,
                      legend=dict(orientation="v", x=0.01, y=0.02, yanchor="bottom", traceorder="normal",
                                  font=dict(size=12, color=C["tinta"]), bgcolor="rgba(237,243,249,0.95)",
                                  bordercolor=C["borde"], borderwidth=1))
    return aligerar_mapa(fig)


def grafico_barras_pronostico(pron, dia, modo, dpto):
    """Gráfico 3: una barra por departamento (o por provincia del departamento elegido)."""
    cfg = MODOS_PRONOSTICO[modo]
    clases, col = cfg["clases"], f"c_{modo}"
    d = pronostico_del(pron, dia, dpto)
    if d.empty:
        return figura_vacia("Sin información de pronóstico para la selección.")
    nacional = dpto == NACIONAL
    d = d.assign(grupo=d["dpto"].map(nombre_visible) if nacional else d["provincia"].replace("", OTRAS_LOCALIDADES))
    fig = go.Figure()
    pista = "#EDF1F6"   # fondo gris de cada barra
    if True:   # % de localidades de cada lugar en cada clase (lo que no se pinta queda en gris)
        tabla = d.pivot_table(index="grupo", columns=col, values="localidad", aggfunc="count", fill_value=0)
        tabla = tabla.reindex(columns=range(len(clases)), fill_value=0)
        tabla["n"] = tabla.sum(axis=1)
        pintar = {"lluvia": [3, 2, 1], "temperatura": [4, 3, 1, 0]}[modo]
        tabla["si"] = tabla[pintar].sum(axis=1)
        tabla = tabla.sort_values(["si", "n"], ascending=[False, True])
        tabla = tabla.assign(pct=tabla["si"] / tabla["n"] * 100)
        for k in pintar:
            nombre, color, _ = clases[k]
            fig.add_bar(y=tabla.index, x=tabla[k] / tabla["n"] * 100, orientation="h", name=nombre,
                        marker=dict(color=color, line=dict(width=0)), customdata=tabla[k],
                        hovertemplate="<b>%{y}</b> · " + nombre + ": %{customdata} localidades<extra></extra>")
        fig.add_bar(y=tabla.index, x=100 - tabla["pct"], orientation="h", showlegend=False, hoverinfo="skip",
                    marker=dict(color=pista, line=dict(width=0)))
        fig.add_scatter(y=tabla.index, x=[101] * len(tabla), mode="text", showlegend=False, hoverinfo="skip",
                        text=[f"<b>{int(s)}</b> de {int(n)}" for s, n in zip(tabla["si"], tabla["n"])],
                        textposition="middle right", textfont=dict(size=11.5, color=COLOR_AZUL_PPT), cliponaxis=False)
        tope = 122
    fig.update_layout(
        barmode="stack", bargap=0.34, margin=dict(l=4, r=12, t=34, b=4), hovermode="closest",
        legend=dict(orientation="h", x=0, y=1.02, yanchor="bottom", traceorder="normal", font=dict(size=11.5)),
        yaxis=dict(autorange="reversed", tickfont=dict(size=12, color=C["tinta"]), showgrid=False, ticks=""),
        xaxis=dict(visible=False, range=[0, tope]))
    return fig


def grafico_dias_pronostico(pron, dia, modo, dpto):
    """Gráfico 2: los días del pronóstico, con el número de localidades de cada clase (resalta el día elegido)."""
    cfg = MODOS_PRONOSTICO[modo]
    clases, col = cfg["clases"], f"c_{modo}"
    d = pron["datos"] if dpto == NACIONAL else pron["datos"][pron["datos"]["dpto"] == dpto]
    tabla = d.pivot_table(index="fecha", columns=col, values="localidad", aggfunc="count", fill_value=0)
    tabla = tabla.reindex(index=pron["fechas"], columns=range(len(clases)), fill_value=0)
    etiquetas = [dia_corto(f) for f in tabla.index]
    elegido = etiquetas[list(tabla.index).index(pd.Timestamp(dia))] if pd.Timestamp(dia) in tabla.index else None
    visibles = [k for k in range(len(clases)) if k != cfg["neutra"]]
    orden = visibles   # de abajo hacia arriba
    fig = go.Figure()
    alto = max(tabla[visibles].sum(axis=1).max(), 1)
    for k in orden:
        nombre, color, _ = clases[k]
        fig.add_bar(x=etiquetas, y=tabla[k], name=nombre,
                    marker=dict(color=color, line=dict(color="#ffffff", width=1)),
                    text=[int(v) if v >= alto * 0.07 else "" for v in tabla[k]], textposition="inside",
                    insidetextanchor="middle", textfont=dict(size=12, color=texto_sobre(color)),
                    hovertemplate="%{x} · " + nombre + ": %{y} localidades<extra></extra>")
    totales = tabla[visibles].sum(axis=1)
    nombre_total = {"lluvia": "con lluvia", "temperatura": "con temp. alta o baja"}[modo]
    for x, v in zip(etiquetas, totales):
        fig.add_annotation(x=x, y=v, yshift=14, showarrow=False, text=f"<b>{int(v)}</b> {nombre_total}",
                           font=dict(size=12, color=COLOR_AZUL_PPT))
    if elegido:   # franja azul detrás del día elegido
        i = etiquetas.index(elegido)
        fig.add_shape(type="rect", xref="x", yref="paper", x0=i - 0.5, x1=i + 0.5, y0=0, y1=1, layer="below",
                      fillcolor=C["azul_suave"], line=dict(width=0))
    fig.update_layout(barmode="stack", bargap=0.42, margin=dict(l=4, r=4, t=40, b=4),
                      legend=dict(orientation="h", x=0, y=1.03, yanchor="bottom", font=dict(size=11.5),
                                  traceorder="reversed"),
                      xaxis=dict(type="category", tickfont=dict(size=12.5, color=C["tinta"]),
                                 tickvals=etiquetas, ticktext=[f"<b>{e}</b>" if e == elegido else e for e in etiquetas]),
                      yaxis=dict(title="N.º de localidades", range=[0, alto * 1.18]))
    return fig



AZUL_DENGUE, ROJO_DENGUE = "#1F5FBF", "#C00000"
POB_DENGUE_TXT = "cada 100 000 habitantes"   # «casos por cada 100 000 habitantes», como en la ayuda memoria
GRISES_DENGUE = ["#7F7F7F", "#ABABAB", "#D3D3D3"]            # años anteriores: del más antiguo al más reciente
ESCALA_DENGUE = [[0, "#FDE3D6"], [0.25, "#FBA98C"], [0.5, "#F2674A"], [0.75, "#C8231E"], [1, "#67000D"]]
CORRER_ETIQUETAS_DENGUE = {"CALLAO": (-1.1, 0), "TUMBES": (0.95, -0.3), "LAMBAYEQUE": (-1.8, 0.05),
                           "CAJAMARCA": (0.45, 0), "ANCASH": (-0.4, 0), "HUANUCO": (0.35, 0), "MOQUEGUA": (-0.25, 0.2),
                           "TACNA": (0.15, -0.2), "HUANCAVELICA": (-0.2, 0.15), "AYACUCHO": (0.05, -0.35),
                           "APURIMAC": (0.25, 0.1)}
SEMANAS_RECIENTES_DENGUE = 8      # «últimas semanas» (tarjeta y azul del gráfico de defunciones), como la infografía


def etiqueta_mapa_dengue(nombre):
    """Nombre completo del departamento en el mapa (sin abreviaturas). Los de dos o más palabras van en dos líneas:
    'Madre de Dios' -> 'Madre<br>de Dios'."""
    return nombre.replace(" ", "<br>", 1) if len(nombre) > 9 and " " in nombre else nombre


def calendario_dengue(anio):
    """Eje X común: cada semana epidemiológica se dibuja en la fecha en que empieza en el año en curso.
    Marcas: el primer domingo de cada mes ('4 ene', '1 feb', ...)."""
    inicios = [inicio_se(anio, w) for w in range(1, 54)]
    marcas = [f for f in inicios if f.day <= 7]
    return inicios, marcas


def eje_calendario(fig, anio):
    inicios, marcas = calendario_dengue(anio)
    fig.update_xaxes(type="date", tickvals=marcas, ticktext=[fecha_corta(f, False) for f in marcas],
                     range=[inicios[0] - pd.Timedelta(days=4), inicios[52] + pd.Timedelta(days=4)],
                     hoverformat="%d/%m", showgrid=False, tickfont=dict(size=11.5, color=C["tinta"]))


def semanas_dengue(den, amb, columna):
    """{año: tabla de semanas (se, valor, inicio y fin reales)} del ámbito, solo semanas con dato."""
    s = den["semanal"]
    s = s[(s["amb"] == amb) & s[columna].notna()].sort_values(["anio", "se"])
    salida = {}
    for a, d in s.groupby("anio"):
        if a == den["anio"]:
            d = d[d["se"] <= den["se"]]
        inicio = [i if not pd.isna(i) else inicio_se(a, w) for i, w in zip(d["inicio"], d["se"])]
        salida[int(a)] = pd.DataFrame({"se": d["se"].values, "valor": d[columna].values, "inicio": inicio,
                                       "fin": [i + pd.Timedelta(days=6) for i in inicio],
                                       "texto": [fecha_corta(i) for i in inicio]})
    return salida


def grafico_casos_semanales_dengue(den, amb):
    """Gráfico 1: casos por semana de los últimos 4 años (el año en curso en azul; las semanas preliminares, con
    línea punteada) y el máximo de cada año marcado en rojo. La semana en curso (incompleta) no se dibuja."""
    anio, se = den["anio"], den["se"]
    se_prel = min(den.get("se_preliminar", se), se)
    datos = semanas_dengue(den, amb, "casos")
    anios = [a for a in range(anio - 3, anio + 1) if a in datos]
    if anio not in anios:
        return figura_vacia("Sin casos semanales para este ámbito.")
    inicios, _ = calendario_dengue(anio)
    eje = lambda semanas: [inicios[min(w, 53) - 1] for w in semanas]
    fig = go.Figure()
    anteriores = [a for a in anios if a != anio]
    for i, a in enumerate(anteriores):
        d = datos[a]
        color = GRISES_DENGUE[max(0, len(GRISES_DENGUE) - len(anteriores) + i)]
        fig.add_scatter(x=eje(d["se"]), y=d["valor"], mode="lines", name=str(a), line=dict(color=color, width=2.2),
                        customdata=d["texto"], hovertemplate="Semana del %{customdata}: %{y:,.0f} casos<extra></extra>")
    d = datos[anio]
    firme, prelim = d[d["se"] < se_prel], d[d["se"] >= se_prel]
    fig.add_scatter(x=eje(firme["se"]), y=firme["valor"], mode="lines", name=str(anio),
                    line=dict(color=AZUL_DENGUE, width=4), customdata=firme["texto"],
                    hovertemplate="Semana del %{customdata}: %{y:,.0f} casos<extra></extra>")
    if not prelim.empty and not firme.empty:
        tramo = pd.concat([firme.tail(1), prelim])
        fig.add_scatter(x=eje(tramo["se"]), y=tramo["valor"], mode="lines", name="Preliminar", hoverinfo="skip",
                        line=dict(color=AZUL_DENGUE, width=2.6, dash="dot"))
        fig.add_scatter(x=eje(prelim["se"]), y=prelim["valor"], mode="markers", showlegend=False,
                        marker=dict(color=ROJO_DENGUE, size=9, line=dict(color="#fff", width=1.5)),
                        customdata=prelim["texto"],
                        hovertemplate="Semana del %{customdata} (preliminar): %{y:,.0f} casos<extra></extra>")
        u = prelim.iloc[-1]
        fig.add_annotation(x=eje([u["se"]])[0], y=u["valor"], text=f"<b>{numero(u['valor'])} casos<br>preliminares<br>"
                           f"al {fecha_corta(u['fin'])}</b>", showarrow=False, xanchor="left", xshift=10,
                           font=dict(size=10.5, color=AZUL_DENGUE), align="left")
    tope = max(float(datos[a]["valor"].max()) for a in anios)
    picos = []   # máximo de cada año (si en el año en curso es la última semana, ya lleva su etiqueta)
    for a in anios:
        d = datos[a]
        if not d.empty:
            m = d.loc[d["valor"].idxmax()]
            if a == anio and not prelim.empty and not firme.empty and m["se"] == prelim["se"].iloc[-1]:
                continue
            picos.append((eje([m["se"]])[0], float(m["valor"]), m["inicio"]))
    puestos = []
    for x, y, inicio in sorted(picos, key=lambda p: -p[1]):
        # si otra etiqueta ya está muy cerca, esta va debajo del punto
        choca = any(abs((x - x2).days) < 42 and abs(y - y2) < tope * 0.16 for x2, y2 in puestos)
        puestos.append((x, y))
        fig.add_scatter(x=[x], y=[y], mode="markers", showlegend=False, hoverinfo="skip",
                        marker=dict(color=ROJO_DENGUE, size=10, line=dict(color="#fff", width=1.5)))
        fig.add_annotation(x=x, y=y, text=f"<b>{fecha_corta(inicio)}<br>{numero(y)} casos</b>", showarrow=False,
                           yshift=-28 if choca else 22, xshift=34 if choca else 0,
                           font=dict(size=10.5, color=ROJO_DENGUE))
    eje_calendario(fig, anio)
    fig.update_layout(margin=dict(l=4, r=8, t=24, b=4), hovermode="x unified",
                      separators=SEPARADOR_DECIMAL + SEPARADOR_MILES,
                      legend=dict(orientation="h", x=0.5, xanchor="center", y=-0.12, yanchor="top",
                                  font=dict(size=12), traceorder="normal"),
                      yaxis=dict(rangemode="tozero", range=[0, tope * 1.18], tickformat=",d"))
    return fig


def grafico_defunciones_semanales_dengue(den, amb):
    """Gráfico 2: defunciones por semana del año en curso (barras; las últimas semanas en azul, con su número)
    y del año anterior (línea punteada)."""
    anio, se = den["anio"], den["se"]
    datos = semanas_dengue(den, amb, "def")
    if anio not in datos:
        return figura_vacia("Sin defunciones semanales para este ámbito.")
    inicios, _ = calendario_dengue(anio)
    eje = lambda semanas: [inicios[min(w, 53) - 1] for w in semanas]
    d = datos[anio]
    reciente = d["se"] > den.get("se_corte", se) - SEMANAS_RECIENTES_DENGUE
    fig = go.Figure()
    fig.add_bar(x=eje(d["se"]), y=d["valor"], name=str(anio), customdata=d["texto"],
                marker=dict(color=[AZUL_DENGUE if r else "#BFBFBF" for r in reciente]),
                text=[f"<b>{numero(v)}</b>" if r else "" for v, r in zip(d["valor"], reciente)],
                textposition="outside", textfont=dict(color=ROJO_DENGUE, size=11.5), cliponaxis=False,
                hovertemplate="Semana del %{customdata}: %{y:,.0f} defunciones<extra></extra>")
    if anio - 1 in datos:
        a = datos[anio - 1]
        fig.add_scatter(x=eje(a["se"]), y=a["valor"], mode="lines", name=str(anio - 1),
                        line=dict(color="#404040", width=1.5, dash="dash"), customdata=a["texto"],
                        hovertemplate="Semana del %{customdata}: %{y:,.0f} defunciones<extra></extra>")
    eje_calendario(fig, anio)
    tope = max(float(d["valor"].max()), float(datos[anio - 1]["valor"].max()) if anio - 1 in datos else 0, 1)
    fig.update_layout(margin=dict(l=4, r=8, t=24, b=4), hovermode="x unified", bargap=0.35,
                      separators=SEPARADOR_DECIMAL + SEPARADOR_MILES,
                      legend=dict(orientation="h", x=0.5, xanchor="center", y=-0.12, yanchor="top", font=dict(size=12)),
                      yaxis=dict(rangemode="tozero", range=[0, tope * 1.15], tickformat=",d"))
    return fig


def degradado(n, oscuro="#7F0000", claro="#EBA3A3"):
    """n colores del rojo oscuro (primer lugar) al rojo claro (último)."""
    a = [int(oscuro[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(claro[i:i + 2], 16) for i in (1, 3, 5)]
    return ["#" + "".join(f"{round(x + (y - x) * (k / max(n - 1, 1))):02X}" for x, y in zip(a, b)) for k in range(n)]


def grafico_barras_dengue(tabla, columna, unidad, elegido, tope=None):
    """Gráfico 3: departamentos o distritos de mayor a menor (casos o defunciones). tabla: índice = clave,
    columnas «nombre» y la del indicador."""
    d = tabla[tabla[columna] > 0] if tope else tabla
    d = d.sort_values(columna, ascending=False)
    if tope:
        d = d.head(tope)
    if elegido is not None and elegido in tabla.index and elegido not in d.index:
        d = pd.concat([d, tabla.loc[[elegido]]])   # el elegido va al final, aunque no esté entre los primeros
    if d.empty:
        return figura_vacia("Sin datos para esta selección.")
    fig = go.Figure(go.Bar(
        y=d["nombre"], x=d[columna], orientation="h", marker=dict(
            color=degradado(len(d)),
            line=dict(color=[C["pacifico"] if i == elegido else "rgba(0,0,0,0)" for i in d.index],
                      width=[3 if i == elegido else 0 for i in d.index])),
        text=[numero(v) for v in d[columna]], textposition="outside", cliponaxis=False,
        textfont=dict(size=11.5, color=C["tinta"]),
        hovertemplate=f"%{{y}}: %{{x:,.0f}} {unidad}<extra></extra>"))
    filas = max(len(d), 14)   # con pocas barras, no se ensanchan: quedan arriba con el mismo grosor
    fig.update_layout(margin=dict(l=4, r=40, t=8, b=4), bargap=0.25, separators=SEPARADOR_DECIMAL + SEPARADOR_MILES,
                      yaxis=dict(type="category", range=[filas - 0.5, -0.5], tickfont=dict(size=11.5, color=C["tinta"]),
                                 showgrid=False),
                      xaxis=dict(visible=False, range=[0, float(d[columna].max() or 1) * 1.16]))
    return fig


def grafico_mapa_departamentos_dengue(den, columna, decimales, sin_nombre, unidad, geo_dptos, elegido):
    """Gráficos 4 y 6: departamentos coloreados (incidencia o mortalidad), con su nombre y su valor."""
    d = den["deps"]
    if d.empty or d[columna].isna().all():
        return figura_vacia("Sin datos por departamento.")
    con = d[d[columna] > 0]
    sin = [x for x in (f["properties"]["NOMBDEP"] for f in geo_dptos["features"]) if x not in con.index]
    tope = float(con[columna].max()) if not con.empty else 1.0
    fig = go.Figure()
    if sin:
        fig.add_trace(go.Choropleth(
            geojson=geo_dptos, featureidkey=CLAVE_GEOJSON, locations=sin, z=[1] * len(sin), showscale=False,
            colorscale=[[0, "#E3E6EA"], [1, "#E3E6EA"]], name=sin_nombre, showlegend=True,
            marker=dict(line=dict(color="#ffffff", width=0.8)),
            customdata=[nombre_visible(x) for x in sin], hovertemplate=f"<b>%{{customdata}}</b><br>{sin_nombre}<extra></extra>"))
    if not con.empty:
        fig.add_trace(go.Choropleth(
            geojson=geo_dptos, featureidkey=CLAVE_GEOJSON, locations=list(con.index), z=con[columna],
            zmin=0, zmax=tope, colorscale=ESCALA_DENGUE, showlegend=False,
            colorbar=dict(orientation="h", x=0.42, xanchor="center", y=-0.02, yanchor="top", len=0.62, thickness=12,
                          outlinewidth=0, tickfont=dict(size=11, color=C["tinta"])),
            marker=dict(line=dict(color="#ffffff", width=0.8)), customdata=con["nombre"],
            hovertemplate=f"<b>%{{customdata}}</b><br>%{{z:,.{decimales}f}} {unidad}<extra></extra>"))
    if elegido in d.index:   # borde del departamento elegido
        fig.add_trace(go.Choropleth(
            geojson=geo_dptos, featureidkey=CLAVE_GEOJSON, locations=[elegido], z=[1], showscale=False,
            colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]], showlegend=False, hoverinfo="skip",
            marker=dict(line=dict(color=C["pacifico"], width=3))))
    centros = centroides(geo_dptos, "NOMBDEP")
    lugares = [x for x in d.index if x in centros]
    lon = [centros[x][0] + CORRER_ETIQUETAS_DENGUE.get(x, (0, 0))[0] for x in lugares]
    lat = [centros[x][1] + CORRER_ETIQUETAS_DENGUE.get(x, (0, 0))[1] for x in lugares]
    def valor(v):
        if pd.isna(v):
            return "—"
        if v == 0:
            return "0"
        return numero(v, 0) if v >= 10 else numero(v, 1 if decimales == 0 else decimales)
    fig.add_trace(go.Scattergeo(
        lon=lon, lat=lat, mode="text", showlegend=False, hoverinfo="skip",
        text=[f"<b>{etiqueta_mapa_dengue(d.at[x, 'nombre'])}<br>{valor(d.at[x, columna])}</b>" for x in lugares],
        textfont=dict(size=10, color=["#ffffff" if (d.at[x, columna] or 0) > tope * 0.55
                                      and x not in CORRER_ETIQUETAS_DENGUE else "#1b2733" for x in lugares])))
    fig.update_geos(fitbounds="locations", visible=False, bgcolor="rgba(0,0,0,0)", projection_type="mercator")
    fig.update_layout(margin=dict(l=0, r=0, t=0, b=36), dragmode=False, separators=SEPARADOR_DECIMAL + SEPARADOR_MILES,
                      legend=dict(orientation="h", x=0.86, xanchor="center", y=-0.02, yanchor="top",
                                  font=dict(size=11.5, color=C["tinta_3"])))
    return aligerar_mapa(fig)


def provincias_dengue(den, dep):
    """Casos y defunciones de cada provincia del departamento (suma de sus distritos), con su nombre."""
    piezas = {}
    for f in geo_provincias()["features"]:   # una provincia puede venir en varias piezas: se juntan en una sola
        if f["properties"]["NOMBDEP"] != dep:
            continue
        g = f["geometry"]
        poligonos = g["coordinates"] if g["type"] == "MultiPolygon" else [g["coordinates"]]
        clave = f["properties"]["IDPROV"]
        if clave in piezas:
            piezas[clave]["geometry"]["coordinates"] += poligonos
        else:
            piezas[clave] = {"type": "Feature", "properties": dict(f["properties"]),
                             "geometry": {"type": "MultiPolygon", "coordinates": list(poligonos)}}
    geo = list(piezas.values())
    d = den["distritos"][den["distritos"]["dpto"] == dep]
    suma = d.assign(prov=d["ubigeo"].str[:4]).groupby("prov")[["casos", "defunciones"]].sum()
    nombres = {}
    for f in geo:   # una provincia puede venir en varias piezas: una fila por provincia
        nombres.setdefault(f["properties"]["IDPROV"], _titulo(f["properties"]["NOMBPROV"]))
    tabla = pd.DataFrame({"nombre": list(nombres.values())}, index=list(nombres))
    tabla = tabla.join(suma).fillna({"casos": 0, "defunciones": 0})
    return tabla, {"type": "FeatureCollection", "features": geo}


def grafico_mapa_provincias_dengue(den, indicador, dep, geo_dptos):
    """Gráfico 2 con un departamento elegido: solo ese departamento, dividido en sus provincias. El CDC no publica
    la población por provincia, así que aquí se colorea por número de casos (o de defunciones)."""
    tabla, geo = provincias_dengue(den, dep)
    if tabla.empty:
        return figura_vacia("No se pudo dibujar el mapa de provincias.")
    col = "defunciones" if indicador == "defunciones" else "casos"
    con, sin = tabla[tabla[col] > 0], tabla[tabla[col] <= 0]
    fig = go.Figure()
    if not sin.empty:
        fig.add_trace(go.Choropleth(
            geojson=geo, featureidkey="properties.IDPROV", locations=list(sin.index), z=[1] * len(sin), showscale=False,
            colorscale=[[0, "#E3E6EA"], [1, "#E3E6EA"]], name=f"Sin {col}", showlegend=True,
            marker=dict(line=dict(color="#ffffff", width=1)), customdata=sin["nombre"],
            hovertemplate=f"<b>%{{customdata}}</b><br>Sin {col}<extra></extra>"))
    if not con.empty:
        fig.add_trace(go.Choropleth(
            geojson=geo, featureidkey="properties.IDPROV", locations=list(con.index), z=con[col], zmin=0,
            zmax=float(con[col].max()), colorscale=ESCALA_DENGUE, showlegend=False,
            colorbar=dict(orientation="h", x=0.42, xanchor="center", y=-0.02, yanchor="top", len=0.62, thickness=12,
                          outlinewidth=0, tickfont=dict(size=11, color=C["tinta"]), tickformat=",d"),
            marker=dict(line=dict(color="#ffffff", width=1)), customdata=con["nombre"],
            hovertemplate=f"<b>%{{customdata}}</b><br>%{{z:,.0f}} {col}<extra></extra>"))
    fig.add_trace(go.Choropleth(   # borde del departamento
        geojson=geo_dptos, featureidkey=CLAVE_GEOJSON, locations=[dep], z=[1], showscale=False,
        colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]], showlegend=False, hoverinfo="skip",
        marker=dict(line=dict(color="#4f6377", width=1.6))))
    centros = centroides(geo, "IDPROV")
    lugares = [i for i in tabla.index if i in centros]
    tope = float(con[col].max()) if not con.empty else 1
    fig.add_trace(go.Scattergeo(
        lon=[centros[i][0] for i in lugares], lat=[centros[i][1] for i in lugares], mode="text", showlegend=False,
        hoverinfo="skip", text=[f"<b>{tabla.at[i, 'nombre']}<br>{numero(tabla.at[i, col])}</b>" for i in lugares],
        textfont=dict(size=10, color=["#ffffff" if tabla.at[i, col] > tope * 0.55 else "#1b2733" for i in lugares])))
    fig.update_geos(fitbounds="locations", visible=False, bgcolor="rgba(0,0,0,0)", projection_type="mercator")
    fig.update_layout(margin=dict(l=0, r=0, t=0, b=36), dragmode=False, separators=SEPARADOR_DECIMAL + SEPARADOR_MILES,
                      legend=dict(orientation="h", x=0.86, xanchor="center", y=-0.02, yanchor="top",
                                  font=dict(size=11.5, color=C["tinta_3"])))
    return aligerar_mapa(fig)


def grafico_mapa_distritos_dengue(den, indicador, dep, prov, dist, geo_dptos):
    """Gráfico 2 por distritos (todo el Perú, un departamento o una provincia). Mismo formato que el mapa por
    departamentos: escala continua. Contagios: incidencia, con el mismo tope que el mapa por departamentos (los
    distritos que lo pasan se ven con el color más oscuro). Defunciones: número de defunciones."""
    rasgos = den["geo_dist"]["features"]
    if dist:
        rasgos = [f for f in rasgos if f["properties"]["IDDIST"] == dist]
    elif prov:
        rasgos = [f for f in rasgos if f["properties"]["IDDIST"][:4] == prov]
    elif dep != NACIONAL:
        rasgos = [f for f in rasgos if f["properties"]["NOMBDEP"] == dep]
    if not rasgos:
        return figura_vacia("No se pudo dibujar el mapa de distritos.")
    geo = {"type": "FeatureCollection", "features": rasgos}
    datos = den["distritos"].drop_duplicates("ubigeo").set_index("ubigeo")
    nombres = {f["properties"]["IDDIST"]: f"{f['properties']['NOMBDIST']} ({f['properties']['NOMBPROV']})"
               for f in rasgos}
    if indicador == "defunciones":
        columna, base, vacio, unidad, dec = "defunciones", "defunciones", "Sin defunciones", "defunciones", 0
    else:
        columna, base, vacio, unidad, dec = "incidencia", "casos", "Sin casos", f"casos por {POB_DENGUE_TXT}", 1
    con, cero, sin_dato = [], [], []
    for f in rasgos:
        i = f["properties"]["IDDIST"]
        if i not in datos.index or pd.isna(datos.at[i, base]):
            sin_dato.append(i)
        elif datos.at[i, base] <= 0 or pd.isna(datos.at[i, columna]):
            cero.append(i)
        else:
            con.append(i)
    if indicador == "defunciones":
        tope = float(max(datos.loc[con, columna].max() if con else 1, 1))
    else:
        inc = den["deps"]["incidencia"]
        tope = float(inc.max()) if inc.notna().any() and inc.max() > 0 else float(datos.loc[con, columna].max() if con else 1)
    def texto(i):
        if i not in datos.index:
            return f"<b>{nombres.get(i, i)}</b><br>Sin datos del Ministerio de Salud"
        r = datos.loc[i]
        partes = [f"<b>{nombres.get(i, i)}</b>", f"Casos: {numero(r['casos'])}"]
        if not pd.isna(r["incidencia"]):
            partes.append(f"Casos por {POB_DENGUE_TXT}: {numero(r['incidencia'], 1)}")
        if not pd.isna(r["defunciones"]):
            partes.append(f"Defunciones: {numero(r['defunciones'])}")
        return "<br>".join(partes)
    fig = go.Figure()
    for lugares, nombre, color in ((cero, vacio, "#E3E6EA"), (sin_dato, "Sin datos", "#FFFFFF")):
        if lugares:
            fig.add_trace(go.Choropleth(
                geojson=geo, featureidkey="properties.IDDIST", locations=lugares, z=[1] * len(lugares), showscale=False,
                colorscale=[[0, color], [1, color]], name=nombre, showlegend=True,
                marker=dict(line=dict(color="#c3cdd8", width=0.3 if dep == NACIONAL else 0.5)),
                customdata=[texto(i) for i in lugares], hovertemplate="%{customdata}<extra></extra>"))
    if con:
        fig.add_trace(go.Choropleth(
            geojson=geo, featureidkey="properties.IDDIST", locations=con,
            z=[min(float(datos.at[i, columna]), tope) for i in con], zmin=0, zmax=tope, colorscale=ESCALA_DENGUE,
            showlegend=False, marker=dict(line=dict(color="#ffffff", width=0.3 if dep == NACIONAL else 0.6)),
            colorbar=dict(orientation="h", x=0.42, xanchor="center", y=-0.02, yanchor="top", len=0.62, thickness=12,
                          outlinewidth=0, tickfont=dict(size=11, color=C["tinta"])),
            customdata=[texto(i) for i in con], hovertemplate="%{customdata}<extra></extra>"))
    if dist and con + cero:   # el distrito solo: su nombre y su valor encima
        centro = centroides(geo, "IDDIST").get(dist)
        if centro:
            valor = datos.at[dist, columna] if dist in datos.index else None
            fig.add_trace(go.Scattergeo(
                lon=[centro[0]], lat=[centro[1]], mode="text", showlegend=False, hoverinfo="skip",
                text=[f"<b>{nombres.get(dist, dist).split(' (')[0]}<br>"
                      f"{'—' if valor is None or pd.isna(valor) else numero(valor, dec)}</b>"],
                textfont=dict(size=13, color="#ffffff" if (valor or 0) > tope * 0.55 else "#1b2733")))
    if not prov and not dist:   # bordes de los departamentos (con provincia o distrito no: el mapa se acerca)
        deps = ([dep] if dep != NACIONAL else [f["properties"]["NOMBDEP"] for f in geo_dptos["features"]])
        fig.add_trace(go.Choropleth(
            geojson=geo_dptos, featureidkey=CLAVE_GEOJSON, locations=deps, z=[1] * len(deps), showscale=False,
            colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]], showlegend=False, hoverinfo="skip",
            marker=dict(line=dict(color="#4f6377", width=0.9 if dep == NACIONAL else 1.3))))
    if dist and dist in nombres:   # el distrito elegido, con borde grueso
        fig.add_trace(go.Choropleth(
            geojson=geo, featureidkey="properties.IDDIST", locations=[dist], z=[1], showscale=False,
            colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]], showlegend=False, hoverinfo="skip",
            marker=dict(line=dict(color=C["pacifico"], width=3.5))))
    fig.update_geos(fitbounds="locations", visible=False, bgcolor="rgba(0,0,0,0)", projection_type="mercator")
    fig.update_layout(margin=dict(l=0, r=0, t=0, b=36), dragmode=False, separators=SEPARADOR_DECIMAL + SEPARADOR_MILES,
                      legend=dict(orientation="h", x=0.86, xanchor="center", y=-0.02, yanchor="top",
                                  font=dict(size=11.5, color=C["tinta_3"])))
    return aligerar_mapa(fig)


def aligerar_mapa(fig):
    """Cada capa del mapa lleva solo los polígonos que dibuja. Antes cada capa llevaba el mapa completo y un solo
    mapa de distritos pesaba ~6 MB: esto lo baja a menos de 1 MB (y el de pronóstico, de ~1,3 MB a ~0,3 MB)."""
    for capa in fig.data:
        if getattr(capa, "type", "") != "choropleth" or capa.geojson is None or capa.locations is None:
            continue
        geo = capa.geojson
        if not isinstance(geo, dict) or "features" not in geo:
            continue
        ruta = (capa.featureidkey or "id").split(".")
        quiero = {str(x) for x in capa.locations}
        def clave(f):
            v = f
            for parte in ruta:
                v = v.get(parte) if isinstance(v, dict) else None
            return str(v)
        capa.geojson = {"type": "FeatureCollection", "features": [f for f in geo["features"] if clave(f) in quiero]}
    return fig


# ---- 4.8 Emergencias (SINPAD) ------------------------------------------------------------
def clase_conteo_sinpad(n):
    """N.º de emergencias -> índice de CLASES_CONTEO_SINPAD."""
    return max(i for i, (desde, _, _) in enumerate(CLASES_CONTEO_SINPAD) if n >= desde)


def nivel_nombre(k):
    return f"Nivel {k}" if k else "Sin nivel"


def grafico_mapa_sinpad(sin, d, modo, dpto, geo_dptos):
    """Gráfico 1: cada provincia según su número de emergencias o el nivel más alto registrado."""
    rasgos = sin["geo_prov"]["features"]
    if dpto != NACIONAL:
        rasgos = [f for f in rasgos if f["properties"]["NOMBDEP"] == dpto]
    geo = {"type": "FeatureCollection", "features": rasgos}
    con_mapa = d.dropna(subset=["idprov"])
    fig = go.Figure()
    if not con_mapa.empty:
        por_prov = con_mapa.groupby("idprov").agg(
            n=("codigo", "size"), nivel=("nivel", "max"), dep=("dpto", "first"),
            peligro=("peligro_txt", lambda s: s.value_counts().index[0]),
            n_peligro=("peligro_txt", lambda s: int(s.value_counts().iloc[0])),
            distritos=("distrito_txt", lambda s: ", ".join(s.value_counts().index[:4]) + (" …" if s.nunique() > 4 else "")))
        por_prov["clase"] = (por_prov["n"].map(clase_conteo_sinpad) if modo == "conteo" else por_prov["nivel"])
    else:
        por_prov = pd.DataFrame(columns=["n", "nivel", "dep", "peligro", "n_peligro", "distritos", "clase"])
    ids = [f["properties"]["IDPROV"] for f in rasgos]
    sin_emergencia = [i for i in ids if i not in por_prov.index]
    if sin_emergencia:
        fig.add_trace(go.Choropleth(
            geojson=geo, featureidkey="properties.IDPROV", locations=sin_emergencia, z=[1] * len(sin_emergencia),
            showscale=False, colorscale=[[0, "#FFFFFF"], [1, "#FFFFFF"]], name="Sin emergencias",
            showlegend=True, legendrank=2000, marker=dict(line=dict(color="#c3cdd8", width=0.6)),
            customdata=[sin["nombres_prov"].get(i, "") for i in sin_emergencia],
            hovertemplate="<b>%{customdata}</b><br>Sin emergencias registradas<extra></extra>"))
    if modo == "conteo":
        clases = [(i, nombre, color) for i, (_, nombre, color) in enumerate(CLASES_CONTEO_SINPAD)]
    else:
        clases = [(k, nivel_nombre(k), COLORES_NIVEL.get(k, "#BDBDBD")) for k in sorted(COLORES_NIVEL)]
    for k, nombre, color in clases[::-1]:   # en la leyenda, de la clase más alta a la más baja
        sub = por_prov[por_prov["clase"] == k]
        if sub.empty:
            continue
        fig.add_trace(go.Choropleth(
            geojson=geo, featureidkey="properties.IDPROV", locations=list(sub.index), z=[1] * len(sub),
            showscale=False, colorscale=[[0, color], [1, color]], name=nombre, showlegend=True,
            marker=dict(line=dict(color="#ffffff", width=0.6)),
            customdata=[[f"{sin['nombres_prov'].get(i, '')}, {nombre_visible(r['dep'])}", int(r["n"]),
                         nivel_nombre(int(r["nivel"])), r["peligro"], int(r["n_peligro"]), r["distritos"]]
                        for i, r in sub.iterrows()],
            hovertemplate=("<b>%{customdata[0]}</b><br>%{customdata[1]} emergencias · nivel más alto: "
                           "%{customdata[2]}<br>Peligro más frecuente: %{customdata[3]} (%{customdata[4]})"
                           "<br>Distritos: %{customdata[5]}<extra></extra>")))
    deps = [f["properties"]["NOMBDEP"] for f in geo_dptos["features"]
            if dpto == NACIONAL or f["properties"]["NOMBDEP"] == dpto]
    fig.add_trace(go.Choropleth(   # bordes de los departamentos
        geojson=geo_dptos, featureidkey=CLAVE_GEOJSON, locations=deps, z=[1] * len(deps), showscale=False,
        colorscale=[[0, "rgba(0,0,0,0)"], [1, "rgba(0,0,0,0)"]], showlegend=False, hoverinfo="skip",
        marker=dict(line=dict(color="#4f6377", width=1.1))))
    fig.update_geos(fitbounds="locations", visible=False, bgcolor="rgba(0,0,0,0)", projection_type="mercator")
    fig.update_layout(margin=dict(l=0, r=0, t=0, b=0), dragmode=False,
                      legend=dict(orientation="v", x=0.01, y=0.02, yanchor="bottom", traceorder="normal",
                                  font=dict(size=12, color=C["tinta"]), bgcolor="rgba(237,243,249,0.95)",
                                  bordercolor=C["borde"], borderwidth=1))
    return aligerar_mapa(fig)


def barras_por_nivel(fig, tabla, eje, orientacion, texto_total, unidad="emergencias"):
    """Barras apiladas por nivel de emergencia (tabla: filas = categorías, columnas = niveles)."""
    for k in sorted(tabla.columns):
        if tabla[k].sum() == 0:
            continue
        color = COLORES_NIVEL.get(k, "#BDBDBD")
        valores = tabla[k]
        datos = dict(x=valores, y=eje) if orientacion == "h" else dict(x=eje, y=valores)
        fig.add_bar(**datos, orientation=orientacion, name=nivel_nombre(k),
                    marker=dict(color=color, line=dict(color="#ffffff", width=0.8)),
                    hovertemplate=("%{y}" if orientacion == "h" else "%{x}") + f" · {nivel_nombre(k)}: "
                                  + ("%{x}" if orientacion == "h" else "%{y}") + f" {unidad}<extra></extra>")
    totales = tabla.sum(axis=1)
    if texto_total:
        if orientacion == "h":
            fig.add_scatter(y=eje, x=totales, mode="text", showlegend=False, hoverinfo="skip", cliponaxis=False,
                            text=[f"  <b>{numero(v)}</b>" for v in totales], textposition="middle right",
                            textfont=dict(size=12, color=COLOR_AZUL_PPT))
        else:
            fig.add_scatter(x=eje, y=totales, mode="text", showlegend=False, hoverinfo="skip", cliponaxis=False,
                            text=[f"<b>{numero(v)}</b>" if v else "" for v in totales], textposition="top center",
                            textfont=dict(size=11.5, color=COLOR_AZUL_PPT))
    return totales


def grafico_ranking_sinpad(d, columna, tope, sin_datos="Sin emergencias para esta selección."):
    """Gráficos 2 y 3: barras horizontales apiladas por nivel (peligros, departamentos o provincias)."""
    if d.empty:
        return figura_vacia(sin_datos)
    tabla = d.pivot_table(index=columna, columns="nivel", values="codigo", aggfunc="count", fill_value=0)
    tabla = tabla.loc[tabla.sum(axis=1).sort_values(ascending=False).index]
    if len(tabla) > tope:   # el resto, en una sola barra
        resto = tabla.iloc[tope:]
        tabla = tabla.iloc[:tope]
        tabla.loc[f"Otros ({len(resto)})"] = resto.sum()
    fig = go.Figure()
    totales = barras_por_nivel(fig, tabla, list(tabla.index), "h", texto_total=True)
    filas = max(len(tabla), 10)   # con pocas barras, no se ensanchan: quedan arriba con el mismo grosor
    fig.update_layout(barmode="stack", bargap=0.3, margin=dict(l=4, r=12, t=34, b=4), hovermode="closest",
                      legend=dict(orientation="h", x=0, y=1.02, yanchor="bottom", font=dict(size=11.5)),
                      yaxis=dict(type="category", range=[filas - 0.5, -0.5], tickfont=dict(size=12, color=C["tinta"]),
                                 showgrid=False, ticks=""),
                      xaxis=dict(visible=False, range=[0, float(totales.max()) * 1.16 + 1]))
    return fig

# =============================================================================
# 5. DISEÑO  (íconos, piezas comunes, portada, una función por página y estilos CSS)
# =============================================================================
# ---- 5.1 Íconos (dibujados en SVG de 24 x 24) ---------------------------------------
ICONOS = {
    "alerta": "<path d='M12 3 2 21h20L12 3z'/><path d='M12 10v5'/><path d='M12 18h.01'/>",
    "personas": "<circle cx='9' cy='8' r='3.5'/><path d='M2.5 20c0-3.6 2.9-6 6.5-6s6.5 2.4 6.5 6'/>"
                "<circle cx='17' cy='9' r='2.8'/><path d='M16.5 14.2c3 .3 5 2.6 5 5.8'/>",
    "persona": "<circle cx='12' cy='8' r='4'/><path d='M4 21c0-4.4 3.6-7 8-7s8 2.6 8 7'/>",
    "casa": "<path d='M3 11 12 3l9 8'/><path d='M5 10v10h14V10'/><path d='M10 20v-6h4v6'/>",
    "brote": "<path d='M12 21v-9'/><path d='M12 12C12 7 8 4 3 4c0 5 4 8 9 8z'/>"
             "<path d='M12 14c0-4 3-7 8-7 0 4-3 7-8 7z'/>",
    "medidor": "<path d='M3.5 17a8.5 8.5 0 1 1 17 0'/><path d='M12 17l4.5-5.5'/><circle cx='12' cy='17' r='1.4'/>",
    "mapa": "<path d='M12 21s-7-6.2-7-11.5a7 7 0 0 1 14 0C19 14.8 12 21 12 21z'/><circle cx='12' cy='9.5' r='2.5'/>",
    "ranking": "<path d='M4 5h16'/><path d='M4 10h12'/><path d='M4 15h8'/><path d='M4 20h4'/>",
    "subebaja": "<path d='M7 20V5'/><path d='M3 9l4-4 4 4'/><path d='M17 4v15'/><path d='M13 15l4 4 4-4'/>",
    "barras": "<path d='M5 20v-7'/><path d='M12 20V5'/><path d='M19 20v-10'/><path d='M3 20h18'/>",
    "dona": "<path d='M12 3a9 9 0 1 0 9 9h-9z'/><path d='M15 3.5A9 9 0 0 1 20.5 9H15z'/>",
    "tendencia": "<path d='M3 17l6-6 4 4 8-8'/><path d='M15 7h6v6'/>",
    "burbujas": "<circle cx='8' cy='15' r='4.5'/><circle cx='16.5' cy='7.5' r='3'/><circle cx='18' cy='17.5' r='2'/>",
    "cuadricula": "<rect x='3' y='3' width='7' height='7' rx='1.5'/><rect x='14' y='3' width='7' height='7' rx='1.5'/>"
                  "<rect x='3' y='14' width='7' height='7' rx='1.5'/><rect x='14' y='14' width='7' height='7' rx='1.5'/>",
    "calendario": "<rect x='3' y='5' width='18' height='16' rx='2'/><path d='M3 10h18'/><path d='M8 3v4'/><path d='M16 3v4'/>",
    "indicador": "<path d='M4 20V10'/><path d='M10 20V4'/><path d='M16 20v-7'/><path d='M22 20H2'/>",
    "ola": "<path d='M2 7c2.5-2.7 5-2.7 7.5 0s5 2.7 7.5 0c1.7-1.8 3.3-2.3 5-1.5'/>"
           "<path d='M2 12.5c2.5-2.7 5-2.7 7.5 0s5 2.7 7.5 0c1.7-1.8 3.3-2.3 5-1.5'/>"
           "<path d='M2 18c2.5-2.7 5-2.7 7.5 0s5 2.7 7.5 0c1.7-1.8 3.3-2.3 5-1.5'/>",
    "globo": "<circle cx='12' cy='12' r='9'/><path d='M3 12h18'/>"
             "<path d='M12 3c2.6 2.6 3.8 5.6 3.8 9s-1.2 6.4-3.8 9c-2.6-2.6-3.8-5.6-3.8-9s1.2-6.4 3.8-9z'/>",
    "flecha": "<path d='M5 12h14'/><path d='M13 6l6 6-6 6'/>",
    "volver": "<path d='M19 12H5'/><path d='M11 18l-6-6 6-6'/>",
    "reloj": "<circle cx='12' cy='12' r='9'/><path d='M12 7v5l3 2'/>",
    "sismo": "<path d='M2 12h4l2-6 3 12 3-9 2 5 2-2h4'/>",
    "nube": "<path d='M7 17a4.5 4.5 0 1 1 .9-8.9A6 6 0 0 1 19 10a3.5 3.5 0 0 1-.5 7z'/><path d='M12 13l-2 4h3l-2 4'/>",
    "virus": "<circle cx='12' cy='12' r='5'/><path d='M12 2v5'/><path d='M12 17v5'/><path d='M2 12h5'/><path d='M17 12h5'/>"
             "<path d='M5 5l3.5 3.5'/><path d='M15.5 15.5 19 19'/><path d='M19 5l-3.5 3.5'/><path d='M8.5 15.5 5 19'/>",
    "sol": "<circle cx='12' cy='12' r='4.5'/><path d='M12 2v2.5'/><path d='M12 19.5V22'/><path d='M2 12h2.5'/>"
           "<path d='M19.5 12H22'/><path d='M4.9 4.9l1.8 1.8'/><path d='M17.3 17.3l1.8 1.8'/><path d='M19.1 4.9l-1.8 1.8'/>"
           "<path d='M6.7 17.3l-1.8 1.8'/>",
    "moneda": "<ellipse cx='12' cy='6' rx='7' ry='3'/><path d='M5 6v6c0 1.7 3.1 3 7 3s7-1.3 7-3V6'/>"
              "<path d='M5 12v6c0 1.7 3.1 3 7 3s7-1.3 7-3v-6'/>",
    "puente": "<path d='M2 18h20'/><path d='M4 18v-5'/><path d='M20 18v-5'/><path d='M2 13c4-5 16-5 20 0'/>"
              "<path d='M9 18v-6'/><path d='M15 18v-6'/>",
    "escudo": "<path d='M12 3l8 3v6c0 4.5-3.4 8.2-8 9-4.6-.8-8-4.5-8-9V6z'/>",
    "gota": "<path d='M12 3c3.5 4.2 6 7.6 6 10.6a6 6 0 0 1-12 0C6 10.6 8.5 7.2 12 3z'/>",
    "termometro": "<path d='M10 4a2 2 0 0 1 4 0v10.3a4 4 0 1 1-4 0z'/><path d='M12 9v7'/>",
    "copo": "<path d='M12 2v20'/><path d='M3.3 7l17.4 10'/><path d='M3.3 17l17.4-10'/>"
            "<path d='M9.5 4 12 6l2.5-2'/><path d='M9.5 20 12 18l2.5 2'/>",
}

def css_iconos():
    """Convierte ICONOS en clases CSS (.icono-alerta, .icono-casa, ...)."""
    reglas = []
    for nombre, dibujo in ICONOS.items():
        svg = ("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' "
               "stroke-width='2' stroke-linecap='round' stroke-linejoin='round'>" + dibujo + "</svg>")
        reglas.append(f'.icono-{nombre}{{--i:url("data:image/svg+xml,{urllib.parse.quote(svg)}")}}')
    return "\n".join(reglas)


def icono(nombre):
    return html.Span(className=f"icono icono-{nombre}")


# ---- 5.2 Piezas comunes ------------------------------------------------------------------
def panel(id_grafico, titulo, area, alto=380, numero_grafico=None, unidad=None, nota=None, fuente=None,
          leyenda=None, nota_variable=False):
    """Recuadro con un gráfico:
        Gráfico N.º 1: Título del gráfico     <- en rojo, en una sola línea (id: <id_grafico>-titulo)
        (unidad)                              <- id: <id_grafico>-unidad
        ... gráfico ...
        Nota y fuente"""
    titulo_html = [html.Span(f"Gráfico N.º {numero_grafico}: ", className="panel-numero")] if numero_grafico else []
    titulo_html.append(html.Span(titulo, id=f"{id_grafico}-titulo"))
    hijos = [html.Header(className="panel-cabecera", children=[
        html.H3(titulo_html, className="panel-titulo"),
        html.P(unidad or "", id=f"{id_grafico}-unidad", className="panel-unidad")])]
    if leyenda is not None:
        hijos.append(leyenda)
    hijos.append(html.Div(className="grafico", style={"height": f"{alto}px"}, children=dcc.Graph(
        id=id_grafico, config=CONFIG_GRAFICO, responsive=True, style={"height": "100%"})))
    if nota or fuente or nota_variable:
        variable = [html.Span(id=f"{id_grafico}-nota")] if nota_variable else []   # nota que cambia con los filtros
        hijos.append(html.P(variable + ([html.Strong("Nota: "), nota, html.Br()] if nota else []) + [fuente or ""],
                            className="panel-pie"))
    return html.Section(className=f"panel area-{area}", children=hijos)


def tarjeta_kpi(id_base, nombre_icono, titulo="", color=None, destacada=False, alto_grafico=None):
    """Tarjeta de arriba: ícono + título, valor, nota y (opcional) un gráfico pequeño.
    ids: <id_base>-titulo, <id_base>-valor, <id_base>-nota, <id_base>-graf"""
    estilo = {"borderTop": f"4px solid {color}"} if color else {}
    estilo_icono = {"background": hex_a_rgba(color, 0.14), "color": color} if color else {}
    hijos = [html.Div(className="kpi-cabeza", children=[
                 html.Span(icono(nombre_icono), className="kpi-icono", style=estilo_icono),
                 html.Span(titulo, id=f"{id_base}-titulo", className="kpi-titulo")]),
             html.Div(id=f"{id_base}-valor", className="kpi-valor"),
             html.Div(id=f"{id_base}-nota", className="kpi-delta")]
    if alto_grafico:
        hijos.append(dcc.Graph(id=f"{id_base}-graf", config=CONFIG_MINI, style={"height": f"{alto_grafico}px"}))
    return html.Div(className="kpi" + (" kpi-destacado" if destacada else ""), style=estilo, children=hijos)


def delta_texto(actual, previo, etiqueta_previa, decimales=2):
    """▲ +0,05 vs 2024 (rojo si sube, azul si baja)."""
    if es_vacio(actual) or es_vacio(previo):
        return html.Span("Sin dato para comparar", className="delta delta-neutro")
    cambio = round(float(actual) - float(previo), decimales) + 0.0
    if cambio == 0:
        return html.Span(f"= igual que {etiqueta_previa}", className="delta delta-neutro")
    sube = cambio > 0
    return html.Span([html.Span("▲" if sube else "▼", className="delta-icono"),
                      f" {con_signo(cambio, decimales)} vs {etiqueta_previa}"],
                     className="delta " + ("delta-sube" if sube else "delta-baja"))


def cabecera_pagina(antetitulo="", titulo="", subtitulo="", prefijo=None):
    """Encabezado de cada tablero, como la presentación: antetítulo rojo, título azul, subtítulo y línea roja.
    Con prefijo, las partes tienen id (<prefijo>-antetitulo, <prefijo>-titulo, <prefijo>-sub) y cambian con filtros."""
    def ids(parte):
        return {"id": f"{prefijo}-{parte}"} if prefijo else {}
    return html.Header(className="cabecera", children=[
        html.P(antetitulo, className="cabecera-antetitulo", **ids("antetitulo")),
        html.H1(titulo, **ids("titulo")),
        html.P(subtitulo, className="cabecera-sub", **ids("sub"))])


def cuadro_fuente(fuente, datos_hasta, clave, nota=None, actualizado=None):
    """Cuadro de la barra lateral: Fuente · Datos hasta · Actualizado."""
    filas = [("Fuente", fuente.replace("Fuente: ", "").strip().rstrip(".")), ("Datos hasta", datos_hasta),
             ("Actualizado", actualizado or fecha_actualizacion(clave))]
    hijos = [html.Div(className="fuente-fila", children=[html.Span(t, className="fuente-etiqueta"),
                                                         html.Span(v, className="fuente-valor")])
             for t, v in filas]
    if nota:
        hijos.append(html.P(nota, className="fuente-nota"))
    return html.Div(className="lateral-fuente cuadro-fuente", children=hijos)


def fecha_excel(ruta):
    """Fecha (dd/mm/aaaa, hora de Lima) en que se guardó el Excel por última vez, o None si no se puede leer."""
    try:
        import openpyxl
        libro = openpyxl.load_workbook(ruta, read_only=True)
        guardado = libro.properties.modified
        libro.close()
        if guardado is None:
            return None
        return (pd.Timestamp(guardado) - pd.Timedelta(hours=5)).strftime("%d/%m/%Y")   # UTC -> Lima
    except Exception:
        return None


FECHAS_ACTUALIZADO = {}   # se calculan una sola vez


def fecha_actualizacion(clave):
    """Fecha escrita a mano en ACTUALIZADO o, si es None, la fecha en que se guardó el Excel del tablero."""
    if ACTUALIZADO.get(clave):
        return ACTUALIZADO[clave]
    if clave not in FECHAS_ACTUALIZADO:
        archivos = {"clima": ARCHIVO_CLIMA, "id": ARCHIVO_ID, "inform": ARCHIVO_INFORM,
                    "latam": ARCHIVO_LATAM, "costos": ARCHIVO_FEN, "pronostico": archivo_pronostico()}
        FECHAS_ACTUALIZADO[clave] = fecha_excel(archivos[clave]) if archivos.get(clave) else None
    return FECHAS_ACTUALIZADO[clave] or "—"


def boton_portada():
    return dcc.Link([icono("volver"), "Volver a la portada"], href="/", className="lateral-volver")


def selector_indices(activo):
    """Botones para pasar del Índice de Desastres al INFORM Risk (los dos índices de desastres)."""
    return html.Nav(className="selector-indices", children=[
        dcc.Link("Índice de Desastres", href=RUTA_ID,
                 className="selector-opcion" + (" activa" if activo == "id" else "")),
        dcc.Link("INFORM Risk", href=RUTA_INFORM,
                 className="selector-opcion" + (" activa" if activo == "inform" else ""))])


# ---- 5.3 Portada --------------------------------------------------------------------------
def tarjeta_seccion(numero_tarjeta, seccion, dato):
    """Un botón grande de la portada (toda la tarjeta es clicable)."""
    lista, obra = seccion["lista"], seccion.get("construccion", False)
    clase = "tarjeta" + ("" if lista else " tarjeta-pendiente") + (" tarjeta-construccion" if obra else "")
    return dcc.Link(href=seccion["ruta"], className=clase, children=[
        html.Div(className="tarjeta-cabeza", children=[
            html.Span(icono(seccion["icono"]), className="tarjeta-icono"),
            html.Span(f"{numero_tarjeta:02d}", className="tarjeta-numero")]),
        html.Span("En construcción" if obra else ("Disponible" if lista else "En preparación"),
                  className="estado " + ("estado-obra" if obra else ("estado-listo" if lista else "estado-pendiente"))),
        html.H2(seccion["titulo"]),
        html.P(seccion["descripcion"], className="tarjeta-texto"),
        html.Ul([html.Li(e) for e in seccion["etiquetas"]], className="etiquetas"),
        html.P(dato, className="tarjeta-dato"),
        html.Span([("Ingresar al tablero" if lista else "Ver sección"), icono("flecha")],
                  className="tarjeta-boton"),
    ])


ICONOS_ALERTA = {"sinpad": "alerta", "pronostico": "nube", "dengue": "virus"}


def tarjeta_alerta(a):
    """Una alerta de la portada (toda la tarjeta es un enlace a su tablero):
        [ícono] BASE · TEMA ........................ fecha
        Título con el número
        Detalle corto (lugares) ......... [Ingresar al tablero →]"""
    return dcc.Link(href=a["href"], className=f"alerta alerta-{a['estado']}", children=[
        html.Div(className="alerta-cabeza", children=[
            html.Span(icono(ICONOS_ALERTA[a["base"]]), className="alerta-icono"),
            html.Span(a["etiqueta"], className="alerta-etiqueta"),
            html.Span(a["fecha"], className="alerta-fecha")]),
        html.Strong(a["titulo"], className="alerta-titulo"),
        html.Div(className="alerta-pie", children=[
            html.Span(a["detalle"], className="alerta-texto"),
            html.Span(["Ingresar al tablero", icono("flecha")], className="alerta-ir")])])


def panel_alertas(alertas):
    """Se ven ALERTAS_VISIBLES alertas; cada ALERTAS_SEGUNDOS la de arriba sube y sale, y entra una nueva por abajo.
    Al final de la lista se repiten las primeras para que la vuelta no tenga saltos."""
    if not alertas:
        return None
    n = len(alertas)
    mueve = n > ALERTAS_VISIBLES
    pista = alertas + (alertas[:ALERTAS_VISIBLES] if mueve else [])
    return html.Aside(className="alertas" + (f" alertas-mueve alertas-{n}" if mueve else ""),
                      style={"--ciclo": f"{ALERTAS_SEGUNDOS * n}s"}, **{"aria-label": "Alertas"}, children=[
        html.Div(className="alertas-cabeza", children=[html.Span(className="alertas-vivo"), html.Span("Alertas")]),
        html.Div(className="alertas-ventana", children=html.Div(
            className="alertas-pista", children=[tarjeta_alerta(a) for a in pista]))])


def crear_portada(clima=None, base_id=None, inform=None, latam=None, costos=None, pronostico=None, dengue=None,
                  sinpad=None):
    datos = {}
    if sinpad is not None:
        d, hasta = sinpad["datos"], sinpad["hasta"]
        n_mes = int((d["fecha"] >= hasta.normalize().replace(day=1)).sum())
        datos[RUTA_SINPAD] = [f"Datos al {hasta:%d/%m/%Y}", f"{numero(n_mes)} emergencias en {MESES_LARGOS[hasta.month - 1]}"]
    if dengue is not None:
        casos = resumen_dengue(dengue, dengue["nacional"])["casos"]
        datos[RUTA_DENGUE] = [f"Datos al {fecha_datos(dengue):%d/%m/%Y}", f"{numero(casos)} casos en el Perú"]
    if pronostico is not None:
        f = pronostico["fechas"]
        datos[RUTA_PRONOSTICO] = [f"{dia_corto(f[0])} – {dia_corto(f[-1])}",
                                  f"{pronostico['datos']['localidad'].nunique()} localidades de "
                                  f"{pronostico['datos']['dpto'].nunique()} departamentos"]
    if clima is not None:
        datos[RUTA_CLIMA] = [f"{clima['etiqueta'].iloc[0]} – {clima['etiqueta'].iloc[-1]}",
                             f"{len(INDICES_CLIMA)} índices que monitorean la temperatura del mar"]
    if base_id is not None:
        anios = lista_anios(base_id)
        datos[RUTA_ID] = [f"ID {anios[0]}–{anios[-1]}", f"{base_id[COL_DPTO].nunique()} departamentos"]
        if inform is not None:
            n_paises = sum(iso in inform.index for iso in PAISES_INFORM)
            datos[RUTA_ID] += [f"INFORM Risk {ANIO_INFORM}", f"{n_paises} países"]
    if latam is not None:
        e = latam["eventos"]
        datos[RUTA_LATAM] = [f"{e['anio'].min()}–{e['anio'].max()}",
                             f"{e['pais'].nunique()} países de América Latina y el Caribe"]
    if costos is not None:
        info = costos["info"]
        datos[RUTA_COSTOS] = [f"Datos {info['panel_desde'][:4]}–{info['panel_hasta'][:4]}",
                              f"proyección {mes_corto(costos['periodos'][0])} – {mes_corto(costos['periodos'][-1])}"]
    datos = {r: [html.Span(t + (" · " if i < len(p) - 1 else "")) for i, t in enumerate(p)] for r, p in datos.items()}
    visibles = [s for s in SECCIONES if not s.get("oculta")]
    tarjetas = [tarjeta_seccion(i, s, datos.get(s["ruta"], "En preparación"))
                for i, s in enumerate(visibles, start=1)]
    alertas = panel_alertas(alertas_portada(pronostico, dengue, sinpad))
    titulos = html.Div(className="portada-titulos", children=[html.H1(TITULO_PORTADA),
                                                               html.P(SUBTITULO_PORTADA, className="portada-sub")])
    return html.Div(className="portada", children=[
        html.Header(className="portada-hero", children=html.Div(
            className="portada-interior" + (" con-alertas" if alertas else ""),
            children=[titulos] + ([alertas] if alertas else []))),
        html.Nav(tarjetas, className="portada-tarjetas", style={"--n": len(tarjetas)}, **{"aria-label": "Tableros"}),
    ])


def pagina_en_preparacion(seccion):
    return html.Div(className="pagina-simple", children=[
        dcc.Link([icono("volver"), "Volver a la portada"], href="/", className="enlace-volver"),
        html.Section(className="aviso", children=[
            html.Div(className="tarjeta-cabeza", children=[
                html.Span(icono(seccion["icono"]), className="tarjeta-icono"),
                html.Span("En preparación", className="estado estado-pendiente")]),
            html.H1(seccion["titulo"]),
            html.P(seccion["descripcion"], className="tarjeta-texto"),
            html.Ul([html.Li(e) for e in seccion["etiquetas"]], className="etiquetas"),
            html.Div(className="aviso-nota", children=[
                html.Span(icono("reloj"), className="aviso-nota-icono"),
                html.P("Este tablero se activará cuando se cargue su base de datos.")]),
        ]),
    ])


def crear_marco():
    """Lo que siempre está en la página: la dirección (URL) y el espacio donde se dibuja cada página."""
    return html.Div([dcc.Location(id="url", refresh=False), dcc.Store(id="arriba"), dcc.Store(id="destino"),
                     html.Div(id="pagina")])


# ---- 5.4 Página: Índices climáticos ---------------------------------------------------
def barra_lateral_clima(clima):
    """Portada · año y mes elegidos · filtros (índice, año, mes) · fuente."""
    anios = sorted(clima["anio"].unique())
    a0, a1 = int(anios[0]), int(anios[-1])
    marcas_anio = {a: str(a) for a in range(a0, a1 + 1) if (a - a0) % 4 == 0 and a1 - a >= 3}
    marcas_anio[a1] = str(a1)
    marcas_mes = {m: MESES[m - 1][0] for m in range(1, 13)}  # E F M A M J J A S O N D
    ultimo = clima.iloc[-1]
    return html.Aside(className="lateral", children=[
        dcc.Link([icono("volver"), "Volver a la portada"], href="/", className="lateral-volver"),
        html.Div(className="marca", children=[html.Span("ICM", className="marca-sigla"),
                                              html.Span("Índices climáticos mensuales", className="marca-nombre")]),
        html.Div(className="seleccion", children=[html.Div(id="clima-lateral-anio", className="seleccion-anio"),
                                                  html.Div(id="clima-lateral-mes", className="seleccion-dpto")]),
        html.Div(className="controles", children=[
            html.Label([icono("indicador"), "Índice"], className="control-etiqueta"),
            dcc.RadioItems(id="clima-indice", value=list(INDICES_CLIMA)[0], className="control-radio",
                           options=[{"label": k, "value": k} for k in INDICES_CLIMA]),
            html.Label([icono("calendario"), "Año"], className="control-etiqueta"),
            dcc.Slider(id="clima-anio", min=a0, max=a1, step=1, value=int(ultimo["anio"]), marks=marcas_anio,
                       included=False, tooltip={"placement": "bottom", "always_visible": False}),
            html.Div(className="control-fila", children=[
                html.Label([icono("calendario"), "Mes"], className="control-etiqueta"),
                html.Button("▶ Reproducir", id="clima-btn-play", n_clicks=0, className="boton-play")]),
            dcc.Slider(id="clima-mes", min=1, max=12, step=1, value=int(ultimo["mes"]), marks=marcas_mes,
                       included=False),
            html.Button(f"Ir al último mes ({ultimo['etiqueta']})", id="clima-btn-ultimo",
                        n_clicks=0, className="boton-secundario")]),
        cuadro_fuente(FUENTE_CLIMA, f"{MESES[int(clima['mes'].iloc[-1]) - 1].lower()} {int(clima['anio'].iloc[-1])}",
                      "clima"),
        dcc.Interval(id="clima-intervalo", interval=700, disabled=True, n_intervals=0),
    ])


def tarjeta_clima(clave):
    cfg = INDICES_CLIMA[clave]
    return html.Div(id=f"clima-tarjeta-{clave}", n_clicks=0, className="clima-tarjeta", children=[
        html.Div(className="clima-tarjeta-cabeza", children=[
            html.Span(icono("ola"), className="kpi-icono"),
            html.Div([html.Span(clave, className="clima-sigla"),
                      html.Span(cfg["nombre"], className="clima-nombre")])]),
        dcc.Graph(id=f"clima-graf-{clave}", config={"displayModeBar": False, "staticPlot": True},
                  style={"height": "170px"}),
        html.P(id=f"clima-valor-{clave}", className="clima-valor"),
        html.Div(id=f"clima-estado-{clave}", className="clima-estado"),
        html.Div(id=f"clima-delta-{clave}", className="kpi-delta clima-delta"),
    ])


def tabla_criterio(clave):
    cfg = INDICES_CLIMA[clave]
    segs = segmentos_clima(cfg)
    varias = len(cfg["calidas"]) > 1
    unidad = cfg.get("unidad", "")
    cabecera = html.Thead(html.Tr([html.Th("Categoría"), html.Th("Magnitud" if varias else ""),
                                   html.Th(f"Intervalo ({unidad})" if unidad else "Intervalo")]))
    filas, anterior = [], None
    for seg in segs:
        grupo = seg["grupo"]
        filas.append(html.Tr([
            html.Td(grupo if grupo != anterior else "", className="criterio-grupo"),
            html.Td([html.Span(className="criterio-color", style={"background": seg["color"]}),
                     "" if grupo == "Neutro" or not varias else seg["magnitud"]]),
            html.Td(intervalo_texto(seg, cfg), className="num")]))
        anterior = grupo
    return html.Table(className="criterio", children=[cabecera, html.Tbody(filas)])


def criterio_con_mapa(clave):
    """Criterio a la izquierda y el mapa del índice a la derecha (si su imagen está junto a app.py)."""
    archivo = IMAGENES_CLIMA.get(clave)
    if not archivo or not os.path.exists(os.path.join(CARPETA, archivo)):
        return tabla_criterio(clave)
    mapa = html.Figure(className="criterio-mapa", children=[
        html.Img(src=f"/imagenes/{archivo}", alt=f"Mapa de la zona que mide el {clave}")])
    return html.Div(className="criterio-doble", children=[tabla_criterio(clave), mapa])


def panel_definicion():
    """Cuadro con la definición del índice y su criterio (tabla). No lleva número: no es un gráfico."""
    return html.Section(className="panel area-definicion", children=[
        html.Header(className="panel-cabecera", children=[
            html.H3([html.Span("Definición y criterio: ", className="panel-numero"),
                     html.Span(id="clima-definicion-titulo")], className="panel-titulo")]),
        html.H4("Definición", className="subtitulo-panel"),
        html.P(id="clima-definicion", className="definicion-texto"),
        html.H4("Criterio", className="subtitulo-panel"),
        html.Div(id="clima-criterio", className="criterio-contenedor"),
        html.P(FUENTE_CLIMA_CORTA, className="panel-pie")])


def crear_layout_clima(clima):
    """título · 4 tarjetas · [Definición y criterio | Gráfico 1] · [Gráfico 2 | Gráfico 3]"""
    primero, ultimo = clima["etiqueta"].iloc[0], clima["etiqueta"].iloc[-1]
    cabecera = cabecera_pagina("", "",
                               f"Cuatro índices mensuales que dicen si el mar está en condición cálida, neutra o "
                               f"fría, {primero} – {ultimo}.", prefijo="clima")
    fila_1 = html.Div(className="fila fila-2", children=[
        panel_definicion(),
        panel("clima-graf-evolucion", "", "evolucion", alto=380, numero_grafico=1, fuente=FUENTE_CLIMA_CORTA,
              nota="rojo: por encima de cero (más cálido de lo normal); azul: por debajo. Líneas punteadas: "
                   "umbrales del criterio.")])
    fila_2 = html.Div(className="fila fila-2", children=[
        panel("clima-graf-estacional", "", "estacional", alto=400, numero_grafico=2, fuente=FUENTE_CLIMA_CORTA,
              nota="cada línea es un año. Azul oscuro: el año elegido; rojo: el año con el valor más alto; "
                   "franja gris: rango neutro."),
        panel("clima-graf-calendario", "", "calendario", alto=400, numero_grafico=3, fuente=FUENTE_CLIMA_CORTA,
              nota="cada celda es un mes, con el color de su categoría.")])
    contenido = html.Main(className="contenido", children=[
        cabecera, html.Section(className="clima-tarjetas", children=[tarjeta_clima(k) for k in INDICES_CLIMA]),
        fila_1, fila_2])
    return html.Div(className="app", children=[barra_lateral_clima(clima), contenido])


# ---- 5.5 Página: Índice de Desastres (ID) ------------------------------------------------
def barra_lateral_id(base):
    anios = lista_anios(base)
    opciones = [{"label": "Todo el Perú (promedio)", "value": NACIONAL}] + [
        {"label": nombre_visible(d), "value": d} for d in sorted(base[COL_DPTO].unique())]
    marcas = {a: str(a) for a in anios if (a - anios[0]) % 5 == 0 and anios[-1] - a >= 3}
    marcas[anios[-1]] = str(anios[-1])
    return html.Aside(className="lateral", children=[
        boton_portada(), selector_indices("id"),
        html.Div(className="marca", children=[html.Span("ID", className="marca-sigla"),
                                              html.Span("Índice de Desastres", className="marca-nombre")]),
        html.Div(className="seleccion", children=[html.Div(id="id-lateral-anio", className="seleccion-anio"),
                                                  html.Div(id="id-lateral-dpto", className="seleccion-dpto")]),
        html.Div(className="controles", children=[
            html.Label([icono("mapa"), "Departamento"], className="control-etiqueta"),
            dcc.Dropdown(id="id-dpto", options=opciones, value=NACIONAL, clearable=False),
            html.Div(className="control-fila", children=[
                html.Label([icono("calendario"), "Año"], className="control-etiqueta"),
                html.Button("▶ Reproducir", id="id-btn-play", n_clicks=0, className="boton-play")]),
            dcc.Slider(id="id-anio", min=anios[0], max=anios[-1], step=1, value=anios[-1], marks=marcas,
                       included=False, tooltip={"placement": "bottom", "always_visible": False}),
            html.Label([icono("indicador"), "Indicador"], className="control-etiqueta"),
            dcc.RadioItems(id="id-indicador", value=COL_ID, className="control-radio",
                           options=[{"label": v["corto"], "value": k} for k, v in INDICADORES_ID.items()]),
            html.Button(f"Volver a Perú, {anios[-1]}", id="id-btn-reiniciar", n_clicks=0,
                        className="boton-secundario")]),
        cuadro_fuente(FUENTE_ID, str(anios[-1]), "id"),
        dcc.Interval(id="id-intervalo", interval=MS_POR_ANIO, disabled=True, n_intervals=0),
    ])


def tarjeta_media_luna(id_base, sigla, nombre, nombre_icono="medidor", alto=140, destacada=False, color=None):
    """Tarjeta con velocímetro en media luna (como las de los índices climáticos). Al hacer clic se elige
    ese indicador y la tarjeta se enmarca, igual que en los índices climáticos.
    ids: <id_base> (tarjeta), <id_base>-titulo, <id_base>-graf, <id_base>-valor, <id_base>-nota"""
    estilo = {"borderTop": f"4px solid {color}"} if color else {}
    return html.Div(id=id_base, n_clicks=0, className="kpi-luna" + (" activa" if destacada else ""),
                    style=estilo, children=[
        html.Div(className="clima-tarjeta-cabeza", children=[
            html.Span(icono(nombre_icono), className="kpi-icono",
                      style={"background": hex_a_rgba(color, 0.14), "color": color} if color else {}),
            html.Div([html.Span(sigla, id=f"{id_base}-titulo", className="clima-sigla"),
                      html.Span(nombre, className="clima-nombre")])]),
        dcc.Graph(id=f"{id_base}-graf", config={"displayModeBar": False, "staticPlot": True},
                  style={"height": f"{alto}px"}),
        html.P(id=f"{id_base}-valor", className="clima-valor"),
        html.Div(id=f"{id_base}-nota", className="kpi-delta clima-delta")])


def fila_kpis_id():
    """ID · frecuencia de los desastres · severidad de los daños y, a su lado, sus 4 pilares (todos en media luna)."""
    principal = tarjeta_media_luna("id-kpi-0", "ID", "Índice de Desastres (0 a 10)", "medidor", destacada=True)
    frecuencia = tarjeta_media_luna("id-kpi-1", "Frecuencia", "De los desastres (0 a 1)", "alerta")
    severidad = tarjeta_media_luna("id-kpi-2", "Severidad", "De los daños (0 a 1)", "casa")
    pilares = [html.Div(className="kpi-pilar", style={"borderLeft": f"4px solid {p['color']}"}, children=[
                   html.Div(className="kpi-pilar-cabeza", children=[
                       html.Span(icono(p["icono"]), className="kpi-pilar-icono", style={"color": p["color"]}),
                       html.Span(p["tarjeta"], className="kpi-pilar-nombre")]),
                   html.Div(id=f"id-kpi-{i}-valor", className="kpi-pilar-valor"),
                   html.Div(id=f"id-kpi-{i}-nota", className="kpi-pilar-nota")])
               for i, p in enumerate(PILARES.values(), start=3)]
    return html.Div(className="bloque-kpis", children=[
        html.Section(className="kpis-4", children=[   # mismo tamaño que las tarjetas del INFORM Risk
            principal, frecuencia, severidad,
            html.Div(className="kpi-pilares", children=[
                html.P("Pilares de la severidad", className="kpi-pilares-titulo")] + pilares)]),
        html.P([html.Strong("Nota: "), NOTA_ESCALAS_ID, " Los colores son los cuartiles de los departamentos en el año."],
               className="nota-escala")])


def crear_layout_id(base):
    """título + definición · ID, frecuencia y severidad (con sus pilares) · [G1 ranking | G2 mapa]
       · [G3 evolución | G4 relación] · [G5 mapa de calor]"""
    cabecera = cabecera_pagina("", "Índice de Desastres (ID)", DEFINICION_ID)
    fila_1 = html.Div(className="fila fila-2", children=[
        panel("id-graf-1", "", "id-1", alto=470, numero_grafico=1, fuente=FUENTE_ID),
        panel("id-graf-2", "", "id-2", alto=470, numero_grafico=2, fuente=FUENTE_ID)])
    fila_2 = html.Div(className="fila fila-2", children=[
        panel("id-graf-3", "", "id-3", alto=420, numero_grafico=3, fuente=FUENTE_ID),
        panel("id-graf-4", "", "id-4", alto=420, numero_grafico=4, fuente=FUENTE_ID,
              nota="cada burbuja es un departamento; su tamaño es el ID y su color, el cuartil. Las curvas "
                   "punteadas unen puntos con el mismo ID.")])
    fila_3 = html.Div(className="fila", children=[
        panel("id-graf-5", "", "id-5", alto=580, numero_grafico=5, fuente=FUENTE_ID)])
    contenido = html.Main(className="contenido", children=[cabecera, fila_kpis_id(), fila_1, fila_2, fila_3])
    return html.Div(className="app", children=[barra_lateral_id(base), contenido])


# ---- 5.6 Página: INFORM Risk --------------------------------------------------------------
def barra_lateral_inform(inform):
    paises = sorted(((iso, n) for iso, n in PAISES_INFORM.items() if iso in inform.index), key=lambda x: x[1])
    return html.Aside(className="lateral", children=[
        boton_portada(), selector_indices("inform"),
        html.Div(className="marca", children=[html.Span("IR", className="marca-sigla"),
                                              html.Span("Índice INFORM Risk", className="marca-nombre")]),
        html.Div(className="seleccion", children=[html.Div(id="inf-lateral-pais", className="seleccion-pais"),
                                                  html.Div(str(ANIO_INFORM), className="seleccion-dpto")]),
        html.Div(className="controles", children=[
            html.Label([icono("mapa"), "País"], className="control-etiqueta"),
            dcc.Dropdown(id="inf-pais", options=[{"label": n, "value": iso} for iso, n in paises],
                         value=PAIS_INICIAL_INFORM, clearable=False),
            html.Label([icono("indicador"), "Indicador"], className="control-etiqueta"),
            dcc.RadioItems(id="inf-indicador", value="INFORM RISK", className="control-radio",
                           options=[{"label": v, "value": k} for k, v in INDICADORES_INFORM.items()]),
            html.Button(f"Volver a {PAISES_INFORM[PAIS_INICIAL_INFORM]}", id="inf-btn-reiniciar", n_clicks=0,
                        className="boton-secundario")]),
        cuadro_fuente(FUENTE_INFORM, f"Edición {ANIO_INFORM}", "inform"),
    ])


def tarjetas_inform():
    """INFORM Risk y al lado sus 3 componentes, todos en media luna (0 a 10)."""
    tarjetas = [tarjeta_media_luna("inf-kpi-0", "INFORM Risk", "Riesgo de crisis y desastres (0 a 10)", "escudo",
                                   destacada=True)]
    for i, (col, (texto, color)) in enumerate(DIMENSIONES_INFORM.items(), start=1):
        tarjetas.append(tarjeta_media_luna(f"inf-kpi-{i}", texto, "Componente (0 a 10)",
                                           {1: "alerta", 2: "casa", 3: "escudo"}[i], color=color))
    return html.Div(className="bloque-kpis", children=[
        html.Section(className="kpis-4", children=tarjetas),
        html.P([html.Strong("Nota: "), "el INFORM Risk y sus tres componentes van de 0 a 10; a mayor valor, mayor "
                "riesgo. Los colores son las clases de riesgo del INFORM."], className="nota-escala")])


def crear_layout_inform(inform):
    """título + definición · INFORM Risk y sus 3 componentes · [G1 ranking | G2 mapa] · [G3 grupos | G4 componentes]"""
    cabecera = cabecera_pagina("", "Índice INFORM Risk", DEFINICION_INFORM)

    def grafico(n, alto, nota=None):
        return panel(f"inf-graf-{n}", "", f"inf-{n}", alto=alto, numero_grafico=n, fuente=FUENTE_INFORM, nota=nota)

    nota_21 = ("21 países: no se incluyen Puerto Rico e Islas Caimán (no tienen puntaje INFORM) ni Jamaica, "
               "Belice y Surinam.")
    fila_1 = html.Div(className="fila fila-2", children=[grafico(1, 460, nota_21), grafico(2, 460)])
    fila_2 = html.Div(className="fila fila-2", children=[
        grafico(3, 400, "INFORM 2026 clasifica al Perú (4,9) en la categoría «Medium» (Medio)."),
        grafico(4, 400, "a mayor puntaje, mayor riesgo en los tres componentes.")])
    contenido = html.Main(className="contenido", children=[cabecera, tarjetas_inform(), fila_1, fila_2])
    return html.Div(className="app", children=[barra_lateral_inform(inform), contenido])


# ---- 5.7 Página: América Latina ------------------------------------------------------------
def barra_lateral_latam(latam):
    anios = latam["eventos"]["anio"]
    a0, a1 = int(anios.min()), int(anios.max())
    marcas = {a: str(a) for a in range(a0, a1 + 1) if (a - a0) % 10 == 0 and a1 - a >= 8}
    marcas[a1] = str(a1)
    paises = sorted(latam["eventos"]["pais"].unique())
    return html.Aside(className="lateral", children=[
        boton_portada(),
        html.Div(className="marca", children=[html.Span("LAT", className="marca-sigla"),
                                              html.Span("Estadísticas de América Latina", className="marca-nombre")]),
        html.Div(className="seleccion", children=[html.Div(id="latam-lateral-pais", className="seleccion-pais"),
                                                  html.Div(id="latam-lateral-periodo", className="seleccion-dpto")]),
        html.Div(className="controles", children=[
            html.Label([icono("mapa"), "País"], className="control-etiqueta"),
            dcc.Dropdown(id="latam-pais", options=[{"label": p, "value": p} for p in paises],
                         value=PAIS_INICIAL, clearable=False),
            html.Label([icono("calendario"), "Periodo"], className="control-etiqueta"),
            dcc.RangeSlider(id="latam-periodo", min=a0, max=a1, step=1, value=[a0, a1], marks=marcas,
                            allowCross=False, tooltip={"placement": "bottom", "always_visible": False}),
            html.Label([icono("indicador"), "Indicador"], className="control-etiqueta"),
            dcc.RadioItems(id="latam-indicador", value="eventos", className="control-radio control-radio-grande",
                           options=[{"label": v, "value": k} for k, v in INDICADORES_LATAM.items()]),
            html.Button(f"Volver a {PAIS_INICIAL}, {a0}-{a1}", id="latam-btn-reiniciar", n_clicks=0,
                        className="boton-secundario")]),
        cuadro_fuente(FUENTE_LATAM, f"{a1} (costos hasta {ULTIMO_ANIO_COSTO})", "latam"),
    ])


def tarjetas_latam():
    """6 tarjetas: el total y los 5 tipos de desastre (sus textos cambian con el indicador)."""
    tarjetas = [tarjeta_kpi("latam-kpi-0", "alerta", destacada=True)]
    for i, sub in enumerate(ORDEN_SUBGRUPOS_PAIS, start=1):
        tarjetas.append(tarjeta_kpi(f"latam-kpi-{i}", ICONOS_TIPO[sub], color=COLORES_TIPO[sub]))
    return html.Section(className="kpis-6", children=tarjetas)


def crear_layout_latam(latam):
    """título · 6 tarjetas · [G1 ranking | G2 mapa] · [G3 periodos o correlación | G4 % por tipo]
       · [G5 país por tipo y subtipo | G6 país año por año]"""
    cabecera = cabecera_pagina(prefijo="latam")

    def grafico(n, alto):
        return panel(f"latam-graf-{n}", "", f"latam-{n}", alto=alto, numero_grafico=n, fuente=FUENTE_LATAM,
                     nota_variable=(n == 3))

    fila_1 = html.Div(className="fila fila-2", children=[grafico(1, 500), grafico(2, 500)])
    fila_2 = html.Div(className="fila fila-2", children=[grafico(3, 380), grafico(4, 380)])
    fila_3 = html.Div(className="fila fila-2", children=[grafico(5, 420), grafico(6, 420)])
    contenido = html.Main(className="contenido", children=[
        cabecera, tarjetas_latam(), fila_1, fila_2, fila_3,
        html.Footer(className="pie", children=[html.P(
            "Fuente: EM-DAT (archivo EMDAT_LATAM.xlsx). Costos ajustados por inflación; el % del PBI compara los "
            "daños acumulados del periodo con el PBI del último año disponible. Hay costos hasta 2025.")]),
    ])
    return html.Div(className="app", children=[barra_lateral_latam(latam), contenido])


# ---- 5.8 Página: Estimación de costos (simulador) ------------------------------------------
def barra_lateral_costos(costos):
    sectores = list(costos["modelos"])
    return html.Aside(className="lateral", children=[
        boton_portada(),
        html.Div(className="marca", children=[html.Span("S/", className="marca-sigla"),
                                              html.Span("Estimación de costos", className="marca-nombre")]),
        html.Div(className="seleccion", children=[html.Div(id="costos-lateral-monto", className="seleccion-pais seleccion-monto"),
                                                  html.Div(id="costos-lateral-texto", className="seleccion-dpto")]),
        html.Div(className="controles", children=[
            html.Label([icono("casa"), "Sector"], className="control-etiqueta"),
            dcc.RadioItems(id="costos-sector", value=SECTOR_INICIAL, className="control-radio",
                           options=[{"label": "Todos los sectores" if s == "Total" else s, "value": s} for s in sectores]),
            html.Label([icono("escudo"), "Supuesto"], className="control-etiqueta"),
            dcc.Checklist(id="costos-tope", value=["tope"], className="control-radio",
                          options=[{"label": "Limitar cada mes al máximo ICEN ya observado (piso)", "value": "tope"}]),
            html.Button("Volver al ICEN del Excel", id="costos-btn-reiniciar", n_clicks=0, className="boton-secundario")]),
        cuadro_fuente(FUENTE_COSTOS, f"SINPAD a {mes_texto(costos['info']['panel_hasta'])}", "costos",
                      nota=f"Montos en millones de soles de {mes_texto(costos['info']['mes_base_soles'])}."),
    ])


def control_mes(i, periodo, costos):
    """Casilla de un mes: escribe el ICEN; abajo, el máximo observado, el aviso y el costo del mes."""
    return html.Div(id=f"costos-mes-{i}", className="mes-control", children=[
        html.P(mes_corto(periodo), className="mes-nombre"),
        html.Div(className="mes-entrada", children=[
            dcc.Input(id=f"costos-icen-{i}", type="number", value=costos["inicial"][periodo], step=0.1,
                      min=ICEN_MIN, max=ICEN_MAX, debounce=False, className="entrada-icen"),
            html.Span("°C", className="entrada-unidad")]),
        html.P(f"Máx. observado: {numero(costos['maximos'][periodo], 2)}", className="mes-maximo"),
        html.Div(id=f"costos-icen-{i}-aviso", className="mes-aviso"),
        html.P(id=f"costos-icen-{i}-costo", className="mes-costo")])


def cifra(etiqueta, valor, nota, clase):
    """Monto grande en soles: hasta 999 en millones; desde 1.000, en miles de millones."""
    grande = abs(valor) >= 1000
    return html.Div(className=f"cifra cifra-{clase}", children=[
        html.P(etiqueta, className="cifra-etiqueta"),
        html.P([html.Span("S/ ", className="cifra-moneda"), numero(valor / 1000, 1) if grande else numero(valor, 0)],
               className="cifra-valor"),
        html.P("mil millones" if grande else "millones", className="cifra-unidad"),
        html.P(nota, className="cifra-nota")])


def bloque_resultado(res, res_otro, tope):
    """Temporada normal + efecto del FEN = costo total (y la cifra del otro supuesto, para comparar)."""
    otro = "Sin límite" if tope else "Con el límite de lo observado (piso)"
    return html.Div(className="ecuacion", children=[
        cifra("Temporada normal", res["normal"], "Si el ICEN fuera 0 todos los meses", "normal"),
        html.Span("+", className="ecuacion-signo"),
        cifra("Efecto del FEN", res["fen"],
              f"Rango probable: {monto(res['fen_p10'])} a {monto(res['fen_p90'])} · "
              f"{otro}: {monto(res_otro['fen'])}", "fen"),
        html.Span("=", className="ecuacion-signo"),
        cifra("Costo total esperado", res["total"], f"Daños de {mes_corto(res['horizonte'][0])} a "
                                                     f"{mes_corto(res['horizonte'][-1])}", "total")])


def pasos_metodologia(info):
    """¿Cómo se estimó? Cuatro pasos en palabras simples."""
    pasos = [
        ("Daños en soles", "moneda",
         f"Los registros del SINPAD por lluvias y sequías (2003-2025) se valorizan como cantidad dañada × costo "
         f"unitario de reposición, en soles de {mes_texto(info['mes_base_soles'])}."),
        ("Modelo", "indicador",
         f"Regresión de Poisson (PPML) con {info['unidades']} zonas (departamento × región natural), mes a mes: mide "
         f"cuánto sube el costo cuando sube el ICEN en cada macrozona (archivo fen_motor.py)."),
        ("Validación", "escudo",
         "Se usa la forma de la curva que mejor predice las temporadas que se dejan fuera del cálculo."),
        ("Simulación", "tendencia",
         f"Con tu ICEN, el modelo calcula cada zona y mes, y lo compara con una temporada normal (ICEN = 0). "
         f"El rango sale de {SORTEOS_FEN} sorteos de los coeficientes."),
    ]
    return html.Div(className="pasos", children=[
        html.Div(className="paso", children=[
            html.Div(className="paso-cabeza", children=[html.Span(str(i), className="paso-numero"), html.H4(titulo)]),
            html.P(texto)]) for i, (titulo, ic, texto) in enumerate(pasos, start=1)])


def crear_layout_costos(costos):
    """título · simulador (ICEN por mes + resultado) · [G1 costo por mes | G2 curva del ICEN]
       · [G3 probabilidad | G4 departamentos] · G5 temporadas pasadas · ¿cómo se estimó?"""
    info, periodos = costos["info"], costos["periodos"]
    horizonte = f"{mes_corto(periodos[0])} – {mes_corto(periodos[-1])}"
    unidad = f"(Millones de S/ de {mes_texto(info['mes_base_soles'])})"
    cabecera = cabecera_pagina("", "Estimación de costos de desastres naturales", DEFINICION_COSTOS)
    en_excel = costos["en_supuestos"] or [0, len(periodos) - 1]
    simulador = html.Section(className="panel panel-resultado", children=[
        html.Header(className="panel-cabecera", children=[
            html.H3("Escribe el ICEN proyectado de cada mes", className="panel-titulo"),
            html.P("(°C. Empieza con la hoja «supuestos_proyeccion» del Excel; los meses sin valor empiezan en 0.)",
                   className="panel-unidad")]),
        html.Div(className="simulador-herramientas", children=[
            html.Div(className="herramienta herramienta-periodo", children=[
                html.Label([icono("calendario"), "Meses que se suman"], className="control-etiqueta"),
                dcc.RangeSlider(id="costos-horizonte", min=0, max=len(periodos) - 1, step=1,
                                value=[min(en_excel), max(en_excel)], allowCross=False,
                                marks={k: mes_corto(p).replace(' 20', ' ') for k, p in enumerate(periodos) if k % 3 == 0 or k == len(periodos) - 1}),
                html.P(id="costos-horizonte-texto", className="herramienta-texto")]),
            html.Div(className="herramienta", children=[
                html.Label([icono("ola"), "Mismo ICEN para todo el periodo"], className="control-etiqueta"),
                html.Div(className="herramienta-fila", children=[
                    dcc.Input(id="costos-todos", type="number", value=2.0, step=0.1, min=ICEN_MIN, max=ICEN_MAX,
                              className="entrada-icen entrada-chica"),
                    html.Span("°C", className="entrada-unidad"),
                    html.Button("Aplicar", id="costos-btn-aplicar", n_clicks=0, className="boton-play")])])]),
        html.Div(className="meses", children=[control_mes(i, p, costos) for i, p in enumerate(periodos)]),
        html.H4(id="costos-resultado-titulo", className="subtitulo-panel"),
        html.Div(id="costos-resultado"),
        html.P(id="costos-frase", className="resultado-frase")])
    selector_mes = html.Div(className="selector-mes", children=[
        html.Span("Mes:", className="selector-mes-etiqueta"),
        dcc.Dropdown(id="costos-mes-curva", value=periodos[0], clearable=False, className="selector-mes-lista",
                     options=[{"label": mes_texto(p).capitalize(), "value": p} for p in periodos])])
    fila_1 = html.Div(className="fila fila-2", children=[
        panel("costos-graf-1", "", "costos-1", alto=380, numero_grafico=1, unidad=unidad, fuente=FUENTE_COSTOS),
        panel("costos-graf-2", "", "costos-2", alto=340, numero_grafico=2, unidad=unidad, fuente=FUENTE_COSTOS,
              leyenda=selector_mes)])
    fila_2 = html.Div(className="fila fila-2", children=[
        panel("costos-graf-3", "", "costos-3", alto=360, numero_grafico=3, unidad="(Probabilidad acumulada)",
              fuente=FUENTE_COSTOS),
        panel("costos-graf-4", "", "costos-4", alto=360, numero_grafico=4, unidad=unidad, fuente=FUENTE_COSTOS)])
    fila_3 = html.Div(className="fila", children=[
        panel("costos-graf-5", "", "costos-5", alto=320, numero_grafico=5, unidad=unidad, fuente=FUENTE_COSTOS,
              nota="temporadas pasadas (octubre a septiembre): costo observado en los mismos meses del año que el "
                   "periodo elegido, en soles de hoy.")])
    metodologia = html.Section(className="panel", children=[
        html.Header(className="panel-cabecera", children=[html.H3("¿Cómo se estimó?", className="panel-titulo")]),
        pasos_metodologia(info)])
    aviso = html.P(className="aviso-obra", children=[
        html.Strong("Tablero en construcción. "), "Los resultados son preliminares y pueden cambiar."])
    contenido = html.Main(className="contenido", children=[aviso, cabecera, simulador, fila_1, fila_2, fila_3,
                                                           metodologia])
    return html.Div(className="app", children=[barra_lateral_costos(costos), contenido])


# ---- 5.9 Página: Pronóstico climático -------------------------------------------------------------
def barra_lateral_pronostico(pron, dia=None):
    fechas = pron["fechas"]
    valores = [f.strftime("%Y-%m-%d") for f in fechas]
    dia = dia if dia in valores else valores[0]
    dptos = sorted(pron["datos"]["dpto"].unique())
    return html.Aside(className="lateral", children=[
        boton_portada(),
        html.Div(className="marca", children=[html.Span("PC", className="marca-sigla"),
                                              html.Span("Pronóstico climático", className="marca-nombre")]),
        html.Div(className="seleccion", children=[html.Div(id="pron-lateral-dia", className="seleccion-pais"),
                                                  html.Div(id="pron-lateral-lugar", className="seleccion-dpto")]),
        html.Div(className="controles", children=[
            html.Div(className="paso-bloque paso-1", children=[
                html.Label([html.Span("1", className="paso-num"), "Día del pronóstico"], className="control-etiqueta"),
                dcc.RadioItems(id="pron-dia", value=dia, className="control-radio",
                               options=[{"label": dia_largo(f).capitalize(), "value": v}
                                        for f, v in zip(fechas, valores)])]),
            html.Div(className="paso-bloque paso-2", children=[
                html.Label([html.Span("2", className="paso-num"), "Ámbito geográfico"], className="control-etiqueta"),
                dcc.Dropdown(id="pron-dpto", value=NACIONAL, clearable=False,
                             options=[{"label": "Todo el Perú", "value": NACIONAL}]
                                     + [{"label": nombre_visible(d), "value": d} for d in dptos])]),
            html.Button("Restablecer ámbito nacional", id="pron-btn-reiniciar", n_clicks=0,
                        className="boton-secundario")]),
        html.P("Al seleccionar una provincia en el mapa, el tablero se acota a su departamento; una segunda selección "
               "restablece el ámbito nacional.", className="lateral-ayuda"),
        cuadro_fuente(FUENTE_PRONOSTICO, f"Pronóstico hasta el {dia_largo(fechas[-1])}", "pronostico",
                      actualizado=pron["actualizado"]),
    ])


def cabecera_pronostico(pron):
    """Banda azul: lugar y día, un resumen en una frase y la fecha de actualización."""
    estado = html.Div(className="pron-hero-estado", children=[
        html.Span(className="pron-punto"),
        html.Div([html.Strong(f"Actualizado al {str(pron['actualizado']).split(' ')[0]}"),
                  html.Span("Fuente: SENAMHI")])])
    return html.Header(className="pron-hero", children=[
        html.Div(className="pron-hero-texto", children=[
            html.P([icono("nube"), "Pronóstico climático · SENAMHI"], className="pron-hero-antetitulo"),
            html.H1(id="pron-titulo"),
            html.P(id="pron-sub", className="pron-hero-sub")]),
        estado])


def tarjeta_pronostico(clave):
    """Tarjeta de arriba (número de distritos); también es un botón: al hacer clic, el mapa muestra ese tema."""
    titulo, nombre_icono, color, _ = TARJETAS_PRONOSTICO[clave]
    return html.Div(id=f"pron-kpi-{clave}", n_clicks=0, className="kpi kpi-boton",
                    style={"borderTop": f"4px solid {color}"}, children=[
        html.Div(className="kpi-cabeza", children=[
            html.Span(icono(nombre_icono), className="kpi-icono",
                      style={"background": hex_a_rgba(color, 0.14), "color": color}),
            html.Span(titulo, className="kpi-titulo")]),
        html.Div(id=f"pron-kpi-{clave}-valor", className="kpi-valor"),
        html.Div(id=f"pron-kpi-{clave}-nota", className="kpi-delta"),
        html.Span(["Mostrar en el mapa", icono("flecha")], className="kpi-ver")])


def botones_pronostico(modo="lluvia"):
    """Los botones grandes que cambian lo que muestran el mapa, el detalle y los gráficos."""
    return html.Div(className="pildoras-fila", children=[
        html.Span("Indicador del mapa:", className="pildoras-etiqueta"),
        dcc.RadioItems(id="pron-modo", value=modo if modo in MODOS_PRONOSTICO else "lluvia", className="pildoras",
                       inline=True,
                       options=[{"label": html.Span([icono(cfg["icono"]), cfg["boton"]], className="pildora"),
                                 "value": k} for k, cfg in MODOS_PRONOSTICO.items()])])


def crear_layout_pronostico(pron, modo=None, dia=None):
    """banda azul · 4 tarjetas-botón · [G1 mapa | detalle por distrito] · [G2 próximos días | G3 barras]
    modo y dia: vista inicial (llegan en el enlace, por ejemplo desde una alerta de la portada)."""
    nota_mapa = ("cada provincia se clasifica según la localidad con la condición pronosticada más extrema; en gris, "
                 "sin precipitación o sin temperaturas extremas; en blanco, provincias sin información.")
    if pron["sin_mapa"]:
        nota_mapa += f" {len(pron['sin_mapa'])} localidades no georreferenciadas se incluyen solo en el detalle."
    detalle = html.Section(className="panel area-pron-detalle", children=[
        html.Header(className="panel-cabecera", children=[
            html.H3([html.Span("Detalle: ", className="panel-numero"),
                     html.Span(id="pron-tabla-titulo")], className="panel-titulo"),
            html.P(id="pron-tabla-unidad", className="panel-unidad")]),
        html.Div(className="tabla-herramientas", children=[html.Span(id="pron-tabla-conteo", className="tabla-conteo")]),
        html.Div(id="pron-tabla", className="tabla-scroll"),
        html.P(FUENTE_PRONOSTICO, className="panel-pie")])
    fila_1 = html.Div(className="fila fila-2", children=[
        panel("pron-graf-1", "", "pron-1", alto=620, numero_grafico=1, nota=nota_mapa, fuente=FUENTE_PRONOSTICO,
              leyenda=botones_pronostico(modo)), detalle])
    fila_2 = html.Div(className="fila fila-2", children=[
        panel("pron-graf-2", "", "pron-2", alto=520, numero_grafico=2, fuente=FUENTE_PRONOSTICO,
              nota="la franja azul señala el día seleccionado."),
        panel("pron-graf-3", "", "pron-3", alto=520, numero_grafico=3, fuente=FUENTE_PRONOSTICO)])
    contenido = html.Main(className="contenido", children=[
        cabecera_pronostico(pron),
        html.Section(className="kpis-4", children=[tarjeta_pronostico(k) for k in TARJETAS_PRONOSTICO]),
        fila_1, fila_2])
    return html.Div(className="app", children=[barra_lateral_pronostico(pron, dia), contenido])


def chip(texto, color):
    return html.Span(texto, className="tabla-chip", style={"background": color, "color": texto_sobre(color),
                                                           "boxShadow": "inset 0 0 0 1px rgba(15,47,80,.12)"})


def tabla_distritos(d, modo):
    """Al lado del mapa: departamento, provincia y distrito, del más al menos afectado según el botón.
    Con «Precipitaciones» salen solo los distritos con lluvia; con «Temperaturas», los de temperatura alta o baja."""
    cfg = MODOS_PRONOSTICO[modo]
    col = f"c_{modo}"
    t = por_distrito(d)
    if cfg["neutra"] is not None:
        t = t[t[col] != cfg["neutra"]]
    if modo == "temperatura":   # de la temperatura más alta a la más baja
        t = t.assign(valor=np.where(t[col] >= 3, t["tmax"], t["tmin"]))
        t = t.sort_values(["valor", "tmax"], ascending=False)
    else:
        t = t.sort_values([col, "tmax"], ascending=False)
    if t.empty:
        return html.P("Ningún distrito cumple la condición seleccionada.", className="tabla-vacia"), 0
    filas = []
    for _, r in t.head(400).iterrows():
        _, color, corto = cfg["clases"][int(r[col])]
        if modo == "temperatura":   # la etiqueta dice la temperatura: máxima si es alta; mínima si es baja
            alta = int(r[col]) >= 3
            corto = f"{int(r['tmax'] if alta else r['tmin'])} °C {'máx.' if alta else 'mín.'}"
        filas.append(html.Tr([
            html.Td(nombre_visible(r["dpto"])),
            html.Td(r["provincia"] or "—"),
            html.Td(html.Div(className="tabla-lugar", children=[
                html.Span(className="tabla-punto", style={"background": color}), html.Strong(r["distrito"])])),
            html.Td(chip(corto, color)),
            html.Td([html.Span(f"{int(r['tmax'])}°", className="temp temp-max"),
                     html.Span(f"{int(r['tmin'])}°", className="temp temp-min")], className="num temps")]))
    cabecera = html.Thead(html.Tr([html.Th("Departamento"), html.Th("Provincia"), html.Th("Distrito"),
                                   html.Th(cfg["columna"]), html.Th("Máx. / Mín.")]))
    return html.Table(className="tabla-pronostico", children=[cabecera, html.Tbody(filas)]), len(t)



# ---- 5.10 Página: Seguimiento del dengue ------------------------------------------------------------------
TARJETAS_DENGUE = {   # clave: (ícono, color)
    "casos": ("virus", ROJO_DENGUE),
    "defunciones": ("alerta", "#6B0A0A"),
    "recientes": ("calendario", AZUL_DENGUE),
    "tasa": ("mapa", "#0b3a66"),
}
POB_DENGUE = POB_DENGUE_TXT
MESES_LARGOS = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "setiembre", "octubre",
                "noviembre", "diciembre"]


def fecha_larga(fecha):
    """2026-11-21 -> '21 de noviembre de 2026'"""
    return f"{fecha.day} de {MESES_LARGOS[fecha.month - 1]} de {fecha.year}"


def fecha_datos(den):
    """Fecha de corte de la sala diaria; con solo la semanal, el último día con datos (fin de la última semana)."""
    if den.get("fecha_corte") is not None:
        return den["fecha_corte"]
    return den["fin_se"] if not pd.isna(den["fin_se"]) else inicio_se(den["anio"], den["se"]) + pd.Timedelta(days=6)


def barra_lateral_dengue(den, indicador=None):
    """Filtros, en el orden en que se usan: indicador, desagregación del mapa y ámbito geográfico."""
    hasta = fecha_datos(den)
    pildoras = lambda id_, opciones, valor: dcc.RadioItems(
        id=id_, value=valor, inline=True, className="pildoras pildoras-chicas",
        options=[{"label": html.Span([icono(ic), nombre], className="pildora"), "value": k}
                 for k, (nombre, ic) in opciones.items()])
    return html.Aside(className="lateral", children=[
        boton_portada(),
        html.Div(className="marca", children=[html.Span("DE", className="marca-sigla"),
                                              html.Span("Seguimiento del dengue", className="marca-nombre")]),
        html.Div(className="seleccion", children=[html.Div(fecha_corta(hasta, False), className="seleccion-pais"),
                                                  html.Div(id="dengue-lateral-lugar", className="seleccion-dpto")]),
        html.Div(className="controles", children=[
            html.Div(className="paso-bloque paso-1", children=[
                html.Label([html.Span("1", className="paso-num"), "Indicador"], className="control-etiqueta"),
                pildoras("dengue-indicador", INDICADORES_DENGUE,
                         indicador if indicador in INDICADORES_DENGUE else "casos")]),
            html.Div(className="paso-bloque paso-2", children=[
                html.Label([html.Span("2", className="paso-num"), "Nivel de desagregación"],
                           className="control-etiqueta"),
                pildoras("dengue-nivel", {k: v for k, v in NIVELES_MAPA_DENGUE.items()
                                          if k == "division" or not den["distritos"].empty}, "division")]),
            html.Div(className="paso-bloque paso-3", children=[
                html.Label([html.Span("3", className="paso-num"), "Ámbito geográfico"], className="control-etiqueta"),
                dcc.Dropdown(id="dengue-dpto", value=den["nacional"], clearable=False,
                             options=[{"label": etiqueta_ambito(a, den["nacional"]), "value": a} for a in den["ambitos"]]),
                dcc.Dropdown(id="dengue-prov", value=None, placeholder="Todas las provincias", disabled=True,
                             className="control-siguiente"),
                dcc.Dropdown(id="dengue-dist", value=None, placeholder="Todos los distritos", disabled=True,
                             className="control-siguiente")]),
            html.Button("Restablecer ámbito nacional", id="dengue-btn-reiniciar", n_clicks=0,
                        className="boton-secundario")]),
        html.P("La selección de un departamento muestra sus provincias; la de una provincia, sus distritos; y la de un "
               "distrito, únicamente ese distrito. La selección también puede realizarse desde el mapa.",
               className="lateral-ayuda"),
        cuadro_fuente(FUENTE_DENGUE_DIARIO if den.get("diaria") else FUENTE_DENGUE, f"Al {hasta:%d/%m/%Y}", "dengue",
                      actualizado=den["actualizacion"],
                      nota=(f"Provincias y distritos: Sala situacional de enfermedades metaxénicas (semanal), datos al "
                            f"{den['fin_distritos']:%d/%m/%Y}." if den.get("fin_distritos") is not None else None)),
    ])


def cabecera_dengue(den):
    """Banda azul: lugar y fecha, y una frase con los casos diagnosticados y las defunciones."""
    return html.Header(className="pron-hero", children=[
        html.Div(className="pron-hero-texto", children=[
            html.P([icono("virus"), "Dengue · Sala situacional del Ministerio de Salud"], className="pron-hero-antetitulo"),
            html.H1(id="dengue-titulo"),
            html.P(id="dengue-sub", className="pron-hero-sub")])])


def tarjeta_dengue(clave):
    nombre_icono, color = TARJETAS_DENGUE[clave]
    return html.Div(className="kpi kpi-sinpad", style={"borderTop": f"4px solid {color}"}, children=[
        html.Div(className="kpi-cabeza", children=[
            html.Span(icono(nombre_icono), className="kpi-icono",
                      style={"background": hex_a_rgba(color, 0.14), "color": color}),
            html.Span(id=f"dengue-kpi-{clave}-titulo", className="kpi-titulo")]),
        html.Div(id=f"dengue-kpi-{clave}-valor", className="kpi-valor"),
        html.Div(id=f"dengue-kpi-{clave}-nota", className="kpi-delta")])


def crear_layout_dengue(den, indicador=None):
    """banda · 4 tarjetas · [N.º 1 evolución] · [N.º 2 mapa | N.º 3 ranking]
    indicador: vista inicial ("casos" o "defunciones"; llega en el enlace, por ejemplo desde una alerta)."""
    f = fuente_dengue(den)
    filas = [
        html.Div(className="fila", children=[
            panel("dengue-graf-1", "", "dengue-1", alto=440, numero_grafico=1, fuente=f, nota_variable=True,
                  leyenda=dcc.Store(id="dengue-scroll"))]),
        html.Div(className="fila fila-2", children=[
            panel("dengue-graf-2", "", "dengue-2", alto=640, numero_grafico=2, fuente=f, nota_variable=True),
            panel("dengue-graf-3", "", "dengue-3", alto=640, numero_grafico=3, fuente=f)]),
    ]
    contenido = html.Main(className="contenido", children=[
        cabecera_dengue(den),
        html.Section(className="kpis-4", children=[tarjeta_dengue(k) for k in TARJETAS_DENGUE])] + filas)
    return html.Div(className="app", children=[barra_lateral_dengue(den, indicador), contenido])


# ---- 5.11 Página: Emergencias (SINPAD) --------------------------------------------------------------------
TARJETAS_SINPAD = {   # clave: (título, ícono, color)
    "total": ("Emergencias registradas", "alerta", "#0b3a66"),
    "nivel": ("Emergencias de nivel 4 y 5", "medidor", COLORES_NIVEL[4]),
    "peligro": ("Peligro más frecuente", "nube", "#4A86C5"),
    "lugar": ("Departamento con más emergencias", "mapa", "#3f6488"),
}


def barra_lateral_sinpad(sin, periodo=None):
    d = sin["datos"]
    peligros = d["peligro"].value_counts().index
    periodo = periodo if periodo in PERIODOS_SINPAD else PERIODO_INICIAL_SINPAD
    opciones = opciones_periodo(sin, periodo)
    return html.Aside(className="lateral", children=[
        boton_portada(),
        html.Div(className="marca", children=[html.Span("EM", className="marca-sigla"),
                                              html.Span("Emergencias · SINPAD", className="marca-nombre")]),
        html.Div(className="seleccion", children=[html.Div(id="sin-lateral-periodo", className="seleccion-pais"),
                                                  html.Div(id="sin-lateral-lugar", className="seleccion-dpto")]),
        html.Div(className="controles", children=[
            html.Div(className="paso-bloque paso-1", children=[
                html.Label([html.Span("1", className="paso-num"), "Periodo"], className="control-etiqueta"),
                dcc.RadioItems(id="sin-periodo", value=periodo, inline=True,
                               className="pildoras pildoras-chicas",
                               options=[{"label": html.Span(n, className="pildora"), "value": k}
                                        for k, n in PERIODOS_SINPAD.items()]),
                dcc.Dropdown(id="sin-fecha", options=opciones, value=opciones[0]["value"], clearable=False)]),
            html.Div(className="paso-bloque paso-2", children=[
                html.Label([html.Span("2", className="paso-num"), "Nivel de emergencia"], className="control-etiqueta"),
                dcc.Dropdown(id="sin-nivel", multi=True, value=[], placeholder="Todos los niveles", searchable=False,
                             options=[{"label": html.Span([html.Span(className="punto-nivel", style={"background": c}),
                                                           f"Nivel {k}"], className="opcion-nivel"), "value": k}
                                      for k, c in COLORES_NIVEL.items()])]),
            html.Div(className="paso-bloque paso-3", children=[
                html.Label([html.Span("3", className="paso-num"), "Peligro principal"], className="control-etiqueta"),
                dcc.Dropdown(id="sin-peligro", multi=True, value=[], placeholder="Todos los peligros",
                             options=[{"label": p.capitalize(), "value": p} for p in peligros])]),
            html.Div(className="paso-bloque paso-4", children=[
                html.Label([html.Span("4", className="paso-num"), "Departamento"], className="control-etiqueta"),
                dcc.Dropdown(id="sin-dpto", value=NACIONAL, clearable=False,
                             options=[{"label": "Todo el Perú", "value": NACIONAL}]
                                     + [{"label": nombre_visible(x), "value": x} for x in sorted(d["dpto"].unique())])]),
            html.Button("Restablecer filtros", id="sin-btn-reiniciar", n_clicks=0, className="boton-secundario")]),
        html.P("Al seleccionar una provincia en el mapa, el tablero se acota a su departamento; una segunda selección "
               "restablece el ámbito nacional.", className="lateral-ayuda"),
        cuadro_fuente(FUENTE_SINPAD, sin["hasta"].strftime("%d/%m/%Y %H:%M"), "sinpad",
                      actualizado=sin["actualizado"]),
    ])


def cabecera_sinpad(sin):
    """Banda azul: lugar y periodo, y un resumen en una frase."""
    return html.Header(className="pron-hero", children=[
        html.Div(className="pron-hero-texto", children=[
            html.P([icono("alerta"), "Emergencias registradas · SINPAD (INDECI)"], className="pron-hero-antetitulo"),
            html.H1(id="sin-titulo"),
            html.P(id="sin-sub", className="pron-hero-sub")])])


def tarjeta_sinpad(clave):
    titulo, nombre_icono, color = TARJETAS_SINPAD[clave]
    return html.Div(className="kpi kpi-sinpad", style={"borderTop": f"4px solid {color}"}, children=[
        html.Div(className="kpi-cabeza", children=[
            html.Span(icono(nombre_icono), className="kpi-icono",
                      style={"background": hex_a_rgba(color, 0.14), "color": color}),
            html.Span(titulo, id=f"sin-kpi-{clave}-titulo", className="kpi-titulo")]),
        html.Div(id=f"sin-kpi-{clave}-valor", className="kpi-valor"),
        html.Div(id=f"sin-kpi-{clave}-nota", className="kpi-delta")])


def botones_sinpad():
    return html.Div(className="pildoras-fila", children=[
        html.Span("Indicador del mapa:", className="pildoras-etiqueta"),
        dcc.RadioItems(id="sin-modo", value="conteo", className="pildoras", inline=True,
                       options=[{"label": html.Span([icono(ic), nombre], className="pildora"), "value": k}
                                for k, (nombre, ic) in MODOS_SINPAD.items()])])


def crear_layout_sinpad(sin, periodo=None):
    """banda azul · 4 tarjetas · [G1 mapa | detalle] · [G2 peligros | G3 lugares]
    periodo: vista inicial ("dia", "semana" o "mes"; llega en el enlace, por ejemplo desde una alerta)."""
    nota_mapa = ("provincias clasificadas según las emergencias registradas en el periodo; en blanco, provincias sin "
                 "registros.")
    if sin["sin_mapa"]:
        nota_mapa += f" {sin['sin_mapa']} emergencias no georreferenciadas se incluyen solo en el detalle."
    detalle = html.Section(className="panel area-sin-detalle", children=[
        html.Header(className="panel-cabecera", children=[
            html.H3([html.Span("Detalle: ", className="panel-numero"), html.Span(id="sin-tabla-titulo")],
                    className="panel-titulo"),
            html.P("(Orden cronológico descendente)", className="panel-unidad")]),
        html.Div(className="tabla-herramientas", children=[html.Span(id="sin-tabla-conteo", className="tabla-conteo")]),
        html.Div(id="sin-tabla", className="tabla-scroll"),
        html.P(FUENTE_SINPAD, className="panel-pie")])
    fila_1 = html.Div(className="fila fila-2", children=[
        panel("sin-graf-1", "", "sin-1", alto=620, numero_grafico=1, nota=nota_mapa, fuente=FUENTE_SINPAD,
              leyenda=botones_sinpad()), detalle])
    fila_2 = html.Div(className="fila fila-2", children=[
        panel("sin-graf-2", "", "sin-2", alto=560, numero_grafico=2, fuente=FUENTE_SINPAD),
        panel("sin-graf-3", "", "sin-3", alto=560, numero_grafico=3, fuente=FUENTE_SINPAD)])
    contenido = html.Main(className="contenido", children=[
        cabecera_sinpad(sin),
        html.Section(className="kpis-4", children=[tarjeta_sinpad(k) for k in TARJETAS_SINPAD]),
        fila_1, fila_2])
    return html.Div(className="app", children=[barra_lateral_sinpad(sin, periodo), contenido])


def tabla_sinpad(d):
    """Al lado del mapa: cada emergencia, de la más reciente a la más antigua."""
    if d.empty:
        return html.P("No se registran emergencias para la selección.", className="tabla-vacia")
    filas = []
    for _, r in d.head(400).iterrows():
        color = COLORES_NIVEL.get(int(r["nivel"]), "#BDBDBD")
        filas.append(html.Tr([
            html.Td(r["fecha"].strftime("%d/%m %H:%M"), className="num sin-fecha"),
            html.Td(nombre_visible(r["dpto"])),
            html.Td(r["provincia_txt"] or "—"),
            html.Td(html.Strong(r["distrito_txt"] or "—")),
            html.Td(r["peligro_txt"]),
            html.Td(chip(nivel_nombre(int(r["nivel"])), color))]))
    cabecera = html.Thead(html.Tr([html.Th("Fecha"), html.Th("Departamento"), html.Th("Provincia"),
                                   html.Th("Distrito"), html.Th("Peligro"), html.Th("Nivel")]))
    return html.Table(className="tabla-pronostico tabla-sinpad", children=[cabecera, html.Tbody(filas)])

# ---- 5.12 Estilos CSS -----------------------------------------------------------------------
CSS = """
:root{--pacifico:#0b3a66;--pacifico-medio:#1f6fb2;--niebla:#edf3f9;--azul-suave:#e3eefa;
--superficie:#fff;--borde:#dde6f0;--tinta:#0f2f50;--tinta-2:#3f6488;--tinta-3:#6f8cab;
--rojo:#d62f2f;--azul-ppt:#0b2a5b;--sube:#c93a39;--baja:#2367b8;
--fuente:"Archivo","Segoe UI",Roboto,Helvetica,Arial,sans-serif;
--radio:16px;--espacio:18px;
--sombra:0 1px 2px rgba(11,42,91,.05),0 6px 20px rgba(11,42,91,.07);
--sombra-alta:0 2px 4px rgba(11,42,91,.06),0 14px 32px rgba(11,42,91,.12);
--Dash-Fill-Interactive-Strong:#1f6fb2;--Dash-Text-Strong:#0f2f50}
*{box-sizing:border-box}
html,body{max-width:100%;overflow-x:hidden}
body{margin:0;background:var(--niebla);color:var(--tinta);font-family:var(--fuente);font-size:15px;line-height:1.5}
h1,h2,h3,h4,p{margin:0}
.icono{display:inline-block;width:18px;height:18px;flex:none;background-color:currentColor;
-webkit-mask:var(--i) center/contain no-repeat;mask:var(--i) center/contain no-repeat}
.app{display:grid;grid-template-columns:288px minmax(0,1fr);min-height:100vh}
.contenido{padding:26px 30px 40px;display:flex;flex-direction:column;gap:var(--espacio);min-width:0}

/* Barra lateral (todos los tableros) */
.lateral{position:sticky;top:0;height:100vh;overflow-y:auto;color:#fff;
background:linear-gradient(180deg,#0b3a66 0%,#0a2f54 100%);
padding:24px 22px 22px;display:flex;flex-direction:column;gap:16px}
.lateral>*{flex-shrink:0}   /* ninguna pieza se aplasta: si no entra, la barra se desplaza */
.lateral-volver{display:flex;align-items:center;justify-content:center;gap:9px;color:#fff;font-size:15px;
font-weight:650;text-decoration:none;padding:10px 14px;border-radius:12px;background:rgba(255,255,255,.14);
border:1px solid rgba(255,255,255,.55);transition:background .2s ease}
.lateral-volver:hover{background:rgba(255,255,255,.40)}
.lateral-volver .icono{width:19px;height:19px}
.selector-indices{display:grid;grid-template-columns:1fr 1fr;gap:4px;padding:4px;border-radius:12px;
background:rgba(255,255,255,.1);border:1px solid rgba(255,255,255,.2)}
.selector-opcion{text-align:center;font-size:13px;font-weight:650;line-height:1.25;color:rgba(255,255,255,.85);
text-decoration:none;padding:8px 6px;border-radius:9px;transition:background .2s ease}
.selector-opcion:hover{background:rgba(255,255,255,.14)}
.selector-opcion.activa{background:#fff;color:var(--azul-ppt);box-shadow:0 2px 8px rgba(0,0,0,.18)}
.marca{display:flex;align-items:baseline;gap:10px}
.marca-sigla{font-weight:800;font-stretch:125%;font-size:15px;padding:2px 7px;border:1.5px solid rgba(255,255,255,.55);border-radius:6px}
.marca-nombre{font-size:13px;color:rgba(255,255,255,.78)}
.seleccion-anio{font-size:80px;line-height:.9;font-weight:800;font-stretch:125%;letter-spacing:-.035em;font-variant-numeric:tabular-nums}
.seleccion-pais{font-size:44px;line-height:1;font-weight:800;font-stretch:118%;letter-spacing:-.02em}
.seleccion-monto{font-size:32px;line-height:1.1}
.seleccion-dpto{margin-top:8px;font-size:24px;font-weight:500;color:#9fcbf2}
.controles{background:var(--superficie);color:var(--tinta);border-radius:var(--radio);padding:16px 16px 18px;
display:flex;flex-direction:column;gap:8px;box-shadow:0 8px 24px rgba(0,0,0,.18)}
.control-etiqueta{display:flex;align-items:center;gap:7px;font-size:13px;font-weight:650;color:var(--pacifico);margin-top:6px}
.control-etiqueta .icono{width:16px;height:16px;color:var(--pacifico-medio)}
.control-fila{display:flex;align-items:center;justify-content:space-between;margin-top:6px}
.control-fila .control-etiqueta{margin-top:0}
.control-radio{display:flex;flex-direction:column;gap:4px;font-size:14px}
.control-radio label{display:flex;align-items:center;gap:8px;cursor:pointer;color:var(--tinta)!important}
.control-radio input{accent-color:var(--pacifico-medio)}
.control-radio-grande{gap:6px;font-size:14.5px;font-weight:600}
.boton-play,.boton-secundario{font-family:var(--fuente);font-size:13px;font-weight:600;border-radius:999px;cursor:pointer}
.boton-play{border:0;background:var(--pacifico-medio);color:#fff;padding:5px 12px}
.boton-play:hover{background:var(--pacifico)}
.boton-secundario{margin-top:8px;border:1px solid var(--borde);background:var(--superficie);color:var(--tinta);padding:7px 14px}
.boton-secundario:hover{background:var(--niebla)}
.lateral-fuente{margin-top:auto;font-size:12.5px;line-height:1.45;color:rgba(255,255,255,.75);
border-top:1px solid rgba(255,255,255,.2);padding-top:12px}
.cuadro-fuente{border:1px solid rgba(255,255,255,.22);border-radius:10px;padding:0;overflow:hidden;
background:rgba(255,255,255,.06)}
.fuente-fila{display:grid;grid-template-columns:86px minmax(0,1fr);gap:8px;padding:7px 10px;
border-bottom:1px solid rgba(255,255,255,.14)}
.fuente-fila:last-of-type{border-bottom:0}
.fuente-etiqueta{font-size:11px;font-weight:700;letter-spacing:.03em;text-transform:uppercase;color:#9fcbf2}
.fuente-valor{font-size:12.5px;color:#fff}
.fuente-nota{padding:7px 10px;font-size:11.5px;color:rgba(255,255,255,.7);border-top:1px solid rgba(255,255,255,.14)}
.rc-slider-mark-text{font-size:11px;color:var(--tinta-3)!important}
.rc-slider-handle{border-color:var(--pacifico-medio)!important}

/* Encabezado de los tableros (como la presentación) */
.cabecera{padding-bottom:14px;border-bottom:2px solid var(--rojo)}
.cabecera-antetitulo{font-size:12.5px;font-weight:750;letter-spacing:.12em;text-transform:uppercase;color:var(--pacifico-medio);
margin-bottom:6px}
.cabecera-antetitulo:empty{display:none}
.cabecera h1{font-size:32px;line-height:1.12;font-weight:750;font-stretch:112%;letter-spacing:-.015em;color:var(--azul-ppt)}
.cabecera-sub{margin-top:6px;font-size:15px;color:var(--tinta-2);max-width:120ch}

/* Tarjetas de arriba (KPI) */
.fila-kpis{display:grid;gap:14px;grid-template-columns:minmax(0,1.35fr) repeat(5,minmax(0,1fr))}
.bloque-kpis{display:flex;flex-direction:column;gap:6px}
.nota-escala{font-size:12.5px;color:var(--tinta-2)}
.fila-kpis-id{display:grid;gap:14px;grid-template-columns:minmax(0,1fr) minmax(0,1fr) minmax(0,2.3fr)}
.kpi-luna{background:var(--superficie);border:2px solid var(--borde);border-radius:var(--radio);padding:12px 12px 10px;
min-width:0;display:flex;flex-direction:column;gap:4px;box-shadow:var(--sombra)}
.kpi-luna.activa{border-color:var(--pacifico-medio);background:linear-gradient(180deg,#f3f8fd 0%,#fff 55%)}
.kpi-luna{cursor:pointer;transition:box-shadow .15s ease,border-color .15s ease}
.kpi-luna:hover{box-shadow:var(--sombra-alta)}
.kpi-luna .clima-valor strong{font-size:24px}
.kpi-grupo{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:10px}
.kpi-pilares{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));grid-template-rows:auto 1fr 1fr;gap:8px;
background:var(--superficie);border:1px solid var(--borde);border-radius:var(--radio);padding:10px;box-shadow:var(--sombra)}
.kpi-pilares-titulo{grid-column:1/3;font-size:13px;font-weight:750;color:var(--azul-ppt)}
.kpi-pilar{padding:8px 10px;border-radius:10px;background:var(--niebla);min-width:0}
.kpi-pilar-cabeza{display:flex;align-items:center;gap:6px}
.kpi-pilar-icono{display:grid;place-items:center}
.kpi-pilar-icono .icono{width:16px;height:16px}
.kpi-pilar-nombre{font-size:12.5px;font-weight:700;color:var(--azul-ppt);line-height:1.2}
.kpi-pilar-valor{margin-top:4px;font-size:15px;color:var(--tinta)}
.kpi-pilar-valor strong{font-size:20px;font-weight:800;color:var(--azul-ppt);font-variant-numeric:tabular-nums}
.kpi-pilar-valor .clase-chip{font-size:10.5px;padding:0 7px}
.kpi-pilar-nota{font-size:11.5px;line-height:1.3}
.kpis-4{display:grid;gap:14px;grid-template-columns:repeat(4,minmax(0,1fr))}
.kpis-6{display:grid;gap:14px;grid-template-columns:repeat(6,minmax(0,1fr))}
.kpi{background:var(--superficie);border:1px solid var(--borde);border-radius:var(--radio);padding:14px 16px 12px;min-width:0;
display:flex;flex-direction:column;box-shadow:var(--sombra)}
.kpi .dash-graph{margin-top:auto}
.kpi.kpi-destacado{border:2px solid var(--pacifico-medio);background:linear-gradient(180deg,#f3f8fd 0%,#fff 60%)}
.kpi-velocimetro{padding:12px 12px 8px}
.kpi-cabeza{display:flex;align-items:center;gap:10px;min-height:2.9em}
.kpi-icono{width:38px;height:38px;border-radius:11px;background:var(--azul-suave);color:var(--pacifico-medio);
display:grid;place-items:center;flex:none}
.kpi-icono .icono{width:21px;height:21px}
.kpi-titulo{font-size:14px;line-height:1.3;color:var(--azul-ppt);font-weight:700}
.kpi-valor{margin-top:6px;font-size:28px;font-weight:700;font-stretch:110%;line-height:1.2;font-variant-numeric:tabular-nums;
white-space:nowrap;color:var(--azul-ppt)}
.kpi-unidad{font-size:14px;font-weight:600;color:var(--tinta-2)}
.kpi-delta{font-size:12.5px;line-height:1.4;min-height:19px;color:var(--tinta-2)}
.delta-sube{color:var(--sube)}.delta-baja{color:var(--baja)}.delta-neutro{color:var(--tinta-3)}
.delta-icono{font-size:10px}
.velocimetro-texto{font-size:12px;line-height:1.35;color:var(--tinta-2);text-align:center;padding:0 2px}
.clase-chip{display:inline-block;font-size:12px;font-weight:700;padding:1px 9px;border-radius:999px;margin-left:6px;
vertical-align:middle}

/* Paneles con gráfico */
.panel{background:var(--superficie);border:1px solid var(--borde);border-radius:var(--radio);padding:16px 18px 12px;min-width:0;
box-shadow:var(--sombra);transition:box-shadow .2s ease}
.panel:hover{box-shadow:var(--sombra-alta)}
.panel-cabecera{padding-bottom:9px;margin-bottom:8px;border-bottom:1px solid var(--borde)}
/* Títulos de los gráficos y cuadros: azul oscuro y negrita */
.panel-titulo{font-size:16.5px;font-weight:750;line-height:1.3;color:var(--azul-ppt)}
.panel-numero{font-weight:800}
.panel-unidad{margin-top:2px;font-size:12.5px;color:var(--tinta-3)}
.panel-unidad:empty{display:none}
.panel-pie{margin-top:6px;padding-top:7px;border-top:1px dashed var(--borde);font-size:11.5px;line-height:1.45;
color:var(--tinta-3)}
.panel-pie strong{color:var(--tinta-2)}
.grafico{width:100%}
.fila{display:grid;gap:var(--espacio);grid-template-columns:minmax(0,1fr)}
.fila-2{grid-template-columns:repeat(2,minmax(0,1fr))}
.pie{color:var(--tinta-3);font-size:12.5px}

/* Portada */
.portada{min-height:100vh;display:flex;flex-direction:column}
.portada-hero{position:relative;overflow:hidden;color:#fff;padding:80px 0 190px;min-height:74vh;
background:#0b3a66 url("/portada.jpg") center 35%/cover no-repeat}
.portada-hero::before{content:"";position:absolute;inset:0;pointer-events:none;
background:linear-gradient(180deg,rgba(237,243,249,0) 62%,#edf3f9 100%),
linear-gradient(100deg,rgba(6,30,54,.88) 0%,rgba(6,30,54,.55) 42%,rgba(6,30,54,0) 72%)}
.portada-hero h1,.portada-sub{text-shadow:0 2px 14px rgba(0,0,0,.35)}
.portada-interior,.portada-tarjetas,.portada-pie{width:100%;max-width:1400px;margin-left:auto;margin-right:auto}
.portada-interior{position:relative;z-index:1;padding:0 48px}
.portada-antetitulo{font-size:13px;font-weight:650;letter-spacing:.09em;text-transform:uppercase;color:#9fcbf2}
.portada h1{margin-top:14px;font-size:54px;line-height:1.04;font-weight:800;font-stretch:118%;letter-spacing:-.025em;max-width:20ch}
.portada-sub{margin-top:18px;font-size:18px;line-height:1.5;color:rgba(255,255,255,.82);max-width:58ch}
.portada-tarjetas{position:relative;z-index:2;margin-top:-150px;padding:0 48px;display:grid;gap:16px;
grid-template-columns:repeat(var(--n,4),minmax(0,1fr))}
/* Tarjetas planas: ícono y título arriba, texto, y abajo el dato y el botón */
.tarjeta{display:grid;grid-template-columns:44px minmax(0,1fr);grid-template-rows:auto 1fr auto auto;column-gap:12px;row-gap:6px;
align-items:center;background:rgba(248,251,255,.93);-webkit-backdrop-filter:blur(10px);backdrop-filter:blur(10px);
border:1px solid rgba(255,255,255,.9);border-radius:18px;padding:16px 18px;color:var(--tinta);text-decoration:none;
box-shadow:0 8px 24px rgba(11,58,102,.12);transition:transform .2s ease,box-shadow .2s ease,background .2s ease}
.tarjeta:hover{transform:translateY(-3px);background:rgba(240,249,245,.97);box-shadow:0 14px 32px rgba(11,58,102,.18)}
.tarjeta:focus-visible{outline:3px solid #9fcbf2;outline-offset:3px}
.tarjeta-cabeza{display:flex;align-items:center;justify-content:space-between;gap:12px}
.tarjeta .tarjeta-cabeza{grid-column:1;grid-row:1}
.tarjeta-icono{width:44px;height:44px;border-radius:13px;background:var(--azul-suave);color:var(--pacifico-medio);
display:grid;place-items:center;flex:none}
.tarjeta-icono .icono{width:24px;height:24px}
.tarjeta .tarjeta-numero,.tarjeta .etiquetas{display:none}
.tarjeta .estado{display:none}
.tarjeta-pendiente .estado{display:inline-flex;grid-column:1/3;grid-row:3;justify-self:start}
.tarjeta h2{grid-column:2;grid-row:1;font-size:17.5px;line-height:1.2;font-weight:700;font-stretch:108%;color:var(--pacifico)}
.tarjeta .tarjeta-texto{grid-column:1/3;align-self:start;font-size:13px;line-height:1.4;color:var(--tinta-2)}
.tarjeta-numero{font-size:28px;font-weight:800;font-stretch:118%;color:var(--borde);font-variant-numeric:tabular-nums}
.estado{align-self:flex-start;display:inline-flex;align-items:center;font-size:12px;font-weight:650;padding:3px 10px;border-radius:999px}
.estado-listo{background:#e2f3ea;color:#0f6b48}
.estado-pendiente{background:#fff2dc;color:#8a5200}
.estado-obra{background:#f59e0b;color:#fff}
.aviso-obra{background:#fff3d6;border:1px solid #f5c26b;border-left:5px solid #f59e0b;border-radius:10px;
padding:9px 14px;font-size:13.5px;color:#7a4300}
.tarjeta-construccion{background:rgba(255,243,214,.96);border-color:#f5c26b}
.tarjeta-construccion:hover{background:rgba(255,236,196,.98)}
.tarjeta-construccion{position:relative}
.tarjeta-construccion .estado{display:inline-flex;position:absolute;top:-11px;right:14px;box-shadow:0 2px 6px rgba(180,83,9,.3)}
.tarjeta-construccion .tarjeta-icono{background:#fde7b8;color:#b45309}
.tarjeta-construccion .tarjeta-boton,.tarjeta-construccion:hover .tarjeta-boton{background:#e07b00;border-color:#e07b00}
.tarjeta-construccion .tarjeta-dato{border-top-color:rgba(180,83,9,.25)}
.tarjeta-texto{font-size:14.5px;color:var(--tinta-2)}
.etiquetas{list-style:none;margin:0;padding:0;display:flex;flex-wrap:wrap;gap:6px}
.etiquetas li{font-size:12px;font-weight:600;color:var(--pacifico-medio);background:var(--niebla);
border:1px solid var(--borde);border-radius:6px;padding:2px 8px}
.tarjeta-dato{grid-column:1/3;min-width:0;padding-top:8px;border-top:1px solid rgba(15,47,80,.12);
font-size:12px;line-height:1.35;color:var(--tinta-2);font-variant-numeric:tabular-nums}
.tarjeta-pendiente .tarjeta-dato{display:none}
.tarjeta-boton{grid-column:1/3;justify-self:start;display:inline-flex;align-items:center;justify-content:center;gap:6px;
border-radius:999px;padding:7px 14px;font-size:13px;font-weight:650;background:#1f8a70;color:#fff;
border:1.5px solid #1f8a70;transition:background .2s ease;white-space:nowrap}
.tarjeta:hover .tarjeta-boton{background:#176b57;border-color:#176b57}
.tarjeta-pendiente .tarjeta-boton{background:transparent;color:var(--pacifico-medio);border-color:var(--pacifico-medio)}
.tarjeta-boton .icono{width:16px;height:16px;transition:transform .2s ease}
.tarjeta:hover .tarjeta-boton .icono{transform:translateX(3px)}
.portada-pie{padding:22px 48px 32px;color:var(--tinta-3);font-size:13px}

/* Índices climáticos */
.clima-tarjetas{display:grid;gap:14px;grid-template-columns:repeat(4,minmax(0,1fr))}
.clima-tarjeta{background:var(--superficie);border:2px solid var(--borde);border-radius:var(--radio);
padding:14px 14px 12px;min-width:0;cursor:pointer;display:flex;flex-direction:column;gap:4px;box-shadow:var(--sombra);
transition:border-color .2s ease,box-shadow .2s ease}
.clima-tarjeta:hover{box-shadow:var(--sombra-alta)}
.clima-tarjeta.activa{border-color:var(--pacifico-medio);background:linear-gradient(180deg,#f3f8fd 0%,#fff 55%)}
.clima-tarjeta-cabeza{display:flex;align-items:center;gap:10px}
.clima-sigla{display:block;font-size:15px;font-weight:750;color:var(--azul-ppt);line-height:1.2}
.clima-nombre{display:block;font-size:12px;color:var(--tinta-2);line-height:1.3}
.clima-valor{text-align:center;font-size:15px;color:var(--tinta);white-space:nowrap}   /* una sola línea: tarjetas alineadas */
.clima-valor strong{font-size:24px;font-weight:750;font-stretch:110%;color:var(--pacifico);font-variant-numeric:tabular-nums}
.clima-valor sub{font-size:11px;color:var(--tinta-2)}
.clima-estado{align-self:center;display:inline-flex;align-items:center;gap:7px;font-size:13px;font-weight:650;
color:var(--tinta);background:var(--niebla);border:1px solid var(--borde);border-radius:999px;padding:3px 12px}
.clima-estado .criterio-color{margin-right:0}
.clima-delta{text-align:center}
.subtitulo-panel{margin-top:12px;font-size:12px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;
color:var(--pacifico-medio)}
.definicion-texto{margin-top:6px;font-size:14px;line-height:1.55;color:var(--tinta)}
.criterio-contenedor{margin-top:6px;overflow-x:auto}
.criterio-doble{display:grid;grid-template-columns:minmax(0,1.3fr) minmax(0,1fr);gap:14px;align-items:center}
.criterio-doble .criterio td:nth-child(2),.criterio-doble .criterio td.num{white-space:nowrap}
.criterio-doble .criterio{font-size:12.5px}
.criterio-doble .criterio th{font-size:11px}
.criterio-doble .criterio td{padding:5px 6px}
.criterio-mapa{margin:0;display:flex;align-items:center;justify-content:center}
.criterio-mapa img{display:block;width:100%;height:auto;max-height:330px;object-fit:contain;border-radius:8px;
border:1px solid var(--borde)}
.criterio{width:100%;border-collapse:collapse;font-size:13.5px}
.criterio th{text-align:left;font-size:12px;font-weight:700;color:var(--pacifico);text-transform:uppercase;
letter-spacing:.04em;padding:7px 8px;border-bottom:2px solid var(--borde)}
.criterio td{padding:6px 8px;border-bottom:1px solid var(--borde);color:var(--tinta);vertical-align:middle}
.criterio td.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.criterio-grupo{font-weight:600;color:var(--tinta-2)}
.criterio-color{display:inline-block;width:22px;height:16px;border-radius:3px;border:1px solid #9aa9b8;
vertical-align:middle;margin-right:8px}

/* Páginas en preparación */
.pagina-simple{max-width:760px;margin:0 auto;padding:40px 24px 56px}
.enlace-volver{display:inline-flex;align-items:center;gap:8px;color:var(--pacifico-medio);font-size:14px;
font-weight:600;text-decoration:none}
.enlace-volver:hover{color:var(--pacifico)}
.enlace-volver .icono{width:17px;height:17px}
.aviso{margin-top:18px;background:var(--superficie);border:1px solid var(--borde);border-radius:18px;
padding:32px;display:flex;flex-direction:column;gap:14px;box-shadow:var(--sombra)}
.aviso h1{font-size:30px;line-height:1.2;font-weight:700;font-stretch:108%;color:var(--pacifico)}
.aviso-nota{display:flex;align-items:center;gap:12px;margin-top:8px;padding:14px 16px;border-radius:12px;
background:var(--niebla);color:var(--tinta-2);font-size:14px}
.aviso-nota-icono{color:var(--pacifico-medio);display:grid;place-items:center}

/* Estimación de costos: simulador */
.panel-resultado{border:2px solid var(--pacifico-medio);background:linear-gradient(180deg,#f5f9fe 0%,#fff 70%)}
.simulador-herramientas{display:grid;grid-template-columns:minmax(0,2fr) minmax(0,1fr);gap:16px;margin:4px 0 12px}
.herramienta{padding:10px 14px 12px;border-radius:14px;background:#fff;border:1px solid var(--borde)}
.herramienta-texto{margin-top:18px;font-size:12.5px;font-weight:700;color:var(--azul-ppt)}
.herramienta-fila{display:flex;align-items:center;gap:8px;margin-top:8px}
.meses{display:grid;grid-template-columns:repeat(auto-fill,minmax(118px,1fr));gap:8px}
.mes-control{display:flex;flex-direction:column;align-items:center;gap:3px;padding:10px 6px;border-radius:14px;
background:#fff;border:1px solid var(--borde);box-shadow:var(--sombra);transition:opacity .2s ease}
.mes-control.mes-fuera{opacity:.38;box-shadow:none}
.mes-nombre{font-size:13px;font-weight:750;color:var(--azul-ppt)}
.mes-entrada{display:flex;align-items:center;gap:4px}
.entrada-icen{width:72px;font-family:var(--fuente);font-size:20px;font-weight:800;color:var(--rojo);text-align:center;
padding:4px 4px;border:2px solid var(--borde);border-radius:10px;background:#fff}
.entrada-icen:focus{outline:none;border-color:var(--rojo);box-shadow:0 0 0 3px rgba(214,47,47,.15)}
.entrada-chica{width:70px;font-size:17px}
.entrada-unidad{font-size:13px;font-weight:700;color:var(--tinta-2)}
.mes-maximo{font-size:10.5px;color:var(--tinta-3);text-align:center;line-height:1.25}
.mes-costo{font-size:13px;font-weight:750;color:var(--azul-ppt);font-variant-numeric:tabular-nums}
.aviso-chip{display:inline-block;font-size:10px;font-weight:700;padding:1px 6px;border-radius:999px;
text-align:center;line-height:1.3}
.aviso-fuera{background:#fdeeee;color:var(--rojo)}
.aviso-tope{background:#fff2dc;color:#8a5200}
.aviso-ok{background:#e2f3ea;color:#0f6b48}
.ecuacion{display:grid;grid-template-columns:minmax(0,1fr) auto minmax(0,1fr) auto minmax(0,1fr);gap:10px;margin-top:8px;
align-items:stretch}
.ecuacion-signo{align-self:center;font-size:30px;font-weight:300;line-height:1;color:var(--tinta-3)}
.cifra{border-radius:16px;padding:10px 16px;background:var(--niebla);border:1px solid var(--borde);
display:grid;grid-template-columns:auto 1fr;grid-template-areas:"etiqueta etiqueta" "valor unidad" "nota nota";
column-gap:8px;align-items:baseline}
.cifra-etiqueta{grid-area:etiqueta;font-size:12px;font-weight:750;letter-spacing:.08em;text-transform:uppercase;color:var(--tinta-2)}
.cifra-valor{grid-area:valor;font-size:34px;line-height:1.1;font-weight:800;font-stretch:112%;color:var(--azul-ppt);
font-variant-numeric:tabular-nums}
.cifra-moneda{font-size:20px;font-weight:700}
.cifra-unidad{grid-area:unidad;font-size:14px;font-weight:600;color:var(--tinta-2)}
.cifra-nota{grid-area:nota;font-size:12px;line-height:1.4;color:var(--tinta-2)}
.cifra-fen{background:#fdeeee;border-color:#f3c6c6}
.cifra-fen .cifra-valor{color:var(--rojo)}
.cifra-total{background:var(--azul-ppt);border-color:var(--azul-ppt);box-shadow:0 10px 26px rgba(11,42,91,.25)}
.cifra-total .cifra-valor,.cifra-total .cifra-etiqueta,.cifra-total .cifra-unidad,.cifra-total .cifra-nota{color:#fff}
.resultado-frase{margin-top:12px;font-size:15.5px;line-height:1.45;font-weight:700;color:var(--azul-ppt)}
.selector-mes{display:flex;align-items:center;gap:8px;margin:2px 0 6px}
.selector-mes-etiqueta{font-size:13px;font-weight:750;color:var(--azul-ppt)}
.selector-mes-lista{width:220px}
.pasos{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px}
.paso{padding:14px 16px;border-radius:14px;background:var(--niebla);border:1px solid var(--borde)}
.paso-cabeza{display:flex;align-items:center;gap:10px;margin-bottom:8px}
.paso-numero{width:26px;height:26px;border-radius:50%;background:var(--azul-ppt);color:#fff;display:grid;place-items:center;
font-weight:800;font-size:13px;flex:none}
.paso h4{font-size:15px;font-weight:750;color:var(--azul-ppt)}
.paso p{font-size:13px;line-height:1.5;color:var(--tinta)}

/* Pronóstico climático */
.kpi-boton{cursor:pointer;border-width:2px;transition:box-shadow .15s ease,border-color .15s ease,transform .15s ease}
.kpi-boton:hover{box-shadow:var(--sombra-alta);transform:translateY(-2px)}
.kpi-boton.activa{border-color:var(--pacifico-medio);background:linear-gradient(180deg,#f3f8fd 0%,#fff 60%)}
.kpi-boton .kpi-valor{font-size:34px;line-height:1.1}
.kpi-ver{margin-top:auto;padding-top:8px;display:inline-flex;align-items:center;gap:4px;font-size:12px;font-weight:700;
color:var(--pacifico-medio)}
.kpi-ver .icono{width:14px;height:14px}
.kpi-boton.activa .kpi-ver{color:var(--azul-ppt)}
.pildoras-fila{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin:0 0 8px}
.pildoras-etiqueta{font-size:13px;font-weight:750;color:var(--azul-ppt)}
.pildoras{display:flex;flex-wrap:wrap;gap:8px}
.pildoras label{margin:0!important;cursor:pointer}
.pildoras input{position:absolute;opacity:0;width:0;height:0}
.pildora{display:inline-flex;align-items:center;gap:7px;padding:7px 14px;border-radius:999px;border:1.5px solid var(--borde);
background:#fff;font-size:13.5px;font-weight:700;color:var(--tinta);transition:background .15s ease,border-color .15s ease}
.pildora .icono{width:17px;height:17px;color:var(--pacifico-medio)}
.pildoras label:hover .pildora{border-color:var(--pacifico-medio)}
.pildoras label:has(input:checked) .pildora{background:var(--azul-ppt);border-color:var(--azul-ppt);color:#fff;
box-shadow:0 4px 12px rgba(11,42,91,.25)}
.pildoras label:has(input:checked) .pildora .icono{color:#fff}
.pron-hero{position:relative;overflow:hidden;border-radius:20px;padding:22px 28px;color:#fff;display:flex;
align-items:center;justify-content:space-between;gap:24px;flex-wrap:wrap;box-shadow:0 12px 30px rgba(11,42,91,.22);
background:radial-gradient(circle at 88% -30%,rgba(255,255,255,.20) 0,rgba(255,255,255,0) 42%),
linear-gradient(120deg,#0b2a5b 0%,#14508f 55%,#1f6fb2 100%)}
.pron-hero::after{content:"";position:absolute;right:-50px;bottom:-90px;width:280px;height:280px;border-radius:50%;
background:rgba(255,255,255,.06);pointer-events:none}
.pron-hero-texto{position:relative;z-index:1;flex:1 1 560px;min-width:0}
.pron-hero-antetitulo{display:flex;align-items:center;gap:8px;font-size:12.5px;font-weight:750;letter-spacing:.12em;
text-transform:uppercase;color:#9fcbf2}
.pron-hero-antetitulo .icono{width:18px;height:18px}
.pron-hero h1{margin-top:6px;font-size:30px;line-height:1.15;font-weight:800;font-stretch:112%;letter-spacing:-.015em}
.pron-hero-sub{margin-top:8px;font-size:15px;line-height:1.55;color:rgba(255,255,255,.88);max-width:100ch}
.pron-hero-sub strong{color:#fff;font-weight:800}
.pron-hero-estado{position:relative;z-index:1;display:flex;align-items:center;gap:12px;max-width:340px;padding:12px 16px;
border-radius:14px;background:rgba(255,255,255,.10);border:1px solid rgba(255,255,255,.28);font-size:12.5px;line-height:1.4}
.pron-hero-estado strong{display:block;font-size:13.5px}
.pron-hero-estado span{color:rgba(255,255,255,.85)}
.pron-punto{flex:none;width:11px;height:11px;border-radius:50%;background:#3ddc84;animation:latido 2.2s ease-in-out infinite}
.pron-hero-estado-archivo .pron-punto{background:#f5b041;animation:none;box-shadow:0 0 0 4px rgba(245,176,65,.25)}
@keyframes latido{0%,100%{box-shadow:0 0 0 3px rgba(61,220,132,.30)}50%{box-shadow:0 0 0 8px rgba(61,220,132,.05)}}
.lateral-ayuda{font-size:12.5px;line-height:1.45;color:rgba(255,255,255,.75)}
.tabla-vacia{font-size:13px;color:var(--tinta-2);padding:14px;border-radius:12px;background:var(--niebla)}
.tabla-herramientas{display:flex;justify-content:flex-end;margin:0 0 8px}
.tabla-conteo{font-size:12.5px;font-weight:650;color:var(--tinta-2)}
.tabla-scroll{max-height:610px;overflow:auto;border:1px solid var(--borde);border-radius:14px}
.tabla-pronostico{width:100%;border-collapse:separate;border-spacing:0;font-size:13px}
.tabla-pronostico th{position:sticky;top:0;z-index:1;background:#f3f7fc;text-align:left;font-size:11.5px;font-weight:750;
letter-spacing:.05em;text-transform:uppercase;color:var(--pacifico);padding:11px 7px;border-bottom:1px solid var(--borde)}
.tabla-pronostico td{padding:9px 7px;border-bottom:1px solid #edf2f7;vertical-align:top;color:var(--tinta)}
.tabla-pronostico .temps .temp{min-width:36px;padding:2px 6px;font-size:12px}
.tabla-pronostico th{white-space:nowrap}
.tabla-pronostico .temps .temp+.temp{margin-left:4px}
.tabla-pronostico tbody tr:nth-child(even) td{background:#fbfcfe}
.tabla-pronostico tbody tr:hover td{background:#eef5fc}
.tabla-pronostico td.num{text-align:right;white-space:nowrap}
.tabla-lugar{display:flex;gap:8px;align-items:flex-start}
.tabla-punto{flex:none;width:11px;height:11px;margin-top:5px;border-radius:50%;box-shadow:0 0 0 2px #fff,0 0 0 3px #c9d3de}
.tabla-lugar strong{display:block;font-size:13.5px;color:var(--azul-ppt)}
.tabla-sub{display:block;font-size:11.5px;color:var(--tinta-3)}
.tabla-chip{display:inline-block;font-size:11px;font-weight:750;padding:3px 8px;border-radius:999px;white-space:nowrap}
.temp{display:inline-block;min-width:54px;text-align:center;font-weight:800;font-size:12.5px;padding:3px 8px;border-radius:8px;
font-variant-numeric:tabular-nums}
.temp-max{background:#fde8e1;color:#b23a12}
.temp-min{background:#e3effb;color:#1d5c9e}
.tabla-texto{color:var(--tinta-2);min-width:260px;line-height:1.45}
.tabla-enlace{display:inline-flex;align-items:center;gap:3px;font-size:12px;font-weight:750;color:var(--pacifico-medio);
text-decoration:none;padding:4px 10px;border:1px solid var(--borde);border-radius:999px;white-space:nowrap;background:#fff}
.tabla-enlace:hover{background:var(--niebla)}
.tabla-enlace .icono{width:13px;height:13px}

/* Pantallas medianas */
@media (max-width:1280px){
.clima-tarjetas{grid-template-columns:repeat(2,minmax(0,1fr))}
.kpis-6,.fila-kpis{grid-template-columns:repeat(3,minmax(0,1fr))}
.fila-kpis-id,.kpis-4{grid-template-columns:repeat(2,minmax(0,1fr))}
.fila-kpis-id .kpi-grupo{grid-column:span 2}
.portada-tarjetas{grid-template-columns:repeat(2,minmax(0,1fr))}
.pasos{grid-template-columns:repeat(2,minmax(0,1fr))}
.simulador{grid-template-columns:minmax(0,1fr)}}

/* Celulares */
@media (max-width:900px){
.criterio-doble{grid-template-columns:minmax(0,1fr)}
.app{grid-template-columns:minmax(0,1fr)}
.lateral{position:static;height:auto;padding:18px 16px;gap:12px}
.seleccion{display:flex;align-items:baseline;gap:12px;flex-wrap:wrap}
.seleccion-anio{font-size:54px}
.seleccion-pais{font-size:34px}
.seleccion-dpto{margin-top:0;font-size:22px}
.contenido{padding:18px 12px 28px;gap:14px}
.cabecera h1{font-size:24px}
.pron-hero{padding:16px 16px;border-radius:16px}
.pron-hero h1{font-size:22px}
.pron-hero-sub{font-size:13.5px}
.cabecera-sub{font-size:13.5px}
.kpis-6,.fila-kpis{grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}
.fila-kpis .kpi-velocimetro{grid-column:span 2}
.kpi-grupo{grid-template-columns:minmax(0,1fr)}
.kpis-4{grid-template-columns:repeat(2,minmax(0,1fr))}
.kpi{padding:12px 12px 8px}
.kpi-icono{width:32px;height:32px}
.kpi-icono .icono{width:18px;height:18px}
.kpi-titulo{font-size:12px}
.kpi-valor{font-size:22px}
.fila-2{grid-template-columns:minmax(0,1fr)}
.panel{padding:12px 10px 8px}
.panel-titulo{font-size:15px}
.area-id-5 .grafico{height:640px!important}
.portada-hero{padding:40px 0 130px;min-height:0}
.portada-interior{padding:0 16px}
.portada h1{font-size:32px}
.portada-sub{font-size:15.5px}
.portada-tarjetas{grid-template-columns:minmax(0,1fr);padding:0 12px;margin-top:-90px;gap:12px}
.tarjeta{padding:14px 14px}
.portada-pie{padding:22px 16px 28px}
.pagina-simple{padding:24px 12px 40px}
.aviso{padding:22px 18px}
.aviso h1{font-size:24px}
.clima-tarjetas{grid-template-columns:minmax(0,1fr);gap:10px}
.meses{grid-template-columns:repeat(2,minmax(0,1fr))}
.ecuacion,.simulador-herramientas{grid-template-columns:minmax(0,1fr)}
.ecuacion-signo{justify-self:center}
.pasos{grid-template-columns:minmax(0,1fr)}
.cifra-valor{font-size:28px}}
"""

CSS = CSS + css_iconos()
CSS += """
.kpi-sinpad .kpi-valor{font-size:34px;line-height:1.1}
.kpi-sinpad .kpi-valor.kpi-valor-texto{font-size:21px;line-height:1.2}
.tabla-sinpad td{padding:8px 6px;font-size:12.5px}
.tabla-sinpad td.num,.tabla-sinpad th.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.tabla-nota{font-size:11.5px;color:var(--tinta-3);margin:6px 2px 0}
.controles .pildoras-chicas{gap:6px;margin:2px 0 6px}
.control-siguiente{margin-top:6px}
.paso-bloque{border-left:4px solid var(--c);background:var(--fondo);border-radius:10px;padding:8px 10px 10px;margin-top:8px}
.paso-bloque:first-child{margin-top:0}
.paso-1,.paso-2,.paso-3,.paso-4{--c:#1B4F8A;--fondo:#F1F6FC}   /* un solo color en todos los filtros */
.paso-bloque .control-etiqueta{color:var(--c);margin:0 0 6px;font-weight:750}
.paso-num{display:inline-flex;align-items:center;justify-content:center;width:20px;height:20px;border-radius:50%;
  background:var(--c);color:#fff;font-size:12px;font-weight:800}
.paso-bloque .pildoras label:has(input:checked) .pildora{background:var(--c);border-color:var(--c);color:#fff}
.paso-bloque .pildoras label:hover .pildora{border-color:var(--c)}
.paso-bloque .pildora{background:#fff}

.pildoras-chicas .pildora{padding:7px 12px;font-size:13px;gap:6px}
.paso-bloque .pildoras-chicas{gap:5px}
.paso-bloque .pildoras-chicas .pildora{padding:6px 9px;font-size:12.5px}
.punto-nivel{display:inline-block;width:10px;height:10px;border-radius:50%;box-shadow:inset 0 0 0 1.5px #fff,0 0 0 1px rgba(0,0,0,.2)}
.tabla-sinpad td.sin-fecha{color:var(--tinta-2);font-variant-numeric:tabular-nums;white-space:nowrap}
.tabla-sinpad .tabla-chip{white-space:nowrap}
.opcion-nivel{display:inline-flex;align-items:center;gap:6px}
.paso-bloque .control-radio{gap:2px;font-size:13.5px}

/* Alertas de la portada: tres a la vista; suben de una en una */
.portada-hero{padding:44px 0 172px;min-height:0}
.portada-tarjetas{margin-top:-96px}
.portada-interior.con-alertas{display:grid;grid-template-columns:minmax(0,1fr) minmax(360px,460px);gap:36px;align-items:center}
.portada-interior.con-alertas h1{margin-top:0;font-size:clamp(32px,2.4vw + 8px,42px);max-width:none;text-wrap:balance}
.portada-interior.con-alertas .portada-sub{margin-top:14px;font-size:17px}
.alertas{position:relative;display:flex;flex-direction:column;gap:9px;min-width:0}
.alertas-cabeza{display:flex;align-items:center;gap:8px;font-size:12.5px;font-weight:800;letter-spacing:.14em;
  text-transform:uppercase;color:#fff;text-shadow:0 1px 8px rgba(0,0,0,.45)}
.alertas-vivo{width:10px;height:10px;border-radius:50%;background:#ff3b3b;animation:alerta-latido 1.4s ease-in-out infinite}
@keyframes alerta-latido{0%,100%{box-shadow:0 0 0 0 rgba(255,59,59,.75)}50%{box-shadow:0 0 0 7px rgba(255,59,59,0)}}
.alertas-ventana{border-radius:14px;overflow:hidden}
.alertas-mueve .alertas-ventana{height:316px}
.alertas-pista{display:flex;flex-direction:column;gap:8px;will-change:transform}
@keyframes alertas-sube-4{0.00%,20.50%{transform:translateY(-0px)}25.00%,45.50%{transform:translateY(-108px)}50.00%,70.50%{transform:translateY(-216px)}75.00%,95.50%{transform:translateY(-324px)}100%{transform:translateY(-432px)}}
.alertas-4 .alertas-pista{animation:alertas-sube-4 var(--ciclo) ease-in-out infinite}
@keyframes alertas-sube-5{0.00%,16.40%{transform:translateY(-0px)}20.00%,36.40%{transform:translateY(-108px)}40.00%,56.40%{transform:translateY(-216px)}60.00%,76.40%{transform:translateY(-324px)}80.00%,96.40%{transform:translateY(-432px)}100%{transform:translateY(-540px)}}
.alertas-5 .alertas-pista{animation:alertas-sube-5 var(--ciclo) ease-in-out infinite}
@keyframes alertas-sube-6{0.00%,13.67%{transform:translateY(-0px)}16.67%,30.33%{transform:translateY(-108px)}33.33%,47.00%{transform:translateY(-216px)}50.00%,63.67%{transform:translateY(-324px)}66.67%,80.33%{transform:translateY(-432px)}83.33%,97.00%{transform:translateY(-540px)}100%{transform:translateY(-648px)}}
.alertas-6 .alertas-pista{animation:alertas-sube-6 var(--ciclo) ease-in-out infinite}
.alertas:hover .alertas-pista,.alertas:focus-within .alertas-pista{animation-play-state:paused}
.alerta{box-sizing:border-box;height:100px;flex:none;display:flex;flex-direction:column;justify-content:center;gap:4px;
  padding:9px 14px;border-radius:14px;text-decoration:none;color:#fff;border:1px solid rgba(255,255,255,.22);
  transition:filter .18s ease}
.alerta:hover{filter:brightness(1.08)}
.alerta:focus-visible{outline:3px solid #fff;outline-offset:-3px}
.alerta-roja{background:linear-gradient(135deg,#d01c24 0%,#9b0f16 100%);border-color:rgba(255,150,150,.6);
  animation:alerta-brillo 2.2s ease-in-out infinite}
@keyframes alerta-brillo{0%,100%{box-shadow:inset 0 0 0 0 rgba(255,255,255,0)}50%{box-shadow:inset 0 0 0 2px rgba(255,255,255,.4)}}
.alerta-informativa{background:rgba(11,42,91,.9)}
.alerta-desactualizada{background:rgba(72,82,96,.92)}
.alerta-cabeza{display:flex;align-items:center;gap:8px;min-width:0;font-size:11px;font-weight:750;letter-spacing:.09em;
  text-transform:uppercase;color:rgba(255,255,255,.9)}
.alerta-icono{flex:none;display:grid;place-items:center;width:22px;height:22px;border-radius:7px;background:rgba(255,255,255,.18)}
.alerta-icono .icono{width:14px;height:14px}
.alerta-etiqueta{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.alerta-fecha{margin-left:auto;flex:none;font-size:11.5px;font-weight:600;letter-spacing:0;text-transform:none;
  color:rgba(255,255,255,.8);font-variant-numeric:tabular-nums}
.alerta-titulo{font-size:17px;line-height:1.2;font-weight:800;font-stretch:108%;letter-spacing:-.005em;
  white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.alerta-pie{display:flex;align-items:center;gap:10px;min-width:0}
.alerta-texto{flex:1;min-width:0;font-size:12.5px;line-height:1.3;color:rgba(255,255,255,.92);
  white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.alerta-ir{flex:none;display:inline-flex;align-items:center;gap:5px;padding:3px 10px;border-radius:999px;background:#fff;
  color:#a3121a;font-size:11.5px;font-weight:750;white-space:nowrap}
.alerta-informativa .alerta-ir{color:var(--pacifico)}
.alerta-desactualizada .alerta-ir{color:#485260}
.alerta-ir .icono{width:13px;height:13px;transition:transform .18s ease}
.alerta:hover .alerta-ir .icono{transform:translateX(3px)}
/* Elemento al que lleva una alerta: se resalta unos segundos */
.destacado-alerta{animation:destacado-alerta 3.4s ease-out 1;position:relative;z-index:2}
@keyframes destacado-alerta{0%,45%{box-shadow:0 0 0 4px rgba(208,28,36,.6),0 12px 30px rgba(208,28,36,.22)}100%{box-shadow:0 0 0 0 rgba(208,28,36,0)}}
.panel{scroll-margin-top:16px}   /* al bajar a un gráfico, queda un margen arriba */
/* Aviso en rojo intenso dentro del subtítulo de un gráfico; parpadea (se queda fijo si la PC pide menos animación) */
.unidad-aviso{color:#E10600;font-weight:800;animation:unidad-parpadeo 1.1s ease-in-out infinite}
@keyframes unidad-parpadeo{0%,100%{opacity:1}50%{opacity:.2}}
@media (prefers-reduced-motion:reduce){.unidad-aviso{animation:none}}
/* Tarjetas de la portada: línea divisoria entre el título y la descripción */
.tarjeta .tarjeta-texto{margin-top:2px;padding-top:9px;border-top:1px solid rgba(15,47,80,.12)}
@supports (grid-template-rows:subgrid){   /* las líneas quedan a la misma altura en todas las tarjetas */
.portada-tarjetas{grid-auto-rows:auto 1fr auto auto}
.tarjeta{grid-row:span 4;grid-template-rows:subgrid;row-gap:5px}}
/* Tarjetas más anchas y más bajas */
.portada-interior,.portada-tarjetas{max-width:1600px}
/* El título queda alineado con las tarjetas y las alertas se acercan al borde derecho de la pantalla */
.portada-interior.con-alertas{max-width:none;padding-left:max(48px,calc((100% - 1600px) / 2 + 48px));
  padding-right:max(48px,min(64px,calc((100% - 1600px) / 2 + 48px)))}
.portada-interior.con-alertas .portada-titulos{max-width:880px}   /* título en dos líneas */
.tarjeta{padding:14px 16px;row-gap:5px}
.tarjeta h2{font-size:16.5px}
.tarjeta .tarjeta-texto{font-size:12.5px;line-height:1.4;padding-top:8px}
.tarjeta-dato{font-size:11.5px;padding-top:7px}
.tarjeta-boton{padding:6px 13px;font-size:12.5px}
@media (max-width:1180px){
.portada-interior.con-alertas{grid-template-columns:minmax(0,1fr);gap:22px}
.portada-interior.con-alertas .alertas{max-width:640px}}
@media (prefers-reduced-motion:reduce){
.alertas-pista,.alerta-roja,.alertas-vivo{animation:none!important}}
"""

PAGINA = ("<!DOCTYPE html><html lang='es'><head>{%metas%}<title>{%title%}</title>{%favicon%}{%css%}"
          "<style>" + CSS + "</style></head><body>{%app_entry%}<footer>{%config%}{%scripts%}"
          "{%renderer%}</footer></body></html>")


# =============================================================================
# 6. INTERACTIVIDAD (callbacks)
# =============================================================================
# ---- 6.1 Navegación entre páginas ---------------------------------------------------
def registrar_navegacion(app, clima, base_id, inform, latam, costos, pronostico=None, dengue=None):
    # El SINPAD no se pasa: se toma cada vez de sinpad_vigente() (se actualiza solo desde GitHub)
    """Muestra la portada o el tablero según la dirección de la página."""
    secciones = {s["ruta"]: s for s in SECCIONES}

    @app.callback(Output("pagina", "children"), Input("url", "pathname"), Input("url", "search"))
    def mostrar_pagina(ruta, busqueda):
        ruta = (ruta or "/").rstrip("/") or "/"
        q = {k: v[0] for k, v in urllib.parse.parse_qs((busqueda or "").lstrip("?")).items() if v}
        pronostico = pronostico_vigente()   # el más reciente (se actualiza solo desde la web del SENAMHI)
        sinpad = sinpad_vigente()           # el más reciente (se actualiza solo desde GitHub)
        if ruta == RUTA_CLIMA and clima is not None:
            return crear_layout_clima(clima)
        if ruta in (RUTA_ID, "/ird") and base_id is not None:
            return crear_layout_id(base_id)
        if ruta == RUTA_INFORM and inform is not None:
            return crear_layout_inform(inform)
        if ruta == RUTA_LATAM and latam is not None:
            return crear_layout_latam(latam)
        if ruta == RUTA_COSTOS and costos is not None:
            return crear_layout_costos(costos)
        if ruta == RUTA_PRONOSTICO and pronostico is not None:
            return crear_layout_pronostico(pronostico, modo=q.get("modo"), dia=q.get("dia"))
        if ruta == RUTA_DENGUE and dengue is not None:
            return crear_layout_dengue(dengue, indicador=q.get("ver"))
        if ruta == RUTA_SINPAD and sinpad is not None:
            return crear_layout_sinpad(sinpad, periodo=q.get("periodo"))
        if ruta in secciones:
            seccion = dict(secciones[ruta])
            if ruta == RUTA_COSTOS and COSTOS_ERROR:   # muestra por qué no se pudo cargar
                seccion["descripcion"] = f"{seccion['descripcion']} — {COSTOS_ERROR}"
            return pagina_en_preparacion(seccion)
        return crear_portada(clima, base_id, inform, latam, costos, pronostico, dengue, sinpad)

    # Al cambiar de página, empezar desde arriba
    app.clientside_callback("function(ruta){window.scrollTo(0, 0); return ruta;}",
                            Output("arriba", "data"), Input("url", "pathname"))
    # Al llegar desde una alerta de la portada (?ir=<id>): espera a que el dato se dibuje, baja hasta su tarjeta o
    # gráfico y lo resalta unos segundos.
    app.clientside_callback(
        'function(contenido, busqueda){'
        '  var id = new URLSearchParams(busqueda || "").get("ir");'
        '  if(!id){ return window.dash_clientside.no_update; }'
        '  var intentos = 0;'
        '  function ir(){'
        '    var el = document.getElementById(id);'
        '    var listo = el && (el.querySelector(".js-plotly-plot .main-svg") || el.textContent.trim() !== "");'
        '    if(!listo && intentos++ < 60){ setTimeout(ir, 150); return; }'
        '    if(!el){ return; }'
        '    var caja = el.closest(".kpi, .panel") || el;'
        '    caja.scrollIntoView({behavior: "smooth", block: "center"});'
        '    caja.classList.remove("destacado-alerta"); void caja.offsetWidth; caja.classList.add("destacado-alerta");'
        '    setTimeout(function(){ caja.classList.remove("destacado-alerta"); }, 3600);'
        '  }'
        '  setTimeout(ir, 300);'
        '  return id;'
        '}',
        Output("destino", "data"), Input("pagina", "children"), State("url", "search"))


# ---- 6.2 Índices climáticos ------------------------------------------------------------
def registrar_callbacks_clima(app, clima):
    claves = list(INDICES_CLIMA)
    ultimo = len(clima) - 1
    posicion = {(a, m): i for i, (a, m) in enumerate(zip(clima["anio"], clima["mes"]))}
    por_fecha = {f.strftime("%Y-%m"): i for i, f in enumerate(clima["fecha"])}
    primero_txt, ultimo_txt = clima["etiqueta"].iloc[0], clima["etiqueta"].iloc[-1]
    a0, a1 = int(clima["anio"].min()), int(clima["anio"].max())

    def ubicar(anio, mes):
        """Fila del mes elegido; si ese mes aún no tiene dato, el último mes con dato de ese año."""
        if (anio, mes) in posicion:
            return posicion[(anio, mes)]
        meses = clima.index[clima["anio"] == anio]
        return int(meses[-1]) if len(meses) else ultimo

    def a_filtros(i):
        return int(clima.loc[i, "anio"]), int(clima.loc[i, "mes"])

    # Tarjetas, clics en gráficos, reproducir, último mes y año/mes -> índice, año y mes
    @app.callback(Output("clima-indice", "value"), Output("clima-anio", "value"), Output("clima-mes", "value"),
                  [Input(f"clima-tarjeta-{k}", "n_clicks") for k in claves]
                  + [Input("clima-graf-calendario", "clickData"), Input("clima-graf-evolucion", "clickData"),
                     Input("clima-graf-estacional", "clickData"), Input("clima-intervalo", "n_intervals"),
                     Input("clima-btn-ultimo", "n_clicks"), Input("clima-anio", "value"), Input("clima-mes", "value")],
                  prevent_initial_call=True)
    def sincronizar_clima(*args):
        anio, mes = args[-2], args[-1]
        origen = ctx.triggered_id
        clic = ctx.triggered[0]["value"] if ctx.triggered else None
        puntos = (clic or {}).get("points") if isinstance(clic, dict) else None
        punto = puntos[0] if puntos else {}

        def ir_a(i):
            return (no_update,) + a_filtros(i) if i is not None else (no_update, no_update, no_update)

        if isinstance(origen, str) and origen.startswith("clima-tarjeta-"):
            return origen.replace("clima-tarjeta-", ""), no_update, no_update
        if origen == "clima-btn-ultimo":
            return ir_a(ultimo)
        if origen == "clima-intervalo":
            i = ubicar(anio, mes)
            return ir_a(i + 1 if i < ultimo else 0)
        if origen == "clima-graf-calendario":
            return ir_a(posicion.get((punto.get("y"), punto.get("x"))))
        if origen == "clima-graf-evolucion":
            return ir_a(por_fecha.get(str(punto.get("x", ""))[:7]))
        if origen == "clima-graf-estacional":
            custom = punto.get("customdata") or [None]
            return ir_a(posicion.get((custom[0], punto.get("x"))))
        if origen in ("clima-anio", "clima-mes") and (anio, mes) not in posicion:
            return ir_a(ubicar(anio, mes))  # mes sin dato: se pasa al último mes disponible
        return no_update, no_update, no_update

    @app.callback(Output("clima-intervalo", "disabled"), Output("clima-btn-play", "children"),
                  Input("clima-btn-play", "n_clicks"), State("clima-intervalo", "disabled"),
                  prevent_initial_call=True)
    def alternar_reproduccion_clima(_n, desactivado):
        reproducir = bool(desactivado)
        return (not reproducir), ("❚❚ Pausar" if reproducir else "▶ Reproducir")

    # Barra lateral, título y las cuatro tarjetas
    salidas = [Output("clima-lateral-anio", "children"), Output("clima-lateral-mes", "children"),
               Output("clima-titulo", "children")]
    for k in claves:
        salidas += [Output(f"clima-graf-{k}", "figure"), Output(f"clima-valor-{k}", "children"),
                    Output(f"clima-estado-{k}", "children"), Output(f"clima-delta-{k}", "children"),
                    Output(f"clima-tarjeta-{k}", "className")]

    @app.callback(salidas, Input("clima-anio", "value"), Input("clima-mes", "value"), Input("clima-indice", "value"))
    def actualizar_tarjetas_clima(anio, mes, clave_sel):
        idx = ubicar(anio, mes)
        fila = clima.loc[idx]
        previa = clima.loc[idx - 1] if idx > 0 else None
        nombre_mes = MESES[fila["mes"] - 1]
        salida = [str(fila["anio"]), nombre_mes, f"Índices climáticos, {nombre_mes.lower()} de {fila['anio']}"]
        for k in claves:
            cfg = INDICES_CLIMA[k]
            dec, unidad = cfg["decimales"], cfg.get("unidad", "")
            # Mes que se muestra: el elegido o, si aún no tiene dato, el último mes con dato de este índice
            con_dato = clima.index[(clima.index <= idx) & clima[k].notna()]
            j = idx if not es_vacio(fila[k]) else (int(con_dato[-1]) if len(con_dato) else None)
            usada = clima.loc[j] if j is not None else fila
            previa = clima.loc[j - 1] if j is not None and j > 0 else None
            valor = usada[k]
            cat = clasificar_clima(valor, cfg)
            if cat is None:
                valor_html = html.Span(f"Sin dato en {fila['etiqueta']}")
                estado = html.Span("Sin dato")
            else:
                seg = segmentos_clima(cfg)[cat]
                texto = "Último valor" if j != idx else "Valor"   # «Último valor» solo si el mes elegido no tiene dato
                if usada[k + "_prelim"]:
                    texto += " preliminar"
                valor_html = [texto, html.Sub(f" {usada['etiqueta']}"), " = ", html.Strong(valor_con_unidad(valor, cfg))]
                estado = [html.Span(className="criterio-color", style={"background": seg["color"]}), seg["texto"]]
            anterior = previa[k] if previa is not None else np.nan
            if es_vacio(valor) or es_vacio(anterior):
                delta = html.Span("Sin mes anterior para comparar", className="delta delta-neutro")
            else:
                cambio = round(float(valor) - float(anterior), dec) + 0.0
                if cambio == 0:
                    delta = html.Span(f"= igual que {previa['etiqueta']}", className="delta delta-neutro")
                else:
                    sube = cambio > 0
                    delta = html.Span([html.Span("▲" if sube else "▼", className="delta-icono"),
                                       f" {con_signo(cambio, dec)} {unidad} vs {previa['etiqueta']}"],
                                      className="delta " + ("delta-sube" if sube else "delta-baja"))
            if j is not None and j != idx:   # aviso: el mes elegido aún no tiene dato
                delta = [delta, html.Br(), html.Span(f"Aún no hay dato de {fila['etiqueta']}", className="delta delta-neutro")]
            salida += [grafico_velocimetro_clima(cfg, valor), valor_html, estado, delta,
                       "clima-tarjeta activa" if k == clave_sel else "clima-tarjeta"]
        return salida

    # Definición y criterio + Gráficos N.º 1, 2 y 3 (figura, título y unidad)
    @app.callback(Output("clima-definicion-titulo", "children"), Output("clima-definicion", "children"),
                  Output("clima-criterio", "children"),
                  [Output(f"clima-graf-{g}{parte}", prop) for g in ("evolucion", "estacional", "calendario")
                   for parte, prop in (("", "figure"), ("-titulo", "children"), ("-unidad", "children"))],
                  Input("clima-anio", "value"), Input("clima-mes", "value"), Input("clima-indice", "value"))
    def actualizar_graficos_clima(anio, mes, clave):
        idx = ubicar(anio, mes)
        cfg = INDICES_CLIMA[clave]
        unidad = UNIDAD_TEXTO_CLIMA.get(cfg.get("unidad", ""), f"({cfg['unidad']})")
        return (f"{clave}: {cfg['nombre']}", cfg.get("definicion", ""), criterio_con_mapa(clave),
                grafico_evolucion_clima(clima, clave, idx),
                f"Evolución del {clave}, {primero_txt} – {ultimo_txt}", unidad,
                grafico_estacional_clima(clima, clave, idx),
                f"{clave} de cada año, mes a mes, {a0}-{a1}", unidad,
                grafico_calendario_clima(clima, clave, idx),
                f"Calendario del {clave}, {a0}-{a1}", f"{unidad} · color según el criterio".strip(" ·"))


# ---- Tarjetas de media luna que se pueden elegir (ID e INFORM Risk) ----------------------
def registrar_tarjetas_elegibles(app, prefijo, filtro, valores):
    """Clic en la tarjeta <prefijo>-i -> el filtro toma valores[i]; la tarjeta elegida queda enmarcada."""
    ids = [f"{prefijo}-{i}" for i in range(len(valores))]

    @app.callback(Output(filtro, "value"), [Input(t, "n_clicks") for t in ids],
                  prevent_initial_call=True)
    def elegir_tarjeta(*clics):
        origen = ctx.triggered_id
        if origen not in ids or not any(clics):
            return no_update
        return valores[ids.index(origen)]

    @app.callback([Output(t, "className") for t in ids], Input(filtro, "value"))
    def enmarcar_tarjeta(valor):
        return ["kpi-luna activa" if v == valor else "kpi-luna" for v in valores]


# ---- 6.3 Índice de Desastres (ID) --------------------------------------------------------
def registrar_callbacks_id(app, base, geojson):
    registrar_tarjetas_elegibles(app, "id-kpi", "id-indicador", [COL_ID, COL_FREC, COL_SEV])
    anios = lista_anios(base)
    centros = centroides(geojson)
    serie_nacional = serie_id(base, NACIONAL)
    departamentos = set(base[COL_DPTO])
    por_nombre = {nombre_visible(d): d for d in departamentos}
    titulos = {COL_ID: ("ID del Perú", "del ID del Perú", "del Índice de Desastres (ID)"),
               COL_FREC: ("Frecuencia de los desastres", "de la frecuencia de los desastres",
                          "de la frecuencia de los desastres"),
               COL_SEV: ("Severidad de los daños", "de la severidad de los daños", "de la severidad de los daños")}

    # Clics en los gráficos, reproducir y reiniciar -> departamento y año
    @app.callback(Output("id-dpto", "value"), Output("id-anio", "value"),
                  Input("id-graf-1", "clickData"), Input("id-graf-2", "clickData"),
                  Input("id-graf-3", "clickData"), Input("id-graf-4", "clickData"),
                  Input("id-graf-5", "clickData"), Input("id-intervalo", "n_intervals"),
                  Input("id-btn-reiniciar", "n_clicks"),
                  State("id-dpto", "value"), State("id-anio", "value"), prevent_initial_call=True)
    def sincronizar_id(*args):
        dpto_actual, anio_actual = args[-2], args[-1]
        origen = ctx.triggered_id
        clic = ctx.triggered[0]["value"] if ctx.triggered else None
        puntos = (clic or {}).get("points") if isinstance(clic, dict) else None
        punto = puntos[0] if puntos else {}

        def alternar(dpto):  # segundo clic en el mismo departamento = volver a Perú
            if dpto not in departamentos:
                return no_update
            return NACIONAL if dpto == dpto_actual else dpto

        def anio_valido(valor):
            return int(valor) if valor in anios else no_update

        if origen == "id-btn-reiniciar":
            return NACIONAL, anios[-1]
        if origen == "id-intervalo":
            return no_update, (anio_actual + 1 if anio_actual < anios[-1] else anios[0])
        if origen == "id-graf-1":
            return alternar(punto.get("y")), no_update
        if origen == "id-graf-2":
            return alternar(punto.get("location")), no_update
        if origen == "id-graf-3":
            return no_update, anio_valido(punto.get("x"))
        if origen == "id-graf-4":
            custom = punto.get("customdata")
            return (alternar(custom[0]) if custom else no_update), no_update
        if origen == "id-graf-5":
            return alternar(por_nombre.get(punto.get("y"))), anio_valido(punto.get("x"))
        return no_update, no_update

    @app.callback(Output("id-intervalo", "disabled"), Output("id-btn-play", "children"),
                  Input("id-btn-play", "n_clicks"), State("id-intervalo", "disabled"), prevent_initial_call=True)
    def alternar_reproduccion_id(_n, desactivado):
        reproducir = bool(desactivado)
        return (not reproducir), ("❚❚ Pausar" if reproducir else "▶ Reproducir")

    # Barra lateral y las 7 medias lunas: ID, frecuencia, severidad y sus 4 pilares
    columnas = [COL_ID, COL_FREC, COL_SEV] + [p["columna"] for p in PILARES.values()]
    salidas = [Output("id-lateral-anio", "children"), Output("id-lateral-dpto", "children"),
               Output("id-kpi-0-titulo", "children")]
    salidas += [Output(f"id-kpi-{i}-{parte}", prop) for i in range(3)
                for parte, prop in (("graf", "figure"), ("valor", "children"), ("nota", "children"))]
    salidas += [Output(f"id-kpi-{i}-{parte}", "children") for i in range(3, len(columnas)) for parte in ("valor", "nota")]

    @app.callback(salidas, Input("id-dpto", "value"), Input("id-anio", "value"))
    def actualizar_resumen_id(dpto, anio):
        serie = serie_id(base, dpto)
        del_anio = base[base[COL_ANIO] == anio]
        nacional = dpto == NACIONAL
        lugar = "Perú" if nacional else nombre_visible(dpto)
        salida = [str(anio), lugar, "ID · Perú (promedio)" if nacional else f"ID · {lugar}"]
        for i, col in enumerate(columnas):
            es_id = col == COL_ID
            tope, dec = (INDICADORES_ID[COL_ID]["tope"], 1) if es_id else (1, 2)
            cortes = [float(c) for c in clases_cuartil(del_anio[col], METODO_CUARTIL_ID)[1]]
            valor, previo = serie[col].get(anio), serie[col].get(anio - 1)
            cuartil = 1 + sum(valor >= c for c in cortes) if not es_vacio(valor) else 1
            figura = grafico_media_luna(valor, [0] + cortes + [tope], [COLORES_CUARTIL[q] for q in (1, 2, 3, 4)],
                                        extremos=("BAJO", "ALTO"), decimales=dec)
            chip = html.Span(f"Cuartil {cuartil}", className="clase-chip",
                             style={"background": COLORES_CUARTIL[cuartil],
                                    "color": "#fff" if cuartil >= 3 else C["tinta"]})
            valor_html = [html.Strong(numero(valor, dec)), chip] if i < 3 else [html.Strong(numero(valor, dec))]
            nota = [delta_texto(valor, previo, str(anio - 1), dec)]
            if es_id:
                if nacional:
                    nota += [html.Br(), f"Promedio de los {len(del_anio)} departamentos"]
                else:
                    fila = del_anio.set_index(COL_DPTO).loc[dpto]
                    nota += [html.Br(), f"Puesto {int(fila[col_puesto(COL_ID)])} de {len(del_anio)} departamentos"]
            elif col == COL_FREC:
                nota += [html.Br(), f"{numero(serie[COL_INCIDENCIAS].get(anio), 0)} incidencias registradas"]
            elif col == COL_SEV:
                nota += [html.Br(), "Promedio de sus 4 pilares (25 % cada uno)"]
            salida += [figura, valor_html, nota] if i < 3 else [valor_html, nota]   # pilares: solo el dato
        return salida

    # Los 5 gráficos numerados (figura, título y unidad)
    @app.callback([Output(f"id-graf-{n}{parte}", prop) for n in range(1, 6)
                   for parte, prop in (("", "figure"), ("-titulo", "children"), ("-unidad", "children"))],
                  Input("id-dpto", "value"), Input("id-anio", "value"), Input("id-indicador", "value"))
    def actualizar_graficos_id(dpto, anio, col):
        corte = corte_id(base, anio, col)
        info = INDICADORES_ID[col]
        nombre, del_mapa, del_indice = titulos[col]
        nacional = dpto == NACIONAL
        periodo = f"{anios[0]}-{anios[-1]}"
        if nacional:
            titulo_3 = f"Evolución {del_indice} promedio, {periodo}"
        else:
            titulo_3 = f"Evolución {del_indice}: {nombre_visible(dpto)} frente al promedio del Perú, {periodo}"
        return (grafico_ranking_id(corte, dpto, col), f"{nombre} por departamento, {anio}", info["unidad"],
                grafico_mapa_id(corte, geojson, centros, dpto, col), f"Mapa {del_mapa}, {anio}", info["unidad"],
                grafico_evolucion_id(serie_nacional, anio, col, None if nacional else serie_id(base, dpto),
                                     nombre_visible(dpto)), titulo_3, info["unidad"],
                grafico_relacion_id(base, dpto, anio, col),
                f"Relación entre la frecuencia de los desastres y la severidad de los daños, {anio}", "(De 0 a 1)",
                grafico_calor_id(base, dpto, anio, col),
                f"{nombre} por departamento y año, {periodo}", "(Cuartil del año)")


# ---- 6.4 INFORM Risk ------------------------------------------------------------------------
def registrar_callbacks_inform(app, inform):
    registrar_tarjetas_elegibles(app, "inf-kpi", "inf-indicador", list(INDICADORES_INFORM))
    alc = tabla_alc(inform)
    por_nombre = {n: iso for iso, n in zip(alc.index, alc["NOMBRE"])}
    grupos = {g: [i for i in paises if i in inform.index] for g, paises in GRUPOS_INFORM.items()}

    def puesto_alc(col, iso):
        return int((alc[col] > alc.loc[iso, col]).sum()) + 1

    # Clic en el ranking o en el mapa -> país; botón -> Perú
    @app.callback(Output("inf-pais", "value"),
                  Input("inf-graf-1", "clickData"), Input("inf-graf-2", "clickData"),
                  Input("inf-btn-reiniciar", "n_clicks"), prevent_initial_call=True)
    def sincronizar_inform(*_):
        origen = ctx.triggered_id
        if origen == "inf-btn-reiniciar":
            return PAIS_INICIAL_INFORM
        clic = ctx.triggered[0]["value"] if ctx.triggered else None
        punto = ((clic or {}).get("points") or [{}])[0]
        iso = punto.get("location") if origen == "inf-graf-2" else por_nombre.get(punto.get("y"))
        return iso if iso in alc.index else no_update

    # Barra lateral, INFORM Risk y sus 3 componentes (medias lunas con las clases del INFORM)
    def escala(col):   # límites, colores y etiquetas de la media luna de cada indicador
        clases = clases_inform(col)
        return ([c[1] for c in clases] + [10], [c[2] for c in clases],
                [c[0].upper().replace("MUY ", "MUY<br>") for c in clases])

    @app.callback([Output("inf-lateral-pais", "children")]
                  + [Output(f"inf-kpi-{i}-{parte}", prop) for i in range(4)
                     for parte, prop in (("titulo", "children"), ("graf", "figure"), ("valor", "children"),
                                         ("nota", "children"))],
                  Input("inf-pais", "value"))
    def actualizar_resumen_inform(iso):
        fila = inform.loc[iso]
        salida = [fila["NOMBRE"]]
        for i, col in enumerate(["INFORM RISK"] + list(DIMENSIONES_INFORM)):
            valor = fila[col]
            clase, color = clase_inform(valor, col)
            chip = html.Span(clase, className="clase-chip",
                             style={"background": color, "color": "#fff" if clase in ("Alto", "Muy alto") else C["tinta"]})
            titulo = f"INFORM Risk · {fila['NOMBRE']}" if i == 0 else DIMENSIONES_INFORM[col][0]
            nota = f"Puesto {puesto_alc(col, iso)} de {len(alc)} en la región · región: {numero(alc[col].mean(), 1)}"
            if i == 0:
                nota = [nota, html.Br(), f"Puesto {int(fila['Rank'])} de {len(inform)} en el mundo"]
            salida += [titulo, grafico_media_luna(valor, *escala(col), ("BAJO", "ALTO")),
                       [html.Strong(numero(valor, 1)), chip], nota]
        return salida

    # Los 4 gráficos numerados (figura, título y unidad)
    @app.callback([Output(f"inf-graf-{n}{parte}", prop) for n in range(1, 5)
                   for parte, prop in (("", "figure"), ("-titulo", "children"), ("-unidad", "children"))],
                  Input("inf-pais", "value"), Input("inf-indicador", "value"))
    def actualizar_graficos_inform(iso, col):
        nombre = INDICADORES_INFORM[col]
        pais = inform.loc[iso, "NOMBRE"]
        if col == "INFORM RISK":
            titulo, mapa = "Índice INFORM Risk", "Mapa del índice INFORM Risk"
        else:
            titulo, mapa = f"{nombre} (INFORM Risk)", f"Mapa de {nombre.lower()} (INFORM Risk)"
        puntaje = "(Puntaje de 0 a 10)"
        return (grafico_ranking_inform(alc, iso, col), f"{titulo} en América Latina y el Caribe, {ANIO_INFORM}", puntaje,
                grafico_mapa_inform(inform, iso, col), f"{mapa}, {ANIO_INFORM}", "(Nivel de riesgo)",
                grafico_grupos_inform(inform, iso, col),
                f"{titulo}: América Latina frente a economías avanzadas y emergentes, {ANIO_INFORM}", puntaje,
                grafico_componentes_inform(inform, iso),
                f"Componentes del INFORM Risk en {pais}, {ANIO_INFORM}", "(Puntaje de 0 a 10)")


# ---- 6.5 América Latina ----------------------------------------------------------------------
def registrar_callbacks_latam(app, latam):
    e = latam["eventos"]
    a0, a1 = int(e["anio"].min()), int(e["anio"].max())
    por_iso = dict(zip(e["iso3"], e["pais"]))
    paises = set(e["pais"])
    zonas = dict(zip(e["pais"], e["zona"]))
    en_zona = {"Sudamérica": "en Sudamérica", "Caribe": "en el Caribe"}

    def periodo_efectivo(periodo, ind):
        """El costo solo llega a 2025: con «costo», el periodo se recorta."""
        p0, p1 = periodo
        if ind == "costo_pbi":
            p1 = min(p1, ULTIMO_ANIO_COSTO)
            p0 = min(p0, p1)
        return p0, p1

    def con_articulo(pais):
        return ARTICULOS.get(pais, pais)

    # Clic en el ranking, el mapa, los periodos o los tipos por zona -> país; botón -> reinicio
    @app.callback(Output("latam-pais", "value"), Output("latam-periodo", "value"),
                  Input("latam-graf-1", "clickData"), Input("latam-graf-2", "clickData"),
                  Input("latam-graf-3", "clickData"), Input("latam-graf-4", "clickData"),
                  Input("latam-btn-reiniciar", "n_clicks"), prevent_initial_call=True)
    def sincronizar_latam(*_):
        origen = ctx.triggered_id
        if origen == "latam-btn-reiniciar":
            return PAIS_INICIAL, [a0, a1]
        clic = ctx.triggered[0]["value"] if ctx.triggered else None
        punto = ((clic or {}).get("points") or [{}])[0]
        if origen == "latam-graf-1":
            pais = punto.get("y")
        elif origen == "latam-graf-2":
            pais = por_iso.get(punto.get("location"))
        else:  # en el gráfico de correlación la x es un número: no cambia nada
            pais = punto.get("x")
        return (pais if pais in paises else no_update), no_update

    # Barra lateral, encabezado y las 6 tarjetas
    salidas = [Output("latam-lateral-pais", "children"), Output("latam-lateral-periodo", "children"),
               Output("latam-antetitulo", "children"), Output("latam-titulo", "children"),
               Output("latam-sub", "children")]
    salidas += [Output(f"latam-kpi-{i}-{parte}", "children") for i in range(6) for parte in ("titulo", "valor", "nota")]

    @app.callback(salidas, Input("latam-pais", "value"), Input("latam-periodo", "value"),
                  Input("latam-indicador", "value"))
    def actualizar_resumen_latam(pais, periodo, ind):
        p0, p1 = periodo_efectivo(periodo, ind)
        texto = texto_periodo(p0, p1).replace("–", "-")
        tabla = resumen_paises(latam, p0, p1)
        fila = tabla.loc[pais]
        n_paises = len(tabla)
        ev = eventos_periodo(latam, p0, p1)
        ev = ev[ev["pais"] == pais]
        donde = con_articulo(pais)

        def puesto(col):
            return f"Puesto {int((tabla[col] > fila[col]).sum()) + 1} de {n_paises} países"

        salida = [pais, texto_periodo(*periodo).replace("–", "-"), ""]
        if ind == "eventos":
            salida += [f"Desastres naturales en {donde}, {texto}",
                       f"¿Qué mide? {TEXTOS_LATAM[ind]['que_mide']} {n_paises} países de América Latina y el Caribe."]
            antes = len(e[(e["pais"] == pais) & (e["anio"] <= CORTE_PERIODOS)])
            despues = len(e[(e["pais"] == pais) & (e["anio"] > CORTE_PERIODOS)])
            cambio = variacion_pct(despues, antes)
            nota = [html.Span(puesto("eventos"))]
            if cambio is not None:
                nota += [html.Br(), html.Span(f"{antes} → {despues} ({con_signo(cambio, 1)} %) entre {a0}-{CORTE_PERIODOS} "
                                              f"y {CORTE_PERIODOS + 1}-{a1}",
                                              className="delta-sube" if cambio > 0 else "delta-baja")]
            salida += ["Desastres registrados", numero(fila["eventos"], 0), nota]
            total = max(len(ev), 1)
            for sub in ORDEN_SUBGRUPOS_PAIS:
                del_tipo = ev[ev["subgrupo"] == sub]
                nota = f"{numero(len(del_tipo) / total * 100, 1)} % del total"
                if len(del_tipo):
                    principal = del_tipo["tipo"].value_counts()
                    nota += f" · {nombre_corto(principal.index[0])} ({principal.iloc[0]})"
                salida += [f"Desastres {sub.lower()}s", numero(len(del_tipo), 0), nota]
        else:
            pbi = latam["pbi"].loc[pais, "pbi_millones_usd"] * 1000
            zona = zonas[pais]
            promedio_zona = tabla.loc[tabla["zona"] == zona, "costo_pbi"].mean()
            salida += [f"Costo económico de los desastres en {donde}, {texto}",
                       f"¿Qué mide? {TEXTOS_LATAM[ind]['que_mide']}"]
            nota = [html.Span(puesto("costo_pbi")), html.Br(),
                    html.Span(f"{monto(fila['dano_miles'] / 1000, 'US$')} · "
                              f"promedio {en_zona.get(zona, 'en su zona')}: {numero(promedio_zona, 1)} %")]
            salida += ["Costo económico", [numero(fila["costo_pbi"], 1), html.Span(" % del PBI", className="kpi-unidad")],
                       nota]
            total = fila["dano_miles"] or np.nan
            for sub in ORDEN_SUBGRUPOS_PAIS:
                del_tipo = ev[ev["subgrupo"] == sub]
                costo = del_tipo["dano_miles_usd"].sum()
                parte = 0 if es_vacio(total) else costo / total * 100
                nota = f"{numero(parte, 1)} % del costo total"
                if costo > 0:
                    principal = del_tipo.groupby("tipo")["dano_miles_usd"].sum().sort_values(ascending=False)
                    nota += f" · {nombre_corto(principal.index[0])}"
                salida += [f"Costo de desastres {sub.lower()}s",
                           [numero(costo / pbi * 100, 1), html.Span(" % del PBI", className="kpi-unidad")], nota]
        return salida

    # Los 6 gráficos numerados (figura, título y unidad de cada uno)
    @app.callback([Output(f"latam-graf-{n}{parte}", prop) for n in range(1, 7)
                   for parte, prop in (("", "figure"), ("-titulo", "children"), ("-unidad", "children"))]
                  + [Output("latam-graf-3-nota", "children")],
                  Input("latam-pais", "value"), Input("latam-periodo", "value"), Input("latam-indicador", "value"))
    def actualizar_graficos_latam(pais, periodo, ind):
        p0, p1 = periodo_efectivo(periodo, ind)
        texto = texto_periodo(p0, p1).replace("–", "-")
        tabla = resumen_paises(latam, p0, p1)
        zona = zonas[pais]
        lugar = en_zona.get(zona, "en México y Centroamérica")
        donde = con_articulo(pais)
        if ind == "eventos":
            return (grafico_ranking_latam(tabla, pais, ind), f"Número de desastres naturales, {texto}",
                    "(N.º de desastres)",
                    grafico_mapa_latam(tabla, pais, ind), f"Mapa del número de desastres, {texto}", "(N.º de desastres)",
                    grafico_periodos_latam(latam, pais),
                    f"Número de desastres naturales en países de América Latina y el Caribe, "
                    f"{a0}-{CORTE_PERIODOS} y {CORTE_PERIODOS + 1}-{a1}", "(N.º de desastres; no depende del periodo)",
                    grafico_tipos_zona(latam, p0, p1, zona, pais, "eventos"),
                    f"Desastres naturales por tipo según su origen {lugar}, {texto}", "(% del total de desastres)",
                    grafico_tipos_pais(latam, pais, p0, p1, "eventos"),
                    f"Número de desastres registrados en {donde} por tipo y subtipo, {texto}", "(N.º de desastres)",
                    grafico_anual_pais(latam, pais, p0, p1, "eventos"),
                    f"Número anual de desastres en {donde} por tipo, {texto}",
                    "(N.º de desastres)", "")
        return (grafico_ranking_latam(tabla, pais, ind), f"Costo económico de los desastres, {texto}", "(% del PBI)",
                grafico_mapa_latam(tabla, pais, ind), f"Mapa del costo económico, {texto}", "(% del PBI)",
                grafico_dispersion_latam(latam, p0, p1),
                f"Número anual de desastres y costo económico en América Latina y el Caribe, {texto}",
                "(Miles de millones de US$; toda la región, no cambia con el país elegido)",
                grafico_tipos_zona(latam, p0, p1, zona, pais, "costo"),
                f"Distribución del costo económico de los desastres por tipo según su origen {lugar}, {texto}",
                "(% del costo total)",
                grafico_tipos_pais(latam, pais, p0, p1, "costo"),
                f"Costo de los desastres en {donde} por tipo y subtipo, {texto}", "(% del PBI)",
                grafico_anual_pais(latam, pais, p0, p1, "costo"),
                f"Costo económico anual de los desastres en {donde}, {texto}",
                "(Miles de millones de US$, ajustados por inflación)", nota_correlacion_latam(latam, p0, p1))




# ---- 6.6 Estimación de costos (simulador) --------------------------------------------------------
def registrar_callbacks_costos(app, costos):
    periodos = costos["periodos"]
    n = len(periodos)
    casillas = [Input(f"costos-icen-{i}", "value") for i in range(n)]
    en_excel = costos["en_supuestos"] or [0, n - 1]

    def leer(valores, tope):
        """ICEN de cada mes (casilla vacía = 0) y el que se usa (con o sin tope)."""
        icen = {p: float(v) if v is not None else 0.0 for p, v in zip(periodos, valores)}
        return icen, icen_usado(costos, icen, bool(tope))

    def meses_de(rango):
        return periodos[int(rango[0]):int(rango[1]) + 1]

    # Botones: volver al ICEN del Excel, o poner el mismo ICEN en todos los meses del periodo
    @app.callback([Output(f"costos-icen-{i}", "value") for i in range(n)] + [Output("costos-horizonte", "value")],
                  Input("costos-btn-reiniciar", "n_clicks"), Input("costos-btn-aplicar", "n_clicks"),
                  State("costos-todos", "value"), State("costos-horizonte", "value"),
                  [State(f"costos-icen-{i}", "value") for i in range(n)], prevent_initial_call=True)
    def botones_costos(_r, _a, todos, rango, *valores):
        if ctx.triggered_id == "costos-btn-reiniciar":
            return [costos["inicial"][p] for p in periodos] + [[min(en_excel), max(en_excel)]]
        if todos is None:
            return [no_update] * (n + 1)
        a, b = int(rango[0]), int(rango[1])
        return [todos if a <= i <= b else v for i, v in enumerate(valores)] + [no_update]

    # Casillas, resultado y gráficos 1, 3, 4 y 5
    salidas = [Output("costos-lateral-monto", "children"), Output("costos-lateral-texto", "children"),
               Output("costos-horizonte-texto", "children"), Output("costos-resultado-titulo", "children"),
               Output("costos-resultado", "children"), Output("costos-frase", "children")]
    salidas += [Output(f"costos-icen-{i}-{parte}", "children") for i in range(n) for parte in ("costo", "aviso")]
    salidas += [Output(f"costos-mes-{i}", "className") for i in range(n)]
    salidas += [Output(f"costos-graf-{g}{parte}", prop) for g in (1, 3, 4, 5)
                for parte, prop in (("", "figure"), ("-titulo", "children"))]

    @app.callback(salidas, casillas + [Input("costos-horizonte", "value"), Input("costos-sector", "value"),
                                       Input("costos-tope", "value")])
    def actualizar_costos(*args):
        *valores, rango, sector, tope = args
        tope = bool(tope)
        horizonte = meses_de(rango)
        icen, usado = leer(valores, tope)
        res = resumen_simulacion(costos, sector, usado, horizonte)
        res_otro = resumen_simulacion(costos, sector, icen_usado(costos, icen, not tope), horizonte)
        nombre = "todos los sectores" if sector == "Total" else sector.lower()
        periodo_txt = f"{mes_corto(horizonte[0])} – {mes_corto(horizonte[-1])}"
        veces = res["total"] / res["normal"] if res["normal"] else np.nan
        frase = (f"Con este ICEN, de {mes_corto(horizonte[0])} a {mes_corto(horizonte[-1])} el FEN agregaría "
                 f"{soles(res['fen'])} a los daños de {nombre}: {numero(veces, 1)} veces lo de una temporada normal.")
        salida = [monto(res["fen"]), f"efecto del FEN · {periodo_txt}",
                  f"{periodo_txt} · {len(horizonte)} meses", f"Resultado: {nombre}, {periodo_txt}",
                  bloque_resultado(res, res_otro, tope), frase]
        clases = []
        for p in periodos:
            fuera = icen[p] > costos["maximos"][p]
            if fuera and tope:
                aviso = html.Span(f"Se usa {numero(costos['maximos'][p], 2)}", className="aviso-chip aviso-tope")
            elif fuera:
                aviso = html.Span("Fuera de lo observado", className="aviso-chip aviso-fuera")
            else:
                aviso = html.Span("Dentro de lo observado", className="aviso-chip aviso-ok")
            salida += [monto(res["por_mes"].loc[p, "esperado"]), aviso]
            clases.append("mes-control" + ("" if p in horizonte else " mes-fuera"))
        salida += clases
        salida += [grafico_costo_mes(costos, res, usado), f"Costo esperado por mes: {nombre}, {periodo_txt}",
                   grafico_probabilidad(costos, sector, res), f"¿Qué tan probable? Costo total del periodo: {nombre}",
                   grafico_departamentos(res), f"¿Dónde? Costo esperado por departamento: {nombre}",
                   grafico_temporadas(costos, sector, res),
                   f"Comparación con temporadas pasadas, mismos meses: {nombre}"]
        return salida

    # Gráfico 2: curva del ICEN del mes elegido
    @app.callback(Output("costos-graf-2", "figure"), Output("costos-graf-2-titulo", "children"),
                  casillas + [Input("costos-sector", "value"), Input("costos-tope", "value"),
                              Input("costos-mes-curva", "value")])
    def actualizar_curva(*args):
        *valores, sector, tope, periodo = args
        icen, _ = leer(valores, tope)
        nombre = "todos los sectores" if sector == "Total" else sector.lower()
        return (grafico_curva_icen(costos, sector, periodo, icen[periodo], bool(tope)),
                f"Curva del costo según el ICEN: {mes_texto(periodo)}, {nombre}")


# ---- 6.7 Pronóstico climático ----------------------------------------------------------------------
def registrar_callbacks_pronostico(app, geo_dptos):
    """Los datos se toman cada vez de pronostico_vigente(): así se usa el pronóstico más reciente del SENAMHI."""

    def vigente(dia, dpto):
        """Pronóstico actual, con el día y el departamento corregidos si el pronóstico ya cambió."""
        pron = pronostico_vigente()
        if pron is None:
            return None, dia, dpto
        fechas = [f.strftime("%Y-%m-%d") for f in pron["fechas"]]
        dia = dia if dia in fechas else fechas[0]
        dpto = dpto if dpto == NACIONAL or dpto in set(pron["datos"]["dpto"]) else NACIONAL
        return pron, dia, dpto

    # Clic en una tarjeta -> ese botón del mapa; la tarjeta elegida queda enmarcada
    tarjetas = list(TARJETAS_PRONOSTICO)

    @app.callback(Output("pron-modo", "value"), [Input(f"pron-kpi-{k}", "n_clicks") for k in tarjetas],
                  prevent_initial_call=True)
    def elegir_modo(*clics):
        origen = ctx.triggered_id
        if not isinstance(origen, str) or not any(clics):
            return no_update
        return TARJETAS_PRONOSTICO[origen.replace("pron-kpi-", "")][3]

    @app.callback([Output(f"pron-kpi-{k}", "className") for k in tarjetas], Input("pron-modo", "value"))
    def enmarcar_modo(modo):
        return ["kpi kpi-boton activa" if TARJETAS_PRONOSTICO[k][3] == modo else "kpi kpi-boton" for k in tarjetas]

    # Clic en el mapa -> departamento de esa provincia; botón -> todo el Perú
    @app.callback(Output("pron-dpto", "value"), Input("pron-graf-1", "clickData"),
                  Input("pron-btn-reiniciar", "n_clicks"), State("pron-dpto", "value"), prevent_initial_call=True)
    def sincronizar_pronostico(clic, _n, actual):
        if ctx.triggered_id == "pron-btn-reiniciar":
            return NACIONAL
        pron = pronostico_vigente()
        if pron is None:
            return no_update
        punto = ((clic or {}).get("points") or [{}])[0]
        prov_a_dpto = {f["properties"]["IDPROV"]: f["properties"]["NOMBDEP"] for f in pron["geo_prov"]["features"]}
        dpto = prov_a_dpto.get(str(punto.get("location", "")))
        if dpto not in set(pron["datos"]["dpto"]):
            return no_update
        return NACIONAL if dpto == actual else dpto   # segundo clic en el mismo departamento = todo el Perú

    # Barra lateral, banda azul y las 4 tarjetas (número de distritos)
    @app.callback([Output("pron-lateral-dia", "children"), Output("pron-lateral-lugar", "children"),
                   Output("pron-titulo", "children"), Output("pron-sub", "children")]
                  + [Output(f"pron-kpi-{k}-{parte}", "children") for k in tarjetas for parte in ("valor", "nota")],
                  Input("pron-dia", "value"), Input("pron-dpto", "value"))
    def actualizar_resumen_pronostico(dia, dpto):
        pron, dia, dpto = vigente(dia, dpto)
        if pron is None:
            return [no_update] * (4 + 2 * len(tarjetas))
        fecha = pd.Timestamp(dia)
        t = por_distrito(pronostico_del(pron, dia, dpto))
        lugar = "Todo el Perú" if dpto == NACIONAL else nombre_visible(dpto)
        total = len(t)
        con_lluvia, fuertes = int((t["c_lluvia"] > 0).sum()), int((t["c_lluvia"] == 3).sum())
        altas, bajas = int((t["tmax"] >= TEMPERATURA_ALTA).sum()), int((t["tmin"] <= TEMPERATURA_BAJA).sum())
        secos = int((t["c_lluvia"] == 0).sum())
        resumen = ["Se pronostican precipitaciones en ", html.Strong(f"{con_lluvia} de {total} distritos"),
                   f" ({fuertes} con lluvia fuerte o tormenta). Se prevén temperaturas máximas de {TEMPERATURA_ALTA} °C "
                   "a más en ", html.Strong(f"{altas}"), f" distrito{'s' if altas != 1 else ''} y mínimas de "
                   f"{TEMPERATURA_BAJA} °C o menos en ", html.Strong(f"{bajas}"), "."]
        de_total = html.Span(f" de {total}", className="kpi-unidad")
        return [dia_corto(fecha), lugar, f"{lugar}, {dia_largo(fecha)}", resumen,
                [html.Span(str(con_lluvia)), de_total],
                f"Fuerte o tormenta: {fuertes} · moderada: {int((t['c_lluvia'] == 2).sum())}",
                [html.Span(str(altas)), html.Span(f" de {total}", className="kpi-unidad")],
                f"Máxima de {UMBRALES_CALOR[-1]} °C a más: {int((t['tmax'] >= UMBRALES_CALOR[-1]).sum())}",
                [html.Span(str(bajas)), html.Span(f" de {total}", className="kpi-unidad")],
                f"Heladas ({HELADA} °C o menos): {int((t['tmin'] <= HELADA).sum())}",
                [html.Span(str(secos)), html.Span(f" de {total}", className="kpi-unidad")],
                f"Cielo despejado: {int((t['c_seco'] == 0).sum())}"]

    # Mapa y gráficos 2 y 3
    @app.callback([Output(f"pron-graf-{g}{parte}", prop) for g in (1, 2, 3)
                   for parte, prop in (("", "figure"), ("-titulo", "children"), ("-unidad", "children"))],
                  Input("pron-dia", "value"), Input("pron-modo", "value"), Input("pron-dpto", "value"))
    def actualizar_graficos_pronostico(dia, modo, dpto):
        pron, dia, dpto = vigente(dia, dpto)
        if pron is None:
            return [no_update] * 9
        fecha = pd.Timestamp(dia)
        cfg = MODOS_PRONOSTICO[modo]
        nacional = dpto == NACIONAL
        donde = "el Perú" if nacional else nombre_visible(dpto)
        por = "departamento" if nacional else "provincia"
        dc = dia_corto(fecha)
        unidades_1 = {"lluvia": "(Intensidad de la precipitación pronosticada)",
                      "temperatura": f"(Temperatura alta: máxima de {TEMPERATURA_ALTA} °C a más · temperatura baja: mínima de {TEMPERATURA_BAJA} °C o menos)"}
        titulos_3 = {"lluvia": (f"Localidades con precipitaciones por {por}, {dc}", f"(% de las localidades de cada {por}, según la intensidad)"),
                     "temperatura": (f"Localidades con temperaturas altas o bajas por {por}, {dc}", f"(% de las localidades de cada {por})")}
        dias = f"{dia_corto(pron['fechas'][0])} – {dia_corto(pron['fechas'][-1])}"
        return (grafico_mapa_pronostico(pron, dia, modo, dpto, geo_dptos),
                f"Mapa de pronóstico: {cfg['tema']} en {donde}, {dc}", unidades_1[modo],
                grafico_dias_pronostico(pron, dia, modo, dpto),
                f"{cfg['tema'].capitalize()} pronosticadas por día: {donde}, {dias}", "(N.º de localidades)",
                grafico_barras_pronostico(pron, dia, modo, dpto), *titulos_3[modo])

    # Detalle por distrito (al lado del mapa)
    @app.callback(Output("pron-tabla", "children"), Output("pron-tabla-titulo", "children"),
                  Output("pron-tabla-unidad", "children"), Output("pron-tabla-conteo", "children"),
                  Input("pron-dia", "value"), Input("pron-modo", "value"), Input("pron-dpto", "value"))
    def actualizar_tabla_pronostico(dia, modo, dpto):
        pron, dia, dpto = vigente(dia, dpto)
        if pron is None:
            return no_update, no_update, no_update, no_update
        tabla, n = tabla_distritos(pronostico_del(pron, dia, dpto), modo)
        lugar = "todo el Perú" if dpto == NACIONAL else nombre_visible(dpto)
        que = {"lluvia": "distritos con precipitaciones", "temperatura": "distritos con temperaturas altas o bajas"}[modo]
        orden = {"lluvia": "primero la precipitación más intensa",
                 "temperatura": "de la temperatura más alta a la más baja"}[modo]
        return (tabla, f"{que} en {lugar}, {dia_corto(pd.Timestamp(dia))}",
                f"(Departamento, provincia y distrito; {orden})",
                f"{n} distrito{'s' if n != 1 else ''}" + (" (se muestran 400)" if n > 400 else ""))



# ---- 6.8 Seguimiento del dengue -----------------------------------------------------------------
def cambio_texto(actual, anterior, anio_anterior):
    """'2025: 74.018 (▲ 42 %)' o, si es el doble o más, '2025: 53 (3,2 veces)'."""
    if anterior is None:
        return ""
    if anterior and actual / anterior >= 2:
        return f"{anio_anterior}: {numero(anterior)} ({numero(actual / anterior, 1)} veces)"
    v = variacion_pct(actual, anterior)
    if v is None:
        return f"{anio_anterior}: {numero(anterior)}"
    flecha = "▲" if v > 0 else ("▼" if v < 0 else "=")
    return f"{anio_anterior}: {numero(anterior)} ({flecha} {numero(abs(v), 0)} %)"


def nombre_lugar(texto):
    """'DATEM DEL MARAÑON' -> 'Datem del Marañon' (los departamentos, con su nombre de siempre: 'Áncash')."""
    clave = normalizar(texto)
    if clave in NOMBRES_VISIBLES:
        return NOMBRES_VISIBLES[clave]
    titulo = str(texto).strip().title()
    for palabra in (" De ", " Del ", " La ", " Las ", " Los ", " Y "):
        titulo = titulo.replace(palabra, palabra.lower())
    return titulo.replace("Diris", "DIRIS")


ERRORES_DENGUE = {}     # último error de cada callback del dengue (se ve en /dengue-estado)
PRUEBAS_DENGUE = {}     # funciones de la página, para probarlas desde /dengue-estado


def seguro(funcion):
    """Si un callback del dengue falla: anota el error (en los logs de Render y en /dengue-estado) y deja la página
    como estaba, en vez de dejar todo en blanco."""
    import functools
    import traceback

    @functools.wraps(funcion)
    def envoltura(*args):
        try:
            resultado = funcion(*args)
            ERRORES_DENGUE.pop(funcion.__name__, None)
            return resultado
        except Exception as error:
            from dash.exceptions import PreventUpdate
            if isinstance(error, PreventUpdate):
                raise
            texto = traceback.format_exc()
            ERRORES_DENGUE[funcion.__name__] = f"{ahora_lima():%d/%m/%Y %H:%M} {texto}"
            print(f"[dengue] error en {funcion.__name__}:\n{texto}", flush=True)
            raise PreventUpdate
    return envoltura


def registrar_callbacks_dengue(app, den, geo_dptos):
    from functools import lru_cache
    nacional, anio = den["nacional"], den["anio"]
    ambitos = set(den["ambitos"])
    deps, dis = den["deps"], den["distritos"]
    hasta = fecha_datos(den)
    # Provincias y distritos: con la sala diaria vienen del Excel semanal, con su propia fecha
    aparte = den.get("fin_distritos") is not None
    hasta_dis = den["fin_distritos"] if aparte else hasta
    hay_distritos = not dis.empty
    inc_pais = den["inc_nacional"] if den.get("inc_nacional") is not None else tasa_nacional(deps, "casos")
    mort_pais = tasa_nacional(deps, "defunciones")
    geo_props = {f["properties"]["IDDIST"]: f["properties"] for f in den["geo_dist"]["features"]}
    # Provincias (4 primeros dígitos del ubigeo) y distritos, con su nombre
    provincias = {}
    for u, pr in geo_props.items():
        provincias.setdefault(u[:4], (pr["NOMBPROV"], pr["NOMBDEP"]))
    for u, pv, dp in zip(dis["ubigeo"], dis["provincia"], dis["dpto"]):
        provincias.setdefault(u[:4], (pv or f"Provincia {u[:4]}", dp))
    distritos = {u: (dt, provincias.get(u[:4], ("", dp))[0], dp) for u, dt, dp in zip(dis["ubigeo"], dis["distrito"], dis["dpto"])}
    ranking = dis.sort_values("casos", ascending=False)["ubigeo"].tolist()

    def dep_de(dep):
        return dpto_de_ambito(den, dep if dep in ambitos else nacional) or NACIONAL

    def zona(dep, prov):
        """Distritos de la zona elegida (todo el Perú, un departamento o una provincia)."""
        if prov:
            return dis[dis["ubigeo"].str[:4] == prov]
        d = dep_de(dep)
        return dis if d == NACIONAL else dis[dis["dpto"] == d]

    def lugar_de(dep, prov, dist):
        d = dep_de(dep)
        if dist in distritos:
            nombre, pv, dp = distritos[dist]
            return f"{nombre} ({nombre_visible(dp)})"
        if prov in provincias:
            return f"Provincia de {provincias[prov][0]} ({nombre_visible(provincias[prov][1])})"
        return "Todo el Perú" if d == NACIONAL else etiqueta_ambito(dep, nacional)

    # ---- Ubicación: departamento -> provincia -> distrito (y clics en el mapa) --------------------
    @app.callback(Output("dengue-dpto", "value"), Output("dengue-prov", "value"), Output("dengue-prov", "options"),
                  Output("dengue-prov", "disabled"), Output("dengue-dist", "value"), Output("dengue-dist", "options"),
                  Output("dengue-dist", "disabled"), Output("dengue-nivel", "value"), Output("dengue-nivel", "options"),
                  Input("dengue-dpto", "value"), Input("dengue-prov", "value"), Input("dengue-dist", "value"),
                  Input("dengue-graf-2", "clickData"), Input("dengue-btn-reiniciar", "n_clicks"),
                  State("dengue-nivel", "value"), prevent_initial_call=True)   # al abrir, todo ya está en «todo el Perú»
    @seguro
    def ubicar_dengue(dep, prov, dist, clic, _n, nivel):
        return ubicar_logica(ctx.triggered_id, dep, prov, dist, clic, nivel)

    def ubicar_logica(origen, dep, prov, dist, clic, nivel):
        """Perú -> departamento (sus provincias) -> provincia (sus distritos) -> distrito (solo él)."""
        dep = dep if dep in ambitos else nacional
        if origen == "dengue-btn-reiniciar":
            dep, prov, dist, nivel = nacional, None, None, "division"
        elif origen == "dengue-graf-2":
            lugar = str((((clic or {}).get("points") or [{}])[0]).get("location", ""))
            if lugar in distritos or lugar in geo_props:                         # clic en un distrito
                dist, prov, nivel = lugar, lugar[:4], "distritos"
                d = distritos[lugar][2] if lugar in distritos else geo_props[lugar]["NOMBDEP"]
                dep = d if d in ambitos else dep
            elif lugar in provincias:                                           # clic en una provincia
                prov, dist, nivel = lugar, None, "distritos"
                dep = provincias[lugar][1] if provincias[lugar][1] in ambitos else dep
            elif lugar in ambitos:                                              # clic en un departamento
                dep, prov, dist, nivel = lugar, None, None, "division"
            else:
                return [no_update] * 9
        elif origen == "dengue-dpto":
            prov = dist = None
            nivel = "division"
        elif origen == "dengue-prov":
            dist = None
            nivel = "distritos" if prov else "division"
        elif origen == "dengue-dist":
            if dist:
                prov, nivel = dist[:4], "distritos"
        d = dep_de(dep)
        nac = d == NACIONAL
        opciones_prov = [] if nac else sorted(
            ({"label": nombre, "value": k} for k, (nombre, dp) in provincias.items() if dp == d), key=lambda o: o["label"])
        if prov:
            lista = [(u, v) for u, v in distritos.items() if u[:4] == prov]
        else:
            lista = [] if nac else [(u, v) for u, v in distritos.items() if v[2] == d]
        opciones_dist = sorted(({"label": v[0] if prov else f"{v[0]} ({v[1]})", "value": u} for u, v in lista),
                               key=lambda o: o["label"])
        # «Mapa por»: Perú -> Departamentos | Distritos; un departamento -> Provincias | Distritos; más abajo, Distritos
        pildora = lambda k, nombre, ic: {"label": html.Span([icono(ic), nombre], className="pildora"), "value": k}
        if prov or dist:
            opciones_nivel, nivel = [pildora("distritos", "Distritos", "cuadricula")], "distritos"
        else:
            opciones_nivel = [pildora("division", "Departamentos" if nac else "Provincias", "mapa"),
                              pildora("distritos", "Distritos", "cuadricula")]
        if not hay_distritos:   # solo la sala diaria: sin provincias ni distritos
            return (dep, None, [], True, None, [], True, "division",
                    [pildora("division", "Departamentos", "mapa")])
        return dep, prov, opciones_prov, nac, dist, opciones_dist, nac, nivel, opciones_nivel

    # ---- Barra lateral, banda y tarjetas -------------------------------------------------------------------
    tarjetas = list(TARJETAS_DENGUE)

    def frase(inicio, casos, defunciones, dep=None, nota=None):
        """'En el Perú, al 18 de diciembre de 2026, se notificaron 180 666 casos de dengue y 321 defunciones (251 por
        dengue y 70 en investigación).' El detalle de las defunciones sale de la sala diaria (Perú o departamento)."""
        casos, defunciones = int(casos or 0), int(defunciones or 0)
        detalle = ""
        if dep is not None and defunciones and "def_investigacion" in deps.columns:
            filas = deps if dep == NACIONAL else (deps.loc[[dep]] if dep in deps.index else deps.iloc[0:0])
            confirmadas, investigacion = filas["def_dengue"].sum(), filas["def_investigacion"].sum()
            if not filas.empty and confirmadas + investigacion == defunciones and investigacion > 0:
                detalle = f" ({numero(confirmadas)} por dengue y {numero(investigacion)} en investigación)"
        salida = [f"{inicio} notificaron ", html.Strong(f"{numero(casos)} caso{'s' if casos != 1 else ''} de dengue"),
                  " y ", html.Strong(f"{numero(defunciones)} defunci{'ones' if defunciones != 1 else 'ón'}"),
                  detalle + "."]
        if nota:   # provincia o distrito: su fecha es la del reporte semanal
            salida += [html.Br(), html.Span(nota, style={"opacity": 0.8, "fontSize": "0.9em"})]
        return salida

    def dep_semanal(d):
        """Casos e incidencia del departamento con la misma fecha que sus distritos (suma de sus distritos y
        población del CDC). Sin sala diaria, los del departamento."""
        if not aparte:
            return ((float(deps.at[d, "casos"]), deps.at[d, "incidencia"]) if d in deps.index else (None, np.nan))
        casos = float(dis.loc[dis["dpto"] == d, "casos"].sum())
        pob = deps.at[d, "poblacion"] if d in deps.index else np.nan
        return casos, (casos / pob * 100000 if pob and not pd.isna(pob) else np.nan)
    aviso_dis = ("La sala diaria del CDC-MINSA no publica cifras por provincia ni por distrito: estas son del último "
                 "reporte semanal." if aparte else None)

    @app.callback([Output("dengue-lateral-lugar", "children"), Output("dengue-titulo", "children"),
                   Output("dengue-sub", "children")]
                  + [Output(f"dengue-kpi-{k}-{parte}", "children") for k in tarjetas
                     for parte in ("titulo", "valor", "nota")],
                  Input("dengue-dpto", "value"), Input("dengue-prov", "value"), Input("dengue-dist", "value"))
    @seguro
    def actualizar_resumen_dengue(dep, prov, dist):
        dep = dep if dep in ambitos else nacional
        d = dep_de(dep)
        lugar = lugar_de(dep, prov, dist)
        pais = resumen_dengue(den, nacional)
        casos_pais, def_pais = pais["casos"] or 0, pais["def"] or 0
        al = f"Al {fecha_larga(hasta)}"
        dia_mes = lambda f: f"{f.day} de {MESES_LARGOS[f.month - 1]}"
        por_100 = lambda defs, casos: (f"{numero(defs / casos * 100, 2)} defunciones por cada 100 casos" if defs
                                       else "Sin defunciones")
        unidad = html.Span(f" por {POB_DENGUE}", className="kpi-unidad")
        pct = lambda a, b: f"{numero(a / b * 100, 1)} %" if b else "—"
        if dist in distritos:                                   # ---- un distrito
            r = dis[dis["ubigeo"] == dist].iloc[0]
            casos, defs, inc = float(r["casos"] or 0), float(r["defunciones"] or 0), r["incidencia"]
            casos_dep, inc_dep = dep_semanal(d)
            puesto = ranking.index(dist) + 1 if dist in ranking else None
            al = f"Al {fecha_larga(hasta_dis)}"
            sub = frase(f"En el distrito de {r['distrito']} (provincia de {distritos[dist][1]}), al "
                        f"{fecha_larga(hasta_dis)}, se", casos, defs, nota=aviso_dis)
            valores = [f"Casos de dengue {anio}", [html.Span(numero(casos))],
                       f"{al} · puesto {numero(puesto)} de {numero(len(ranking))} distritos" if puesto else al,
                       f"Defunciones {anio}", [html.Span(numero(defs))],
                       por_100(defs, casos) if casos else "Sin casos",
                       f"Casos por {POB_DENGUE}", [html.Span("—" if pd.isna(inc) else numero(inc))],
                       f"{nombre_visible(d)}: {numero(inc_dep)}" if not pd.isna(inc_dep) else "",
                       f"Participación en {nombre_visible(d)}", [html.Span(pct(casos, casos_dep) if casos_dep else "—")],
                       "del total de casos del departamento"]
        elif prov in provincias:                                # ---- una provincia
            z = zona(dep, prov)
            casos, defs = float(z["casos"].sum()), float(z["defunciones"].sum())
            con = z[z["casos"] > 0]
            casos_dep = dep_semanal(d)[0]
            top = con.sort_values("casos", ascending=False).head(1)
            al = f"Al {fecha_larga(hasta_dis)}"
            sub = frase(f"En la provincia de {provincias[prov][0]} ({nombre_visible(d)}), al {fecha_larga(hasta_dis)}, se",
                        casos, defs, nota=aviso_dis)
            valores = [f"Casos de dengue {anio}", [html.Span(numero(casos))], f"{al} · {pct(casos, casos_dep)} del departamento",
                       f"Defunciones {anio}", [html.Span(numero(defs))],
                       por_100(defs, casos) if casos else "Sin casos",
                       "Distritos con casos", [html.Span(numero(len(con))), html.Span(f" de {len(z)}", className="kpi-unidad")],
                       "Distritos de la provincia",
                       "Distrito con más casos", top["distrito"].iloc[0] if not top.empty else "—",
                       f"{numero(top['casos'].iloc[0])} casos · {numero(top['incidencia'].iloc[0])} por {POB_DENGUE}"
                       if not top.empty else ""]
        elif d != NACIONAL:                                     # ---- un departamento
            fila = deps.loc[d] if (dep == d and d in deps.index) else None
            res = resumen_dengue(den, dep)
            casos = float(fila["casos"]) if fila is not None else (res["casos"] or 0)
            defs = float(fila["defunciones"]) if fila is not None else (res["def"] or 0)
            inc = fila["incidencia"] if fila is not None else None
            mort = fila["mortalidad"] if fila is not None else None
            sub = frase(f"En {lugar}, al {fecha_larga(hasta)}, se", casos, defs, dep=d if fila is not None else None)
            valores = [f"Casos de dengue {anio}", [html.Span(numero(casos))], f"{al} · {pct(casos, casos_pais)} del país",
                       f"Defunciones {anio}", [html.Span(numero(defs))],
                       f"{pct(defs, def_pais)} del país" + (f" · {por_100(defs, casos)}" if casos else ""),
                       f"Casos por {POB_DENGUE}", [html.Span("—" if inc is None or pd.isna(inc) else numero(inc))],
                       f"Perú: {numero(inc_pais)}" if inc_pais is not None else "",
                       f"Defunciones por {POB_DENGUE}",
                       [html.Span("—" if mort is None or pd.isna(mort) else numero(mort, 1))],
                       f"Perú: {numero(mort_pais, 1)}" if mort_pais is not None else ""]
        else:                                                   # ---- todo el Perú
            se = den.get("se_corte", den["se"])   # con la sala diaria, hasta el corte (semana en curso incluida)
            s = den["semanal"]
            s = s[(s["amb"] == nacional) & (s["anio"] == anio) & (s["se"] <= se) & (s["se"] > se - SEMANAS_RECIENTES_DENGUE)]
            c6, d6 = float(s["casos"].sum()), (float(s["def"].sum()) if s["def"].notna().any() else None)
            inicio_6 = inicio_se(anio, se - SEMANAS_RECIENTES_DENGUE + 1)
            sub = frase(f"En el Perú, al {fecha_larga(hasta)}, se", casos_pais, def_pais, dep=NACIONAL)
            mayor = deps.loc[deps["incidencia"].idxmax()] if deps["incidencia"].notna().any() else None
            valores = [
                f"Casos de dengue {anio}", [html.Span(numero(casos_pais))],
                f"{al} · " + cambio_texto(casos_pais, pais["casos_ant"], f"{anio - 1} a la misma fecha"),
                f"Defunciones {anio}", [html.Span(numero(def_pais))],
                cambio_texto(def_pais, pais["def_ant"], str(anio - 1))
                + (f" · {numero(pais['letalidad'], 2)} defunciones por cada 100 casos" if pais["letalidad"] is not None else ""),
                f"Casos en las últimas {SEMANAS_RECIENTES_DENGUE} semanas", [html.Span(numero(c6))],
                f"Del {dia_mes(inicio_6)} al {dia_mes(hasta)}"
                + (f" · {numero(c6 / casos_pais * 100, 0)} % del año" if casos_pais else ""),
                f"Casos por {POB_DENGUE}", [html.Span(numero(inc_pais) if inc_pais is not None else "—")],
                (f"Valor más alto: {mayor['nombre']} ({numero(mayor['incidencia'])})" if mayor is not None else "")]
        hasta_lugar = hasta_dis if (dist in distritos or prov in provincias) else hasta
        return [lugar, f"{lugar}: dengue al {fecha_larga(hasta_lugar)}", sub] + valores

    # ---- Gráfico 1: evolución semanal ------------------------------------------------------------------------
    @app.callback(Output("dengue-graf-1", "figure"), Output("dengue-graf-1-titulo", "children"),
                  Output("dengue-graf-1-unidad", "children"), Output("dengue-graf-1-nota", "children"),
                  Input("dengue-indicador", "value"), Input("dengue-dpto", "value"),
                  Input("dengue-prov", "value"), Input("dengue-dist", "value"))
    @seguro
    def actualizar_evolucion_dengue(indicador, dep, prov=None, dist=None):
        serie = ambito_semanal(den, dep if dep in ambitos else nacional)
        lugar = "Perú" if serie == nacional else etiqueta_ambito(serie, nacional)
        # Con un departamento, provincia o distrito elegido, la serie semanal es de un ámbito mayor (el CDC-MINSA no
        # la publica por distrito): el subtítulo lo dice en rojo. Con «Todo el Perú», no aparece.
        de_mayor_ambito = serie != dep or prov in provincias or dist in distritos
        nivel_serie = "nacional" if serie == nacional else "departamental"

        def subtitulo(texto):
            if not de_mayor_ambito:
                return f"({texto})"
            return [f"({texto}) ", html.Span(f"Serie disponible solo a nivel {nivel_serie}", className="unidad-aviso")]
        nota = lambda texto: [html.Strong("Nota: "), texto, html.Br()]
        se, se_corte = den["se"], den.get("se_corte", den["se"])
        se_prel = min(den.get("se_preliminar", se), se)
        en_curso = ""   # con la sala diaria: la semana del corte aún no termina
        if se_corte > se:
            en_curso = (f" La semana en curso (del {rango_corto(inicio_se(anio, se_corte), hasta)}) aún está "
                        "incompleta: no se grafica, pero sí se suma en los totales.")
        def periodo(columna, desde):
            anios = sorted(a for a in semanas_dengue(den, serie, columna) if desde <= a <= anio)
            return f"{anios[0]}–{anio}" if anios and anios[0] < anio else str(anio)
        if indicador == "defunciones":
            per = periodo("def", anio - 1)
            linea = f"; línea discontinua: {anio - 1}" if "–" in per else ""
            inicio_rec = inicio_se(anio, se_corte - SEMANAS_RECIENTES_DENGUE + 1)
            return (grafico_defunciones_semanales_dengue(den, serie),
                    f"Defunciones semanales por dengue, {per}: {lugar}", subtitulo("Número de defunciones"),
                    nota(f"barras: {anio}{linea}. En azul, las últimas {SEMANAS_RECIENTES_DENGUE} semanas epidemiológicas "
                         f"(desde el {inicio_rec.day} {MESES_CORTOS[inicio_rec.month - 1]})." + en_curso))
        prel = ("La última semana es preliminar" if se_prel >= se
                else f"Las últimas {se - se_prel + 1} semanas son preliminares")
        return (grafico_casos_semanales_dengue(den, serie),
                f"Casos semanales de dengue, {periodo('casos', anio - 3)}: {lugar}", subtitulo("Número de casos"),
                nota(f"cada serie anual se presenta por semana epidemiológica sobre el calendario de {anio}; en rojo, la "
                     f"semana con el mayor número de casos de cada año. {prel} (línea punteada)." + en_curso))

    # Al elegir un departamento, una provincia o un distrito, la página baja al mapa (Gráfico N.º 2), que es donde se
    # ve la selección, y lo resalta un momento. Si el mapa ya está a la vista, no se mueve.
    app.clientside_callback(
        ('function(dep, prov, dist){'
         '  var dc = window.dash_clientside;'
         '  if((!dep || dep === "__NACIONAL__") && !prov && !dist){ return dc.no_update; }'
         '  var intentos = 0;'
         '  function ir(){'
         '    var g = document.getElementById("dengue-graf-2");'
         '    if(!g && intentos++ < 40){ setTimeout(ir, 150); return; }'
         '    if(!g){ return; }'
         '    var caja = g.closest(".panel") || g;'
         '    var r = caja.getBoundingClientRect();'
         '    if(r.top >= 0 && r.top < window.innerHeight * 0.45){ return; }'
         '    caja.scrollIntoView({behavior: "smooth", block: "start"});'
         '    caja.classList.remove("destacado-alerta"); void caja.offsetWidth; caja.classList.add("destacado-alerta");'
         '    setTimeout(function(){ caja.classList.remove("destacado-alerta"); }, 3600);'
         '  }'
         '  setTimeout(ir, 250);'
         '  return Date.now();'
         '}').replace("__NACIONAL__", nacional),
        Output("dengue-scroll", "data"), Input("dengue-dpto", "value"), Input("dengue-prov", "value"),
        Input("dengue-dist", "value"), prevent_initial_call=True)

    # ---- Gráficos 2 (mapa) y 3 (ranking): por departamentos o por distritos ------------------------------------
    @lru_cache(maxsize=96)
    def mapa_y_ranking(indicador, nivel, dep, prov, dist):
        """Perú: departamentos (o todos los distritos) · departamento: sus provincias (o sus distritos) ·
        provincia: sus distritos · distrito: solo él (y el ranking de los distritos de su provincia)."""
        d = dep_de(dep)
        defunciones = indicador == "defunciones"
        col = unidad = "defunciones" if defunciones else "casos"
        de_que = "Defunciones por dengue" if defunciones else "Casos de dengue"
        numero_de = "Número de defunciones por dengue" if defunciones else "Número de casos de dengue"
        nota_inc = ("casos por cada 100 000 habitantes, con la población que publica el Centro Nacional de "
                    "Epidemiología, Prevención y Control de Enfermedades del Ministerio de Salud.")
        if dist:
            prov = dist[:4]
        al_dis = f"; al {hasta_dis:%d/%m/%Y}" if aparte else ""   # provincias y distritos: fecha de la sala semanal
        if not hay_distritos:   # solo la sala diaria: siempre el mapa por departamentos
            prov = dist = None
            nivel = "division"
        if (d == NACIONAL or not hay_distritos) and not prov and nivel != "distritos":   # ---- por departamentos
            if defunciones:
                mapa = grafico_mapa_departamentos_dengue(den, "mortalidad", 1, "Sin defunciones",
                                                         f"defunciones por {POB_DENGUE}", geo_dptos, d)
                t2, u2 = (f"Defunciones por dengue por {POB_DENGUE}, {anio}",
                          f"(Defunciones por {POB_DENGUE}, por departamento)")
                n2 = ("defunciones por cada 100 000 habitantes, con la población que publica el Centro Nacional de "
                      "Epidemiología, Prevención y Control de Enfermedades del Ministerio de Salud." if den["pob_cdc"]
                      else "defunciones por cada 100 000 habitantes.")
            else:
                mapa = grafico_mapa_departamentos_dengue(den, "incidencia", 0, "Sin casos", f"casos por {POB_DENGUE}",
                                                         geo_dptos, d)
                t2, u2, n2 = (f"Casos de dengue por {POB_DENGUE}, {anio}", f"(Casos por {POB_DENGUE}, por departamento)",
                              nota_inc)
            barras = grafico_barras_dengue(deps, col, unidad, d)
            t3, u3 = f"{numero_de} por departamento, {anio}", f"(Número de {unidad})"
        elif d != NACIONAL and not prov and nivel != "distritos":         # ---- un departamento por provincias
            nombre = nombre_visible(d)
            mapa = grafico_mapa_provincias_dengue(den, indicador, d, geo_dptos)
            t2, u2 = f"{numero_de} por provincia, {anio}: {nombre}", f"(Número de {unidad}{al_dis})"
            n2 = (f"número de {unidad} por provincia (suma de sus distritos). No se presentan las cifras por cada 100 000 "
                  "habitantes porque el Ministerio de Salud no publica la población por provincia."
                  + (f" Las cifras por provincia salen del reporte semanal del CDC-MINSA (al {fecha_larga(hasta_dis)}); "
                     f"el total del departamento, de la sala diaria (al {fecha_larga(hasta)})." if aparte else ""))
            tabla, _ = provincias_dengue(den, d)
            barras = grafico_barras_dengue(tabla, col, unidad, None)
            t3, u3 = f"{numero_de} por provincia, {anio}: {nombre}", f"(Número de {unidad}{al_dis})"
        else:                                                              # ---- distritos
            if dist in distritos:
                area = f"distrito de {distritos[dist][0]}"
            elif prov in provincias:
                area = f"provincia de {provincias[prov][0]}"
            else:
                area = "Perú" if d == NACIONAL else nombre_visible(d)
            mapa = grafico_mapa_distritos_dengue(den, indicador, d, prov, dist, geo_dptos)
            if defunciones:
                t2, u2, n2 = (f"Número de defunciones por dengue por distrito, {anio}: {area}",
                              f"(Número de defunciones{al_dis})", "número de defunciones por dengue en cada distrito.")
            else:
                t2, u2 = (f"Casos de dengue por {POB_DENGUE} por distrito, {anio}: {area}",
                          f"(Casos por {POB_DENGUE}{al_dis})")
                n2 = (f"{nota_inc} La escala es la misma del mapa por departamentos (hasta "
                      f"{numero(deps['incidencia'].max())}); los distritos que la superan se representan con el tono "
                      "más oscuro.")
            z = zona(dep, prov)
            etiquetas = []
            for _, r in z.iterrows():
                extra = "" if prov else (f" ({nombre_visible(r['dpto'])})" if d == NACIONAL else f" ({r['provincia']})")
                etiquetas.append(f"{r['distrito']}{extra}")
            tabla = pd.DataFrame({"nombre": etiquetas, col: z[col].values}, index=z["ubigeo"].values)
            repetidos = tabla["nombre"].duplicated(keep=False)
            tabla.loc[repetidos, "nombre"] = tabla.loc[repetidos, "nombre"] + " · " + tabla.index[repetidos]
            barras = grafico_barras_dengue(tabla, col, unidad, dist, tope=25 if prov else 20)
            donde = f"provincia de {provincias[prov][0]}" if prov in provincias else area
            t3 = f"Distritos con más {unidad} de dengue, {anio}: {donde}"
            u3 = f"(Número de {unidad}" + ("" if prov else "; los 20 primeros") + al_dis + ")"
            if aparte:
                n2 += (f" Las cifras por distrito salen del reporte semanal del CDC-MINSA (al {fecha_larga(hasta_dis)}); "
                       "la sala diaria solo publica totales por departamento.")
        nota = [html.Strong("Nota: "), n2, html.Br()]
        # se guarda ya convertido a JSON: la segunda vez que se pide, sale al instante
        return json.loads(mapa.to_json()), t2, u2, nota, json.loads(barras.to_json()), t3, u3

    @app.callback([Output(f"dengue-graf-{g}{parte}", prop) for g, parte, prop in (
                      (2, "", "figure"), (2, "-titulo", "children"), (2, "-unidad", "children"), (2, "-nota", "children"),
                      (3, "", "figure"), (3, "-titulo", "children"), (3, "-unidad", "children"))],
                  Input("dengue-indicador", "value"), Input("dengue-nivel", "value"), Input("dengue-dpto", "value"),
                  Input("dengue-prov", "value"), Input("dengue-dist", "value"))
    @seguro
    def actualizar_mapa_dengue(indicador, nivel, dep, prov, dist):
        dep = dep if dep in ambitos else nacional
        return list(mapa_y_ranking(indicador, nivel, dep, prov or None, dist or None))

    PRUEBAS_DENGUE.update(ubicar=ubicar_logica, resumen=actualizar_resumen_dengue,
                          evolucion=actualizar_evolucion_dengue, mapa=actualizar_mapa_dengue, nacional=nacional)

# ---- 6.9 Emergencias (SINPAD) ------------------------------------------------------------------
def porcentaje(parte, total):
    return f"{numero(parte / total * 100, 0)} %" if total else "0 %"


def periodo_lateral(periodo, valor):
    """Texto grande de la barra lateral: 'Nov 2026', '23–29 nov' o 'Vie 27 nov'."""
    inicio, fin = periodo_rango(periodo, valor)
    if periodo == "mes":
        return f"{MESES[inicio.month - 1][:3]} {inicio.year}"
    if periodo == "semana":
        ultimo = fin - pd.Timedelta(days=1)
        return f"{inicio.day}–{ultimo.day} {MESES[ultimo.month - 1][:3].lower()}"
    return dia_corto(inicio)


def lugares_sinpad(d):
    """Nombre del departamento para los gráficos (Lima Metropolitana y Lima Provincia por separado)."""
    return np.where(d["dpto"] == "LIMA", d["dep_sinpad"].str.title(), d["dpto"].map(nombre_visible))


def registrar_callbacks_sinpad(app, geo_dptos):
    """Los datos se toman cada vez de sinpad_vigente(): así se usa el historial más reciente de GitHub."""
    filtros = [Input("sin-periodo", "value"), Input("sin-fecha", "value"), Input("sin-nivel", "value"),
               Input("sin-peligro", "value"), Input("sin-dpto", "value")]

    def vigente(dpto):
        sin = sinpad_vigente()
        if sin is None:
            return None, dpto
        return sin, (dpto if dpto == NACIONAL or dpto in set(sin["datos"]["dpto"]) else NACIONAL)

    # Periodo -> fechas que se pueden elegir (la más reciente)
    @app.callback(Output("sin-fecha", "options"), Output("sin-fecha", "value"), Input("sin-periodo", "value"),
                  prevent_initial_call=True)
    def cambiar_periodo(periodo):
        sin = sinpad_vigente()
        if sin is None:
            return no_update, no_update
        opciones = opciones_periodo(sin, periodo)
        return opciones, opciones[0]["value"]

    # Clic en el mapa -> departamento de esa provincia; botón -> sin filtros
    @app.callback(Output("sin-dpto", "value"), Output("sin-nivel", "value"), Output("sin-peligro", "value"),
                  Input("sin-graf-1", "clickData"), Input("sin-btn-reiniciar", "n_clicks"),
                  State("sin-dpto", "value"), prevent_initial_call=True)
    def sincronizar_sinpad(clic, _n, actual):
        if ctx.triggered_id == "sin-btn-reiniciar":
            return NACIONAL, [], []
        sin = sinpad_vigente()
        if sin is None:
            return no_update, no_update, no_update
        punto = ((clic or {}).get("points") or [{}])[0]
        prov_a_dpto = {f["properties"]["IDPROV"]: f["properties"]["NOMBDEP"] for f in sin["geo_prov"]["features"]}
        dpto = prov_a_dpto.get(str(punto.get("location", "")))
        if dpto not in set(sin["datos"]["dpto"]):
            return no_update, no_update, no_update
        return (NACIONAL if dpto == actual else dpto), no_update, no_update

    # Barra lateral, banda azul y las 4 tarjetas
    tarjetas = list(TARJETAS_SINPAD)

    @app.callback([Output("sin-lateral-periodo", "children"), Output("sin-lateral-lugar", "children"),
                   Output("sin-titulo", "children"), Output("sin-sub", "children"),
                   Output("sin-kpi-lugar-titulo", "children"),
                   Output("sin-kpi-peligro-valor", "className"), Output("sin-kpi-lugar-valor", "className")]
                  + [Output(f"sin-kpi-{k}-{parte}", "children") for k in tarjetas for parte in ("valor", "nota")],
                  *filtros)
    def actualizar_resumen_sinpad(periodo, fecha, niveles, peligros, dpto):
        sin, dpto = vigente(dpto)
        if sin is None or not fecha:
            return [no_update] * (7 + 2 * len(tarjetas))
        d = sinpad_del(sin, periodo, fecha, niveles, peligros, dpto)
        nacional = dpto == NACIONAL
        lugar = "Todo el Perú" if nacional else nombre_visible(dpto)
        texto_periodo = periodo_texto(periodo, fecha)
        n = len(d)
        n45 = int((d["nivel"] >= 4).sum())
        n_dist = d.groupby(["dpto", "provincia", "distrito"]).ngroups if n else 0
        grupo = d["dpto"] if nacional else d["provincia_txt"]
        n_grupos = grupo.nunique()
        nombre_grupo = "departamento" if nacional else "provincia"
        conteo_peligro = d["peligro_txt"].value_counts()
        conteo_lugar = (pd.Series(lugares_sinpad(d)) if nacional else d["provincia_txt"]).value_counts()
        elegidos = []
        if niveles and set(niveles) != set(COLORES_NIVEL):
            elegidos.append(", ".join(nivel_nombre(k) for k in sorted(niveles)))
        if peligros:
            elegidos.append(", ".join(p.capitalize() for p in peligros))
        hasta = sin["hasta"]
        en_curso = periodo_rango(periodo, fecha)[1] > hasta   # el periodo todavía no termina
        inicio_frase = (f"Hasta el {fecha_texto(hasta, con_anio=False)} a las {hasta:%H:%M}, se registraron "
                        if en_curso else "Se registraron ")
        if n:
            resumen = [inicio_frase, html.Strong(f"{numero(n)} emergencia{'s' if n != 1 else ''}"),
                       f" en {numero(n_dist)} distrito{'s' if n_dist != 1 else ''} de {n_grupos} "
                       f"{nombre_grupo}{'s' if n_grupos != 1 else ''}; ", html.Strong(numero(n45)),
                       f" {'fueron' if n45 != 1 else 'fue'} de nivel 4 o 5. El peligro más frecuente fue ",
                       html.Strong(conteo_peligro.index[0].lower()), f" ({numero(conteo_peligro.iloc[0])})."]
        else:
            resumen = ["No se registran emergencias para la selección."]
        if elegidos:
            resumen.append(f" Filtros aplicados: {' · '.join(elegidos)}.")
        texto = "kpi-valor kpi-valor-texto"
        valores = [
            [html.Span(numero(n))],
            f"en {numero(n_dist)} distritos de {n_grupos} {nombre_grupo}s" if n else "—",
            [html.Span(numero(n45)), html.Span(f" de {numero(n)}", className="kpi-unidad")],
            (f"{porcentaje(n45, n)} del total · nivel 3: {int((d['nivel'] == 3).sum())}") if n else "—",
            conteo_peligro.index[0] if n else "—",
            f"{numero(conteo_peligro.iloc[0])} emergencias ({porcentaje(conteo_peligro.iloc[0], n)})" if n else "—",
            conteo_lugar.index[0] if n else "—",
            f"{numero(conteo_lugar.iloc[0])} emergencias ({porcentaje(conteo_lugar.iloc[0], n)})" if n else "—"]
        return [periodo_lateral(periodo, fecha), lugar, f"{lugar}, {texto_periodo}", resumen,
                f"{nombre_grupo.capitalize()} con más emergencias", texto, texto] + valores

    # Mapa (gráfico 1) y gráficos 2 (peligros) y 3 (departamentos o provincias)
    @app.callback([Output(f"sin-graf-{g}{parte}", prop) for g in (1, 2, 3)
                   for parte, prop in (("", "figure"), ("-titulo", "children"), ("-unidad", "children"))],
                  *filtros, Input("sin-modo", "value"))
    def actualizar_graficos_sinpad(periodo, fecha, niveles, peligros, dpto, modo):
        sin, dpto = vigente(dpto)
        if sin is None or not fecha:
            return [no_update] * 9
        d = sinpad_del(sin, periodo, fecha, niveles, peligros, dpto)
        nacional = dpto == NACIONAL
        donde = "el Perú" if nacional else nombre_visible(dpto)
        texto_periodo = periodo_texto(periodo, fecha)
        unidad_1 = {"conteo": "(N.º de emergencias registradas en cada provincia)",
                    "nivel": "(Nivel de emergencia más alto registrado en cada provincia)"}[modo]
        por_nivel = "(N.º de emergencias, según el nivel de emergencia)"
        g3 = d.assign(lugar=lugares_sinpad(d)) if nacional else d.assign(lugar=d["provincia_txt"].replace("", "—"))
        return (grafico_mapa_sinpad(sin, d, modo, dpto, geo_dptos),
                f"Mapa de emergencias por provincia: {donde}, {texto_periodo}", unidad_1,
                grafico_ranking_sinpad(d, "peligro_txt", TOP_PELIGROS),
                f"Emergencias por peligro principal: {donde}, {texto_periodo}", por_nivel,
                grafico_ranking_sinpad(g3, "lugar", 26 if nacional else 15),
                f"Emergencias por {'departamento' if nacional else 'provincia'}: {donde}, {texto_periodo}", por_nivel)

    # Detalle (al lado del mapa)
    @app.callback(Output("sin-tabla", "children"), Output("sin-tabla-titulo", "children"),
                  Output("sin-tabla-conteo", "children"), *filtros)
    def actualizar_tabla_sinpad(periodo, fecha, niveles, peligros, dpto):
        sin, dpto = vigente(dpto)
        if sin is None or not fecha:
            return no_update, no_update, no_update
        d = sinpad_del(sin, periodo, fecha, niveles, peligros, dpto)
        lugar = "todo el Perú" if dpto == NACIONAL else nombre_visible(dpto)
        n = len(d)
        return (tabla_sinpad(d), f"emergencias en {lugar}, {periodo_texto(periodo, fecha)}",
                f"{numero(n)} emergencia{'s' if n != 1 else ''}" + (" (se muestran las 400 más recientes)" if n > 400 else ""))

# =============================================================================
# 7. EJECUTAR
# =============================================================================
GEOJSON = cargar_geojson()
CLIMA = cargar_clima()
BASE_ID = cargar_id()
INFORM = cargar_inform()
LATAM = cargar_latam()
COSTOS = cargar_costos()
PRONOSTICO = iniciar_pronostico()   # web del SENAMHI (o el Excel, si la web no responde)
DENGUE = cargar_dengue()            # Excel del CDC-MINSA: sala diaria (dengue_diario_actual.xlsx) + semanal (CDC_Dengue_*.xlsx)
SINPAD = iniciar_sinpad()           # sinpad_emergencias.csv (y cada 30 minutos revisa si en GitHub hay uno nuevo)

try:   # comprimir (gzip) lo que se envía al navegador: los mapas pesan ~6 veces menos (requirements: flask-compress)
    import flask_compress  # noqa: F401
    COMPRIMIR = True
except ImportError:
    COMPRIMIR = False
app = Dash(__name__, title=f"{TITULO_PORTADA} | Perú", external_stylesheets=[URL_FUENTES],
           suppress_callback_exceptions=True,  # las páginas se dibujan según la dirección
           compress=COMPRIMIR,
           meta_tags=[{"name": "viewport", "content": "width=device-width, initial-scale=1"}])
app.index_string = PAGINA
server = app.server


@server.before_request
def revisar_pronostico_al_visitar():   # cada visita revisa si toca traer datos nuevos (en segundo plano)
    try:
        revisar_pronostico()
        revisar_sinpad()
    except Exception:
        pass


@server.route("/dengue-estado")
def estado_dengue():
    """Para revisar la página del dengue sin el navegador: prueba cada parte y muestra el error si lo hay."""
    import traceback
    from flask import jsonify
    if DENGUE is None:
        return jsonify({"dengue": "no se cargó: faltan dengue_diario_actual.xlsx y CDC_Dengue_*.xlsx junto a app.py "
                                  "o no se pudieron leer (mira los logs de Render)"})
    p = PRUEBAS_DENGUE
    nac = p.get("nacional")
    pruebas = {
        "ubicacion (elegir Piura)": lambda: p["ubicar"]("dengue-dpto", "PIURA", None, None, None, "division"),
        "mapa de provincias (Piura)": lambda: p["mapa"].__wrapped__("casos", "division", "PIURA", None, None),
        "mapa de un distrito": lambda: p["mapa"].__wrapped__("casos", "distritos", "PIURA", "2001", "200101"),
        "tarjetas (Perú)": lambda: p["resumen"].__wrapped__(nac, None, None),
        "grafico 1 (contagios)": lambda: p["evolucion"].__wrapped__("casos", nac),
        "grafico 1 (defunciones)": lambda: p["evolucion"].__wrapped__("defunciones", nac),
        "mapa por departamentos": lambda: p["mapa"].__wrapped__("casos", "division", nac, None, None),
        "mapa por distritos (Perú)": lambda: p["mapa"].__wrapped__("casos", "distritos", nac, None, None),
    }
    resultado = {"archivo": DENGUE["archivo"], "datos_al": f"{fecha_datos(DENGUE):%d/%m/%Y}",
                 "sala_diaria": bool(DENGUE.get("diaria")),
                 "archivo_semanal (provincias y distritos)": DENGUE.get("archivo_semanal", DENGUE["archivo"]),
                 "provincias_y_distritos_al": (f"{DENGUE['fin_distritos']:%d/%m/%Y}" if DENGUE.get("fin_distritos")
                                               is not None else None),
                 "ultima_semana_completa": DENGUE["se"], "semana_del_corte": DENGUE.get("se_corte", DENGUE["se"]),
                 "distritos_en_mapa": len(DENGUE["geo_dist"]["features"]), "compresion": COMPRIMIR}
    for nombre, prueba in pruebas.items():
        try:
            prueba()
            resultado[nombre] = "ok"
        except Exception:
            resultado[nombre] = traceback.format_exc()[-1500:]
    resultado["ultimos_errores_en_la_pagina"] = ERRORES_DENGUE or "ninguno"
    return jsonify(resultado)


@server.route("/pronostico-estado")
def estado_pronostico():
    """Para revisar la lectura de la web del SENAMHI. Con ?actualizar=1 la intenta en ese momento."""
    from flask import jsonify, request
    if request.args.get("actualizar"):
        _actualizar_pronostico()
    datos = _PRONOSTICO["datos"]
    return jsonify({
        "origen": datos["origen"] if datos else None,
        "actualizado": datos["actualizado"] if datos else None,
        "dias": [dia_corto(f) for f in datos["fechas"]] if datos else [],
        "localidades": int(datos["datos"]["localidad"].nunique()) if datos else 0,
        "error_web": _PRONOSTICO["error"], "actualizando": _PRONOSTICO["actualizando"],
        "hora_lima": ahora_lima().strftime("%d/%m/%Y %H:%M")})


@server.route("/sinpad-estado")
def estado_sinpad():
    """Para revisar la lectura del historial del SINPAD. Con ?actualizar=1 lo trae de GitHub en ese momento."""
    from flask import jsonify, request
    if request.args.get("actualizar"):
        _SINPAD["revisado"] = 0.0
        _actualizar_sinpad()
    datos = _SINPAD["datos"]
    return jsonify({
        "origen": datos["origen"] if datos else None,
        "actualizado": datos["actualizado"] if datos else None,
        "emergencias": int(len(datos["datos"])) if datos else 0,
        "desde": datos["desde"].strftime("%d/%m/%Y") if datos else None,
        "hasta": datos["hasta"].strftime("%d/%m/%Y %H:%M") if datos else None,
        "error": _SINPAD["error"], "hora_lima": ahora_lima().strftime("%d/%m/%Y %H:%M")})


@server.route("/imagenes/<path:archivo>")
def imagen_clima(archivo):  # mapas de los índices climáticos (ICEN.jpg, ITCP.jpg, ...)
    if archivo not in IMAGENES_CLIMA.values():
        return "", 404
    return send_from_directory(CARPETA, archivo)


@server.route("/" + ARCHIVO_PORTADA)
def imagen_portada():  # la imagen de la portada se sirve desde la carpeta de app.py
    return send_from_directory(CARPETA, ARCHIVO_PORTADA)


app.layout = crear_marco()
paginas = [crear_marco(), crear_portada(CLIMA, BASE_ID, INFORM, LATAM, COSTOS, PRONOSTICO, DENGUE, SINPAD)]
if CLIMA is not None:
    paginas.append(crear_layout_clima(CLIMA))
if BASE_ID is not None:
    paginas.append(crear_layout_id(BASE_ID))
if INFORM is not None:
    paginas.append(crear_layout_inform(INFORM))
if LATAM is not None:
    paginas.append(crear_layout_latam(LATAM))
if COSTOS is not None:
    paginas.append(crear_layout_costos(COSTOS))
if PRONOSTICO is not None:
    paginas.append(crear_layout_pronostico(PRONOSTICO))
if DENGUE is not None:
    paginas.append(crear_layout_dengue(DENGUE))
if SINPAD is not None:
    paginas.append(crear_layout_sinpad(SINPAD))
app.validation_layout = html.Div(paginas)

registrar_navegacion(app, CLIMA, BASE_ID, INFORM, LATAM, COSTOS, PRONOSTICO, DENGUE)
if CLIMA is not None:
    registrar_callbacks_clima(app, CLIMA)
if BASE_ID is not None:
    registrar_callbacks_id(app, BASE_ID, GEOJSON)
if INFORM is not None:
    registrar_callbacks_inform(app, INFORM)
if LATAM is not None:
    registrar_callbacks_latam(app, LATAM)
if COSTOS is not None:
    registrar_callbacks_costos(app, COSTOS)
registrar_callbacks_pronostico(app, GEOJSON)
if DENGUE is not None:
    registrar_callbacks_dengue(app, DENGUE, GEOJSON)
registrar_callbacks_sinpad(app, GEOJSON)   # siempre: si al arrancar no había datos, igual funciona cuando lleguen

if __name__ == "__main__":
    # En JupyterLab: "external" muestra el enlace http://127.0.0.1:8050 (ábrelo en el navegador).
    # Para verlo en tu celular (misma red WiFi): cambia a host="0.0.0.0" y abre en el celular
    # http://IP-DE-TU-PC:8050  (la IP la ves con el comando ipconfig en Windows).
    app.run(jupyter_mode="external", host="127.0.0.1", port=8050, debug=True)
