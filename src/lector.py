"""
lector.py
Lee el archivo plano por bloques y construye DataFrames usando el LAYOUT.

Nunca se carga el archivo completo en memoria: con archivos de producción
(~1.3M líneas de 552 caracteres) un DataFrame de 55 columnas de str ocupa
varios GB, y al consolidar 3 archivos supera la RAM. Los bloques se parsean,
se procesan (filtro o suma, ver reglas.py) y se descartan.
"""

import pickle
from itertools import islice
from pathlib import Path

import pandas as pd

from config import BLOQUE_LINEAS, ENCODING, LAYOUT


def construir_dataframe(lineas: list, campos: list = None) -> pd.DataFrame:
    """
    Recorre LAYOUT y extrae cada campo por posición de caracter.
    Todo se trae como texto (str) y se limpia (strip); las conversiones
    de tipo (fecha, numérico) se hacen explícitamente en reglas.py,
    campo por campo, para mantener control total sobre el formato real.

    Extrae cada campo con slicing vectorizado (Series.str.slice) sobre
    todas las líneas a la vez, en lugar de armar un dict por línea con un
    loop en Python puro.

    campos: nombres de LAYOUT a extraer; None = todos. Archivo 3 solo
    necesita 7, y parsear solo esos es ~7x más barato.
    """
    serie = pd.Series(lineas)
    columnas = {
        campo["nombre"]: serie.str.slice(
            campo["inicio"] - 1, campo["inicio"] - 1 + campo["longitud"]
        ).str.strip()
        for campo in LAYOUT
        if campos is None or campo["nombre"] in campos
    }
    return pd.DataFrame(columnas)


def leer_bloques(ruta: Path, campos: list = None):
    """
    Generador: lee el archivo plano y produce un DataFrame por cada
    BLOQUE_LINEAS líneas no vacías (sin salto de línea, sin filtro de
    largo). No lleva @manejar_errores: el decorador solo envolvería la
    creación del generador, no la iteración; los errores de lectura los
    captura el llamador decorado (generar_archivo_N).
    """
    with open(ruta, "r", encoding=ENCODING, errors="replace") as f:
        lineas_utiles = (linea.rstrip("\n\r") for linea in f if linea.strip())
        while bloque := list(islice(lineas_utiles, BLOQUE_LINEAS)):
            yield construir_dataframe(bloque, campos)


def volcar_bloque(ruta: Path, df: pd.DataFrame) -> None:
    """Agrega df al final del archivo temporal `ruta` (un pickle por bloque)."""
    with open(ruta, "ab") as f:
        pickle.dump(df, f, protocol=pickle.HIGHEST_PROTOCOL)


def leer_volcado(ruta: Path):
    """Generador: devuelve en orden los DataFrames volcados en `ruta`."""
    with open(ruta, "rb") as f:
        while True:
            try:
                yield pickle.load(f)
            except EOFError:
                return
