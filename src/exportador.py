"""
exportador.py
Escribe hojas a .xlsx con formato legible: encabezado resaltado,
ancho de columna automático, encabezado congelado y formato de moneda en
columnas "monto"/"valor".

Usa xlsxwriter.Workbook(..., {"constant_memory": True}) en vez de
openpyxl: con hojas de cientos de miles/millones de filas, escribir
celda por celda es el cuello de botella real de todo el programa, más
lento que leer y parsear el archivo plano de origen. Se comparó
directamente contra openpyxl.Workbook(write_only=True) (el motor
anterior, ya optimizado con muestreo de anchos e indices_formato) con un
benchmark sobre datos sintéticos del mismo shape real (55 columnas,
~1.75M filas): XlsxWriter fue 2.52x más rápido (348s vs 878s). El modo
constant_memory transmite cada fila directamente a disco sin mantener el
worksheet completo en memoria — igual que write_only en openpyxl — a
costa de la misma restricción: las celdas de una fila deben escribirse en
orden de columna estrictamente creciente, sin poder volver atrás.

Las hojas tabulares se reciben como (total_filas, bloques): un iterable de
DataFrames que se escribe bloque a bloque, sin tener nunca la hoja completa
en memoria (ver reglas.py). Un DataFrame suelto equivale a un solo bloque.

Las columnas "fecha" YA NO reciben number_format: siguen siendo texto
(lector.py nunca las convierte a un tipo fecha real), así que ese formato
no tenía ningún efecto visual en Excel — solo costaba tiempo de escritura
sin beneficio. Solo "monto"/"valor" reciben formato de moneda.

Cualquier hoja tabular que supere LIMITE_FILAS_HOJA filas se particiona
automáticamente en varias hojas consecutivas mientras se escribe (ver
_nombres_particiones; total_filas se conoce antes de escribir, así que el
nombre "(1)", "(2)"... se decide de antemano) — Excel tiene un límite real
de 1,048,576 filas por hoja; sin esto, un resultado de negocio de más de un
millón de filas no cabría en una sola hoja y el .xlsx quedaría corrupto o
Excel se saturaría al abrirlo.

Se habilita use_zip64() en cada workbook: sin esto, XlsxWriter falla con
"Filesize would require ZIP64 extensions" en cuanto el .xlsx comprimido
supera ~4GB, algo real a esta escala (varios millones de filas x 55
columnas).
"""

import math
from itertools import chain
from pathlib import Path

import pandas as pd
import xlsxwriter

from config import LAYOUT
from utils import logger, manejar_errores

FORMATO_MONEDA = "#,##0.00"
LIMITE_FILAS_HOJA = 1_000_000
_FILAS_MUESTRA_ANCHO = 2000  # suficiente para estimar el ancho de columna sin recorrer hojas de millones de filas


def _clasificar_columnas(columnas: list) -> dict:
    """
    Determina, por nombre de columna, qué columnas necesitan formato de
    moneda (nombre contiene "monto"/"valor"). Las columnas "fecha" no
    reciben formato: siguen siendo texto, así que un number_format de
    fecha no tendría efecto visual en Excel, solo costaría tiempo de
    escritura sin beneficio.
    """
    formatos = {}
    for col_name in columnas:
        nombre = str(col_name).lower()
        if "monto" in nombre or "valor" in nombre:
            formatos[col_name] = FORMATO_MONEDA
    return formatos


def _anchos_columnas(columnas: list, muestra: pd.DataFrame = None) -> list:
    # Ancho estimado con una MUESTRA de las primeras filas, no con el
    # DataFrame completo: con hojas de cientos de miles o millones de
    # filas (ej. archivos consolidados de 3-4 planos de ~1M filas cada
    # uno), recorrer las 55 columnas completas solo para un ancho visual
    # aproximado es un costo real. El ancho es cosmético, no afecta datos.
    # muestra=None (hoja sin filas): el ancho sale solo del encabezado.
    muestra = muestra.head(_FILAS_MUESTRA_ANCHO) if muestra is not None else None
    anchos = []
    for col_name in columnas:
        # fillna("") antes de astype(str): en pandas 3.x, astype(str) sobre
        # NaN en una columna float (ej. MONTO-1 cuando pd.to_numeric(errors=
        # "coerce") no pudo convertir el valor) NO produce la cadena "nan"
        # como en pandas < 3 — deja el NaN como float, y map(len) revienta
        # con "object of type 'float' has no len()".
        largo_max = muestra[col_name].fillna("").astype(str).map(len).max() if muestra is not None and len(muestra) else 0
        largo_max = max(largo_max, len(str(col_name)))
        anchos.append(min(largo_max + 3, 40))
    return anchos


def _nombres_particiones(nombre_hoja: str, total_filas: int) -> list:
    """
    Si total_filas supera LIMITE_FILAS_HOJA, devuelve los nombres de las
    num_partes = ceil(filas / LIMITE_FILAS_HOJA) hojas consecutivas en que se
    dividirá la hoja, sin reordenar filas — solo bloques secuenciales — para
    que Excel (límite real: 1,048,576 filas por hoja, encabezado incluido)
    pueda abrir y reflejar la salida completa sin saturarse. Las partes se
    nombran "{nombre_hoja} (1)", "{nombre_hoja} (2)", etc., recortadas a 31
    caracteres (límite de Excel para nombres de hoja) como resguardo, aunque
    con los nombres de hoja actuales del proyecto nunca se acerca a ese
    límite. Si no supera el límite, devuelve [nombre_hoja] sin cambios.
    """
    if total_filas <= LIMITE_FILAS_HOJA:
        return [nombre_hoja]

    num_partes = math.ceil(total_filas / LIMITE_FILAS_HOJA)
    nombres = [f"{nombre_hoja} ({i + 1})"[:31] for i in range(num_partes)]

    mensaje = (
        f"   [i]  '{nombre_hoja}' superó {LIMITE_FILAS_HOJA:,} filas "
        f"({total_filas:,}) — dividida en {num_partes} hojas: {', '.join(f'{n!r}' for n in nombres)}."
    )
    print(mensaje)
    logger.info(f"Hoja particionada: '{nombre_hoja}' ({total_filas} filas) -> {num_partes} partes")

    return nombres


def _escribir_filas(ws, fila_inicial: int, df: pd.DataFrame, indices_formato: list, fmt_moneda):
    # NaN (ej. MONTO-1 no numérico tras pd.to_numeric(errors="coerce"))
    # se pasa como None para que quede como celda vacía.
    valores = df.astype(object).where(df.notna(), None).values.tolist()
    ncols = df.shape[1]

    # Posiciones que sí necesitan formato de moneda — normalmente 1-2 de
    # 55 (MONTO-1, a veces MONTO-2). En modo constant_memory las celdas de
    # una fila se escriben en orden de columna estrictamente creciente,
    # así que cada fila se parte en tramos sin formato (write_row) y
    # celdas puntuales con formato (write), en vez de recorrer las 55
    # columnas por fila — la diferencia real con hojas de varios millones
    # de filas (ej. consolidados de 3-4 archivos planos de ~1M filas cada
    # uno).
    if not indices_formato:
        for fila_idx, fila in enumerate(valores, start=fila_inicial):
            ws.write_row(fila_idx, 0, fila)
        return

    for fila_idx, fila in enumerate(valores, start=fila_inicial):
        col = 0
        for idx in indices_formato:
            if idx > col:
                ws.write_row(fila_idx, col, fila[col:idx])
            ws.write(fila_idx, idx, fila[idx], fmt_moneda)
            col = idx + 1
        if col < ncols:
            ws.write_row(fila_idx, col, fila[col:])


def _escribir_hoja_tabular(wb, nombre_hoja: str, total_filas: int, bloques, fmt_header, fmt_moneda):
    """
    Escribe una hoja tabular a partir de `bloques` (iterable de DataFrames
    con las mismas columnas), partiéndola en hojas de hasta
    LIMITE_FILAS_HOJA filas. Sin bloques (hoja vacía) escribe solo el
    encabezado con los campos de LAYOUT.
    """
    bloques = iter(bloques)
    primero = next(bloques, None)
    columnas = list(primero.columns) if primero is not None else [campo["nombre"] for campo in LAYOUT]
    anchos = _anchos_columnas(columnas, primero)
    formatos = _clasificar_columnas(columnas)
    indices_formato = [i for i, col in enumerate(columnas) if col in formatos]
    nombres = iter(_nombres_particiones(nombre_hoja, total_filas))

    def abrir_hoja():
        ws = wb.add_worksheet(next(nombres))
        for col_idx, ancho in enumerate(anchos):
            ws.set_column(col_idx, col_idx, ancho)
        ws.freeze_panes(1, 0)
        ws.write_row(0, 0, columnas, fmt_header)
        return ws

    ws, filas_hoja = abrir_hoja(), 0
    for bloque in chain([primero] if primero is not None else [], bloques):
        # Un bloque puede cruzar el límite de la hoja: se parte donde haga falta.
        while len(bloque):
            if filas_hoja == LIMITE_FILAS_HOJA:
                ws, filas_hoja = abrir_hoja(), 0
            parte = bloque.iloc[:LIMITE_FILAS_HOJA - filas_hoja]
            _escribir_filas(ws, filas_hoja + 1, parte, indices_formato, fmt_moneda)
            filas_hoja += len(parte)
            bloque = bloque.iloc[len(parte):]


def _escribir_hoja_libre(wb, nombre_hoja: str, celdas: list, fmt_negrita):
    """
    Escribe una hoja de posición libre (no tabular), a partir de una lista
    de celdas: [{"fila": int, "columna": "D", "valor": ..., "negrita": bool,
    "formato_numero": str|None}, ...]. Se usa para replicar layouts fijos
    (ej. la plantilla de VALOR CINTA) en vez de un DataFrame con encabezado.

    constant_memory no permite direccionar celdas sueltas fuera de orden,
    así que se arma una grilla completa desde la columna A hasta la última
    columna usada (dejando huecos en None) y se manda fila por fila con
    write_row — las columnas conservan su posición real (D, E, F...) para
    que la plantilla replicada no cambie de posición.
    """
    ws = wb.add_worksheet(nombre_hoja)
    if not celdas:
        return

    columnas_usadas = {c["columna"] for c in celdas}
    for col in columnas_usadas:
        col_idx = _col_letra_a_indice(col)
        ws.set_column(col_idx, col_idx, 24)

    max_fila = max(c["fila"] for c in celdas)
    max_col = max(_col_letra_a_indice(c["columna"]) for c in celdas) + 1

    grid = [[None] * max_col for _ in range(max_fila)]
    grid_fmt = [[None] * max_col for _ in range(max_fila)]
    for celda_def in celdas:
        col_idx = _col_letra_a_indice(celda_def["columna"])
        fila_idx = celda_def["fila"] - 1
        grid[fila_idx][col_idx] = celda_def["valor"]
        if celda_def.get("negrita"):
            grid_fmt[fila_idx][col_idx] = fmt_negrita

    for fila_idx, fila in enumerate(grid):
        formatos_fila = grid_fmt[fila_idx]
        if not any(formatos_fila):
            ws.write_row(fila_idx, 0, fila)
            continue
        for col_idx, valor in enumerate(fila):
            if valor is None and formatos_fila[col_idx] is None:
                continue
            ws.write(fila_idx, col_idx, valor, formatos_fila[col_idx])


def _col_letra_a_indice(letra: str) -> int:
    """Convierte una letra de columna Excel ("A", "D", "AA"...) a índice 0-based."""
    indice = 0
    for char in letra:
        indice = indice * 26 + (ord(char.upper()) - ord("A") + 1)
    return indice - 1



def _normalizar_tabular(contenido):
    """(total_filas, bloques) si la hoja es tabular; None si es de posición libre."""
    if isinstance(contenido, pd.DataFrame):
        return len(contenido), [contenido]
    if isinstance(contenido, tuple):
        return contenido
    return None


@manejar_errores
def guardar_con_formato(path: Path, hojas: dict) -> bool:
    """
    hojas: {"NombreHoja": contenido, ...}
    Cada contenido puede ser (total_filas, bloques) — tabla con encabezado
    y formato automático de moneda escrita bloque a bloque —, un DataFrame
    (equivale a un solo bloque) o una lista de celdas de posición libre
    (ver _escribir_hoja_libre), para layouts fijos que no son tabulares.
    Los bloques son generadores de un solo uso: se consumen al escribir.
    Si alguna hoja tabular viene vacía (0 filas), igual se escribe la hoja
    con encabezados en lugar de fallar, pero se avisa explícitamente
    en consola y en el log — así el usuario no pasa por alto que un
    filtro no encontró resultados. Si alguna supera LIMITE_FILAS_HOJA filas,
    se particiona automáticamente en varias hojas (ver _nombres_particiones)
    — así ninguna hoja de salida excede el límite real de Excel
    (1,048,576 filas).

    Devuelve True si el archivo se generó correctamente. Si algo falla
    (ej. el archivo está abierto en Excel), @manejar_errores captura el
    error y esta función devuelve None — el llamador debe revisar el
    resultado antes de asumir éxito, para no mostrar un mensaje de
    "generado" después de un fallo real.
    """
    wb = xlsxwriter.Workbook(str(path), {"constant_memory": True})
    wb.use_zip64()  # el .xlsx comprimido puede superar 4GB a esta escala (varios millones de filas x 55 columnas)

    fmt_header = wb.add_format({
        "bold": True,
        "font_color": "FFFFFF",
        "bg_color": "1F4E78",
        "align": "center",
    })
    fmt_moneda = wb.add_format({"num_format": FORMATO_MONEDA})
    fmt_negrita = wb.add_format({"bold": True})

    hojas_vacias = []
    for nombre_hoja, contenido in hojas.items():
        tabular = _normalizar_tabular(contenido)
        if tabular is None:
            _escribir_hoja_libre(wb, nombre_hoja, contenido, fmt_negrita)
            continue
        total_filas, bloques = tabular
        if total_filas == 0:
            hojas_vacias.append(nombre_hoja)
        _escribir_hoja_tabular(wb, nombre_hoja, total_filas, bloques, fmt_header, fmt_moneda)
    wb.close()

    print(f"[OK] Generado: {path}")
    for nombre_hoja in hojas_vacias:
        mensaje = f"   [!]  '{nombre_hoja}' en {path.name} quedó sin filas — revisa el filtro aplicado."
        print(mensaje)
        logger.warning(f"Hoja vacía: {nombre_hoja} en {path}")

    return True
