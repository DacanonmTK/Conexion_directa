"""
reglas.py
Reglas de negocio del proceso, aplicadas por bloques (streaming).

Los archivos planos de producción (~1.3M líneas cada uno, hasta 3-4 por
corrida) no caben en RAM como un solo DataFrame, así que ninguna función
de este módulo ve el universo completo: reciben un iterable de
`(dia, df)` — un bloque de líneas ya parseado y el día de su archivo de
origen (extraído del nombre por validador.extraer_dia) — y lo recorren una
sola vez. Todas las reglas son por fila, así que el resultado es idéntico
al de procesar todo junto.

Archivo 1 y Archivo 2: filtros explícitos sobre cada bloque. Los bloques
que sobreviven se vuelcan a archivos temporales en disco (carpeta_tmp) y se
devuelven como `{"NombreHoja": (total_filas, generador_de_bloques)}`,
que exportador.guardar_con_formato consume bloque a bloque.

Archivo 3: calcula el VALOR CINTA (nacional e internacional) mediante una
fórmula de negocio fija — replica las fórmulas reales de la hoja "TABLA" de
ESTRUC CINTA POS DEPOS FINAL V3.xlsx (celdas F67 y F81). Es una combinación
lineal de sumas, así que se acumulan las sumas por día y por bloque (memoria
constante) y la fórmula se aplica al final. NO depende de los archivos 1 o 2.
Devuelve DataFrames pequeños y una lista de celdas de posición libre (ver
_escribir_hoja_libre en exportador.py) porque replica un layout fijo.

Las hojas "TIPO 01" (Archivo 1), "RECH EP" (Archivo 2) y "Detalle Dinamicas"
(Archivo 3) se generan una vez por cada día presente (ej. "TIPO 01 13",
"TIPO 01 14"), siempre con sufijo aunque haya un solo archivo; las demás
hojas ("TIPO 50", "TIPO 12-15", "Hoja1" de VALOR CINTA) combinan todos los
días. El día nunca es una columna de salida.
"""

import pandas as pd

from lector import leer_volcado, volcar_bloque
from utils import manejar_errores

# Únicos campos que lee el Archivo 3 (ver _sumas_valor_cinta).
CAMPOS_VALOR_CINTA = [
    "TIPO-REGISTRO", "FIID SPONSOR", "TIPO DE MENSAJE", "COD-TIPO-TRANS",
    " CODIGO-RESP", "MONTO-1", "INDICADOR INTER/NACIONAL",
]


def _monto_a_pesos(df: pd.DataFrame) -> None:
    # MONTO-1 viene como texto de ancho fijo (13 dígitos) con 2 decimales
    # implícitos en los últimos 2 dígitos, ej. "0000001464000" -> 14640.00.
    df["MONTO-1"] = pd.to_numeric(df["MONTO-1"], errors="coerce") / 100


# ─────────────────────────────────────────────────────────────
# Filtrado por bloques con volcado a disco (Archivos 1 y 2)
# ─────────────────────────────────────────────────────────────
def _volcar(volcados: dict, carpeta_tmp, clave: tuple, df: pd.DataFrame) -> None:
    """Agrega df al archivo temporal de `clave` y suma sus filas al total."""
    if df.empty:
        return
    if clave not in volcados:
        volcados[clave] = [carpeta_tmp / f"volcado_{len(volcados)}.pkl", 0]
    volcar_bloque(volcados[clave][0], df)
    volcados[clave][1] += len(df)


def _hoja(volcados: dict, claves: list) -> tuple:
    """(total_filas, generador de bloques) con los volcados de `claves`, en orden."""
    claves = [c for c in claves if c in volcados]

    def bloques():
        for clave in claves:
            yield from leer_volcado(volcados[clave][0])

    return sum(volcados[c][1] for c in claves), bloques()


def _generar_filtrado(bloques, carpeta_tmp, filtrar, nombre_combinada, nombre_por_dia, columna_orden=None) -> dict:
    """
    filtrar(df) -> (filas de la hoja combinada, filas de la hoja por día).
    columna_orden: si se indica, la hoja de cada día sale ordenada (estable)
    por esa columna. En vez de ordenar el día completo en memoria, cada
    bloque se reparte en un volcado por (día, valor) y al exportar se leen
    los volcados del día en orden de valor: equivale a un sort estable.
    Todo día visto genera su hoja aunque quede vacía (exportador.py avisa).
    """
    volcados, dias = {}, set()
    for dia, df in bloques:
        dias.add(dia)
        combinada, por_dia = filtrar(df)
        _volcar(volcados, carpeta_tmp, (None, ""), combinada)
        grupos = por_dia.groupby(columna_orden, sort=True) if columna_orden else [("", por_dia)]
        for valor, grupo in grupos:
            _volcar(volcados, carpeta_tmp, (dia, valor), grupo)

    if not dias:
        raise ValueError("Los archivos seleccionados no tienen líneas para procesar.")

    hojas = {nombre_combinada: _hoja(volcados, [(None, "")])}
    for dia in sorted(dias):
        hojas[f"{nombre_por_dia} {dia}"] = _hoja(volcados, sorted(k for k in volcados if k[0] == dia))
    return hojas


# ─────────────────────────────────────────────────────────────
# ARCHIVO 1 — filtros de negocio (2 hojas)
# ─────────────────────────────────────────────────────────────
def _filtrar_archivo_1(df: pd.DataFrame) -> tuple:
    _monto_a_pesos(df)

    #condiciones para la hoja 1 ("TIPO 50"): registros 50, más los 51 que
    #autoriza y patrocina el banco (FIID-AUTORIZA y FIID SPONSOR = 0013)
    cond_red = df["RED-LOGICA"].isin(["VISN", "VISA"])
    cond_tipo_51 = (
        df["TIPO-REGISTRO"].eq("51") & df["FIID-AUTORIZA"].eq("0013") & df["FIID SPONSOR"].eq("0013")
    )
    cond_tipo_50 = df["TIPO-REGISTRO"].eq("50") | cond_tipo_51

    #condiciones para la hoja 2
    cond_tipo_01 = df["TIPO-REGISTRO"].eq("01")
    cond_FIID_SPONSOR = df["FIID SPONSOR"].eq("0013")
    cond_TIPO_DE_MENSAJE = df["TIPO DE MENSAJE"].isin(["0210", "0420"])

    cond_COD_TIPO_TRANS = df["COD-TIPO-TRANS"].isin(["10", "14", "15"])
    cond_CODIGO_RESP = df[" CODIGO-RESP"].between("000", "009")

    hoja1 = df[
        cond_red
        & cond_tipo_50
    ]

    hoja2 = df[
        cond_red
        & cond_tipo_01 & cond_FIID_SPONSOR & cond_TIPO_DE_MENSAJE & cond_COD_TIPO_TRANS & cond_CODIGO_RESP
    ].copy()

    # MONTO-1 queda en negativo para mensajes de reverso (TIPO DE MENSAJE
    # "0420") y para el código de transacción "14" — unión de condiciones
    # con -abs() para que una fila que cumpla ambas no se niegue dos veces.
    cond_negativo = hoja2["TIPO DE MENSAJE"].eq("0420") | hoja2["COD-TIPO-TRANS"].eq("14")
    hoja2.loc[cond_negativo, "MONTO-1"] = -hoja2.loc[cond_negativo, "MONTO-1"].abs()

    return hoja1, hoja2


@manejar_errores
def generar_archivo_1(bloques, carpeta_tmp) -> dict:
    return _generar_filtrado(
        bloques, carpeta_tmp, _filtrar_archivo_1,
        "TIPO 50", "TIPO 01", columna_orden="COD-TIPO-TRANS",
    )


# ─────────────────────────────────────────────────────────────
# ARCHIVO 2 — filtros de negocio (2 hojas)
# ─────────────────────────────────────────────────────────────
def _filtrar_archivo_2(df: pd.DataFrame) -> tuple:
    _monto_a_pesos(df)

    #condiciones para la hoja "TIPO 12-15"
    cond_tipo_12_15 = df["TIPO-REGISTRO"].isin(["12", "15"])

    #condiciones para la hoja "RECH EP"
    cond_tipo_01_20_21 = df["TIPO-REGISTRO"].isin(["01", "20", "21"])
    cond_FIID_SPONSOR = df["FIID SPONSOR"].eq("0013")
    cond_TIPO_DE_MENSAJE = df["TIPO DE MENSAJE"].isin(["0210", "0220", "0420"])
    cond_COD_TIPO_TRANS = df["COD-TIPO-TRANS"].isin(["10", "12", "14", "15"])
    cond_CODIGO_RESP = df[" CODIGO-RESP"].between("000", "009")

    hoja1 = df[cond_tipo_12_15]

    hoja2 = df[
        cond_tipo_01_20_21
        & cond_FIID_SPONSOR & cond_TIPO_DE_MENSAJE & cond_COD_TIPO_TRANS & cond_CODIGO_RESP
    ]

    return hoja1, hoja2


@manejar_errores
def generar_archivo_2(bloques, carpeta_tmp) -> dict:
    return _generar_filtrado(bloques, carpeta_tmp, _filtrar_archivo_2, "TIPO 12-15", "RECH EP")


# ─────────────────────────────────────────────────────────────
# ARCHIVO 3 — VALOR CINTA (nacional e internacional)
# ─────────────────────────────────────────────────────────────
def _sumas_valor_cinta(df: pd.DataFrame) -> dict:
    """
    Sumas crudas (en centavos, sin /100: así la suma entre bloques es
    exacta) de los términos del VALOR CINTA sobre un bloque. Replica
    exactamente las fórmulas GETPIVOTDATA de la hoja "TABLA" del libro de
    estructura (celdas F67 y F81), traducidas a máscaras booleanas sobre
    MONTO-1. Las sumas de bloques/días distintos se pueden sumar entre sí;
    _valor_cinta combina el resultado.

    Cada término corresponde a una de las 5 tablas dinámicas reales de esa
    hoja (verificado reconstruyendo los filtros desde el XML del libro y
    contrastando contra los valores cacheados en F67/F81). La actualización
    de conexión directa (anexos, 2026-11) amplió los filtros: TIPO-REGISTRO
    20, TIPO DE MENSAJE 0220 (junto a 0210) y COD-TIPO-TRANS 12:
      pivot5 ($A$3)  -> TIPO-REGISTRO in [12,15], sin más filtros
      pivot4 ($E$4)  -> FIID=0013, TIPO-REGISTRO in [01,20,21], TIPO DE MENSAJE in [0210,0220],
                        COD-TIPO-TRANS in [10,12,15], CODIGO-RESP in [000,001]
      pivot1 ($E$56) -> FIID=0013, TIPO-REGISTRO in [01,20,21], TIPO DE MENSAJE=0420,
                        COD-TIPO-TRANS=14 (sin filtro de CODIGO-RESP ni de indicador)
      pivot3 ($E$27) -> FIID=0013, TIPO-REGISTRO in [01,20,21], TIPO DE MENSAJE=0420,
                        COD-TIPO-TRANS in [10,12,14,15], CODIGO-RESP in [000,001]
      pivot2 ($E$42) -> FIID=0013, TIPO-REGISTRO in [01,20,21], TIPO DE MENSAJE in [0210,0220],
                        COD-TIPO-TRANS=14, CODIGO-RESP in [000,001]
    """
    monto = pd.to_numeric(df["MONTO-1"], errors="coerce")
    tipo_reg = df["TIPO-REGISTRO"]
    tipo_msg = df["TIPO DE MENSAJE"]
    cod_tipo = df["COD-TIPO-TRANS"]
    indicador = df["INDICADOR INTER/NACIONAL"]

    cond_fiid = df["FIID SPONSOR"].eq("0013")
    cond_resp = df[" CODIGO-RESP"].isin(["000", "001"])
    cond_reg = tipo_reg.isin(["01", "20", "21"])
    cond_msg_0210_0220 = tipo_msg.isin(["0210", "0220"])
    cond_msg_0420 = tipo_msg.eq("0420")

    base_pivot4 = cond_fiid & cond_reg & cond_msg_0210_0220 & cod_tipo.isin(["10", "12", "15"]) & cond_resp
    base_pivot3 = cond_fiid & cond_reg & cond_msg_0420 & cod_tipo.isin(["10", "12", "14", "15"]) & cond_resp
    base_pivot2 = cond_fiid & cond_reg & cond_msg_0210_0220 & cod_tipo.eq("14") & cond_resp

    return {
        "pivot5_total": monto[tipo_reg.isin(["12", "15"])].sum(),
        "pivot4_total_n": monto[base_pivot4 & indicador.eq("N")].sum(),
        "pivot4_total_i": monto[base_pivot4 & indicador.eq("I")].sum(),
        "pivot1_total": monto[cond_fiid & cond_reg & cond_msg_0420 & cod_tipo.eq("14")].sum(),
        "pivot3_total_n": monto[base_pivot3 & indicador.eq("N")].sum(),
        "pivot3_total_i": monto[base_pivot3 & indicador.eq("I")].sum(),
        "pivot2_total_n": monto[base_pivot2 & indicador.eq("N")].sum(),
        "pivot2_total_i": monto[base_pivot2 & indicador.eq("I")].sum(),
    }


def _valor_cinta(sumas: dict) -> dict:
    """
    Convierte las sumas crudas (centavos) a pesos y aplica la fórmula del
    VALOR CINTA. Recibe el dict de _sumas_valor_cinta (acumulado sobre los
    bloques que correspondan: un día, o todos).
    """
    v = {clave: valor / 100 for clave, valor in sumas.items()}

    v["valor_cinta_nacional"] = (
        v["pivot5_total"] + v["pivot4_total_n"] + v["pivot1_total"] - v["pivot3_total_n"] - v["pivot2_total_n"]
    )
    v["valor_cinta_internacional"] = v["pivot4_total_i"] - v["pivot3_total_i"] - v["pivot2_total_i"]
    return v


def _layout_valor_cinta(v: dict) -> list:
    """
    Layout que replica tal cual el rango D66:K85 de la hoja "TABLA" del
    libro de estructura (ESTRUCTURA 1828 / ARCHIVO GENERAL 0030), compactado
    para empezar en la fila 1 (en el original arranca en la fila 66 porque
    queda debajo de las 5 tablas dinámicas de esa hoja, que aquí no existen).
    Los códigos HA32/HA26 y sus números de cuenta son fijos y se copian tal
    cual; las celdas que en el original dependían de digitación manual
    externa (NETO CONTABILIDAD, NETO, sumas HA32/HA26) quedan en blanco.
    Recibe el dict devuelto por _calcular_valor_cinta.
    """
    return [
        {"fila": 1, "columna": "G", "valor": "ESTRUCTURA 1828", "negrita": True},

        {"fila": 2, "columna": "E", "valor": "VALOR CINTA", "negrita": True},
        {"fila": 2, "columna": "F", "valor": v["valor_cinta_nacional"], "formato_numero": "#,##0.00"},
        {"fila": 2, "columna": "I", "valor": "PMD PRIMEROS ORIGINAL COMPRA"},

        {"fila": 3, "columna": "D", "valor": "HA32"},
        {"fila": 3, "columna": "E", "valor": "196095001828"},
        {"fila": 3, "columna": "G", "valor": "=+G2-H2", "formato_numero": "#,##0.00"},
        {"fila": 4, "columna": "D", "valor": "HA32"},
        {"fila": 4, "columna": "E", "valor": 299095241},
        {"fila": 4, "columna": "G", "valor": "=+F2+G3", "formato_numero": "#,##0.00"},
        {"fila": 5, "columna": "E", "valor": "NETO CONTABILIDAD"},
        {"fila": 5, "columna": "F", "valor": "=+F3-F4", "formato_numero": "#,##0.00"},
        {"fila": 6, "columna": "E", "valor": "NETO "},
        {"fila": 6, "columna": "F", "valor": "=+F5-F2", "formato_numero": "#,##0.00"},
        {"fila": 7, "columna": "D", "valor": "HA32"},
        {"fila": 7, "columna": "E", "valor": 299095837},
        {"fila": 7, "columna": "G", "valor": "dia actual"},
        {"fila": 8, "columna": "D", "valor": "HA26"},
        {"fila": 8, "columna": "E", "valor": "196095001215"},
        {"fila": 9, "columna": "D", "valor": "HA26"},
        {"fila": 9, "columna": "E", "valor": 299095237},

        {"fila": 12, "columna": "D", "valor": "ARCHIVO GENERAL 0030", "negrita": True},
        {"fila": 13, "columna": "F", "valor": "=+F6+F7+F8+F9+F12", "formato_numero": "#,##0.00"},

        {"fila": 16, "columna": "E", "valor": "VALOR CINTA", "negrita": True},
        {"fila": 16, "columna": "F", "valor": v["valor_cinta_internacional"], "formato_numero": "#,##0.00"},

        {"fila": 17, "columna": "D", "valor": "HA32"},
        {"fila": 17, "columna": "E", "valor": "196095001829"},
        {"fila": 18, "columna": "D", "valor": "HA32"},
        {"fila": 18, "columna": "E", "valor": 299095240},
        {"fila": 19, "columna": "E", "valor": "NETO CONTABILIDAD"},
        {"fila": 19, "columna": "F", "valor": "=+F17-F18", "formato_numero": "#,##0.00"},
        {"fila": 20, "columna": "E", "valor": "NETO "},
        {"fila": 20, "columna": "F", "valor": "=+F19-F16", "formato_numero": "#,##0.00"},
    ]


def _detalle_dinamicas(v: dict) -> pd.DataFrame:
    """
    Desglose auditable de las 5 tablas dinámicas (total general y los
    subtotales por COD-TIPO-TRANS/Indicador), para poder verificar cómo
    se llega a cada VALOR CINTA sin abrir el Excel original. Recibe el
    dict devuelto por _calcular_valor_cinta.
    """
    return pd.DataFrame([
        {"Concepto": "TIPO-REGISTRO 12/15 (sin más filtros)", "Valor": v["pivot5_total"]},
        {"Concepto": "TIPO-REG 01/20/21, MENSAJE 0210/0220, COD-TIPO-TRANS 10/12/15, RESP 000-001, Indicador N", "Valor": v["pivot4_total_n"]},
        {"Concepto": "TIPO-REG 01/20/21, MENSAJE 0420, COD-TIPO-TRANS 14 (todos los indicadores, sin filtro de RESP)", "Valor": v["pivot1_total"]},
        {"Concepto": "menos: TIPO-REG 01/20/21, MENSAJE 0420, COD-TIPO-TRANS 10/12/14/15, RESP 000-001, Indicador N", "Valor": -v["pivot3_total_n"]},
        {"Concepto": "menos: TIPO-REG 01/20/21, MENSAJE 0210/0220, COD-TIPO-TRANS 14, RESP 000-001, Indicador N", "Valor": -v["pivot2_total_n"]},
        {"Concepto": "VALOR CINTA NACIONAL", "Valor": v["valor_cinta_nacional"]},
        {"Concepto": "TIPO-REG 01/20/21, MENSAJE 0210/0220, COD-TIPO-TRANS 10/12/15, RESP 000-001, Indicador I", "Valor": v["pivot4_total_i"]},
        {"Concepto": "menos: TIPO-REG 01/20/21, MENSAJE 0420, COD-TIPO-TRANS 10/12/14/15, RESP 000-001, Indicador I", "Valor": -v["pivot3_total_i"]},
        {"Concepto": "menos: TIPO-REG 01/20/21, MENSAJE 0210/0220, COD-TIPO-TRANS 14, RESP 000-001, Indicador I", "Valor": -v["pivot2_total_i"]},
        {"Concepto": "VALOR CINTA INTERNACIONAL", "Valor": v["valor_cinta_internacional"]},
    ])



@manejar_errores
def generar_archivo_3(bloques) -> dict:
    """
    "Hoja1" calcula el VALOR CINTA sobre TODOS los días seleccionados
    (suma de las sumas de cada día) — nunca se segrega por día.
    "Detalle Dinamicas" sí se genera una hoja por día, para poder revisar
    el desglose de cada fecha por separado. `bloques` solo necesita los
    campos de CAMPOS_VALOR_CINTA.
    """
    por_dia = {}
    for dia, df in bloques:
        sumas = _sumas_valor_cinta(df)
        acumulado = por_dia.setdefault(dia, dict.fromkeys(sumas, 0.0))
        for clave, valor in sumas.items():
            acumulado[clave] += valor

    if not por_dia:
        raise ValueError("Los archivos seleccionados no tienen líneas para procesar.")

    total = {clave: sum(sumas[clave] for sumas in por_dia.values()) for clave in next(iter(por_dia.values()))}
    hojas = {"Hoja1": _layout_valor_cinta(_valor_cinta(total))}
    for dia in sorted(por_dia):
        hojas[f"Detalle Dinamicas {dia}"] = _detalle_dinamicas(_valor_cinta(por_dia[dia]))
    return hojas
