"""
generar_datos_sinteticos.py
Genera un archivo plano sintetico de ancho fijo, con el mismo layout de
GOF.GRB.FM14.FYYMMDD.txt (ver src/config.py), para poder clonar el repo
y correr `python main.py` sin tener un archivo real del banco a mano.

Los valores de cada campo se sortean dentro de los rangos que reglas.py
efectivamente filtra (TIPO-REGISTRO, RED-LOGICA, TIPO DE MENSAJE, etc.),
para que el archivo generado produzca filas en los tres reportes en vez
de un archivo vacio tras aplicar los filtros de negocio.

Uso: python scripts/generar_datos_sinteticos.py [num_filas]
Por defecto genera 5000 filas (suficiente para ver resultados en los
tres reportes al instante; para un benchmark de escala real, pasar
800000-1000000 como argumento).
"""

import random
import sys
from datetime import datetime
from pathlib import Path

RAIZ_PROYECTO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ_PROYECTO / "src"))

from config import LAYOUT  # noqa: E402

LONGITUD_LINEA = 560
CARPETA_SALIDA = RAIZ_PROYECTO / "datos_sinteticos"


def construir_linea(valores: dict) -> str:
    """Coloca cada valor en su posicion exacta segun LAYOUT; el resto queda en blanco."""
    caracteres = [" "] * LONGITUD_LINEA
    for campo in LAYOUT:
        valor = str(valores.get(campo["nombre"], ""))
        valor = valor.ljust(campo["longitud"])[: campo["longitud"]]
        inicio = campo["inicio"] - 1
        caracteres[inicio: inicio + campo["longitud"]] = list(valor)
    return "".join(caracteres)


def _linea_aleatoria(i: int) -> str:
    return construir_linea({
        "TIPO-REGISTRO": random.choice(["01", "12", "15", "20", "21", "50"]),
        "RED-LOGICA": random.choice(["VISN", "VISA", "0911"]),
        "NUMERO-TARJETA": str(4000000000000000 + i % 9000000000000000),
        "FIID SPONSOR": "0013",
        "TIPO DE MENSAJE": random.choice(["0210", "0420"]),
        "COD-TIPO-TRANS": random.choice(["10", "14", "15"]),
        " CODIGO-RESP": str(random.randint(0, 9)).zfill(3),
        "MONTO-1": str(random.randint(1, 999999999)).zfill(13),
        "NUMERO -APROBACION": f"A{i % 500000:07d}",
        "INDICADOR INTER/NACIONAL": random.choice(["N", "I"]),
    })


def main():
    num_filas = int(sys.argv[1]) if len(sys.argv) > 1 else 5_000
    print(f"Generando {num_filas} lineas sinteticas...")

    CARPETA_SALIDA.mkdir(exist_ok=True)
    nombre_archivo = f"GOF.GRB.FM14.F{datetime.now().strftime('%y%m%d')}.txt"
    ruta_salida = CARPETA_SALIDA / nombre_archivo

    with ruta_salida.open("w", encoding="utf-8") as f:
        for i in range(num_filas):
            f.write(_linea_aleatoria(i) + "\n")

    print(f"Listo: {ruta_salida}")
    print("Corre 'python main.py' y selecciona este archivo para probar los tres reportes.")


if __name__ == "__main__":
    main()
