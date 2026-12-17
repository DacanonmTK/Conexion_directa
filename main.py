"""
main.py
Menú interactivo principal.

Flujo:
1. Seleccionar archivo(s) plano(s) — uno o varios (ej. consolidado de
fin de semana: sábado+domingo+lunes, o +martes si hay festivo)
2. Generar Archivo 1: leer archivo(s) por bloques etiquetados por día,
aplicar reglas de Archivo 1, generar su Excel
3. Generar Archivo 2: ídem, con reglas de Archivo 2
4. Generar Archivo 3: ídem, con reglas de Archivo 3
5. Salir

Cada opción de generación relee los archivos planos desde cero (no se
cachea nada entre opciones). Los archivos nunca se cargan completos en
memoria: se procesan por bloques de BLOQUE_LINEAS líneas (ver lector.py).

Todo el flujo pasa por manejar_errores en cada módulo: un fallo puntual
(archivo abierto en Excel, ruta inválida, etc.) no debe tumbar el menú.
"""

import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))

from config import ARCHIVO_1, ARCHIVO_2, ARCHIVO_3  # noqa: E402
from exportador import guardar_con_formato  # noqa: E402
from lector import leer_bloques  # noqa: E402
from reglas import CAMPOS_VALOR_CINTA, generar_archivo_1, generar_archivo_2, generar_archivo_3  # noqa: E402
from utils import limpiar_pantalla, pausar  # noqa: E402
from validador import extraer_dia, seleccionar_archivos  # noqa: E402

# Estado de la sesión (simple, sin necesidad de clases para esto — KISS)
estado = {"rutas": []}


def mostrar_menu():
    limpiar_pantalla()
    print("=" * 55)
    print(" PROCESAMIENTO DE ARCHIVO PLANO — CONEXION DIRECTA")
    print("=" * 55)
    if estado["rutas"]:
        print(f" Archivos actuales: {len(estado['rutas'])} seleccionado(s)")
        for ruta in estado["rutas"]:
            print(f"   - {ruta.name}")
    else:
        print(" Archivos actuales: (ninguno seleccionado)")
    print("-" * 55)
    print(" 1. Seleccionar archivo(s) plano(s)")
    print(" 2. Generar Archivo 1 (SOPORTES REDEBAN VISA)")
    print(" 3. Generar Archivo 2 (RECH EP DEPO)")
    print(" 4. Generar Archivo 3 (DDMMYY) - VALORES CINTA")
    print(" 5. Salir")
    print("=" * 55)


def opcion_seleccionar():
    rutas = seleccionar_archivos()
    if rutas:
        estado["rutas"] = rutas
        print(f"\n{len(rutas)} archivo(s) seleccionado(s):")
        for ruta in rutas:
            print(f"   - {ruta.name}")
    pausar()


def _resolver_archivos():
    """
    Devuelve [(ruta, dia)] para los archivos seleccionados, con el día
    extraído del nombre vía extraer_dia. Se resuelven todos antes de leer
    nada, para que las preguntas interactivas (nombres que no siguen el
    patrón de producción) no queden en medio de una lectura larga.
    Devuelve None si no hay archivos seleccionados o ninguno es utilizable.
    """
    if not estado["rutas"]:
        print("\nPrimero selecciona uno o varios archivos (opción 1).")
        pausar()
        return None

    archivos = []
    for ruta in estado["rutas"]:
        dia = extraer_dia(ruta)
        if dia is None:
            print(f"\nNo se pudo determinar el día para {ruta.name}. Se omite este archivo.")
            continue
        archivos.append((ruta, dia))

    if not archivos:
        print("\nNingún archivo pudo procesarse.")
        pausar()
        return None
    return archivos


def _bloques_por_dia(archivos, campos=None):
    """
    Generador de (dia, df): lee cada archivo por bloques (ver
    lector.leer_bloques) y etiqueta cada bloque con el día de su archivo.
    Nunca se tiene el archivo completo en memoria: reglas.py procesa cada
    bloque y lo descarta. Cada opción de generación relee los archivos
    desde cero (sin caché) para no trabajar con datos desactualizados.
    Imprime el avance con hora en consola (corridas de varios minutos).
    """
    for ruta, dia in archivos:
        print(f"\n[{datetime.now():%H:%M:%S}] Leyendo archivo {ruta.name} (día {dia})...")
        filas = 0
        for n, df in enumerate(leer_bloques(ruta, campos), start=1):
            filas += len(df)
            yield dia, df
            if n % 10 == 0:
                print(f"   [{datetime.now():%H:%M:%S}] {filas:,} filas procesadas...")
        print(f"   {filas:,} filas asignadas al día {dia}.")


def _generar_archivo(numero, destino, generar, campos=None):
    archivos = _resolver_archivos()
    if archivos is None:
        return

    inicio = time.perf_counter()
    print(f"\n[{datetime.now():%H:%M:%S}] Procesando {len(archivos)} archivo(s) (Archivo {numero})...")

    # Carpeta temporal del sistema (no salidas/: está bajo OneDrive y
    # sincronizaría GBs): ahí reglas.py vuelca las filas que pasan el filtro
    # hasta que exportador.py las escribe. Se borra sola, incluso si falla.
    with tempfile.TemporaryDirectory(prefix="conexion_directa_", ignore_cleanup_errors=True) as tmp:
        hojas = generar(_bloques_por_dia(archivos, campos), Path(tmp))
        if hojas is None:
            pausar()
            return

        print("\nGenerando archivo Excel...")
        if not guardar_con_formato(destino, hojas):
            pausar()
            return

    duracion = time.perf_counter() - inicio
    print(f"\n[OK] Archivo {numero} generado en {duracion:.1f}s.")
    pausar()


def opcion_generar_archivo_1():
    _generar_archivo(1, ARCHIVO_1, generar_archivo_1)


def opcion_generar_archivo_2():
    _generar_archivo(2, ARCHIVO_2, generar_archivo_2)


def opcion_generar_archivo_3():
    # Solo suma sobre el universo completo (no depende de 1 ni 2), por eso
    # parsea únicamente los 7 campos que usa y no necesita carpeta temporal.
    _generar_archivo(3, ARCHIVO_3, lambda bloques, _tmp: generar_archivo_3(bloques), CAMPOS_VALOR_CINTA)


def main():
    acciones = {
        "1": opcion_seleccionar,
        "2": opcion_generar_archivo_1,
        "3": opcion_generar_archivo_2,
        "4": opcion_generar_archivo_3,
    }

    while True:
        mostrar_menu()
        opcion = input("Selecciona una opción: ").strip()

        if opcion == "5":
            print("\nSaliendo...")
            break

        accion = acciones.get(opcion)
        if accion:
            accion()
        else:
            print("\nOpción no válida.")
            pausar()


if __name__ == "__main__":
    main()
