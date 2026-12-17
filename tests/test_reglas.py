"""
Pruebas de los filtros de negocio de reglas.py con filas sintéticas.
Cubren la actualización de conexión directa (anexos.txt):
  - Archivo 1: TIPO-REGISTRO 51 con FIID-AUTORIZA y FIID SPONSOR = 0013 en "TIPO 50".
  - Archivo 2: RECH EP acepta TIPO-REGISTRO 21, TIPO DE MENSAJE 0220, COD-TIPO-TRANS 12.
  - Archivo 3: tablas dinámicas con TIPO-REGISTRO 20, MENSAJE 0220 y COD-TIPO-TRANS 12.

Ejecutar desde la raíz del repo:  python -m unittest discover tests
"""

import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from reglas import _filtrar_archivo_1, _filtrar_archivo_2, _sumas_valor_cinta  # noqa: E402

# Fila base que cumple todos los filtros de RECH EP / TIPO 01 / pivot4 (nacional).
BASE = {
    "RED-LOGICA": "VISA",
    "TIPO-REGISTRO": "01",
    "FIID-AUTORIZA": "0013",
    "FIID SPONSOR": "0013",
    "TIPO DE MENSAJE": "0210",
    "COD-TIPO-TRANS": "10",
    " CODIGO-RESP": "000",
    "MONTO-1": "0000000010000",  # 100.00
    "INDICADOR INTER/NACIONAL": "N",
}


def filas(*cambios):
    return pd.DataFrame([{**BASE, **c} for c in cambios])


class Archivo1(unittest.TestCase):
    def tipo_50(self, *cambios):
        return _filtrar_archivo_1(filas(*cambios))[0]

    def test_51_con_ambos_fiid_0013_entra(self):
        self.assertEqual(len(self.tipo_50({"TIPO-REGISTRO": "51"})), 1)

    def test_51_sin_algun_fiid_0013_no_entra(self):
        hoja = self.tipo_50(
            {"TIPO-REGISTRO": "51", "FIID-AUTORIZA": "0099"},
            {"TIPO-REGISTRO": "51", "FIID SPONSOR": "0099"},
        )
        self.assertTrue(hoja.empty)

    def test_51_exige_red_logica_visa(self):
        self.assertTrue(self.tipo_50({"TIPO-REGISTRO": "51", "RED-LOGICA": "MAST"}).empty)

    def test_50_sigue_sin_filtro_de_fiid(self):
        self.assertEqual(len(self.tipo_50({"TIPO-REGISTRO": "50", "FIID SPONSOR": "0099"})), 1)

    def test_tipo_01_sin_cambios(self):
        # Decisión con el dueño del proceso: TIPO 01 no recibe 0220 ni COD 12.
        tipo_01 = _filtrar_archivo_1(filas({"TIPO DE MENSAJE": "0220"}, {"COD-TIPO-TRANS": "12"}))[1]
        self.assertTrue(tipo_01.empty)


class Archivo2(unittest.TestCase):
    def rech_ep(self, *cambios):
        return _filtrar_archivo_2(filas(*cambios))[1]

    def test_valores_nuevos_entran(self):
        for cambio in ({"TIPO-REGISTRO": "21"}, {"TIPO DE MENSAJE": "0220"}, {"COD-TIPO-TRANS": "12"}):
            with self.subTest(cambio):
                self.assertEqual(len(self.rech_ep(cambio)), 1)

    def test_valores_fuera_de_lista_no_entran(self):
        for cambio in ({"TIPO-REGISTRO": "22"}, {"TIPO DE MENSAJE": "220"}, {"COD-TIPO-TRANS": "17"}):
            with self.subTest(cambio):
                self.assertTrue(self.rech_ep(cambio).empty)


class Archivo3(unittest.TestCase):
    def sumas(self, *cambios):
        return _sumas_valor_cinta(filas(*cambios))

    def test_pivot4_acepta_reg_20_msg_0220_cod_12(self):
        s = self.sumas({"TIPO-REGISTRO": "20"}, {"TIPO DE MENSAJE": "0220"}, {"COD-TIPO-TRANS": "12"})
        self.assertEqual(s["pivot4_total_n"], 30000)

    def test_pivot3_acepta_cod_12(self):
        s = self.sumas({"TIPO DE MENSAJE": "0420", "COD-TIPO-TRANS": "12", "INDICADOR INTER/NACIONAL": "I"})
        self.assertEqual(s["pivot3_total_i"], 10000)

    def test_pivot2_acepta_msg_0220(self):
        s = self.sumas({"TIPO DE MENSAJE": "0220", "COD-TIPO-TRANS": "14"})
        self.assertEqual(s["pivot2_total_n"], 10000)

    def test_pivot1_acepta_reg_20(self):
        s = self.sumas({"TIPO-REGISTRO": "20", "TIPO DE MENSAJE": "0420", "COD-TIPO-TRANS": "14"})
        self.assertEqual(s["pivot1_total"], 10000)

    def test_cod_12_no_entra_en_pivots_de_cod_14(self):
        s = self.sumas({"TIPO DE MENSAJE": "0420", "COD-TIPO-TRANS": "12"})
        self.assertEqual(s["pivot1_total"], 0)


if __name__ == "__main__":
    unittest.main()
