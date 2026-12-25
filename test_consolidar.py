import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

import consolidar


class ConsolidacionTest(unittest.TestCase):
    def consolidar_filas(self, *filas, con_linea=False):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        carpeta = Path(tmp.name)
        (carpeta / "caja1.csv").write_text(
            "ticket;fecha;producto;cantidad;precio;total" + (";id_linea" if con_linea else "")
            + "\n" + "\n".join(filas), encoding="utf-8"
        )
        with patch.object(consolidar, "ENTRADA", carpeta):
            ventas, revisar = consolidar.consolidar()
        archivo = carpeta / "resultado.xlsx"
        consolidar.escribir(ventas, revisar, archivo)
        libro = openpyxl.load_workbook(archivo, data_only=True)
        self.addCleanup(libro.close)
        return libro, revisar

    def test_numero_reutilizado_cada_dia(self):
        primero = "1;01/10/2026;Pan kg;1;5000;5000"
        libro, revisar = self.consolidar_filas(primero, primero, "1;02/10/2026;Pan kg;1;5000;5000")
        self.assertEqual(libro["Resumen"]["A5"].value, 10000)
        self.assertEqual(libro["Resumen"]["B5"].value, 2)
        self.assertEqual(libro["Resumen"]["D5"].value, 5000)
        self.assertEqual((revisar["Tipo"] == "Duplicado eliminado").sum(), 1)

    def test_importe_original_y_calculado_se_muestran_por_separado(self):
        libro, revisar = self.consolidar_filas("1066;03/10/2026;LAVANDINA 1 LT;1;6500;5500")
        self.assertEqual(libro["Ventas"]["H2"].value, 5500)
        self.assertEqual(libro["Ventas"]["J2"].value, 6500)
        self.assertEqual(libro["Resumen"]["A5"].value, 5500)
        self.assertEqual(libro["Resumen"]["B6"].value, 6500)
        self.assertEqual(libro["Resumen"]["E6"].value, -1000)
        self.assertIn("Total no cierra", revisar["Tipo"].tolist())

    def test_renglones_identicos_con_distinto_id(self):
        base = "1;01/10/2026;Pan kg;1;5000;5000;"
        libro, revisar = self.consolidar_filas(base+"a", base+"b", base+"b", con_linea=True)
        self.assertEqual(libro["Resumen"]["A5"].value, 10000)
        self.assertEqual(libro["Resumen"]["B5"].value, 1)
        self.assertEqual(libro["Ventas"]["K3"].value, "b")
        self.assertEqual((revisar["Tipo"] == "Duplicado eliminado").sum(), 1)
