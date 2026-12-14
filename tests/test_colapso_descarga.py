"""Potencial de colapso (GDA-FLC-040): los cálculos de la app y la descarga del Excel con los mismos imports que app.py (sin Streamlit)."""
import sys
import unittest
from io import BytesIO
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from openpyxl import load_workbook  # noqa: E402

import pruebas_datos  # noqa: E402
from test_consolidacion_descarga import _namespace  # noqa: E402


def _ns():
    ns = _namespace()
    ns["TEMPLATE_COLAPSO"] = str(ROOT / "templates" / "GDA-FLC-040_potencial_colapso.xlsx")
    return ns


MUESTRA = {"numero": "3", "profundidad_de": 1.0, "profundidad_hasta": 1.5}
PROYECTO = {"numero": "088", "anio": "26", "nombre": "P", "cliente": "C", "localizacion": "Y"}


class CalculosColapsoTest(unittest.TestCase):
    def test_ic_es_la_diferencia_de_deformaciones_unitarias_al_mismo_esfuerzo(self):
        ns = _ns()
        datos = pruebas_datos.datos_ejemplo("colapso")
        r = ns["_col_calculo"](datos)
        altura_mm = float(datos["col_altura"]) * 10
        self.assertAlmostEqual(r["eps_antes"], 0.300 / altura_mm * 100, places=6)
        maxima = r["maximas"][4]
        self.assertAlmostEqual(r["eps_desp"], maxima / altura_mm * 100, places=6)
        self.assertAlmostEqual(r["ic"], r["eps_desp"] - r["eps_antes"], places=6)
        self.assertGreater(r["ic"], 0)
        # e0 por la altura de sólidos: Hs = Md / (Gs · A)
        self.assertAlmostEqual(r["e0"], (2.0 - r["hs"]) / r["hs"], places=9)
        etiquetas = [e for e, _v in ns["resultados_colapso"](datos)]
        self.assertIn("Potencial de colapso, Ic (%)", etiquetas)
        self.assertIn("Cv a 4 kg (cm²/s)", etiquetas)

    def test_sin_raiz_t90_no_hay_cv_y_sin_lecturas_no_hay_ic(self):
        ns = _ns()
        datos = pruebas_datos.datos_ejemplo("colapso")
        datos.pop("col_raiz_8")
        self.assertIsNone(ns["_col_calculo"](datos)["cv"][8])
        for kg in (4, 8, 16):
            datos.pop(f"col_maq_{kg}")
        self.assertIsNone(ns["_col_calculo"](datos)["ic"])

    def test_cv_con_la_formula_de_la_hoja_del_escalon(self):
        ns = _ns()
        # Escalón con asentamiento de 5,15 mm a los 9 min (√t = 3): H = 20 − 5,15 mm; Cv = 0,848·(H/20)²/(3²·60)
        datos = {"col_maq_4": [[0.0, 0.0], [540.0, 5.15], [86400.0, 5.15]], "col_raiz_4": "3"}
        esperado = 0.848 * (((20.0 - 5.15) / 10) / 2) ** 2 / (9 * 60)
        self.assertAlmostEqual(ns["col_cv"](datos, 4, 20.0), esperado, places=9)

    def test_fuerzas_de_la_etapa_seca_como_el_formato(self):
        ns = _ns()
        self.assertEqual([ns["col_kg_a_n"](kg) for _n, _f, kg in ns["COL_ETAPAS_SECAS"]], [49.1, 98.2, 196.4, 392.7])


class DescargaColapsoTest(unittest.TestCase):
    def test_genera_el_excel_con_los_tres_escalones(self):
        ns = _ns()
        datos = pruebas_datos.datos_ejemplo("colapso")
        contenido = ns["generar_excel_colapso"]("GDA-088-26", "S1", MUESTRA, PROYECTO, datos, "Sin novedad")
        wb = load_workbook(BytesIO(contenido))
        f, maq = wb["FORMATO"], wb["DATOS MAQUINA "]
        self.assertEqual((f["E19"].value, f["E20"].value, f["E24"].value, f["K30"].value), (6.35, 2.0, 52.0, 2.68))
        self.assertEqual([f[f"D{r}"].value for r in (37, 38, 39, 40, 41)], [0, 0.04, 0.09, 0.17, 0.3])
        self.assertEqual((f["K48"].value, f["K49"].value, f["K50"].value), ("EQUIPO 1", "METODO A", "HUMEDAD NATURAL"))
        self.assertEqual(f["D14"].value, "Sin novedad")
        self.assertEqual(f["O3"].value, "PÁGINA 1 DE 4")
        self.assertEqual(wb["8 kg "]["M3"].value, "PÁGINA: 3 DE 4")
        # Lecturas de la máquina en la rejilla de tiempos de la plantilla
        for col_t, col_d, kg in (("B", "C", 4), ("E", "F", 8), ("H", "I", 16)):
            self.assertEqual(maq[f"{col_d}5"].value, ns["_cons_deformacion_en"](datos[f"col_maq_{kg}"], maq[f"{col_t}5"].value * 60))
        self.assertEqual([wb[h]["L38"].value for h in ("4 kg", "8 kg ", "16 kg ")], [3.0, 2.5, 2.5])
        self.assertTrue(all(wb[h].sheet_state == "visible" for h in ("4 kg", "8 kg ", "16 kg ")))
        # Lo que calcula el Excel sigue siendo una fórmula
        self.assertTrue(str(f["F48"].value).startswith("="))
        self.assertEqual(f["F20"].value, "=E44/10")

    def test_un_escalon_sin_lecturas_queda_vacio_y_su_hoja_oculta(self):
        ns = _ns()
        datos = pruebas_datos.datos_ejemplo("colapso")
        datos.pop("col_maq_16")
        contenido = ns["generar_excel_colapso"]("GDA-088-26", "S1", MUESTRA, PROYECTO, datos)
        wb = load_workbook(BytesIO(contenido))
        f = wb["FORMATO"]
        self.assertEqual(wb["16 kg "].sheet_state, "hidden")
        self.assertEqual(wb["8 kg "].sheet_state, "visible")
        self.assertTrue(all(f[f"{c}44"].value is None for c in "BCDEFHI"))
        self.assertEqual(f["B43"].value, 785.4)
        self.assertEqual(f["F20"].value, "=E43/10")   # la altura final es la del último escalón que se hizo
        self.assertEqual(f["O3"].value, "PÁGINA 1 DE 3")

    def test_sin_raiz_t90_se_vacian_las_casillas_de_cv_del_escalon(self):
        ns = _ns()
        datos = pruebas_datos.datos_ejemplo("colapso")
        datos["col_raiz_4"] = ""
        wb = load_workbook(BytesIO(ns["generar_excel_colapso"]("GDA-088-26", "S1", MUESTRA, PROYECTO, datos)))
        self.assertIsNone(wb["4 kg"]["L38"].value)
        self.assertTrue(all(wb["4 kg"][c].value is None for c in ("L35", "L41", "L44", "L47")))
        self.assertIsNone(wb["FORMATO"]["I42"].value)    # su coeficiente en la tabla de FORMATO tampoco sale (daría 0)
        self.assertTrue(str(wb["FORMATO"]["I43"].value).startswith("="))
        self.assertTrue(str(wb["8 kg "]["L47"].value).startswith("="))

    def test_sin_la_lectura_seca_de_4_kg_no_se_calcula_ic(self):
        ns = _ns()
        datos = pruebas_datos.datos_ejemplo("colapso")
        datos["col_def_4"] = ""
        f = load_workbook(BytesIO(ns["generar_excel_colapso"]("GDA-088-26", "S1", MUESTRA, PROYECTO, datos)))["FORMATO"]
        self.assertTrue(all(f[c].value is None for c in ("F49", "F50")))
        self.assertTrue(str(f["F48"].value).startswith("="))


if __name__ == "__main__":
    unittest.main()
