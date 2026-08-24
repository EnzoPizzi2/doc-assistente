from __future__ import annotations

import unittest

from activity_catalog import activity_occurrences, activity_slots
from mezanino_calculator import calculate_mezanino
from retification import activity_diff


class ActivityCatalogTests(unittest.TestCase):
    def test_selected_codes_have_two_independent_occurrences(self) -> None:
        for code in ("1.1.4", "2.1.3", "1.2.4", "2.2.4", "1.2.5", "2.2.5"):
            self.assertEqual(activity_occurrences(code), 2)

    def test_regular_activity_has_one_occurrence(self) -> None:
        slots = activity_slots([{"code": "1.5.7", "label": "Instalacao eletrica"}])
        self.assertEqual(len(slots), 1)
        self.assertEqual(slots[0]["occurrence"], 1)


class RetificationTests(unittest.TestCase):
    def test_quantity_change_is_explicit_remove_and_add(self) -> None:
        current = [{"grupo": "projeto", "codigo": "1.1.4", "quantidade": "10", "unidade": "m2"}]
        desired = [{"grupo": "projeto", "codigo": "1.1.4", "quantidade": "12", "unidade": "m2"}]
        diff = activity_diff(current, desired)
        self.assertEqual(len(diff["remove"]), 1)
        self.assertEqual(len(diff["add"]), 1)
        self.assertEqual(diff["unchanged"], [])


class MezaninoCalculatorTests(unittest.TestCase):
    def test_deterministic_load_calculation(self) -> None:
        data = {
            "cliente": "Cliente Demo",
            "evento": "Evento Demo",
            "local": "Pavilhao Demo",
            "stand_identificacao": "A-01",
            "uso_mezanino": "uso complementar",
            "tipo_estrutura": "metalica",
            "perfil": "perfil demonstrativo",
            "material": "aco",
            "area_mezanino": "20",
            "comprimento_mezanino": "5",
            "largura_mezanino": "4",
            "altura_mezanino": "3",
            "capacidade_pessoas": "10",
            "peso_medio_pessoa": "80",
            "carga_permanente": "100",
            "carga_acidental": "200",
            "coeficiente_majoracao": "1.4",
            "vao_principal": "5",
            "vao_secundario": "4",
            "largura_tributaria": "2",
            "modulo_e": "200000",
            "ix_cm4": "5000",
            "wx_cm3": "500",
            "tensao_admissivel": "250",
            "limite_flecha_divisor": "300",
            "vigas_principais": "2",
            "vigas_secundarias": "4",
            "pilares_apoios": "4",
        }
        result = calculate_mezanino(data)
        self.assertAlmostEqual(result.carga_total_servico_kgf, 6000.0)
        self.assertAlmostEqual(result.carga_superficie_servico_kgf_m2, 300.0)
        self.assertEqual(result.capacidade_por_carga_acidental_pessoas, 50)


if __name__ == "__main__":
    unittest.main()

