import unittest

from OCRCONTRATOS import Database


class ClassificacaoEquipamentosTests(unittest.TestCase):
    def test_reconhecimento_facial_sem_catraca_e_classificado_como_terminal(self):
        tipo = Database.classificar_tipo_equipamento(
            "Reconhecimento Facial - 50.000 Faces - Hikivision"
        )

        self.assertEqual(tipo, "TERMINAL")

    def test_software_dia_a_dia_e_classificado_como_financeiro(self):
        tipo = Database.classificar_tipo_equipamento("SOFTWARE DIA A DIA")

        self.assertEqual(tipo, "FINANCEIRO")

    def test_reconhecimento_facial_de_catraca_permanece_catraca(self):
        tipo = Database.classificar_tipo_equipamento(
            "Reconhecimento Facial para Catracas - 50.000 Faces"
        )

        self.assertEqual(tipo, "CATRACA")


if __name__ == "__main__":
    unittest.main()
