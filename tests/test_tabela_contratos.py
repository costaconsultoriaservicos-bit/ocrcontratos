import os
import unittest
from datetime import date

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QHeaderView

from OCRCONTRATOS import JanelaPrincipal


class FakeDatabase:
    def listar_contratos(self, *args, **kwargs):
        return [
            (
                1, "CT-001", "Cliente Z", "Locação", "Locação",
                date(2026, 2, 1), 100.0, None, 25.0, 10.0, None
            ),
            (
                2, "CT-002", "Cliente A", "Venda", "Venda",
                date(2026, 1, 1), None, 200.0, 20.0, 5.0, None
            )
        ]

    def listar_equipamentos(self, *args):
        return []

    def obter_dados_dashboard(self):
        return [], []


class TabelaContratosTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_usuario_nao_ve_valor_de_referencia_de_equipamentos(self):
        janela = JanelaPrincipal(
            FakeDatabase(),
            {"perfil": "USUARIO", "nome_usuario": "Teste"}
        )

        self.assertTrue(janela.tabela_equipamentos.isColumnHidden(12))
        janela.close()

    def test_administrador_ve_valor_de_referencia_de_equipamentos(self):
        janela = JanelaPrincipal(
            FakeDatabase(),
            {"perfil": "ADMINISTRADOR", "nome_usuario": "Teste"}
        )

        self.assertFalse(janela.tabela_equipamentos.isColumnHidden(12))
        janela.close()

    def test_usuario_redimensiona_colunas_e_ordem_persiste_ao_atualizar(self):
        janela = JanelaPrincipal(
            FakeDatabase(),
            {"perfil": "USUARIO", "nome_usuario": "Teste"}
        )
        janela.abas.setCurrentWidget(janela.aba_contratos)
        janela.show()
        self.app.processEvents()

        tabela = janela.tabela
        self.assertEqual(tabela.columnCount(), 12)
        self.assertEqual(
            tabela.horizontalHeaderItem(8).text(),
            "Desconto Aquisição (R$)"
        )
        self.assertEqual(
            tabela.horizontalHeaderItem(9).text(),
            "Desconto Locação/mês (R$)"
        )
        self.assertEqual(tabela.item(0, 8).text(), "25.00")
        self.assertEqual(tabela.item(1, 9).text(), "5.00")
        cabecalho = tabela.horizontalHeader()
        self.assertEqual(
            cabecalho.sectionResizeMode(2), QHeaderView.Interactive
        )
        tabela.setColumnWidth(2, 310)
        self.assertEqual(cabecalho.sectionSize(2), 310)

        posicao = QPoint(
            cabecalho.sectionViewportPosition(2)
            + cabecalho.sectionSize(2) // 2,
            cabecalho.height() // 2
        )
        QTest.mouseClick(cabecalho.viewport(), Qt.LeftButton, pos=posicao)
        self.app.processEvents()

        self.assertEqual(cabecalho.sortIndicatorSection(), 2)
        self.assertEqual(cabecalho.sortIndicatorOrder(), Qt.AscendingOrder)
        janela.carregar_contratos()
        self.assertEqual(cabecalho.sortIndicatorSection(), 2)
        self.assertEqual(cabecalho.sortIndicatorOrder(), Qt.AscendingOrder)
        self.assertEqual(tabela.item(0, 2).text(), "Cliente A")
        janela.close()


if __name__ == "__main__":
    unittest.main()
