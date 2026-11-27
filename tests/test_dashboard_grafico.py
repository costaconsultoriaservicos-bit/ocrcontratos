import os
import unittest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QImage, QPalette
from PySide6.QtWidgets import QApplication

from OCRCONTRATOS import GraficoBarrasDashboard


class GraficoBarrasDashboardTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def _renderizar(self, dados):
        grafico = GraficoBarrasDashboard()
        grafico.resize(480, 230)
        grafico.definir_dados(dados, "un.")
        imagem = QImage(
            grafico.size(), QImage.Format_ARGB32
        )
        imagem.fill(Qt.transparent)
        grafico.render(imagem)
        return grafico, imagem

    def test_desenha_barras_proporcionais_a_quantidade(self):
        grafico = GraficoBarrasDashboard()
        paleta = grafico.palette()
        paleta.setColor(QPalette.Button, QColor("#123456"))
        grafico.setPalette(paleta)
        grafico.resize(480, 230)
        grafico.definir_dados([("Produto A", 10), ("Produto B", 5)], "un.")
        imagem = QImage(grafico.size(), QImage.Format_ARGB32)
        imagem.fill(Qt.transparent)

        grafico.render(imagem)

        self.assertEqual(imagem.pixelColor(300, 62), QColor("#123456"))

    def test_estado_sem_dados_renderiza_sem_erro(self):
        _, imagem = self._renderizar([])

        self.assertFalse(imagem.isNull())


if __name__ == "__main__":
    unittest.main()
