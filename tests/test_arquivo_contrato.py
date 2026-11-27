import unittest
from unittest.mock import patch

from OCRCONTRATOS import Database


class CursorSimulado:
    def __init__(self, resultados=()):
        self.resultados = list(resultados)
        self.executados = []

    def execute(self, sql, parametros=()):
        self.executados.append((sql, parametros))

    def fetchone(self):
        return self.resultados.pop(0) if self.resultados else None


class ConexaoSimulada:
    def __init__(self, cursor):
        self.cursor_simulado = cursor
        self.commits = 0
        self.rollbacks = 0

    def cursor(self):
        return self.cursor_simulado

    def commit(self):
        self.commits += 1

    def rollback(self):
        self.rollbacks += 1


class ArquivoContratoTests(unittest.TestCase):
    def test_insert_grava_nome_e_conteudo_binario(self):
        cursor = CursorSimulado()
        db = Database.__new__(Database)
        db.conn = ConexaoSimulada(cursor)
        conteudo = b"%PDF-1.7\x00conteudo"

        with patch.object(Database, "_proximo_id", return_value=42):
            id_contrato = db.inserir_contrato(
                7, "2026 - CT-040", "Contrato", "Misto", None,
                None, r"C:\Users\Pessoa\Downloads\contrato.pdf", "",
                "contrato.pdf", conteudo, 21850.0, 22814.72, 1708.24
            )

        sql, parametros = cursor.executados[0]
        self.assertIn("ARQUIVO_CONTEUDO", sql)
        self.assertEqual(id_contrato, 42)
        self.assertEqual(
            parametros[-5:],
            ("contrato.pdf", conteudo, 21850.0, 22814.72, 1708.24)
        )
        self.assertEqual(db.conn.commits, 1)

    def test_preenche_arquivo_de_registro_antigo_se_estiver_ausente(self):
        cursor = CursorSimulado([(0,)])
        db = Database.__new__(Database)
        db.conn = ConexaoSimulada(cursor)
        conteudo = b"%PDF-1.7\x00conteudo"

        resultado = db.armazenar_arquivo_contrato_se_ausente(
            42, "contrato.pdf", conteudo
        )

        self.assertTrue(resultado)
        self.assertEqual(len(cursor.executados), 2)
        self.assertEqual(
            cursor.executados[1][1], ("contrato.pdf", conteudo, 42)
        )
        self.assertEqual(db.conn.commits, 1)


if __name__ == "__main__":
    unittest.main()
