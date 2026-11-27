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


class CNPJTests(unittest.TestCase):
    def criar_database(self, resultados=()):
        cursor = CursorSimulado(resultados)
        db = Database.__new__(Database)
        db.conn = ConexaoSimulada(cursor)
        return db, cursor

    def test_insere_cnpj_com_ou_sem_mascara_e_persiste_formatado(self):
        cnpjs = ("11222333000181", "11.222.333/0001-81")

        for cnpj in cnpjs:
            with self.subTest(cnpj=cnpj):
                db, cursor = self.criar_database()
                with patch.object(Database, "_proximo_id", return_value=42):
                    id_cliente = db.obter_ou_atualizar_cliente(
                        "Cliente Teste", cnpj
                    )

                self.assertEqual(id_cliente, 42)
                self.assertEqual(
                    cursor.executados[0][1], ("11222333000181",)
                )
                self.assertEqual(
                    cursor.executados[1][1][2], "11.222.333/0001-81"
                )
                self.assertEqual(db.conn.commits, 1)

    def test_localiza_cliente_existente_sem_exigir_mascara(self):
        db, cursor = self.criar_database([(7,)])

        id_cliente = db.obter_ou_atualizar_cliente(
            "Cliente Atualizado", "11222333000181"
        )

        self.assertEqual(id_cliente, 7)
        self.assertEqual(cursor.executados[0][1], ("11222333000181",))
        self.assertEqual(
            cursor.executados[1][1][0], "11.222.333/0001-81"
        )
        self.assertEqual(db.conn.commits, 1)


if __name__ == "__main__":
    unittest.main()
