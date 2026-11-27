import unittest

from OCRCONTRATOS import (
    Database,
    _formatar_linha_equipamento,
)


class FakeCursor:
    def __init__(self, fail_on_link=False, duplicate_link=False):
        self.statements = []
        self.fail_on_link = fail_on_link
        self.duplicate_link = duplicate_link
        self.rowcount = 1

    def execute(self, sql, params=()):
        self.statements.append((sql, params))
        if self.fail_on_link and "UPDATE OR INSERT INTO CONTRATO_EQUIPAMENTO" in sql:
            raise RuntimeError("link failed")
        if (
            self.duplicate_link
            and "UPDATE OR INSERT INTO CONTRATO_EQUIPAMENTO" in sql
        ):
            raise RuntimeError(
                'violation of PRIMARY KEY constraint '
                '"PK_CONTRATO_EQUIPAMENTO"'
            )

    def fetchone(self):
        sql = self.statements[-1][0]
        if "GEN_ID(" in sql:
            return (42,)
        if "SELECT 1 FROM CONTRATO_EQUIPAMENTO" in sql:
            return (1,)
        return None

    def fetchall(self):
        return []


class FakeConnection:
    def __init__(self):
        self.fake_cursor = FakeCursor()
        self.commits = 0
        self.rollbacks = 0

    def cursor(self):
        return self.fake_cursor

    def commit(self):
        self.commits += 1

    def rollback(self):
        self.rollbacks += 1


class ListagemEquipamentosTests(unittest.TestCase):
    def test_preenche_campos_ausentes_de_equipamento_vinculado(self):
        row = (
            19,
            "Cancela Intense - Braço Reto 4 Metros - Com Led",
            "Cancela Intense - Braço Reto 4 Metros - Com Led",
            "Cancela",
            None,
            None,
            "2026 - CT-040",
            "Locação",
            "Cliente Teste",
            None,
            None,
            None,
            None,
            None,
            None,
            7,
            "Não informado"
        )

        valores = _formatar_linha_equipamento(row)

        self.assertEqual(valores[5], "2026 - CT-040")
        self.assertEqual(valores[6], "Locação")
        self.assertEqual(valores[7], "Cliente Teste")
        self.assertEqual(valores[9], "")
        self.assertEqual(valores[10], "")
        self.assertEqual(valores[13], "Não")

    def test_mostra_nao_para_equipamento_vinculado_nao_bonificado(self):
        row = (
            18, "Cancela 4,30 m", "Cancela Intense - Braço Reto 4 Metros",
            "Cancela", "Garen", "Não informado", "2026 - CT-040",
            "Locação", "Cliente Teste", 4, None, "Locação", 539.57, 0,
            "NF-123", 7, "Portaria"
        )

        valores = _formatar_linha_equipamento(row)

        self.assertEqual(valores[5], "2026 - CT-040")
        self.assertEqual(valores[9], "")
        self.assertEqual(valores[10], "NF-123")
        self.assertEqual(valores[13], "Não")

    def test_listagem_usa_vinculos_contratuais_como_tabela_base(self):
        db = Database.__new__(Database)
        db.conn = FakeConnection()

        self.assertEqual(db.listar_equipamentos(), [])

        sql = db.conn.fake_cursor.statements[0][0]
        self.assertIn("FROM CONTRATO_EQUIPAMENTO CE", sql)
        self.assertIn("JOIN EQUIPAMENTOS E ON E.ID = CE.ID_EQUIPAMENTO", sql)
        self.assertIn("JOIN CONTRATOS C ON C.ID = CE.ID_CONTRATO", sql)
        self.assertIn("CE.NUMERO_NOTA", sql)
        self.assertIn("CE.ID_CONTRATO", sql)
        self.assertIn("CE.LOCAL_INSTALACAO", sql)
        self.assertNotIn("LEFT JOIN CONTRATO_EQUIPAMENTO", sql)

    def test_atualiza_codigo_produto_no_catalogo(self):
        db = Database.__new__(Database)
        db.conn = FakeConnection()

        db.atualizar_codigo_produto(12, "  PROD-123  ")

        sql, params = db.conn.fake_cursor.statements[0]
        self.assertIn("UPDATE EQUIPAMENTOS SET CODIGO_PRODUTO = ?", sql)
        self.assertEqual(params, ("PROD-123", 12))
        self.assertEqual(db.conn.commits, 1)

    def test_atualiza_numero_nota_no_vinculo_do_contrato(self):
        db = Database.__new__(Database)
        db.conn = FakeConnection()

        db.atualizar_numero_nota(7, 12, "Portaria", "  NF-456  ")

        sql, params = db.conn.fake_cursor.statements[0]
        self.assertIn("UPDATE CONTRATO_EQUIPAMENTO SET NUMERO_NOTA = ?", sql)
        self.assertIn("ID_CONTRATO = ?", sql)
        self.assertIn("ID_EQUIPAMENTO = ?", sql)
        self.assertIn("LOCAL_INSTALACAO = ?", sql)
        self.assertEqual(params, ("NF-456", 7, 12, "Portaria"))
        self.assertEqual(db.conn.commits, 1)

    def test_excluir_contrato_remove_equipamentos_orfaos_sem_vinculos(self):
        db = Database.__new__(Database)
        db.conn = FakeConnection()

        db.excluir_contrato(7)

        statements = [sql for sql, _ in db.conn.fake_cursor.statements]
        self.assertIn("DELETE FROM CONTRATO_EQUIPAMENTO", statements[0])
        self.assertIn("DELETE FROM CONTRATOS", statements[2])
        self.assertIn("DELETE FROM EQUIPAMENTOS", statements[3])
        self.assertIn("NOT EXISTS", statements[3])
        self.assertEqual(db.conn.commits, 1)
        self.assertEqual(db.conn.rollbacks, 0)

    def test_equipamento_novo_reverte_se_vinculo_falhar(self):
        db = Database.__new__(Database)
        db.conn = FakeConnection()
        db.conn.fake_cursor.fail_on_link = True

        id_equipamento = db.get_or_create_equipamento("Modelo de teste")
        self.assertEqual(id_equipamento, 42)
        self.assertEqual(db.conn.commits, 0)

        with self.assertRaisesRegex(RuntimeError, "link failed"):
            db.vincular_equipamento(7, id_equipamento, 1)

        self.assertEqual(db.conn.commits, 0)
        self.assertEqual(db.conn.rollbacks, 1)

    def test_vinculo_existente_recupera_colisao_de_chave_primaria(self):
        db = Database.__new__(Database)
        db.conn = FakeConnection()
        db.conn.fake_cursor.duplicate_link = True

        db.vincular_equipamento(7, 42, 3, "Portaria")

        statements = [
            sql for sql, _ in db.conn.fake_cursor.statements
        ]
        self.assertIn("SELECT 1 FROM CONTRATO_EQUIPAMENTO", statements[1])
        self.assertIn("UPDATE CONTRATO_EQUIPAMENTO SET", statements[2])
        self.assertEqual(db.conn.rollbacks, 1)
        self.assertEqual(db.conn.commits, 1)


if __name__ == "__main__":
    unittest.main()
