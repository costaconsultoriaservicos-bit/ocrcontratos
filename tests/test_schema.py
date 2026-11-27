import unittest

from OCRCONTRATOS import Database


class SchemaCursor:
    def __init__(self, connection):
        self.connection = connection
        self.result = None

    def execute(self, sql, params=()):
        if "FROM RDB$RELATIONS" in sql:
            self.result = (
                1 if params[0] in self.connection.tables else 0,
            )
        elif sql.lstrip().startswith("CREATE TABLE"):
            self.connection.created.append(sql)

    def fetchone(self):
        return self.result


class SchemaConnection:
    def __init__(self, tables):
        self.tables = set(tables)
        self.created = []
        self.commits = 0

    def cursor(self):
        return SchemaCursor(self)

    def commit(self):
        self.commits += 1

    def rollback(self):
        pass


class SchemaTests(unittest.TestCase):
    def test_nao_reexecuta_create_table_para_tabelas_existentes(self):
        db = Database.__new__(Database)
        db.conn = SchemaConnection({
            "CLIENTES",
            "CONTRATOS",
            "EQUIPAMENTOS",
            "CONTRATO_EQUIPAMENTO",
            "ADITIVOS",
            "USUARIOS"
        })

        db._criar_tabelas()

        self.assertEqual(db.conn.created, [])
        self.assertEqual(db.conn.commits, 0)


if __name__ == "__main__":
    unittest.main()
