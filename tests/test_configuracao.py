import os
import tempfile
import unittest

from OCRCONTRATOS import carregar_configuracao_banco


class ConfiguracaoBancoTests(unittest.TestCase):
    def test_carrega_parametros_editaveis_do_ini(self):
        conteudo = (
            "[database]\n"
            "host = 192.168.15.208\n"
            "port = 3051\n"
            r"database = D:\dados\contratos.fdb" "\n"
            "user = teste\n"
            "password = senha%com%sinal\n"
            "charset = UTF8\n"
        )
        with tempfile.TemporaryDirectory() as diretorio:
            caminho = os.path.join(diretorio, "config.ini")
            with open(caminho, "w", encoding="utf-8") as arquivo:
                arquivo.write(conteudo)

            configuracao = carregar_configuracao_banco(caminho)

        self.assertEqual(configuracao["host"], "192.168.15.208")
        self.assertEqual(configuracao["port"], 3051)
        self.assertEqual(configuracao["database"], r"D:\dados\contratos.fdb")
        self.assertEqual(configuracao["password"], "senha%com%sinal")

    def test_avisa_quando_config_ini_nao_existe(self):
        with self.assertRaises(FileNotFoundError):
            carregar_configuracao_banco(
                os.path.join(tempfile.gettempdir(), "config-que-nao-existe.ini")
            )

    def test_separa_host_e_caminho_no_endereco_combinado(self):
        conteudo = (
            "[database]\n"
            "database = 192.168.15.208: E:\\dados\\contratos.fdb\n"
            "user = teste\n"
            "password = senha\n"
            "charset = UTF8\n"
        )
        with tempfile.TemporaryDirectory() as diretorio:
            caminho = os.path.join(diretorio, "config.ini")
            with open(caminho, "w", encoding="utf-8") as arquivo:
                arquivo.write(conteudo)

            configuracao = carregar_configuracao_banco(caminho)

        self.assertEqual(configuracao["host"], "192.168.15.208")
        self.assertEqual(
            configuracao["database"], r"E:\dados\contratos.fdb"
        )


if __name__ == "__main__":
    unittest.main()
