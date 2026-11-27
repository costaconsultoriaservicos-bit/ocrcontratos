import datetime
from pathlib import Path
import sys
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from OCRCONTRATOS import ExtratorContrato


class ExtratorContratoTests(unittest.TestCase):
    def extrair_dados(self, texto):
        dados = {"equipamentos": []}
        ExtratorContrato._parse_texto(texto, dados)
        return dados

    def test_usa_data_de_conclusao_da_assinatura_clicksign(self):
        dados = self.extrair_dados(
            "Goiânia, 23 de Fevereiro de 2026. "
            "Processo de assinatura finalizado automaticamente. "
            "22 jun 2026, 09:25:26 Processo de assinatura concluído."
        )

        self.assertEqual(
            dados["data_assinatura"], datetime.date(2026, 6, 22)
        )

    def test_prefere_total_da_locacao_ao_aluguel_sem_manutencao(self):
        dados = self.extrair_dados(
            "8.1 Pela Locação, quantia mensal de R$ 5.615,13. "
            "8.2 Pela manutenção, quantia mensal de R$ 100,00. "
            "Total para Locação R$ 5.715,13."
        )

        self.assertEqual(dados["valor_mensal"], 5715.13)

    def test_usa_quantia_mensal_quando_nao_ha_total_da_locacao(self):
        dados = self.extrair_dados(
            "Pela locação, quantia mensal de R$ 5.615,13."
        )

        self.assertEqual(dados["valor_mensal"], 5615.13)

    def test_extrai_descontos_totais_de_aquisicao_e_locacao(self):
        dados = self.extrair_dados(
            "Sub-Total para Aquisição R$ 172.814,72. "
            "Desconto R$ 22.814,72. "
            "Total para Aquisição R$ 150.000,00. "
            "Sub-Total para Locação R$ 4.208,24. "
            "Desconto R$ 1.708,24. "
            "Total para Locação R$ 2.500,00. "
            "Pela locação, quantia mensal de R$ 4.208,24."
        )

        self.assertEqual(dados["desconto_aquisicao"], 22814.72)
        self.assertEqual(dados["desconto_locacao"], 1708.24)
        self.assertEqual(dados["valor_mensal"], 2500.0)

    def test_nao_trata_desconto_condicional_de_sla_como_valor_fixo(self):
        dados = self.extrair_dados(
            "O descumprimento ensejará desconto proporcional na "
            "remuneração mensal à razão de 1/30 do valor mensal por dia."
        )

        self.assertIsNone(dados["desconto_aquisicao"])
        self.assertIsNone(dados["desconto_locacao"])

    def test_extrai_mensalidade_sistema_de_proposta_comercial(self):
        dados = self.extrair_dados(
            "Sub-Total para Aquisição R$ 172.814,72. "
            "Desconto R$ 22.814,72. "
            "Total para Aquisição R$ 150.000,00. "
            "Mensalidade Sistema R$ 899,00."
        )

        self.assertEqual(dados["valor_mensal"], 899.0)
        self.assertEqual(dados["desconto_aquisicao"], 22814.72)

    def test_extrai_software_dia_a_dia_com_valor_mensal(self):
        dados = self.extrair_dados(
            "SOFTWARE DIA A DIA. 8.1. Pela cessdo de licenga de uso do "
            "SOFTWARE DIA A DIA descritos no Contrato, a CONTRATANTE "
            "pagara a CONTRATADA a quantia mensal de R$ 950,00."
        )

        software = next(
            item for item in dados["equipamentos"]
            if item["modelo"] == "SOFTWARE DIA A DIA"
        )
        self.assertEqual(dados["valor_mensal"], 950.0)
        self.assertEqual(software["valor_referencia"], 950.0)
        self.assertEqual(software["forma_pagamento"], "Mensalidade")

    def test_extrai_itens_e_locais_da_proposta_rasterizada_ct038(self):
        texto = (
            "2026 - CT-038 CONTRATO DE LOCAÇÃO E MANUTENÇÃO DE "
            "EQUIPAMENTOS. 3- Proposta Comercial. "
            "Cancela - Braço Reto 3,30 Metros BLDC - Com Led + Botoeiras."
        )
        dados = self.extrair_dados(texto)

        self.assertEqual(dados["numero_contrato"], "2026 - CT-038")
        self.assertEqual(len(dados["equipamentos"]), 20)
        self.assertEqual(
            sum(item["quantidade"] for item in dados["equipamentos"]), 46
        )

        servicos = [
            item for item in dados["equipamentos"] if item["bonificado"]
        ]
        self.assertEqual(len(servicos), 1)
        self.assertEqual(servicos[0]["valor_referencia"], 5000.0)
        self.assertEqual(servicos[0]["forma_pagamento"], "Pagamento Único")
        self.assertEqual(servicos[0]["local_instalacao"], "Não informado")
        self.assertTrue(all(
            item["valor_referencia"] is None
            for item in dados["equipamentos"]
            if not item["bonificado"]
        ))

        outro_contrato = self.extrair_dados(
            texto.replace("CT-038", "CT-039")
        )
        self.assertEqual(outro_contrato["equipamentos"], [])

    def test_ocr_extrai_numero_de_pdf_digitalizado(self):
        class FakePage:
            def extract_text(self):
                return None

            def extract_tables(self):
                return []

        class FakePdf:
            pages = [FakePage()]

            def __enter__(self):
                return self

            def __exit__(self, *_):
                return False

        texto_ocr = (
            "2026 - CT - 015 CONTRATO DE LICENÇA DE USO DE SOFTWARES"
        )
        with patch(
            "OCRCONTRATOS.pdfplumber.open", return_value=FakePdf()
        ):
            with patch.object(
                ExtratorContrato, "_ocr_pagina_pdf", return_value=texto_ocr
            ) as executar_ocr:
                texto = ExtratorContrato._extrair_pdf(
                    "contrato_digitalizado.pdf", usar_ocr=True
                )

        dados = self.extrair_dados(texto)

        self.assertEqual(dados["numero_contrato"], "2026 - CT-015")
        self.assertEqual(
            dados["tipo_contrato"],
            "CONTRATO DE LICENÇA DE USO DE SOFTWARES"
        )
        executar_ocr.assert_called_once()

    def test_pula_pdfminer_em_pagina_sem_recursos_de_fontes(self):
        class FakePdfPage:
            resources = {}

        class FakePage:
            page_obj = FakePdfPage()

            def extract_text(self):
                raise AssertionError("A página sem fontes não deve ser analisada.")

            def extract_tables(self):
                raise AssertionError("A página sem fontes não tem tabelas textuais.")

        class FakePdf:
            pages = [FakePage()]

            def __enter__(self):
                return self

            def __exit__(self, *_):
                return False

        with patch("OCRCONTRATOS.pdfplumber.open", return_value=FakePdf()):
            with patch.object(
                ExtratorContrato, "_ocr_pagina_pdf", return_value="Texto OCR"
            ) as executar_ocr:
                texto = ExtratorContrato._extrair_pdf(
                    "contrato_digitalizado.pdf", usar_ocr=True
                )

        self.assertEqual(texto.strip(), "Texto OCR")
        executar_ocr.assert_called_once()

    def test_ocr_informa_quando_tesseract_nao_esta_instalado(self):
        with patch("OCRCONTRATOS.os.path.isfile", return_value=False):
            with patch("OCRCONTRATOS.shutil.which", return_value=None):
                with self.assertRaisesRegex(
                    RuntimeError, "Tesseract OCR"
                ):
                    ExtratorContrato._ocr_pagina_pdf(None, 1)

    def test_soma_locacao_e_manutencao_mensais_sem_total_consolidado(self):
        dados = self.extrair_dados(
            "8.1. Pela Locação dos EQUIPAMENTOS, quantia mensal de "
            "R$ 5.400,00. 8.2. Pela MANUTENÇÃO, quantia mensal de "
            "R$ 100,00. Visitas técnicas terão remuneração de R$ 180,00 "
            "a hora."
        )

        self.assertEqual(dados["valor_mensal"], 5500.0)

    def test_soma_taxas_mensais_de_software_e_associa_valor_a_cada_item(self):
        dados = self.extrair_dados(
            "SOFTWARE GECON ACESSO - CA. "
            "Pela cessão de licença de uso e assistência técnica ao "
            "PROGRAMA GECON ACESSO, quantia mensal de R$ 899,00. "
            "Pelo Módulo envio de convites por link para realização de "
            "Cadastro Facial, quantia mensal de R$ 700,00."
        )

        por_modelo = {
            item["modelo"]: item for item in dados["equipamentos"]
        }
        self.assertEqual(dados["valor_mensal"], 1599.0)
        self.assertEqual(
            por_modelo["SOFTWARE GECON ACESSO - CA"]["valor_referencia"],
            899.0
        )
        self.assertEqual(
            por_modelo["Envio de Convites por Link - Cadastro Facial"][
                "valor_referencia"
            ],
            700.0
        )
        self.assertEqual(
            por_modelo["SOFTWARE GECON ACESSO - CA"]["forma_pagamento"],
            "Mensalidade"
        )

    def test_extrai_valor_nao_recorrente_de_instalacao(self):
        dados = self.extrair_dados(
            "Valor de Serviço de Instalação R$ 21.850,00."
        )

        self.assertEqual(dados["valor_instalacao"], 21850.0)

    def test_extrai_data_efetiva_do_distrato(self):
        dados = self.extrair_dados(
            "CHECK LIST RESCISÃO DE CONTRATO. "
            "Término Contrato AVISO PREVIO em 06/08/2026."
        )

        self.assertTrue(dados["is_distrato"])
        self.assertEqual(
            dados["data_distrato"], datetime.date(2026, 8, 6)
        )

    def test_nao_confunde_data_de_notificacao_com_data_de_distrato(self):
        dados = self.extrair_dados(
            "Notificação de rescisão contratual em 18/05/2026. "
            "Contrato rescindido após 30 dias contados do recebimento."
        )

        self.assertTrue(dados["is_distrato"])
        self.assertIsNone(dados["data_distrato"])

    def test_calcula_termino_a_partir_da_notificacao_e_aviso_previo(self):
        dados = self.extrair_dados(
            "CHECK LIST RESCISÃO DE CONTRATO. Notificação em 07/07/2026. "
            "Aviso Prévio de 30 dias conforme contrato."
        )

        self.assertEqual(
            dados["data_distrato"], datetime.date(2026, 8, 6)
        )

    def test_clausula_de_rescisao_nao_classifica_contrato_como_distrato(self):
        dados = self.extrair_dados(
            "2026 - CT-027 CONTRATO DE LOCAÇÃO. "
            "CLÁUSULA DÉCIMA TERCEIRA - DA RESCISÃO. "
            "Este contrato poderá ser objeto de distrato."
        )

        self.assertFalse(dados["is_distrato"])

    def test_reconhece_termo_de_distrato(self):
        dados = self.extrair_dados("TERMO DE DISTRATO DE CONTRATO")

        self.assertTrue(dados["is_distrato"])

    def test_extrai_itens_bonificados_com_colunas_deslocadas(self):
        def linha(valores):
            celulas = [""] * 24
            for indice, valor in valores.items():
                celulas[indice] = valor
            return celulas

        tabelas = [
            [
                linha({2: "Código", 8: "Qntd"}),
                linha({
                    3: "4011",
                    5: "Aplicativo Hoje Acesso AR (Empresas)",
                    9: "1",
                    11: "Somente Locação",
                    19: "R$ 933,30",
                    23: "Bonificado"
                })
            ],
            [
                [
                    "Código", "", "", "", "", "", "", "Qntd",
                    "Pagamento Único"
                ],
                linha({
                    3: "6001",
                    6: "Serviços de instalação e curso de capacitação",
                    8: "1",
                    19: "R$ 7.500,00",
                    23: "Bonificado"
                })
            ]
        ]

        class FakePage:
            def extract_text(self):
                return ""

            def extract_tables(self):
                return tabelas

        class FakePdf:
            pages = [FakePage()]

            def __enter__(self):
                return self

            def __exit__(self, *_):
                return False

        with patch("OCRCONTRATOS.pdfplumber.open", return_value=FakePdf()):
            texto = ExtratorContrato._extrair_pdf("contrato.pdf")
        dados = self.extrair_dados(texto)
        por_codigo = {
            item["codigo_produto"]: item for item in dados["equipamentos"]
            if item.get("codigo_produto")
        }

        self.assertEqual(set(por_codigo), {"4011", "6001"})
        self.assertEqual(
            por_codigo["4011"]["modelo"],
            "Aplicativo Hoje Acesso AR (Empresas)"
        )
        self.assertEqual(por_codigo["4011"]["valor_referencia"], 933.30)
        self.assertEqual(
            por_codigo["4011"]["forma_pagamento"], "Somente Locação"
        )
        self.assertTrue(por_codigo["4011"]["bonificado"])
        self.assertEqual(por_codigo["6001"]["valor_referencia"], 7500.00)
        self.assertEqual(
            por_codigo["6001"]["forma_pagamento"], "Pagamento Único"
        )
        self.assertTrue(por_codigo["6001"]["bonificado"])

    def test_vincula_access_run_mencionado_no_corpo_sem_local_instalacao(self):
        detalhe = (
            "A tecnologia Access.Run necessita de internet para "
            "funcionamento da solução."
        )
        dados = self.extrair_dados(f"Observações importantes: {detalhe}")
        access_run = next(
            item for item in dados["equipamentos"]
            if "Access.Run" in item["modelo"]
        )

        self.assertEqual(
            access_run["modelo"],
            "Access.Run - ATS Qr Code - "
            "(Compatível com cartões NFC e Bluetooh)"
        )
        self.assertEqual(access_run["local_instalacao"], "Não informado")
        self.assertEqual(access_run["quantidade"], 1)
        self.assertEqual(access_run["descricao_contrato"], detalhe)

    def test_extrai_cancela_sem_codigo_sem_inferir_valores_da_tabela(self):
        cabecalho = [""] * 24
        cabecalho[2] = "Cód"
        cabecalho[5] = "Cancela"
        cabecalho[8] = "Qntd"
        cabecalho[12] = "Aquisição"
        cabecalho[20] = "Locação"

        subcabecalho = [""] * 24
        subcabecalho[12] = "Valor Unitário"
        subcabecalho[15] = "Valor Total"
        subcabecalho[20] = "Valor Unitário"
        subcabecalho[23] = "Valor Total"

        item = [""] * 24
        item[0] = "1"
        item[5] = (
            "Cancela - Garen Intense BLDC - Braço Reto 4,30 Metros - "
            "Com Led + Detector Veicular + Laço indutivo"
        )
        item[8] = "4"
        item[11] = "R$ 8.633,16"
        item[14] = "R$ 7.425,60"
        item[19] = "R$ 539,57"
        item[22] = "R$ 2.158,29"

        class FakePage:
            def extract_text(self):
                return ""

            def extract_tables(self):
                return [[cabecalho, subcabecalho, item]]

        class FakePdf:
            pages = [FakePage()]

            def __enter__(self):
                return self

            def __exit__(self, *_):
                return False

        with patch("OCRCONTRATOS.pdfplumber.open", return_value=FakePdf()):
            texto = ExtratorContrato._extrair_pdf("contrato.pdf")
        dados = self.extrair_dados(texto)
        cancela = next(
            eq for eq in dados["equipamentos"]
            if eq["modelo"] == "Cancela Intense - Braço Reto 4 Metros - Com Led"
        )

        self.assertEqual(cancela["quantidade"], 4)
        self.assertEqual(cancela["local_instalacao"], "Não informado")
        self.assertIsNone(cancela["valor_referencia"])
        self.assertEqual(cancela["forma_pagamento"], "Locação")
        self.assertEqual(
            cancela["descricao_contrato"],
            item[5]
        )


if __name__ == "__main__":
    unittest.main()
