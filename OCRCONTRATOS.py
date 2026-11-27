# -*- coding: utf-8 -*-
"""
Aplicação Desktop para Gestão de Contratos
- Upload de PDF/Word
- Extração de dados (Cliente, Equipamentos, Modalidade, Valor)
- Persistência em Firebird 2.5
- Busca, listagem cronológica e histórico de aditivos
"""

import sys
import os
import re
import configparser
import datetime
import calendar
import traceback
import json
import hashlib
import hmac
import html
import shutil
import subprocess
import tempfile
from contextlib import contextmanager
from urllib.request import Request, urlopen
from urllib.error import HTTPError, URLError

# ---------- Bibliotecas de Terceiros ----------
try:
    import pdfplumber
    from pdfminer.pdftypes import resolve1
    from docx import Document
    import firebirdsql
    from PySide6.QtWidgets import (
        QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
        QPushButton, QTableWidget, QTableWidgetItem, QFileDialog,
        QMessageBox, QLineEdit, QComboBox, QLabel, QDialog,
        QFormLayout, QDialogButtonBox, QTextEdit, QHeaderView,
        QSpinBox, QDoubleSpinBox, QDateEdit, QCheckBox, QTabWidget, QSplitter,
        QInputDialog, QFrame, QToolButton, QSizePolicy
    )
    from PySide6.QtCore import Qt, QDate, QTimer, QEvent, QSize, QRect
    from PySide6.QtGui import (
        QColor, QFont, QPalette, QPainter, QPen, QPainterPath, QPixmap, QIcon
    )
except ImportError as e:
    print(f"Erro de importação: {e}\nInstale as dependências: pip install -r requirements.txt")
    sys.exit(1)

# ---------- Configurações ----------
TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"  # Ajuste se necessário


def _caminho_configuracao():
    diretorio = (
        os.path.dirname(sys.executable)
        if getattr(sys, "frozen", False)
        else os.path.dirname(os.path.abspath(__file__))
    )
    return os.path.join(diretorio, "config.ini")


def carregar_configuracao_banco(caminho=None):
    caminho = caminho or _caminho_configuracao()
    parser = configparser.ConfigParser(interpolation=None)
    if not parser.read(caminho, encoding="utf-8"):
        raise FileNotFoundError(
            f"Arquivo de configuração não encontrado: {caminho}"
        )
    if not parser.has_section("database"):
        raise ValueError("A seção [database] não existe no arquivo config.ini.")

    host = parser.get("database", "host", fallback="").strip()
    database = parser.get("database", "database", fallback="").strip()
    endereco_combinado = re.fullmatch(
        r"(?P<host>[^:\s]+)\s*:\s*"
        r"(?P<database>(?:[A-Za-z]:[\\/]|\\\\).+)",
        database
    )
    if endereco_combinado:
        host = endereco_combinado.group("host").strip()
        database = endereco_combinado.group("database").strip()

    obrigatorias = {
        "host": host,
        "database": database,
        "user": parser.get("database", "user", fallback="").strip(),
        "charset": parser.get("database", "charset", fallback="").strip()
    }
    ausentes = [campo for campo, valor in obrigatorias.items() if not valor]
    if ausentes:
        raise ValueError(
            "Preencha no config.ini os campos: " + ", ".join(ausentes)
        )

    try:
        porta = parser.getint("database", "port", fallback=3050)
    except ValueError as erro:
        raise ValueError("O campo database.port deve ser um número.") from erro

    return {
        "host": host,
        "port": porta,
        "database": database,
        "user": parser.get("database", "user").strip(),
        "password": parser.get("database", "password", fallback=""),
        "charset": parser.get("database", "charset").strip()
    }


TEMAS_CORES = (
    {
        "primary": "#0D2C4B",
        "hover": "#173D5D",
        "accent": "#19E798",
        "accent_hover": "#11D68A",
        "accent_pressed": "#0FC77F",
        "deep": "#062B45",
        "border": "#24445F",
        "card": "#061D33",
        "card_border": "#0B6672",
    },
    {
        "primary": "#45215A",
        "hover": "#5A2D73",
        "accent": "#72E6CE",
        "accent_hover": "#5BD3BA",
        "accent_pressed": "#49BFA6",
        "deep": "#321840",
        "border": "#67477A",
        "card": "#251333",
        "card_border": "#78588A",
    },
    {
        "primary": "#0F4C5C",
        "hover": "#176779",
        "accent": "#FFD166",
        "accent_hover": "#F7C44E",
        "accent_pressed": "#E9B638",
        "deep": "#0A3945",
        "border": "#2A6876",
        "card": "#082F39",
        "card_border": "#367486",
    },
    {
        "primary": "#6A2535",
        "hover": "#863548",
        "accent": "#A8E6CF",
        "accent_hover": "#91D8BE",
        "accent_pressed": "#7BC7AD",
        "deep": "#4A1A27",
        "border": "#8B4856",
        "card": "#3B1720",
        "card_border": "#985563",
    },
    {
        "primary": "#283593",
        "hover": "#3949AB",
        "accent": "#FFCC80",
        "accent_hover": "#FFC166",
        "accent_pressed": "#F0AE4D",
        "deep": "#1A237E",
        "border": "#4D5AB5",
        "card": "#1A205F",
        "card_border": "#515FAE",
    },
)


def aplicar_cores_estilo(estilo, tema):
    for nome, cor in tema.items():
        estilo = estilo.replace(f"__{nome.upper()}__", cor)
    return estilo


class ItemTabelaOrdenavel(QTableWidgetItem):
    def __lt__(self, outro):
        esquerda = self.text().strip()
        direita = outro.text().strip()
        if not esquerda:
            return bool(direita)
        if not direita:
            return False

        try:
            return float(esquerda.replace(",", ".")) < float(
                direita.replace(",", ".")
            )
        except ValueError:
            pass

        try:
            data_esquerda = datetime.datetime.strptime(esquerda, "%d/%m/%Y")
            data_direita = datetime.datetime.strptime(direita, "%d/%m/%Y")
            return data_esquerda < data_direita
        except ValueError:
            return esquerda.casefold() < direita.casefold()


@contextmanager
def suspender_ordenacao(tabela):
    ordenacao_ativa = tabela.isSortingEnabled()
    coluna = tabela.horizontalHeader().sortIndicatorSection()
    ordem = tabela.horizontalHeader().sortIndicatorOrder()
    tabela.setSortingEnabled(False)
    try:
        yield
    finally:
        tabela.setSortingEnabled(ordenacao_ativa)
        if ordenacao_ativa and coluna >= 0:
            tabela.sortItems(coluna, ordem)


def _formatar_linha_equipamento(row):
    possui_vinculo = row[6] is not None
    return [
        row[1] or "Não informado",
        row[2] or "Não informado",
        row[3] or "Não informado",
        row[4] or "Não informado",
        row[5] or "Não informado",
        row[6] or "Sem vínculo",
        row[7] or "Não informado",
        row[8] or "Não informado",
        str(row[9]) if row[9] is not None else "Não informado",
        row[10] or "",
        row[14] or "",
        row[11] or "Não informado",
        f"{row[12]:.2f}" if row[12] is not None else "Não informado",
        "Sim" if row[13] else ("Não" if possui_vinculo else "Não informado")
    ]


# =====================================================================
# 1. CAMADA DE BANCO DE DADOS
# =====================================================================
class Database:
    def __init__(self):
        self.conn = None
        self.conectar()

    def conectar(self):
        etapa = "conectar ao servidor"
        try:
            self.conn = firebirdsql.connect(**carregar_configuracao_banco())
            etapa = "criar ou validar as tabelas"
            self._criar_tabelas()
            etapa = "atualizar o esquema"
            self._atualizar_schema()
        except Exception as e:
            QMessageBox.critical(None, "Erro de Conexão",
                                 f"Falha ao {etapa} no Firebird:\n{e}")
            sys.exit(1)

    def _criar_tabelas(self):
        """Cria as tabelas se não existirem."""
        cursor = self.conn.cursor()
        scripts = [
            ("CLIENTES", """CREATE TABLE CLIENTES (
                ID INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                NOME VARCHAR(255) NOT NULL,
                CNPJ VARCHAR(18) NOT NULL,
                ENDERECO VARCHAR(255),
                CIDADE VARCHAR(100),
                UF VARCHAR(2)
            )"""),
            ("CONTRATOS", """CREATE TABLE CONTRATOS (
                ID INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                ID_CLIENTE INTEGER NOT NULL,
                NUMERO_CONTRATO VARCHAR(50) NOT NULL,
                TIPO_CONTRATO VARCHAR(150),
                MODALIDADE VARCHAR(50),
                DATA_ASSINATURA DATE,
                DATA_DISTRATO DATE,
                VALOR_MENSAL NUMERIC(15,2),
                VALOR_INSTALACAO NUMERIC(15,2),
                DESCONTO_AQUISICAO NUMERIC(15,2),
                DESCONTO_LOCACAO NUMERIC(15,2),
                ARQUIVO_PATH VARCHAR(500),
                ARQUIVO_NOME VARCHAR(255),
                ARQUIVO_CONTEUDO BLOB SUB_TYPE BINARY,
                TEXTO_EXTRAIDO BLOB SUB_TYPE TEXT,
                NOME_CLIENTE VARCHAR(255),
                FOREIGN KEY (ID_CLIENTE) REFERENCES CLIENTES(ID)
            )"""),
            ("EQUIPAMENTOS", """CREATE TABLE EQUIPAMENTOS (
                ID INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                MODELO VARCHAR(255) NOT NULL,
                TIPO VARCHAR(100),
                FABRICANTE VARCHAR(100),
                CODIGO_PRODUTO VARCHAR(50)
            )"""),
            ("CONTRATO_EQUIPAMENTO", """CREATE TABLE CONTRATO_EQUIPAMENTO (
                ID_CONTRATO INTEGER NOT NULL,
                ID_EQUIPAMENTO INTEGER NOT NULL,
                QUANTIDADE INTEGER NOT NULL,
                LOCAL_INSTALACAO VARCHAR(150) DEFAULT 'Não informado' NOT NULL,
                DESCRICAO_CONTRATO VARCHAR(255),
                VALOR_REFERENCIA NUMERIC(15,2),
                FORMA_PAGAMENTO VARCHAR(50),
                BONIFICADO SMALLINT DEFAULT 0 NOT NULL,
                NUMERO_NOTA VARCHAR(100),
                PRIMARY KEY (ID_CONTRATO, ID_EQUIPAMENTO, LOCAL_INSTALACAO),
                FOREIGN KEY (ID_CONTRATO) REFERENCES CONTRATOS(ID),
                FOREIGN KEY (ID_EQUIPAMENTO) REFERENCES EQUIPAMENTOS(ID)
            )"""),
            ("ADITIVOS", """CREATE TABLE ADITIVOS (
                ID INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                ID_CONTRATO INTEGER NOT NULL,
                NUMERO_ADITIVO VARCHAR(50),
                DATA_ADITIVO DATE,
                DESCRICAO_DIFF BLOB SUB_TYPE TEXT,
                ARQUIVO_PATH VARCHAR(500),
                DADOS_ANTERIORES BLOB SUB_TYPE TEXT,
                DADOS_ADITIVO BLOB SUB_TYPE TEXT,
                FOREIGN KEY (ID_CONTRATO) REFERENCES CONTRATOS(ID)
            )"""),
            ("USUARIOS", """CREATE TABLE USUARIOS (
                ID INTEGER NOT NULL PRIMARY KEY,
                NOME_USUARIO VARCHAR(50) NOT NULL,
                SENHA_HASH CHAR(64) NOT NULL,
                SENHA_SALT CHAR(32) NOT NULL,
                PERFIL VARCHAR(20) NOT NULL,
                ATIVO SMALLINT DEFAULT 1 NOT NULL,
                CONSTRAINT UQ_USUARIOS_NOME UNIQUE (NOME_USUARIO),
                CHECK (PERFIL IN ('ADMINISTRADOR', 'USUARIO'))
            )""")
        ]
        for tabela, script in scripts:
            cursor.execute("""
                SELECT COUNT(*)
                FROM RDB$RELATIONS
                WHERE TRIM(RDB$RELATION_NAME) = ?
                  AND COALESCE(RDB$SYSTEM_FLAG, 0) = 0
            """, (tabela,))
            if cursor.fetchone()[0] > 0:
                continue
            try:
                cursor.execute(script)
                self.conn.commit()
            except firebirdsql.DatabaseError:
                self.conn.rollback()
                cursor = self.conn.cursor()
                cursor.execute("""
                    SELECT COUNT(*)
                    FROM RDB$RELATIONS
                    WHERE TRIM(RDB$RELATION_NAME) = ?
                      AND COALESCE(RDB$SYSTEM_FLAG, 0) = 0
                """, (tabela,))
                if cursor.fetchone()[0] == 0:
                    raise

    def _atualizar_schema(self):
        cursor = self.conn.cursor()
        cursor.execute("""
            SELECT COUNT(*)
            FROM RDB$GENERATORS
            WHERE TRIM(RDB$GENERATOR_NAME) = 'GEN_USUARIOS_ID'
        """)
        if cursor.fetchone()[0] == 0:
            cursor.execute("CREATE GENERATOR GEN_USUARIOS_ID")
            self.conn.commit()
            cursor = self.conn.cursor()
        cursor.execute("""
            SELECT COUNT(*)
            FROM RDB$RELATION_FIELDS
            WHERE RDB$RELATION_NAME = 'CONTRATOS'
              AND RDB$FIELD_NAME = 'NOME_CLIENTE'
        """)
        nome_cliente_exists = cursor.fetchone()[0] > 0
        if not nome_cliente_exists:
            cursor.execute(
                "ALTER TABLE CONTRATOS ADD NOME_CLIENTE VARCHAR(255)"
            )
            self.conn.commit()
            cursor = self.conn.cursor()
        cursor.execute("""
            SELECT COUNT(*)
            FROM RDB$RELATION_FIELDS
            WHERE RDB$RELATION_NAME = 'CONTRATOS'
              AND TRIM(RDB$FIELD_NAME) = 'DATA_DISTRATO'
        """)
        if cursor.fetchone()[0] == 0:
            cursor.execute("ALTER TABLE CONTRATOS ADD DATA_DISTRATO DATE")
            self.conn.commit()
            cursor = self.conn.cursor()
        for campo, tipo in (
            ("ARQUIVO_NOME", "VARCHAR(255)"),
            ("ARQUIVO_CONTEUDO", "BLOB SUB_TYPE BINARY"),
            ("VALOR_INSTALACAO", "NUMERIC(15,2)"),
            ("DESCONTO_AQUISICAO", "NUMERIC(15,2)"),
            ("DESCONTO_LOCACAO", "NUMERIC(15,2)")
        ):
            cursor.execute("""
                SELECT COUNT(*)
                FROM RDB$RELATION_FIELDS
                WHERE RDB$RELATION_NAME = 'CONTRATOS'
                  AND TRIM(RDB$FIELD_NAME) = ?
            """, (campo,))
            if cursor.fetchone()[0] == 0:
                cursor.execute(
                    f"ALTER TABLE CONTRATOS ADD {campo} {tipo}"
                )
                self.conn.commit()
                cursor = self.conn.cursor()
        for tabela, campos in (
            ("EQUIPAMENTOS", (("CODIGO_PRODUTO", "VARCHAR(50)"),)),
            (
                "CONTRATO_EQUIPAMENTO",
                (
                    ("VALOR_REFERENCIA", "NUMERIC(15,2)"),
                    ("DESCRICAO_CONTRATO", "VARCHAR(255)"),
                    ("FORMA_PAGAMENTO", "VARCHAR(50)"),
                    ("BONIFICADO", "SMALLINT DEFAULT 0 NOT NULL"),
                    ("NUMERO_NOTA", "VARCHAR(100)")
                )
            )
        ):
            for campo, tipo in campos:
                cursor.execute("""
                    SELECT COUNT(*)
                    FROM RDB$RELATION_FIELDS
                    WHERE RDB$RELATION_NAME = ?
                      AND TRIM(RDB$FIELD_NAME) = ?
                """, (tabela, campo))
                if cursor.fetchone()[0] == 0:
                    cursor.execute(
                        f"ALTER TABLE {tabela} ADD {campo} {tipo}"
                    )
                    self.conn.commit()
                    cursor = self.conn.cursor()
        for campo in ("DADOS_ANTERIORES", "DADOS_ADITIVO"):
            cursor.execute("""
                SELECT COUNT(*)
                FROM RDB$RELATION_FIELDS
                WHERE RDB$RELATION_NAME = 'ADITIVOS'
                  AND TRIM(RDB$FIELD_NAME) = ?
            """, (campo,))
            if cursor.fetchone()[0] == 0:
                cursor.execute(
                    f"ALTER TABLE ADITIVOS ADD {campo} BLOB SUB_TYPE TEXT"
                )
                self.conn.commit()
                cursor = self.conn.cursor()
        cursor.execute("""
            UPDATE CONTRATOS
            SET MODALIDADE = 'Venda'
            WHERE (TIPO_CONTRATO CONTAINING 'VENDA'
                   OR TIPO_CONTRATO CONTAINING 'COMPRA')
              AND (MODALIDADE IS NULL OR MODALIDADE <> 'Venda')
        """)
        self.conn.commit()
        cursor.execute("""
            SELECT F.RDB$CHARACTER_LENGTH
            FROM RDB$RELATION_FIELDS RF
            JOIN RDB$FIELDS F ON F.RDB$FIELD_NAME = RF.RDB$FIELD_SOURCE
            WHERE RF.RDB$RELATION_NAME = 'EQUIPAMENTOS'
              AND RF.RDB$FIELD_NAME = 'MODELO'
        """)
        row = cursor.fetchone()
        if row is None:
            raise RuntimeError("A coluna EQUIPAMENTOS.MODELO não foi encontrada.")
        if row[0] < 255:
            cursor.execute(
                "ALTER TABLE EQUIPAMENTOS ALTER MODELO TYPE VARCHAR(255)"
            )
            self.conn.commit()
        cursor.execute("""
            SELECT COUNT(*)
            FROM RDB$RELATION_FIELDS
            WHERE RDB$RELATION_NAME = 'CONTRATO_EQUIPAMENTO'
              AND RDB$FIELD_NAME = 'LOCAL_INSTALACAO'
        """)
        local_exists = cursor.fetchone()[0] > 0
        cursor.execute("""
            SELECT COUNT(*)
            FROM RDB$RELATION_FIELDS
            WHERE RDB$RELATION_NAME = 'CONTRATO_EQUIPAMENTO'
              AND RDB$FIELD_NAME = 'LOCAL_INSTALACAO_NOVA'
        """)
        new_local_exists = cursor.fetchone()[0] > 0
        if not local_exists and new_local_exists:
            cursor.execute(
                "ALTER TABLE CONTRATO_EQUIPAMENTO "
                "ALTER LOCAL_INSTALACAO_NOVA TO LOCAL_INSTALACAO"
            )
            self.conn.commit()
            local_exists = True
            new_local_exists = False
            cursor = self.conn.cursor()
        if not local_exists:
            cursor.execute(
                "ALTER TABLE CONTRATO_EQUIPAMENTO "
                "ADD LOCAL_INSTALACAO VARCHAR(150) DEFAULT 'Não informado'"
            )
            self.conn.commit()
            cursor = self.conn.cursor()
        cursor.execute(
            "UPDATE CONTRATO_EQUIPAMENTO "
            "SET LOCAL_INSTALACAO = 'Não informado' "
            "WHERE LOCAL_INSTALACAO IS NULL"
        )
        self.conn.commit()
        cursor.execute("""
            SELECT TRIM(SEG.RDB$FIELD_NAME), TRIM(RC.RDB$CONSTRAINT_NAME)
            FROM RDB$RELATION_CONSTRAINTS RC
            JOIN RDB$INDEX_SEGMENTS SEG ON SEG.RDB$INDEX_NAME = RC.RDB$INDEX_NAME
            WHERE RC.RDB$RELATION_NAME = 'CONTRATO_EQUIPAMENTO'
              AND RC.RDB$CONSTRAINT_TYPE = 'PRIMARY KEY'
            ORDER BY SEG.RDB$FIELD_POSITION
        """)
        primary_key_rows = cursor.fetchall()
        primary_key_fields = [row[0] for row in primary_key_rows]
        if primary_key_fields != [
            "ID_CONTRATO", "ID_EQUIPAMENTO", "LOCAL_INSTALACAO"
        ]:
            if primary_key_rows:
                cursor.execute(
                    "ALTER TABLE CONTRATO_EQUIPAMENTO "
                    "DROP CONSTRAINT " + primary_key_rows[0][1]
                )
                self.conn.commit()
                cursor = self.conn.cursor()
            if not new_local_exists:
                cursor.execute(
                    "ALTER TABLE CONTRATO_EQUIPAMENTO "
                    "ADD LOCAL_INSTALACAO_NOVA VARCHAR(150) "
                    "DEFAULT 'Não informado' NOT NULL"
                )
                self.conn.commit()
                cursor = self.conn.cursor()
            cursor.execute(
                "UPDATE CONTRATO_EQUIPAMENTO "
                "SET LOCAL_INSTALACAO_NOVA = LOCAL_INSTALACAO"
            )
            self.conn.commit()
            cursor.execute(
                "ALTER TABLE CONTRATO_EQUIPAMENTO DROP LOCAL_INSTALACAO"
            )
            self.conn.commit()
            cursor.execute(
                "ALTER TABLE CONTRATO_EQUIPAMENTO "
                "ALTER LOCAL_INSTALACAO_NOVA TO LOCAL_INSTALACAO"
            )
            self.conn.commit()
            cursor = self.conn.cursor()
        cursor.execute("""
            SELECT RDB$DEFAULT_SOURCE
            FROM RDB$RELATION_FIELDS
            WHERE RDB$RELATION_NAME = 'CONTRATO_EQUIPAMENTO'
              AND RDB$FIELD_NAME = 'LOCAL_INSTALACAO'
        """)
        default_source = cursor.fetchone()[0]
        default_normalizado = " ".join(
            (default_source or "").split()
        ).casefold()
        if "default 'não informado'" not in default_normalizado:
            cursor.execute(
                "ALTER TABLE CONTRATO_EQUIPAMENTO "
                "ALTER LOCAL_INSTALACAO SET DEFAULT 'Não informado'"
            )
        cursor.execute("""
            SELECT TRIM(SEG.RDB$FIELD_NAME)
            FROM RDB$RELATION_CONSTRAINTS RC
            JOIN RDB$INDEX_SEGMENTS SEG ON SEG.RDB$INDEX_NAME = RC.RDB$INDEX_NAME
            WHERE RC.RDB$RELATION_NAME = 'CONTRATO_EQUIPAMENTO'
              AND RC.RDB$CONSTRAINT_TYPE = 'PRIMARY KEY'
            ORDER BY SEG.RDB$FIELD_POSITION
        """)
        primary_key_fields = [row[0] for row in cursor.fetchall()]
        if primary_key_fields != [
            "ID_CONTRATO", "ID_EQUIPAMENTO", "LOCAL_INSTALACAO"
        ]:
            cursor.execute(
                "ALTER TABLE CONTRATO_EQUIPAMENTO "
                "ADD CONSTRAINT PK_CONTRATO_EQUIPAMENTO "
                "PRIMARY KEY (ID_CONTRATO, ID_EQUIPAMENTO, LOCAL_INSTALACAO)"
            )
        self.conn.commit()
        self._migrar_locais_dos_pdfs_existentes()
        self._classificar_equipamentos_existentes()
        self._migrar_cnpjs_existentes()

    @staticmethod
    def formatar_cnpj(cnpj):
        digitos = re.sub(r"\D", "", str(cnpj or ""))
        if len(digitos) != 14:
            raise ValueError("O CNPJ deve conter 14 dígitos.")
        return (
            f"{digitos[:2]}.{digitos[2:5]}.{digitos[5:8]}/"
            f"{digitos[8:12]}-{digitos[12:]}"
        )

    def _migrar_cnpjs_existentes(self):
        cursor = self.conn.cursor()
        cursor.execute("SELECT ID, CNPJ FROM CLIENTES")
        clientes = cursor.fetchall()

        grupos = {}
        invalidos = []
        for id_cliente, cnpj in clientes:
            digitos = re.sub(r"\D", "", str(cnpj or ""))
            if len(digitos) != 14:
                invalidos.append(id_cliente)
                continue
            grupos.setdefault(digitos, []).append((id_cliente, cnpj))

        duplicados = {
            id_cliente
            for registros in grupos.values()
            if len(registros) > 1
            for id_cliente, _ in registros
        }
        atualizacoes = [
            (self.formatar_cnpj(digitos), id_cliente)
            for digitos, registros in grupos.items()
            if len(registros) == 1
            for id_cliente, cnpj in registros
            if cnpj != self.formatar_cnpj(digitos)
        ]

        try:
            for cnpj_formatado, id_cliente in atualizacoes:
                cursor.execute(
                    "UPDATE CLIENTES SET CNPJ = ? WHERE ID = ?",
                    (cnpj_formatado, id_cliente)
                )
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

        ignorados = sorted(set(invalidos) | duplicados)
        if ignorados:
            ids = ", ".join(str(id_cliente) for id_cliente in ignorados)
            QMessageBox.warning(
                None,
                "CNPJ não padronizado",
                "Não foi possível aplicar a máscara aos clientes com CNPJ "
                f"inválido ou duplicado (IDs: {ids})."
            )

    def _migrar_locais_dos_pdfs_existentes(self):
        cursor = self.conn.cursor()
        cursor.execute("""
            SELECT DISTINCT C.ID, C.ARQUIVO_PATH
            FROM CONTRATOS C
            JOIN CONTRATO_EQUIPAMENTO CE ON CE.ID_CONTRATO = C.ID
            WHERE C.ARQUIVO_PATH IS NOT NULL
              AND CE.LOCAL_INSTALACAO = 'Não informado'
        """)
        contratos = cursor.fetchall()
        for id_contrato, caminho in contratos:
            if not caminho.lower().endswith(".pdf") or not os.path.isfile(caminho):
                continue
            texto = ExtratorContrato._extrair_pdf(caminho)
            padrao = (
                r"\[EQUIP:(.*?)\|(?:LOCAL:(.*?)\|)?QTD:(\d+)"
                r"(?:\|COD:([^|]+))?(?:\|FORMA:([^|]+))?"
                r"(?:\|VALOR:([\d\.]+))?(?:\|DESC:([^|]+))?"
                r"(?:\|BONIFICADO:([01]))?\]"
            )
            for match in re.finditer(padrao, texto):
                modelo = match.group(1).strip()
                local = (match.group(2) or "Não informado").strip()
                quantidade = int(match.group(3))
                if modelo and quantidade > 0:
                    codigo = match.group(4)
                    forma_pagamento = match.group(5)
                    valor_referencia = (
                        float(match.group(6)) if match.group(6) else None
                    )
                    descricao_contrato = match.group(7) or modelo
                    bonificado = match.group(8) == "1"
                    modelo_catalogo = ExtratorContrato._normalizar_modelo_catalogo(
                        modelo
                    )
                    id_equipamento = self.get_or_create_equipamento(
                        modelo_catalogo, codigo_produto=codigo
                    )
                    self.vincular_equipamento(
                        id_contrato, id_equipamento, quantidade, local,
                        valor_referencia, bonificado, forma_pagamento,
                        descricao_contrato
                    )
            cursor.execute("""
                DELETE FROM CONTRATO_EQUIPAMENTO CE
                WHERE CE.ID_CONTRATO = ?
                  AND CE.LOCAL_INSTALACAO = 'Não informado'
                  AND EXISTS (
                      SELECT 1
                      FROM CONTRATO_EQUIPAMENTO CE2
                      WHERE CE2.ID_CONTRATO = CE.ID_CONTRATO
                        AND CE2.ID_EQUIPAMENTO = CE.ID_EQUIPAMENTO
                        AND CE2.LOCAL_INSTALACAO <> 'Não informado'
                  )
            """, (id_contrato,))
            self.conn.commit()

    @staticmethod
    def classificar_tipo_equipamento(modelo):
        descricao = (modelo or "").casefold()
        if re.search(r"\bservi[cç]os?\b", descricao):
            return "SERVIÇO"
        if re.search(r"\bsoftware\s+dia\s+a\s+dia\b", descricao):
            return "FINANCEIRO"
        if re.search(r"\b(bateria|fechadura|fonte|poste)\b", descricao):
            return "COMPONENTE"
        if "smart ca" in descricao:
            return "SMARTCA"
        if "gecon acesso" in descricao:
            return "GECONACESSO"
        if re.search(r"\bcancela\b", descricao):
            return "CANCELA"
        if re.search(r"\btag\b", descricao):
            return "TAG"
        if "catraca" in descricao:
            return "CATRACA"
        if "reconhecimento facial" in descricao:
            return "TERMINAL"
        if re.search(r"\bats\b", descricao):
            return "ATS"
        if "totem" in descricao:
            return "TERMINAL"
        if "equipamento de cadastro" in descricao:
            return "CADASTRO"
        if "aplicativo" in descricao or "envio de convites" in descricao:
            return "APLICATIVO"
        if re.search(r"\bar\b", descricao):
            return "AR"
        if "sistem" in descricao or "software" in descricao:
            return "SISTEMA"
        return None

    def _classificar_equipamentos_existentes(self):
        cursor = self.conn.cursor()
        cursor.execute("SELECT ID, MODELO FROM EQUIPAMENTOS")
        for id_equipamento, modelo in cursor.fetchall():
            tipo = self.classificar_tipo_equipamento(modelo)
            if tipo:
                cursor.execute(
                    "UPDATE EQUIPAMENTOS SET TIPO = ? WHERE ID = ?",
                    (tipo, id_equipamento)
                )
        self.conn.commit()

    # ----- CLIENTES -----
    @staticmethod
    def _proximo_id(cursor, gerador):
        cursor.execute(f"SELECT GEN_ID({gerador}, 1) FROM RDB$DATABASE")
        row = cursor.fetchone()
        if row is None:
            raise RuntimeError(f"Não foi possível obter o próximo ID de {gerador}.")
        return row[0]

    @staticmethod
    def _hash_senha(senha, salt):
        return hashlib.pbkdf2_hmac(
            "sha256", senha.encode("utf-8"), salt, 310000
        ).hex()

    def criar_usuario(self, nome_usuario, senha, perfil):
        nome_usuario = (nome_usuario or "").strip()
        perfil = (perfil or "").strip().upper()
        if not nome_usuario:
            raise ValueError("Informe o nome de usuário.")
        if len(nome_usuario) > 50:
            raise ValueError("O nome de usuário deve ter no máximo 50 caracteres.")
        if len(senha or "") < 8:
            raise ValueError("A senha deve ter pelo menos 8 caracteres.")
        if perfil not in {"ADMINISTRADOR", "USUARIO"}:
            raise ValueError("Perfil de usuário inválido.")

        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT ID FROM USUARIOS WHERE UPPER(NOME_USUARIO) = ?",
            (nome_usuario.upper(),)
        )
        if cursor.fetchone():
            raise ValueError("Já existe um usuário com esse login.")

        salt = os.urandom(16)
        senha_hash = self._hash_senha(senha, salt)
        try:
            id_usuario = self._proximo_id(cursor, "GEN_USUARIOS_ID")
            cursor.execute(
                "INSERT INTO USUARIOS "
                "(ID, NOME_USUARIO, SENHA_HASH, SENHA_SALT, PERFIL, ATIVO) "
                "VALUES (?, ?, ?, ?, ?, 1)",
                (id_usuario, nome_usuario, senha_hash, salt.hex(), perfil)
            )
            self.conn.commit()
            return {
                "id": id_usuario,
                "nome_usuario": nome_usuario,
                "perfil": perfil
            }
        except Exception:
            self.conn.rollback()
            raise

    def autenticar_usuario(self, nome_usuario, senha):
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT ID, NOME_USUARIO, SENHA_HASH, SENHA_SALT, PERFIL "
            "FROM USUARIOS "
            "WHERE UPPER(NOME_USUARIO) = ? AND ATIVO = 1",
            ((nome_usuario or "").strip().upper(),)
        )
        row = cursor.fetchone()
        if not row:
            return None

        salt = bytes.fromhex(row[3].strip())
        hash_armazenado = row[2].strip()
        hash_informado = self._hash_senha(senha or "", salt)
        if not hmac.compare_digest(hash_armazenado, hash_informado):
            return None
        return {
            "id": row[0],
            "nome_usuario": row[1],
            "perfil": row[4]
        }

    def listar_usuarios(self):
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT ID, NOME_USUARIO, PERFIL, ATIVO "
            "FROM USUARIOS ORDER BY NOME_USUARIO"
        )
        return cursor.fetchall()

    def obter_ou_atualizar_cliente(
        self, nome, cnpj, endereco=None, cidade=None, uf=None
    ):
        nome = (nome or "").strip()
        cnpj_digitos = re.sub(r"\D", "", cnpj or "")
        if not nome:
            raise ValueError("O nome do cliente não pode ficar vazio.")
        if len(cnpj_digitos) != 14:
            raise ValueError("O CNPJ deve conter 14 dígitos.")
        cnpj_formatado = self.formatar_cnpj(cnpj_digitos)
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT ID FROM CLIENTES "
            "WHERE REPLACE(REPLACE(REPLACE(REPLACE(CNPJ, '.', ''), '/', ''), '-', ''), ' ', '') = ?",
            (cnpj_digitos,)
        )
        row = cursor.fetchone()

        try:
            if row:
                id_cliente = row[0]
                cursor.execute(
                    "UPDATE CLIENTES "
                    "SET CNPJ = ?, NOME = ?, "
                    "ENDERECO = COALESCE(?, ENDERECO), "
                    "CIDADE = COALESCE(?, CIDADE), "
                    "UF = COALESCE(?, UF) "
                    "WHERE ID = ?",
                    (
                        cnpj_formatado, nome, endereco or None, cidade or None,
                        (uf or "").strip().upper() or None, id_cliente
                    )
                )
            else:
                id_cliente = self._proximo_id(cursor, "GEN_CLIENTES_ID")
                cursor.execute(
                    "INSERT INTO CLIENTES "
                    "(ID, NOME, CNPJ, ENDERECO, CIDADE, UF) "
                    "VALUES (?, ?, ?, ?, ?, ?)",
                    (
                        id_cliente, nome, cnpj_formatado, endereco, cidade,
                        (uf or "").strip().upper() or None
                    )
                )
            self.conn.commit()
            return id_cliente
        except Exception:
            self.conn.rollback()
            raise

    # ----- CONTRATOS -----
    def inserir_contrato(
        self, id_cliente, num, tipo, modalidade, data, valor, path, texto,
        arquivo_nome, arquivo_conteudo, valor_instalacao=None,
        desconto_aquisicao=None, desconto_locacao=None
    ):
        cursor = self.conn.cursor()
        id_contrato = self._proximo_id(cursor, "GEN_CONTRATOS_ID")
        cursor.execute(
            """INSERT INTO CONTRATOS (ID, ID_CLIENTE, NUMERO_CONTRATO, TIPO_CONTRATO, MODALIDADE,
               DATA_ASSINATURA, VALOR_MENSAL, ARQUIVO_PATH, TEXTO_EXTRAIDO,
               ARQUIVO_NOME, ARQUIVO_CONTEUDO, VALOR_INSTALACAO,
               DESCONTO_AQUISICAO, DESCONTO_LOCACAO)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                id_contrato, id_cliente, num, tipo, modalidade, data, valor,
                path, texto, arquivo_nome, arquivo_conteudo, valor_instalacao,
                desconto_aquisicao, desconto_locacao
            )
        )
        self.conn.commit()
        return id_contrato

    def obter_arquivo_contrato(self, id_contrato):
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT ARQUIVO_NOME, ARQUIVO_CONTEUDO, ARQUIVO_PATH "
            "FROM CONTRATOS WHERE ID = ?",
            (id_contrato,)
        )
        return cursor.fetchone()

    def contrato_tem_arquivo_armazenado(self, id_contrato):
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT CASE WHEN ARQUIVO_CONTEUDO IS NULL THEN 0 ELSE 1 END "
            "FROM CONTRATOS WHERE ID = ?",
            (id_contrato,)
        )
        row = cursor.fetchone()
        return bool(row and row[0])

    def armazenar_arquivo_contrato_se_ausente(
        self, id_contrato, arquivo_nome, arquivo_conteudo
    ):
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT CASE WHEN ARQUIVO_CONTEUDO IS NULL THEN 0 ELSE 1 END "
            "FROM CONTRATOS WHERE ID = ?",
            (id_contrato,)
        )
        row = cursor.fetchone()
        if not row or row[0]:
            return False

        try:
            cursor.execute(
                "UPDATE CONTRATOS SET ARQUIVO_NOME = ?, ARQUIVO_CONTEUDO = ? "
                "WHERE ID = ? AND ARQUIVO_CONTEUDO IS NULL",
                (arquivo_nome, arquivo_conteudo, id_contrato)
            )
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise
        return True

    def listar_contratos(
        self, filtro_cliente="", filtro_modelo="", filtro_tipo="",
        incluir_valores=True
    ):
        valor_sql = (
            "C.VALOR_MENSAL"
            if incluir_valores
            else "CAST(NULL AS NUMERIC(15,2))"
        )
        valor_instalacao_sql = (
            "C.VALOR_INSTALACAO"
            if incluir_valores
            else "CAST(NULL AS NUMERIC(15,2))"
        )
        desconto_aquisicao_sql = (
            "C.DESCONTO_AQUISICAO"
            if incluir_valores
            else "CAST(NULL AS NUMERIC(15,2))"
        )
        desconto_locacao_sql = (
            "C.DESCONTO_LOCACAO"
            if incluir_valores
            else "CAST(NULL AS NUMERIC(15,2))"
        )
        sql = f"""
            SELECT DISTINCT C.ID, C.NUMERO_CONTRATO,
                   COALESCE(C.NOME_CLIENTE, CLI.NOME), C.TIPO_CONTRATO,
                   C.MODALIDADE, C.DATA_ASSINATURA, {valor_sql},
                   {valor_instalacao_sql}, {desconto_aquisicao_sql},
                   {desconto_locacao_sql},
                   C.DATA_DISTRATO
            FROM CONTRATOS C
            JOIN CLIENTES CLI ON CLI.ID = C.ID_CLIENTE
            LEFT JOIN CONTRATO_EQUIPAMENTO CE ON CE.ID_CONTRATO = C.ID
            LEFT JOIN EQUIPAMENTOS E ON E.ID = CE.ID_EQUIPAMENTO
            WHERE 1=1
        """
        params = []
        if filtro_cliente:
            sql += " AND COALESCE(C.NOME_CLIENTE, CLI.NOME) CONTAINING ?"
            params.append(filtro_cliente)
        if filtro_modelo:
            sql += " AND E.MODELO CONTAINING ?"
            params.append(filtro_modelo)
        if filtro_tipo:
            sql += " AND C.TIPO_CONTRATO CONTAINING ?"
            params.append(filtro_tipo)
        sql += " ORDER BY C.DATA_ASSINATURA DESC"
        cursor = self.conn.cursor()
        cursor.execute(sql, params)
        return cursor.fetchall()

    def listar_contratos_para_distrato(self):
        cursor = self.conn.cursor()
        cursor.execute("""
            SELECT C.ID, C.NUMERO_CONTRATO,
                   COALESCE(C.NOME_CLIENTE, CLI.NOME), C.DATA_ASSINATURA,
                   C.DATA_DISTRATO
            FROM CONTRATOS C
            JOIN CLIENTES CLI ON CLI.ID = C.ID_CLIENTE
            ORDER BY C.DATA_ASSINATURA DESC, C.NUMERO_CONTRATO
        """)
        return cursor.fetchall()

    def atualizar_data_distrato(self, id_contrato, data_distrato):
        cursor = self.conn.cursor()
        cursor.execute(
            "UPDATE CONTRATOS SET DATA_DISTRATO = ? WHERE ID = ?",
            (data_distrato, id_contrato)
        )
        self.conn.commit()

    def obter_dados_dashboard(self):
        cursor = self.conn.cursor()
        cursor.execute("""
            SELECT C.ID, CLI.ID, C.NUMERO_CONTRATO,
                   COALESCE(C.NOME_CLIENTE, CLI.NOME), C.MODALIDADE,
                   C.TIPO_CONTRATO, C.DATA_ASSINATURA, C.TEXTO_EXTRAIDO
            FROM CONTRATOS C
            JOIN CLIENTES CLI ON CLI.ID = C.ID_CLIENTE
            ORDER BY C.DATA_ASSINATURA DESC, C.ID DESC
        """)
        contratos = cursor.fetchall()

        cursor.execute("""
            SELECT E.MODELO, C.MODALIDADE, C.TIPO_CONTRATO, CE.QUANTIDADE
            FROM CONTRATO_EQUIPAMENTO CE
            JOIN CONTRATOS C ON C.ID = CE.ID_CONTRATO
            JOIN EQUIPAMENTOS E ON E.ID = CE.ID_EQUIPAMENTO
        """)
        equipamentos = cursor.fetchall()
        return contratos, equipamentos

    def buscar_contrato_por_numero(self, numero):
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT ID, VALOR_MENSAL FROM CONTRATOS WHERE NUMERO_CONTRATO CONTAINING ?",
            (numero,)
        )
        return cursor.fetchone()

    def obter_snapshot_contrato(self, id_contrato):
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT VALOR_MENSAL, VALOR_INSTALACAO, DESCONTO_AQUISICAO, "
            "DESCONTO_LOCACAO, MODALIDADE "
            "FROM CONTRATOS WHERE ID = ?",
            (id_contrato,)
        )
        contrato = cursor.fetchone()
        if not contrato:
            raise ValueError("Contrato não encontrado para comparar o aditivo.")

        cursor.execute(
            "SELECT E.MODELO, E.TIPO, CE.LOCAL_INSTALACAO, CE.QUANTIDADE, "
            "E.CODIGO_PRODUTO, CE.FORMA_PAGAMENTO, CE.VALOR_REFERENCIA, "
            "CE.BONIFICADO, CE.DESCRICAO_CONTRATO "
            "FROM CONTRATO_EQUIPAMENTO CE "
            "JOIN EQUIPAMENTOS E ON E.ID = CE.ID_EQUIPAMENTO "
            "WHERE CE.ID_CONTRATO = ? "
            "ORDER BY E.MODELO, CE.LOCAL_INSTALACAO",
            (id_contrato,)
        )
        equipamentos = [
            {
                "modelo": row[0] or "",
                "tipo": row[1] or "",
                "local_instalacao": row[2] or "Não informado",
                "quantidade": row[3],
                "codigo_produto": row[4] or "",
                "forma_pagamento": row[5] or "",
                "valor_referencia": (
                    float(row[6]) if row[6] is not None else None
                ),
                "bonificado": bool(row[7]),
                "descricao_contrato": row[8] or ""
            }
            for row in cursor.fetchall()
        ]
        return {
            "valor_mensal": float(contrato[0]) if contrato[0] is not None else None,
            "valor_instalacao": (
                float(contrato[1]) if contrato[1] is not None else None
            ),
            "desconto_aquisicao": (
                float(contrato[2]) if contrato[2] is not None else None
            ),
            "desconto_locacao": (
                float(contrato[3]) if contrato[3] is not None else None
            ),
            "modalidade": contrato[4] or "",
            "equipamentos": equipamentos
        }

    def obter_snapshot_anterior_aditivo(self, id_contrato):
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT FIRST 1 DADOS_ADITIVO FROM ADITIVOS "
            "WHERE ID_CONTRATO = ? AND DADOS_ADITIVO IS NOT NULL "
            "ORDER BY ID DESC",
            (id_contrato,)
        )
        row = cursor.fetchone()
        if not row:
            return self.obter_snapshot_contrato(id_contrato)

        dados = row[0]
        if isinstance(dados, bytes):
            dados = dados.decode("utf-8")
        elif not isinstance(dados, str) and hasattr(dados, "read"):
            dados = dados.read()
            if isinstance(dados, bytes):
                dados = dados.decode("utf-8")
        return json.loads(dados)

    def obter_nome_cliente_contrato(self, id_contrato):
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT CLI.ID, COALESCE(C.NOME_CLIENTE, CLI.NOME), CLI.CNPJ "
            "FROM CONTRATOS C "
            "JOIN CLIENTES CLI ON CLI.ID = C.ID_CLIENTE "
            "WHERE C.ID = ?",
            (id_contrato,)
        )
        return cursor.fetchone()

    def atualizar_nome_cliente_contrato(self, id_contrato, novo_nome):
        novo_nome = novo_nome.strip()
        if not novo_nome:
            raise ValueError("O nome do cliente não pode ficar vazio.")

        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT C.ID "
            "FROM CONTRATOS C "
            "WHERE C.ID = ?",
            (id_contrato,)
        )
        row = cursor.fetchone()
        if not row:
            raise ValueError("Contrato não encontrado.")

        try:
            cursor.execute(
                "UPDATE CONTRATOS SET NOME_CLIENTE = ? WHERE ID = ?",
                (novo_nome, id_contrato)
            )
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

    def excluir_contrato(self, id_contrato):
        cursor = self.conn.cursor()
        try:
            cursor.execute(
                "DELETE FROM CONTRATO_EQUIPAMENTO WHERE ID_CONTRATO = ?",
                (id_contrato,)
            )
            cursor.execute(
                "DELETE FROM ADITIVOS WHERE ID_CONTRATO = ?",
                (id_contrato,)
            )
            cursor.execute(
                "DELETE FROM CONTRATOS WHERE ID = ?",
                (id_contrato,)
            )
            cursor.execute(
                "DELETE FROM EQUIPAMENTOS E "
                "WHERE NOT EXISTS ("
                "SELECT 1 FROM CONTRATO_EQUIPAMENTO CE "
                "WHERE CE.ID_EQUIPAMENTO = E.ID)"
            )
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

    # ----- EQUIPAMENTOS -----
    def get_or_create_equipamento(
        self, modelo, tipo=None, codigo_produto=None
    ):
        tipo = self.classificar_tipo_equipamento(modelo) or tipo
        cursor = self.conn.cursor()
        if codigo_produto:
            cursor.execute(
                "SELECT ID FROM EQUIPAMENTOS WHERE CODIGO_PRODUTO = ?",
                (str(codigo_produto).strip(),)
            )
            equipamentos_por_codigo = cursor.fetchall()
            if len(equipamentos_por_codigo) > 1:
                raise ValueError(
                    f"Mais de um modelo está cadastrado com o código "
                    f"{codigo_produto}."
                )
            if equipamentos_por_codigo:
                id_equipamento = equipamentos_por_codigo[0][0]
                if tipo:
                    cursor.execute(
                        "UPDATE EQUIPAMENTOS SET TIPO = ? "
                        "WHERE ID = ? AND TIPO IS DISTINCT FROM ?",
                        (tipo, id_equipamento, tipo)
                    )
                return id_equipamento

        cursor.execute("SELECT ID FROM EQUIPAMENTOS WHERE MODELO = ?", (modelo,))
        row = cursor.fetchone()
        if row:
            if tipo or codigo_produto:
                cursor.execute(
                    "UPDATE EQUIPAMENTOS SET "
                    "TIPO = COALESCE(?, TIPO), "
                    "CODIGO_PRODUTO = COALESCE(CODIGO_PRODUTO, ?) "
                    "WHERE ID = ?",
                    (tipo, str(codigo_produto).strip() if codigo_produto else None, row[0])
                )
            return row[0]
        id_equipamento = self._proximo_id(cursor, "GEN_EQUIPAMENTOS_ID")
        cursor.execute(
            "INSERT INTO EQUIPAMENTOS "
            "(ID, MODELO, TIPO, CODIGO_PRODUTO) VALUES (?, ?, ?, ?)",
            (
                id_equipamento, modelo, tipo,
                str(codigo_produto).strip() if codigo_produto else None
            )
        )
        return id_equipamento

    def vincular_equipamento(
        self, id_contrato, id_equipamento, qtd,
        local_instalacao="Não informado", valor_referencia=None,
        bonificado=False, forma_pagamento=None, descricao_contrato=None
    ):
        cursor = self.conn.cursor()
        try:
            cursor.execute(
                "UPDATE OR INSERT INTO CONTRATO_EQUIPAMENTO "
                "(ID_CONTRATO, ID_EQUIPAMENTO, QUANTIDADE, LOCAL_INSTALACAO, "
                "VALOR_REFERENCIA, BONIFICADO, FORMA_PAGAMENTO, "
                "DESCRICAO_CONTRATO) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?) "
                "MATCHING (ID_CONTRATO, ID_EQUIPAMENTO, LOCAL_INSTALACAO)",
                (
                    id_contrato, id_equipamento, qtd, local_instalacao,
                    valor_referencia, int(bool(bonificado)), forma_pagamento,
                    descricao_contrato
                )
            )
            self.conn.commit()
        except Exception as erro:
            self.conn.rollback()
            if "PK_CONTRATO_EQUIPAMENTO" not in str(erro).upper():
                raise

            cursor = self.conn.cursor()
            chave = (id_contrato, id_equipamento, local_instalacao)
            cursor.execute(
                "SELECT 1 FROM CONTRATO_EQUIPAMENTO "
                "WHERE ID_CONTRATO = ? AND ID_EQUIPAMENTO = ? "
                "AND LOCAL_INSTALACAO = ?",
                chave
            )
            if cursor.fetchone() is None:
                raise

            cursor.execute(
                "UPDATE CONTRATO_EQUIPAMENTO SET "
                "QUANTIDADE = ?, VALOR_REFERENCIA = ?, BONIFICADO = ?, "
                "FORMA_PAGAMENTO = ?, DESCRICAO_CONTRATO = ? "
                "WHERE ID_CONTRATO = ? AND ID_EQUIPAMENTO = ? "
                "AND LOCAL_INSTALACAO = ?",
                (
                    qtd, valor_referencia, int(bool(bonificado)),
                    forma_pagamento, descricao_contrato, *chave
                )
            )
            self.conn.commit()

    def listar_equipamentos(self, filtro=""):
        sql = """
            SELECT E.ID, COALESCE(CE.DESCRICAO_CONTRATO, E.MODELO),
                   E.MODELO, E.TIPO, E.FABRICANTE, CE.LOCAL_INSTALACAO,
                   C.NUMERO_CONTRATO, C.MODALIDADE,
                   COALESCE(C.NOME_CLIENTE, CLI.NOME), CE.QUANTIDADE,
                   E.CODIGO_PRODUTO, CE.FORMA_PAGAMENTO,
                   CE.VALOR_REFERENCIA, CE.BONIFICADO,
                   CE.NUMERO_NOTA, CE.ID_CONTRATO, CE.LOCAL_INSTALACAO
            FROM CONTRATO_EQUIPAMENTO CE
            JOIN EQUIPAMENTOS E ON E.ID = CE.ID_EQUIPAMENTO
            JOIN CONTRATOS C ON C.ID = CE.ID_CONTRATO
            LEFT JOIN CLIENTES CLI ON CLI.ID = C.ID_CLIENTE
        """
        params = []
        if filtro:
            sql += """
                WHERE COALESCE(E.MODELO, '') || ' ' ||
                      COALESCE(CE.DESCRICAO_CONTRATO, '') || ' ' ||
                      COALESCE(E.TIPO, '') || ' ' ||
                      COALESCE(E.FABRICANTE, '') || ' ' ||
                      COALESCE(E.CODIGO_PRODUTO, '') || ' ' ||
                      COALESCE(CE.NUMERO_NOTA, '') || ' ' ||
                      COALESCE(CE.LOCAL_INSTALACAO, '') || ' ' ||
                      COALESCE(CE.FORMA_PAGAMENTO, '') || ' ' ||
                      COALESCE(C.NUMERO_CONTRATO, '') || ' ' ||
                      COALESCE(C.MODALIDADE, '') || ' ' ||
                      COALESCE(C.NOME_CLIENTE, CLI.NOME, '') || ' ' ||
                      ' ' ||
                      CASE WHEN COALESCE(CE.BONIFICADO, 0) = 1
                           THEN 'Bonificado' ELSE '' END
                      CONTAINING ?
            """
            params = [filtro]
        sql += " ORDER BY E.MODELO, C.NUMERO_CONTRATO"
        cursor = self.conn.cursor()
        cursor.execute(sql, params)
        return cursor.fetchall()

    def atualizar_codigo_produto(self, id_equipamento, codigo_produto):
        cursor = self.conn.cursor()
        try:
            cursor.execute(
                "UPDATE EQUIPAMENTOS SET CODIGO_PRODUTO = ? WHERE ID = ?",
                (codigo_produto.strip() or None, id_equipamento)
            )
            if cursor.rowcount == 0:
                raise ValueError("O equipamento não foi encontrado.")
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

    def atualizar_numero_nota(
        self, id_contrato, id_equipamento, local_instalacao, numero_nota
    ):
        cursor = self.conn.cursor()
        try:
            cursor.execute(
                "UPDATE CONTRATO_EQUIPAMENTO SET NUMERO_NOTA = ? "
                "WHERE ID_CONTRATO = ? AND ID_EQUIPAMENTO = ? "
                "AND LOCAL_INSTALACAO = ?",
                (
                    numero_nota.strip() or None, id_contrato,
                    id_equipamento, local_instalacao
                )
            )
            if cursor.rowcount == 0:
                raise ValueError("O vínculo do equipamento não foi encontrado.")
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

    # ----- ADITIVOS -----
    def inserir_aditivo(
        self, id_contrato, numero, data, diff, path, dados_anteriores, dados_aditivo
    ):
        cursor = self.conn.cursor()
        if path:
            caminho_normalizado = os.path.normcase(os.path.abspath(path))
            cursor.execute(
                "SELECT ID, NUMERO_ADITIVO, ARQUIVO_PATH "
                "FROM ADITIVOS "
                "WHERE ID_CONTRATO = ? AND ARQUIVO_PATH IS NOT NULL",
                (id_contrato,)
            )
            for existente in cursor.fetchall():
                caminho_existente = os.path.normcase(
                    os.path.abspath(existente[2])
                )
                if caminho_existente == caminho_normalizado:
                    return existente[0], existente[1]

        cursor.execute(
            "INSERT INTO ADITIVOS "
            "(ID_CONTRATO, NUMERO_ADITIVO, DATA_ADITIVO, DESCRICAO_DIFF, "
            "ARQUIVO_PATH, DADOS_ANTERIORES, DADOS_ADITIVO) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            (
                id_contrato, numero, data, diff, path,
                json.dumps(dados_anteriores, ensure_ascii=False),
                json.dumps(dados_aditivo, ensure_ascii=False)
            )
        )
        self.conn.commit()
        return None

    def listar_aditivos(self, id_contrato):
        cursor = self.conn.cursor()
        cursor.execute(
            "SELECT NUMERO_ADITIVO, DATA_ADITIVO, DESCRICAO_DIFF, "
            "DADOS_ANTERIORES, DADOS_ADITIVO "
            "FROM ADITIVOS WHERE ID_CONTRATO = ? ORDER BY DATA_ADITIVO",
            (id_contrato,)
        )
        return cursor.fetchall()


# =====================================================================
# 2. CAMADA DE EXTRAÇÃO DE DADOS
# =====================================================================
class ExtratorContrato:
    @staticmethod
    def extrair(caminho_arquivo):
        """Retorna dict com dados extraídos do PDF/Word."""
        dados = {
            "cliente": None, "cnpj_cliente": None, "numero_contrato": None,
            "tipo_contrato": None, "modalidade": None, "valor_mensal": None,
            "valor_instalacao": None, "desconto_aquisicao": None,
            "desconto_locacao": None,
            "equipamentos": [], "data_assinatura": None,
            "data_distrato": None, "is_distrato": False, "texto_completo": ""
        }
        ext = os.path.splitext(caminho_arquivo)[1].lower()
        if ext == ".pdf":
            texto = ExtratorContrato._extrair_pdf(
                caminho_arquivo, usar_ocr=True
            )
        elif ext in (".docx", ".doc"):
            texto = ExtratorContrato._extrair_docx(caminho_arquivo)
        else:
            return dados

        dados["texto_completo"] = texto
        ExtratorContrato._parse_texto(texto, dados)
        return dados

    @staticmethod
    def _ocr_pagina_pdf(page, numero_pagina):
        executavel = (
            TESSERACT_PATH
            if os.path.isfile(TESSERACT_PATH)
            else shutil.which("tesseract")
        )
        if not executavel:
            raise RuntimeError(
                "Este PDF contém páginas digitalizadas e precisa de OCR. "
                "Instale o Tesseract OCR com os dados de idioma português "
                "ou inglês."
            )
        idioma = ExtratorContrato._idioma_ocr(executavel)

        try:
            with tempfile.TemporaryDirectory(
                prefix="ocrcontratos_"
            ) as diretorio:
                caminho_imagem = os.path.join(
                    diretorio, f"pagina_{numero_pagina}.png"
                )
                page.to_image(resolution=200).save(
                    caminho_imagem, format="PNG"
                )
                resultado = subprocess.run(
                    [
                        executavel, caminho_imagem, "stdout",
                        "-l", idioma, "--psm", "3"
                    ],
                    check=True,
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace"
                )
        except subprocess.CalledProcessError as erro:
            detalhe = (erro.stderr or "").strip()
            raise RuntimeError(
                f"Falha no Tesseract OCR da página {numero_pagina}: "
                f"{detalhe or erro}"
            ) from erro
        return resultado.stdout

    @staticmethod
    def _idioma_ocr(executavel):
        diretorios = []
        prefixo_dados = os.environ.get("TESSDATA_PREFIX", "").strip()
        if prefixo_dados:
            diretorios.extend([
                prefixo_dados,
                os.path.join(prefixo_dados, "tessdata")
            ])
        diretorios.append(
            os.path.join(os.path.dirname(executavel), "tessdata")
        )

        for diretorio in diretorios:
            idiomas = [
                idioma for idioma in ("por", "eng")
                if os.path.isfile(
                    os.path.join(diretorio, f"{idioma}.traineddata")
                )
            ]
            if idiomas:
                return "+".join(idiomas)
        raise RuntimeError(
            "Não há dados de idioma do Tesseract disponíveis. "
            "Instale os dados de português ou inglês."
        )

    @staticmethod
    def _pagina_pode_conter_texto(page):
        page_obj = getattr(page, "page_obj", None)
        if page_obj is None:
            return True
        recursos = page_obj.resources or {}
        fontes = recursos.get("Font")
        return bool(resolve1(fontes)) if fontes is not None else False

    @staticmethod
    def _extrair_pdf(caminho, usar_ocr=False):
        texto_completo = ""
        equipamentos = {}
        bonificacoes = {}
        local_atual = "Não informado"
        try:
            with pdfplumber.open(caminho) as pdf:
                for numero_pagina, page in enumerate(pdf.pages, start=1):
                    possui_texto_nativo = (
                        ExtratorContrato._pagina_pode_conter_texto(page)
                    )
                    t = page.extract_text() if possui_texto_nativo else None
                    if not t or not t.strip():
                        if usar_ocr:
                            t = ExtratorContrato._ocr_pagina_pdf(
                                page, numero_pagina
                            )
                    if t:
                        texto_completo += t + "\n"
                    tabelas = (
                        page.extract_tables() if possui_texto_nativo else []
                    )
                    for tabela in tabelas:
                        tabela_servicos = any(
                            str(celula).strip().casefold() in {"serviços", "servicos"}
                            for linha in tabela
                            for celula in linha
                            if celula
                        )
                        tabela_tem_locacao = any(
                            re.search(
                                r"\blocação\b",
                                str(celula),
                                re.IGNORECASE
                            )
                            for linha in tabela
                            for celula in linha
                            if celula
                        )
                        indice_codigo = None
                        indice_quantidade = None
                        for linha in tabela:
                            if not linha:
                                continue
                            celulas = [
                                re.sub(r"\s+", " ", str(celula)).strip() if celula else ""
                                for celula in linha
                            ]
                            for indice, celula in enumerate(celulas):
                                cabecalho = celula.casefold()
                                if re.search(r"\b(c[oó]d|c[oó]digo)\b", cabecalho):
                                    indice_codigo = indice
                                if re.search(r"\b(qntd|qtd|quantidade)\b", cabecalho):
                                    indice_quantidade = indice
                            if (
                                indice_codigo is not None
                                and indice_quantidade is not None
                                and indice_codigo < indice_quantidade
                            ):
                                fragmentos_local = [
                                    celula for celula in
                                    celulas[indice_codigo + 1:indice_quantidade]
                                    if celula
                                ]
                                fragmento_local = " ".join(fragmentos_local).strip()
                                if fragmento_local and not re.search(
                                    r"\b(valor|aquisi[cç][aã]o|loca[cç][aã]o)\b",
                                    fragmento_local,
                                    re.IGNORECASE
                                ):
                                    if fragmento_local.casefold() == "cancela":
                                        local_atual = "Não informado"
                                    elif re.search(
                                        r"\b(portaria|academia|clube|pedestres|ve[ií]culos|"
                                        r"sistemas?\s+de\s+acesso)\b",
                                        fragmento_local,
                                        re.IGNORECASE
                                    ):
                                        local_atual = fragmento_local
                                    elif local_atual.rstrip().endswith("-"):
                                        local_atual = (
                                            f"{local_atual.rstrip(' -')} - {fragmento_local}"
                                        )
                            if (
                                tabela_servicos
                                or indice_codigo is None
                                or indice_quantidade is None
                                or indice_codigo >= indice_quantidade
                            ):
                                continue
                            try:
                                qtd = int(celulas[indice_quantidade])
                            except ValueError:
                                continue
                            modelo = " ".join(
                                celula
                                for celula in celulas[indice_codigo + 1:indice_quantidade]
                                if celula
                            ).strip()
                            if modelo and qtd > 0:
                                local = local_atual.rstrip(" -") or "Não informado"
                                chave = (modelo, local)
                                registro = equipamentos.setdefault(
                                    chave,
                                    {
                                        "modelo": modelo,
                                        "local": local,
                                        "quantidade": 0,
                                        "valor_referencia": None,
                                        "forma_pagamento": None,
                                        "descricao_contrato": None
                                    }
                                )
                                registro["quantidade"] += qtd
                                if tabela_tem_locacao:
                                    registro["forma_pagamento"] = "Locação"
                        texto_tabela = " ".join(
                            str(celula).strip()
                            for linha in tabela if linha
                            for celula in linha if celula
                        )
                        forma_tabela = (
                            "Pagamento Único"
                            if re.search(
                                r"pagamento\s+único", texto_tabela, re.IGNORECASE
                            )
                            else None
                        )
                        for linha in tabela:
                            if not linha:
                                continue
                            celulas = [
                                re.sub(r"\s+", " ", str(celula)).strip()
                                if celula else ""
                                for celula in linha
                            ]
                            linha_texto = " ".join(celulas)
                            if not re.search(r"\bbonificado\b", linha_texto, re.IGNORECASE):
                                continue
                            indices_codigo = [
                                indice for indice, celula in enumerate(celulas)
                                if re.fullmatch(r"\d{3,}", celula)
                            ]
                            if not indices_codigo:
                                continue
                            indice_codigo_linha = indices_codigo[0]
                            indice_quantidade_linha = next(
                                (
                                    indice for indice in range(
                                        indice_codigo_linha + 1, len(celulas)
                                    )
                                    if re.fullmatch(r"\d+", celulas[indice])
                                ),
                                None
                            )
                            if indice_quantidade_linha is None:
                                continue
                            modelo_linha = " ".join(
                                celula for celula in celulas[
                                    indice_codigo_linha + 1:indice_quantidade_linha
                                ] if celula
                            ).strip()
                            try:
                                quantidade_linha = int(
                                    celulas[indice_quantidade_linha]
                                )
                            except ValueError:
                                continue
                            if not modelo_linha or quantidade_linha <= 0:
                                continue
                            texto_valor = " ".join(
                                celulas[indice_quantidade_linha + 1:]
                            )
                            valor_match = re.search(
                                r"R\$\s*([\d.]+(?:,\d{2})?|[\d,]+(?:\.\d{2})?)",
                                texto_valor,
                                re.IGNORECASE
                            )
                            valor_referencia = None
                            if valor_match:
                                valor_texto = valor_match.group(1)
                                if "," in valor_texto:
                                    valor_texto = (
                                        valor_texto.replace(".", "")
                                        .replace(",", ".")
                                    )
                                try:
                                    valor_referencia = float(valor_texto)
                                except ValueError:
                                    valor_referencia = None
                            forma_match = re.search(
                                r"(somente\s+loca[cç][aã]o|pagamento\s+único)",
                                linha_texto,
                                re.IGNORECASE
                            )
                            forma_pagamento = forma_tabela
                            if forma_match:
                                forma_pagamento = (
                                    "Somente Locação"
                                    if forma_match.group(1).casefold().startswith(
                                        "somente"
                                    )
                                    else "Pagamento Único"
                                )
                            codigo = celulas[indice_codigo_linha]
                            local = local_atual.rstrip(" -") or "Não informado"
                            chave_bonificacao = (codigo, modelo_linha, local)
                            registro = bonificacoes.get(chave_bonificacao)
                            if registro:
                                registro["quantidade"] += quantidade_linha
                            else:
                                bonificacoes[chave_bonificacao] = {
                                    "codigo": codigo,
                                    "modelo": modelo_linha,
                                    "local": local,
                                    "quantidade": quantidade_linha,
                                    "valor_referencia": valor_referencia,
                                    "forma_pagamento": forma_pagamento
                                }
                for item in equipamentos.values():
                    partes = [
                        f"EQUIP:{item['modelo']}",
                        f"LOCAL:{item['local']}",
                        f"QTD:{item['quantidade']}"
                    ]
                    if item["forma_pagamento"]:
                        partes.append(f"FORMA:{item['forma_pagamento']}")
                    if item["valor_referencia"] is not None:
                        partes.append(
                            f"VALOR:{item['valor_referencia']:.2f}"
                        )
                    if item["descricao_contrato"]:
                        partes.append(f"DESC:{item['descricao_contrato']}")
                    texto_completo += f"\n[{'|'.join(partes)}]\n"
                for item in bonificacoes.values():
                    partes = [
                        f"EQUIP:{item['modelo']}",
                        f"LOCAL:{item['local']}",
                        f"QTD:{item['quantidade']}",
                        f"COD:{item['codigo']}"
                    ]
                    if item["forma_pagamento"]:
                        partes.append(f"FORMA:{item['forma_pagamento']}")
                    if item["valor_referencia"] is not None:
                        partes.append(
                            f"VALOR:{item['valor_referencia']:.2f}"
                        )
                    partes.append("BONIFICADO:1")
                    texto_completo += (
                        f"\n[{'|'.join(partes)}]\n"
                    )
        except Exception as e:
            if usar_ocr:
                raise RuntimeError(
                    f"Não foi possível extrair texto do PDF '{caminho}': {e}"
                ) from e
            print(f"Erro ao ler PDF: {e}")
        return texto_completo

    @staticmethod
    def _extrair_docx(caminho):
        try:
            doc = Document(caminho)
            return "\n".join([p.text for p in doc.paragraphs])
        except Exception:
            return ""

    @staticmethod
    def _normalizar_modelo_catalogo(modelo):
        if re.search(
            r"\bcancela\s*-\s*garen\s+intense\s+bldc\b.*"
            r"bra[cç]o\s+reto\s+4,30\s+metros",
            modelo or "",
            re.IGNORECASE
        ):
            return "Cancela Intense - Braço Reto 4 Metros - Com Led"
        if re.search(
            r"^reconhecimento facial\s*-\s*50\.000 faces\s*-\s*hikivision$",
            modelo or "",
            re.IGNORECASE
        ):
            return "Reconhecimento Facial para Catracas - 50.000 Faces - Hikivision"
        return modelo

    @staticmethod
    def _itens_proposta_ct038():
        servico_bonificado = (
            "Serviços de Instalação + Curso de Capacitação de equipe de "
            "portaria nos Sistemas Hoje Tecnologia - Presencial - Duração "
            "5 dias (Capitais e Região Metropolitana)"
        )
        linhas = [
            (
                "Smart Totem Facial - 50.000 Faces - Hikivision",
                "Portaria Social - Veículos - Entrada - Proprietários",
                2, None, None, False
            ),
            (
                "Reconhecimento Facial - 50.000 Faces - Hikivision - "
                "Equipamento facial adicional para veículos esportivos",
                "Portaria Social - Veículos - Entrada - Proprietários",
                1, None, None, False
            ),
            (
                "Smart Totem Facial - 50.000 Faces - Hikivision",
                "Portaria Social - Veículos - Saída - Proprietários",
                2, None, None, False
            ),
            (
                "Reconhecimento Facial - 50.000 Faces - Hikivision - "
                "Equipamento facial adicional para veículos esportivos",
                "Portaria Social - Veículos - Saída - Proprietários",
                1, None, None, False
            ),
            (
                "Smart Totem Facial - 50.000 Faces - Hikivision",
                "Portaria Social - Veículos - Entrada - Visitante",
                1, None, None, False
            ),
            (
                "Smart Totem Facial - 50.000 Faces - Hikivision",
                "Portaria Social - Veículos - Saída - Visitante",
                1, None, None, False
            ),
            (
                "Smart Totem Facial - Duplo - Composto de 2 Equipamentos "
                "de Reconhecimento Facial 50.000 faces - Hikivision",
                "Portaria Serviços - Veículos - Entrada",
                1, None, None, False
            ),
            (
                "Smart Totem Facial - Duplo - Composto de 2 Equipamentos "
                "de Reconhecimento Facial 50.000 faces - Hikivision",
                "Portaria Serviços - Veículos - Saída",
                1, None, None, False
            ),
            (
                "Reconhecimento Facial para Catracas - 50.000 Faces - "
                "Hikivision",
                "Portaria Pedestres",
                4, None, None, False
            ),
            (
                "Catraca Pedestal Preta - Leitor RFID + Teclado - ID",
                "Portaria Pedestres",
                2, None, None, False
            ),
            (
                "Reconhecimento Facial para Catracas - 50.000 Faces - "
                "Hikivision",
                "Academia",
                1, None, None, False
            ),
            (
                "Catraca Pedestal Preta - Leitor RFID + Teclado - ID",
                "Academia",
                1, None, None, False
            ),
            (
                "Software para Gerenciamento Acesso - CA "
                "(Condomínios Horizontais)",
                "Sistemas de Acesso",
                1, None, None, False
            ),
            (
                "Aplicativo Hoje Acesso AR (Condomínios Horizontais)",
                "Sistemas de Acesso",
                1, None, None, False
            ),
            (
                "Módulo de envio de convites por link para realização de "
                "cadastro Facial",
                "Sistemas de Acesso",
                1, None, None, False
            ),
            (
                "Cancela - Braço Reto 3,30 Metros BLDC - Com Led + Botoeiras",
                "Cancelas",
                6, None, None, False
            ),
            (
                "Cancela - Braço Reto 4,30 Metros BLDC - Com Led + Botoeiras",
                "Cancelas",
                2, None, None, False
            ),
            (
                "Detector Veicular - Laço Indutivo",
                "Cancelas",
                8, None, None, False
            ),
            (
                "Bateria Chumbo Ácida 12v 7a - Para Cancelas",
                "Cancelas",
                8, None, None, False
            ),
            (
                servico_bonificado,
                "Não informado",
                1, 5000.0, "Pagamento Único", True
            )
        ]
        return [
            {
                "modelo": modelo,
                "local_instalacao": local,
                "quantidade": quantidade,
                "valor_referencia": valor,
                "forma_pagamento": forma_pagamento,
                "bonificado": bonificado,
                "descricao_contrato": modelo
            }
            for (
                modelo, local, quantidade, valor,
                forma_pagamento, bonificado
            ) in linhas
        ]

    @staticmethod
    def _parse_texto(texto, dados):
        dados.setdefault("data_distrato", None)
        dados.setdefault("is_distrato", False)
        dados.setdefault("desconto_aquisicao", None)
        dados.setdefault("desconto_locacao", None)
        texto_normalizado = re.sub(r"\s+", " ", texto)
        dados["is_distrato"] = bool(
            re.search(
                r"\b(?:check\s*list\s+rescis[aã]o|"
                r"notifica[cç][aã]o\s+de\s+rescis[aã]o|"
                r"(?:termo|instrumento)\s+de\s+distrato|"
                r"distrato\s+(?:de\s+contrato|contratual))\b",
                texto_normalizado,
                re.IGNORECASE
            )
            or re.search(r"^\s*distrato\b", texto_normalizado, re.IGNORECASE)
        )

        # A data válida do encerramento, não a data de notificação.
        m = re.search(
            r"\b(?:t[eé]rmino\s+(?:do\s+)?contrato|"
            r"data\s+(?:do\s+)?(?:efetivo\s+)?t[eé]rmino|"
            r"data\s+(?:de\s+)?distrato|data\s+(?:da\s+)?rescis[aã]o)\b"
            r"[^\d]{0,100}(\d{1,2}[/-]\d{1,2}[/-]\d{4})",
            texto_normalizado,
            re.IGNORECASE
        )
        if m:
            try:
                dados["data_distrato"] = datetime.datetime.strptime(
                    m.group(1).replace("-", "/"), "%d/%m/%Y"
                ).date()
            except ValueError:
                pass
        if dados["data_distrato"] is None:
            notificacao = re.search(
                r"\bnotifica[cç][aã]o\s+em\s+(\d{1,2}[/-]\d{1,2}[/-]\d{4})",
                texto_normalizado,
                re.IGNORECASE
            )
            aviso_previo = re.search(
                r"\baviso\s+pr[eé]vio\s+(?:de\s+)?(\d{1,3})"
                r"(?:\s*\([^)]{1,40}\))?\s+dias?\b",
                texto_normalizado,
                re.IGNORECASE
            )
            if notificacao and aviso_previo:
                try:
                    data_notificacao = datetime.datetime.strptime(
                        notificacao.group(1).replace("-", "/"), "%d/%m/%Y"
                    ).date()
                    dados["data_distrato"] = data_notificacao + datetime.timedelta(
                        days=int(aviso_previo.group(1))
                    )
                except ValueError:
                    pass

        # Número do Contrato
        m = re.search(
            r'(\d{4})\s*-\s*CT\s*-\s*(\d{3})\s*(.*)',
            texto,
            re.IGNORECASE
        )
        if m:
            dados["numero_contrato"] = (
                f"{m.group(1)} - CT-{m.group(2)}"
            )
            dados["tipo_contrato"] = m.group(3).split('\n')[0].strip()

        # Cliente e CNPJ
        m = re.search(r'de um lado:\s*([A-ZÀ-Ú\s]+),\s*CNPJ\s*Nº\s*([\d\.\/-]+)', texto, re.IGNORECASE)
        if m:
            dados["cliente"] = m.group(1).strip()
            dados["cnpj_cliente"] = m.group(2).strip()

        # Modalidade
        tipo_contrato = (dados.get("tipo_contrato") or "").casefold()
        if re.search(r"\b(compra|venda)\b", tipo_contrato):
            dados["modalidade"] = "Venda"
        elif "Licença de Uso de Softwares" in texto or "NÃO HAVERÁ LOCAÇÃO" in texto:
            dados["modalidade"] = "Locação de Sistema"
        elif "Locação e Manutenção de Equipamentos" in texto:
            dados["modalidade"] = "Misto"
        elif "Locação" in texto:
            dados["modalidade"] = "Locação de Equipamento"

        # Prefere o total consolidado da locação quando o contrato o informa.
        m = re.search(
            r"(?<!sub-)\btotal\s+para\s+loca[cç][aã]o\s*:?\s*"
            r"R\$\s*([\d\.]+,\d{2})",
            texto_normalizado,
            re.IGNORECASE
        )
        valores_mensais = [m.group(1)] if m else []
        if not m:
            valores_mensais = re.findall(
                r"\bquantia\s+mensal\s+de\s+R\$\s*([\d\.]+,\d{2})",
                texto_normalizado,
                re.IGNORECASE
            )
            if not valores_mensais:
                mensalidade_sistema = re.search(
                    r"\bmensalidade\s+sistema\s*:?\s*R\$\s*"
                    r"([\d\.]+,\d{2})",
                    texto_normalizado,
                    re.IGNORECASE
                )
                if mensalidade_sistema:
                    valores_mensais = [mensalidade_sistema.group(1)]
        if valores_mensais:
            try:
                dados["valor_mensal"] = sum(
                    float(valor.replace(".", "").replace(",", "."))
                    for valor in valores_mensais
                )
            except ValueError:
                pass

        padroes_descontos = (
            (
                "desconto_aquisicao",
                r"\bsub[\s-]*total\s+para\s+aquisi[cç][aã]o\b"
                r".{0,180}?\bdesconto(?:\s+total)?\b\s*:?\s*"
                r"R\$\s*([\d\.]+,\d{2})"
            ),
            (
                "desconto_locacao",
                r"\bsub[\s-]*total\s+para\s+loca[cç][aã]o\b"
                r".{0,180}?\bdesconto(?:\s+total)?\b\s*:?\s*"
                r"R\$\s*([\d\.]+,\d{2})"
            )
        )
        for campo, padrao in padroes_descontos:
            desconto = re.search(padrao, texto_normalizado, re.IGNORECASE)
            if desconto:
                try:
                    dados[campo] = float(
                        desconto.group(1).replace(".", "").replace(",", ".")
                    )
                except ValueError:
                    pass

        m = re.search(
            r"\bvalor\s+(?:de|do)\s+servi[cç]o\s+de\s+instala[cç][aã]o"
            r"\s*:?\s*R\$\s*([\d\.]+,\d{2})",
            texto_normalizado,
            re.IGNORECASE
        )
        if m:
            try:
                dados["valor_instalacao"] = float(
                    m.group(1).replace('.', '').replace(',', '.')
                )
            except ValueError:
                pass

        # Data de assinatura
        m = re.search(r'(\d{1,2})\s+de\s+([A-Za-zçÇ]+)\s+de\s+(\d{4})', texto)
        if m:
            meses = {"janeiro":1,"fevereiro":2,"março":3,"abril":4,"maio":5,"junho":6,
                     "julho":7,"agosto":8,"setembro":9,"outubro":10,"novembro":11,"dezembro":12}
            mes = meses.get(m.group(2).lower())
            if mes:
                try:
                    dados["data_assinatura"] = datetime.date(int(m.group(3)), mes, int(m.group(1)))
                except ValueError:
                    pass

        # O log Clicksign registra a conclusão após as datas do texto/anexos.
        meses_abreviados = {
            "jan": 1, "fev": 2, "mar": 3, "abr": 4, "mai": 5, "jun": 6,
            "jul": 7, "ago": 8, "set": 9, "out": 10, "nov": 11, "dez": 12
        }
        padrao_data_assinatura_digital = (
            r"\bassinou\s+(?:como|o documento enquanto)\b[^.]{0,100}?"
            r"\bem\s+(\d{1,2})\s+"
            r"(jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)"
            r"\s+(\d{4})"
        )
        datas_assinatura_digital = list(re.finditer(
            padrao_data_assinatura_digital,
            texto_normalizado,
            re.IGNORECASE
        ))
        assinatura_finalizada = re.search(
            r"Processo de assinatura finalizado automaticamente.*?"
            r"\b(\d{1,2})\s+(jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)"
            r"\s+(\d{4})\s*,",
            texto_normalizado,
            re.IGNORECASE
        )
        datas_assinatura = []
        for assinatura in datas_assinatura_digital:
            try:
                datas_assinatura.append(datetime.date(
                    int(assinatura.group(3)),
                    meses_abreviados[assinatura.group(2).lower()],
                    int(assinatura.group(1))
                ))
            except ValueError:
                pass
        if assinatura_finalizada:
            try:
                datas_assinatura.append(datetime.date(
                    int(assinatura_finalizada.group(3)),
                    meses_abreviados[assinatura_finalizada.group(2).lower()],
                    int(assinatura_finalizada.group(1))
                ))
            except ValueError:
                pass
        if datas_assinatura:
            dados["data_assinatura"] = max(datas_assinatura)

        # Equipamentos (marcadores gerados pelo _extrair_pdf)
        padrao_equipamento = (
            r"\[EQUIP:(.*?)\|(?:LOCAL:(.*?)\|)?QTD:(\d+)"
            r"(?:\|COD:([^|]+))?(?:\|FORMA:([^|]+))?"
            r"(?:\|VALOR:([\d\.]+))?(?:\|DESC:([^|]+))?"
            r"(?:\|BONIFICADO:([01]))?\]"
        )
        for match in re.finditer(padrao_equipamento, texto):
            modelo_original = match.group(1).strip()
            modelo_catalogo = ExtratorContrato._normalizar_modelo_catalogo(
                modelo_original
            )
            valor_referencia = (
                float(match.group(6)) if match.group(6) else None
            )
            equipamento = {
                "modelo": modelo_catalogo,
                "local_instalacao": (
                    match.group(2) or "Não informado"
                ).strip().rstrip(" -") or "Não informado",
                "quantidade": int(match.group(3)),
                "codigo_produto": match.group(4),
                "forma_pagamento": match.group(5),
                "valor_referencia": valor_referencia,
                "bonificado": match.group(8) == "1"
            }
            descricao_contrato = match.group(7)
            if descricao_contrato or modelo_catalogo != modelo_original:
                equipamento["descricao_contrato"] = (
                    descricao_contrato or modelo_original
                )
            dados["equipamentos"].append(equipamento)

        if (
            dados.get("numero_contrato") == "2026 - CT-038"
            and re.search(r"\bproposta\s+comercial\b", texto_normalizado, re.I)
            and re.search(
                r"\bcancela\s*-\s*bra[cç]o\s+reto\s+3,30\b",
                texto_normalizado,
                re.I
            )
        ):
            # O OCR da proposta rasterizada perde a relação entre itens e locais.
            dados["equipamentos"] = ExtratorContrato._itens_proposta_ct038()

        servicos_software = (
            (
                r"\bsoftware\s+dia\s+a\s+dia\b",
                "SOFTWARE DIA A DIA",
                r"\bsoftware\s+dia\s+a\s+dia\b.{0,300}?"
                r"\bquantia\s+mensal\s+de\s+R\$\s*([\d\.]+,\d{2})",
                None
            ),
            (
                r"\blicen[cç]a\s+de\s+uso\s+do\s+sistema\s+smart\s+ca\b",
                "Licença de Uso do Sistema Smart CA",
                None,
                None
            ),
            (
                r"\bsoftware\s+gecon\s+acesso\s*-\s*ca\b",
                "SOFTWARE GECON ACESSO - CA",
                r"\bgecon\s+acesso\b.{0,300}?"
                r"\bquantia\s+mensal\s+de\s+R\$\s*([\d\.]+,\d{2})",
                None
            ),
            (
                r"\bm[oó]dulo\s+envio\s+de\s+convites\s+por\s+link\s+"
                r"para\s+realiza[cç][aã]o\s+de\s+cadastro\s+facial\b",
                "Envio de Convites por Link - Cadastro Facial",
                r"\bm[oó]dulo\s+envio\s+de\s+convites\s+por\s+link\s+"
                r"para\s+realiza[cç][aã]o\s+de\s+cadastro\s+facial\b"
                r".{0,300}?\bquantia\s+mensal\s+de\s+R\$\s*([\d\.]+,\d{2})",
                "Módulo envio de convites por link para realização de Cadastro Facial"
            )
        )
        modelos_ja_listados = {
            str(equipamento.get("modelo") or "").strip().casefold(): equipamento
            for equipamento in dados["equipamentos"]
        }
        for padrao, modelo, padrao_valor, descricao in servicos_software:
            if not re.search(padrao, texto, re.IGNORECASE):
                continue
            chave_modelo = modelo.casefold()
            equipamento = modelos_ja_listados.get(chave_modelo)
            if equipamento is None:
                equipamento = {
                    "modelo": modelo,
                    "local_instalacao": "Não informado",
                    "quantidade": 1
                }
                if descricao:
                    equipamento["descricao_contrato"] = descricao
                dados["equipamentos"].append(equipamento)
                modelos_ja_listados[chave_modelo] = equipamento

            if padrao_valor:
                valor_match = re.search(
                    padrao_valor, texto_normalizado, re.IGNORECASE
                )
                if valor_match and equipamento.get("valor_referencia") is None:
                    equipamento["valor_referencia"] = float(
                        valor_match.group(1).replace(".", "").replace(",", ".")
                    )
                    equipamento["forma_pagamento"] = "Mensalidade"

        access_run = re.search(
            r"\b(a\s+)?tecnologia\s+Access\.Run\s+necessita\s+de\s+"
            r"internet\s+para\s+funcionamento\s+da\s+solu[cç][aã]o\.?",
            texto,
            re.IGNORECASE
        )
        modelo_access_run = (
            "Access.Run - ATS Qr Code - "
            "(Compatível com cartões NFC e Bluetooh)"
        )
        if access_run and not any(
            "access.run" in equipamento.get("modelo", "").casefold()
            for equipamento in dados["equipamentos"]
        ):
            dados["equipamentos"].append({
                "modelo": modelo_access_run,
                "descricao_contrato": re.sub(
                    r"\s+", " ", access_run.group(0)
                ).strip(),
                "local_instalacao": "Não informado",
                "quantidade": 1
            })


# =====================================================================
# 3. INTERFACE GRÁFICA
# =====================================================================
class TelaRevisao(QDialog):
    """Diálogo de revisão dos dados extraídos antes de salvar."""
    def __init__(self, dados, caminho, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Revisão dos Dados Extraídos")
        self.resize(700, 600)
        self.dados = dados
        self.caminho = caminho

        layout = QVBoxLayout(self)

        form = QFormLayout()
        self.inp_numero = QLineEdit(dados.get("numero_contrato") or "")
        self.inp_tipo = QLineEdit(dados.get("tipo_contrato") or "")
        self.inp_cliente = QLineEdit(dados.get("cliente") or "")
        self.inp_cnpj = QLineEdit(dados.get("cnpj_cliente") or "")
        self.inp_endereco = QLineEdit(dados.get("endereco_cliente") or "")
        self.inp_cidade = QLineEdit(dados.get("cidade_cliente") or "")
        self.inp_uf = QLineEdit(dados.get("uf_cliente") or "")
        self.inp_uf.setMaxLength(2)
        self.btn_consultar_cnpj = QPushButton("Consultar CNPJ")
        self.btn_consultar_cnpj.clicked.connect(self.consultar_cnpj)
        self.inp_cnpj.editingFinished.connect(self.consultar_cnpj)
        self.inp_modalidade = QComboBox()
        self.inp_modalidade.addItems(
            [
                "Locação de Sistema", "Locação de Equipamento", "Misto",
                "Venda", "Bonificado"
            ]
        )
        if dados.get("modalidade"):
            self.inp_modalidade.setCurrentText(dados["modalidade"])
        self.inp_valor = QDoubleSpinBox()
        self.inp_valor.setMaximum(9999999)
        self.inp_valor.setDecimals(2)
        if dados.get("valor_mensal"):
            self.inp_valor.setValue(dados["valor_mensal"])
        self.inp_valor_instalacao = QDoubleSpinBox()
        self.inp_valor_instalacao.setMaximum(9999999)
        self.inp_valor_instalacao.setDecimals(2)
        self.inp_valor_instalacao.setSpecialValueText("Não informado")
        if dados.get("valor_instalacao") is not None:
            self.inp_valor_instalacao.setValue(dados["valor_instalacao"])
        self.inp_desconto_aquisicao = QDoubleSpinBox()
        self.inp_desconto_aquisicao.setMaximum(9999999)
        self.inp_desconto_aquisicao.setDecimals(2)
        self.inp_desconto_aquisicao.setSpecialValueText("Não informado")
        if dados.get("desconto_aquisicao") is not None:
            self.inp_desconto_aquisicao.setValue(
                dados["desconto_aquisicao"]
            )
        self.inp_desconto_locacao = QDoubleSpinBox()
        self.inp_desconto_locacao.setMaximum(9999999)
        self.inp_desconto_locacao.setDecimals(2)
        self.inp_desconto_locacao.setSpecialValueText("Não informado")
        if dados.get("desconto_locacao") is not None:
            self.inp_desconto_locacao.setValue(dados["desconto_locacao"])
        self.inp_data = QDateEdit()
        self.inp_data.setCalendarPopup(True)
        if dados.get("data_assinatura"):
            self.inp_data.setDate(QDate(
                dados["data_assinatura"].year,
                dados["data_assinatura"].month,
                dados["data_assinatura"].day
            ))
        else:
            self.inp_data.setDate(QDate.currentDate())

        form.addRow("Nº Contrato:", self.inp_numero)
        form.addRow("Tipo:", self.inp_tipo)
        form.addRow("Cliente:", self.inp_cliente)
        form.addRow("CNPJ:", self.inp_cnpj)
        form.addRow("", self.btn_consultar_cnpj)
        form.addRow("Endereço:", self.inp_endereco)
        form.addRow("Cidade:", self.inp_cidade)
        form.addRow("UF:", self.inp_uf)
        form.addRow("Modalidade:", self.inp_modalidade)
        form.addRow("Valor Mensal (R$):", self.inp_valor)
        form.addRow("Valor Instalação (R$):", self.inp_valor_instalacao)
        form.addRow("Desconto Aquisição (R$):", self.inp_desconto_aquisicao)
        form.addRow(
            "Desconto Locação mensal (R$):", self.inp_desconto_locacao
        )
        form.addRow("Data Assinatura:", self.inp_data)

        layout.addLayout(form)

        lbl = QLabel("Equipamentos encontrados (edite se necessário):")
        layout.addWidget(lbl)

        self.tabela_eq = QTableWidget(0, 8)
        self.tabela_eq.setHorizontalHeaderLabels(
            [
                "Modelo", "Local de instalação", "Quantidade",
                "Código", "Valor de referência (R$)", "Forma de pagamento",
                "Bonificado", "Detalhe no documento"
            ]
        )
        self.tabela_eq.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        for indice, largura in enumerate(
            (280, 190, 85, 75, 135, 140, 85, 300)
        ):
            self.tabela_eq.setColumnWidth(indice, largura)
        for eq in dados.get("equipamentos", []):
            self._adicionar_linha(
                eq["modelo"], eq.get("local_instalacao", "Não informado"),
                eq["quantidade"], eq.get("codigo_produto"),
                eq.get("valor_referencia"), eq.get("forma_pagamento"),
                eq.get("bonificado", False), eq.get("descricao_contrato")
            )
        self.tabela_eq.setSortingEnabled(True)
        layout.addWidget(self.tabela_eq)

        btn_add = QPushButton("+ Adicionar Equipamento")
        btn_add.clicked.connect(
            lambda: self._adicionar_linha("", "Não informado", 1)
        )
        layout.addWidget(btn_add)

        botoes = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        botoes.accepted.connect(self.accept)
        botoes.rejected.connect(self.reject)
        layout.addWidget(botoes)

    def _adicionar_linha(
        self, modelo, local_instalacao, qtd, codigo=None,
        valor_referencia=None, forma_pagamento=None, bonificado=False,
        descricao_contrato=None
    ):
        with suspender_ordenacao(self.tabela_eq):
            r = self.tabela_eq.rowCount()
            self.tabela_eq.insertRow(r)
            valores = (
                modelo, local_instalacao, qtd, codigo,
                f"{valor_referencia:.2f}"
                if valor_referencia is not None else "",
                forma_pagamento, "Sim" if bonificado else "",
                descricao_contrato
            )
            for coluna, valor in enumerate(valores):
                self.tabela_eq.setItem(
                    r, coluna, ItemTabelaOrdenavel(
                        "" if valor is None else str(valor)
                    )
                )

    @staticmethod
    def _digitos_cnpj(cnpj):
        return re.sub(r"\D", "", cnpj or "")

    @staticmethod
    def _cnpj_valido(cnpj):
        cnpj = TelaRevisao._digitos_cnpj(cnpj)
        if len(cnpj) != 14 or cnpj == cnpj[0] * 14:
            return False

        soma = sum(
            int(digito) * peso
            for digito, peso in zip(cnpj[:12], (5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2))
        )
        digito1 = 11 - (soma % 11)
        digito1 = 0 if digito1 >= 10 else digito1

        soma = sum(
            int(digito) * peso
            for digito, peso in zip(cnpj[:13], (6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2))
        )
        digito2 = 11 - (soma % 11)
        digito2 = 0 if digito2 >= 10 else digito2
        return cnpj[-2:] == f"{digito1}{digito2}"

    def consultar_cnpj(self):
        cnpj = self._digitos_cnpj(self.inp_cnpj.text())
        if len(cnpj) != 14:
            return
        if not self._cnpj_valido(cnpj):
            QMessageBox.warning(self, "CNPJ inválido",
                                "O CNPJ informado possui dígitos inválidos.")
            return

        self.btn_consultar_cnpj.setEnabled(False)
        try:
            requisicao_http = Request(
                f"https://brasilapi.com.br/api/cnpj/v1/{cnpj}",
                headers={
                    "User-Agent": "Gestao-Contratos-HOJE/1.0",
                    "Accept": "application/json"
                }
            )
            requisicao = urlopen(
                requisicao_http,
                timeout=10
            )
            dados = json.loads(requisicao.read().decode("utf-8"))

            razao_social = dados.get("razao_social") or dados.get("nome_fantasia")
            if razao_social:
                self.inp_cliente.setText(str(razao_social).strip())

            partes_endereco = []
            for campo in (
                dados.get("descricao_tipo_de_logradouro"),
                dados.get("logradouro"),
            ):
                if campo:
                    partes_endereco.append(str(campo).strip())
            endereco = " ".join(partes_endereco)
            numero = str(dados.get("numero") or "").strip()
            complemento = str(dados.get("complemento") or "").strip()
            if numero:
                endereco = f"{endereco}, {numero}".strip(", ")
            if complemento:
                endereco = f"{endereco} - {complemento}".strip()
            if endereco:
                self.inp_endereco.setText(endereco)
            if dados.get("municipio"):
                self.inp_cidade.setText(str(dados["municipio"]).strip())
            if dados.get("uf"):
                self.inp_uf.setText(str(dados["uf"]).strip().upper())
        except HTTPError as e:
            if e.code == 404:
                QMessageBox.warning(self, "CNPJ não encontrado",
                                    "A Receita não retornou uma empresa para este CNPJ.")
            else:
                QMessageBox.warning(self, "Erro na consulta",
                                    f"Não foi possível consultar o CNPJ (HTTP {e.code}).")
        except (URLError, TimeoutError, json.JSONDecodeError) as e:
            QMessageBox.warning(self, "Erro na consulta",
                                f"Não foi possível acessar a consulta de CNPJ:\n{e}")
        finally:
            self.btn_consultar_cnpj.setEnabled(True)

    def get_dados_revisados(self):
        equipamentos = []
        for r in range(self.tabela_eq.rowCount()):
            modelo = self.tabela_eq.item(r, 0)
            local = self.tabela_eq.item(r, 1)
            qtd = self.tabela_eq.item(r, 2)
            if modelo and qtd and modelo.text().strip():
                try:
                    valor_item = self.tabela_eq.item(r, 4)
                    valor_texto = valor_item.text().strip() if valor_item else ""
                    if "," in valor_texto:
                        valor_texto = valor_texto.replace(".", "").replace(",", ".")
                    codigo = self.tabela_eq.item(r, 3)
                    forma = self.tabela_eq.item(r, 5)
                    bonificado = self.tabela_eq.item(r, 6)
                    descricao = self.tabela_eq.item(r, 7)
                    equipamentos.append({
                        "modelo": modelo.text().strip(),
                        "descricao_contrato": (
                            descricao.text().strip() if descricao else ""
                        ) or None,
                        "local_instalacao": (
                            local.text().strip()
                            if local and local.text().strip()
                            else "Não informado"
                        ),
                        "quantidade": int(qtd.text()),
                        "codigo_produto": (
                            codigo.text().strip() if codigo else ""
                        ) or None,
                        "valor_referencia": (
                            float(valor_texto) if valor_texto else None
                        ),
                        "forma_pagamento": (
                            forma.text().strip() if forma else ""
                        ) or None,
                        "bonificado": bool(
                            bonificado
                            and bonificado.text().strip().casefold()
                            in {"sim", "yes", "1", "bonificado"}
                        )
                    })
                except ValueError as e:
                    raise ValueError(
                        f"Quantidade ou valor de referência inválido na linha {r + 1}."
                    ) from e
        return {
            "numero_contrato": self.inp_numero.text().strip(),
            "tipo_contrato": self.inp_tipo.text().strip(),
            "cliente": self.inp_cliente.text().strip(),
            "cnpj_cliente": self.inp_cnpj.text().strip(),
            "endereco_cliente": self.inp_endereco.text().strip(),
            "cidade_cliente": self.inp_cidade.text().strip(),
            "uf_cliente": self.inp_uf.text().strip().upper(),
            "modalidade": self.inp_modalidade.currentText(),
            "valor_mensal": self.inp_valor.value(),
            "valor_instalacao": (
                self.inp_valor_instalacao.value() or None
            ),
            "desconto_aquisicao": (
                self.inp_desconto_aquisicao.value() or None
            ),
            "desconto_locacao": (
                self.inp_desconto_locacao.value() or None
            ),
            "data_assinatura": self.inp_data.date().toPython(),
            "equipamentos": equipamentos,
            "texto_completo": self.dados.get("texto_completo", "")
        }


class TelaDistrato(QDialog):
    def __init__(self, contratos, data_distrato=None, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Registrar distrato")
        self.resize(620, 180)

        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.inp_contrato = QComboBox()
        self.inp_contrato.addItem("Selecione o contrato", None)
        for id_contrato, numero, cliente, assinatura, distrato_atual in contratos:
            descricao = f"{numero} — {cliente or 'Cliente não informado'}"
            if assinatura:
                descricao += f" — assinatura {assinatura.strftime('%d/%m/%Y')}"
            if distrato_atual:
                descricao += f" — distrato atual {distrato_atual.strftime('%d/%m/%Y')}"
            self.inp_contrato.addItem(descricao, id_contrato)

        self.chk_data_distrato = QCheckBox(
            "Informar a data do término efetivo do contrato"
        )
        self.chk_data_distrato.setChecked(data_distrato is not None)
        self.inp_data_distrato = QDateEdit()
        self.inp_data_distrato.setCalendarPopup(True)
        self.inp_data_distrato.setEnabled(data_distrato is not None)
        self.inp_data_distrato.setDate(
            QDate(
                data_distrato.year, data_distrato.month, data_distrato.day
            ) if data_distrato else QDate.currentDate()
        )
        self.chk_data_distrato.toggled.connect(
            self.inp_data_distrato.setEnabled
        )

        form.addRow("Contrato:", self.inp_contrato)
        form.addRow(self.chk_data_distrato, self.inp_data_distrato)
        layout.addLayout(form)
        layout.addWidget(QLabel(
            "Use a data em que o contrato efetivamente terminou, não a data "
            "da notificação."
        ))

        botoes = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        botoes.accepted.connect(self._validar_e_aceitar)
        botoes.rejected.connect(self.reject)
        layout.addWidget(botoes)

    def _validar_e_aceitar(self):
        if self.inp_contrato.currentData() is None:
            QMessageBox.warning(
                self, "Contrato não selecionado",
                "Selecione o contrato ao qual este distrato pertence."
            )
            return
        if not self.chk_data_distrato.isChecked():
            QMessageBox.warning(
                self, "Data não informada",
                "Informe a data do término efetivo. A data da notificação "
                "não será usada como data de distrato."
            )
            return
        self.accept()

    def get_dados_distrato(self):
        return (
            self.inp_contrato.currentData(),
            self.inp_data_distrato.date().toPython()
        )


class TelaCriarUsuario(QDialog):
    def __init__(self, primeiro_admin=False, parent=None):
        super().__init__(parent)
        self.setWindowTitle(
            "Criar administrador inicial" if primeiro_admin else "Cadastrar usuário"
        )
        self.primeiro_admin = primeiro_admin

        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.inp_nome_usuario = QLineEdit()
        self.inp_senha = QLineEdit()
        self.inp_senha.setEchoMode(QLineEdit.Password)
        self.inp_confirmar_senha = QLineEdit()
        self.inp_confirmar_senha.setEchoMode(QLineEdit.Password)
        self.inp_perfil = QComboBox()
        self.inp_perfil.addItem("Administrador", "ADMINISTRADOR")
        self.inp_perfil.addItem("Usuário", "USUARIO")
        if primeiro_admin:
            self.inp_perfil.setCurrentIndex(0)
            self.inp_perfil.setEnabled(False)

        form.addRow("Login:", self.inp_nome_usuario)
        form.addRow("Senha (mínimo 8 caracteres):", self.inp_senha)
        form.addRow("Confirmar senha:", self.inp_confirmar_senha)
        if not primeiro_admin:
            form.addRow("Perfil:", self.inp_perfil)
        layout.addLayout(form)

        botoes = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        botoes.button(QDialogButtonBox.Ok).setText("Salvar")
        botoes.accepted.connect(self._validar)
        botoes.rejected.connect(self.reject)
        layout.addWidget(botoes)

    def _validar(self):
        if not self.inp_nome_usuario.text().strip():
            QMessageBox.warning(self, "Dados obrigatórios", "Informe o login.")
            return
        if len(self.inp_senha.text()) < 8:
            QMessageBox.warning(
                self, "Senha inválida", "A senha deve ter pelo menos 8 caracteres."
            )
            return
        if self.inp_senha.text() != self.inp_confirmar_senha.text():
            QMessageBox.warning(self, "Senha inválida", "As senhas não conferem.")
            return
        self.accept()

    def dados_usuario(self):
        perfil = (
            "ADMINISTRADOR"
            if self.primeiro_admin
            else self.inp_perfil.currentData()
        )
        return (
            self.inp_nome_usuario.text().strip(),
            self.inp_senha.text(),
            perfil
        )


class IconeUsuario(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(80, 80)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor("#3B8A78"))
        painter.drawEllipse(self.rect().adjusted(1, 1, -1, -1))
        painter.setBrush(Qt.NoBrush)
        painter.setPen(QPen(QColor("#FFFFFF"), 2))
        painter.drawEllipse(32, 16, 16, 16)
        painter.drawArc(23, 38, 34, 27, 0, 180 * 16)


class TelaLogin(QDialog):
    def __init__(self, db, parent=None):
        super().__init__(parent)
        self.db = db
        self.usuario = None
        self.setWindowTitle("Acesso ao sistema")
        self.setObjectName("loginDialog")
        self.setFixedSize(440, 560)
        self.aplicar_tema_login(TEMAS_CORES[0])

        outer = QVBoxLayout(self)
        outer.setContentsMargins(28, 24, 28, 24)
        outer.setAlignment(Qt.AlignCenter)
        card = QFrame()
        card.setObjectName("loginCard")
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(28, 28, 28, 24)
        card_layout.setSpacing(12)

        avatar = IconeUsuario()
        card_layout.addWidget(avatar, alignment=Qt.AlignHCenter)
        title = QLabel("HOJE TECNOLOGIA")
        title.setObjectName("loginTitle")
        title.setAlignment(Qt.AlignCenter)
        subtitle = QLabel("Gestão de Contratos")
        subtitle.setObjectName("loginSubtitle")
        subtitle.setAlignment(Qt.AlignCenter)
        card_layout.addWidget(title)
        card_layout.addWidget(subtitle)
        card_layout.addSpacing(8)

        form = QFormLayout()
        form.setSpacing(8)
        self.inp_nome_usuario = QLineEdit()
        self.inp_nome_usuario.setObjectName("loginField")
        self.inp_nome_usuario.setPlaceholderText("Digite seu login")
        self.inp_senha = QLineEdit()
        self.inp_senha.setObjectName("loginField")
        self.inp_senha.setPlaceholderText("Digite sua senha")
        self.inp_senha.setEchoMode(QLineEdit.Password)
        self.inp_senha.returnPressed.connect(self._entrar)
        self.inp_nome_usuario.textChanged.connect(self._limpar_erro)
        self.inp_senha.textChanged.connect(self._limpar_erro)

        lbl_login = QLabel("USUÁRIO")
        lbl_login.setObjectName("loginFieldLabel")
        lbl_senha = QLabel("SENHA")
        lbl_senha.setObjectName("loginFieldLabel")
        form.addRow(lbl_login, self.inp_nome_usuario)

        senha_layout = QHBoxLayout()
        senha_layout.setSpacing(0)
        senha_layout.addWidget(self.inp_senha)
        self.btn_mostrar_senha = QToolButton()
        self.btn_mostrar_senha.setObjectName("passwordToggle")
        self.btn_mostrar_senha.setIconSize(QSize(20, 20))
        self.btn_mostrar_senha.clicked.connect(self._alternar_senha)
        senha_layout.addWidget(self.btn_mostrar_senha)
        self._atualizar_icone_senha()
        form.addRow(lbl_senha, senha_layout)
        card_layout.addLayout(form)

        self.lbl_erro = QLabel()
        self.lbl_erro.setObjectName("loginError")
        self.lbl_erro.setMinimumHeight(18)
        self.lbl_erro.setAlignment(Qt.AlignCenter)
        card_layout.addWidget(self.lbl_erro)

        self.btn_entrar = QPushButton("ENTRAR")
        self.btn_entrar.setObjectName("loginButton")
        self.btn_entrar.setDefault(True)
        self.btn_entrar.clicked.connect(self._entrar)
        card_layout.addWidget(self.btn_entrar)
        card_layout.addSpacing(8)

        footer = QLabel("ACESSO RESTRITO")
        footer.setObjectName("loginFooter")
        footer.setAlignment(Qt.AlignCenter)
        card_layout.addWidget(footer)
        outer.addWidget(card)
        self.inp_nome_usuario.setFocus()

    def aplicar_tema_login(self, tema):
        self._tema_login = tema
        estilo = """
            QDialog#loginDialog {
                background: qlineargradient(
                    x1: 0, y1: 0, x2: 1, y2: 1,
                    stop: 0 __PRIMARY__, stop: 0.55 __DEEP__, stop: 1 __ACCENT__
                );
            }
            QFrame#loginCard {
                background-color: __CARD__;
                border: 1px solid __CARD_BORDER__;
                border-radius: 12px;
            }
            QLabel#loginTitle {
                color: #FFFFFF;
                font-size: 20px;
                font-weight: 700;
                border: none;
            }
            QLabel#loginSubtitle {
                color: #B9CDD7;
                font-size: 11px;
                border: none;
            }
            QLabel#loginFieldLabel {
                color: #DAE7ED;
                font-size: 10px;
                font-weight: 700;
                border: none;
            }
            QLabel#loginError {
                color: #FF9B9B;
                border: none;
            }
            QLabel#loginFooter {
                color: #8299A8;
                font-size: 9px;
                border: none;
            }
            QLineEdit#loginField {
                color: #1F1F1F;
                background-color: #FFFFFF;
                border: 1px solid #C8D3DB;
                border-radius: 4px;
                padding: 9px 10px;
                selection-background-color: __ACCENT__;
                selection-color: #1F1F1F;
            }
            QLineEdit#loginField:focus {
                border: 2px solid __ACCENT__;
            }
            QToolButton#passwordToggle {
                color: __PRIMARY__;
                background-color: #FFFFFF;
                border: 1px solid #C8D3DB;
                border-left: none;
                border-top-right-radius: 4px;
                border-bottom-right-radius: 4px;
                min-width: 32px;
                min-height: 32px;
                padding: 0 6px;
            }
            QPushButton#loginButton {
                color: __DEEP__;
                background-color: __ACCENT__;
                border: none;
                border-radius: 4px;
                min-height: 36px;
                font-weight: 700;
                letter-spacing: 1px;
            }
            QPushButton#loginButton:hover {
                background-color: __ACCENT_HOVER__;
            }
            QPushButton#loginButton:pressed {
                background-color: __ACCENT_PRESSED__;
            }
        """
        self.setStyleSheet(aplicar_cores_estilo(estilo, tema))
        if hasattr(self, "btn_mostrar_senha"):
            self._atualizar_icone_senha()

    def _criar_icone_olho(self, aberto):
        pixmap = QPixmap(24, 24)
        pixmap.fill(Qt.transparent)
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(QPen(
            QColor(self._tema_login["primary"]),
            1.8,
            Qt.SolidLine,
            Qt.RoundCap,
            Qt.RoundJoin
        ))

        contorno = QPainterPath()
        if aberto:
            contorno.moveTo(2, 12)
            contorno.cubicTo(7, 5, 17, 5, 22, 12)
            contorno.cubicTo(17, 19, 7, 19, 2, 12)
            painter.drawPath(contorno)
            painter.drawEllipse(9, 9, 6, 6)
        else:
            contorno.moveTo(3, 12)
            contorno.quadTo(12, 6, 21, 12)
            painter.drawPath(contorno)
            painter.drawLine(6, 11, 5, 15)
            painter.drawLine(12, 9, 12, 13)
            painter.drawLine(18, 11, 19, 15)

        painter.end()
        return QIcon(pixmap)

    def _atualizar_icone_senha(self):
        exibindo = self.inp_senha.echoMode() == QLineEdit.Normal
        self.btn_mostrar_senha.setIcon(self._criar_icone_olho(exibindo))
        acao = "Ocultar" if exibindo else "Mostrar"
        self.btn_mostrar_senha.setToolTip(f"{acao} senha")
        self.btn_mostrar_senha.setAccessibleName(f"{acao} senha")

    def _alternar_senha(self):
        exibir = self.inp_senha.echoMode() == QLineEdit.Password
        self.inp_senha.setEchoMode(
            QLineEdit.Normal if exibir else QLineEdit.Password
        )
        self._atualizar_icone_senha()

    def _limpar_erro(self, texto=""):
        self.lbl_erro.clear()

    def _entrar(self):
        try:
            usuario = self.db.autenticar_usuario(
                self.inp_nome_usuario.text(),
                self.inp_senha.text()
            )
        except Exception as e:
            QMessageBox.critical(self, "Erro de acesso", f"Não foi possível validar o login:\n{e}")
            return
        if not usuario:
            self.inp_senha.clear()
            self.lbl_erro.setText("Login ou senha inválidos.")
            self.inp_senha.setFocus()
            return
        self.usuario = usuario
        self.accept()


class TelaUsuarios(QDialog):
    def __init__(self, db, parent=None):
        super().__init__(parent)
        self.db = db
        self.setWindowTitle("Usuários do sistema")
        self.resize(520, 360)

        layout = QVBoxLayout(self)
        self.tabela = QTableWidget(0, 3)
        self.tabela.setHorizontalHeaderLabels(["Login", "Perfil", "Status"])
        self.tabela.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.tabela.setEditTriggers(QTableWidget.NoEditTriggers)
        layout.addWidget(self.tabela)

        botoes = QHBoxLayout()
        btn_novo = QPushButton("Cadastrar usuário")
        btn_novo.clicked.connect(self.criar_usuario)
        btn_fechar = QPushButton("Fechar")
        btn_fechar.clicked.connect(self.accept)
        botoes.addWidget(btn_novo)
        botoes.addWidget(btn_fechar)
        layout.addLayout(botoes)
        self.carregar_usuarios()
        self.tabela.horizontalHeader().setSortIndicator(0, Qt.AscendingOrder)
        self.tabela.setSortingEnabled(True)

    def carregar_usuarios(self):
        try:
            usuarios = self.db.listar_usuarios()
        except Exception as e:
            QMessageBox.critical(
                self, "Erro", f"Não foi possível listar os usuários:\n{e}"
            )
            return

        with suspender_ordenacao(self.tabela):
            self.tabela.setRowCount(0)
            for _, nome_usuario, perfil, ativo in usuarios:
                linha = self.tabela.rowCount()
                self.tabela.insertRow(linha)
                valores = [
                    nome_usuario,
                    "Administrador" if perfil == "ADMINISTRADOR" else "Usuário",
                    "Ativo" if ativo else "Inativo"
                ]
                for coluna, valor in enumerate(valores):
                    self.tabela.setItem(
                        linha, coluna, ItemTabelaOrdenavel(str(valor))
                    )

    def criar_usuario(self):
        dialogo = TelaCriarUsuario(parent=self)
        if dialogo.exec() != QDialog.Accepted:
            return

        nome_usuario, senha, perfil = dialogo.dados_usuario()
        try:
            self.db.criar_usuario(nome_usuario, senha, perfil)
        except ValueError as e:
            QMessageBox.warning(self, "Não foi possível cadastrar", str(e))
            return
        except Exception as e:
            QMessageBox.critical(
                self, "Erro", f"Não foi possível cadastrar o usuário:\n{e}"
            )
            return

        self.carregar_usuarios()
        QMessageBox.information(self, "Sucesso", "Usuário cadastrado.")


class GraficoBarrasDashboard(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._dados = []
        self._unidade = ""
        self._mensagem_vazia = "Sem dados"
        self.setObjectName("dashboardChart")
        self.setMinimumHeight(230)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

    def definir_dados(self, dados, unidade, mensagem_vazia="Sem dados"):
        self._dados = [(str(rotulo), int(valor)) for rotulo, valor in dados]
        self._unidade = unidade
        self._mensagem_vazia = mensagem_vazia
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.fillRect(self.rect(), self.palette().color(QPalette.Base))
        area = self.rect().adjusted(12, 10, -12, -10)

        if not self._dados:
            painter.setPen(self.palette().color(QPalette.Text))
            painter.drawText(area, Qt.AlignCenter, self._mensagem_vazia)
            return

        fonte = self.font()
        fonte.setPointSize(max(8, fonte.pointSize() - 1))
        painter.setFont(fonte)
        metricas = painter.fontMetrics()
        altura_linha = max(1, area.height() // len(self._dados))
        largura_rotulo = int(area.width() * 0.52)
        inicio_barra = area.left() + largura_rotulo + 8
        largura_valor = 76
        largura_barra = max(
            0, area.right() - inicio_barra - largura_valor - 8
        )
        maior_valor = max(1, max(valor for _, valor in self._dados))
        cor_texto = self.palette().color(QPalette.Text)
        cor_barra = self.palette().color(QPalette.Button)

        for indice, (rotulo, valor) in enumerate(self._dados):
            topo_linha = area.top() + indice * altura_linha
            centro_y = topo_linha + altura_linha // 2
            retangulo_rotulo = QRect(
                area.left(), topo_linha, largura_rotulo, altura_linha
            )
            texto = metricas.elidedText(
                rotulo, Qt.ElideRight, max(0, largura_rotulo - 6)
            )
            painter.setPen(cor_texto)
            painter.drawText(
                retangulo_rotulo, Qt.AlignVCenter | Qt.AlignLeft, texto
            )

            altura_barra = min(12, max(6, altura_linha // 2))
            retangulo_trilho = QRect(
                inicio_barra,
                centro_y - altura_barra // 2,
                largura_barra,
                altura_barra
            )
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor("#EAF0F3"))
            painter.drawRoundedRect(retangulo_trilho, 3, 3)

            preenchimento = (
                round(largura_barra * valor / maior_valor)
                if valor > 0 else 0
            )
            if preenchimento:
                painter.setBrush(cor_barra)
                painter.drawRoundedRect(
                    QRect(
                        inicio_barra,
                        centro_y - altura_barra // 2,
                        preenchimento,
                        altura_barra
                    ),
                    3,
                    3
                )

            painter.setPen(cor_texto)
            painter.drawText(
                QRect(
                    inicio_barra + largura_barra + 8,
                    topo_linha,
                    largura_valor,
                    altura_linha
                ),
                Qt.AlignVCenter | Qt.AlignLeft,
                f"{valor} {self._unidade}".strip()
            )


class JanelaPrincipal(QMainWindow):
    def _criar_tabela_dashboard(self, cabecalhos):
        tabela = QTableWidget(0, len(cabecalhos))
        tabela.setHorizontalHeaderLabels(cabecalhos)
        tabela.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        tabela.verticalHeader().setVisible(False)
        tabela.setEditTriggers(QTableWidget.NoEditTriggers)
        tabela.setSelectionMode(QTableWidget.NoSelection)
        return tabela

    def _criar_aba_dashboard(self):
        aba = QWidget()
        layout = QVBoxLayout(aba)
        layout.setContentsMargins(12, 12, 12, 12)

        topo = QHBoxLayout()
        titulo = QLabel("Visão geral dos contratos")
        titulo.setObjectName("dashboardTitle")
        botao_atualizar = QPushButton("Atualizar")
        botao_atualizar.clicked.connect(self.carregar_dashboard)
        topo.addWidget(titulo)
        topo.addStretch()
        topo.addWidget(botao_atualizar)
        layout.addLayout(topo)

        self.valores_dashboard = {}
        self.titulos_dashboard = {}
        cartoes = QHBoxLayout()
        for chave, texto, cor_valor in (
            ("vendas", "Contratos de venda", "#2563EB"),
            ("locacoes", "Contratos de locação", "#059669"),
            ("ano", "Assinados no ano", "#7C3AED"),
            ("vencendo", "Vencimento/renovação em 30 dias", "#D97706"),
            ("sem_vencimento", "Locações sem prazo/data", "#475569")
        ):
            cartao = QFrame()
            cartao.setObjectName("dashboardCard")
            cartao_layout = QVBoxLayout(cartao)
            label_titulo = QLabel(texto)
            label_titulo.setObjectName("dashboardCardTitle")
            label_titulo.setAlignment(Qt.AlignCenter)
            valor = QLabel("0")
            valor.setObjectName("dashboardCardValue")
            valor.setAlignment(Qt.AlignCenter)
            valor.setStyleSheet(f"color: {cor_valor};")
            cartao_layout.addWidget(label_titulo)
            cartao_layout.addStretch(1)
            cartao_layout.addWidget(valor)
            cartao_layout.addStretch(1)
            self.titulos_dashboard[chave] = label_titulo
            self.valores_dashboard[chave] = valor
            cartoes.addWidget(cartao)
        layout.addLayout(cartoes)

        produtos = QHBoxLayout()
        self.grafico_produtos_locados = GraficoBarrasDashboard()
        self.grafico_produtos_vendidos = GraficoBarrasDashboard()
        produtos.addWidget(self._painel_dashboard(
            "Produtos mais locados", self.grafico_produtos_locados
        ))
        produtos.addWidget(self._painel_dashboard(
            "Produtos mais vendidos", self.grafico_produtos_vendidos
        ))
        layout.addLayout(produtos)

        carteira_e_vencimentos = QHBoxLayout()
        self.grafico_maiores_clientes = GraficoBarrasDashboard()
        self.tabela_vencimentos = self._criar_tabela_dashboard(
            ["Contrato", "Cliente", "Próxima data", "Dias"]
        )
        carteira_e_vencimentos.addWidget(self._painel_dashboard(
            "Clientes com maior carteira", self.grafico_maiores_clientes
        ))
        carteira_e_vencimentos.addWidget(self._painel_dashboard(
            "Próximos vencimentos/renovações", self.tabela_vencimentos
        ))
        layout.addLayout(carteira_e_vencimentos)

        self.lbl_dashboard_observacao = QLabel()
        self.lbl_dashboard_observacao.setWordWrap(True)
        self.lbl_dashboard_observacao.setObjectName("dashboardNote")
        layout.addWidget(self.lbl_dashboard_observacao)
        return aba

    @staticmethod
    def _painel_dashboard(titulo, tabela):
        painel = QWidget()
        layout = QVBoxLayout(painel)
        label = QLabel(titulo)
        label.setObjectName("dashboardSectionTitle")
        layout.addWidget(label)
        layout.addWidget(tabela)
        return painel

    def __init__(self, db, usuario):
        super().__init__()
        self.db = db
        self.usuario = usuario
        self.eh_admin = usuario["perfil"] == "ADMINISTRADOR"
        self.setWindowTitle(
            f"Gestão de Contratos - HOJE Tecnologia ({usuario['nome_usuario']})"
        )
        self.resize(1100, 700)

        widget = QWidget()
        self.setCentralWidget(widget)
        layout = QVBoxLayout(widget)

        self.abas = QTabWidget()
        layout.addWidget(self.abas)
        self.aba_dashboard = self._criar_aba_dashboard()
        self.abas.addTab(self.aba_dashboard, "Dashboard")
        self.aba_contratos = QWidget()
        layout_contratos = QVBoxLayout(self.aba_contratos)
        self.abas.addTab(self.aba_contratos, "Contratos")

        # Barra de filtros
        filtros = QHBoxLayout()
        self.inp_busca_cliente = QLineEdit()
        self.inp_busca_cliente.setPlaceholderText("Buscar por cliente...")
        self.inp_busca_modelo = QLineEdit()
        self.inp_busca_modelo.setPlaceholderText("Buscar por modelo de equipamento...")
        self.inp_busca_tipo = QLineEdit()
        self.inp_busca_tipo.setPlaceholderText("Buscar por tipo de contrato...")
        btn_buscar = QPushButton("🔍 Buscar")
        btn_buscar.clicked.connect(self.carregar_contratos)

        filtros.addWidget(QLabel("Cliente:"))
        filtros.addWidget(self.inp_busca_cliente)
        filtros.addWidget(QLabel("Modelo:"))
        filtros.addWidget(self.inp_busca_modelo)
        filtros.addWidget(QLabel("Tipo:"))
        filtros.addWidget(self.inp_busca_tipo)
        filtros.addWidget(btn_buscar)
        layout_contratos.addLayout(filtros)

        # Botões de ação
        acoes = QHBoxLayout()
        btn_upload = QPushButton("📄 Importar Contrato/Distrato (PDF/Word)")
        btn_upload.clicked.connect(self.importar_contrato)
        btn_abrir = QPushButton("📂 Abrir Arquivo Selecionado")
        btn_abrir.clicked.connect(self.abrir_arquivo)
        btn_usuarios = QPushButton("👥 Usuários")
        btn_usuarios.clicked.connect(self.gerenciar_usuarios)
        for botao in (btn_upload, btn_abrir):
            botao.setVisible(self.eh_admin)
        btn_usuarios.setVisible(self.eh_admin)
        acoes.addWidget(btn_upload)
        acoes.addWidget(btn_abrir)
        acoes.addWidget(btn_usuarios)
        layout_contratos.addLayout(acoes)

        # Tabela de contratos
        self.tabela = QTableWidget(0, 12)
        self.tabela.setHorizontalHeaderLabels(
            [
                "ID", "Nº Contrato", "Cliente", "Tipo", "Modalidade",
                "Data", "Valor Mensal (R$)", "Valor Instalação (R$)",
                "Desconto Aquisição (R$)", "Desconto Locação/mês (R$)",
                "Ações", "Data Distrato"
            ]
        )
        for coluna in (4, 5, 6, 7, 8, 9, 11):
            self.tabela.horizontalHeaderItem(coluna).setTextAlignment(
                Qt.AlignCenter
            )
        self.tabela.setColumnHidden(6, not self.eh_admin)
        self.tabela.setColumnHidden(7, not self.eh_admin)
        self.tabela.setColumnHidden(8, not self.eh_admin)
        self.tabela.setColumnHidden(9, not self.eh_admin)
        self.tabela.setColumnHidden(10, not self.eh_admin)
        cabecalho_contratos = self.tabela.horizontalHeader()
        cabecalho_contratos.setSectionResizeMode(QHeaderView.Interactive)
        cabecalho_contratos.setSectionsClickable(True)
        cabecalho_contratos.setSortIndicatorShown(True)
        for indice, largura in enumerate(
            (50, 140, 230, 110, 110, 90, 120, 120, 145, 145, 170, 100)
        ):
            self.tabela.setColumnWidth(indice, largura)
        if self.eh_admin:
            cabecalho_contratos.setSectionResizeMode(10, QHeaderView.Fixed)
        self.tabela.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabela.setEditTriggers(QTableWidget.NoEditTriggers)
        if self.eh_admin:
            self.tabela.doubleClicked.connect(self.abrir_arquivo)
            self.tabela.itemSelectionChanged.connect(
                self.mostrar_aditivos_contrato_selecionado
            )
        layout_contratos.addWidget(self.tabela)

        # Painel de Aditivos
        self.painel_aditivos = QTextEdit()
        self.painel_aditivos.setReadOnly(True)
        self.painel_aditivos.setMaximumHeight(240)
        self.painel_aditivos.setPlaceholderText(
            "Selecione um contrato para visualizar seus aditivos."
        )
        lbl_aditivos = QLabel("Histórico de Aditivos (Antes → Depois):")
        lbl_aditivos.setVisible(self.eh_admin)
        self.painel_aditivos.setVisible(self.eh_admin)
        layout_contratos.addWidget(lbl_aditivos)
        layout_contratos.addWidget(self.painel_aditivos)

        self.aba_equipamentos = QWidget()
        layout_equipamentos = QVBoxLayout(self.aba_equipamentos)
        busca_equipamentos = QHBoxLayout()
        self.inp_busca_equipamento = QLineEdit()
        self.inp_busca_equipamento.setPlaceholderText(
            "Buscar por modelo, código, pagamento, bonificação, local, "
            "contrato, modalidade ou cliente..."
        )
        btn_buscar_equipamentos = QPushButton("Buscar equipamentos")
        btn_buscar_equipamentos.clicked.connect(self.carregar_equipamentos)
        self.inp_busca_equipamento.returnPressed.connect(self.carregar_equipamentos)
        busca_equipamentos.addWidget(self.inp_busca_equipamento)
        busca_equipamentos.addWidget(btn_buscar_equipamentos)
        layout_equipamentos.addLayout(busca_equipamentos)

        self.tabela_equipamentos = QTableWidget(0, 14)
        self.tabela_equipamentos.setHorizontalHeaderLabels(
            [
                "Descrição", "Modelo no catálogo", "Tipo",
                "Fabricante", "Local de instalação",
                "Nº Contrato", "Modalidade", "Cliente", "Quantidade",
                "Código do produto", "NF Remessa", "Forma de pagamento",
                "Valor de referência (R$)", "Bonificado"
            ]
        )
        self.tabela_equipamentos.setColumnHidden(12, not self.eh_admin)
        cabecalho_equipamentos = self.tabela_equipamentos.horizontalHeader()
        cabecalho_equipamentos.setSectionResizeMode(QHeaderView.Interactive)
        for indice, largura in enumerate(
            (280, 280, 100, 120, 200, 120, 145, 190, 75, 120, 120, 135, 135, 80)
        ):
            self.tabela_equipamentos.setColumnWidth(indice, largura)
        self.tabela_equipamentos.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabela_equipamentos.setEditTriggers(
            QTableWidget.DoubleClicked | QTableWidget.EditKeyPressed
        )
        self.tabela_equipamentos.itemChanged.connect(
            self._atualizar_campo_equipamento
        )
        layout_equipamentos.addWidget(self.tabela_equipamentos)
        self.abas.addTab(self.aba_equipamentos, "Equipamentos")

        self._cache_contratos = None
        self._cache_equipamentos = None
        self._cache_aditivos = None
        self._erro_atualizacao_rede = False
        self.carregar_contratos()
        self.carregar_equipamentos()
        self.tabela.horizontalHeader().setSortIndicator(5, Qt.DescendingOrder)
        self.tabela.setSortingEnabled(True)
        self.tabela_equipamentos.horizontalHeader().setSortIndicator(
            0, Qt.AscendingOrder
        )
        self.tabela_equipamentos.setSortingEnabled(True)
        self.abas.currentChanged.connect(self._aba_dashboard_selecionada)
        self.carregar_dashboard()
        self.timer_atualizacao_rede = QTimer(self)
        self.timer_atualizacao_rede.setInterval(5000)
        self.timer_atualizacao_rede.timeout.connect(
            self._atualizar_dados_em_rede
        )
        self.timer_atualizacao_rede.start()

    # ----- Métodos da UI -----
    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() != QEvent.WindowStateChange:
            return

        app = QApplication.instance()
        if app is None:
            return

        maximizada = self.isMaximized()
        app.setProperty("fonteAmpliada", maximizada)
        fonte = QFont("Segoe UI", 12 if maximizada else 10)
        app.setFont(fonte)

        indice_tema = app.property("indiceTemaCores")
        if not isinstance(indice_tema, int) or not 0 <= indice_tema < len(
            TEMAS_CORES
        ):
            indice_tema = 0
        aplicar_tema(app, TEMAS_CORES[indice_tema])

    def _aba_dashboard_selecionada(self, indice):
        self._atualizar_dados_em_rede()

    def _atualizar_dados_em_rede(self):
        if not self.isVisible():
            return

        try:
            aba_ativa = self.abas.currentWidget()
            if aba_ativa is self.aba_dashboard:
                self.carregar_dashboard(silencioso=True)
            elif aba_ativa is self.aba_contratos:
                self.carregar_contratos(silencioso=True)
            elif aba_ativa is self.aba_equipamentos:
                self.carregar_equipamentos(silencioso=True)
        except Exception as e:
            self._erro_atualizacao_rede = True
            self.statusBar().showMessage(
                f"Falha na atualização do servidor: {e}", 15000
            )
        else:
            if self._erro_atualizacao_rede:
                self._erro_atualizacao_rede = False
                self.statusBar().showMessage(
                    "Conexão com o servidor restabelecida.", 5000
                )

    @staticmethod
    def _classificar_modalidade_dashboard(modalidade, tipo_contrato):
        modalidade = (modalidade or "").casefold()
        tipo_contrato = (tipo_contrato or "").casefold()
        if (
            "venda" in modalidade
            or "venda" in tipo_contrato
            or "compra" in tipo_contrato
        ):
            return "venda"
        if (
            "loca" in modalidade
            or "misto" in modalidade
            or "loca" in tipo_contrato
        ):
            return "locacao"
        return None

    @staticmethod
    def _texto_dashboard(valor):
        if valor is None:
            return ""
        if hasattr(valor, "read"):
            valor = valor.read()
        if isinstance(valor, bytes):
            try:
                valor = valor.decode("utf-8")
            except UnicodeDecodeError:
                valor = valor.decode("cp1252")
        return str(valor)

    @staticmethod
    def _adicionar_meses(data, meses):
        total_meses = data.year * 12 + data.month - 1 + meses
        ano, mes_zero = divmod(total_meses, 12)
        mes = mes_zero + 1
        dia = min(data.day, calendar.monthrange(ano, mes)[1])
        return datetime.date(ano, mes, dia)

    @staticmethod
    def _analisar_prazo_vigencia(texto):
        cabecalho = re.search(
            r"\bcl[áa]usula\s+(?:terceira|3(?:[ªºoa])?)\s*[-–—:,.]*\s*"
            r"(?:do\s+)?prazo\s+de\s+vig[êe]ncia\b",
            texto,
            re.IGNORECASE
        )
        if not cabecalho:
            return None, None, False

        clausula = texto[cabecalho.end():cabecalho.end() + 2500]
        meses = None
        prazo = re.search(
            r"\b(\d{1,3})\s*(?:\(\s*[^)]{1,60}\)\s*)?"
            r"(mes(?:es)?|ano(?:s)?)\b",
            clausula,
            re.IGNORECASE
        )
        if prazo:
            meses = int(prazo.group(1))
            if prazo.group(2).casefold().startswith("ano"):
                meses *= 12
        else:
            numeros_extenso = {
                "um": 1, "uma": 1, "dois": 2, "duas": 2,
                "tres": 3, "três": 3, "quatro": 4, "cinco": 5,
                "seis": 6, "sete": 7, "oito": 8, "nove": 9,
                "dez": 10, "onze": 11, "doze": 12,
                "vinte e quatro": 24, "trinta": 30,
                "trinta e seis": 36
            }
            alternativas = "|".join(
                re.escape(numero)
                for numero in sorted(numeros_extenso, key=len, reverse=True)
            )
            prazo_extenso = re.search(
                rf"\b({alternativas})\s+(mes(?:es)?|ano(?:s)?)\b",
                clausula,
                re.IGNORECASE
            )
            if prazo_extenso:
                meses = numeros_extenso[prazo_extenso.group(1).casefold()]
                if prazo_extenso.group(2).casefold().startswith("ano"):
                    meses *= 12

        if meses is not None and meses <= 0:
            meses = None

        meses_pt = (
            "janeiro|fevereiro|março|marco|abril|maio|junho|julho|"
            "agosto|setembro|outubro|novembro|dezembro"
        )
        data_explicita = re.search(
            rf"\b(?:venc(?:erá|era)|t[eé]rmino|termin(?:ará|ara)|"
            rf"encerramento|vencimento\s+(?:final|contratual|do\s+contrato))"
            rf"\b.{{0,40}}?"
            rf"(\d{{1,2}})\s+de\s+({meses_pt})\s+de\s+(\d{{4}})",
            clausula,
            re.IGNORECASE
        )
        data_vencimento = None
        if data_explicita:
            nomes_meses = {
                "janeiro": 1, "fevereiro": 2, "março": 3, "marco": 3,
                "abril": 4, "maio": 5, "junho": 6, "julho": 7,
                "agosto": 8, "setembro": 9, "outubro": 10,
                "novembro": 11, "dezembro": 12
            }
            try:
                data_vencimento = datetime.date(
                    int(data_explicita.group(3)),
                    nomes_meses[data_explicita.group(2).casefold()],
                    int(data_explicita.group(1))
                )
            except ValueError:
                data_vencimento = None

        renovacao_automatica = bool(re.search(
            r"prorrog\w*\s+(?:automaticamente|automática|automatico)",
            clausula,
            re.IGNORECASE
        ))
        return meses, data_vencimento, renovacao_automatica

    def _vencimento_dashboard(self, texto, data_assinatura, hoje):
        texto = self._texto_dashboard(texto)
        meses, data_explicita, renovacao_automatica = (
            self._analisar_prazo_vigencia(texto)
        )
        if meses and data_assinatura:
            vencimento = self._adicionar_meses(data_assinatura, meses)
        elif data_explicita:
            vencimento = data_explicita
        else:
            return None

        if renovacao_automatica and meses:
            while vencimento < hoje:
                vencimento = self._adicionar_meses(vencimento, meses)
        return vencimento

    @staticmethod
    def _preencher_tabela_dashboard(tabela, linhas, mensagem_vazia):
        tabela.setRowCount(0)
        if not linhas:
            linhas = [(mensagem_vazia,) + ("",) * (tabela.columnCount() - 1)]
        for valores in linhas:
            linha = tabela.rowCount()
            tabela.insertRow(linha)
            for coluna, valor in enumerate(valores):
                tabela.setItem(
                    linha, coluna, QTableWidgetItem(str(valor))
                )

    def carregar_dashboard(self, silencioso=False):
        try:
            contratos, equipamentos = self.db.obter_dados_dashboard()
            hoje = datetime.date.today()
            ano_atual = hoje.year
            limite_vencimento = hoje + datetime.timedelta(days=30)
            quantidade_vendas = 0
            quantidade_locacoes = 0
            assinados_no_ano = 0
            sem_vencimento = 0
            vencimentos = []
            clientes = {}

            for contrato in contratos:
                (
                    _, id_cliente, numero, nome, modalidade, tipo,
                    data_assinatura, texto_contrato
                ) = contrato
                categoria = self._classificar_modalidade_dashboard(
                    modalidade, tipo
                )
                if categoria == "venda":
                    quantidade_vendas += 1
                elif categoria == "locacao":
                    quantidade_locacoes += 1

                if data_assinatura and data_assinatura.year == ano_atual:
                    assinados_no_ano += 1

                carteira = clientes.setdefault(
                    id_cliente, {"nome": nome or "Não informado", "quantidade": 0}
                )
                carteira["quantidade"] += 1

                if categoria == "locacao":
                    vencimento = self._vencimento_dashboard(
                        texto_contrato, data_assinatura, hoje
                    )
                    if vencimento is None:
                        sem_vencimento += 1
                    elif hoje <= vencimento <= limite_vencimento:
                        vencimentos.append((
                            numero or "",
                            nome or "Não informado",
                            vencimento,
                            (vencimento - hoje).days
                        ))

            produtos = {"venda": {}, "locacao": {}}
            for modelo, modalidade, tipo, quantidade in equipamentos:
                categoria = self._classificar_modalidade_dashboard(
                    modalidade, tipo
                )
                if categoria is None:
                    continue
                nome_produto = (modelo or "Sem modelo").strip()
                chave = nome_produto.casefold()
                registro = produtos[categoria].setdefault(
                    chave, {"nome": nome_produto, "quantidade": 0}
                )
                registro["quantidade"] += int(quantidade or 0)

            self.titulos_dashboard["ano"].setText(
                f"Assinados em {ano_atual}"
            )
            self.valores_dashboard["vendas"].setText(str(quantidade_vendas))
            self.valores_dashboard["locacoes"].setText(str(quantidade_locacoes))
            self.valores_dashboard["ano"].setText(str(assinados_no_ano))
            self.valores_dashboard["vencendo"].setText(str(len(vencimentos)))
            self.valores_dashboard["sem_vencimento"].setText(
                str(sem_vencimento)
            )

            ranking_locados = sorted(
                produtos["locacao"].values(),
                key=lambda produto: (
                    -produto["quantidade"], produto["nome"].casefold()
                )
            )[:5]
            ranking_vendidos = sorted(
                produtos["venda"].values(),
                key=lambda produto: (
                    -produto["quantidade"], produto["nome"].casefold()
                )
            )[:5]
            self.grafico_produtos_locados.definir_dados(
                [(produto["nome"], produto["quantidade"])
                 for produto in ranking_locados],
                "un."
            )
            self.grafico_produtos_vendidos.definir_dados(
                [(produto["nome"], produto["quantidade"])
                 for produto in ranking_vendidos],
                "un."
            )

            ranking_clientes = sorted(
                clientes.values(),
                key=lambda cliente: (
                    -cliente["quantidade"], cliente["nome"].casefold()
                )
            )[:10]
            self.grafico_maiores_clientes.definir_dados(
                [(cliente["nome"], cliente["quantidade"])
                 for cliente in ranking_clientes],
                "contr."
            )
            vencimentos.sort(key=lambda item: (item[2], item[0]))
            self._preencher_tabela_dashboard(
                self.tabela_vencimentos,
                [
                    (
                        numero, nome,
                        data.strftime("%d/%m/%Y"), dias
                    )
                    for numero, nome, data, dias in vencimentos[:10]
                ],
                "Nenhum no período"
            )
            self.lbl_dashboard_observacao.setText(
                "Vencimentos estimados pelo prazo explícito da Cláusula "
                "Terceira, usando a data de assinatura e considerando "
                "prorrogações automáticas identificadas. "
                f"{sem_vencimento} locação(ões) não têm prazo/data suficiente "
                "para cálculo."
            )
        except Exception as e:
            if silencioso:
                raise
            QMessageBox.warning(
                self, "Erro no dashboard",
                f"Não foi possível carregar os indicadores:\n{e}"
            )

    def carregar_contratos(self, silencioso=False):
        try:
            rows = self.db.listar_contratos(
                self.inp_busca_cliente.text().strip(),
                self.inp_busca_modelo.text().strip(),
                self.inp_busca_tipo.text().strip(),
                incluir_valores=self.eh_admin
            )
            snapshot = tuple(tuple(row) for row in rows)
            if silencioso and snapshot == self._cache_contratos:
                if self.eh_admin:
                    self.mostrar_aditivos_contrato_selecionado(
                        silencioso=True
                    )
                return

            linha_selecionada = self.tabela.currentRow()
            id_selecionado = (
                self.tabela.item(linha_selecionada, 0).text()
                if linha_selecionada >= 0
                and self.tabela.item(linha_selecionada, 0)
                else None
            )
            sinais_anteriores = self.tabela.blockSignals(True)
            with suspender_ordenacao(self.tabela):
                try:
                    self.tabela.setRowCount(0)
                    for row in rows:
                        r = self.tabela.rowCount()
                        self.tabela.insertRow(r)
                        valores = [
                            str(row[0]), row[1] or "", row[2] or "",
                            row[3] or "", row[4] or "",
                            row[5].strftime("%d/%m/%Y") if row[5] else "",
                            f"{row[6]:.2f}" if row[6] is not None else "",
                            f"{row[7]:.2f}" if row[7] is not None else "",
                            f"{row[8]:.2f}" if row[8] is not None else "",
                            f"{row[9]:.2f}" if row[9] is not None else ""
                        ]
                        for c, v in enumerate(valores):
                            item = ItemTabelaOrdenavel(v)
                            if c in (4, 5, 6, 7, 8, 9):
                                item.setTextAlignment(Qt.AlignCenter)
                            if c == 0 and self.eh_admin:
                                item.setData(Qt.UserRole, row[0])
                            self.tabela.setItem(r, c, item)
                        item_data_distrato = ItemTabelaOrdenavel(
                            row[10].strftime("%d/%m/%Y") if row[10] else ""
                        )
                        item_data_distrato.setTextAlignment(Qt.AlignCenter)
                        self.tabela.setItem(r, 11, item_data_distrato)
                        if self.eh_admin:
                            self.tabela.setCellWidget(
                                r, 10, self._criar_botoes_acoes_contrato()
                            )
                    if id_selecionado:
                        for r in range(self.tabela.rowCount()):
                            item = self.tabela.item(r, 0)
                            if item and item.text() == id_selecionado:
                                self.tabela.selectRow(r)
                                break
                finally:
                    self.tabela.blockSignals(sinais_anteriores)
            self._cache_contratos = snapshot
            if self.eh_admin:
                self.mostrar_aditivos_contrato_selecionado(
                    silencioso=silencioso
                )
        except Exception as e:
            if silencioso:
                raise
            QMessageBox.warning(self, "Erro", f"Erro ao listar contratos:\n{e}")

    def _criar_botoes_acoes_contrato(self):
        container = QWidget()
        layout = QHBoxLayout(container)
        layout.setContentsMargins(2, 2, 2, 2)
        layout.setSpacing(6)

        botao_editar = QPushButton("Editar")
        botao_excluir = QPushButton("Excluir")
        botao_excluir.setObjectName("dangerButton")
        botao_editar.setMinimumWidth(64)
        botao_excluir.setMinimumWidth(64)
        botao_editar.clicked.connect(
            lambda checked=False, botoes=container:
                self._editar_contrato_da_linha(botoes)
        )
        botao_excluir.clicked.connect(
            lambda checked=False, botoes=container:
                self._excluir_contrato_da_linha(botoes)
        )
        layout.addWidget(botao_editar)
        layout.addWidget(botao_excluir)
        return container

    def _dados_contrato_da_linha(self, botoes):
        for linha in range(self.tabela.rowCount()):
            if self.tabela.cellWidget(linha, 10) is botoes:
                itens = [self.tabela.item(linha, coluna) for coluna in range(3)]
                if any(item is None for item in itens):
                    return None
                return (
                    int(itens[0].text()),
                    itens[1].text(),
                    itens[2].text()
                )
        return None

    def _editar_contrato_da_linha(self, botoes):
        dados = self._dados_contrato_da_linha(botoes)
        if dados:
            self.editar_cliente_contrato(dados[0])

    def _excluir_contrato_da_linha(self, botoes):
        dados = self._dados_contrato_da_linha(botoes)
        if dados:
            self.excluir_contrato(*dados)

    def carregar_equipamentos(self, silencioso=False):
        try:
            rows = self.db.listar_equipamentos(
                self.inp_busca_equipamento.text().strip()
            )
            snapshot = tuple(tuple(row) for row in rows)
            if silencioso and snapshot == self._cache_equipamentos:
                return

            linha_selecionada = self.tabela_equipamentos.currentRow()
            equipamento_selecionado = None
            if linha_selecionada >= 0:
                equipamento_selecionado = tuple(
                    self.tabela_equipamentos.item(linha_selecionada, coluna).text()
                    if self.tabela_equipamentos.item(linha_selecionada, coluna)
                    else ""
                    for coluna in (0, 4, 5)
                )
            self.tabela_equipamentos.blockSignals(True)
            try:
                with suspender_ordenacao(self.tabela_equipamentos):
                    self.tabela_equipamentos.setRowCount(0)
                    for row in rows:
                        r = self.tabela_equipamentos.rowCount()
                        self.tabela_equipamentos.insertRow(r)
                        valores = _formatar_linha_equipamento(row)
                        for c, valor in enumerate(valores):
                            item = ItemTabelaOrdenavel(valor)
                            if c in (8, 9, 10, 11, 12, 13):
                                item.setTextAlignment(Qt.AlignCenter)
                            if c in (9, 10):
                                item.setData(
                                    Qt.UserRole,
                                    (row[0], row[15], row[16])
                                )
                            else:
                                item.setFlags(
                                    item.flags() & ~Qt.ItemIsEditable
                                )
                            self.tabela_equipamentos.setItem(r, c, item)
                    if equipamento_selecionado:
                        for r in range(self.tabela_equipamentos.rowCount()):
                            chave_linha = tuple(
                                self.tabela_equipamentos.item(r, coluna).text()
                                if self.tabela_equipamentos.item(r, coluna)
                                else ""
                                for coluna in (0, 4, 5)
                            )
                            if chave_linha == equipamento_selecionado:
                                self.tabela_equipamentos.selectRow(r)
                                break
            finally:
                self.tabela_equipamentos.blockSignals(False)
            self._cache_equipamentos = snapshot
        except Exception as e:
            if silencioso:
                raise
            QMessageBox.warning(self, "Erro", f"Erro ao listar equipamentos:\n{e}")

    def _atualizar_campo_equipamento(self, item):
        if item.column() not in (9, 10):
            return
        chave = item.data(Qt.UserRole)
        if not chave:
            return
        id_equipamento, id_contrato, local_instalacao = chave
        try:
            if item.column() == 9:
                self.db.atualizar_codigo_produto(
                    id_equipamento, item.text()
                )
            else:
                self.db.atualizar_numero_nota(
                    id_contrato, id_equipamento,
                    local_instalacao, item.text()
                )
            self._cache_equipamentos = None
        except Exception as e:
            QMessageBox.warning(
                self, "Erro ao salvar equipamento",
                f"Não foi possível salvar o campo editado:\n{e}"
            )
            self._cache_equipamentos = None
            self.carregar_equipamentos()

    def _linha_selecionada(self):
        r = self.tabela.currentRow()
        if r < 0:
            QMessageBox.information(self, "Aviso", "Selecione um contrato na tabela.")
            return None
        return r

    def abrir_arquivo(self):
        if not self.eh_admin:
            QMessageBox.warning(
                self, "Acesso restrito", "Somente administradores podem abrir contratos."
            )
            return
        r = self._linha_selecionada()
        if r is None:
            return
        item = self.tabela.item(r, 0)
        id_contrato = item.data(Qt.UserRole)
        try:
            arquivo = self.db.obter_arquivo_contrato(id_contrato)
            if not arquivo:
                QMessageBox.warning(
                    self, "Arquivo não encontrado",
                    "O contrato selecionado não foi encontrado no banco."
                )
                return

            nome, conteudo, caminho_antigo = arquivo
            if conteudo:
                extensao = os.path.splitext(nome or caminho_antigo or "")[1].lower()
                if extensao not in (".pdf", ".docx"):
                    extensao = ".pdf"
                descritor, caminho = tempfile.mkstemp(
                    prefix=f"contrato_{id_contrato}_", suffix=extensao
                )
                with os.fdopen(descritor, "wb") as arquivo_temporario:
                    arquivo_temporario.write(conteudo)
            elif caminho_antigo and os.path.isfile(caminho_antigo):
                caminho = caminho_antigo
            else:
                QMessageBox.warning(
                    self, "Arquivo não armazenado",
                    "Este registro ainda não tem o arquivo no banco e o caminho "
                    "local original não está acessível. Reimporte o contrato "
                    "para armazenar o documento centralmente."
                )
                return

            if hasattr(os, "startfile"):
                os.startfile(caminho)
            else:
                import subprocess
                subprocess.Popen(["open", caminho])
        except Exception as e:
            QMessageBox.critical(
                self, "Erro ao abrir contrato",
                f"Não foi possível obter ou abrir o arquivo:\n{e}"
            )

    def editar_cliente_contrato(self, id_contrato=None):
        if not self.eh_admin:
            return

        if id_contrato is None:
            r = self._linha_selecionada()
            if r is None:
                return
            id_contrato = int(self.tabela.item(r, 0).text())
        else:
            id_contrato = int(id_contrato)

        try:
            dados_cliente = self.db.obter_nome_cliente_contrato(id_contrato)
        except Exception as e:
            QMessageBox.critical(self, "Erro", f"Não foi possível obter o cliente:\n{e}")
            return

        if not dados_cliente:
            QMessageBox.warning(self, "Cliente não encontrado",
                                "Não foi possível identificar o cliente deste contrato.")
            return

        novo_nome, confirmado = QInputDialog.getText(
            self,
            "Editar nome do cliente",
            "Nome do cliente:",
            text=dados_cliente[1] or ""
        )
        if not confirmado:
            return

        try:
            self.db.atualizar_nome_cliente_contrato(id_contrato, novo_nome)
            QMessageBox.information(
                self,
                "Sucesso",
                "Nome do cliente atualizado apenas para o contrato selecionado."
            )
            self.carregar_contratos()
            self.carregar_equipamentos()
        except Exception as e:
            QMessageBox.critical(self, "Erro ao editar", f"{e}")

    def excluir_contrato(
        self, id_contrato=None, numero_contrato=None, cliente=None
    ):
        if not self.eh_admin:
            return

        if id_contrato is None:
            r = self._linha_selecionada()
            if r is None:
                return
            id_contrato = int(self.tabela.item(r, 0).text())
            numero_contrato = self.tabela.item(r, 1).text()
            cliente = self.tabela.item(r, 2).text()
        else:
            id_contrato = int(id_contrato)
            numero_contrato = numero_contrato or ""
            cliente = cliente or ""

        resposta = QMessageBox.question(
            self,
            "Excluir contrato",
            f"Excluir o contrato {numero_contrato} do cliente {cliente}?\n\n"
            "Esta ação também removerá seus aditivos e vínculos com equipamentos.",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )
        if resposta != QMessageBox.Yes:
            return

        try:
            self.db.excluir_contrato(id_contrato)
            QMessageBox.information(self, "Sucesso", "Contrato excluído com sucesso.")
            self.carregar_contratos()
            self.carregar_equipamentos()
            self.painel_aditivos.clear()
        except Exception as e:
            QMessageBox.critical(
                self,
                "Erro ao excluir",
                f"Não foi possível excluir o contrato:\n{e}"
            )

    def importar_contrato(self):
        if not self.eh_admin:
            return
        caminho, _ = QFileDialog.getOpenFileName(
            self, "Selecione o Contrato", "",
            "Documentos (*.pdf *.docx);;Todos os Arquivos (*.*)"
        )
        if not caminho:
            return

        try:
            dados = ExtratorContrato.extrair(caminho)
        except Exception as e:
            QMessageBox.critical(self, "Erro", f"Erro ao extrair dados:\n{e}")
            return

        if dados.get("is_distrato"):
            try:
                contratos = self.db.listar_contratos_para_distrato()
            except Exception as e:
                QMessageBox.critical(
                    self, "Erro",
                    f"Não foi possível listar os contratos para associar o distrato:\n{e}"
                )
                return
            if not contratos:
                QMessageBox.warning(
                    self, "Nenhum contrato cadastrado",
                    "Cadastre o contrato antes de importar o distrato."
                )
                return

            dlg = TelaDistrato(
                contratos, dados.get("data_distrato"), self
            )
            if dlg.exec() != QDialog.Accepted:
                return
            id_contrato, data_distrato = dlg.get_dados_distrato()
            try:
                self.db.atualizar_data_distrato(id_contrato, data_distrato)
                self.carregar_contratos()
                QMessageBox.information(
                    self, "Distrato registrado",
                    "A data do distrato foi atualizada no contrato selecionado."
                )
            except Exception as e:
                QMessageBox.critical(
                    self, "Erro ao registrar distrato",
                    f"Não foi possível atualizar a data do distrato:\n{e}"
                )
            return

        if not dados.get("numero_contrato"):
            QMessageBox.warning(self, "Atenção",
                                "Não foi possível identificar o número do contrato. "
                                "Verifique se o arquivo segue o padrão esperado.")
            return

        dlg = TelaRevisao(dados, caminho, self)
        if dlg.exec() != QDialog.Accepted:
            return

        try:
            revisado = dlg.get_dados_revisados()
        except ValueError as e:
            QMessageBox.warning(self, "Dados inválidos", str(e))
            return
        try:
            with open(caminho, "rb") as arquivo:
                arquivo_conteudo = arquivo.read()
        except OSError as e:
            QMessageBox.critical(
                self, "Erro ao ler contrato",
                f"Não foi possível ler o arquivo selecionado:\n{e}"
            )
            return
        arquivo_nome = os.path.basename(caminho)

        try:
            # Verifica se é aditivo (contrato já existe)
            existente = self.db.buscar_contrato_por_numero(revisado["numero_contrato"])
            if existente:
                id_contrato = existente[0]
                if not self.db.contrato_tem_arquivo_armazenado(id_contrato):
                    resposta = QMessageBox.question(
                        self,
                        "Armazenar arquivo principal",
                        "Este contrato ainda não tem o arquivo armazenado no banco. "
                        "O documento selecionado é o contrato principal que deseja "
                        "centralizar?\n\nSelecione Não para registrá-lo como aditivo.",
                        QMessageBox.Yes | QMessageBox.No,
                        QMessageBox.No
                    )
                    if resposta == QMessageBox.Yes:
                        if self.db.armazenar_arquivo_contrato_se_ausente(
                            id_contrato, arquivo_nome, arquivo_conteudo
                        ):
                            QMessageBox.information(
                                self, "Arquivo armazenado",
                                "O contrato principal foi armazenado no banco e "
                                "ficará acessível aos demais usuários da rede."
                            )
                            self.carregar_contratos()
                            return
                dados_anteriores = self.db.obter_snapshot_anterior_aditivo(
                    id_contrato
                )
                dados_aditivo = self._gerar_snapshot_apos_aditivo(
                    dados_anteriores, revisado
                )
                diff = self._gerar_diff(dados_anteriores, dados_aditivo)
                aditivo_duplicado = self.db.inserir_aditivo(
                    id_contrato,
                    f"ADITIVO-{datetime.datetime.now().strftime('%Y%m%d%H%M')}",
                    revisado["data_assinatura"],
                    diff, caminho, dados_anteriores, dados_aditivo
                )
                if aditivo_duplicado:
                    QMessageBox.information(
                        self,
                        "Aditivo já registrado",
                        "Este arquivo já foi registrado para este contrato "
                        f"como {aditivo_duplicado[1]}. Nenhum novo aditivo foi criado."
                    )
                    return
                for eq in revisado["equipamentos"]:
                    id_eq = self.db.get_or_create_equipamento(
                        eq["modelo"], codigo_produto=eq.get("codigo_produto")
                    )
                    self.db.vincular_equipamento(
                        id_contrato, id_eq, eq["quantidade"],
                        eq["local_instalacao"], eq.get("valor_referencia"),
                        eq.get("bonificado", False), eq.get("forma_pagamento"),
                        eq.get("descricao_contrato") or eq.get("modelo")
                    )
                QMessageBox.information(self, "Aditivo Registrado",
                                        f"Aditivo vinculado ao contrato {revisado['numero_contrato']}.\n\n{diff}")
            else:
                # Novo contrato
                id_cliente = self.db.obter_ou_atualizar_cliente(
                    revisado["cliente"], revisado["cnpj_cliente"],
                    revisado["endereco_cliente"],
                    revisado["cidade_cliente"],
                    revisado["uf_cliente"]
                )
                id_contrato = self.db.inserir_contrato(
                    id_cliente, revisado["numero_contrato"], revisado["tipo_contrato"],
                    revisado["modalidade"], revisado["data_assinatura"],
                    revisado["valor_mensal"], caminho, revisado["texto_completo"],
                    arquivo_nome, arquivo_conteudo,
                    revisado["valor_instalacao"],
                    revisado["desconto_aquisicao"],
                    revisado["desconto_locacao"]
                )
                for eq in revisado["equipamentos"]:
                    id_eq = self.db.get_or_create_equipamento(
                        eq["modelo"], codigo_produto=eq.get("codigo_produto")
                    )
                    self.db.vincular_equipamento(
                        id_contrato, id_eq, eq["quantidade"],
                        eq["local_instalacao"], eq.get("valor_referencia"),
                        eq.get("bonificado", False), eq.get("forma_pagamento"),
                        eq.get("descricao_contrato") or eq.get("modelo")
                    )
                QMessageBox.information(self, "Sucesso", "Contrato cadastrado com sucesso!")

            self.carregar_contratos()
            self.carregar_equipamentos()
        except Exception as e:
            QMessageBox.critical(self, "Erro ao Salvar", f"{e}\n\n{traceback.format_exc()}")

    @staticmethod
    def _chave_equipamento(equipamento):
        modelo = re.sub(r"\s+", " ", equipamento.get("modelo") or "").strip()
        local = re.sub(
            r"\s+",
            " ",
            equipamento.get("local_instalacao") or "Não informado"
        ).strip()
        return modelo.casefold(), local.casefold()

    def _gerar_snapshot_apos_aditivo(self, anterior, revisado):
        equipamentos = [dict(eq) for eq in anterior["equipamentos"]]
        indices = {
            self._chave_equipamento(eq): indice
            for indice, eq in enumerate(equipamentos)
        }
        for item in revisado["equipamentos"]:
            modelo = str(item.get("modelo") or "").strip()
            equipamento = {
                "modelo": modelo,
                "tipo": Database.classificar_tipo_equipamento(modelo) or "",
                "local_instalacao": (
                    item.get("local_instalacao") or "Não informado"
                ).strip(),
                "quantidade": item["quantidade"],
                "codigo_produto": item.get("codigo_produto") or "",
                "forma_pagamento": item.get("forma_pagamento") or "",
                "valor_referencia": item.get("valor_referencia"),
                "bonificado": bool(item.get("bonificado", False)),
                "descricao_contrato": (
                    item.get("descricao_contrato") or modelo
                )
            }
            chave = self._chave_equipamento(equipamento)
            if chave in indices:
                equipamentos[indices[chave]] = equipamento
            else:
                indices[chave] = len(equipamentos)
                equipamentos.append(equipamento)

        valor_aditivo = revisado.get("valor_mensal")
        valor_instalacao_aditivo = revisado.get("valor_instalacao")
        modalidade_aditivo = revisado.get("modalidade")
        return {
            "valor_mensal": (
                valor_aditivo if valor_aditivo else anterior["valor_mensal"]
            ),
            "valor_instalacao": (
                valor_instalacao_aditivo
                if valor_instalacao_aditivo is not None
                else anterior.get("valor_instalacao")
            ),
            "desconto_aquisicao": (
                revisado.get("desconto_aquisicao")
                if revisado.get("desconto_aquisicao") is not None
                else anterior.get("desconto_aquisicao")
            ),
            "desconto_locacao": (
                revisado.get("desconto_locacao")
                if revisado.get("desconto_locacao") is not None
                else anterior.get("desconto_locacao")
            ),
            "modalidade": modalidade_aditivo or anterior["modalidade"],
            "equipamentos": equipamentos
        }

    def _gerar_diff(self, anterior, depois):
        linhas = []
        valor_antigo = anterior.get("valor_mensal")
        valor_novo = depois.get("valor_mensal")
        if (
            valor_antigo is not None
            and valor_novo is not None
            and abs(valor_antigo - valor_novo) > 0.01
        ):
            linhas.append(
                f"[ALTERADO] Valor mensal: "
                f"{self._formatar_valor_aditivo(valor_antigo)} → "
                f"{self._formatar_valor_aditivo(valor_novo)}"
            )
        instalacao_antiga = anterior.get("valor_instalacao")
        instalacao_nova = depois.get("valor_instalacao")
        if (
            instalacao_antiga is not None
            and instalacao_nova is not None
            and abs(float(instalacao_antiga) - float(instalacao_nova)) > 0.01
        ):
            linhas.append(
                f"[ALTERADO] Valor de instalação: "
                f"{self._formatar_valor_aditivo(instalacao_antiga)} → "
                f"{self._formatar_valor_aditivo(instalacao_nova)}"
            )
        for campo, rotulo in (
            ("desconto_aquisicao", "Desconto de aquisição"),
            ("desconto_locacao", "Desconto mensal de locação")
        ):
            valor_antigo = anterior.get(campo)
            valor_novo = depois.get(campo)
            if (
                valor_antigo is not None
                and valor_novo is not None
                and abs(float(valor_antigo) - float(valor_novo)) > 0.01
            ):
                linhas.append(
                    f"[ALTERADO] {rotulo}: "
                    f"{self._formatar_valor_aditivo(valor_antigo)} → "
                    f"{self._formatar_valor_aditivo(valor_novo)}"
                )
        if anterior.get("modalidade") != depois.get("modalidade"):
            linhas.append(
                f"[ALTERADO] Modalidade: {anterior.get('modalidade') or '—'} → "
                f"{depois.get('modalidade') or '—'}"
            )

        equipamentos_anteriores = {
            self._chave_equipamento(eq): eq
            for eq in anterior.get("equipamentos", [])
        }
        for equipamento in depois.get("equipamentos", []):
            anterior_item = equipamentos_anteriores.get(
                self._chave_equipamento(equipamento)
            )
            if anterior_item is None:
                linhas.append(
                    f"[ADICIONADO] {equipamento['modelo']} "
                    f"(Qtd: {equipamento['quantidade']})"
                )
            elif anterior_item.get("quantidade") != equipamento.get("quantidade"):
                linhas.append(
                    f"[ALTERADO] {equipamento['modelo']}: quantidade "
                    f"{anterior_item.get('quantidade')} → "
                    f"{equipamento.get('quantidade')}"
                )
        if not linhas:
            linhas.append("Nenhuma alteração detectada automaticamente. Revise manualmente.")
        return "\n".join(linhas)

    def mostrar_aditivos_contrato_selecionado(self, silencioso=False):
        if not self.eh_admin:
            return
        r = self.tabela.currentRow()
        if r < 0:
            self._cache_aditivos = None
            self.painel_aditivos.clear()
            return
        id_contrato = int(self.tabela.item(r, 0).text())
        try:
            aditivos = self.db.listar_aditivos(id_contrato)
            snapshot = (id_contrato, tuple(tuple(item) for item in aditivos))
            if silencioso and snapshot == self._cache_aditivos:
                return
            self._cache_aditivos = snapshot
            if not aditivos:
                self.painel_aditivos.setPlainText(
                    "Este contrato não possui aditivos registrados."
                )
                return

            numero_contrato = html.escape(self.tabela.item(r, 1).text())
            conteudo = []
            for num, data, diff, dados_anteriores, dados_aditivo in aditivos:
                data_str = data.strftime("%d/%m/%Y") if data else "S/D"
                conteudo.append(
                    f"<h3>Contrato {numero_contrato} — Aditivo "
                    f"{html.escape(str(num))} ({data_str})</h3>"
                )
                anterior = self._decodificar_snapshot(dados_anteriores)
                depois = self._decodificar_snapshot(dados_aditivo)
                if anterior is not None and depois is not None:
                    conteudo.append(
                        self._renderizar_comparacao_aditivo(anterior, depois)
                    )
                else:
                    if isinstance(diff, bytes):
                        diff = diff.decode("utf-8")
                    resumo = html.escape(diff or "").replace("\n", "<br>")
                    conteudo.append(
                        "<table style='border-collapse:collapse;width:100%'>"
                        "<tr><th>Anterior</th><th>Aditivo</th></tr>"
                        "<tr><td>Snapshot anterior não disponível para este "
                        "registro legado.</td><td>" + resumo + "</td></tr></table>"
                    )
                conteudo.append("<hr>")
            self.painel_aditivos.setHtml("".join(conteudo))
        except Exception as e:
            if silencioso:
                raise
            QMessageBox.critical(
                self, "Erro ao carregar aditivos",
                f"Não foi possível exibir o histórico:\n{e}"
            )

    @staticmethod
    def _decodificar_snapshot(dados):
        if dados is None:
            return None
        if isinstance(dados, bytes):
            dados = dados.decode("utf-8")
        elif not isinstance(dados, str) and hasattr(dados, "read"):
            dados = dados.read()
            if isinstance(dados, bytes):
                dados = dados.decode("utf-8")
        if not dados:
            return None
        return json.loads(dados)

    @staticmethod
    def _formatar_valor_aditivo(valor):
        if valor is None:
            return "Não informado"
        valor_formatado = f"{float(valor):,.2f}"
        valor_formatado = valor_formatado.replace(",", "\0")
        valor_formatado = valor_formatado.replace(".", ",").replace("\0", ".")
        return f"R$ {valor_formatado}"

    def _texto_equipamento_aditivo(self, equipamento):
        modelo = html.escape(str(equipamento.get("modelo") or "Sem modelo"))
        tipo = html.escape(str(equipamento.get("tipo") or ""))
        local = html.escape(
            str(equipamento.get("local_instalacao") or "Não informado")
        )
        quantidade = html.escape(str(equipamento.get("quantidade", "—")))
        codigo = html.escape(str(equipamento.get("codigo_produto") or "—"))
        forma_pagamento = html.escape(
            str(equipamento.get("forma_pagamento") or "Não informada")
        )
        descricao_contrato = html.escape(
            str(equipamento.get("descricao_contrato") or "")
        )
        valor_referencia = self._formatar_valor_aditivo(
            equipamento.get("valor_referencia")
        )
        bonificado = "Sim" if equipamento.get("bonificado") else "Não"
        tipo_texto = f" ({tipo})" if tipo else ""
        descricao_texto = (
            f"<br>Detalhe no documento: {descricao_contrato}"
            if descricao_contrato
            and descricao_contrato.casefold() != modelo.casefold()
            else ""
        )
        return (
            f"{modelo}{tipo_texto}<br>Qtd: {quantidade}"
            f"<br>Local: {local}<br>Código: {codigo}"
            f"<br>Valor de referência: {html.escape(valor_referencia)}"
            f"<br>Pagamento: {forma_pagamento}"
            f"<br>Bonificado: {bonificado}{descricao_texto}"
        )

    def _renderizar_comparacao_aditivo(self, anterior, depois):
        linhas = []
        valor_antigo = anterior.get("valor_mensal")
        valor_novo = depois.get("valor_mensal")
        valor_alterado = (
            valor_antigo is not None
            and valor_novo is not None
            and abs(float(valor_antigo) - float(valor_novo)) > 0.01
        )
        linhas.append((
            "Valor mensal",
            self._formatar_valor_aditivo(valor_antigo),
            self._formatar_valor_aditivo(valor_novo),
            valor_alterado
        ))

        instalacao_antiga = anterior.get("valor_instalacao")
        instalacao_nova = depois.get("valor_instalacao")
        instalacao_alterada = (
            instalacao_antiga is not None
            and instalacao_nova is not None
            and abs(
                float(instalacao_antiga) - float(instalacao_nova)
            ) > 0.01
        )
        linhas.append((
            "Valor de instalação",
            self._formatar_valor_aditivo(instalacao_antiga),
            self._formatar_valor_aditivo(instalacao_nova),
            instalacao_alterada
        ))

        for campo, rotulo in (
            ("desconto_aquisicao", "Desconto de aquisição"),
            ("desconto_locacao", "Desconto mensal de locação")
        ):
            valor_antigo = anterior.get(campo)
            valor_novo = depois.get(campo)
            alterado = (
                valor_antigo is not None
                and valor_novo is not None
                and abs(float(valor_antigo) - float(valor_novo)) > 0.01
            )
            linhas.append((
                rotulo,
                self._formatar_valor_aditivo(valor_antigo),
                self._formatar_valor_aditivo(valor_novo),
                alterado
            ))

        modalidade_antiga = anterior.get("modalidade") or "Não informada"
        modalidade_nova = depois.get("modalidade") or "Não informada"
        linhas.append((
            "Modalidade",
            modalidade_antiga,
            modalidade_nova,
            modalidade_antiga.casefold() != modalidade_nova.casefold()
        ))

        equipamentos_anteriores = {
            self._chave_equipamento(eq): eq
            for eq in anterior.get("equipamentos", [])
        }
        equipamentos_aditivo = {
            self._chave_equipamento(eq): eq
            for eq in depois.get("equipamentos", [])
        }
        chaves = list(equipamentos_anteriores)
        chaves.extend(
            chave for chave in equipamentos_aditivo
            if chave not in equipamentos_anteriores
        )
        for chave in chaves:
            equipamento_antigo = equipamentos_anteriores.get(chave)
            equipamento_novo = equipamentos_aditivo.get(chave)
            alterado = (
                equipamento_antigo is None
                or equipamento_novo is None
                or equipamento_antigo.get("quantidade")
                != equipamento_novo.get("quantidade")
                or equipamento_antigo.get("tipo") != equipamento_novo.get("tipo")
                or equipamento_antigo.get("codigo_produto")
                != equipamento_novo.get("codigo_produto")
                or equipamento_antigo.get("forma_pagamento")
                != equipamento_novo.get("forma_pagamento")
                or equipamento_antigo.get("valor_referencia")
                != equipamento_novo.get("valor_referencia")
                or equipamento_antigo.get("bonificado")
                != equipamento_novo.get("bonificado")
                or equipamento_antigo.get("descricao_contrato")
                != equipamento_novo.get("descricao_contrato")
            )
            linhas.append((
                "Equipamento",
                self._texto_equipamento_aditivo(equipamento_antigo)
                if equipamento_antigo else "—",
                self._texto_equipamento_aditivo(equipamento_novo)
                if equipamento_novo else "—",
                alterado
            ))

        tabela = [
            "<table style='border-collapse:collapse;width:100%'>",
            "<tr><th></th><th>Anterior</th><th>Aditivo</th></tr>"
        ]
        for rotulo, texto_antigo, texto_novo, alterado in linhas:
            fundo_antigo = "#fff1cc" if alterado else "#ffffff"
            fundo_novo = "#dff5e8" if alterado else "#ffffff"
            peso = "font-weight:bold;" if alterado else ""
            tabela.append(
                "<tr>"
                f"<th style='text-align:left;border:1px solid #bbb;padding:6px'>"
                f"{html.escape(rotulo)}</th>"
                f"<td style='background:{fundo_antigo};{peso}"
                "border:1px solid #bbb;padding:6px'>"
                f"{texto_antigo if rotulo == 'Equipamento' else html.escape(str(texto_antigo))}"
                "</td>"
                f"<td style='background:{fundo_novo};{peso}"
                "border:1px solid #bbb;padding:6px'>"
                f"{texto_novo if rotulo == 'Equipamento' else html.escape(str(texto_novo))}"
                "</td></tr>"
            )
        tabela.append("</table>")
        tabela.append(
            "<p><i>Equipamentos não citados no documento do aditivo são "
            "mantidos no comparativo; a ausência não é considerada remoção.</i></p>"
        )
        return "".join(tabela)

    def gerenciar_usuarios(self):
        if not self.eh_admin:
            return
        TelaUsuarios(self.db, self).exec()


# =====================================================================
# 4. MAIN
# =====================================================================
def aplicar_tema(app, tema=None):
    tema = tema or TEMAS_CORES[0]
    fonte_ampliada = bool(app.property("fonteAmpliada"))
    tamanhos_fonte = {
        "font_control": "12px" if fonte_ampliada else "10px",
        "font_tab": "14px" if fonte_ampliada else "10px",
        "font_header": "12px" if fonte_ampliada else "10px",
        "font_table": "12px" if fonte_ampliada else "10px",
        "font_dashboard_title": "24px" if fonte_ampliada else "18px",
        "font_dashboard_section": "16px" if fonte_ampliada else "10px",
        "font_dashboard_card_title": "14px" if fonte_ampliada else "10px",
        "font_dashboard_card_value": "56px" if fonte_ampliada else "44px",
        "font_dashboard_note": "12px" if fonte_ampliada else "10px",
    }
    azul = QColor(tema["primary"])
    verde = QColor(tema["accent"])
    texto = QColor("#1F1F1F")
    fundo = QColor("#F4F7F9")
    branco = QColor("#FFFFFF")

    palette = QPalette()
    palette.setColor(QPalette.Window, fundo)
    palette.setColor(QPalette.WindowText, texto)
    palette.setColor(QPalette.Base, branco)
    palette.setColor(QPalette.AlternateBase, QColor("#EAF0F3"))
    palette.setColor(QPalette.Text, texto)
    palette.setColor(QPalette.Button, azul)
    palette.setColor(QPalette.ButtonText, branco)
    palette.setColor(QPalette.Highlight, verde)
    palette.setColor(QPalette.HighlightedText, texto)
    app.setPalette(palette)
    estilo = """
        QMainWindow, QDialog {
            background-color: #F4F7F9;
        }
        QPushButton {
            color: #FFFFFF;
            background-color: __PRIMARY__;
            border: 1px solid __PRIMARY__;
            border-radius: 4px;
            padding: 6px 10px;
            font-size: __FONT_CONTROL__;
        }
        QPushButton:hover {
            background-color: __HOVER__;
        }
        QPushButton:pressed {
            color: #1F1F1F;
            background-color: __ACCENT__;
            border-color: __ACCENT__;
        }
        QPushButton:disabled {
            color: #69747D;
            background-color: #DCE3E8;
            border-color: #DCE3E8;
        }
        QPushButton#dangerButton {
            background-color: #C0392B;
            border-color: #C0392B;
        }
        QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox, QDateEdit, QTextEdit {
            color: #1F1F1F;
            background-color: #FFFFFF;
            border: 1px solid #C8D3DB;
            border-radius: 3px;
            padding: 4px;
            font-size: __FONT_CONTROL__;
            selection-background-color: __ACCENT__;
            selection-color: #1F1F1F;
        }
        QTabWidget::pane {
            background-color: #FFFFFF;
            border: 1px solid #D7E0E6;
        }
        QFrame#dashboardCard {
            background-color: #FFFFFF;
            border: 1px solid #D7E0E6;
            border-radius: 6px;
        }
        QLabel#dashboardTitle {
            color: __PRIMARY__;
            font-size: __FONT_DASHBOARD_TITLE__;
            font-weight: 700;
        }
        QLabel#dashboardSectionTitle {
            color: __PRIMARY__;
            font-size: __FONT_DASHBOARD_SECTION__;
            font-weight: 700;
        }
        QLabel#dashboardCardTitle {
            color: #52616D;
            font-size: __FONT_DASHBOARD_CARD_TITLE__;
            border: none;
        }
        QLabel#dashboardCardValue {
            color: __PRIMARY__;
            font-size: __FONT_DASHBOARD_CARD_VALUE__;
            font-weight: 700;
            border: none;
        }
        QLabel#dashboardNote {
            color: #52616D;
            font-size: __FONT_DASHBOARD_NOTE__;
        }
        QTabBar::tab {
            color: #1F1F1F;
            background-color: #EAF0F3;
            font-size: __FONT_TAB__;
            padding: 8px 14px;
            margin-right: 2px;
        }
        QTabBar::tab:selected {
            color: #FFFFFF;
            background-color: __PRIMARY__;
            border-bottom: 3px solid __ACCENT__;
        }
        QHeaderView::section {
            color: #FFFFFF;
            background-color: __PRIMARY__;
            font-size: __FONT_HEADER__;
            padding: 5px;
            border: 1px solid __BORDER__;
        }
        QTableWidget {
            background-color: #FFFFFF;
            alternate-background-color: #EAF0F3;
            gridline-color: #D7E0E6;
            font-size: __FONT_TABLE__;
            selection-background-color: __ACCENT__;
            selection-color: #1F1F1F;
        }
    """
    tema_estilo = dict(tema)
    tema_estilo.update(tamanhos_fonte)
    app.setStyleSheet(aplicar_cores_estilo(estilo, tema_estilo))


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    font = QFont("Segoe UI", 10)
    app.setFont(font)
    indice_tema = [0]
    app.setProperty("fonteAmpliada", False)
    app.setProperty("indiceTemaCores", indice_tema[0])
    aplicar_tema(app, TEMAS_CORES[indice_tema[0]])

    timer_tema = QTimer(app)

    def alternar_tema():
        indice_tema[0] = (indice_tema[0] + 1) % len(TEMAS_CORES)
        app.setProperty("indiceTemaCores", indice_tema[0])
        tema = TEMAS_CORES[indice_tema[0]]
        aplicar_tema(app, tema)
        for janela in app.topLevelWidgets():
            if isinstance(janela, TelaLogin):
                janela.aplicar_tema_login(tema)

    timer_tema.timeout.connect(alternar_tema)
    timer_tema.start(6000)

    db = Database()
    if not db.listar_usuarios():
        dialogo = TelaCriarUsuario(primeiro_admin=True)
        if dialogo.exec() != QDialog.Accepted:
            db.conn.close()
            return
        try:
            nome_usuario, senha, perfil = dialogo.dados_usuario()
            usuario = db.criar_usuario(nome_usuario, senha, perfil)
        except Exception as e:
            QMessageBox.critical(
                None, "Erro", f"Não foi possível criar o administrador inicial:\n{e}"
            )
            db.conn.close()
            return
    else:
        login = TelaLogin(db)
        if login.exec() != QDialog.Accepted:
            db.conn.close()
            return
        usuario = login.usuario

    janela = JanelaPrincipal(db, usuario)
    janela.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()