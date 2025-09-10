from __future__ import annotations

import os
import pandas as pd
from decimal import Decimal, ROUND_HALF_UP
from datetime import datetime

COL_VALOR = 0
COL_NATUREZA = 1
COL_CODREDUZIDO = 2
COL_DEBITO = 3
COL_CREDITO = 4
COL_COD_HIST = 5
COL_COMP_HIST = 6
COL_DATA = 7
COL_CC = 8
COL_PROJ = 9


def is_empty(v) -> bool:
    return pd.isna(v) or str(v).strip() == ""


def fmt_proj(v) -> str:
    if is_empty(v):
        return ""

    s = str(v).strip()

    s = s.replace(",", ".").strip()

    if s.endswith(".0"):
        s = s[:-2]

    if "." in s:
        parts = s.split(".")
        left_raw = parts[0]
        right_raw = parts[1] if len(parts) > 1 else ""

        left = "".join(ch for ch in left_raw if ch.isdigit())
        right = "".join(ch for ch in right_raw if ch.isdigit())

        if left == "" and right == "":
            return ""

        left = left.zfill(2)[:2]
        right = (right + "0")[:2]
        return f"{left}{right}"
    else:
        digits = "".join(ch for ch in s if ch.isdigit())
        if digits == "":
            return ""
        return digits.zfill(4)


def fmt_int(v) -> str:
    if is_empty(v):
        return ""
    try:
        d = Decimal(str(v)).to_integral_value(rounding=ROUND_HALF_UP)
        return str(d)
    except Exception:
        return str(int(float(v)))


def fmt_money(v) -> str:
    if is_empty(v):
        return ""
    s = str(v).strip()
    s = s.replace(".", "").replace(",", ".") if ("," in s and "." in s) else s.replace(",", ".")
    try:
        d = Decimal(s).quantize(Decimal("0.00"), rounding=ROUND_HALF_UP)
        return f"{d}"
    except Exception:
        return str(v).strip()


def fmt_str(v) -> str:
    return "" if is_empty(v) else str(v)


def fmt_date_yyyymmdd(v) -> str:
    if is_empty(v):
        return ""
    if isinstance(v, (pd.Timestamp, datetime)):
        dt = v.to_pydatetime() if isinstance(v, pd.Timestamp) else v
    else:
        dt = pd.to_datetime(v, dayfirst=False, errors="coerce")
        if pd.isna(dt):
            return ""
        dt = dt.to_pydatetime()
    return dt.strftime("%Y%m%d")


def fmt_date_yyyymm(v) -> str:
    s = fmt_date_yyyymmdd(v)
    return s[:6] if s else ""


class TransformadorPlanilha:
    def __init__(self, arquivo_excel: str, codigo_lote: str, documento_contabil: str, pasta_destino=None):
        self.arquivo_excel = arquivo_excel
        self.codigo_lote = str(codigo_lote).strip()
        self.documento_contabil = str(documento_contabil).strip()
        self.df: pd.DataFrame | None = None
        self.data_base = ""
        self.competencia = ""
        self.pasta_destino = pasta_destino

    def carregar_planilha(self):
        try:
            self.df = pd.read_excel(self.arquivo_excel, header=0, dtype=str)
            col_data = pd.to_datetime(self.df.iloc[:, COL_DATA], dayfirst=False, errors="coerce")
            if col_data.isna().all():
                raise ValueError("Não consegui interpretar a coluna de Data (coluna H).")
            self.data_base = col_data.max().strftime("%Y%m%d")
            self.competencia = col_data.max().strftime("%Y%m%d")
        except Exception as e:
            raise Exception(f"Erro ao carregar planilha {os.path.basename(self.arquivo_excel)}: {str(e)}")

    def _header_inicial(self) -> str:
        return (
            "[CT_LOTES]\n"
            "@SERVICO=I\n"
            "Empresa=1\n"
            f"CODIGO={self.codigo_lote}\n"
            f"NOME={self.documento_contabil}\n"
            f"DATA={self.data_base}\n"
            f"COMPETENCIA={self.competencia}\n"
            "SITUACAO=1\n"
            "ORIGEM=1\n\n"
            "[CT_DOCUMENTOS]\n"
            "@SERVICO=I\n"
            "EMPRESA=1\n"
            "FILIAL=1\n"
            "LOTE=@CT_LOTES@\n"
            f"DATA={self.data_base}\n"
            f"COMPETENCIA={self.competencia}\n"
        )

    def _footer_lotes_final(self) -> str:
        return (
            "\n[CT_LOTES]\n"
            "@SERVICO=A\n"
            "*EMPRESA=1\n"
            f"*CODIGO={self.codigo_lote}\n"
            "SITUACAO=4\n"
        )

    def _linha_para_blocos(self, row: pd.Series) -> str:
        valor = fmt_money(row.iloc[COL_VALOR])
        natureza = fmt_str(row.iloc[COL_NATUREZA])
        conta = fmt_int(row.iloc[COL_CODREDUZIDO])
        debito = fmt_int(row.iloc[COL_DEBITO])
        credito = fmt_int(row.iloc[COL_CREDITO])
        cod_hist = fmt_int(row.iloc[COL_COD_HIST])
        comp_hist = fmt_str(row.iloc[COL_COMP_HIST])
        data_ = row.iloc[COL_DATA]
        data_em_yyyymmdd = fmt_date_yyyymmdd(data_)
        cc = fmt_str(row.iloc[COL_CC])
        proj = fmt_proj(row.iloc[COL_PROJ]) if COL_PROJ < len(row) else ""

        conta_txt = f"@CODIGOREDUZIDO, VERSAO({conta}, 4)" if conta else ""
        contadebito_txt = f"@CODIGOREDUZIDO, VERSAO({debito}, 4)" if debito else ""
        contacredito_txt = f"@CODIGOREDUZIDO, VERSAO({credito}, 4)" if credito else ""
        projeto_txt = f"@CODIGOREDUZIDO({proj})" if proj else ""

        historico_txt = f"@CODIGO({cod_hist})" if cod_hist else ""

        bloco = (
            "[CT_LANCAMENTOS]\n"
            "@SERVICO=I\n"
            "EMPRESA=1\n"
            "FILIAL=1\n"
            "LOTE=@CT_LOTES@\n"
            "DOCUMENTO=@CT_DOCUMENTOS@\n"
            f"DATA={data_em_yyyymmdd}\n"
            f"COMPETENCIA={data_em_yyyymmdd}\n"
            f"DOCUMENTOCONTABIL={self.documento_contabil}\n"
            f"CONTA={conta_txt}\n"
            f"CONTADEBITO={contadebito_txt}\n"
            f"CONTACREDITO={contacredito_txt}\n"
            f"HISTORICO={historico_txt}\n"
            f"COMPLEMENTO={comp_hist}\n"
            f"VALOR={valor}\n"
            f"NATUREZA={natureza}\n"
            "LANCAMENTOGERADO=N\n"
            "CONCILIADO=N\n"
            f"DATAVENCIMENTO={data_em_yyyymmdd}\n"
            "MOEDA=3\n"
            "K_CODAGREGADO=\n"
        )

        if cc:
            bloco += (
                "\n[CT_LANCAMENTOCC]\n"
                "@SERVICO=I\n"
                "DOCUMENTO=@CT_DOCUMENTOS@\n"
                "LANCAMENTO=@CT_LANCAMENTOS@\n"
                f"CENTROCUSTO=@ESTRUTURA({cc})\n"
                "PERCENTUAL=100\n"
                f"VALOR={valor}\n"
                f"NATUREZA={natureza}\n"
                f"PROJETO={projeto_txt}\n"
            )

        bloco += (
            "\n[CT_LANCAMENTOS]\n"
            "@SERVICO=V\n"
            "*HANDLE=@CT_LANCAMENTOS@\n"
        )
        return bloco

    def gerar_arquivo(self) -> str:
        if self.df is None:
            self.carregar_planilha()

        nome_arquivo = f"{self.documento_contabil}.bmq"

        if self.pasta_destino:
            caminho_completo = os.path.join(self.pasta_destino, nome_arquivo)
        else:
            caminho_completo = nome_arquivo

        with open(caminho_completo, "w", encoding="utf-8") as f:
            f.write(self._header_inicial())
            f.write("\n")

            for _, row in self.df.iterrows():
                f.write(self._linha_para_blocos(row))
                f.write("\n")

            f.write(self._footer_lotes_final())

        return caminho_completo
