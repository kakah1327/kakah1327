#!/usr/bin/env python3
"""
processar_indicadores.py - v4.4.0

Prepara a base de disparo individual de indicadores. NÃO envia nada:
o envio é feito depois pelo Power Automate, lendo a tabela `tblDisparos`
do arquivo Saida_PowerAutomate_ATUAL.xlsx.

Fluxo:
 1. Localiza em Downloads o data.xlsx / data (n).xlsx válido mais recente.
 2. Seleciona a competência (--competencia nov/2026 ou a mais recente).
 3. Remove linhas "Total" e cruza cada operador com a COLAB_CONSOLIDADA
    por nome normalizado + grupo.
 4. Aplica as metas (metas.xlsx) por visão + indicador + competência,
    respeitando "maior é melhor" / "menor é melhor".
 5. Classifica: BOM_RESULTADO / ATENCAO / REQUER_ATUACAO.
 6. Gera HTML do e-mail, Adaptive Card 1.4, chaves SHA-256 e marca o piloto.
 7. Grava as abas Resumo_Disparo, Resultado_Indicadores, Saida_PowerAutomate,
    Inconsistencias, Auditoria e Auditoria_Vinculos.

Uso (PowerShell / VS Code):
    python processar_indicadores.py --competencia nov/2026
    python processar_indicadores.py --competencia nov/2026 --piloto-chaves CH1,CH2,CH3,CH4,CH5

Regras assumidas (ajuste aqui se a regra de negócio for outra):
 - Resultado igual à meta conta como ATINGIDA.
 - Indicador sem resultado ou sem meta não entra na avaliação.
 - Pessoa sem nenhum indicador avaliado é BLOQUEADA (não recebe disparo).
 - Operador sem supervisor recebe o próprio resultado; supervisor não é notificado.
 - E-mail do supervisor: coluna própria, se existir; senão, localizado pelo NOME do
   supervisor na COLAB (vigente primeiro). Nome com mais de um e-mail = não notifica.
 - Meta do mês; se vazia, coluna "Meta padrão".
 - "% Aderência" casa com "Aderência" (ver DE_PARA_INDICADORES).
 - Escopo: GRUPOS_ESCOPO (inclui TOP CLASS). Minhas Solicitações continua bloqueado.
 - Só não recebe quem tem CARGO de supervisão no próprio cadastro (CARGOS_SUPERVISAO).
"""
from __future__ import annotations

import argparse
import calendar
import hashlib
import html
import json
import logging
import math
import os
import re
import shutil
import sys
import tempfile
import time
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime, time as dtime, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

VERSAO = "4.4.0"

# ---------------------------------------------------------------------------
# CONFIGURAÇÃO
# ---------------------------------------------------------------------------
# Pasta do SharePoint sincronizada pelo OneDrive. Pode ser trocada com
# --raiz-sharepoint ou com a variável de ambiente IND_RAIZ_SHAREPOINT.
RAIZ_SHAREPOINT_PADRAO = (
    Path.home() / "Telefonica" / "Canal de Demandas - Aceleração TOP - Documentos"
)
SUBPASTA_BASES = Path("Central_de_Reports") / "Bases"
SUBPASTA_SAIDA = Path("Central_de_Reports") / "Saidas" / "Saidas_Indicadores"
PASTA_DOWNLOADS_PADRAO = Path.home() / "Downloads"

NOME_ARQUIVO_PA = "Saida_PowerAutomate_ATUAL.xlsx"
NOME_TABELA_PA = "tblDisparos"
NOME_LOG = "log_ultima_geracao.txt"
QTD_PILOTO = 5

# Grupo operacional (COLAB / exportação)  ->  nome(s) da visão na coluna "Visão" do metas.xlsx.
# Coloque o nome COMPLETO exatamente como está no metas.xlsx (acento e maiúscula não importam).
# Se o metas.xlsx usar o próprio nome do grupo como visão, ele é reconhecido automaticamente.
# A comparação é exata: "TOP" não casa com "TOP CLASS B2B" por acidente.
MAPA_GRUPO_VISAO = {
    "ATENDIMENTO SUPORTE GN CS TOP B2B": ["Suporte GN – Eficiência", "Suporte GN"],
    "FIDELIZACAO TOP FIXA B2B": ["Fidelizar Fixa – Eficiência", "Fidelizar Fixa"],
    "FIDELIZACAO TOP MOVEL B2B": ["Fidelizar Móvel – Eficiência", "Fidelizar Móvel"],
    "MINHAS SOLICITACOES B2B": ["Minhas Solicitações – Resultado", "Minhas Solicitações"],
    "TOP CLASS B2B": ["TOP – Eficiência", "TOP"],
    "TOP CONVERGENTE B2B": ["TOP – Eficiência", "TOP"],
    "CHAT B2B": ["Chat B2B – Eficiência", "Chat"],
}

# Grupos no escopo do disparo. Qualquer outro grupo (ex.: MISSAO CRITICA) é processado
# só para auditoria e fica BLOQUEADO com GRUPO_FORA_DO_ESCOPO.
# (O piloto usa uma amostra de 5 pessoas; o escopo total é este.)
GRUPOS_ESCOPO = {
    "ATENDIMENTO SUPORTE GN CS TOP B2B",
    "CHAT B2B",
    "FIDELIZACAO TOP FIXA B2B",
    "FIDELIZACAO TOP MOVEL B2B",
    "TOP CLASS B2B",
    "TOP CONVERGENTE B2B",
}

# Cargos (coluna CARGO da COLAB) que representam supervisão. Só quem tem um destes
# cargos no PRÓPRIO cadastro fica SUPERVISOR_NAO_RECEBE. A comparação é exata
# (sem acento e sem diferença de maiúscula). Confira a aba Cargos_COLAB depois de rodar:
# ela lista todos os cargos distintos e marca os que têm "SUPERV" mas não estão aqui.
CARGOS_SUPERVISAO = [
    "SUPERVISOR",
    "SUPERVISORA",
    "SUPERVISOR DE ATENDIMENTO",
    "SUPERVISOR DE OPERACOES",
    "SUPERVISOR OPERACIONAL",
]

# Grupos bloqueados com motivo específico (também ficam fora do disparo).
GRUPOS_BLOQUEADOS = {
    "MINHAS SOLICITACOES B2B": "GRUPO_BLOQUEADO_MINHAS_SOLICITACOES "
                               "(indicadores não batem com as colunas da exportação)",
}

# De-para de indicadores: nome na exportação -> nome no metas.xlsx.
# "%", parênteses e acentos já são ignorados automaticamente
# ("% Aderência" casa com "Aderência", "% Pausa" com "Pausa").
# Use este dicionário só para nomes realmente diferentes.
DE_PARA_INDICADORES = {
    "% ADERENCIA": "ADERENCIA",
    "% PAUSA": "PAUSA",
    "TMT EM SEGUNDOS": "TMT",
}

# Nomes aceitos para cada coluna (comparação sem acento, espaço ou pontuação).
ALIAS_EXPORT = {
    "MES": ["Mês", "Mes", "Competência", "Competencia", "Mês/Ano", "Mes Referencia"],
    "GRUPO": ["Grupo", "Célula", "Celula", "Equipe"],
    "OPERADOR": ["Operador", "Nome Operador", "Colaborador", "Nome"],
}
ALIAS_COLAB = {
    "NOME": ["NOME", "Nome Colaborador", "Colaborador", "Operador", "Nome Completo"],
    "MATRICULA": ["MATRICULA", "Matrícula", "RE", "Registro", "ID Colaborador"],
    "EMAIL": ["EMAIL", "E-mail", "Email Colaborador", "Email Operador", "E-mail Colaborador"],
    "GRUPO": ["GRUPO", "Célula", "Celula", "Equipe"],
}
ALIAS_COLAB_OPCIONAL = {
    "SUPERVISOR": ["SUPERVISOR", "Nome Supervisor", "Líder", "Lider", "Gestor"],
    "EMAIL_SUPERVISOR": ["EMAIL_SUPERVISOR", "E-mail Supervisor", "Email Supervisor",
                         "Email Lider", "E-mail Líder", "Email Gestor"],
    "INICIO": ["Início Vigência", "Inicio Vigencia", "Data Início", "Data Inicio",
               "Dt Inicio", "Vigência Início", "Data Admissão", "Data Admissao"],
    "FIM": ["Fim Vigência", "Fim Vigencia", "Data Fim", "Dt Fim", "Vigência Fim",
            "Data Desligamento"],
    "STATUS": ["Status", "Situação", "Situacao"],
    "CARGO": ["CARGO", "Cargo Colaborador", "Função", "Funcao", "Descrição Cargo",
              "Descricao Cargo", "Desc Cargo"],
}
ALIAS_METAS = {
    "VISAO": ["Visão", "Visao", "Grupo", "Célula", "Celula"],
    "INDICADOR": ["Indicador", "KPI"],
    "DIRECAO": ["Direção", "Direcao", "Sentido", "Melhor"],
}
ALIAS_METAS_OPCIONAL = {
    "UNIDADE": ["Unidade", "Formato"],
    "COMPETENCIA": ["Competência", "Competencia", "Mês", "Mes"],
    "META": ["Meta", "Valor Meta"],
    "META_PADRAO": ["Meta padrão", "Meta Padrao", "Meta Default", "Meta Geral"],
}
# Colunas da exportação que nunca são indicador.
NAO_INDICADORES = {
    "MATRICULA", "RE", "SUPERVISOR", "COORDENADOR", "GERENTE", "EMAIL", "SITE",
    "TURNO", "LOGIN", "ID", "CPF", "SEGMENTO", "OPERACAO",
}
STATUS_COLAB_INATIVO = {"DESLIGADO", "INATIVO", "DEMITIDO"}

COLUNAS_PA = [
    "CHAVE_DISPARO", "COMPETENCIA", "GRUPO", "NOME_OPERADOR", "EMAIL_OPERADOR",
    "NOME_SUPERVISOR", "EMAIL_SUPERVISOR", "NOTIFICAR_SUPERVISOR", "CLASSIFICACAO",
    "QTD_AVALIADOS", "QTD_ATINGIDOS", "QTD_NAO_ATINGIDOS", "PERC_METAS_ATINGIDAS",
    "STATUS_PROCESSAMENTO", "ASSUNTO_EMAIL",
    "CORPO_EMAIL_HTML", "CARTAO_TEAMS_JSON", "PILOTO",
]
LIMITE_CELULA_EXCEL = 32767
LIMITE_CARTAO_TEAMS = 28000
COR_VIVO = "#660099"

MESES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]
MESES_INGLES = {"feb": 2, "apr": 4, "may": 5, "aug": 8, "sep": 9, "oct": 10, "dec": 12}
RE_EMAIL = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
RE_EXPORT = re.compile(r"^data(?: ?\(\d+\))?\.xlsx$", re.IGNORECASE)

log = logging.getLogger("indicadores")


class ErroEntrada(Exception):
    """Erro de entrada que interrompe a execução com mensagem clara."""


# ---------------------------------------------------------------------------
# NORMALIZAÇÃO
# ---------------------------------------------------------------------------
def vazio(v) -> bool:
    if v is None:
        return True
    if isinstance(v, str):
        return v.strip().upper() in ("", "-", "--", "N/A", "#N/D", "#N/A", "NAN", "NONE")
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def norm(v) -> str:
    """Maiúsculas, sem acento e com espaços simples."""
    if vazio(v):
        return ""
    s = unicodedata.normalize("NFKD", str(v))
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[\u2012\u2013\u2014\u2015\u2212]", "-", s)  # travessões viram "-"
    return re.sub(r"\s+", " ", s).strip().upper()


def norm_coluna(v) -> str:
    return re.sub(r"[^A-Z0-9]", "", norm(v))


_DE_PARA_IND_N = None


def norm_indicador(v) -> str:
    """'% Aderência' -> 'ADERENCIA'; aplica DE_PARA_INDICADORES."""
    global _DE_PARA_IND_N
    if _DE_PARA_IND_N is None:
        _DE_PARA_IND_N = {_limpar_ind(k): _limpar_ind(v) for k, v in DE_PARA_INDICADORES.items()}
    n = _limpar_ind(v)
    return _DE_PARA_IND_N.get(n, n)


def _limpar_ind(v) -> str:
    s = norm(v).replace("%", " ")
    s = re.sub(r"[()\[\]_\-]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    s = re.sub(r"^(PERCENTUAL|PERC|PCT)( DE)? ", "", s)   # "Percentual ABS" -> "ABS"
    return s


def nome_indica_pct(nome) -> bool:
    n = norm(nome)
    return "%" in str(nome or "") or bool(re.match(r"^(PERCENTUAL|PERC|PCT)\b", n))


def texto(v) -> str:
    return "" if vazio(v) else re.sub(r"\s+", " ", str(v)).strip()


def limpar_matricula(v) -> str:
    s = texto(v)
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s


def email_valido(v) -> bool:
    return bool(RE_EMAIL.match(texto(v)))


def sha256(*partes) -> str:
    return hashlib.sha256("|".join(str(p) for p in partes).encode("utf-8")).hexdigest()


# ---------------------------------------------------------------------------
# COMPETÊNCIA, NÚMEROS E DATAS
# ---------------------------------------------------------------------------
def _mes_por_nome(txt: str):
    t = norm(txt).lower()[:3]
    if t in MESES:
        return MESES.index(t) + 1
    return MESES_INGLES.get(t)


def competencia_de(v):
    """Converte valores como nov/2026, 2026-11, 11/2026, datas e seriais em (ano, mês)."""
    if vazio(v) or isinstance(v, bool):
        return None
    if isinstance(v, (datetime, date)):
        return (v.year, v.month)
    if isinstance(v, (int, float)):
        if 20000 < v < 80000:  # serial de data do Excel
            d = datetime(1899, 12, 30) + timedelta(days=float(v))
            return (d.year, d.month)
        return None
    s = str(v).strip().lower()
    s = re.sub(r"^meta\s*[-:]?\s*", "", s)  # cabeçalho "Meta nov/26"
    m = re.match(r"^(\d{4})[-/.](\d{1,2})(?:[-/.]\d{1,2})?(?:[ t].*)?$", s)
    if m:
        ano, mes = int(m[1]), int(m[2])
    else:
        m = re.match(r"^(?:\d{1,2}[-/.])?(\d{1,2})[-/.](\d{4})(?: .*)?$", s)
        if m:
            mes, ano = int(m[1]), int(m[2])
        else:
            m = re.match(r"^([a-zà-ÿç]+)\.?\s*(?:de\s+)?[-/.\s]?\s*(\d{2}|\d{4})$", s)
            if not m:
                return None
            mes = _mes_por_nome(m[1])
            if mes is None:
                return None
            ano = int(m[2])
            ano = ano + 2000 if ano < 100 else ano
    if not (1 <= mes <= 12 and 2000 <= ano <= 2100):
        return None
    return (ano, mes)


def texto_competencia(c) -> str:
    return f"{MESES[c[1] - 1]}/{c[0]}"


def para_numero(v):
    """Retorna (valor, eh_tempo). Aceita 85,3% / 0.853 / 00:05:30 / time / timedelta."""
    if vazio(v) or isinstance(v, bool):
        return None, False
    if isinstance(v, timedelta):
        return v.total_seconds(), True
    if isinstance(v, dtime):
        return v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6, True
    if isinstance(v, datetime):
        # Duração > 24h que o Excel guarda como data em 1899/1900.
        if v.year in (1899, 1900):
            return (v - datetime(1899, 12, 30)).total_seconds(), True
        return None, False
    if isinstance(v, date):
        return None, False
    if isinstance(v, (int, float)):
        n = float(v)
        return (None, False) if math.isnan(n) or math.isinf(n) else (n, False)
    s = str(v).strip()
    m = re.match(r"^(-?)(\d{1,3}):(\d{2})(?::(\d{2}))?$", s)
    if m:
        seg = int(m[2]) * 3600 + int(m[3]) * 60 + int(m[4] or 0)
        return (-seg if m[1] else seg), True
    pct = s.endswith("%")
    s = s.replace("%", "").replace("R$", "").replace(" ", "").replace(" ", "")
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        n = float(s)
    except ValueError:
        return None, False
    if math.isnan(n) or math.isinf(n):
        return None, False
    return (n / 100 if pct else n), False


def para_data(v):
    if vazio(v):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return (datetime(1899, 12, 30) + timedelta(days=float(v))).date()
    s = str(v).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S",
                "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def tipo_unidade(unidade, eh_tempo: bool, nome_indicador="") -> str:
    bruto = str(unidade or "")
    n = norm(unidade)
    if "%" in bruto or n in ("PERCENTUAL", "PERCENTAGEM", "PORCENTAGEM", "PCT"):
        return "PCT"
    if eh_tempo or n in ("SEG", "SEGUNDOS", "S", "TEMPO", "HH:MM:SS"):
        return "TEMPO"
    if not n and nome_indica_pct(nome_indicador):
        return "PCT"  # unidade vazia, mas o nome é "% Aderência"
    return "NUM"


def ajustar_pct(n):
    """Meta digitada como 85 em vez de 0,85: converte para fração."""
    if n is not None and abs(n) > 1.5:
        return n / 100, True
    return n, False


def fmt_num(n: float, casas: int = 2) -> str:
    s = f"{n:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    if "," in s:
        s = s.rstrip("0").rstrip(",")
    return s


def formatar(n, tipo: str) -> str:
    if n is None:
        return "—"
    if tipo == "PCT":
        return fmt_num(n * 100, 1) + "%"
    if tipo == "TEMPO":
        sinal = "-" if n < 0 else ""
        h, resto = divmod(int(round(abs(n))), 3600)
        m, s = divmod(resto, 60)
        return f"{sinal}{h:02d}:{m:02d}:{s:02d}"
    return fmt_num(n)


def formatar_diferenca(n, tipo: str) -> str:
    if n is None:
        return "—"
    sinal = "+" if n > 0 else "-" if n < 0 else ""
    if tipo == "PCT":
        return f"{sinal}{fmt_num(abs(n) * 100, 1)} p.p."
    return sinal + formatar(abs(n), tipo)


def direcao_de(v):
    n = norm(v)
    if "MAIOR" in n or "ACIMA" in n or n in (">", ">=", "↑", "+"):
        return "MAIOR"
    if "MENOR" in n or "ABAIXO" in n or n in ("<", "<=", "↓", "-"):
        return "MENOR"
    return None


# ---------------------------------------------------------------------------
# LEITURA DE ARQUIVOS
# ---------------------------------------------------------------------------
def achar_coluna(df, aliases, rotulo, origem, obrigatoria=True):
    mapa = {norm_coluna(c): c for c in df.columns}
    for a in aliases:
        if norm_coluna(a) in mapa:
            return mapa[norm_coluna(a)]
    if obrigatoria:
        raise ErroEntrada(
            f"{origem}: coluna '{rotulo}' não encontrada. Nomes aceitos: {aliases}. "
            f"Colunas do arquivo: {[str(c) for c in df.columns]}"
        )
    return None


def ler_excel_com_cabecalho(caminho: Path, obrigatorias: dict):
    """Procura, nas 20 primeiras linhas de cada aba, a linha de cabeçalho."""
    with pd.ExcelFile(caminho, engine="openpyxl") as xls:
        for aba in xls.sheet_names:
            bruto = pd.read_excel(xls, sheet_name=aba, header=None, nrows=20, dtype=object)
            for i, linha in bruto.iterrows():
                nomes = {norm_coluna(x) for x in linha if not vazio(x)}
                if all(any(norm_coluna(a) in nomes for a in als) for als in obrigatorias.values()):
                    df = pd.read_excel(xls, sheet_name=aba, header=i, dtype=object)
                    df.columns = [c if isinstance(c, (datetime, date)) else str(c).strip()
                                  for c in df.columns]
                    return df, aba, int(i) + 1
    raise ErroEntrada(
        f"{caminho.name}: nenhuma aba tem as colunas {list(obrigatorias)} nas 20 primeiras linhas."
    )


def ler_csv(caminho: Path) -> pd.DataFrame:
    ultimo = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            df = pd.read_csv(caminho, sep=None, engine="python", dtype=object, encoding=enc)
            df.columns = [str(c).strip() for c in df.columns]
            return df
        except UnicodeDecodeError as e:
            ultimo = e
    raise ErroEntrada(f"{caminho.name}: não consegui ler o CSV ({ultimo}).")


def arquivo_estavel(p: Path, espera: float = 1.0) -> bool:
    """Evita ler arquivo que ainda está sendo baixado/sincronizado."""
    try:
        t1 = p.stat().st_size
        time.sleep(espera)
        t2 = p.stat().st_size
        if t1 != t2 or t2 == 0:
            return False
        with p.open("rb"):
            pass
        return True
    except OSError:
        return False


def localizar_exportacao(pasta: Path, arquivo_forcado, espera: float):
    rejeitados = []
    if arquivo_forcado:
        candidatos = [Path(arquivo_forcado)]
    else:
        if not pasta.is_dir():
            raise ErroEntrada(f"Pasta de downloads não encontrada: {pasta}")
        candidatos = sorted(
            (p for p in pasta.iterdir() if p.is_file() and RE_EXPORT.match(p.name)),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
    if not candidatos:
        raise ErroEntrada(f"Nenhum data.xlsx / data (n).xlsx em {pasta}.")
    for p in candidatos:
        if not p.exists():
            rejeitados.append(f"{p.name}: não existe")
            continue
        if not arquivo_estavel(p, espera):
            rejeitados.append(f"{p.name}: arquivo em uso ou ainda baixando")
            continue
        try:
            df, aba, linha_cab = ler_excel_com_cabecalho(p, ALIAS_EXPORT)
        except Exception as e:  # noqa: BLE001 - arquivo de terceiros, qualquer falha rejeita
            rejeitados.append(f"{p.name}: {e}")
            continue
        return p, df, aba, linha_cab, rejeitados
    raise ErroEntrada("Nenhuma exportação válida. Motivos: " + " | ".join(rejeitados))


def localizar_base(raiz: Path, forcado, nomes: list[str], rotulo: str) -> Path:
    if forcado:
        p = Path(forcado)
        if not p.is_file():
            raise ErroEntrada(f"{rotulo} não encontrado: {p}")
        return p
    alvo = {n.lower() for n in nomes}
    pasta_bases = raiz / SUBPASTA_BASES
    achados = []
    if pasta_bases.is_dir():
        achados = [p for p in pasta_bases.iterdir() if p.is_file() and p.name.lower() in alvo]
    if not achados and (raiz / "Central_de_Reports").is_dir():
        achados = [p for p in (raiz / "Central_de_Reports").rglob("*")
                   if p.is_file() and p.name.lower() in alvo]
    if not achados:
        raise ErroEntrada(
            f"{rotulo} não encontrado em {pasta_bases} (nomes aceitos: {nomes}). "
            f"Use --{'colab' if 'COLAB' in rotulo else 'metas'} para informar o caminho."
        )
    return max(achados, key=lambda p: p.stat().st_mtime)


# ---------------------------------------------------------------------------
# COLAB
# ---------------------------------------------------------------------------
def ler_colab(caminho: Path, comp) -> pd.DataFrame:
    if caminho.suffix.lower() == ".csv":
        bruto = ler_csv(caminho)
    else:
        bruto, _, _ = ler_excel_com_cabecalho(caminho, {"NOME": ALIAS_COLAB["NOME"],
                                                        "GRUPO": ALIAS_COLAB["GRUPO"]})
    col = {k: achar_coluna(bruto, v, k, caminho.name) for k, v in ALIAS_COLAB.items()}
    col.update({k: achar_coluna(bruto, v, k, caminho.name, obrigatoria=False)
                for k, v in ALIAS_COLAB_OPCIONAL.items()})

    def pega(chave, i):
        c = col[chave]
        return None if c is None else bruto.at[i, c]

    primeiro = date(comp[0], comp[1], 1)
    ultimo = date(comp[0], comp[1], calendar.monthrange(comp[0], comp[1])[1])
    registros = []
    for i in bruto.index:
        nome = texto(pega("NOME", i))
        if not nome:
            continue
        inicio, fim = para_data(pega("INICIO", i)), para_data(pega("FIM", i))
        status = norm(pega("STATUS", i))
        if col["INICIO"] is None and col["FIM"] is None:
            vigente = status not in STATUS_COLAB_INATIVO
        else:
            vigente = (inicio is None or inicio <= ultimo) and (fim is None or fim >= primeiro)
        registros.append({
            "LINHA": int(i) + 2,
            "NOME": nome,
            "NOME_N": norm(nome),
            "MATRICULA": limpar_matricula(pega("MATRICULA", i)),
            "EMAIL": texto(pega("EMAIL", i)).lower(),
            "GRUPO": texto(pega("GRUPO", i)),
            "GRUPO_N": norm(pega("GRUPO", i)),
            "SUPERVISOR": texto(pega("SUPERVISOR", i)),
            "EMAIL_SUPERVISOR": texto(pega("EMAIL_SUPERVISOR", i)).lower(),
            "INICIO": inicio,
            "VIGENTE": vigente,
            "CARGO": texto(pega("CARGO", i)),
            "CARGO_N": norm(pega("CARGO", i)),
        })
    df = pd.DataFrame(registros)
    if df.empty:
        raise ErroEntrada(f"{caminho.name}: nenhuma linha com nome preenchido.")
    return df


def ordenar_registros(df: pd.DataFrame) -> pd.DataFrame:
    """Preferência: e-mail válido, supervisor preenchido, vigência mais recente."""
    return df.assign(
        _ev=df["EMAIL"].map(email_valido),
        _sup=df["SUPERVISOR"].map(bool),
        _ini=df["INICIO"].map(lambda d: d or date.min),
    ).sort_values(["_ev", "_sup", "_ini"], ascending=False)


def vincular(nome_n: str, grupo_n: str, vig: pd.DataFrame, emails_por_nome: dict) -> dict:
    """Cruza um operador com a COLAB vigente por nome normalizado + grupo."""
    r = {"VINCULO": "", "MATRICULA": "", "EMAIL": "", "SUPERVISOR": "", "EMAIL_SUPERVISOR": "",
         "ORIGEM_EMAIL": "", "ORIGEM_SUPERVISOR": "", "ORIGEM_EMAIL_SUPERVISOR": "",
         "CARGO": "", "CARGO_N": "",
         "CANDIDATOS_MESMO_GRUPO": 0,
         "GRUPOS_ENCONTRADOS": "", "MOTIVOS": []}
    cands = vig[vig["NOME_N"] == nome_n]
    mesmo = cands[cands["GRUPO_N"] == grupo_n]
    r["GRUPOS_ENCONTRADOS"] = "; ".join(sorted(set(cands["GRUPO"])))
    mats = sorted({m for m in mesmo["MATRICULA"] if m})
    r["CANDIDATOS_MESMO_GRUPO"] = len(mats)

    if mesmo.empty:
        r["VINCULO"] = "GRUPO_DIVERGENTE" if not cands.empty else "NAO_LOCALIZADO_COLAB"
        r["MOTIVOS"].append(r["VINCULO"])
        return r
    if not mats:
        r["VINCULO"] = "CADASTRO_SEM_MATRICULA"
        r["MOTIVOS"].append(r["VINCULO"])
        return r
    if len(mats) > 1:
        r["VINCULO"] = "AMBIGUO"
        r["MOTIVOS"].append("AMBIGUO")
        return r

    mat = mats[0]
    escolhido = ordenar_registros(mesmo[mesmo["MATRICULA"] == mat]).iloc[0]
    outros = ordenar_registros(vig[vig["MATRICULA"] == mat])
    r["VINCULO"] = "OK"
    r["MATRICULA"] = mat
    r["CARGO"], r["CARGO_N"] = escolhido["CARGO"], escolhido["CARGO_N"]

    if email_valido(escolhido["EMAIL"]):
        r["EMAIL"], r["ORIGEM_EMAIL"] = escolhido["EMAIL"], "REGISTRO_DO_GRUPO"
    else:
        alt = outros[outros["EMAIL"].map(email_valido)]
        if not alt.empty:
            r["EMAIL"], r["ORIGEM_EMAIL"] = alt.iloc[0]["EMAIL"], "OUTRO_REGISTRO_VIGENTE"
        else:
            r["ORIGEM_EMAIL"] = "INVALIDO"
            r["MOTIVOS"].append("EMAIL_INVALIDO")

    if escolhido["SUPERVISOR"]:
        fonte, r["ORIGEM_SUPERVISOR"] = escolhido, "REGISTRO_DO_GRUPO"
    else:
        alt = outros[outros["SUPERVISOR"].map(bool)]
        fonte = alt.iloc[0] if not alt.empty else None
        r["ORIGEM_SUPERVISOR"] = "OUTRO_REGISTRO_VIGENTE" if fonte is not None else "AUSENTE"
    if fonte is not None:
        r["SUPERVISOR"] = fonte["SUPERVISOR"]
        if email_valido(fonte["EMAIL_SUPERVISOR"]):
            r["EMAIL_SUPERVISOR"] = fonte["EMAIL_SUPERVISOR"]
            r["ORIGEM_EMAIL_SUPERVISOR"] = "COLUNA_EMAIL_SUPERVISOR"
        else:
            email, origem = email_supervisor_pelo_nome(r["SUPERVISOR"], emails_por_nome)
            r["EMAIL_SUPERVISOR"], r["ORIGEM_EMAIL_SUPERVISOR"] = email, origem
    else:
        r["ORIGEM_EMAIL_SUPERVISOR"] = "SEM_SUPERVISOR"
    return r


def indexar_emails_por_nome(colab: pd.DataFrame) -> dict:
    """NOME normalizado -> (e-mails válidos em registros vigentes, e-mails válidos em todos)."""
    idx = {}
    for _, l in colab.iterrows():
        if not email_valido(l["EMAIL"]):
            continue
        vig, todos = idx.setdefault(l["NOME_N"], (set(), set()))
        todos.add(l["EMAIL"])
        if l["VIGENTE"]:
            vig.add(l["EMAIL"])
    return idx


def email_supervisor_pelo_nome(nome_supervisor: str, emails_por_nome: dict):
    """Não existe coluna de e-mail do supervisor: localiza pelo nome dele na COLAB."""
    vig, todos = emails_por_nome.get(norm(nome_supervisor), (set(), set()))
    for conjunto, origem in ((vig, "COLAB_PELO_NOME"), (todos, "COLAB_PELO_NOME_NAO_VIGENTE")):
        if len(conjunto) == 1:
            return next(iter(conjunto)), origem
        if len(conjunto) > 1:
            return "", "SUPERVISOR_AMBIGUO"
    return "", "SUPERVISOR_NAO_LOCALIZADO_NA_COLAB"


# ---------------------------------------------------------------------------
# METAS
# ---------------------------------------------------------------------------
@dataclass
class Meta:
    valor: float
    direcao: str
    tipo: str
    indicador: str
    ajustada_pct: bool


def ler_metas(caminho: Path, inconsistencias: list):
    """Retorna (metas, visoes). metas[(visao_n, indicador_n, comp)] = Meta;
    comp = None guarda a "Meta padrão", usada quando a meta do mês está vazia.
    visoes[visao_n] = nome completo como está no metas.xlsx."""
    df, _, _ = ler_excel_com_cabecalho(caminho, ALIAS_METAS)
    c = {k: achar_coluna(df, v, k, caminho.name) for k, v in ALIAS_METAS.items()}
    c.update({k: achar_coluna(df, v, k, caminho.name, obrigatoria=False)
              for k, v in ALIAS_METAS_OPCIONAL.items()})
    formato_longo = c["COMPETENCIA"] is not None and c["META"] is not None
    colunas_mes = {}
    if not formato_longo:
        for col in df.columns:
            comp = competencia_de(col)
            if comp:
                colunas_mes[col] = comp
        if not colunas_mes and c["META_PADRAO"] is None:
            raise ErroEntrada(
                f"{caminho.name}: não achei metas. Use colunas Competência + Meta, "
                f"uma coluna por mês (ex.: nov/2026) e/ou a coluna Meta padrão."
            )

    metas, conflitos, visoes = {}, set(), {}

    def registrar(visao, indicador, comp, valor_bruto, direcao, unidade, linha):
        valor, eh_tempo = para_numero(valor_bruto)
        if valor is None:
            return
        tipo = tipo_unidade(unidade, eh_tempo, indicador)
        ajust = False
        if tipo == "PCT":
            valor, ajust = ajustar_pct(valor)
        chave = (norm(visao), norm_indicador(indicador), comp)
        nova = Meta(valor, direcao, tipo, texto(indicador), ajust)
        if chave in metas and abs(metas[chave].valor - valor) > 1e-9:
            conflitos.add(chave)
            quando = texto_competencia(comp) if comp else "meta padrão"
            inconsistencias.append(_inc("META_CONFLITANTE", "ALTA", "", texto(visao),
                                        f"{texto(indicador)} ({quando}) tem metas diferentes "
                                        f"(linha {linha})."))
        metas[chave] = nova

    for i in df.index:
        visao, indicador = df.at[i, c["VISAO"]], df.at[i, c["INDICADOR"]]
        if vazio(visao) or vazio(indicador):
            continue
        visoes.setdefault(norm(visao), texto(visao))
        direcao = direcao_de(df.at[i, c["DIRECAO"]])
        unidade = df.at[i, c["UNIDADE"]] if c["UNIDADE"] else None
        if direcao is None:
            inconsistencias.append(_inc("META_SEM_DIRECAO", "ALTA", "", texto(visao),
                                        f"{texto(indicador)}: direção "
                                        f"'{texto(df.at[i, c['DIRECAO']])}' não reconhecida "
                                        f"(use 'maior é melhor' ou 'menor é melhor')."))
            continue
        if c["META_PADRAO"] is not None:
            registrar(visao, indicador, None, df.at[i, c["META_PADRAO"]], direcao, unidade, i + 2)
        if formato_longo:
            comp = competencia_de(df.at[i, c["COMPETENCIA"]])
            if comp:
                registrar(visao, indicador, comp, df.at[i, c["META"]], direcao, unidade, i + 2)
        else:
            for col, comp in colunas_mes.items():
                registrar(visao, indicador, comp, df.at[i, col], direcao, unidade, i + 2)

    for chave in conflitos:
        metas.pop(chave, None)
    return metas, visoes


def buscar_meta(metas: dict, visao_n: str, indicador, comp):
    """Meta do mês; se estiver vazia, a Meta padrão. Retorna (Meta|None, origem)."""
    ind = norm_indicador(indicador)
    if (visao_n, ind, comp) in metas:
        return metas[(visao_n, ind, comp)], "META_DO_MES"
    if (visao_n, ind, None) in metas:
        return metas[(visao_n, ind, None)], "META_PADRAO"
    return None, ""


# ---------------------------------------------------------------------------
# HTML E CARTÃO
# ---------------------------------------------------------------------------
TEXTO_CLASSIFICACAO = {
    "BOM_RESULTADO": ("Bom resultado", "#1e7e34", "Good",
                      "Você atingiu todas as metas avaliadas. Continue assim!"),
    "ATENCAO": ("Atenção", "#b8860b", "Warning",
                "Você atingiu parte das metas. Veja abaixo onde dá para evoluir."),
    "REQUER_ATUACAO": ("Requer atuação", "#c82333", "Attention",
                       "Nenhuma meta avaliada foi atingida. Converse com sua liderança "
                       "para montar um plano de ação."),
}
TEXTO_STATUS = {
    "ATINGIDA": "Atingida",
    "NAO_ATINGIDA": "Não atingida",
    "SEM_RESULTADO": "Sem resultado",
    "SEM_META": "Sem meta",
}


def orientacao(status, direcao, diferenca, tipo) -> str:
    if status == "ATINGIDA":
        return "Meta atingida. Mantenha a consistência."
    if status == "NAO_ATINGIDA":
        falta = formatar_diferenca(abs(diferenca), tipo).lstrip("+")
        if direcao == "MAIOR":
            return f"Faltaram {falta} para a meta. Combine um plano de ação com sua liderança."
        return f"Ficou {falta} acima do limite. Combine um plano de ação com sua liderança."
    if status == "SEM_RESULTADO":
        return "Sem resultado no período; não entra na avaliação."
    return "Sem meta cadastrada para o seu grupo; não entra na avaliação."


def contagem_metas(linhas):
    """(avaliados, atingidos, não atingidos, % atingidas)."""
    av = sum(1 for l in linhas if l["STATUS"] in ("ATINGIDA", "NAO_ATINGIDA"))
    at = sum(1 for l in linhas if l["STATUS"] == "ATINGIDA")
    return av, at, av - at, (round(at / av * 100, 1) if av else None)


def texto_contagem(linhas) -> str:
    av, at, nat, pct = contagem_metas(linhas)
    return (f"Indicadores avaliados: {av} | Atingiu a meta: {at} | Não atingiu: {nat} | "
            f"Metas atingidas: {fmt_num(pct, 1)}%")


def montar_html(nome, comp_txt, grupo, classificacao, linhas) -> str:
    rotulo, cor, _, frase = TEXTO_CLASSIFICACAO[classificacao]
    av, at, nat, pct = contagem_metas(linhas)
    caixa = 'style="flex:1;padding:10px;border:1px solid #e5e5e5;border-radius:8px;text-align:center;"'
    resumo_metas = (
        f'<table style="width:100%;border-collapse:separate;border-spacing:6px;margin:8px 0;">'
        f"<tr>"
        + "".join(
            f'<td {caixa}><div style="font-size:22px;font-weight:bold;color:{COR_VIVO};">{v}</div>'
            f'<div style="font-size:12px;color:#666;">{t}</div></td>'
            for v, t in ((av, "Indicadores avaliados"), (at, "Atingiu a meta"),
                         (nat, "Não atingiu"), (f"{fmt_num(pct, 1)}%", "Metas atingidas"))
        )
        + "</tr></table>"
    )
    e = html.escape
    td = 'style="padding:8px 10px;border-bottom:1px solid #e5e5e5;"'
    th = (f'style="padding:8px 10px;background:#f3eef8;color:{COR_VIVO};'
          f'text-align:left;font-size:13px;"')
    corpo_tabela = "".join(
        f"<tr><td {td}>{e(l['INDICADOR'])}</td><td {td}>{e(l['RESULTADO_FMT'])}</td>"
        f"<td {td}>{e(l['META_FMT'])}</td><td {td}>{e(l['DIFERENCA_FMT'])}</td>"
        f"<td {td}><strong>{e(TEXTO_STATUS[l['STATUS']])}</strong><br>"
        f"<span style=\"font-size:12px;color:#666;\">{e(l['ORIENTACAO'])}</span></td></tr>"
        for l in linhas
    )
    return (
        f'<div style="font-family:Arial,sans-serif;max-width:680px;margin:0 auto;color:#333;">'
        f'<div style="background:{COR_VIVO};color:#fff;padding:20px 24px;border-radius:12px 12px 0 0;">'
        f'<h2 style="margin:0;font-size:20px;">Acompanhamento de indicadores – {e(comp_txt)}</h2></div>'
        f'<div style="border:1px solid #ddd;border-top:0;padding:24px;border-radius:0 0 12px 12px;">'
        f"<p>Olá, <strong>{e(nome)}</strong>.</p>"
        f"<p>Segue o seu resultado individual na competência <strong>{e(comp_txt)}</strong> "
        f"(grupo {e(grupo)}).</p>"
        f'<p style="padding:12px 16px;border-left:4px solid {cor};background:#fafafa;">'
        f'<strong style="color:{cor};">{e(rotulo)}</strong><br>{e(frase)}</p>'
        f"{resumo_metas}"
        f'<table style="width:100%;border-collapse:collapse;margin:16px 0;font-size:14px;">'
        f"<tr><th {th}>Indicador</th><th {th}>Resultado</th><th {th}>Meta</th>"
        f"<th {th}>Diferença</th><th {th}>Status</th></tr>{corpo_tabela}</table>"
        f'<p style="font-size:13px;color:#666;">Você também recebeu um cartão no Teams para '
        f"confirmar a leitura, tirar uma dúvida ou pedir revisão.</p>"
        f'<p style="font-size:12px;color:#999;">Mensagem automática – Aceleração TOP.</p>'
        f"</div></div>"
    )


def montar_cartao(chave, nome, comp_txt, classificacao, linhas) -> str:
    rotulo, _, cor_card, frase = TEXTO_CLASSIFICACAO[classificacao]
    fatos = [
        {"title": l["INDICADOR"][:60],
         "value": f"{l['RESULTADO_FMT']} | meta {l['META_FMT']} | {TEXTO_STATUS[l['STATUS']]}"}
        for l in linhas
    ]

    def acao(id_, titulo):
        return {"type": "Action.Submit", "id": id_, "title": titulo,
                "data": {"acao": id_, "chave": chave}}

    cartao = {
        "type": "AdaptiveCard",
        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
        "version": "1.4",
        "body": [
            {"type": "TextBlock", "text": f"Acompanhamento de indicadores – {comp_txt}",
             "weight": "Bolder", "size": "Medium", "wrap": True},
            {"type": "TextBlock", "text": f"Olá, {nome}.", "wrap": True},
            {"type": "TextBlock", "text": rotulo, "weight": "Bolder", "color": cor_card,
             "wrap": True},
            {"type": "TextBlock", "text": frase, "wrap": True, "spacing": "None"},
            {"type": "TextBlock", "text": texto_contagem(linhas), "wrap": True,
             "weight": "Bolder"},
            {"type": "FactSet", "facts": fatos},
            {"type": "TextBlock", "text": "O detalhe completo foi enviado por e-mail.",
             "isSubtle": True, "wrap": True, "size": "Small"},
            {"type": "Input.Text", "id": "comentario", "isMultiline": True, "maxLength": 1000,
             "placeholder": "Comentário (use para dúvida ou pedido de revisão)"},
        ],
        "actions": [
            acao("CONFIRMAR_LEITURA", "Confirmar leitura"),
            acao("DUVIDA", "Tenho uma dúvida"),
            acao("SOLICITAR_REVISAO", "Solicitar revisão"),
        ],
    }
    return json.dumps(cartao, ensure_ascii=False, separators=(",", ":"))


# ---------------------------------------------------------------------------
# PROCESSAMENTO
# ---------------------------------------------------------------------------
def _inc(tipo, gravidade, operador, grupo, detalhe) -> dict:
    return {"TIPO": tipo, "GRAVIDADE": gravidade, "NOME_OPERADOR": operador,
            "GRUPO": grupo, "DETALHE": detalhe}


def visao_do_grupo(grupo_n: str, visoes_metas: dict):
    """Devolve a visão (normalizada) do metas.xlsx para o grupo, ou None."""
    candidatas = [norm(v) for v in MAPA_GRUPO_VISAO.get(grupo_n, [])] + [grupo_n]
    for c in candidatas:
        if c in visoes_metas:
            return c
    return None


def escolher_piloto(elegiveis: pd.DataFrame, chaves_forcadas) -> list[str]:
    if chaves_forcadas:
        chaves = [c.strip() for c in chaves_forcadas if c.strip()]
        faltando = sorted(set(chaves) - set(elegiveis["CHAVE_DISPARO"]))
        if faltando:
            raise ErroEntrada(f"Chaves do piloto que não estão entre os elegíveis: {faltando}")
        if len(set(chaves)) != QTD_PILOTO:
            raise ErroEntrada(f"O piloto precisa de {QTD_PILOTO} chaves distintas; "
                              f"recebi {len(set(chaves))}.")
        return list(dict.fromkeys(chaves))
    if len(elegiveis) < QTD_PILOTO:
        raise ErroEntrada(f"Só há {len(elegiveis)} elegíveis; o piloto precisa de {QTD_PILOTO}.")
    # Determinístico: cobre o máximo de grupos e classificações diferentes.
    pool = elegiveis.sort_values("CHAVE_DISPARO")
    escolhidas, grupos, classes = [], set(), set()
    for regra in (lambda g, c: g not in grupos and c not in classes,
                  lambda g, c: g not in grupos,
                  lambda g, c: c not in classes,
                  lambda g, c: True):
        for _, l in pool.iterrows():
            if len(escolhidas) == QTD_PILOTO:
                return escolhidas
            if l["CHAVE_DISPARO"] in escolhidas:
                continue
            if regra(l["GRUPO"], l["CLASSIFICACAO"]):
                escolhidas.append(l["CHAVE_DISPARO"])
                grupos.add(l["GRUPO"])
                classes.add(l["CLASSIFICACAO"])
    return escolhidas


def processar(args) -> dict:
    inicio_exec = datetime.now()
    raiz = Path(args.raiz_sharepoint or os.environ.get("IND_RAIZ_SHAREPOINT")
                or RAIZ_SHAREPOINT_PADRAO)
    pasta_saida = Path(args.saida) if args.saida else raiz / SUBPASTA_SAIDA
    inconsistencias: list[dict] = []
    auditoria: list[tuple] = [("Versão do código", VERSAO),
                              ("Data da execução", inicio_exec.strftime("%d/%m/%Y %H:%M:%S"))]

    # 1. Exportação
    arq, df, aba, linha_cab, rejeitados = localizar_exportacao(
        Path(args.downloads or PASTA_DOWNLOADS_PADRAO), args.arquivo, args.espera_estabilidade)
    log.info("Exportação: %s (aba %s, cabeçalho na linha %s)", arq.name, aba, linha_cab)
    c_mes = achar_coluna(df, ALIAS_EXPORT["MES"], "Mês", arq.name)
    c_grp = achar_coluna(df, ALIAS_EXPORT["GRUPO"], "Grupo", arq.name)
    c_op = achar_coluna(df, ALIAS_EXPORT["OPERADOR"], "Operador", arq.name)
    auditoria += [("Arquivo de exportação", str(arq)), ("Aba", aba),
                  ("Linha do cabeçalho", linha_cab),
                  ("Arquivos rejeitados", " | ".join(rejeitados) or "nenhum"),
                  ("Linhas na exportação", len(df))]

    # 2. Competência
    df = df.assign(_COMP=df[c_mes].map(competencia_de))
    disponiveis = sorted({c for c in df["_COMP"] if c})
    if not disponiveis:
        raise ErroEntrada(f"{arq.name}: nenhuma competência reconhecida na coluna '{c_mes}'.")
    if args.competencia:
        comp = competencia_de(args.competencia)
        if comp is None:
            raise ErroEntrada(f"Competência inválida: '{args.competencia}'. Use ex.: nov/2026.")
        if comp not in disponiveis:
            raise ErroEntrada(f"Competência {texto_competencia(comp)} não está no arquivo. "
                              f"Disponíveis: {[texto_competencia(c) for c in disponiveis]}")
    else:
        comp = disponiveis[-1]
        log.warning("Competência não informada; usando a mais recente: %s", texto_competencia(comp))
    comp_txt = texto_competencia(comp)
    base = df[df["_COMP"] == comp].copy()
    linhas_comp = len(base)
    eh_total = base[c_op].map(lambda v: norm(v).startswith("TOTAL") or vazio(v))
    removidas_total = int(eh_total.sum())
    base = base[~eh_total]
    auditoria += [("Competência", comp_txt),
                  ("Competências no arquivo", ", ".join(texto_competencia(c) for c in disponiveis)),
                  ("Linhas da competência", linhas_comp),
                  ("Linhas Total/vazias removidas", removidas_total)]

    # Colunas de indicador = numéricas que não são identificação.
    ids = {c_mes, c_grp, c_op, "_COMP"}
    indicadores, ignoradas = [], []
    for col in base.columns:
        if col in ids:
            continue
        if norm_coluna(col) in NAO_INDICADORES or str(col).startswith("Unnamed"):
            ignoradas.append(str(col))
            continue
        if base[col].map(lambda v: para_numero(v)[0] is not None).any():
            indicadores.append(col)
        else:
            ignoradas.append(str(col))
    if not indicadores:
        raise ErroEntrada(f"{arq.name}: nenhuma coluna de indicador com valores em {comp_txt}.")
    auditoria += [("Colunas de indicador", ", ".join(map(str, indicadores))),
                  ("Colunas ignoradas", ", ".join(ignoradas) or "nenhuma")]

    # 3. Bases
    if not raiz.is_dir() and not (args.colab and args.metas):
        raise ErroEntrada(f"Pasta do SharePoint não encontrada: {raiz}. "
                          f"Use --raiz-sharepoint \"<caminho>\".")
    arq_colab = localizar_base(raiz, args.colab,
                               ["COLAB_CONSOLIDADA.xlsx", "COLAB_CONSOLIDADA.csv"], "COLAB")
    arq_metas = localizar_base(raiz, args.metas, ["metas.xlsx"], "metas.xlsx")
    colab = ler_colab(arq_colab, comp)
    vig = colab[colab["VIGENTE"]]
    metas, visoes_metas = ler_metas(arq_metas, inconsistencias)
    emails_por_nome = indexar_emails_por_nome(colab)
    # Supervisão é definida pelo CARGO da própria pessoa (nunca pela coluna SUPERVISOR).
    cargos_sup = {norm(c) for c in CARGOS_SUPERVISAO}
    tem_cargo = colab["CARGO_N"].map(bool).any()
    if not tem_cargo:
        log.warning("COLAB sem coluna CARGO preenchida: ninguém será bloqueado como supervisor.")
    cargos = (vig.assign(_c=vig["CARGO_N"]).groupby("_c", dropna=False)
              .agg(CARGO=("CARGO", "first"), QTD_REGISTROS_VIGENTES=("CARGO", "size"))
              .reset_index(drop=False).rename(columns={"_c": "CARGO_NORMALIZADO"}))
    cargos["APROVADO_COMO_SUPERVISAO"] = cargos["CARGO_NORMALIZADO"].isin(cargos_sup).map(
        {True: "SIM", False: "NAO"})
    cargos["REVISAR"] = ((cargos["APROVADO_COMO_SUPERVISAO"] == "NAO")
                         & cargos["CARGO_NORMALIZADO"].str.contains("SUPERV|COORD|LIDER|GESTOR",
                                                                     regex=True)).map(
        {True: "SIM - parece liderança e não está em CARGOS_SUPERVISAO", False: ""})
    cargos = cargos.sort_values("QTD_REGISTROS_VIGENTES", ascending=False)
    auditoria += [("Arquivo COLAB", str(arq_colab)), ("Registros COLAB", len(colab)),
                  ("Registros COLAB vigentes", len(vig)), ("Arquivo de metas", str(arq_metas)),
                  ("Metas carregadas (todas as competências)", len(metas)),
                  ("Metas da competência", sum(1 for k in metas if k[2] == comp)),
                  ("Metas padrão", sum(1 for k in metas if k[2] is None)),
                  ("Visões no metas.xlsx", " | ".join(visoes_metas.values())),
                  ("Coluna CARGO na COLAB", "SIM" if tem_cargo else "NAO (ninguém bloqueado "
                                                                  "como supervisor)"),
                  ("Cargos aprovados como supervisão", " | ".join(CARGOS_SUPERVISAO))]
    indicadores_sem_meta: dict = {}

    # 4. Pessoa a pessoa
    base = base.assign(_NOME_N=base[c_op].map(norm), _GRUPO_N=base[c_grp].map(norm))
    dup = base.duplicated(["_NOME_N", "_GRUPO_N"], keep=False)
    resumo, resultados, vinculos = [], [], []
    for idx, l in base.iterrows():
        nome, grupo = texto(l[c_op]), texto(l[c_grp])
        nome_n, grupo_n = l["_NOME_N"], l["_GRUPO_N"]
        motivos = []
        if not grupo_n:
            motivos.append("GRUPO_VAZIO")
        if dup.loc[idx]:
            motivos.append("DUPLICADO_NA_EXPORTACAO")
        if grupo_n in GRUPOS_BLOQUEADOS:
            motivos.append(GRUPOS_BLOQUEADOS[grupo_n])
        elif grupo_n and grupo_n not in GRUPOS_ESCOPO:
            motivos.append("GRUPO_FORA_DO_ESCOPO")
        visao = visao_do_grupo(grupo_n, visoes_metas)
        if grupo_n and visao is None:
            motivos.append("GRUPO_SEM_VISAO_DE_META")
            esperado = MAPA_GRUPO_VISAO.get(grupo_n, [])
            inconsistencias.append(_inc(
                "GRUPO_SEM_VISAO_DE_META", "ALTA", nome, grupo,
                f"Visão esperada {esperado or [grupo]} não existe no metas.xlsx. "
                f"Ajuste MAPA_GRUPO_VISAO com o nome completo da visão."))
        v = vincular(nome_n, grupo_n, vig, emails_por_nome)
        motivos += v["MOTIVOS"]
        if v["CARGO_N"] and v["CARGO_N"] in cargos_sup:
            motivos.append("SUPERVISOR_NAO_RECEBE")
        mat = v["MATRICULA"]
        chave = sha256(comp_txt, mat, grupo_n) if mat else sha256(comp_txt, "SEM_MATRICULA",
                                                                    nome_n, grupo_n)

        linhas_ind = []
        for col in indicadores:
            res, res_tempo = para_numero(l[col])
            meta, origem_meta = buscar_meta(metas, visao, col, comp) if visao else (None, "")
            tipo = meta.tipo if meta else tipo_unidade(None, res_tempo, col)
            meta_valor = meta.valor if meta else None
            if meta and tipo == "NUM" and nome_indica_pct(col):
                # Metas sem unidade, mas a coluna da exportação é "% ...": é percentual.
                tipo = "PCT"
                meta_valor, _ = ajustar_pct(meta_valor)
            if visao and meta is None and res is not None:
                indicadores_sem_meta.setdefault(visoes_metas[visao], set()).add(str(col))
            if res is not None and tipo == "PCT":
                res, _ = ajustar_pct(res)
            if res is None and meta is None:
                continue  # indicador que não se aplica a este grupo
            if res is None:
                status = "SEM_RESULTADO"
            elif meta is None:
                status = "SEM_META"
            else:
                ok = (round(res, 6) >= round(meta_valor, 6) if meta.direcao == "MAIOR"
                      else round(res, 6) <= round(meta_valor, 6))
                status = "ATINGIDA" if ok else "NAO_ATINGIDA"
            dif = (res - meta_valor) if (res is not None and meta) else None
            linhas_ind.append({
                "CHAVE_INDICADOR": sha256(comp_txt, mat or nome_n, grupo_n, norm_indicador(col)),
                "CHAVE_DISPARO": chave, "COMPETENCIA": comp_txt, "GRUPO": grupo,
                "NOME_OPERADOR": nome, "MATRICULA": mat,
                "INDICADOR": meta.indicador if meta else str(col),
                "COLUNA_EXPORTACAO": str(col), "ORIGEM_META": origem_meta,
                "UNIDADE": tipo, "DIRECAO": meta.direcao if meta else "",
                "RESULTADO": res, "META": meta_valor if meta else None, "DIFERENCA": dif,
                "STATUS": status,
                "RESULTADO_FMT": formatar(res, tipo),
                "META_FMT": formatar(meta_valor, tipo) if meta else "—",
                "DIFERENCA_FMT": formatar_diferenca(dif, tipo),
                "ORIENTACAO": orientacao(status, meta.direcao if meta else "", dif, tipo),
            })

        avaliados = sum(1 for x in linhas_ind if x["STATUS"] in ("ATINGIDA", "NAO_ATINGIDA"))
        atingidos = sum(1 for x in linhas_ind if x["STATUS"] == "ATINGIDA")
        if avaliados == 0:
            classificacao = "SEM_INDICADOR_AVALIADO"
            motivos.append("SEM_INDICADOR_AVALIADO")
        elif atingidos == avaliados:
            classificacao = "BOM_RESULTADO"
        elif atingidos == 0:
            classificacao = "REQUER_ATUACAO"
        else:
            classificacao = "ATENCAO"

        notificar = "SIM" if (v["SUPERVISOR"] and v["EMAIL_SUPERVISOR"]) else "NAO"
        if notificar == "SIM" and v["EMAIL_SUPERVISOR"] == v["EMAIL"]:
            notificar = "NAO"
            v["ORIGEM_EMAIL_SUPERVISOR"] = "SUPERVISOR_E_O_PROPRIO_OPERADOR"
        if v["VINCULO"] == "OK" and notificar == "NAO":
            tipo_sup = (v["ORIGEM_EMAIL_SUPERVISOR"] if v["SUPERVISOR"]
                        else "SEM_SUPERVISOR_CADASTRADO")
            inconsistencias.append(_inc(tipo_sup, "MEDIA", nome, grupo,
                                        "Operador recebe o resultado; supervisor não é notificado."))

        assunto = corpo = cartao = ""
        if not motivos:
            assunto = f"Seu acompanhamento de indicadores – {comp_txt}"
            corpo = montar_html(nome, comp_txt, grupo, classificacao, linhas_ind)
            cartao = montar_cartao(chave, nome, comp_txt, classificacao, linhas_ind)
            if len(corpo) > LIMITE_CELULA_EXCEL:
                motivos.append("HTML_MAIOR_QUE_CELULA_EXCEL")
            if len(cartao) > LIMITE_CARTAO_TEAMS:
                motivos.append("CARTAO_MAIOR_QUE_LIMITE_TEAMS")

        for m in motivos:
            inconsistencias.append(_inc(m, "ALTA", nome, grupo, "Bloqueado para disparo."))
        resultados += linhas_ind
        resumo.append({
            "CHAVE_DISPARO": chave, "COMPETENCIA": comp_txt, "GRUPO": grupo,
            "VISAO_META": visoes_metas.get(visao, ""), "NOME_OPERADOR": nome,
            "MATRICULA": mat, "CARGO": v["CARGO"],
            "EMAIL_OPERADOR": v["EMAIL"], "NOME_SUPERVISOR": v["SUPERVISOR"],
            "EMAIL_SUPERVISOR": v["EMAIL_SUPERVISOR"], "NOTIFICAR_SUPERVISOR": notificar,
            "QTD_INDICADORES": len(linhas_ind), "QTD_AVALIADOS": avaliados,
            "QTD_ATINGIDOS": atingidos, "QTD_NAO_ATINGIDOS": avaliados - atingidos,
            "PERC_METAS_ATINGIDAS": round(atingidos / avaliados * 100, 1) if avaliados else None,
            "CLASSIFICACAO": classificacao,
            "ELEGIVEL": "NAO" if motivos else "SIM",
            "MOTIVO_BLOQUEIO": "; ".join(dict.fromkeys(motivos)),
            "STATUS_PROCESSAMENTO": "BLOQUEADO" if motivos else "PRONTO_PARA_CONFERENCIA",
            "ASSUNTO_EMAIL": assunto, "CORPO_EMAIL_HTML": corpo, "CARTAO_TEAMS_JSON": cartao,
        })
        vinculos.append({
            "NOME_OPERADOR": nome, "GRUPO": grupo, "NOME_NORMALIZADO": nome_n,
            "RESULTADO_VINCULO": v["VINCULO"], "MATRICULA": mat, "CARGO": v["CARGO"],
            "CARGO_SUPERVISAO": "SIM" if v["CARGO_N"] in cargos_sup else "NAO",
            "QTD_MATRICULAS_MESMO_GRUPO": v["CANDIDATOS_MESMO_GRUPO"],
            "GRUPOS_ENCONTRADOS_NA_COLAB": v["GRUPOS_ENCONTRADOS"],
            "ORIGEM_EMAIL": v["ORIGEM_EMAIL"], "ORIGEM_SUPERVISOR": v["ORIGEM_SUPERVISOR"],
            "ORIGEM_EMAIL_SUPERVISOR": v["ORIGEM_EMAIL_SUPERVISOR"],
        })

    df_resumo = pd.DataFrame(resumo)
    if df_resumo.empty:
        raise ErroEntrada(f"Nenhum operador na competência {comp_txt} depois de remover Totais.")

    # 5. Chave duplicada entre elegíveis (ex.: dois nomes apontando para a mesma matrícula)
    eleg = df_resumo["ELEGIVEL"] == "SIM"
    dup_chave = eleg & df_resumo["CHAVE_DISPARO"].duplicated(keep=False)
    for i in df_resumo.index[dup_chave]:
        df_resumo.loc[i, ["ELEGIVEL", "STATUS_PROCESSAMENTO"]] = ["NAO", "BLOQUEADO"]
        df_resumo.loc[i, "MOTIVO_BLOQUEIO"] = "CHAVE_DUPLICADA"
        df_resumo.loc[i, ["ASSUNTO_EMAIL", "CORPO_EMAIL_HTML", "CARTAO_TEAMS_JSON"]] = ""
        inconsistencias.append(_inc("CHAVE_DUPLICADA", "ALTA", df_resumo.at[i, "NOME_OPERADOR"],
                                    df_resumo.at[i, "GRUPO"], "Mesma matrícula + grupo duas vezes."))

    elegiveis = df_resumo[df_resumo["ELEGIVEL"] == "SIM"]
    if elegiveis.empty:
        raise ErroEntrada("Nenhuma pessoa elegível. Veja a aba Inconsistencias do arquivo de saída "
                          "(o arquivo não foi gravado).")
    piloto = escolher_piloto(elegiveis, (args.piloto_chaves or "").split(",")
                             if args.piloto_chaves else None)
    df_resumo["PILOTO"] = df_resumo["CHAVE_DISPARO"].isin(piloto).map({True: "SIM", False: "NAO"})
    df_pa = df_resumo[df_resumo["ELEGIVEL"] == "SIM"][COLUNAS_PA].reset_index(drop=True)
    df_res = pd.DataFrame(resultados)
    if not df_res.empty:
        df_res = df_res.drop(columns=["RESULTADO_FMT", "META_FMT", "DIFERENCA_FMT"])

    contagem = df_pa["CLASSIFICACAO"].value_counts().to_dict()
    resumo_numeros = {
        "registros_competencia": linhas_comp,
        "pessoas": len(df_resumo),
        "elegiveis": len(df_pa),
        "bloqueados": int((df_resumo["ELEGIVEL"] == "NAO").sum()),
        "indicadores_avaliados": int(df_resumo.loc[df_resumo["ELEGIVEL"] == "SIM",
                                                   "QTD_AVALIADOS"].sum()),
        "BOM_RESULTADO": contagem.get("BOM_RESULTADO", 0),
        "ATENCAO": contagem.get("ATENCAO", 0),
        "REQUER_ATUACAO": contagem.get("REQUER_ATUACAO", 0),
        "notificar_supervisor_sim": int((df_pa["NOTIFICAR_SUPERVISOR"] == "SIM").sum()),
        "notificar_supervisor_nao": int((df_pa["NOTIFICAR_SUPERVISOR"] == "NAO").sum()),
        "chaves_duplicadas": int(df_pa["CHAVE_DISPARO"].duplicated().sum()),
    }
    auditoria += [(f"Resultado – {k}", v) for k, v in resumo_numeros.items()]
    auditoria += [(f"Indicadores sem meta – {vis}", ", ".join(sorted(cols)))
                  for vis, cols in sorted(indicadores_sem_meta.items())]
    auditoria += [("Chaves do piloto", ", ".join(piloto)),
                  ("Arquivo para o Power Automate", str(pasta_saida / NOME_ARQUIVO_PA)),
                  ("Tabela para o Power Automate", NOME_TABELA_PA)]
    assert resumo_numeros["chaves_duplicadas"] == 0

    abas = {
        "Resumo_Disparo": df_resumo.drop(columns=["CORPO_EMAIL_HTML", "CARTAO_TEAMS_JSON"]),
        "Resultado_Indicadores": df_res,
        "Saida_PowerAutomate": df_pa,
        "Inconsistencias": pd.DataFrame(inconsistencias,
                                        columns=["TIPO", "GRAVIDADE", "NOME_OPERADOR",
                                                 "GRUPO", "DETALHE"]),
        "Auditoria": pd.DataFrame(auditoria, columns=["ITEM", "VALOR"]),
        "Auditoria_Vinculos": pd.DataFrame(vinculos),
        "Cargos_COLAB": cargos,
    }
    pasta_saida.mkdir(parents=True, exist_ok=True)
    slug = comp_txt.replace("/", "-")
    historico = pasta_saida / f"Indicadores_{slug}_{inicio_exec:%Y%m%d_%H%M%S}.xlsx"
    salvar_excel(abas, historico)
    salvar_excel(abas, pasta_saida / NOME_ARQUIVO_PA)
    return {"competencia": comp_txt, "historico": historico,
            "arquivo_pa": pasta_saida / NOME_ARQUIVO_PA, "piloto": piloto,
            "numeros": resumo_numeros, "pasta_saida": pasta_saida}


# ---------------------------------------------------------------------------
# GRAVAÇÃO
# ---------------------------------------------------------------------------
def _celula_segura(v):
    if isinstance(v, str):
        v = ILLEGAL_CHARACTERS_RE.sub("", v)
        if v.startswith("="):
            v = "'" + v  # impede o Excel de tratar texto como fórmula
    return v


def salvar_excel(abas: dict, destino: Path) -> None:
    fd, tmp = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    try:
        with pd.ExcelWriter(tmp, engine="openpyxl") as w:
            for nome, df in abas.items():
                mapear = df.map if hasattr(df, "map") else df.applymap  # pandas < 2.1
                mapear(_celula_segura).to_excel(w, sheet_name=nome, index=False)
        wb = load_workbook(tmp)
        for ws in wb.worksheets:
            ws.freeze_panes = "A2"
            for i, col in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 200)), 1):
                maior = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                ws.column_dimensions[get_column_letter(i)].width = min(max(maior + 2, 10), 60)
        ws = wb["Saida_PowerAutomate"]
        ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        tabela = Table(displayName=NOME_TABELA_PA, ref=ref)
        tabela.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(tabela)
        wb.save(tmp)
        try:
            os.replace(tmp, destino)
        except OSError:
            try:
                shutil.copy2(tmp, destino)
            except PermissionError as e:
                raise ErroEntrada(f"Não consegui gravar {destino}. Feche o arquivo no Excel "
                                  f"e rode de novo.") from e
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def criar_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Prepara a base de disparo de indicadores.")
    p.add_argument("--competencia", help="Ex.: nov/2026. Sem isso usa a mais recente do arquivo.")
    p.add_argument("--arquivo", help="Caminho de uma exportação específica (ignora a busca).")
    p.add_argument("--downloads", help=f"Pasta da exportação (padrão: {PASTA_DOWNLOADS_PADRAO}).")
    p.add_argument("--raiz-sharepoint", help="Pasta raiz sincronizada do SharePoint.")
    p.add_argument("--colab", help="Caminho da COLAB_CONSOLIDADA (.csv ou .xlsx).")
    p.add_argument("--metas", help="Caminho do metas.xlsx.")
    p.add_argument("--saida", help="Pasta de saída (padrão: Central_de_Reports\\Saidas\\"
                                   "Saidas_Indicadores).")
    p.add_argument("--piloto-chaves", help="5 CHAVE_DISPARO separadas por vírgula. Sem isso, "
                                           "escolhe 5 casos de grupos/classificações diferentes.")
    p.add_argument("--espera-estabilidade", type=float, default=1.0, help=argparse.SUPPRESS)
    return p


def main(argv=None) -> int:
    args = criar_parser().parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                        datefmt="%H:%M:%S", force=True)
    try:
        r = processar(args)
    except ErroEntrada as e:
        log.error("ERRO: %s", e)
        return 2
    n = r["numeros"]
    linhas = [
        f"Versão {VERSAO} – {datetime.now():%d/%m/%Y %H:%M:%S}",
        f"Competência: {r['competencia']}",
        f"Registros da competência: {n['registros_competencia']}",
        f"Pessoas: {n['pessoas']} | elegíveis: {n['elegiveis']} | bloqueadas: {n['bloqueados']}",
        f"Indicadores avaliados (elegíveis): {n['indicadores_avaliados']}",
        f"BOM_RESULTADO: {n['BOM_RESULTADO']} | ATENCAO: {n['ATENCAO']} | "
        f"REQUER_ATUACAO: {n['REQUER_ATUACAO']}",
        f"Supervisor notificável: {n['notificar_supervisor_sim']} | "
        f"sem supervisor válido: {n['notificar_supervisor_nao']}",
        f"Chaves duplicadas: {n['chaves_duplicadas']}",
        f"Piloto: {', '.join(r['piloto'])}",
        f"Histórico: {r['historico']}",
        f"Power Automate: {r['arquivo_pa']} (tabela {NOME_TABELA_PA})",
    ]
    for l in linhas:
        log.info(l)
    try:
        (r["pasta_saida"] / NOME_LOG).write_text("\n".join(linhas) + "\n", encoding="utf-8")
    except OSError as e:
        log.warning("Não gravei o log: %s", e)
    return 0


if __name__ == "__main__":
    sys.exit(main())
