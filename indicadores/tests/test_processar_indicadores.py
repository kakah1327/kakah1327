"""Testes de ponta a ponta com dados sintéticos. Rodar: python -m pytest -q"""
import json
import os
import sys
import time
from datetime import datetime, time as dtime
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import processar_indicadores as pi  # noqa: E402


# --------------------------------------------------------------------------- dados
def criar_exportacao(caminho: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Painel"
    ws.append(["Relatório de indicadores"])  # título antes do cabeçalho
    ws.append([])
    ws.append(["Mês", "Grupo", "Operador", "Supervisor", "NPS", "TMA", "FCR", "Rechamada"])
    linhas = [
        ["nov/2026", "TOP CLASS B2B", "Ana Silva", "x", 0.80, dtime(0, 5, 0), None, None],
        ["out/2026", "TOP CLASS B2B", "Ana Silva", "x", 0.10, dtime(0, 9, 0), None, None],
        ["nov/2026", "TOP CONVERGENTE B2B", "Bruno Souza", "x", 0.70, "00:04:00", None, None],
        ["nov/2026", "CHAT B2B", "Carla Dias", "x", None, None, 0.50, None],
        ["nov/2026", "FIDELIZACAO TOP FIXA B2B", "Diego Lima", "x", 0.80, None, None, None],
        ["nov/2026", "FIDELIZACAO TOP MOVEL B2B", "Éva  Rocha", "x", "85%", None, None, 0.20],
        ["nov/2026", "ATENDIMENTO SUPORTE GN CS TOP B2B", "Fabio Nunes", "x", None, None,
         0.60, 0.15],
        ["nov/2026", "CHAT B2B", "Gabi Melo", "x", None, None, 0.90, None],
        ["nov/2026", "TOP CLASS B2B", "Hugo Alves", "x", 0.90, None, None, None],
        ["nov/2026", "CHAT B2B", "Iris Costa", "x", None, None, 0.90, None],
        ["nov/2026", "MINHAS SOLICITACOES B2B", "Joao Pires", "x", 0.90, None, None, None],
        ["nov/2026", "CHAT B2B", "Kleber Ramos", "x", None, None, 0.90, None],
        ["nov/2026", "CHAT B2B", "Lia Torres", "x", None, None, 0.90, None],
        ["nov/2026", "", "Total", "", 0.8, None, 0.7, 0.1],
    ]
    for l in linhas:
        ws.append(l)
    wb.save(caminho)


def criar_colab(caminho: Path):
    linhas = [
        "NOME;MATRICULA;EMAIL;GRUPO;SUPERVISOR;EMAIL_SUPERVISOR;Início Vigência;Fim Vigência",
        "Ana Silva;1001;ana@x.com;TOP CLASS B2B;Sup A;supa@x.com;01/01/2025;",
        "Bruno Souza;1002;bruno@x.com;TOP CONVERGENTE B2B;;;01/10/2026;",
        "Bruno Souza;1002;bruno@x.com;TOP CLASS B2B;Sup B;supb@x.com;01/01/2025;",
        "Carla Dias;1003;carla@x.com;CHAT B2B;Sup C;supc@x.com;;",
        "Diego Lima;1004;diego@x.com;FIDELIZACAO TOP FIXA B2B;;;;",
        "Eva Rocha;1005;eva@x.com;FIDELIZACAO TOP MOVEL B2B;Sup E;;;",
        "Fabio Nunes;1006.0;fabio@x.com;ATENDIMENTO SUPORTE GN CS TOP B2B;Sup F;supf@x.com;;",
        "Gabi Melo;1007;gabi@x.com;TOP CLASS B2B;Sup A;supa@x.com;;",
        "Hugo Alves;1008;hugo@x.com;TOP CLASS B2B;Sup A;supa@x.com;;",
        "Hugo Alves;1009;hugo2@x.com;TOP CLASS B2B;Sup A;supa@x.com;;",
        "Iris Costa;1010;iris-sem-arroba;CHAT B2B;Sup C;supc@x.com;;",
        "Joao Pires;1011;joao@x.com;MINHAS SOLICITACOES B2B;Sup J;supj@x.com;;",
        "Lia Torres;1012;lia@x.com;CHAT B2B;Sup C;supc@x.com;01/01/2024;31/08/2026",
    ]
    caminho.write_text("\n".join(linhas) + "\n", encoding="utf-8-sig")


def criar_metas(caminho: Path):
    wb = Workbook()
    ws = wb.active
    ws.append(["Visão", "Indicador", "Unidade", "Direção", datetime(2026, 10, 1), "nov/2026"])
    for l in [
        ["TOP", "NPS", "%", "Maior é melhor", 0.70, 0.75],
        ["TOP", "TMA", "seg", "Menor é melhor", 360, 360],
        ["Chat", "FCR", "%", "Maior é melhor", 60, 60],
        ["Fidelizar Fixa", "NPS", "%", "Maior é melhor", 0.8, 0.8],
        ["Fidelizar Móvel", "NPS", "%", "Maior é melhor", 0.8, 0.8],
        ["Fidelizar Móvel", "Rechamada", "%", "Menor é melhor", 0.1, 0.1],
        ["Suporte GN", "FCR", "%", "Maior é melhor", 0.7, 0.7],
        ["Suporte GN", "Rechamada", "%", "Menor é melhor", 0.1, 0.1],
    ]:
        ws.append(l)
    wb.save(caminho)


@pytest.fixture()
def ambiente(tmp_path):
    dl, bases, saida = tmp_path / "Downloads", tmp_path / "bases", tmp_path / "saida"
    for p in (dl, bases, saida):
        p.mkdir()
    criar_exportacao(dl / "data.xlsx")
    # Exportação mais nova, porém inválida: deve ser rejeitada.
    wb = Workbook()
    wb.active.append(["Outro", "Relatório"])
    wb.save(dl / "data (1).xlsx")
    futuro = time.time() + 60
    os.utime(dl / "data (1).xlsx", (futuro, futuro))
    criar_colab(bases / "COLAB_CONSOLIDADA.csv")
    criar_metas(bases / "metas.xlsx")
    argv = ["--downloads", str(dl), "--colab", str(bases / "COLAB_CONSOLIDADA.csv"),
            "--metas", str(bases / "metas.xlsx"), "--saida", str(saida),
            "--espera-estabilidade", "0"]
    return {"argv": argv, "saida": saida}


def ler(saida: Path, aba: str) -> pd.DataFrame:
    return pd.read_excel(saida / pi.NOME_ARQUIVO_PA, sheet_name=aba, dtype=object)


# --------------------------------------------------------------------------- ponta a ponta
def test_execucao_completa(ambiente):
    assert pi.main(ambiente["argv"] + ["--competencia", "nov/2026"]) == 0
    saida = ambiente["saida"]

    wb = load_workbook(saida / pi.NOME_ARQUIVO_PA)
    assert wb.sheetnames == ["Resumo_Disparo", "Resultado_Indicadores", "Saida_PowerAutomate",
                             "Inconsistencias", "Auditoria", "Auditoria_Vinculos"]
    ws = wb["Saida_PowerAutomate"]
    assert list(ws.tables) == [pi.NOME_TABELA_PA]
    assert ws.tables[pi.NOME_TABELA_PA].ref == f"A1:P{ws.max_row}"
    assert len(list(saida.glob("Indicadores_nov-2026_*.xlsx"))) == 1
    assert "Competência: nov/2026" in (saida / pi.NOME_LOG).read_text(encoding="utf-8")

    resumo = ler(saida, "Resumo_Disparo").set_index("NOME_OPERADOR")
    pa = ler(saida, "Saida_PowerAutomate")
    assert list(pa.columns) == pi.COLUNAS_PA
    assert "MATRICULA" not in pa.columns
    assert sorted(pa["NOME_OPERADOR"]) == ["Ana Silva", "Bruno Souza", "Carla Dias",
                                           "Diego Lima", "Fabio Nunes", "Éva Rocha"]
    cls = pa.set_index("NOME_OPERADOR")["CLASSIFICACAO"]
    assert cls["Ana Silva"] == "BOM_RESULTADO"
    assert cls["Diego Lima"] == "BOM_RESULTADO"        # resultado igual à meta = atingida
    assert cls["Bruno Souza"] == "ATENCAO"
    assert cls["Éva Rocha"] == "ATENCAO"
    assert cls["Carla Dias"] == "REQUER_ATUACAO"       # meta 60 vira 60%
    assert cls["Fabio Nunes"] == "REQUER_ATUACAO"
    assert set(pa["STATUS_PROCESSAMENTO"]) == {"PRONTO_PARA_CONFERENCIA"}

    motivos = resumo["MOTIVO_BLOQUEIO"].fillna("")
    assert motivos["Gabi Melo"] == "GRUPO_DIVERGENTE"
    assert motivos["Hugo Alves"] == "AMBIGUO"
    assert motivos["Iris Costa"] == "EMAIL_INVALIDO"
    assert motivos["Joao Pires"] == "SEM_INDICADOR_AVALIADO"
    assert motivos["Kleber Ramos"] == "NAO_LOCALIZADO_COLAB"
    assert motivos["Lia Torres"] == "NAO_LOCALIZADO_COLAB"   # vigência encerrada
    assert "Total" not in resumo.index
    assert resumo.loc["Fabio Nunes", "MATRICULA"] == "1006"

    sup = pa.set_index("NOME_OPERADOR")["NOTIFICAR_SUPERVISOR"]
    assert sup["Bruno Souza"] == "SIM"                 # recuperado de outro registro vigente
    assert sup["Diego Lima"] == "NAO"                  # sem supervisor, mas recebe
    assert sup["Éva Rocha"] == "NAO"                  # supervisor sem e-mail
    vinc = ler(saida, "Auditoria_Vinculos").set_index("NOME_OPERADOR")
    assert vinc.loc["Bruno Souza", "ORIGEM_SUPERVISOR"] == "OUTRO_REGISTRO_VIGENTE"

    chaves = pa["CHAVE_DISPARO"]
    assert chaves.is_unique and chaves.str.fullmatch(r"[0-9a-f]{64}").all()
    assert (pa["PILOTO"] == "SIM").sum() == 5
    piloto = pa[pa["PILOTO"] == "SIM"]
    assert piloto["CLASSIFICACAO"].nunique() == 3
    assert piloto["GRUPO"].nunique() == 5

    for _, l in pa.iterrows():
        cartao = json.loads(l["CARTAO_TEAMS_JSON"])
        assert cartao["version"] == "1.4"
        assert [a["id"] for a in cartao["actions"]] == ["CONFIRMAR_LEITURA", "DUVIDA",
                                                         "SOLICITAR_REVISAO"]
        assert all(a["data"]["chave"] == l["CHAVE_DISPARO"] for a in cartao["actions"])
        assert "@" not in l["CARTAO_TEAMS_JSON"]       # sem e-mail no cartão
        assert "<table" in l["CORPO_EMAIL_HTML"]

    res = ler(saida, "Resultado_Indicadores")
    diego = res[res["NOME_OPERADOR"] == "Diego Lima"].iloc[0]
    assert diego["STATUS"] == "ATINGIDA" and diego["DIFERENCA"] == 0
    tma = res[(res["NOME_OPERADOR"] == "Ana Silva") & (res["INDICADOR"] == "TMA")].iloc[0]
    assert tma["RESULTADO"] == 300 and tma["STATUS"] == "ATINGIDA"
    assert not ((res["NOME_OPERADOR"] == "Ana Silva") & (res["RESULTADO"] == 0.10)).any()

    aud = ler(saida, "Auditoria").set_index("ITEM")["VALOR"]
    assert "data (1).xlsx" in aud["Arquivos rejeitados"]
    assert int(aud["Resultado – elegiveis"]) == 6


def test_competencia_inexistente(ambiente):
    assert pi.main(ambiente["argv"] + ["--competencia", "dez/2026"]) == 2
    assert not (ambiente["saida"] / pi.NOME_ARQUIVO_PA).exists()


def test_competencia_mais_recente_por_padrao(ambiente):
    assert pi.main(ambiente["argv"]) == 0
    assert set(ler(ambiente["saida"], "Saida_PowerAutomate")["COMPETENCIA"]) == {"nov/2026"}


def test_piloto_informado(ambiente):
    assert pi.main(ambiente["argv"] + ["--competencia", "nov/2026"]) == 0
    pa = ler(ambiente["saida"], "Saida_PowerAutomate")
    escolhidas = list(pa["CHAVE_DISPARO"][1:6])
    assert pi.main(ambiente["argv"] + ["--competencia", "nov/2026", "--piloto-chaves",
                                       ",".join(escolhidas)]) == 0
    pa = ler(ambiente["saida"], "Saida_PowerAutomate")
    assert set(pa.loc[pa["PILOTO"] == "SIM", "CHAVE_DISPARO"]) == set(escolhidas)
    assert pi.main(ambiente["argv"] + ["--competencia", "nov/2026", "--piloto-chaves",
                                       "abc,def"]) == 2


# --------------------------------------------------------------------------- unidades
@pytest.mark.parametrize("valor,esperado", [
    ("nov/2026", (2026, 11)), ("Nov/26", (2026, 11)), ("novembro de 2026", (2026, 11)),
    ("2026-11", (2026, 11)), ("2026-11-01 00:00:00", (2026, 11)), ("11/2026", (2026, 11)),
    ("01/11/2026", (2026, 11)), (datetime(2026, 11, 1), (2026, 11)), (46327, (2026, 11)),
    ("Total", None), ("", None), (None, None),
])
def test_competencia_de(valor, esperado):
    assert pi.competencia_de(valor) == esperado


@pytest.mark.parametrize("valor,esperado", [
    ("85,3%", (0.853, False)), (0.853, (0.853, False)), ("1.234,5", (1234.5, False)),
    ("00:05:30", (330, True)), (dtime(0, 1, 5), (65, True)), ("", (None, False)),
    ("-", (None, False)), ("abc", (None, False)),
])
def test_para_numero(valor, esperado):
    n, t = pi.para_numero(valor)
    assert t == esperado[1]
    assert (n is None and esperado[0] is None) or n == pytest.approx(esperado[0])


def test_formatacao():
    assert pi.formatar(0.853, "PCT") == "85,3%"
    assert pi.formatar(330, "TEMPO") == "00:05:30"
    assert pi.formatar(1234.5, "NUM") == "1.234,5"
    assert pi.formatar_diferenca(-0.05, "PCT") == "-5 p.p."
    assert pi.direcao_de("Menor é melhor") == "MENOR"
    assert pi.direcao_de("Maior é melhor") == "MAIOR"
    assert pi.direcao_de("???") is None
