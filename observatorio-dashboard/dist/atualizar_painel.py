"""
Atualiza o painel do Observatório Whisper Mail.

Lê a planilha (.xlsx ou .csv) configurada em config.ini, pega só as colunas
que o painel usa e gera painel_observatorio.html com os dados embutidos.
O painel resultante abre direto no navegador, sem precisar escolher arquivo.

Uso:
    python atualizar_painel.py                 # usa o config.ini
    python atualizar_painel.py --planilha "C:\\caminho\\observatorio.xlsx"
    python atualizar_painel.py --nao-abrir     # não abre o navegador no final

Dependência: openpyxl  (pip install openpyxl)
"""
from __future__ import annotations

import argparse
import configparser
import csv
import datetime as dt
import io
import json
import os
import sys
import tempfile
import time
import unicodedata
import webbrowser
from pathlib import Path

AQUI = Path(__file__).resolve().parent
TEMPLATE = AQUI / "observatorio.html"
PLACEHOLDER = "/*__DATA__*/"

# Colunas usadas pelo painel (comparação ignora acento, maiúsculas e "_").
# Toda coluna que começa com "Alerta" também entra.
COLUNAS = [
    "Data_Email", "Created", "Fornecedor", "Modelo_Trabalho", "Supervisor", "Email_Operador",
    "Operador", "Tema_Portal", "Motivo_Contato", "Motivo_Contato_Detalhado", "Alerta_Principal",
    "Oportunidade_Comunicacao", "Oportunidade_Qualidade", "Status_Autorizacao", "Status_Resolucao",
    "Tipo_Resposta", "Assunto", "Title", "Resumo_IA", "Email_Cliente",
]


def norm(s) -> str:
    s = unicodedata.normalize("NFD", str(s or ""))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn").lower()
    return "".join(c for c in s if c.isalnum())


ALVOS = {norm(c) for c in COLUNAS}


def coluna_util(nome) -> bool:
    n = norm(nome)
    if not n:
        return False
    if n in ALVOS or n.startswith("alerta"):
        return True
    # SharePoint às vezes prefixa: "OData_1.Status_Resolucao"
    return n.startswith("odata") and any(n.endswith(a) for a in ALVOS)


def valor_json(v):
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%dT%H:%M")
    if isinstance(v, dt.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, dt.time):
        return v.strftime("%H:%M")
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


# ---------------------------------------------------------------- leitura
def achar_planilha(caminho: Path, filtro: str = "observat") -> Path:
    """Aceita um arquivo ou uma pasta (pega o .xlsx/.csv mais recente cujo nome contém o filtro)."""
    if caminho.is_file():
        return caminho
    if caminho.is_dir():
        f = norm(filtro)
        candidatos = [
            p for p in caminho.iterdir()
            if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm", ".csv")
            and not p.name.startswith("~$") and f in norm(p.stem)
        ]
        if not candidatos:
            raise SystemExit(f'Nenhum .xlsx/.csv com "{filtro}" no nome encontrado na pasta: {caminho}')
        return max(candidatos, key=lambda p: p.stat().st_mtime)
    raise SystemExit(f"Planilha não encontrada: {caminho}\nAjuste o caminho em config.ini.")


def ler_xlsx(path: Path, aba: str | None):
    try:
        import openpyxl
    except ImportError:
        raise SystemExit("Falta a biblioteca openpyxl. Rode:  pip install openpyxl")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if aba:
            if aba not in wb.sheetnames:
                raise SystemExit(f'Aba "{aba}" não existe. Abas do arquivo: {", ".join(wb.sheetnames)}')
            nome = aba
        else:
            nome = next((n for n in wb.sheetnames if "observat" in norm(n)), None)
            if nome is None:  # sem aba com o nome esperado: usa a maior
                def tamanho(n):
                    ws = wb[n]
                    return (ws.max_row or 0) * (ws.max_column or 0)
                nome = max(wb.sheetnames, key=tamanho)
        linhas = wb[nome].iter_rows(values_only=True)
        cabecalho = next(linhas, None)
        if not cabecalho:
            raise SystemExit(f'A aba "{nome}" está vazia.')
        return nome, list(cabecalho), linhas, wb
    except BaseException:
        wb.close()
        raise


def ler_csv(path: Path):
    bruto = path.read_bytes()
    for enc in ("utf-8-sig", "cp1252"):
        try:
            texto = bruto.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    amostra = texto[:20000]
    try:
        sep = csv.Sniffer().sniff(amostra, delimiters=";,\t").delimiter
    except csv.Error:
        sep = ";" if amostra.count(";") >= amostra.count(",") else ","
    leitor = csv.reader(io.StringIO(texto), delimiter=sep)
    cabecalho = next(leitor, None)
    if not cabecalho:
        raise SystemExit("O CSV está vazio.")
    return None, cabecalho, leitor, None


# ---------------------------------------------------------------- geração
def gerar(planilha: Path, saida: Path, aba: str | None) -> dict:
    t0 = time.time()
    if not TEMPLATE.exists():
        raise SystemExit(f"Não achei o modelo {TEMPLATE.name} na mesma pasta do script.")
    modelo = TEMPLATE.read_text(encoding="utf-8")
    if PLACEHOLDER not in modelo:
        raise SystemExit(f"{TEMPLATE.name} não é o modelo do painel (marcador de dados ausente).")

    print(f"Lendo {planilha.name} ...")
    if planilha.suffix.lower() == ".csv":
        nome_aba, cabecalho, linhas, wb = ler_csv(planilha)
    else:
        nome_aba, cabecalho, linhas, wb = ler_xlsx(planilha, aba)

    try:
        idx = [i for i, c in enumerate(cabecalho) if c is not None and coluna_util(c)]
        colunas = [str(cabecalho[i]).strip() for i in idx]
        if not colunas:
            raise SystemExit("Nenhuma coluna conhecida encontrada. Confira se é a planilha do Observatório.")
        dados = []
        for linha in linhas:
            if linha is None:
                continue
            reg = [valor_json(linha[i]) if i < len(linha) else None for i in idx]
            if any(v is not None for v in reg):
                dados.append(reg)
    finally:
        if wb is not None:
            wb.close()

    if not dados:
        raise SystemExit("A planilha não tem linhas de dados.")

    agora = dt.datetime.now().strftime("%d/%m/%Y %H:%M")
    payload = {
        "meta": {"source": planilha.name, "sheet": nome_aba, "generated": agora},
        "columns": colunas,
        "rows": dados,
    }
    js = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    # nada dentro do JSON pode fechar a tag <script>
    js = js.replace("</", "<\\/").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    html = modelo.replace(PLACEHOLDER, js, 1)

    # grava num temporário e troca no fim: se der erro no meio, o painel anterior continua válido
    saida.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".painel_", suffix=".html", dir=saida.parent)
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        f.write(html)
    os.replace(tmp, saida)

    faltando = [c for c in ("Data_Email", "Supervisor", "Email_Operador", "Alerta_Principal")
                if norm(c) not in {norm(x) for x in colunas}]
    return {
        "linhas": len(dados), "colunas": len(colunas), "aba": nome_aba, "faltando": faltando,
        "segundos": time.time() - t0, "tamanho_mb": saida.stat().st_size / 1048576,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="Atualiza o painel do Observatório a partir da planilha.")
    ap.add_argument("--planilha", help="arquivo .xlsx/.csv ou pasta (usa o mais recente)")
    ap.add_argument("--saida", help="HTML gerado (padrão: painel_observatorio.html)")
    ap.add_argument("--aba", help="nome da aba (padrão: a que contém 'Observatório')")
    ap.add_argument("--nao-abrir", action="store_true", help="não abre o navegador no final")
    args = ap.parse_args()

    # interpolation=None: sem isso, "%USERPROFILE%" no config.ini quebra a leitura
    cfg = configparser.ConfigParser(interpolation=None)
    cfg.read(AQUI / "config.ini", encoding="utf-8")
    sec = cfg["painel"] if cfg.has_section("painel") else {}

    planilha_cfg = args.planilha or sec.get("planilha", "").strip()
    if not planilha_cfg:
        print("Configure o caminho da planilha em config.ini (chave 'planilha').")
        return 1
    filtro = sec.get("filtro_nome", "observat").strip()
    planilha = achar_planilha(Path(os.path.expandvars(os.path.expanduser(planilha_cfg))), filtro)
    print(f"Planilha: {planilha}")
    saida = Path(args.saida or sec.get("saida", "").strip() or "painel_observatorio.html")
    if not saida.is_absolute():
        saida = AQUI / saida
    aba = args.aba or sec.get("aba", "").strip() or None
    abrir = not args.nao_abrir and sec.get("abrir_ao_final", "sim").strip().lower() in ("sim", "s", "1", "true")

    r = gerar(planilha, saida, aba)
    print(f"OK: {r['linhas']:,} linhas · {r['colunas']} colunas".replace(",", ".")
          + (f' · aba "{r["aba"]}"' if r["aba"] else "")
          + f" · {r['tamanho_mb']:.1f} MB · {r['segundos']:.1f}s")
    if r["faltando"]:
        print("Atenção, colunas não encontradas: " + ", ".join(r["faltando"]))
    print(f"Painel: {saida}")
    if abrir:
        webbrowser.open(saida.as_uri())
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except PermissionError as e:
        print(f"ERRO: sem permissão para ler/gravar ({e.filename}). Feche a planilha no Excel e tente de novo.")
        sys.exit(1)
