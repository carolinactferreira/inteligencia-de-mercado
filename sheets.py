"""Google Sheets: grava na aba do mês (colunas B:K a partir da linha 3), sem duplicar linhas.

Estrutura de cada aba mensal (cabeçalho na linha 2, dados a partir da linha 3):
  B Cidade | C Incorporadora | D Nome do empreendimento | E Unidades lançadas |
  F Unidades em estoque | G Área total | H Tipologia vaga | I Tipologia |
  J Valor do imóvel | K Valor da avaliação
Chave de cada linha: empreendimento + tipologia vaga + tipologia.
Cidade e Incorporadora nunca são alteradas em linhas existentes; em linhas novas são
herdadas de outra linha do mesmo empreendimento (se houver).
"""
import datetime as dt

import gspread
import numpy as np
import pandas as pd
from google.oauth2.service_account import Credentials

from core import chave

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto",
         "Setembro", "Outubro", "Novembro", "Dezembro"]
ORDEM = ["empreendimento", "lancadas", "estoque", "area", "vaga", "tipologia", "valor", "avaliacao"]
NCOL = 10  # B..K
ABA_GLOSSARIO, ABA_LOG = "Glossario", "Log_extracao"


def abrir(sheet_id, info):
    creds = Credentials.from_service_account_info(dict(info), scopes=SCOPES)
    return gspread.authorize(creds).open_by_key(sheet_id)


# --- cache: o Streamlit roda o app de novo a cada clique; sem isto estouramos o limite
# gratuito do Google (60 leituras por minuto). Cada aba é lida no máximo 1x a cada 2 min.
import time

_TTL = 120
_CACHE = {}


def _cache(k, fn):
    agora = time.time()
    if k in _CACHE and agora - _CACHE[k][0] < _TTL:
        return _CACHE[k][1]
    v = fn()
    _CACHE[k] = (agora, v)
    return v


def limpar_cache():
    _CACHE.clear()


def _abas(sh):
    """{título: aba} com UMA chamada à API (sh.worksheet() faz uma chamada por vez)."""
    return _cache(("abas", sh.id), lambda: {w.title: w for w in sh.worksheets()})


def _ws(sh, nome):
    return _abas(sh)[nome]


def abas_mensais(sh):
    return [t for t in _abas(sh) if t in MESES]


def aba_do_mes(hoje=None):
    return MESES[(hoje or dt.date.today()).month - 1]


def _key(emp, vaga, tip):
    return (chave(emp), chave(vaga), chave(tip))


def _existentes(ws):
    return _cache(("dados", ws.spreadsheet.id, ws.title), lambda: _ler_existentes(ws))


def _ler_existentes(ws):
    """{chave: (nº da linha, [B..K])} lendo valores brutos (números, não texto formatado).

    Posições em v: 0 cidade | 1 incorporadora | 2 nome | 3 lançadas | 4 estoque | 5 área |
    6 vaga | 7 tipologia | 8 valor | 9 avaliação.
    """
    vals = ws.get("B3:K1000", value_render_option="UNFORMATTED_VALUE")
    out = {}
    for i, v in enumerate(vals):
        v = list(v) + [""] * (NCOL - len(v))
        if str(v[2]).strip():
            out[_key(v[2], v[6], v[7])] = (3 + i, v)
    return out


def empreendimentos_conhecidos(sh):
    nomes = {}
    for aba in abas_mensais(sh):
        for _, (_, v) in _existentes(_ws(sh, aba)).items():
            nomes.setdefault(chave(v[2]), str(v[2]).strip())
    return sorted(nomes.values())


def cidade_incorporadora(sh):
    """{chave do empreendimento: (cidade, incorporadora)} usando o mês mais recente em que aparece."""
    out = {}
    for aba in sorted(abas_mensais(sh), key=MESES.index):  # antigos -> recentes (o recente vence)
        for _, (_, v) in _existentes(_ws(sh, aba)).items():
            if str(v[0]).strip() or str(v[1]).strip():
                out[chave(v[2])] = (str(v[0]).strip(), str(v[1]).strip())
    return out


def padroes_empreendimentos(sh):
    """{chave do empreendimento: {"tipologias": [...], "vagas": [...]}} no mês mais recente em que ele aparece."""
    out = {}
    for aba in sorted(abas_mensais(sh), key=MESES.index, reverse=True):  # recentes -> antigos
        ja = {}
        for _, (_, v) in _existentes(_ws(sh, aba)).items():
            k = chave(v[2])
            if k in out:
                continue
            d = ja.setdefault(k, {"tipologias": [], "vagas": []})
            if str(v[7]).strip() and str(v[7]).strip() not in d["tipologias"]:
                d["tipologias"].append(str(v[7]).strip())
            if str(v[6]).strip() and str(v[6]).strip() not in d["vagas"]:
                d["vagas"].append(str(v[6]).strip())
        out.update(ja)
    return out


def lancadas_anteriores(sh, aba_destino):
    """Última 'unidades lançadas' conhecida de cada chave, olhando os meses anteriores ao destino."""
    abas = abas_mensais(sh)
    idx = MESES.index(aba_destino)
    out = {}
    for aba in sorted([a for a in abas if MESES.index(a) < idx], key=MESES.index):  # antigos -> recentes
        for k, (_, v) in _existentes(_ws(sh, aba)).items():
            if isinstance(v[3], (int, float)) and v[3] > 0:
                out[k] = float(v[3])
    return out


def planejar(sh, aba, agr, zerar_ausentes=False):
    """Compara o agregado com o que já existe na aba. Não escreve nada."""
    ex = _existentes(_ws(sh, aba))
    ci = cidade_incorporadora(sh)
    prox = max([r for r, _ in ex.values()] + [2]) + 1
    plano, novas = [], set()
    for _, r in agr.iterrows():
        k = _key(r["empreendimento"], r["vaga"], r["tipologia"])
        novas.add(k)
        lanc = r["lancadas"]
        if k in ex:
            linha, antes = ex[k]
            if pd.isna(lanc) and isinstance(antes[3], (int, float)):
                lanc = antes[3]  # preserva o que já estava
            acao, est_antes = "atualizar", antes[4]
            cidade, incorp = antes[0], antes[1]
        else:
            linha, acao, est_antes = prox, "adicionar", None
            cidade, incorp = ci.get(chave(r["empreendimento"]), ("", ""))
            prox += 1
        plano.append({"acao": acao, "linha": linha, "estoque_antes": est_antes,
                      "cidade": cidade, "incorporadora": incorp,
                      **{c: (None if (isinstance(r[c], float) and np.isnan(r[c])) else r[c]) for c in ORDEM},
                      "lancadas": None if pd.isna(lanc) else float(lanc)})
    if zerar_ausentes:
        emps = {chave(e) for e in agr["empreendimento"]}
        for k, (linha, v) in ex.items():
            if k[0] in emps and k not in novas and v[4] not in (0, "", None):
                plano.append({"acao": "zerar estoque", "linha": linha, "estoque_antes": v[4],
                              "cidade": v[0], "incorporadora": v[1],
                              "empreendimento": v[2], "lancadas": v[3], "estoque": 0, "area": v[5],
                              "vaga": v[6], "tipologia": v[7], "valor": v[8], "avaliacao": v[9]})
    return pd.DataFrame(plano)


def gravar(sh, aba, plano):
    """Linhas existentes: escreve só D:K (cidade/incorporadora ficam como estão).
    Linhas novas: escreve B:K. 'Zerar estoque' mexe apenas na coluna F."""
    ws = _ws(sh, aba)
    dados = []
    for _, p in plano.iterrows():
        n = int(p["linha"])
        if p["acao"] == "zerar estoque":
            dados.append({"range": f"F{n}", "values": [[0]]})
            continue
        linha = [p[c] if (p[c] is not None and not pd.isna(p[c])) else "" for c in ORDEM]
        linha = [x.item() if hasattr(x, "item") else x for x in linha]
        if p["acao"] == "adicionar":
            dados.append({"range": f"B{n}:K{n}", "values": [[p["cidade"] or "", p["incorporadora"] or ""] + linha]})
        elif linha[1] == "":
            # sem 'lançadas' no app: não toca na coluna E (o que está na planilha fica como está)
            dados.append({"range": f"D{n}", "values": [[linha[0]]]})
            dados.append({"range": f"F{n}:K{n}", "values": [linha[2:]]})
        else:
            dados.append({"range": f"D{n}:K{n}", "values": [linha]})
    if dados:
        ws.batch_update(dados, value_input_option="RAW")  # números entram como números, sem depender do idioma da planilha
        limpar_cache()  # a planilha mudou: a próxima leitura deve ser fresca
    return len(dados)


# ------------------------------------------------------------ glossário / log
def _aba(sh, nome, cab):
    try:
        return sh.worksheet(nome)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(nome, rows=500, cols=len(cab))
        ws.update("A1", [cab])
        limpar_cache()
        return ws


def ler_glossario(sh):
    """Correções salvas pelo usuário (aba 'Glossario': tipo | chave | canonico)."""
    ws = _aba(sh, ABA_GLOSSARIO, ["tipo", "chave", "canonico"])
    g = {}
    for tipo, k, v in ws.get_all_values()[1:]:
        if tipo and k and v:
            g.setdefault(tipo, {})[k] = v
    return g


def salvar_glossario(sh, linhas):
    """linhas: lista de (tipo, chave, canonico). Ex.: ('grupo', 'upside||87.83', '3 quartos')."""
    if linhas:
        _aba(sh, ABA_GLOSSARIO, ["tipo", "chave", "canonico"]).append_rows(linhas, value_input_option="RAW")


def registrar_log(sh, arquivos, aba, n_linhas):
    _aba(sh, ABA_LOG, ["data_hora", "arquivos", "aba_destino", "linhas_gravadas"]).append_row(
        [dt.datetime.now().strftime("%d/%m/%Y %H:%M"), ", ".join(arquivos), aba, n_linhas], value_input_option="RAW")
