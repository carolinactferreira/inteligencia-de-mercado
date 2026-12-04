"""Regras de negócio: glossário, normalização, validação e agregação.

Nada aqui depende de Streamlit, da API do Claude ou do Google Sheets,
então dá para testar isoladamente.
"""
import difflib
import re
import unicodedata

import numpy as np
import pandas as pd

# Vocabulário da planilha do dashboard (ajuste aqui se o dashboard usar outros textos)
TIPOLOGIAS = ["Studio", "1 quarto", "2 quartos", "2 quartos (suíte)",
              "3 quartos", "3 quartos (suíte)", "4 quartos"]
INDEFINIDA = "indefinida"
VAGAS = ["sem vaga", "vaga moto", "vaga carro"]
NAO_INFORMADA = "não informada"
STATUS = ["disponivel", "reservada", "em_negociacao", "bloqueada", "vendida", "desconhecido"]

COLUNAS = ["arquivo", "empreendimento", "bloco", "unidade", "tipologia_original",
           "tipologia", "area_m2", "preco_venda", "preco_avaliacao",
           "vaga_carro", "vaga_moto", "status", "quantidade", "observacao"]


# ----------------------------------------------------------------- utilitários
def chave(s):
    """'Padrão - 2 Dormitórios ' -> 'padrao 2 dormitorios' (sem acento/pontuação)."""
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def parse_num(x):
    """Converte 'R$ 1.271.315,52', '87,83 m²', '40.83', 40.83, '278.491' em float."""
    if x is None or (not isinstance(x, str) and pd.isna(x)):
        return np.nan
    if isinstance(x, (int, float, np.integer, np.floating)):
        return float(x)
    s = re.sub(r"[^\d,.\-]", "", str(x))
    if not re.search(r"\d", s):
        return np.nan
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return np.nan


def titulo(s):
    peq = {"de", "da", "do", "das", "dos", "e"}
    p = str(s).strip().lower().split()
    return " ".join(w if (i > 0 and w in peq) else w.capitalize() for i, w in enumerate(p))


# ------------------------------------------------------------------- glossário
def glossario_vazio():
    return {"termos": {}, "tipologia": {}, "empreendimento": {}, "status": {}, "grupo": {}}


def mesclar_glossario(base, extra):
    out = {k: dict(v) for k, v in base.items()}
    for k, v in (extra or {}).items():
        out.setdefault(k, {}).update(v)
    return out


def indexar(glos):
    """Prepara chaves normalizadas para busca rápida."""
    return {
        "tipologia": {chave(k).replace(" ", ""): v for k, v in glos.get("tipologia", {}).items()},
        "empreendimento": {chave(k): v for k, v in glos.get("empreendimento", {}).items()},
        "status": {chave(k): v for k, v in glos.get("status", {}).items()},
        "grupo": dict(glos.get("grupo", {})),
    }


def chave_grupo(emp, tip_original, area):
    a = 0.0 if area is None or pd.isna(area) else float(area)
    tip = "" if tip_original is None or (not isinstance(tip_original, str) and pd.isna(tip_original)) else tip_original
    return f"{chave(emp)}|{chave(tip)}|{a:.2f}"


# ------------------------------------------------------------------ tipologia
def tipologia_por_regra(txt):
    """Regra genérica: pega nº de quartos e suíte. Devolve None se não der para saber."""
    k = chave(txt or "")
    if not k:
        return None
    if re.search(r"\b(studio|estudio|kitnet|loft)\b", k):
        return "Studio"
    m = re.search(r"\b([1-4]) ?(q|qto|qtos|quarto|quartos|dorm|dorms|dormitorio|dormitorios|d)(s|r)?\b", k)
    if not m:
        return None
    n, unidade, sufixo = int(m.group(1)), m.group(2), m.group(3)
    # "2QS" / "2 Q S" / "suíte" = suíte; "Dormitórios" NÃO é suíte
    suite = (unidade == "q" and sufixo == "s") or bool(re.search(r"\bsuites?\b|\b[1-4] ?q s\b", k))
    base = "1 quarto" if n == 1 else f"{n} quartos"
    com_suite = f"{base} (suíte)"
    if suite and com_suite in TIPOLOGIAS:
        return com_suite
    return base if base in TIPOLOGIAS else None


def resolver_tipologia(original, sugerida, emp, area, gi):
    """Prioridade: correção do usuário por grupo > glossário > regra > sugestão da IA."""
    g = gi["grupo"].get(chave_grupo(emp, original, area))
    if g:
        return g
    comp = chave(original or "").replace(" ", "")
    if comp and comp in gi["tipologia"]:
        return gi["tipologia"][comp]
    r = tipologia_por_regra(original)
    if r:
        return r
    return sugerida if sugerida in TIPOLOGIAS else INDEFINIDA


def canonizar_emp(nome, gi, conhecidos):
    """Alinha o nome ao que já existe na planilha (evita 'Vem Viver Ares' vs 'Vem viver ares')."""
    if nome is None or (not isinstance(nome, str) and pd.isna(nome)) or not str(nome).strip():
        return None
    k = chave(nome)
    if k in gi["empreendimento"]:
        return gi["empreendimento"][k]
    por_chave = {chave(c): c for c in conhecidos}
    if k in por_chave:
        return por_chave[k]
    prox = difflib.get_close_matches(k, list(por_chave), n=1, cutoff=0.88)
    return por_chave[prox[0]] if prox else titulo(nome)


def categoria_vaga(carro, moto):
    """Regra da empresa: unidade com vaga de carro E de moto conta sempre como 'vaga carro'."""
    if pd.isna(carro) and pd.isna(moto):
        return NAO_INFORMADA
    if (0 if pd.isna(carro) else carro) > 0:
        return "vaga carro"
    if (0 if pd.isna(moto) else moto) > 0:
        return "vaga moto"
    return "sem vaga"


def completar_pelo_historico(df, padroes, glos):
    """Quando o documento não informa tipologia e/ou vaga, usa o que a planilha já tem para o empreendimento.

    Só preenche se o histórico (mês mais recente em que o empreendimento aparece) tem UMA única
    tipologia / UMA única vaga; havendo mais de uma, não adivinha (a revisão pergunta ao usuário).
    padroes: {chave(empreendimento): {"tipologias": [...], "vagas": [...]}}.
    A tipologia NÃO é gravada: vira uma sugestão (o usuário confirma na revisão). A vaga é preenchida direto.
    Devolve (df, avisos, sugestoes) com sugestoes = {chave(empreendimento): tipologia}.
    """
    gi = indexar(glos)
    d = df.copy()
    avisos, sugestoes = [], {}
    for emp, idx in d.groupby("empreendimento").groups.items():
        p = padroes.get(chave(emp))
        if not p:
            continue
        sub = d.loc[idx]
        # --- tipologia: o documento não traz nada reconhecível
        if len(p["tipologias"]) == 1:
            def sem_tip(r):
                comp = chave(r["tipologia_original"] or "").replace(" ", "")
                return (tipologia_por_regra(r["tipologia_original"]) is None
                        and comp not in gi["tipologia"]
                        and chave_grupo(r["empreendimento"], r["tipologia_original"], r["area_m2"]) not in gi["grupo"])
            m = sub.apply(sem_tip, axis=1)
            if m.any():
                sugestoes[chave(emp)] = p["tipologias"][0]
                avisos.append(f"{emp}: o documento não informa a tipologia; sugeri '{p['tipologias'][0]}', "
                              f"a única que a planilha tem para esse empreendimento. Confirme na revisão.")
        # --- vaga: o documento não traz colunas de vaga
        if len(p["vagas"]) == 1:
            m = d.loc[idx, "vaga"] == NAO_INFORMADA
            if m.any():
                v = p["vagas"][0]
                carro, moto = (1, 0) if v == "vaga carro" else (0, 1) if v == "vaga moto" else (0, 0)
                d.loc[m[m].index, ["vaga_carro", "vaga_moto", "vaga"]] = [carro, moto, v]
                avisos.append(f"{emp}: o documento não informa vagas; usei '{v}', a única que a planilha "
                              f"tem para esse empreendimento ({int(m.sum())} unidades).")
    return d, avisos, sugestoes


# ---------------------------------------------------------------- normalização
def normalizar(df, glos, conhecidos=()):
    """Aplica glossário + regras. Só mexe em empreendimento/tipologia/status/vaga/tipos numéricos."""
    gi = indexar(glos)
    d = df.copy()
    for c in COLUNAS:
        if c not in d.columns:
            d[c] = None
    for c in ["area_m2", "preco_venda", "preco_avaliacao", "vaga_carro", "vaga_moto", "quantidade"]:
        d[c] = d[c].map(parse_num)
    d["quantidade"] = d["quantidade"].fillna(1).clip(lower=1)
    d["empreendimento"] = d["empreendimento"].map(lambda v: canonizar_emp(v, gi, conhecidos))
    d["tipologia_ia"] = d["tipologia"]
    d["tipologia"] = [resolver_tipologia(o, s, e, a, gi) for o, s, e, a in
                      zip(d["tipologia_original"], d["tipologia_ia"], d["empreendimento"], d["area_m2"])]
    d["status"] = d["status"].map(
        lambda s: gi["status"].get(chave(s), s) if chave(s or "") in gi["status"] else (s if s in STATUS else "desconhecido"))
    d["vaga"] = [categoria_vaga(c, m) for c, m in zip(d["vaga_carro"], d["vaga_moto"])]
    return d[COLUNAS[:6] + COLUNAS[6:] + ["vaga", "tipologia_ia"]].reset_index(drop=True)


# ------------------------------------------------------------------- validação
def validar(df, estoque=("disponivel",)):
    """Devolve uma Series de alertas (texto) alinhada ao índice de df."""
    est = df[df["status"].isin(estoque)]
    med = est.groupby(["empreendimento", "tipologia"]).agg(
        area=("area_m2", "median"), preco=("preco_venda", "median"))
    dup = df.duplicated(["empreendimento", "bloco", "unidade"], keep=False) & df["unidade"].notna()
    out = []
    for i, r in df.iterrows():
        a = []
        if r["status"] == "desconhecido":
            a.append("status desconhecido")
        if dup[i]:
            a.append("unidade duplicada")
        if r["status"] in estoque:
            if r["tipologia"] == INDEFINIDA:
                a.append("tipologia indefinida")
            if r["vaga"] == NAO_INFORMADA:
                a.append("vaga não informada")
            if pd.isna(r["area_m2"]) or not (15 <= r["area_m2"] <= 400):
                a.append("área ausente/atípica")
            if pd.isna(r["preco_venda"]) or r["preco_venda"] <= 0:
                a.append("sem preço de venda")
            key = (r["empreendimento"], r["tipologia"])
            if key in med.index:
                m = med.loc[key]
                if pd.notna(r["preco_venda"]) and pd.notna(m["preco"]) and m["preco"] > 0 \
                        and abs(r["preco_venda"] / m["preco"] - 1) > 0.30:
                    a.append(f"preço fora do padrão do grupo (mediana R$ {m['preco']:,.0f})")
                if pd.notna(r["area_m2"]) and pd.notna(m["area"]) and m["area"] > 0 \
                        and abs(r["area_m2"] / m["area"] - 1) > 0.25:
                    a.append(f"área fora do padrão do grupo (mediana {m['area']:.2f} m²)")
            if pd.notna(r["preco_venda"]) and pd.notna(r["preco_avaliacao"]) and r["preco_venda"] > 0 \
                    and not (0.7 <= r["preco_avaliacao"] / r["preco_venda"] <= 1.3):
                a.append("avaliação destoa do preço de venda")
        out.append("; ".join(a))
    return pd.Series(out, index=df.index, name="alertas")


def reconciliar(df, totais):
    """Compara contagem por status extraída com os totais que o próprio documento declara."""
    msgs = []
    for st_, esperado in (totais or {}).items():
        achado = int(df.loc[df["status"] == st_, "quantidade"].sum())
        if achado != int(esperado):
            msgs.append(f"Documento declara {int(esperado)} '{st_}', mas foram extraídas {achado}.")
    return msgs


# ------------------------------------------------------------------- agregação
def _wmean(g, col, casas=0):
    """Média ponderada por 'quantidade', ignorando vazios; NaN se não houver dado (nunca quebra)."""
    g = g[g[col].notna() & (g[col] > 0)]
    if not len(g):
        return np.nan
    v = float(np.average(g[col], weights=g["quantidade"]))
    return round(v, casas) if casas else float(round(v))


def agregar(df, estoque=("disponivel",)):
    """Unidades -> linhas da planilha (empreendimento x vaga x tipologia).

    'lancadas' só é calculada quando o arquivo traz também unidades vendidas (espelho de vendas);
    nos demais casos fica vazia para ser preenchida/herdada do mês anterior.
    """
    d = df[df["empreendimento"].notna()].copy()
    tem_vendidas = d.groupby("empreendimento")["status"].apply(lambda s: (s == "vendida").any()).to_dict()
    linhas = []
    for (emp, vaga, tip), g in d.groupby(["empreendimento", "vaga", "tipologia"]):
        e = g[g["status"].isin(estoque)]
        base = e if len(e) else g
        linhas.append({
            "empreendimento": emp,
            "lancadas": float(g["quantidade"].sum()) if tem_vendidas.get(emp) else np.nan,
            "estoque": int(e["quantidade"].sum()),
            "area": _wmean(base, "area_m2", 2),
            "vaga": vaga,
            "tipologia": tip,
            "valor": _wmean(base, "preco_venda"),
            "avaliacao": _wmean(base, "preco_avaliacao"),
        })
    return pd.DataFrame(linhas, columns=["empreendimento", "lancadas", "estoque", "area",
                                         "vaga", "tipologia", "valor", "avaliacao"])
