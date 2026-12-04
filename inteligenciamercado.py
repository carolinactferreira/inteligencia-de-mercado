import io
import json
import os

import pandas as pd
import streamlit as st

import core
import extractor
import sheets

st.set_page_config(page_title="Inteligência de Mercado — Estoque", layout="wide")
BASE = os.path.dirname(__file__)
ESTOQUE_OPCOES = ["disponivel", "reservada", "em_negociacao", "bloqueada"]


def secret(k, default=None):
    try:
        return st.secrets.get(k, default)
    except Exception:
        return default


# ------------------------------------------------------------------ conexões
@st.cache_resource
def conectar(sheet_id, info_json):
    return sheets.abrir(sheet_id, json.loads(info_json))


def glossario_base():
    with open(os.path.join(BASE, "glossario_inicial.json"), encoding="utf-8") as f:
        return json.load(f)


# Provedor de IA: "gemini" (padrão, plano gratuito) ou "claude" (pago). Troca só nos Secrets.
provedor = secret("PROVEDOR", "gemini")
if provedor == "claude":
    api_key, modelo = secret("ANTHROPIC_API_KEY"), secret("CLAUDE_MODEL", "claude-sonnet-5-5")
else:
    api_key, modelo = secret("GEMINI_API_KEY"), secret("GEMINI_MODEL", "gemini-3.8-flash")
plano_gratuito = provedor == "gemini" and secret("GEMINI_PLANO", "gratuito") == "gratuito"
sh, erro_sheet = None, None
if secret("SHEET_ID") and secret("gcp_service_account"):
    try:
        sh = conectar(secret("SHEET_ID"), json.dumps(dict(secret("gcp_service_account"))))
    except Exception as e:  # noqa: BLE001
        erro_sheet = str(e)

if "glos" not in st.session_state:
    g = glossario_base()
    if sh:
        try:
            g = core.mesclar_glossario(g, sheets.ler_glossario(sh))
        except Exception:  # noqa: BLE001
            pass
    st.session_state.glos = g
if "conhecidos" not in st.session_state:
    try:
        st.session_state.conhecidos = sheets.empreendimentos_conhecidos(sh) if sh else []
    except Exception:  # noqa: BLE001
        st.session_state.conhecidos = []
glos, conhecidos = st.session_state.glos, st.session_state.conhecidos

# ------------------------------------------------------------------- sidebar
with st.sidebar:
    st.header("Configurações")
    st.write(("✅" if api_key else "❌") + f" IA: {provedor} ({modelo})")
    st.write(("✅" if sh else "❌") + " Google Sheets" + (f" — {erro_sheet}" if erro_sheet else ""))
    abas = sheets.abas_mensais(sh) if sh else sheets.MESES
    padrao = sheets.aba_do_mes()
    aba = st.selectbox("Aba de destino (mês)", abas, index=abas.index(padrao) if padrao in abas else 0)
    estoque = st.multiselect("Status que contam como estoque", ESTOQUE_OPCOES, default=["disponivel", "reservada"],
                             help="Reservada e em negociação ainda não são venda fechada: decida como sua empresa conta.")
    alta = st.checkbox("Alta precisão em PDF escaneado/denso", help="Divide cada página em faixas. Mais lento e mais caro.")
    faixas = st.slider("Faixas por página", 2, 5, 3, disabled=not alta)

st.title("📊 Estoque dos concorrentes → Google Sheets")

# ---------------------------------------------------------- 1. upload e leitura
st.subheader("1. Arquivos")
arquivos = st.file_uploader("Tabelas dos corretores (Excel, PDF ou imagem)", accept_multiple_files=True,
                            type=["xlsx", "xlsm", "xls", "pdf", "png", "jpg", "jpeg"])
dicas = {}
ok_privacidade = True
if plano_gratuito:
    st.warning("No plano gratuito do Gemini, o Google pode usar o conteúdo enviado para melhorar seus produtos. "
               "Não envie arquivos com dados pessoais (ex.: espelho de vendas com nomes de compradores).")
    ok_privacidade = st.checkbox("Confirmo que estes arquivos não têm dados pessoais e que posso enviá-los ao Gemini gratuito")
for f in arquivos or []:
    dicas[f.name] = st.text_input(f"Dica para {f.name} (opcional)", key=f"dica_{f.name}",
                                  placeholder="Ex.: empreendimento Upside; sem informação de vagas; preços em R$")

if st.button("Extrair dados", type="primary", disabled=not (arquivos and api_key and ok_privacidade)):
    llm = extractor.criar_llm(provedor, api_key, modelo)
    frames, avisos, totais, sugestoes = [], {}, {}, {}
    for f in arquivos:
        with st.status(f"Lendo {f.name}…", expanded=False) as stt:
            llm.avisar = lambda msg, nome=f.name, stt=stt: stt.update(label=f"{nome}: {msg}")
            try:
                r = extractor.extrair_arquivo(
                    llm, f.name, f.getvalue(), glos, dicas.get(f.name, ""), alta, faixas,
                    progresso=lambda i, n, nome=f.name: stt.update(label=f"Lendo {nome}… ({i + 1}/{n})"))
            except Exception as e:  # noqa: BLE001
                stt.update(label=f"{f.name}: erro", state="error")
                st.error(f"{f.name}: {e}")
                continue
            r["df"] = core.normalizar(r["df"], glos, conhecidos)
            extra = []
            if sh:
                try:
                    r["df"], extra, sug = core.completar_pelo_historico(r["df"], sheets.padroes_empreendimentos(sh), glos)
                    sugestoes.update(sug)
                except Exception as e:  # noqa: BLE001
                    extra = [f"não consegui consultar o histórico da planilha ({str(e)[:80]})"]
            frames.append(r["df"])
            avisos[f.name] = r["avisos"] + extra + core.reconciliar(r["df"], r["totais"])
            stt.update(label=f"{f.name}: {len(r['df'])} linhas (modelo: {llm.model})", state="complete")
    if frames:
        st.session_state.df = pd.concat(frames, ignore_index=True)
        st.session_state.avisos = avisos
        st.session_state.sugestoes = sugestoes
        st.session_state.arquivos = [f.name for f in arquivos]
        st.session_state.pop("agr", None)

if "df" not in st.session_state:
    st.info("Envie os arquivos e clique em **Extrair dados**.")
    st.stop()

df = st.session_state.df
for nome, av in st.session_state.avisos.items():
    for a in av:
        st.warning(f"**{nome}** — {a}")

# ------------------------------------------------- 2. pendências e revisão
st.subheader("2. Revisão")
pend = df[df["tipologia"] == core.INDEFINIDA]
if len(pend):
    st.error(f"{len(pend)} unidades com tipologia que não consegui determinar. Defina abaixo (vale para o grupo todo).")
    grupos = pend.groupby(["empreendimento", "tipologia_original", "area_m2"], dropna=False).size().reset_index(name="n")
    with st.form("pendencias"):
        escolhas = {}
        for i, g in grupos.iterrows():
            c1, c2 = st.columns([3, 2])
            rot = "" if pd.isna(g["tipologia_original"]) else str(g["tipologia_original"])
            c1.write(f"**{g['empreendimento']}** — rótulo: _{rot or '(sem rótulo)'}_ — "
                     f"{g['area_m2']} m² — {g['n']} unidades")
            sug = st.session_state.get("sugestoes", {}).get(core.chave(g["empreendimento"]))
            opcoes = [""] + core.TIPOLOGIAS
            escolhas[i] = c2.selectbox("Tipologia", opcoes, index=opcoes.index(sug) if sug in opcoes else 0,
                                       key=f"pend_{i}", label_visibility="collapsed")
        salvar = st.checkbox("Lembrar essas escolhas nos próximos meses (salva no glossário)", value=True)
        if st.form_submit_button("Aplicar"):
            novas = []
            for i, g in grupos.iterrows():
                t = escolhas[i]
                if not t:
                    continue
                rot = "" if pd.isna(g["tipologia_original"]) else str(g["tipologia_original"])
                m = (df["empreendimento"] == g["empreendimento"]) & (df["tipologia"] == core.INDEFINIDA) & \
                    (df["tipologia_original"].fillna("") == rot) & \
                    (df["area_m2"].fillna(-1) == (-1 if pd.isna(g["area_m2"]) else g["area_m2"]))
                df.loc[m, "tipologia"] = t
                k = core.chave_grupo(g["empreendimento"], g["tipologia_original"], g["area_m2"])
                glos["grupo"][k] = t
                novas.append(("grupo", k, t))
            if salvar and sh and novas:
                sheets.salvar_glossario(sh, novas)
            st.rerun()

df["alertas"] = core.validar(df, tuple(estoque))
com_alerta = df[df["alertas"] != ""]
c1, c2, c3 = st.columns(3)
c1.metric("Unidades lidas", len(df))
c2.metric("Em estoque", int(df.loc[df["status"].isin(estoque), "quantidade"].sum()))
c3.metric("Com alerta", len(com_alerta))
if len(com_alerta):
    with st.expander(f"Ver as {len(com_alerta)} linhas com alerta"):
        st.dataframe(com_alerta, use_container_width=True)

st.caption("Edite qualquer célula se a leitura estiver errada. As linhas ficam na ordem original.")
editado = st.data_editor(
    df.drop(columns=["tipologia_ia"], errors="ignore"), use_container_width=True, height=380, key="editor",
    disabled=["arquivo", "alertas", "vaga"],
    column_config={
        "tipologia": st.column_config.SelectboxColumn(options=core.TIPOLOGIAS + [core.INDEFINIDA]),
        "status": st.column_config.SelectboxColumn(options=core.STATUS),
    })
editado["vaga"] = [core.categoria_vaga(c, m) for c, m in zip(editado["vaga_carro"], editado["vaga_moto"])]
st.session_state.df = editado.assign(tipologia_ia=df.get("tipologia_ia"))
df = st.session_state.df

buf = io.BytesIO()
df.to_excel(buf, index=False)
st.download_button("⬇️ Baixar unidades (Excel)", buf.getvalue(), "unidades_extraidas.xlsx")

# --------------------------------------------------------------- 3. agregado
st.subheader("3. Tabela para o dashboard")
if st.button("Gerar tabela agregada"):
    agr = core.agregar(df, tuple(estoque))
    st.session_state.agr = agr
if "agr" in st.session_state:
    agr = st.session_state.agr
    emps = sorted(agr["empreendimento"].unique())
    sel = st.multiselect("Empreendimentos a gravar", emps,
                         default=[e for e in emps if e in conhecidos] or emps,
                         help="Os que já existem na planilha vêm marcados; os novos ficam de fora até você incluí-los.")
    agr = agr[agr["empreendimento"].isin(sel)].reset_index(drop=True)
    if sh and agr["lancadas"].isna().any():
        ant = sheets.lancadas_anteriores(sh, aba)
        agr["lancadas"] = [r["lancadas"] if pd.notna(r["lancadas"]) else ant.get(
            sheets._key(r["empreendimento"], r["vaga"], r["tipologia"]), float("nan")) for _, r in agr.iterrows()]
    st.caption("“Unidades lançadas” vem do arquivo (espelho de vendas) ou do mês anterior; se estiver vazia, preencha.")
    agr = st.data_editor(agr, use_container_width=True, key="agr_ed",
                         disabled=[c for c in agr.columns if c != "lancadas"])

    problemas = []
    if (agr["tipologia"] == core.INDEFINIDA).any():
        problemas.append("há linhas com tipologia indefinida")
    if (agr["vaga"] == core.NAO_INFORMADA).any():
        problemas.append("há linhas com vaga não informada (ajuste vaga_carro/vaga_moto na revisão, ou use 0 para sem vaga)")
    if (agr["lancadas"].isna()).any():
        st.warning("Algumas linhas estão sem 'unidades lançadas'. Pode gravar assim: a coluna fica "
                   "intocada na planilha e você preenche direto lá.")
    excede = agr[(agr["lancadas"] < agr["estoque"]).fillna(False)]
    if len(excede):
        # aviso, não bloqueio: as "lançadas" são mantidas por você na planilha e podem estar defasadas
        st.warning("Estoque maior que lançadas em: " + "; ".join(
            f"{r.empreendimento} / {r.vaga} / {r.tipologia} (estoque {int(r.estoque)}, lançadas {int(r.lancadas)})"
            for r in excede.itertuples()) + ". Confira o número de lançadas na planilha.")
    for p in problemas:
        st.error(p)

    # ------------------------------------------------------------ 4. gravar
    st.subheader("4. Gravar no Google Sheets")
    buf2 = io.BytesIO()
    agr.to_excel(buf2, index=False)
    st.download_button("⬇️ Baixar tabela agregada", buf2.getvalue(), "agregado.xlsx")
    if sh:
        zerar = st.checkbox("Zerar o estoque de linhas antigas que não aparecem mais nos arquivos "
                            "(o estoque da planilha sempre é substituído pelo extraído; desmarque só se o arquivo cobre parte do empreendimento)",
                            value=True)
        plano = sheets.planejar(sh, aba, agr, zerar)
        st.write(f"Prévia da aba **{aba}**: {(plano['acao'] == 'adicionar').sum()} novas, "
                 f"{(plano['acao'] == 'atualizar').sum()} atualizadas, {(plano['acao'] == 'zerar estoque').sum()} zeradas.")
        st.dataframe(plano, use_container_width=True)
        if not plano.empty:
            sem_cidade = plano[(plano["acao"] == "adicionar") & (plano["cidade"].fillna("") == "")]
            if len(sem_cidade):
                st.warning("Linhas novas sem Cidade/Incorporadora (empreendimento ainda não existe na planilha): "
                           + ", ".join(sorted(set(sem_cidade["empreendimento"])))
                           + ". Preencha essas duas colunas na planilha depois de gravar.")
        if st.button("✅ Gravar na planilha", type="primary", disabled=bool(problemas) or plano.empty):
            n = sheets.gravar(sh, aba, plano)
            sheets.registrar_log(sh, st.session_state.arquivos, aba, n)
            st.success(f"{n} linhas gravadas na aba {aba}. O dashboard já pode ler os dados novos.")
    else:
        st.info("Google Sheets não configurado: baixe a tabela agregada acima ou veja o README.")
