"""Extração com Claude.

- PDF / imagem: a IA lê o documento e devolve uma linha por unidade (JSON com schema).
- Excel: a IA só MAPEIA as colunas e os valores (tipologia, status, nome do empreendimento);
  a leitura das milhares de linhas é feita por pandas. Contagens e médias ficam exatas.

Provedores: Gemini (padrão, plano gratuito) ou Claude. O objeto `llm` é injetado (tem o método .gerar).
"""
import base64
import io
import json
import re

import pandas as pd

from core import COLUNAS, STATUS, TIPOLOGIAS, INDEFINIDA, chave, parse_num

SYSTEM = """Você extrai tabelas de estoque de empreendimentos imobiliários enviadas por corretores no Brasil. Cada arquivo tem layout próprio.

Regras:
1. Uma linha por unidade (apartamento/casa). Se a tabela já vier agregada (ex.: "2Q | 43,5 m² | R$ 300.000 | 12 unidades"), use uma linha por linha da tabela, com `quantidade` = nº de unidades.
2. Copie `tipologia_original` exatamente como está no documento. Em `tipologia` use o enum. Abreviações: Q/Qto/Dorm/D = quarto(s); "S" depois de Q, ou "suíte" = suíte; "R" = unidade adaptável (PCD), não muda o nº de quartos. NÃO invente: se o documento não permite saber (ex.: "Planta Padrão - Sala..."), use "indefinida".
3. Nunca estime números. Campo ausente = null. Valores em reais como número (1271315.52); áreas em m² como número (87.83). Não confunda código/versão da tabela, bônus, SmartPay ou nº de oportunidades com preço ou área.
3b. ÁREA: a planilha de destino usa "Área total" = área interna/privativa + quintal + varanda. Preencha `area_m2` com a área interna/privativa (colunas "M²", "Área interna", "Privativa"), `area_quintal` com o quintal e `area_varanda` com a varanda (0 se a célula está vazia ou "0"; null se o documento não tem essa coluna). Se o documento já traz uma coluna "Área total", use-a em `area_m2` e deixe quintal e varanda null. NÃO faça a soma você mesmo: o sistema soma.
4. `preco_venda` = preço de tabela/venda/imóvel. REGRA DA EMPRESA: se o documento traz preço cheio e também preço promocional/com bônus/com desconto, `preco_venda` é SEMPRE o preço cheio (de tabela, antes de bônus e descontos); nunca o promocional. `preco_avaliacao` = valor de avaliação (Aval., Vlr. Aval.). Se só houver um preço, preencha preco_venda.
5. `vaga_carro` / `vaga_moto` = nº de vagas da unidade. Se a tabela NÃO tem colunas de vaga: null e tabela_tem_colunas_de_vaga=false. Se tem as colunas e a célula está vazia ou "0": 0.
6. `status`: disponivel (livre/estoque), vendida, reservada, em_negociacao, bloqueada. Se o documento só lista estoque e não tem status, use disponivel.
7. Nunca copie nomes de compradores/clientes (nem em `observacao`). Ignore totais e colunas irrelevantes.
8. Percorra a tabela inteira, da primeira à última linha, sem pular nem resumir. Se o documento declara totais (legenda, rodapé), registre em `totais_declarados` usando as chaves de status.
9. Dúvidas e suposições relevantes vão em `avisos`."""

_NUM = {"type": ["number", "null"]}
_STR = {"type": ["string", "null"]}

TOOL_UNIDADES = {
    "name": "registrar_unidades",
    "description": "Registra as unidades extraídas do documento.",
    "input_schema": {
        "type": "object",
        "properties": {
            "unidades": {"type": "array", "items": {
                "type": "object",
                "properties": {
                    "empreendimento": {"type": "string"},
                    "bloco": _STR, "unidade": _STR, "tipologia_original": _STR,
                    "tipologia": {"type": "string", "enum": TIPOLOGIAS + [INDEFINIDA]},
                    "area_m2": _NUM, "area_quintal": _NUM, "area_varanda": _NUM,
                    "preco_venda": _NUM, "preco_avaliacao": _NUM,
                    "vaga_carro": _NUM, "vaga_moto": _NUM,
                    "status": {"type": "string", "enum": STATUS},
                    "quantidade": {"type": "integer"},
                    "observacao": _STR,
                },
                "required": ["empreendimento", "unidade", "tipologia_original", "tipologia",
                             "area_m2", "preco_venda", "status", "quantidade"],
            }},
            "tabela_tem_colunas_de_vaga": {"type": "boolean"},
            "totais_declarados": {"type": "object", "additionalProperties": {"type": "integer"}},
            "avisos": {"type": "array", "items": {"type": "string"}},
        },
        "required": ["unidades", "tabela_tem_colunas_de_vaga", "avisos"],
    },
}

_COL = {"type": ["integer", "null"], "description": "posição da coluna (0 = primeira) ou null"}
CAMPOS_COL = ["empreendimento", "bloco", "unidade", "tipologia", "area_m2", "area_quintal", "area_varanda", "preco_venda",
              "preco_avaliacao", "vaga_carro", "vaga_moto", "vaga_texto", "status", "quantidade"]

TOOL_MAPEAMENTO = {
    "name": "mapear_planilha",
    "description": "Descreve como ler cada aba da planilha.",
    "input_schema": {
        "type": "object",
        "properties": {
            "abas": {"type": "array", "items": {
                "type": "object",
                "properties": {
                    "aba": {"type": "string"},
                    "usar": {"type": "boolean", "description": "false se a aba não tem estoque"},
                    "tabela_estruturada": {"type": "boolean", "description":
                        "true se há uma linha de cabeçalho e uma unidade por linha; false para layouts livres"},
                    "linha_cabecalho": {"type": "integer", "description": "índice 0-based da linha de cabeçalho; -1 se não houver"},
                    "colunas": {"type": "object", "properties": {c: _COL for c in CAMPOS_COL}},
                    "empreendimento_fixo": {"type": ["string", "null"], "description":
                        "nome do empreendimento quando ele só aparece no título/nome da aba"},
                    "preencher_abaixo": {"type": "array", "items": {"type": "string", "enum": CAMPOS_COL},
                                         "description": "campos com células mescladas (valor só na 1ª linha do grupo)"},
                    "mapa_tipologia": {"type": "object", "additionalProperties": {"type": "string"},
                                       "description": "valor original -> tipologia canônica (ou 'indefinida')"},
                    "mapa_status": {"type": "object", "additionalProperties": {"type": "string"}},
                    "mapa_empreendimento": {"type": "object", "additionalProperties": {"type": "string"}},
                    "observacoes": {"type": "string"},
                },
                "required": ["aba", "usar", "tabela_estruturada", "linha_cabecalho", "colunas"],
            }},
            "avisos": {"type": "array", "items": {"type": "string"}},
        },
        "required": ["abas", "avisos"],
    },
}


# ------------------------------------------------------------ provedores de IA
# As "partes" de uma entrada são neutras: ("pdf", bytes) | ("img", bytes, mime) | ("text", str)
import time


def _b64(b):
    return base64.standard_b64encode(b).decode()


def _json_robusto(txt):
    """Lê o JSON da resposta; se vier cortado no meio, recupera as unidades completas."""
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", txt.strip())
    try:
        return json.loads(t)
    except json.JSONDecodeError:
        pass
    i = t.find('"unidades"')
    j = t.find("[", i) if i >= 0 else -1
    if j < 0:
        raise RuntimeError("A IA devolveu uma resposta que não consegui ler como JSON.")
    dec, pos, itens = json.JSONDecoder(), j + 1, []
    while True:
        while pos < len(t) and t[pos] in " \n\r\t,":
            pos += 1
        try:
            obj, pos = dec.raw_decode(t, pos)
        except (json.JSONDecodeError, ValueError):
            break
        itens.append(obj)
    return {"unidades": itens, "tabela_tem_colunas_de_vaga": any(
        (u.get("vaga_carro") is not None or u.get("vaga_moto") is not None) for u in itens),
        "avisos": [f"Resposta da IA veio cortada: recuperei {len(itens)} unidades. "
                   "Ative 'Alta precisão' para dividir a página em faixas."]}


def _transitorio(e):
    m = str(e)
    return any(x in m for x in ("429", "RESOURCE_EXHAUSTED", "500", "503", "504", "UNAVAILABLE",
                                "INTERNAL", "DEADLINE", "overloaded"))


def _com_timeout(fn, seg):
    """Roda fn e desiste depois de 'seg' segundos (o Google às vezes segura o pedido por ~2 min antes de dar 503)."""
    import concurrent.futures as cf
    ex = cf.ThreadPoolExecutor(max_workers=1)
    fut = ex.submit(fn)
    try:
        return fut.result(timeout=seg)
    except cf.TimeoutError:
        raise TimeoutError(f"DEADLINE: sem resposta do Google em {seg}s") from None
    finally:
        ex.shutdown(wait=False)


SCHEMA_PING = {"type": "object", "properties": {"ok": {"type": "boolean"}}}


def _com_retry(fn, tentativas=3, avisar=None, rotulo=""):
    """Plano gratuito: Google às vezes está ocupado (503) ou no limite (429). Espera e avisa na tela."""
    esperas = (10, 25)
    for k in range(tentativas):
        try:
            return fn()
        except Exception as e:  # noqa: BLE001
            if k < tentativas - 1 and _transitorio(e):
                if avisar:
                    avisar(f"Google ocupado ({rotulo}). Nova tentativa em {esperas[k]}s ({k + 1}/{tentativas - 1})…")
                time.sleep(esperas[k])
                continue
            raise


# Ordem de preferência (todos com uso gratuito no AI Studio). Se um estiver sobrecarregado, tenta o próximo.
MODELOS_GEMINI = ["gemini-3.8-flash", "gemini-3.6-flash", "gemini-3.5-flash-lite"]


class LLMGemini:
    """Gemini via google-genai (Interactions API; cai para generate_content em SDK antigo)."""

    def __init__(self, api_key, model=None):
        from google import genai
        self.c = genai.Client(api_key=api_key)
        self.modelos = ([model] if model else []) + [m for m in MODELOS_GEMINI if m != model]
        self.model = self.modelos[0]
        self.avisar = None  # função(texto) opcional: mostra avisos de espera na tela

    def _entrada(self, system, partes, schema):
        instr = (system + "\n\nResponda SOMENTE com um objeto JSON válido, sem texto fora do JSON, "
                 "seguindo este JSON Schema:\n" + json.dumps(schema, ensure_ascii=False))
        out = [{"type": "text", "text": instr}]
        for p in partes:
            if p[0] == "pdf":
                out.append({"type": "document", "data": _b64(p[1]), "mime_type": "application/pdf"})
            elif p[0] == "img":
                out.append({"type": "image", "data": _b64(p[1]), "mime_type": p[2]})
            else:
                out.append({"type": "text", "text": p[1]})
        return out

    def _chamar(self, entrada, schema, model):
        if hasattr(self.c, "interactions"):
            fmt = {"type": "text", "mime_type": "application/json"}
            try:
                return self.c.interactions.create(model=model, input=entrada,
                                                  response_format={**fmt, "schema": schema}).output_text
            except Exception as e:  # noqa: BLE001
                if "INVALID_ARGUMENT" not in str(e) and "400" not in str(e):
                    raise
                # schema complexo demais para o servidor: tenta sem schema (ele continua descrito no texto)
                return self.c.interactions.create(model=model, input=entrada, response_format=fmt).output_text
        from google.genai import types  # SDK antigo
        partes = [x["text"] if x["type"] == "text" else
                  types.Part.from_bytes(data=base64.b64decode(x["data"]), mime_type=x["mime_type"]) for x in entrada]
        r = self.c.models.generate_content(model=model, contents=partes,
                                           config=types.GenerateContentConfig(response_mime_type="application/json"))
        return r.text

    def testar_modelos(self, seg=25):
        """Pergunta simples a todos os modelos AO MESMO TEMPO. Devolve {modelo: (ok, detalhe)}."""
        import concurrent.futures as cf
        ex = cf.ThreadPoolExecutor(max_workers=len(self.modelos))
        entrada = [{"type": "text", "text": 'Responda apenas com o JSON {"ok": true}'}]
        futs = {m: ex.submit(self._chamar, entrada, SCHEMA_PING, m) for m in self.modelos}
        cf.wait(list(futs.values()), timeout=seg)
        res = {}
        for m, f in futs.items():
            if not f.done():
                res[m] = (False, f"sem resposta em {seg}s (provavelmente sobrecarregado)")
            elif f.exception() is not None:
                res[m] = (False, str(f.exception())[:200])
            else:
                res[m] = (True, "ok")
        ex.shutdown(wait=False, cancel_futures=True)
        return res

    def _escolher(self):
        res = self.testar_modelos()
        for m in self.modelos:  # na ordem de preferência
            if res[m][0]:
                return m
        return None

    def gerar(self, partes, tool, system, max_tokens=None):
        schema = tool["input_schema"]
        entrada = self._entrada(system, partes, schema)
        aviso = self.avisar or (lambda _m: None)
        for _ in range(3):
            if getattr(self, "escolhido", None) is None:
                aviso("Procurando um modelo do Gemini disponível…")
                self.escolhido = self._escolher()
                if self.escolhido is None:
                    aviso("Todos os modelos gratuitos estão ocupados. Nova checagem em 30s…")
                    time.sleep(30)
                    continue
            m = self.escolhido
            try:
                txt = _com_timeout(lambda: self._chamar(entrada, schema, m), 240)
            except Exception as e:  # noqa: BLE001
                if not _transitorio(e):
                    raise
                aviso(f"{m} falhou ({str(e)[:70]}). Procurando outro modelo…")
                self.escolhido = None
                continue
            self.model = m
            return _json_robusto(txt)
        raise RuntimeError("Os modelos gratuitos do Gemini estão sobrecarregados agora. "
                           "Tente de novo em alguns minutos (de manhã cedo costuma ser mais livre).")


class LLMClaude:
    def __init__(self, api_key, model="claude-sonnet-5-5"):
        import anthropic
        self.c, self.model = anthropic.Anthropic(api_key=api_key), model
        self.avisar = None

    def gerar(self, partes, tool, system, max_tokens=32000):
        blocos = []
        for p in partes:
            if p[0] == "pdf":
                blocos.append({"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": _b64(p[1])}})
            elif p[0] == "img":
                blocos.append({"type": "image", "source": {"type": "base64", "media_type": p[2], "data": _b64(p[1])}})
            else:
                blocos.append({"type": "text", "text": p[1]})

        def _go():
            with self.c.messages.stream(model=self.model, max_tokens=max_tokens, system=system, tools=[tool],
                                        tool_choice={"type": "tool", "name": tool["name"]},
                                        messages=[{"role": "user", "content": blocos}]) as s:
                return s.get_final_message()
        msg = _com_retry(_go, avisar=self.avisar, rotulo=self.model)
        if msg.stop_reason == "max_tokens":
            raise RuntimeError("A resposta estourou o limite de tamanho. Ative 'Alta precisão'.")
        for b in msg.content:
            if b.type == "tool_use":
                return b.input
        raise RuntimeError("O modelo não devolveu dados estruturados.")


def criar_llm(provedor, api_key, modelo=None):
    if provedor == "claude":
        return LLMClaude(api_key, modelo or "claude-sonnet-5-5")
    return LLMGemini(api_key, modelo)


def _system(glos):
    extra = {k: v for k, v in glos.items() if k in ("termos", "tipologia", "empreendimento") and v}
    return SYSTEM + ("\n\nGlossário do usuário (tem prioridade sobre qualquer suposição):\n"
                     + json.dumps(extra, ensure_ascii=False) if extra else "")


def _texto(nome, dica, ctx=""):
    return (f"Arquivo: {nome}\n{ctx}\nOrientações do usuário sobre este arquivo: {dica or 'nenhuma'}\n"
            "Extraia todas as unidades.")


def _area_total(interna, quintal=None, varanda=None):
    """Área total = interna + quintal + varanda (quintal/varanda vazios contam como 0)."""
    a = interna.map(parse_num)
    for extra in (quintal, varanda):
        if extra is not None:
            a = a + extra.map(parse_num).fillna(0)
    return a


def _df(res, arquivo, aba=None):
    d = pd.DataFrame(res.get("unidades", []))
    for c in COLUNAS:
        if c not in d.columns:
            d[c] = None
    d["arquivo"] = arquivo if aba is None else f"{arquivo} [{aba}]"
    d["area_m2"] = _area_total(d["area_m2"], d.get("area_quintal"), d.get("area_varanda"))
    if not res.get("tabela_tem_colunas_de_vaga", False):
        d["vaga_carro"] = None
        d["vaga_moto"] = None
    return d[COLUNAS]


def _dedupe(d):
    chaves = ["empreendimento", "bloco", "unidade"]
    com_id = d["unidade"].notna()
    return pd.concat([d[~com_id], d[com_id].drop_duplicates(chaves)]).sort_index()


# ----------------------------------------------------------------------- PDF
def _faixas(pdf_bytes, i, n):
    """Renderiza a página i em n faixas horizontais (com cabeçalho repetido) para páginas muito densas."""
    from pdf2image import convert_from_bytes
    img = convert_from_bytes(pdf_bytes, dpi=170, first_page=i + 1, last_page=i + 1)[0]
    w, h = img.size
    topo, ov = int(h * 0.10), int(h * 0.02)

    def blk(im):
        buf = io.BytesIO()
        im.save(buf, "PNG")
        return ("img", buf.getvalue(), "image/png")

    corpo = (h - topo) / n
    for j in range(n):
        y0 = topo + int(j * corpo) - (ov if j else 0)
        y1 = min(h, topo + int((j + 1) * corpo) + ov)
        yield [blk(img.crop((0, 0, w, topo))), blk(img.crop((0, y0, w, y1))),
               ("text", f"Imagem 1 = topo da página (use para entender o significado das colunas). "
                        f"Imagem 2 = faixa {j + 1}/{n} das linhas: extraia SOMENTE as linhas da imagem 2.")]


def _conferir_com_texto(d, texto, pagina):
    """Confere se área e preço extraídos aparecem de fato no texto do PDF (pega leitura trocada de coluna)."""
    nums = {round(parse_num(t), 2) for t in re.findall(r"\d[\d.,]*\d|\d", texto)}
    nums.discard(float("nan"))
    ruins = 0
    if d.empty or "area_m2" not in d or "preco_venda" not in d:
        return []
    for a, p in zip(d["area_m2"], d["preco_venda"]):
        a, p = parse_num(a), parse_num(p)
        if (pd.notna(a) and round(a, 2) not in nums) or (pd.notna(p) and round(p, 2) not in nums):
            ruins += 1
    return [f"Página {pagina}: {ruins} unidade(s) com área ou preço que não aparece no texto do PDF "
            "(possível erro de leitura; confira na tabela de revisão)."] if ruins else []


def extrair_pdf(llm, nome, pdf_bytes, glos, dica="", alta_precisao=False, faixas=3, progresso=None):
    from pypdf import PdfReader, PdfWriter
    reader = PdfReader(io.BytesIO(pdf_bytes))
    n = len(reader.pages)
    frames, avisos, totais, tem_vaga, vistos = [], [], {}, [], []
    for i in range(n):
        if progresso:
            progresso(i, n)
        ctx = f"Página {i + 1} de {n}."
        if vistos:
            ctx += (f" Empreendimentos já vistos nas páginas anteriores: {', '.join(vistos)}. "
                    "Se esta página não repetir o nome, é continuação da mesma tabela.")
        if alta_precisao:
            blocos = list(_faixas(pdf_bytes, i, faixas))
        else:
            w = PdfWriter()
            w.add_page(reader.pages[i])
            buf = io.BytesIO()
            w.write(buf)
            blocos = [[("pdf", buf.getvalue())]]
        try:
            txt_pag = (reader.pages[i].extract_text() or "").replace("\xa0", " ").strip()
        except Exception:  # noqa: BLE001
            txt_pag = ""
        camada = len(txt_pag) > 200  # PDF com texto de verdade (não escaneado)
        if camada and not alta_precisao:
            ctx += ("\n\nTEXTO EXATO DA PÁGINA (camada de texto do PDF). Use-o como fonte dos NÚMEROS "
                    "(área, preços, vagas); o PDF anexo serve para entender quais são as colunas. "
                    "Copie cada valor exatamente como está no texto, sem trocar a coluna de um número:\n"
                    + txt_pag[:60000])
        for bl in blocos:
            res = llm.gerar(bl + [("text", _texto(nome, dica, ctx))], TOOL_UNIDADES, _system(glos))
            d = _df(res, nome)
            if camada:
                avisos += _conferir_com_texto(pd.DataFrame(res.get("unidades", [])), txt_pag, i + 1)
            frames.append(d)
            avisos += res.get("avisos", [])
            totais.update(res.get("totais_declarados") or {})
            tem_vaga.append(bool(res.get("tabela_tem_colunas_de_vaga")))
            vistos = sorted(set(vistos) | set(d["empreendimento"].dropna()))
    df = _dedupe(pd.concat(frames, ignore_index=True)).reset_index(drop=True)
    return {"df": df, "avisos": list(dict.fromkeys(avisos)), "totais": totais}


def extrair_imagem(llm, nome, img_bytes, glos, dica=""):
    mt = "image/png" if nome.lower().endswith(".png") else "image/jpeg"
    res = llm.gerar([("img", img_bytes, mt), ("text", _texto(nome, dica))], TOOL_UNIDADES, _system(glos))
    return {"df": _df(res, nome), "avisos": res.get("avisos", []), "totais": res.get("totais_declarados") or {}}


# --------------------------------------------------------------------- Excel
def _perfil(raw, nome_aba, max_vals=40, max_linhas=15):
    linhas = []
    for i in range(min(max_linhas, len(raw))):
        cel = ["" if pd.isna(v) else str(v)[:40] for v in raw.iloc[i]]
        linhas.append(f"[{i}] " + " | ".join(cel))
    cols = []
    for j in range(raw.shape[1]):
        s = raw.iloc[:, j].dropna().astype(str).str.strip()
        s = s[s != ""]
        vc = s.value_counts()
        vals = ", ".join(f"{k[:40]!r}×{v}" for k, v in vc.head(max_vals).items()) if len(vc) <= max_vals \
            else f"{len(vc)} valores distintos (ex.: {', '.join(repr(x[:30]) for x in vc.index[:5])})"
        cols.append(f"coluna {j}: {vals}")
    return f"### ABA {nome_aba!r}: {raw.shape[0]} linhas x {raw.shape[1]} colunas\nPrimeiras linhas:\n" \
           + "\n".join(linhas) + "\nValores por coluna:\n" + "\n".join(cols)


def _vaga_texto(v):
    k = chave(v) if not (v is None or (not isinstance(v, str) and pd.isna(v))) else ""
    if "moto" in k:
        return (0, 1)
    if k in ("", "0", "nao", "sem vaga", "sem", "n") or k.startswith("sem ") or k.startswith("nao"):
        return (0, 0)
    return (1, 0)


def aplicar_mapeamento(raw, m, arquivo):
    h = m["linha_cabecalho"]
    d = raw.iloc[h + 1:].reset_index(drop=True) if h >= 0 else raw.reset_index(drop=True)
    cols = {k: v for k, v in m["colunas"].items() if v is not None and 0 <= v < d.shape[1]}
    preencher = set(m.get("preencher_abaixo") or [])

    def col(k):
        if k not in cols:
            return pd.Series([None] * len(d), index=d.index, dtype=object)
        s = d.iloc[:, cols[k]]
        return s.ffill() if k in preencher else s

    def txt(s):
        return s.map(lambda v: None if pd.isna(v) or str(v).strip() == "" else str(v).strip())

    def via_mapa(s, mapa):
        mp = {str(k).strip(): v for k, v in (mapa or {}).items()}
        return s.map(lambda v: mp.get(v, v) if v is not None else v)

    out = pd.DataFrame(index=d.index)
    emp = txt(col("empreendimento"))
    if m.get("empreendimento_fixo"):
        emp = pd.Series([m["empreendimento_fixo"]] * len(d), index=d.index)
    out["empreendimento"] = via_mapa(emp, m.get("mapa_empreendimento"))
    out["bloco"] = txt(col("bloco"))
    out["unidade"] = txt(col("unidade"))
    tip = txt(col("tipologia"))
    out["tipologia_original"] = tip
    out["tipologia"] = via_mapa(tip, m.get("mapa_tipologia"))
    for k, dest in [("preco_venda", "preco_venda"), ("preco_avaliacao", "preco_avaliacao")]:
        out[dest] = col(k).map(parse_num)
    # Área total = interna + quintal + varanda (colunas ausentes contam como 0)
    out["area_m2"] = _area_total(col("area_m2"),
                                 col("area_quintal") if "area_quintal" in cols else None,
                                 col("area_varanda") if "area_varanda" in cols else None)
    tem_vaga = any(k in cols for k in ("vaga_carro", "vaga_moto", "vaga_texto"))
    if tem_vaga:
        if "vaga_texto" in cols:
            par = col("vaga_texto").map(_vaga_texto)
            out["vaga_carro"], out["vaga_moto"] = par.map(lambda p: p[0]), par.map(lambda p: p[1])
        else:
            out["vaga_carro"] = col("vaga_carro").map(parse_num).fillna(0)
            out["vaga_moto"] = col("vaga_moto").map(parse_num).fillna(0)
    else:
        out["vaga_carro"] = None
        out["vaga_moto"] = None
    if "status" in cols:
        out["status"] = via_mapa(txt(col("status")), m.get("mapa_status")).fillna("desconhecido")
    else:
        out["status"] = "disponivel"
    out["quantidade"] = col("quantidade").map(parse_num).fillna(1) if "quantidade" in cols else 1
    out["observacao"] = None
    # descarta linhas vazias e de total
    vazia = out["unidade"].isna() & out["area_m2"].isna() & out["preco_venda"].isna()
    total = out[["empreendimento", "unidade", "tipologia_original"]].apply(
        lambda c: c.fillna("").astype(str).str.strip().str.lower().str.startswith("total")).any(axis=1)
    out = out[~(vazia | total)].copy()
    out["arquivo"] = arquivo
    return out[COLUNAS]


def _texto_livre(llm, nome, raw, glos, dica, aba, progresso=None, bloco=120):
    frames, avisos, totais, tv = [], [], {}, []
    linhas = [f"L{i}: " + " | ".join("" if pd.isna(v) else str(v) for v in r)
              for i, r in raw.iterrows() if not r.isna().all()]
    for ini in range(0, len(linhas), bloco):
        if progresso:
            progresso(ini, len(linhas))
        txt = "\n".join(linhas[ini:ini + bloco])
        res = llm.gerar([("text", f"{_texto(nome, dica, f'Aba {aba!r}.')}\n\n{txt}")], TOOL_UNIDADES, _system(glos))
        frames.append(_df(res, nome, aba))
        avisos += res.get("avisos", [])
        totais.update(res.get("totais_declarados") or {})
    return (pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=COLUNAS)), avisos, totais


def extrair_excel(llm, nome, xlsx_bytes, glos, dica="", progresso=None):
    abas = pd.read_excel(io.BytesIO(xlsx_bytes), sheet_name=None, header=None, dtype=object)
    perfis = "\n\n".join(_perfil(r, n) for n, r in abas.items() if not r.empty)
    res = llm.gerar(
                  [("text",
                    f"Arquivo: {nome}\nOrientações do usuário: {dica or 'nenhuma'}\n\n"
                    "Mapeie cada aba com estoque. Nesta planilha, atenção: nomes de coluna podem enganar "
                    "(ex.: uma coluna 'Unidade' pode conter o NOME DO EMPREENDIMENTO e 'Apto' o número da unidade) — "
                    "decida pelo conteúdo dos valores, não só pelo cabeçalho. "
                    "ÁREA: a planilha de destino usa área total = interna + quintal + varanda. Em colunas, area_m2 = área interna/privativa, "
                    "area_quintal = área do quintal (se houver coluna) e area_varanda = área da varanda (se houver coluna); "
                    "se existir uma coluna 'Área total', use-a em area_m2 e deixe quintal e varanda null. "
                    "Em mapa_tipologia e mapa_status inclua TODOS os valores distintos que aparecem.\n\n" + perfis)],
                  TOOL_MAPEAMENTO, _system(glos), max_tokens=16000)
    frames, avisos, totais = [], list(res.get("avisos", [])), {}
    for m in res["abas"]:
        if not m["usar"] or m["aba"] not in abas:
            continue
        raw = abas[m["aba"]]
        if m["tabela_estruturada"]:
            frames.append(aplicar_mapeamento(raw, m, f"{nome} [{m['aba']}]"))
            if "status" not in {k for k, v in m["colunas"].items() if v is not None}:
                avisos.append(f"Aba {m['aba']!r}: sem coluna de status — assumi que todas as unidades estão disponíveis.")
        else:
            d, av, tt = _texto_livre(llm, nome, raw, glos, dica, m["aba"], progresso)
            frames.append(d)
            avisos += [f"Aba {m['aba']!r} sem formato de tabela: lida em modo texto."] + av
            totais.update(tt)
        if m.get("observacoes"):
            avisos.append(f"Aba {m['aba']!r}: {m['observacoes']}")
    df = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=COLUNAS)
    return {"df": df, "avisos": list(dict.fromkeys(avisos)), "totais": totais}


# ------------------------------------------------------------------ despacho
def extrair_arquivo(llm, nome, conteudo, glos, dica="", alta_precisao=False, faixas=3, progresso=None):
    ext = nome.lower().rsplit(".", 1)[-1]
    if ext == "pdf":
        return extrair_pdf(llm, nome, conteudo, glos, dica, alta_precisao, faixas, progresso)
    if ext in ("xlsx", "xlsm", "xls"):
        return extrair_excel(llm, nome, conteudo, glos, dica, progresso)
    if ext in ("png", "jpg", "jpeg"):
        return extrair_imagem(llm, nome, conteudo, glos, dica)
    raise ValueError(f"Formato não suportado: {ext}")
