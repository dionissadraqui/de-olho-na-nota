#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
PAINEL CT-e / NF-e  (módulo do painel unificado Luft)

Este arquivo é usado pelo app.py (painel de separação). Ele NÃO abre sozinho:
o app.py carrega as planilhas e chama estas funções.

    pc.preparar(dias)   -> lê o relatório do WMS + planilha de CT-e (da sessão) e cruza as chaves
    pc.render(dados)    -> desenha o painel CT-e / NF-e completo (cards, filtros, relatório, prazo)

Regra: a CHAVE_DE_ACESSO da NF-e (WMS, só transportadora com "LUFT") é procurada na coluna
"Chave NFe" da planilha de CT-e.  Achou = CT-e EMITIDO | não achou = CT-e PENDENTE.
0 dia (NF-e de hoje) = DENTRO DO PRAZO | 1 dia ou mais = FORA DO PRAZO.

Os dados das planilhas NUNCA são alterados: o painel apenas lê.
"""

from __future__ import annotations

import base64
import hashlib
import html
import io
import re
import smtplib
import ssl
import subprocess
import sys
import tempfile
import unicodedata
from datetime import date, datetime
from email.message import EmailMessage
from email.utils import formataddr, formatdate
from pathlib import Path

import pandas as pd
import streamlit as st

# =============================================================================
# CONFIGURAÇÕES DE E-MAIL  (vêm do .streamlit/secrets.toml, as mesmas do app.py)
# =============================================================================
def _secret(chave: str, padrao=""):
    try:
        return st.secrets[chave]
    except Exception:
        return padrao


REMETENTE_EMAIL = _secret("REMETENTE_EMAIL")
REMETENTE_SENHA_APP = _secret("REMETENTE_SENHA_APP")
EMAIL_NOME_REMETENTE = "Painel NF-e e CT-e - NAO RESPONDER"
SMTP_SERVER, SMTP_PORT = "smtp.gmail.com", 465
EMAIL_DESTINATARIOS_RELATORIO = list(_secret("DESTINATARIOS", []))

ASSUNTO_RELATORIO = "Relatório NF-e/CT-e - pendências fora do prazo"  # o painel põe "Bom dia!/Boa tarde!/Boa noite!" antes
RELATORIO_MAX_LINHAS = 40      # máximo de notas na tabela do relatório em HTML (versão de reserva)

# ---- PRINT DO PAINEL CT-e (foto no corpo do e-mail do relatório CT-e) -----------
PRINT_LARGURA = 1500           # largura da "tela" fotografada (px)
PRINT_ESCALA = 1.5             # nitidez: 1 = normal | 1.5 = boa | 2 = máxima (arquivo maior)
PRINT_MAX_LINHAS = 90          # máximo de notas na foto (mantém tudo em UMA página)
PRINT_MOSTRAR_CHAVE = True     # False = tira a coluna CHAVE NF-e da foto

PASTA = Path(__file__).resolve().parent  # pasta do projeto (luft.png fica aqui)


@st.cache_resource(show_spinner="Preparando o gerador de print (só na 1ª vez)...")
def _instalar_chromium() -> bool:
    """Baixa o Chromium do Playwright uma vez por inicialização do servidor (necessário no Streamlit Cloud)."""
    try:
        r = subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"],
                           capture_output=True, text=True, timeout=300)
        return r.returncode == 0
    except Exception:
        return False

# =============================================================================
# CONFIGURAÇÃO
# =============================================================================

# ---- REGRAS DA PLANILHA 1 (relatório do WMS) -------------------------------------------------
COL_WMS_CHAVE = "CHAVE_DE_ACESSO"             # chave da NF-e
COL_WMS_TRANSP = "DOCUMENTO_TRANSP_NOME"      # transportadora
COL_WMS_NF = "NOTA_FISCAL"
COL_WMS_CLIENTE = "CLIENTE_DESTINATARIO"
COL_WMS_DATA_NFE = "DATA_EMISSAO"             # vira "DATA NF-e"  (base do prazo)
COL_WMS_DATA_LANC = "DATA_CADASTRO"           # vira "DATA LANÇAMENTO" (janela de dias e ordenação)
COL_WMS_TIPO = "NF_TIPO"                      # ENTRADA / SAIDA (opcional)
COL_WMS_DEPOSITANTE = "DEPOSITANTE"           # depositante da nota (opcional)
TRANSPORTADORA_FILTRO = "LUFT"                # só entra quem tiver este texto em DOCUMENTO_TRANSP_NOME
NF_TIPO_ACEITOS: list[str] = []               # [] = todas | ["SAIDA"] = só saídas | ["ENTRADA"] = só entradas
DIAS_PADRAO = 30                    # valor inicial do filtro (você pode digitar qualquer valor de 1 a 365)
PRAZO_DIAS = 0                      # NF-e de hoje (0 dia) sem CT-e = DENTRO DO PRAZO | 1 dia ou mais = FORA DO PRAZO

# Card clicado -> (coluna filtrada, valores aceitos, título mostrado acima da tabela)
FILTRO_KPI = {
    "total":     ("__na_janela", [True], "Total de NF-e (dentro da janela de dias)"),
    "emitidos":  ("__cte_status", ["EMITIDO"], "CT-e Emitidos"),
    "pendentes": ("__cte_status", ["PENDENTE"], "CT-e Pendentes"),
    "perf":      ("__cte_status", ["EMITIDO", "PENDENTE"], "Performance (emitidos + pendentes na janela)"),
    "dentro":    ("__prazo", ["DENTRO DO PRAZO"], "Dentro do prazo"),
    "fora":      ("__prazo", ["FORA DO PRAZO"], "Fora do prazo"),
}
FUSO = "America/Sao_Paulo"

LINHAS_NO_QUADRO = 90          # quantas linhas aparecem no quadro (mais recentes primeiro)

# Colunas exibidas no quadro, na ordem da planilha (nomes comparados sem acento/maiúscula)
COLUNAS_PAINEL = [
    "CHAVE NF-e", "NF-e", "CLIENTE", "DEPOSITANTE", "TIPO",
    "DATA LANÇAMENTO",
]

# Se a detecção automática errar algum cabeçalho, force aqui. Exemplo:
#   MAPEAMENTO_MANUAL = {"cliente": "RAZÃO SOCIAL", "status": "SITUAÇÃO NF-e"}
# Campos: chave, nf, cte, cliente, responsavel, data_nfe, data_lanc, status
MAPEAMENTO_MANUAL: dict[str, str] = {}

# Registros repetidos (mesma chave): "last" mantém a linha mais recente da planilha.
MANTER_DUPLICADO = "last"

# REGRA A CONFIRMAR COM O PROCESSO: sem coluna de status na planilha, nota com
# Data NF-e preenchida é considerada EMITIDA. Nota SEM Data NF-e NUNCA é marcada
# como pendente automaticamente: fica "A CLASSIFICAR". Troque para False se a
# regra do processo for diferente (tudo sem status explícito ficará A CLASSIFICAR).
DATA_NFE_PREENCHIDA_IMPLICA_EMITIDA = True
# =============================================================================
# REGRAS DE NEGÓCIO (funções separadas e documentadas)
# =============================================================================
STATUS_EMITIDA = "EMITIDA"
STATUS_PENDENTE = "PENDENTE"
STATUS_AGUARDANDO = "AGUARDANDO"
STATUS_ERRO = "COM ERRO"
STATUS_CLASSIFICAR = "A CLASSIFICAR"

# Texto da coluna de status da planilha -> status do painel.
# (Ordem importa: a primeira regra que casar vence.) Ajuste conforme o processo.
REGRAS_STATUS_TEXTO: list[tuple[tuple[str, ...], str]] = [
    (("ERRO", "REJEIT", "DENEG"), STATUS_ERRO),
    (("EMITID", "AUTORIZ", "CONCLU", "FINALIZ", "LANCAD"), STATUS_EMITIDA),
    (("PENDEN",), STATUS_PENDENTE),
    (("AGUARD",), STATUS_AGUARDANDO),
]

ERRO_RE = re.compile(
    r"^#(N/D|N/A|REF!|VALOR!|VALUE!|DIV/0!|NOME\?|NAME\?|N[UÚ]M!|NUM!|NULL!|NULO!|SPILL!|CALC!|GETTING_DATA)",
    re.IGNORECASE,
)


def normalizar(texto: object) -> str:
    """Normaliza cabeçalhos/textos: sem acento, MAIÚSCULO, só letras/números."""
    s = unicodedata.normalize("NFKD", str(texto))
    s = "".join(c for c in s if not unicodedata.combining(c)).upper()
    return re.sub(r"[^A-Z0-9]+", " ", s).strip()


def eh_erro(valor: object) -> bool:
    """True para erros de fórmula do Excel (#N/D, #REF!, #VALOR!...)."""
    return isinstance(valor, str) and bool(ERRO_RE.match(valor.strip()))


def texto(valor: object) -> str:
    """Converte uma célula em texto limpo ('' para vazio)."""
    if valor is None:
        return ""
    try:
        if pd.isna(valor):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(valor, bool):
        return str(valor)
    if isinstance(valor, float):
        return format(valor, ".0f") if valor.is_integer() else str(valor)
    if isinstance(valor, (pd.Timestamp, datetime)):
        return valor.strftime("%d/%m/%Y %H:%M")
    return str(valor).strip()


def classificar_status(status_planilha: str, tem_data_nfe: bool, erro_critico: bool) -> str:
    """Classifica o status de UMA nota.

    Ordem de decisão:
      1. Erro de fórmula em coluna crítica (chave, NF-e, Data NF-e, status)
         -> "COM ERRO" (a classificação não é confiável).
      2. Existe texto de status na planilha -> traduzido por REGRAS_STATUS_TEXTO;
         texto desconhecido -> "A CLASSIFICAR".
      3. Sem status na planilha: Data NF-e preenchida -> "EMITIDA" (se
         DATA_NFE_PREENCHIDA_IMPLICA_EMITIDA); caso contrário "A CLASSIFICAR".
         Nota sem Data NF-e NÃO é considerada pendente automaticamente.
    """
    if erro_critico:
        return STATUS_ERRO
    s = normalizar(status_planilha)
    if s:
        for palavras, status in REGRAS_STATUS_TEXTO:
            if any(p in s for p in palavras):
                return status
        return STATUS_CLASSIFICAR
    if tem_data_nfe and DATA_NFE_PREENCHIDA_IMPLICA_EMITIDA:
        return STATUS_EMITIDA
    return STATUS_CLASSIFICAR


def gerar_id(chave: str, partes: list[str], valores_linha: list[str]) -> str:
    """Identificador estável do registro.

    Usa a CHAVE NF-e. Sem chave: hash de NF-e + CT-e + cliente + datas. Se nem
    isso existir, hash do conteúdo completo da linha.
    """
    if chave:
        return chave
    base = "|".join(partes)
    if not base.strip("|"):
        base = "|".join(valores_linha)
    return "H:" + hashlib.md5(base.encode("utf-8", "ignore")).hexdigest()[:16]


# =============================================================================
# LEITURA DA PLANILHA
# =============================================================================
ALIASES: dict[str, list[str]] = {
    "chave": ["CHAVE NF E", "CHAVE NFE", "CHAVE DE ACESSO", "CHAVE ACESSO", "CHAVE"],
    "nf": ["NF E", "NFE", "NF", "NOTA FISCAL", "NUMERO NF E", "NUMERO NF", "NUMERO NFE",
           "N NF E", "N NF", "NUM NF", "NUMERO DA NF", "NUMERO DA NOTA", "NOTA"],
    "cte": ["CT E", "CTE", "NUMERO CT E", "NUMERO CTE", "N CT E", "N CTE", "NUM CTE", "CONHECIMENTO"],
    "cliente": ["CLIENTE", "NOME CLIENTE", "RAZAO SOCIAL", "DESTINATARIO", "NOME"],
    "responsavel": ["RESPONSAVEL", "RESP", "ANALISTA", "USUARIO", "OPERADOR"],
    "data_nfe": ["DATA NF E", "DATA NFE", "DATA DA NF E", "DATA EMISSAO", "DATA DE EMISSAO",
                 "EMISSAO", "DATA EMISSAO NF E"],
    "data_lanc": ["DATA LANCAMENTO", "DATA DE LANCAMENTO", "DATA DO LANCAMENTO", "DT LANCAMENTO",
                  "DATA LANC", "LANCAMENTO", "DATA REGISTRO"],
    "status": ["STATUS", "SITUACAO", "STATUS NF E", "STATUS NFE"],
}
ORDEM_CAMPOS = ["chave", "data_lanc", "data_nfe", "cte", "nf", "cliente", "responsavel", "status"]


def _tem_lanc(t: set[str]) -> bool:
    return any(x.startswith("LANC") for x in t)


FALLBACK = {
    "chave": lambda t: "CHAVE" in t,
    "data_lanc": lambda t: "DATA" in t and _tem_lanc(t),
    "data_nfe": lambda t: "DATA" in t and bool({"NF", "NFE", "EMISSAO"} & t) and not _tem_lanc(t),
    "cte": lambda t: bool({"CTE", "CT"} & t) and not ({"CHAVE", "DATA", "VALOR", "STATUS"} & t),
    "nf": lambda t: bool({"NF", "NFE", "NOTA"} & t) and not ({"CHAVE", "DATA", "CTE", "CT", "VALOR", "STATUS", "SITUACAO"} & t),
    "cliente": lambda t: bool({"CLIENTE", "DESTINATARIO", "TOMADOR"} & t),
    "responsavel": lambda t: bool({"RESPONSAVEL", "RESP", "ANALISTA", "USUARIO", "OPERADOR"} & t),
    "status": lambda t: bool({"STATUS", "SITUACAO"} & t),
}


class PlanilhaIndisponivel(Exception):
    """Arquivo ausente, bloqueado ou ainda sendo gravado."""


class AbaNaoEncontrada(Exception):
    """A aba pedida não existe no arquivo."""


class ColunasAusentes(Exception):
    """O arquivo não tem as colunas do relatório do WMS."""


def _so_digitos(v: object) -> str:
    return re.sub(r"\D", "", "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v))


def _localizar_cabecalho_wms(bruto: pd.DataFrame) -> int | None:
    """Linha (0-based) que contém CHAVE_DE_ACESSO e DOCUMENTO_TRANSP_NOME (procura nas 15 primeiras)."""
    alvo = {normalizar(COL_WMS_CHAVE), normalizar(COL_WMS_TRANSP)}
    for i in range(min(15, len(bruto))):
        if alvo <= {normalizar(texto(v)) for v in bruto.iloc[i].tolist()}:
            return i
    return None


def adaptar_wms(bruto: pd.DataFrame) -> pd.DataFrame:
    """Converte o relatório do WMS na tabela que o painel já entende.

    * mantém só as linhas em que DOCUMENTO_TRANSP_NOME contém TRANSPORTADORA_FILTRO ("LUFT");
    * o relatório vem 1 linha por ITEM da nota -> fica 1 linha por CHAVE_DE_ACESSO;
    * entrega as colunas: CHAVE NF-e | NF-e | CLIENTE | DATA NF-e | DATA LANÇAMENTO
      (mesmos nomes que o painel sempre usou, por isso tela/filtros/e-mail não mudam).
    """
    if bruto.empty:
        raise PlanilhaIndisponivel("a planilha está vazia")
    h = _localizar_cabecalho_wms(bruto)
    if h is None:
        raise ColunasAusentes(f"não achei as colunas {COL_WMS_CHAVE} e {COL_WMS_TRANSP}")
    nomes = [normalizar(texto(v)) for v in bruto.iloc[h].tolist()]
    dados = bruto.iloc[h + 1:].copy()
    dados.columns = nomes

    def col(nome: str, obrigatoria: bool = True) -> pd.Series | None:
        n = normalizar(nome)
        if n in nomes:
            return dados[n]
        if obrigatoria:
            raise ColunasAusentes(f"coluna {nome} não encontrada")
        return None

    chave = col(COL_WMS_CHAVE).map(_so_digitos)
    transp = col(COL_WMS_TRANSP).map(lambda v: normalizar(texto(v)))
    nf = col(COL_WMS_NF).map(texto)
    cliente = col(COL_WMS_CLIENTE).map(texto)
    d_emis, d_cad = col(COL_WMS_DATA_NFE), col(COL_WMS_DATA_LANC)
    tipo = col(COL_WMS_TIPO, obrigatoria=False)
    depositante = col(COL_WMS_DEPOSITANTE, obrigatoria=False)

    ok = transp.str.contains(normalizar(TRANSPORTADORA_FILTRO), regex=False) & (chave.str.len() == 44)
    if NF_TIPO_ACEITOS and tipo is not None:
        aceitos = {normalizar(t) for t in NF_TIPO_ACEITOS}
        ok &= tipo.map(lambda v: normalizar(texto(v))).isin(aceitos)

    tipo_txt = (tipo.map(lambda v: normalizar(texto(v))) if tipo is not None
                else pd.Series("", index=dados.index))          # ENTRADA / SAIDA (sem acento, maiúsculo)
    depos_txt = (depositante.map(texto) if depositante is not None
                 else pd.Series("", index=dados.index))         # nome do depositante, como está na planilha
    out = pd.DataFrame({"CHAVE NF-e": chave, "NF-e": nf, "CLIENTE": cliente,
                        "DEPOSITANTE": depos_txt, "TIPO": tipo_txt,
                        "DATA NF-e": d_emis, "DATA LANÇAMENTO": d_cad})[ok]
    out = out.drop_duplicates("CHAVE NF-e", keep="first")      # 1 linha por nota (o WMS repete por item)
    cab = pd.DataFrame([list(out.columns)], index=[h], columns=out.columns)
    final = pd.concat([cab, out])                              # índice = posição original -> nº da linha no Excel
    final.columns = range(final.shape[1])
    return final


# =============================================================================
# LEITURA DAS PLANILHAS (a partir dos bytes enviados; nada é gravado em disco)
# =============================================================================
@st.cache_data(show_spinner=False, max_entries=4)
def ler_planilha(nome: str, dados: bytes) -> pd.DataFrame:
    """Lê o relatório do WMS (.xlsx, .xls ou .csv) como tabela com cabeçalho. Usado pelos dois painéis."""
    f = io.BytesIO(dados)
    if nome.lower().endswith(".csv"):
        df = pd.read_csv(f, sep=None, engine="python", dtype=str)
    else:
        df = pd.read_excel(f, dtype=object)
    return df.fillna("")


def _bruto_do_df(df: pd.DataFrame) -> pd.DataFrame:
    """Devolve a tabela no formato 'sem cabeçalho' (1ª linha = nomes) que o adaptar_wms espera."""
    n = df.shape[1]
    cab = pd.DataFrame([list(df.columns)], columns=range(n))
    corpo = df.copy()
    corpo.columns = range(n)
    return pd.concat([cab, corpo], ignore_index=True)


@st.cache_data(show_spinner=False, max_entries=4)
def ler_wms_cte(nome: str, dados: bytes):
    """Relatório do WMS -> (tabela do painel CT-e, informações). Só linhas da transportadora LUFT."""
    return processar(adaptar_wms(_bruto_do_df(ler_planilha(nome, dados))))


def _detectar_cabecalho(bruto: pd.DataFrame) -> int:
    """Linha de cabeçalho = a das 15 primeiras com mais nomes conhecidos."""
    todos = {a for lst in ALIASES.values() for a in lst}
    melhor, pontos = 0, 0
    for i in range(min(15, len(bruto))):
        p = sum(1 for v in bruto.iloc[i].tolist() if normalizar(texto(v)) in todos)
        if p > pontos:
            melhor, pontos = i, p
    return melhor if pontos >= 2 else 0


def mapear_colunas(colunas: list[str]) -> dict[str, str | None]:
    """Campo canônico -> nome do cabeçalho original (None se não achado)."""
    mapa: dict[str, str | None] = {}
    usados: set[str] = set()
    for campo in ORDEM_CAMPOS:
        achado = None
        manual = MAPEAMENTO_MANUAL.get(campo)
        if manual and manual in colunas:
            achado = manual
        if achado is None:
            for alias in ALIASES[campo]:
                achado = next((c for c in colunas if c not in usados and normalizar(c) == alias), None)
                if achado:
                    break
        if achado is None:
            achado = next((c for c in colunas
                           if c not in usados and FALLBACK[campo](set(normalizar(c).split()))), None)
        mapa[campo] = achado
        if achado:
            usados.add(achado)
    return mapa


def converter_datas(serie: pd.Series) -> pd.Series:
    """Converte datas reais, serial do Excel e textos (dd/mm/aaaa) em Timestamp; resto vira NaT."""
    vazio = pd.Series(pd.NaT, index=serie.index, dtype="datetime64[ns]")
    if serie.empty:
        return vazio
    partes = []
    m_dt = serie.map(lambda v: isinstance(v, (pd.Timestamp, datetime, date)) and not pd.isna(v))
    m_num = serie.map(lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
                      and v == v and 20000 <= v <= 80000)
    m_str = serie.map(lambda v: isinstance(v, str) and v.strip() != "" and not eh_erro(v))
    if m_dt.any():
        partes.append(pd.Series(pd.to_datetime(serie[m_dt].map(pd.Timestamp).tolist(), errors="coerce"),
                                index=serie.index[m_dt]))
    if m_num.any():
        base = pd.Timestamp("1899-12-30")
        partes.append(pd.Series(base + pd.to_timedelta(serie[m_num].astype(float), unit="D"),
                                index=serie.index[m_num]))
    if m_str.any():
        try:
            conv = pd.to_datetime(serie[m_str].str.strip().tolist(), errors="coerce",
                                  dayfirst=True, format="mixed")
        except Exception:
            conv = [pd.NaT] * int(m_str.sum())
        partes.append(pd.Series(conv, index=serie.index[m_str]))
    if not partes:
        return vazio
    res = pd.to_datetime(pd.concat(partes).reindex(serie.index), errors="coerce")
    if getattr(res.dt, "tz", None) is not None:
        res = res.dt.tz_localize(None)
    return res
def processar(bruto: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Transforma a aba bruta em tabela do painel.

    * Mantém TODAS as colunas originais com seus nomes (valores intactos).
    * Acrescenta colunas auxiliares iniciadas por "__" (normalizadas/derivadas).
    * Sem duplicar registros (por CHAVE NF-e ou chave alternativa).
    * Recalcula status a cada leitura.
    """
    if bruto.empty:
        raise PlanilhaIndisponivel("a aba está vazia")
    h = _detectar_cabecalho(bruto)
    nomes, vistos = [], {}
    for j, v in enumerate(bruto.iloc[h].tolist()):
        n = texto(v) or f"Coluna {j + 1}"
        vistos[n] = vistos.get(n, 0) + 1
        nomes.append(n if vistos[n] == 1 else f"{n} ({vistos[n]})")
    df = bruto.iloc[h + 1:].copy()
    df.columns = nomes
    df = df.dropna(how="all")
    vazias = [c for c in df.columns if c.startswith("Coluna ") and df[c].isna().all()]
    df = df.drop(columns=vazias)
    df["__linha"] = df.index + 1  # nº da linha no Excel
    df = df.reset_index(drop=True)
    originais = [c for c in df.columns if c != "__linha"]

    mapa = mapear_colunas(originais)

    # Linha válida = tem número de NF-e reconhecível (mesma regra do cruzamento com CT-e).
    # Só data, só cliente, zeros de fórmula ou NF-e vazia/erro -> descartada.
    def _nf_valida(v: object) -> bool:
        if eh_erro(v):
            return False
        n = _num_nf(texto(v))
        return n not in ("", "0")

    descartadas = 0
    col_nf = mapa["nf"]
    if col_nf:
        tem_nf = df[col_nf].map(_nf_valida).astype(bool)
        descartadas = int((~tem_nf).sum())
        df = df[tem_nf].reset_index(drop=True)
        if df.empty:
            raise PlanilhaIndisponivel("nenhuma linha com número de NF-e válido")

    erro_mask = df[originais].apply(lambda c: c.map(eh_erro))
    tem_erro = erro_mask.any(axis=1)
    cols_erro = pd.Series("", index=df.index)
    for i in tem_erro[tem_erro].index:
        cols_erro[i] = ", ".join(erro_mask.columns[erro_mask.loc[i].values])
    criticas = [mapa[k] for k in ("chave", "nf", "data_nfe", "status") if mapa[k]]
    erro_critico = erro_mask[criticas].any(axis=1) if criticas else pd.Series(False, index=df.index)

    def col_txt(campo: str) -> pd.Series:
        c = mapa[campo]
        return df[c].map(texto) if c else pd.Series("", index=df.index)

    def col_data(campo: str) -> pd.Series:
        c = mapa[campo]
        return converter_datas(df[c]) if c else pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")

    chave, nf, cte = col_txt("chave"), col_txt("nf"), col_txt("cte")
    cliente, resp, st_pl = col_txt("cliente"), col_txt("responsavel"), col_txt("status")
    d_nfe, d_lanc = col_data("data_nfe"), col_data("data_lanc")
    # texto de erro não conta como informação
    for s in (chave, nf, cte, cliente, resp, st_pl):
        s[s.map(eh_erro)] = ""

    df["__chave"], df["__nf"], df["__cte"] = chave, nf, cte
    df["__cliente"], df["__resp"], df["__status_planilha"] = cliente, resp, st_pl
    df["__data_nfe"], df["__lanc"] = d_nfe, d_lanc
    df["__tem_erro"], df["__cols_erro"] = tem_erro, cols_erro
    df["__status"] = [classificar_status(s, pd.notna(d), bool(e))
                      for s, d, e in zip(st_pl, d_nfe, erro_critico)]
    busca = (nf + " " + cte + " " + cliente + " " + chave).map(normalizar)
    df["__busca"] = busca
    df["__busca_c"] = busca.str.replace(" ", "", regex=False)

    valores = df[originais].map(texto) if hasattr(df, "map") else df[originais].applymap(texto)
    ids = []
    for i in df.index:
        partes = [nf[i], cte[i], cliente[i], str(d_lanc[i]) if pd.notna(d_lanc[i]) else "",
                  str(d_nfe[i]) if pd.notna(d_nfe[i]) else ""]
        ids.append(gerar_id(chave[i], partes, valores.loc[i].tolist()))
    df["__id"] = ids

    antes = len(df)
    df = df.drop_duplicates("__id", keep=MANTER_DUPLICADO).reset_index(drop=True)
    info = {
        "mapa": mapa, "colunas": originais, "linhas": len(df), "duplicados": antes - len(df),
        "linha_cabecalho": h + 1, "celulas_erro": int(erro_mask.to_numpy().sum()),
        "descartadas_sem_info": descartadas,
    }
    return df, info

def _num_nf(valor: object) -> str:
    """'0039474' / '39474-2' / 39474.0 -> '39474' ('' se não for número de NF)."""
    s = str(valor).strip()
    if s.endswith(".0"):
        s = s[:-2]
    m = re.match(r"^0*(\d+)(?:\s*[-/]\s*\d+)?$", s)
    return m.group(1) if m else ""



@st.cache_data(show_spinner=False, max_entries=4)
def ler_cte(nome: str, dados: bytes) -> pd.DataFrame:
    """Lê a planilha de CT-e (1ª aba) e devolve 1 linha por CHAVE de NF-e: chave, cte, data.
    Usa as colunas "Chave NFe", "CTe" e "Emissão CTe". Linha sem número de CT-e (CT-e ainda não
    emitido) NÃO conta como emitida."""
    rel = pd.read_excel(io.BytesIO(dados), sheet_name=0, dtype=object, engine="openpyxl")
    cols = {normalizar(c): c for c in rel.columns}
    pega = lambda *nomes: next((cols[n] for n in nomes if n in cols), None)
    c_chave = pega("CHAVE NFE", "CHAVE NF E", "CHAVE DA NFE")
    c_cte = pega("CTE", "CT E", "NUMERO CTE")
    c_dt = pega("EMISSAO CTE", "DATA EMISSAO CTE", "DATA CTE", "EMISSAO CT E")
    if not (c_chave and c_cte):
        raise PlanilhaIndisponivel("colunas “Chave NFe” e “CTe” não encontradas na planilha de CT-e")
    out = pd.DataFrame({
        "chave": rel[c_chave].map(_so_digitos),
        "cte": rel[c_cte].map(lambda v: "" if pd.isna(v) else str(v).strip().removesuffix(".0")),
        "data": pd.to_datetime(rel[c_dt], errors="coerce") if c_dt else pd.NaT,
    })
    out = out[(out["chave"].str.len() == 44) & (out["cte"] != "")].reset_index(drop=True)
    out["data"] = pd.to_datetime(out["data"], errors="coerce")
    return out


def cruzar_cte(df: pd.DataFrame, rel: pd.DataFrame | None, dias: int, hoje: datetime):
    """Cruza as NF-e Luft lançadas na janela com os CT-e emitidos.

    Janela = últimos `dias` dias, mas nunca antes da 1ª data da planilha de CT-e
    (senão notas antigas apareceriam como pendentes só porque o relatório não as cobre).
    REGRA: a CHAVE da NF-e (CHAVE_DE_ACESSO do WMS) existe na coluna "Chave NFe" da planilha de CT-e
    -> EMITIDO (o nº do CT-e vai para a coluna CT-e do painel). Não existe -> PENDENTE. Fora da janela: vazio.
    Devolve (status, cte, data_cte, resumo), alinhados ao índice de df.
    """
    status = pd.Series("", index=df.index)
    cte = pd.Series("", index=df.index)
    data = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
    if rel is None or rel.empty:
        return status, cte, data, None
    ini = pd.Timestamp(hoje.date()) - pd.Timedelta(days=int(dias) - 1)
    ini_rel = rel["data"].min()
    if pd.notna(ini_rel):
        ini = max(ini, ini_rel.normalize())
    chaves = df["__chave"].map(_so_digitos)
    sub = df.index[df["__lanc"].notna() & (df["__lanc"] >= ini) & (chaves.str.len() == 44)]
    por_chave: dict[str, list] = {}
    for ch, c, dt in zip(rel["chave"], rel["cte"], rel["data"]):
        por_chave.setdefault(ch, []).append((c, dt))
    for i in sub:
        achados = por_chave.get(chaves[i], [])
        if achados:
            status[i] = "EMITIDO"
            cte[i] = " / ".join(dict.fromkeys(x[0] for x in achados))[:60]
            datas = [x[1] for x in achados if pd.notna(x[1])]
            data[i] = min(datas) if datas else pd.NaT
        else:
            status[i] = "PENDENTE"
    emit, pend = int((status == "EMITIDO").sum()), int((status == "PENDENTE").sum())
    total = emit + pend
    resumo = {"emitidos": emit, "pendentes": pend, "total": total,
              "perf": (100.0 * emit / total) if total else None,
              "inicio": ini, "fim": rel["data"].max()}
    return status, cte, data, resumo


def calcular_prazo(df: pd.DataFrame, hoje: datetime):
    """Prazo de cada NF-e PENDENTE de CT-e. Dias corridos desde a DATA LANÇAMENTO
    (se vazia, usa DATA NF-e).
      0 dia (NF-e de hoje)   -> DENTRO DO PRAZO
      1 dia ou mais          -> FORA DO PRAZO
    NF-e com CT-e emitido fica em branco. Devolve (prazo, dias)."""
    ref = df["__lanc"].where(df["__lanc"].notna(), df["__data_nfe"])
    dias = (pd.Timestamp(hoje.date()) - ref.dt.normalize()).dt.days
    prazo = pd.Series("", index=df.index)
    pend = df["__cte_status"] == "PENDENTE"
    prazo[pend & (dias <= PRAZO_DIAS)] = "DENTRO DO PRAZO"
    prazo[pend & (dias > PRAZO_DIAS)] = "FORA DO PRAZO"
    return prazo, dias

# =============================================================================
# E-MAIL: RELATÓRIO (1 página no corpo) + AVISO POR NOTA (assunto = nº da NF-e)
# =============================================================================
def saudacao(ts: datetime | None = None) -> str:
    """Bom dia (até 11:59) | Boa tarde (12:00 a 17:59) | Boa noite (18:00 em diante). Horário de Brasília."""
    h = (ts or agora()).hour
    return "Bom dia" if h < 12 else ("Boa tarde" if h < 18 else "Boa noite")


def _destinatarios(lista: list[str]) -> list[str]:
    return [e.strip() for e in lista if e and "@" in e]


def _nova_mensagem(assunto: str, destinatarios: list[str]) -> EmailMessage:
    msg = EmailMessage()
    msg["Subject"] = assunto
    msg["From"] = formataddr((EMAIL_NOME_REMETENTE, REMETENTE_EMAIL))
    msg["To"] = ", ".join(destinatarios)
    msg["Date"] = formatdate(localtime=True)
    msg["Auto-Submitted"] = "auto-generated"       # mensagem automática (não é para responder)
    msg["X-Auto-Response-Suppress"] = "All"
    msg["Precedence"] = "bulk"
    return msg


def _conectar() -> smtplib.SMTP_SSL:
    srv = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, context=ssl.create_default_context(), timeout=30)
    try:
        srv.login(REMETENTE_EMAIL, REMETENTE_SENHA_APP)
    except Exception:
        srv.close()
        raise
    return srv


# ---------------------------- RELATÓRIO ---------------------------------------
def _kpi_td(rotulo: str, valor: object, cor: str, borda: str,
            fundo: str = "#ffffff", cor_rotulo: str = "#475569") -> str:
    return (f'<td width="16%" align="center" valign="middle" bgcolor="{fundo}" '
            f'style="background:{fundo};border:2px solid {borda};padding:12px 3px;">'
            f'<div style="font-size:22px;font-weight:800;color:{cor};line-height:1.1;">{esc(valor)}</div>'
            f'<div style="font-size:9px;font-weight:700;letter-spacing:1px;text-transform:uppercase;'
            f'color:{cor_rotulo};margin-top:6px;">{esc(rotulo)}</div></td>')


def relatorio_html(df: pd.DataFrame, resumo: dict, dias: int) -> str:
    """Corpo do e-mail em UMA página: saudação, KPIs e tabela das NF-e fora do prazo / excedidas.
    Usa tabelas + estilos inline (funciona em Outlook e Gmail)."""
    ag = agora()
    azul, laranja = "#0b2a5b", "#e8590c"
    perf = "—" if resumo["perf"] is None else f'{resumo["perf"]:.1f}%'.replace(".", ",")
    kpis = "".join([
        _kpi_td("Total de NF-e", resumo["total_nf"], azul, azul),
        _kpi_td("CT-e emitidos", resumo["emitidos"], "#15803d", "#15803d"),
        _kpi_td("CT-e pendentes", resumo["pendentes"], "#c2410c", "#c2410c"),
        _kpi_td("Dentro do prazo", resumo.get("dentro_prazo", 0), "#15803d", "#15803d"),
        _kpi_td("Fora do prazo", resumo.get("fora_prazo", 0), laranja, laranja),
        _kpi_td("Performance", perf, "#ffffff", laranja, fundo=azul, cor_rotulo="#cbd5e1"),
    ])

    sel = df[df["__na_janela"] & (df["__prazo"] == "FORA DO PRAZO")].copy()
    sel = sel.sort_values("__prazo_dias", ascending=False, kind="mergesort")
    total_sel = len(sel)

    cel = "padding:9px 10px;border-bottom:1px solid #e3e8f0;font-size:13px;"
    linhas = []
    for _, r in sel.head(RELATORIO_MAX_LINHAS).iterrows():
        fundo, cor = "#fff7ed", "#c2410c"
        dd = "" if pd.isna(r["__prazo_dias"]) else f' · {int(r["__prazo_dias"])}d'
        linhas.append(
            f'<tr bgcolor="{fundo}" style="background:{fundo};">'
            f'<td style="{cel}font-weight:800;color:{azul};">{esc(r["__nf"])}</td>'
            f'<td style="{cel}">{esc(r["__cliente"] or "—")}</td>'
            f'<td style="{cel}">{esc(r.get("DEPOSITANTE", "") or "—")}</td>'
            f'<td style="{cel}font-weight:700;">{esc(r.get("TIPO", "") or "—")}</td>'
            f'<td style="{cel}">{esc(fmt_data(r["__lanc"]))}</td>'
            f'<td style="{cel}">{esc(r["__cte_num"] or "—")}</td>'
            f'<td style="{cel}">{esc(fmt_data(r["__cte_data"]))}</td>'
            f'<td style="{cel}font-weight:800;color:{cor};">{esc(r["__prazo"])}{dd}</td>'
            f'<td style="{cel}font-weight:800;color:{cor};">PENDENTE</td></tr>')

    if linhas:
        th = f'style="padding:9px 10px;font-size:11px;letter-spacing:1px;color:#ffffff;text-align:left;" bgcolor="{azul}"'
        tabela = (f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" '
                  f'style="border:1px solid #cfd6e3;border-collapse:collapse;">'
                  f'<tr><th {th}>NF-e</th><th {th}>CLIENTE</th><th {th}>DEPOSITANTE</th><th {th}>TIPO</th>'
                  f'<th {th}>DATA LANÇAMENTO</th><th {th}>CT-e</th><th {th}>DATA EMISSÃO CT-e</th>'
                  f'<th {th}>PRAZO</th><th {th}>STATUS CT-e</th></tr>'
                  f'{"".join(linhas)}</table>')
        if total_sel > RELATORIO_MAX_LINHAS:
            tabela += (f'<div style="font-size:12px;color:#64748b;padding-top:8px;">'
                       f'+ {total_sel - RELATORIO_MAX_LINHAS} nota(s) fora do prazo não listadas aqui. '
                       f'Consulte o painel.</div>')
    else:
        tabela = ('<div style="padding:18px;background:#ecfdf5;color:#15803d;font-weight:700;'
                  'border:1px solid #86efac;">Nenhuma NF-e fora do prazo no período filtrado.</div>')

    periodo = f'{resumo["inicio"]:%d/%m/%Y} a {ag:%d/%m/%Y}'
    return f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>
<body style="margin:0;padding:0;background:#eef1f6;">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#eef1f6" style="background:#eef1f6;">
<tr><td align="center" style="padding:16px;">
<table role="presentation" width="760" cellpadding="0" cellspacing="0" style="width:760px;max-width:100%;font-family:'Segoe UI',Arial,Helvetica,sans-serif;color:#0f172a;">
  <tr><td bgcolor="{azul}" style="background:{azul};padding:20px 24px;">
    <div style="font-size:20px;font-weight:800;letter-spacing:2px;color:#ffffff;">PAINEL DE CONTROLE NF-e E CT-e</div>
    <div style="font-size:12px;letter-spacing:2px;color:#cbd5e1;margin-top:4px;">ACOMPANHAMENTO DE NOTAS FISCAIS E CONHECIMENTOS DE TRANSPORTE</div>
  </td></tr>
  <tr><td bgcolor="#ffffff" style="background:#ffffff;padding:18px 24px 6px 24px;">
    <div style="font-size:17px;font-weight:700;color:{azul};">{saudacao(ag)}!</div>
    <div style="font-size:13px;color:#334155;margin-top:6px;">Posição atualizada em <b>{ag:%d/%m/%Y}</b> às <b>{ag:%H:%M}</b>.
    Período analisado: <b>{periodo}</b> (últimos {int(dias)} dias).</div>
  </td></tr>
  <tr><td bgcolor="#ffffff" style="background:#ffffff;padding:12px 18px;">
    <table role="presentation" width="100%" cellpadding="0" cellspacing="6"><tr>{kpis}</tr></table>
  </td></tr>
  <tr><td bgcolor="#ffffff" style="background:#ffffff;padding:8px 24px 4px 24px;">
    <div style="font-size:14px;font-weight:800;color:#b91c1c;letter-spacing:1px;">NF-e FORA DO PRAZO</div>
    <div style="font-size:12px;color:#475569;margin:4px 0 10px 0;">Notas sem CT-e emitido. Pedimos atenção e as devidas providências.</div>
    {tabela}
  </td></tr>
  <tr><td bgcolor="#ffffff" style="background:#ffffff;padding:16px 24px 20px 24px;font-size:11px;color:#94a3b8;">
    Mensagem automática gerada pelo Painel NF-e e CT-e.
  </td></tr>
</table>
</td></tr></table>
</body></html>"""

# ---------------------------- PRINT DO PAINEL ----------------------------------
_DIAS_SEMANA = ["segunda-feira", "terça-feira", "quarta-feira", "quinta-feira",
                "sexta-feira", "sábado", "domingo"]
_MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho",
          "agosto", "setembro", "outubro", "novembro", "dezembro"]

PRINT_CSS = """
*{box-sizing:border-box}
html,body{margin:0;padding:0;background:#eef1f6;color:#0f172a;
  font-family:'Inter','Segoe UI',Roboto,Arial,sans-serif}
#print{width:100%;padding:28px 32px 26px;background:#eef1f6}
.top{display:flex;align-items:center;gap:20px}
.tit{flex:2.2}
.t1{font-size:34px;font-weight:800;letter-spacing:.08em;color:#0b2a5b;line-height:1.1}
.t2{font-size:11px;letter-spacing:.3em;color:#64748b;font-weight:600;text-transform:uppercase;margin-top:6px}
.dias{flex:1.9;display:flex;justify-content:center}
.dias div{padding:10px 26px;font-size:16px;font-weight:700;border:2px solid #0b2a5b;border-radius:12px;
  color:#0b2a5b;background:#fff;box-shadow:0 4px 14px rgba(15,23,42,.07)}
.logo{flex:1.2;height:130px;display:flex;align-items:center;justify-content:flex-end}
.logo img{max-width:100%;max-height:100%;object-fit:contain;display:block}
.clock{flex:1.3;height:130px;background:#fff;border:2px solid #0b2a5b;border-radius:16px;
  box-shadow:0 4px 14px rgba(15,23,42,.07);display:flex;flex-direction:column;align-items:center;justify-content:center}
.clock .h{font-size:44px;font-weight:800;letter-spacing:.06em;color:#0b2a5b;line-height:1}
.clock .s{font-size:20px;color:#64748b;letter-spacing:.04em}
.clock .d{font-size:10px;letter-spacing:.22em;color:#64748b;margin-top:8px;text-transform:uppercase;text-align:center;padding:0 8px}
.bar{display:flex;flex-wrap:wrap;gap:6px 22px;align-items:center;margin:16px 0 4px;
  font-size:12px;letter-spacing:.08em;color:#475569;text-transform:uppercase}
.bar b{color:#0f172a;font-weight:600}
.dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:8px;background:#2ee6a6;
  box-shadow:0 0 10px #2ee6a6;vertical-align:middle}
.cards{display:grid;grid-template-columns:repeat(6,1fr);gap:14px;margin:14px 0 18px}
.card{background:#fff;border:2px solid #0b2a5b;border-radius:16px;padding:14px 18px;min-height:120px;
  box-shadow:0 4px 14px rgba(15,23,42,.07)}
.card .k{font-size:13px;letter-spacing:.12em;text-transform:uppercase;font-weight:700;color:#475569}
.card .v{font-size:58px;font-weight:800;line-height:1.05;margin-top:10px;color:#0b2a5b}
.card.em{border-color:#15803d}.card.em .v{color:#15803d}
.card.pe{border-color:#c2410c}.card.pe .v{color:#c2410c}
.card.de{border-color:#15803d}.card.de .v{color:#15803d}
.card.fo{border-color:#e8590c;box-shadow:0 0 0 4px rgba(232,89,12,.40)}.card.fo .v{color:#e8590c}
.card.pf{background:linear-gradient(135deg,#0b2a5b,#1d4ed8);border:3px solid #e8590c;
  box-shadow:0 6px 18px rgba(11,42,91,.35)}
.card.pf .v{color:#fff}.card.pf .k{color:#cbd5e1}
.alerta{background:#fff1e6;border:2px solid #e8590c;border-left:10px solid #e8590c;border-radius:12px;
  padding:14px 20px;margin-bottom:10px;color:#9a3412;font-weight:800;letter-spacing:.06em;font-size:17px}
.alerta span{font-weight:600;letter-spacing:.02em;font-size:14px;color:#7c2d12}
.foot{font-size:11px;letter-spacing:.1em;color:#64748b;text-transform:uppercase;margin:10px 0 10px}
.frame{border:1px solid #cfd6e3;border-radius:14px;background:#fff;overflow:hidden;
  box-shadow:0 10px 30px rgba(15,23,42,.10)}
table{width:100%;border-collapse:separate;border-spacing:0;table-layout:fixed;font-size:15px;
  letter-spacing:.04em;text-transform:uppercase}
thead th{background:#0b2a5b;color:#fff;font-size:11px;font-weight:700;letter-spacing:.16em;text-align:left;padding:14px}
td{padding:14px;border-bottom:1px solid #e3e8f0;overflow-wrap:anywhere;vertical-align:middle;color:#0f172a}
tbody tr:nth-child(odd){background:#fff}
tbody tr:nth-child(even){background:#f3f6fb}
tbody tr:last-child td{border-bottom:0}
td.nf{font-weight:700;color:#0b2a5b;letter-spacing:.08em}
td.chv{font-size:10.5px;letter-spacing:.02em;color:#475569;word-break:break-all}
td.dim{color:#334155}
tr.pend td.stc{background:#fff1e6}
tr.pend td:first-child{box-shadow:inset 6px 0 0 #e8590c}
.st{font-weight:700;letter-spacing:.1em}
.st-fora{color:#e8590c}
.st-pendente{color:#c2410c}
.mais{padding:14px 18px;font-size:13px;color:#475569;background:#fff}
.vazio{padding:40px 20px;text-align:center;color:#15803d;font-weight:800;letter-spacing:.1em;
  text-transform:uppercase;background:#ecfdf5}
"""

_SCRIPT_PRINT = r"""
import sys
from pathlib import Path
from playwright.sync_api import sync_playwright

html_path, png_path, largura, escala = sys.argv[1], sys.argv[2], int(sys.argv[3]), float(sys.argv[4])
with sync_playwright() as p:
    nav = p.chromium.launch()
    pg = nav.new_page(viewport={"width": largura, "height": 900}, device_scale_factor=escala)
    pg.goto(Path(html_path).as_uri())
    pg.wait_for_timeout(400)
    pg.locator("#print").screenshot(path=png_path)
    nav.close()
"""


def _logo_data_uri() -> str:
    """luft.png (pasta do projeto) como data-URI. Vazio se o arquivo não existir."""
    arq = next((p for p in PASTA.iterdir() if p.is_file() and p.name.lower() == "luft.png"), None)
    if arq is None:
        return ""
    return "data:image/png;base64," + _logo_b64(str(arq), arq.stat().st_mtime_ns)


def print_html(df: pd.DataFrame, resumo: dict, dias: int) -> str:
    """Página igual à tela do painel (cabeçalho, logo, relógio, cards e tabela das notas FORA DO PRAZO).
    É essa página que o Chrome fotografa."""
    ss = st.session_state
    ag = agora()
    perf = "—" if resumo["perf"] is None else f'{resumo["perf"]:.1f}%'.replace(".", ",")
    data_ext = f"{_DIAS_SEMANA[ag.weekday()]}, {ag.day:02d} de {_MESES[ag.month - 1]} de {ag.year}"
    logo = _logo_data_uri()
    img_logo = f'<img src="{logo}" alt="Luft">' if logo else ""

    a1, a2 = ss.get("arquivo"), ss.get("arquivo_cte")
    arq = Path(a1[0]).name if a1 else "—"
    arq_cte = Path(a2[0]).name if a2 else "—"
    ult = ss.get("ultima_leitura") or ag
    barra = (f'<div class="bar"><span><span class="dot"></span><b>Atualizado</b></span>'
             f'<span>Arquivo <b>{esc(arq)}</b></span><span>CT-e <b>{esc(arq_cte)}</b></span>'
             f'<span>Última leitura <b>{ult:%d/%m/%Y %H:%M:%S}</b></span></div>')

    cards = (
        f'<div class="card"><div class="k">Total de NF-e</div><div class="v">{esc(resumo["total_nf"])}</div></div>'
        f'<div class="card em"><div class="k">CT-e Emitidos</div><div class="v">{esc(resumo["emitidos"])}</div></div>'
        f'<div class="card pe"><div class="k">CT-e Pendentes</div><div class="v">{esc(resumo["pendentes"])}</div></div>'
        f'<div class="card de"><div class="k">Dentro do prazo</div><div class="v">{esc(resumo.get("dentro_prazo", 0))}</div></div>'
        f'<div class="card fo"><div class="k">Fora do prazo</div><div class="v">{esc(resumo.get("fora_prazo", 0))}</div></div>'
        f'<div class="card pf"><div class="k">Performance</div><div class="v">{esc(perf)}</div></div>')

    sel = df[df["__na_janela"] & (df["__prazo"] == "FORA DO PRAZO")].copy()
    sel = sel.sort_values(["__prazo_dias", "__linha"], ascending=[False, True], kind="mergesort")
    total = len(sel)

    cols = ([("CHAVE NF-e", 3.0)] if PRINT_MOSTRAR_CHAVE else []) + [
        ("NF-e", 1.3), ("CLIENTE", 2.4), ("DEPOSITANTE", 2.0), ("TIPO", 1.0),
        ("DATA LANÇAMENTO", 2.0), ("CT-e", 1.2),
        ("DATA EMISSÃO CT-e", 1.8), ("PRAZO", 2.2), ("STATUS CT-e", 1.6)]
    soma = sum(w for _, w in cols)
    colgroup = "<colgroup>" + "".join(f'<col style="width:{100 * w / soma:.2f}%">' for _, w in cols) + "</colgroup>"
    cab = "".join(f"<th>{esc(n)}</th>" for n, _ in cols)

    linhas = []
    for _, r in sel.head(PRINT_MAX_LINHAS).iterrows():
        dd = "" if pd.isna(r["__prazo_dias"]) else f' · {int(r["__prazo_dias"])}d'
        chv = f'<td class="chv">{esc(r["__chave"] or "—")}</td>' if PRINT_MOSTRAR_CHAVE else ""
        linhas.append(
            f'<tr class="pend">{chv}'
            f'<td class="nf">{esc(r["__nf"])}</td>'
            f'<td>{esc(r["__cliente"] or "—")}</td>'
            f'<td>{esc(r.get("DEPOSITANTE", "") or "—")}</td>'
            f'<td class="nf">{esc(r.get("TIPO", "") or "—")}</td>'
            f'<td class="dim">{esc(fmt_data(r["__lanc"]))}</td>'
            f'<td class="nf">{esc(r["__cte_num"] or "—")}</td>'
            f'<td class="dim">{esc(fmt_data(r["__cte_data"]))}</td>'
            f'<td class="stc"><span class="st st-fora">FORA DO PRAZO{dd}</span></td>'
            f'<td class="stc"><span class="st st-pendente">PENDENTE</span></td></tr>')

    if linhas:
        mais = (f'<div class="mais">+ {total - PRINT_MAX_LINHAS} nota(s) fora do prazo não listadas nesta imagem. '
                f'Consulte o painel.</div>' if total > PRINT_MAX_LINHAS else "")
        quadro_html = (f'<div class="frame"><table>{colgroup}<thead><tr>{cab}</tr></thead>'
                       f'<tbody>{"".join(linhas)}</tbody></table>{mais}</div>')
        alerta = (f'<div class="alerta">⚠ ATENÇÃO: {total} NF-e FORA DO PRAZO sem CT-e emitido '
                  f'<span>· pedimos atenção e as devidas providências.</span></div>')
    else:
        quadro_html = '<div class="frame"><div class="vazio">Nenhuma NF-e fora do prazo no período filtrado</div></div>'
        alerta = ""

    periodo = f'{resumo["inicio"]:%d/%m/%Y} a {ag:%d/%m/%Y}'
    rodape = (f'<div class="foot">Mostrando: <b>Fora do prazo</b> · <b>{total}</b> registro(s) · '
              f'período {periodo} (últimos {int(dias)} dias)</div>')

    corpo = (
        f'<div id="print">'
        f'<div class="top"><div class="tit"><div class="t1">PAINEL DE CONTROLE NF-e E CT-e</div>'
        f'<div class="t2">Acompanhamento de notas fiscais e conhecimentos de transporte</div></div>'
        f'<div class="dias"><div>⚙ Dias: {int(dias)}</div></div>'
        f'<div class="logo">{img_logo}</div>'
        f'<div class="clock"><div class="h">{ag:%H:%M}<span class="s">:{ag:%S}</span></div>'
        f'<div class="d">{esc(data_ext)}</div></div></div>'
        f'{barra}<div class="cards">{cards}</div>{alerta}{rodape}{quadro_html}</div>')
    return ('<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><style>'
            + PRINT_CSS + '</style></head><body>' + corpo + '</body></html>')


def gerar_print(html_print: str) -> tuple[bytes | None, str]:
    """Fotografa a página com o Chrome do Playwright. Devolve (png, erro). Roda em processo separado,
    então não trava o Streamlit."""
    try:
        _instalar_chromium()
        with tempfile.TemporaryDirectory() as tmp:
            h, png, scr = Path(tmp) / "print.html", Path(tmp) / "print.png", Path(tmp) / "shot.py"
            h.write_text(html_print, encoding="utf-8")
            scr.write_text(_SCRIPT_PRINT, encoding="utf-8")
            r = subprocess.run([sys.executable, str(scr), str(h), str(png), str(PRINT_LARGURA), str(PRINT_ESCALA)],
                               capture_output=True, text=True, timeout=120)
            if r.returncode != 0 or not png.exists():
                msg = (r.stderr or r.stdout or "falha ao gerar o print").strip()
                if "playwright" in msg.lower() and ("No module" in msg or "Executable doesn't exist" in msg):
                    msg = ("Playwright não instalado. No terminal: pip install playwright  e depois  "
                           "playwright install chromium")
                return None, msg[-400:]
            return png.read_bytes(), ""
    except Exception as e:
        return None, f"{type(e).__name__}: {e}"


def montar_aba_cte(ws, df: pd.DataFrame, resumo: dict, dias: int) -> None:
    """Preenche a aba 'NF-e fora do prazo' (cabeçalho corporativo + coluna OBS a preencher)."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    ws.title = "CT-e fora do prazo"
    ag = agora()
    sel = df[df["__na_janela"] & (df["__prazo"] == "FORA DO PRAZO")].copy()
    sel = sel.sort_values(["__prazo_dias", "__linha"], ascending=[False, True], kind="mergesort")

    cols = ([("CHAVE NF-e", 48)] if PRINT_MOSTRAR_CHAVE else []) + [
        ("NF-e", 12), ("CLIENTE", 42), ("DEPOSITANTE", 34), ("TIPO", 12),
        ("DATA LANÇAMENTO", 18), ("CT-e", 14),
        ("DATA EMISSÃO CT-e", 20), ("PRAZO", 24), ("STATUS CT-e", 16), ("OBS", 60)]
    n = len(cols)

    azul, laranja = "0B2A5B", "E8590C"
    fino = Side(style="thin", color="CFD6E3")
    borda = Border(left=fino, right=fino, top=fino, bottom=fino)

    ws.sheet_view.showGridLines = False

    def linha_mesclada(lin: int, texto_: str, fonte: Font, altura: float,
                       fundo: str | None = None, quebra: bool = False) -> None:
        ws.merge_cells(start_row=lin, start_column=1, end_row=lin, end_column=n)
        c = ws.cell(row=lin, column=1, value=texto_)
        c.font = fonte
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=quebra, indent=1)
        if fundo:
            for j in range(1, n + 1):
                ws.cell(row=lin, column=j).fill = PatternFill("solid", fgColor=fundo)
        ws.row_dimensions[lin].height = altura

    linha_mesclada(1, "PAINEL DE CONTROLE NF-e E CT-e", Font(name="Calibri", size=16, bold=True, color="FFFFFF"), 30, azul)
    linha_mesclada(2, "ACOMPANHAMENTO DE NOTAS FISCAIS E CONHECIMENTOS DE TRANSPORTE",
                   Font(name="Calibri", size=10, bold=True, color="CBD5E1"), 20, azul)
    linha_mesclada(3, (f"{saudacao(ag)}! Segue a relação das NF-e com prazo excedido e sem CT-e emitido. "
                       "Solicitamos que a coluna “OBS” seja preenchida em todas as linhas, informando o motivo da "
                       "pendência e a previsão de regularização, e que esta planilha seja devolvida após o preenchimento. "
                       "Agradecemos a colaboração."),
                   Font(name="Calibri", size=11, color="0F172A"), 48, None, quebra=True)
    linha_mesclada(4, (f"Posição em {ag:%d/%m/%Y} às {ag:%H:%M} · período {resumo['inicio']:%d/%m/%Y} a {ag:%d/%m/%Y} "
                       f"(últimos {int(dias)} dias) · {len(sel)} NF-e fora do prazo"),
                   Font(name="Calibri", size=10, bold=True, color="B91C1C"), 22)

    cab_lin = 6
    for j, (nome, larg) in enumerate(cols, start=1):
        c = ws.cell(row=cab_lin, column=j, value=nome)
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=laranja if nome == "OBS" else azul)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = borda
        ws.column_dimensions[get_column_letter(j)].width = larg
    ws.row_dimensions[cab_lin].height = 26

    lin = cab_lin + 1
    for _, r in sel.iterrows():
        dd = "" if pd.isna(r["__prazo_dias"]) else f' · {int(r["__prazo_dias"])}d'
        valores = ([r["__chave"] or "—"] if PRINT_MOSTRAR_CHAVE else []) + [
            r["__nf"], r["__cliente"] or "—", r.get("DEPOSITANTE", "") or "—",
            r.get("TIPO", "") or "—", fmt_data(r["__lanc"]), r["__cte_num"] or "—",
            fmt_data(r["__cte_data"]), f'FORA DO PRAZO{dd}', "PENDENTE", ""]
        for j, v in enumerate(valores, start=1):
            c = ws.cell(row=lin, column=j, value=v)
            c.number_format = "@"          # chave/NF-e como texto (sem notação científica)
            c.border = borda
            c.font = Font(name="Calibri", size=10)
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if cols[j - 1][0] == "OBS":
                c.fill = PatternFill("solid", fgColor="FFF9DB")   # destaque: campo a preencher
            elif cols[j - 1][0] in ("PRAZO", "STATUS CT-e"):
                c.font = Font(name="Calibri", size=10, bold=True, color="C2410C")
        ws.row_dimensions[lin].height = 22
        lin += 1

    if sel.empty:
        ws.merge_cells(start_row=lin, start_column=1, end_row=lin, end_column=n)
        c = ws.cell(row=lin, column=1, value="Nenhuma NF-e fora do prazo no período filtrado.")
        c.font = Font(name="Calibri", size=11, bold=True, color="15803D")
        c.alignment = Alignment(horizontal="center", vertical="center")
    else:
        ws.auto_filter.ref = f"A{cab_lin}:{get_column_letter(n)}{lin - 1}"
    ws.freeze_panes = ws.cell(row=cab_lin + 1, column=1)


def gerar_excel(df: pd.DataFrame, resumo: dict, dias: int) -> tuple[bytes | None, str]:
    """Planilha Excel (em memória) com as NF-e fora do prazo do print e coluna OBS. Devolve (xlsx, erro)."""
    try:
        from openpyxl import Workbook
        wb = Workbook()
        montar_aba_cte(wb.active, df, resumo, dias)
        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue(), ""
    except Exception as e:
        return None, f"{type(e).__name__}: {e}"


def corpo_com_print(resumo: dict, dias: int) -> str:
    """Corpo do e-mail: saudação + a foto do painel (uma página só)."""
    ag = agora()
    return f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>
<body style="margin:0;padding:0;background:#eef1f6;">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#eef1f6" style="background:#eef1f6;">
<tr><td align="center" style="padding:14px;">
<table role="presentation" width="1000" cellpadding="0" cellspacing="0" style="width:1000px;max-width:100%;font-family:'Segoe UI',Arial,Helvetica,sans-serif;color:#0f172a;">
  <tr><td style="padding:4px 2px 10px 2px;">
    <div style="font-size:18px;font-weight:700;color:#0b2a5b;">{saudacao(ag)}!</div>
    <div style="font-size:13px;color:#334155;margin-top:4px;">Posição atualizada em <b>{ag:%d/%m/%Y}</b> às <b>{ag:%H:%M}</b>
    (últimos {int(dias)} dias): <b>{resumo.get('fora_prazo', 0)}</b> NF-e fora do prazo. Pedimos atenção e as devidas providências.</div>
  </td></tr>
  <tr><td><img src="cid:print_painel" alt="Painel de Controle NF-e e CT-e" width="1000"
       style="display:block;width:100%;max-width:1000px;height:auto;border:1px solid #cfd6e3;border-radius:8px;"></td></tr>
  <tr><td style="padding:10px 2px;font-size:11px;color:#94a3b8;">
    Mensagem automática gerada pelo Painel NF-e e CT-e. Não responda este e-mail.</td></tr>
</table>
</td></tr></table>
</body></html>"""


def preparar_relatorio(df: pd.DataFrame, resumo: dict, dias: int) -> tuple[str, bytes | None, str]:
    """(corpo_html, png, erro). Sem Playwright/Chrome: devolve o relatório em HTML (sem foto) e o motivo."""
    png, erro = gerar_print(print_html(df, resumo, dias))
    if png:
        return corpo_com_print(resumo, dias), png, ""
    return relatorio_html(df, resumo, dias), None, erro


def montar_relatorio(html_corpo: str, resumo: dict, rascunho: bool = False,
                     png: bytes | None = None, xlsx: bytes | None = None) -> EmailMessage:
    ag = agora()
    msg = _nova_mensagem(f"{saudacao(ag)}! {ASSUNTO_RELATORIO}", _destinatarios(EMAIL_DESTINATARIOS_RELATORIO))
    if rascunho:
        msg["X-Unsent"] = "1"      # o Outlook abre o .eml como e-mail pronto para enviar
    msg.set_content(
        f"{saudacao(ag)}! Relatório NF-e/CT-e de {ag:%d/%m/%Y %H:%M}.\n"
        f"Total de NF-e: {resumo['total_nf']} | CT-e emitidos: {resumo['emitidos']} | "
        f"pendentes: {resumo['pendentes']} | fora do prazo: {resumo.get('fora_prazo', 0)}.\n"
        f"Abra este e-mail em um leitor com HTML para ver o relatório completo.")
    msg.add_alternative(html_corpo, subtype="html")
    if png:   # a foto vai DENTRO do corpo (imagem embutida, referenciada por cid:print_painel)
        msg.get_payload()[1].add_related(png, "image", "png", cid="<print_painel>",
                                         filename="painel_nfe_cte.png", disposition="inline")
    if xlsx:  # planilha anexada para preenchimento da coluna OBS (sempre por último)
        msg.add_attachment(xlsx, maintype="application",
                           subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           filename=f"relatorio_nfe_cte_{ag:%Y%m%d_%H%M}.xlsx")
    return msg


def enviar_relatorio(html_corpo: str, resumo: dict, png: bytes | None = None,
                     xlsx: bytes | None = None) -> str:
    """'' = enviado; senão, o texto do erro."""
    if not (REMETENTE_EMAIL and REMETENTE_SENHA_APP):
        return "Credenciais de e-mail não configuradas em secrets (REMETENTE_EMAIL / REMETENTE_SENHA_APP)."
    if not _destinatarios(EMAIL_DESTINATARIOS_RELATORIO):
        return "Lista de destinatários vazia em secrets (DESTINATARIOS)."
    try:
        with _conectar() as srv:
            srv.send_message(montar_relatorio(html_corpo, resumo, png=png, xlsx=xlsx))
    except Exception as e:
        return f"{type(e).__name__}: {e}"
    return ""


# =============================================================================
# APARÊNCIA (CSS + JS embutidos)
# =============================================================================
CSS = """
:root{color-scheme:dark}
#MainMenu,footer,[data-testid="stToolbar"],[data-testid="stDecoration"]{display:none!important}
header[data-testid="stHeader"]{background:transparent!important}
.stApp,[data-testid="stAppViewContainer"]{
  background:radial-gradient(1200px 600px at 70% -10%,#1a1d26 0%,#0b0c0f 55%,#07080a 100%)!important;color:#d7dae0}
[data-testid="stSidebar"]{background:#0c0d10!important;border-right:1px solid #1f222a}
.block-container{padding:1.2rem 1.6rem 3rem!important;max-width:100%!important}
.stApp,.stApp p,.stApp label,.stApp li,.stApp [data-testid="stMarkdownContainer"],
.stApp [data-testid="stWidgetLabel"] p{color:#c9ccd3;font-family:'Inter','Segoe UI',Roboto,system-ui,sans-serif}
.stApp [data-testid="stWidgetLabel"] p{font-size:.72rem;letter-spacing:.12em;text-transform:uppercase;color:#8b919c}
/* controles: cobre as estruturas antiga (baseweb) e nova (data-testid) do Streamlit */
div[data-baseweb="input"],div[data-baseweb="base-input"],div[data-baseweb="select"]>div,
[data-testid="stTextInputRootElement"],[data-testid="stNumberInputContainer"],[data-testid="stDateInputField"],
[data-testid="stSelectbox"] div,[data-testid="stMultiSelect"] div{
  background-color:#15171c!important;border-color:#2a2d35!important;color:#e8eaee!important}
[data-testid="stTextInputRootElement"],[data-testid="stNumberInputContainer"],[data-testid="stDateInputField"]{
  border:1px solid #2a2d35!important;border-radius:8px!important}
[data-testid="stDateInputField"] *,[data-testid="stNumberInputContainer"] *{color:#e8eaee!important;background-color:transparent!important}
input,textarea{color:#e8eaee!important;-webkit-text-fill-color:#e8eaee!important;background-color:transparent!important}
input::placeholder{color:#6f7685!important;-webkit-text-fill-color:#6f7685!important}
[data-testid="stSelectbox"] svg,[data-testid="stMultiSelect"] svg,[data-testid="stDateInputCalendarButton"] svg{fill:#8b919c!important;color:#8b919c!important}
[data-testid$="Dropdown"],[data-testid$="Dropdown"] *,[role="listbox"],[role="option"],[data-baseweb="popover"] *,
[data-baseweb="menu"],[data-baseweb="calendar"] *,[data-testid="stDateInputCalendar"],[data-testid="stDateInputCalendar"] *{
  background-color:#15171c!important;color:#e8eaee!important}
[role="option"]:hover,[role="option"][aria-selected="true"],[data-baseweb="calendar"] [aria-selected="true"]{
  background-color:#2a2e3a!important}
[data-baseweb="tag"]{background-color:#2a2d35!important}
[data-testid="stWidgetLabel"],[data-testid="stWidgetLabel"] *,
[data-testid="stSelectbox"] [data-testid="stWidgetLabel"] *,[data-testid="stMultiSelect"] [data-testid="stWidgetLabel"] *{background-color:transparent!important}
[data-testid="stMultiSelect"] [data-baseweb="tag"],[data-testid="stMultiSelectTagsContainer"] span{
  background-color:#2a2e3a!important;border-radius:6px!important}
.stButton>button,.stDownloadButton>button{background:#15171c!important;color:#e8eaee!important;
  border:1px solid #2f323b!important;border-radius:8px!important;letter-spacing:.06em}
.stButton>button:hover,.stDownloadButton>button:hover{border-color:#6b7cff!important;color:#fff!important}
[data-testid="stExpander"]{border:1px solid #23262d!important;border-radius:12px!important;background:#0f1013}
[data-testid="stExpander"] summary,[data-testid="stExpander"] summary *{color:#c9ccd3!important}
[data-testid="stAlert"]{border-radius:12px}

.nfe-title{font-size:clamp(1.4rem,2.6vw,2.4rem);font-weight:600;letter-spacing:.14em;color:#f2f4f8;
  line-height:1.1;margin:.2rem 0 .3rem}
.nfe-sub{font-size:.72rem;letter-spacing:.3em;color:#6f7685;text-transform:uppercase}
.nfe-bar{display:flex;flex-wrap:wrap;gap:6px 22px;align-items:center;margin:.9rem 0 1rem;
  font-size:.74rem;letter-spacing:.08em;color:#8b919c;text-transform:uppercase}
.nfe-bar b{color:#d7dae0;font-weight:600}
.nfe-dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:8px;vertical-align:middle}
.nfe-dot.ok{background:#2ee6a6;box-shadow:0 0 10px #2ee6a6}
.nfe-dot.warn{background:#ffb020;box-shadow:0 0 10px #ffb020}
.nfe-dot.bad{background:#ff4d5e;box-shadow:0 0 10px #ff4d5e}

.nfe-cards{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:1.2rem}
@media (min-width:1100px){.nfe-cards{grid-template-columns:repeat(7,1fr)}}
@media (max-width:600px){.nfe-cards{grid-template-columns:repeat(2,1fr)}}
.nfe-card{background:linear-gradient(180deg,#181a1f,#111216);border:1px solid #23262d;border-radius:16px;
  padding:clamp(14px,1.4vw,24px) clamp(14px,1.5vw,26px);box-shadow:inset 0 1px 0 rgba(255,255,255,.03)}
.nfe-card .k{font-size:clamp(.68rem,.85vw,.98rem);letter-spacing:.12em;color:#8b919c;text-transform:uppercase}
.nfe-card .v{font-size:clamp(2.2rem,3.9vw,4.2rem);font-weight:600;line-height:1.05;margin-top:8px;
  color:#f2f4f8;font-variant-numeric:tabular-nums}
.nfe-card.emitida .v{color:#2ee6a6;text-shadow:0 0 16px rgba(46,230,166,.35)}
.nfe-card.pendente .v{color:#ffb020;text-shadow:0 0 16px rgba(255,176,32,.35)}
.nfe-card.aguardando .v{color:#aab0bb}
.nfe-card.erro .v{color:#ff4d5e;text-shadow:0 0 16px rgba(255,77,94,.4)}
.nfe-card.classificar .v{color:#3aa0ff;text-shadow:0 0 16px rgba(58,160,255,.35)}
.nfe-card.recente .v{color:#b84dff;text-shadow:0 0 16px rgba(184,77,255,.4)}

.nfe-frame{width:100%;border:1px solid #2a2d35;border-radius:14px;background:#0f1013;overflow:hidden;
  box-shadow:0 24px 70px rgba(0,0,0,.65),inset 0 0 0 1px rgba(255,255,255,.02)}
.nfe-board{width:100%;table-layout:auto;border-collapse:separate;border-spacing:0;
  font-size:clamp(13px,1.3vw,24px);letter-spacing:.05em;text-transform:uppercase}
.nfe-board thead th{text-align:left;color:#8b919c;font-size:.6em;font-weight:500;letter-spacing:.16em;
  padding:clamp(10px,1.1vw,20px) clamp(8px,1.3vw,24px);border-bottom:1px solid #23262d;background:#0f1013;white-space:nowrap}
.nfe-board td{padding:clamp(10px,1.3vw,22px) clamp(8px,1.3vw,24px);color:#eef0f4;
  border-bottom:1px solid rgba(255,255,255,.045);white-space:normal;word-break:break-word;
  font-variant-numeric:tabular-nums;vertical-align:middle}
.nfe-board td.nf,.nfe-board td.dt,.nfe-board td.stc{white-space:nowrap}
@media (max-width:900px){
  .nfe-board{font-size:12px;letter-spacing:.02em}
  .nfe-board thead th,.nfe-board td{padding:9px 7px}
  .nfe-board td.dt{white-space:normal}
}
.nfe-board tbody tr:nth-child(odd){background:#191b20}
.nfe-board tbody tr:nth-child(even){background:#131418}
.nfe-board tbody tr:last-child td{border-bottom:0}
.nfe-board td.nf{font-weight:600;letter-spacing:.08em}
.nfe-board td.dim{color:#aab0bb}
.nfe-board tr.novo{background:linear-gradient(90deg,rgba(184,77,255,.20),rgba(184,77,255,.03) 60%)!important}
.nfe-board tr.novo td:first-child{box-shadow:inset 3px 0 0 #b84dff}
.nfe-board tr.erro td:first-child{box-shadow:inset 3px 0 0 #ff4d5e}
.st{font-weight:600;letter-spacing:.1em}
.st-emitida{color:#2ee6a6!important;text-shadow:0 0 12px rgba(46,230,166,.55)}
.st-pendente{color:#ffb020!important;text-shadow:0 0 12px rgba(255,176,32,.5)}
.st-aguardando{color:#8b919c!important;font-weight:500}
.st-erro{color:#ff4d5e!important;text-shadow:0 0 12px rgba(255,77,94,.6)}
.st-classificar{color:#3aa0ff!important;text-shadow:0 0 12px rgba(58,160,255,.55)}
.chip{display:inline-block;margin-left:10px;padding:2px 8px;border-radius:999px;font-size:.62em;
  letter-spacing:.14em;font-weight:700;vertical-align:middle}
.chip-novo{color:#e9c9ff;background:rgba(184,77,255,.22);border:1px solid rgba(184,77,255,.6);
  text-shadow:0 0 10px rgba(184,77,255,.9)}
.chip-erro{color:#ffc2c8;background:rgba(255,77,94,.18);border:1px solid rgba(255,77,94,.55)}
.nfe-empty{padding:46px 20px;text-align:center;color:#7d8491;letter-spacing:.14em;text-transform:uppercase;font-size:.85rem}

.nfe-det{display:grid;grid-template-columns:repeat(auto-fill,minmax(240px,1fr));gap:1px;background:#23262d;
  border:1px solid #23262d;border-radius:12px;overflow:hidden;margin-top:.6rem}
.nfe-det>div{background:#121317;padding:12px 14px}
.nfe-det .k{font-size:.64rem;letter-spacing:.14em;color:#7d8491;text-transform:uppercase}
.nfe-det .v{color:#eef0f4;margin-top:4px;word-break:break-all;font-size:.92rem}
.nfe-det .v.err{color:#ff4d5e;font-weight:600}
.nfe-foot{font-size:.7rem;letter-spacing:.1em;color:#6f7685;text-transform:uppercase;margin:.5rem 0 1rem}
"""

CSS_TELAO = """
:root{--marca:#0b2a5b;--destaque:#e8590c;color-scheme:light}
.stApp,[data-testid="stAppViewContainer"]{background:#eef1f6!important;color:#0f172a}
[data-testid="stSidebar"]{background:#ffffff!important;border-right:1px solid #d5dbe6}
.stApp,.stApp p,.stApp label,.stApp li,.stApp [data-testid="stMarkdownContainer"]{color:#0f172a}
.stApp [data-testid="stWidgetLabel"] p{color:#475569}
div[data-baseweb="input"],div[data-baseweb="base-input"],[data-testid="stNumberInputContainer"],
[data-testid="stTextInputRootElement"],[data-testid="stSelectbox"] div{
  background-color:#fff!important;border-color:#cbd3e1!important;color:#0f172a!important}
[data-testid="stNumberInputContainer"] *{color:#0f172a!important}
input,textarea{color:#0f172a!important;-webkit-text-fill-color:#0f172a!important}
[role="listbox"],[role="option"],[data-baseweb="popover"] *,[data-baseweb="menu"]{
  background-color:#fff!important;color:#0f172a!important}
.stButton>button{background:#fff!important;color:#0f172a!important;border:1px solid #cbd3e1!important}

.nfe-title{color:var(--marca);font-weight:800;letter-spacing:.08em}
.nfe-sub{color:#64748b;font-weight:600}
.nfe-bar{color:#475569;font-size:.8rem}
.nfe-bar b{color:#0f172a}
.nfe-foot{color:#64748b}

.nfe-card{background:#ffffff;border:1px solid #d5dbe6;box-shadow:0 4px 14px rgba(15,23,42,.07)}
.nfe-card .k{color:#475569;font-weight:700}
.nfe-card .v{color:var(--marca);font-weight:800;text-shadow:none}
.nfe-card.recente .v{color:var(--destaque);text-shadow:none}

.nfe-frame{background:#ffffff;border:1px solid #cfd6e3;box-shadow:0 10px 30px rgba(15,23,42,.10)}
.nfe-board thead th{background:var(--marca);color:#ffffff;font-weight:700;font-size:.62em;border-bottom:0}
.nfe-board td{color:#0f172a;border-bottom:1px solid #e3e8f0}
.nfe-board thead th{border-right:1px solid rgba(255,255,255,.35)!important}
.nfe-board td{border-right:1px solid #e3e8f0!important}
.nfe-board thead th:last-child,.nfe-board td:last-child{border-right:0!important}
.nfe-board tbody tr:nth-child(odd){background:#ffffff}
.nfe-board tbody tr:nth-child(even){background:#f3f6fb}
.nfe-board td.dim{color:#334155}
.nfe-board td.nf{font-weight:700;color:var(--marca)}
.nfe-board td.chv{font-size:.68em;letter-spacing:.02em;white-space:normal;word-break:break-all;
  width:24ch;color:#475569;font-weight:500}
.nfe-board tr.novo{background:linear-gradient(90deg,#fff1c2,#fffaf0 70%)!important}
.nfe-board tr.novo td:first-child{box-shadow:inset 6px 0 0 #f59e0b}
.nfe-empty{color:#64748b}
.nfe-card.emitida .v{color:#15803d;text-shadow:none}
.nfe-card.pendente .v{color:#c2410c;text-shadow:none}
.nfe-card.perf .v{color:var(--marca);text-shadow:none}
.nfe-card{border:2px solid var(--marca)}
.nfe-card.emitida{border-color:#15803d;box-shadow:0 4px 14px rgba(21,128,61,.18)}
.nfe-card.pendente{border-color:#c2410c;box-shadow:0 4px 14px rgba(194,65,12,.18)}
.nfe-card.perf{border-color:var(--marca);box-shadow:0 4px 14px rgba(11,42,91,.18)}
.st-emitida{color:#15803d!important;text-shadow:none}
.st-pendente{color:#c2410c!important;text-shadow:none}
.nfe-board tr.pend td.stc{background:#fff1e6}
[data-testid="stPopover"] button{background:#fff!important;color:#0f172a!important;
  border:1px solid #cbd3e1!important;border-radius:8px!important;font-weight:600}
[data-testid="stPopoverBody"]{background:#fff!important}
.nfe-frame{overflow:clip!important}
.nfe-board thead th{position:sticky;top:0;z-index:5;box-shadow:0 2px 6px rgba(15,23,42,.25)}

/* ---- PRAZO: cards ---- */
.nfe-card.noprazo{border-color:#15803d;box-shadow:0 4px 14px rgba(21,128,61,.18)}
.nfe-card.noprazo .v{color:#15803d;text-shadow:none}
.nfe-card.fora{border-color:#e8590c;box-shadow:0 4px 14px rgba(232,89,12,.20)}
.nfe-card.fora .v{color:#e8590c;text-shadow:none}


/* ---- PRAZO: coluna da tabela ---- */
.st-noprazo{color:#15803d!important;text-shadow:none}
.st-fora{color:#e8590c!important;text-shadow:none}


/* ---- CARDS CLICÁVEIS (st.button com a chave kpi_xxx) ---- */
.stApp [class*="st-key-kpi_"] button{height:auto!important;min-height:120px;width:100%;
  padding:14px 18px!important;background:#fff!important;border:2px solid var(--marca)!important;
  border-radius:16px!important;box-shadow:0 4px 14px rgba(15,23,42,.07)!important;
  justify-content:flex-start!important;transition:transform .1s}
.stApp [class*="st-key-kpi_"] button:hover{transform:translateY(-2px)}
.stApp [class*="st-key-kpi_"] button [data-testid="stMarkdownContainer"]{
  display:flex;flex-direction:column-reverse;align-items:flex-start;width:100%}
.stApp [class*="st-key-kpi_"] button p{margin:0!important;line-height:1.1;text-align:left}
.stApp [class*="st-key-kpi_"] button p:first-child{font-size:clamp(2.2rem,3.9vw,4.2rem)!important;
  font-weight:800;color:var(--marca)!important}
.stApp [class*="st-key-kpi_"] button p:last-child{font-size:clamp(.68rem,.85vw,.98rem)!important;
  letter-spacing:.12em;text-transform:uppercase;font-weight:700;color:#475569!important;
  margin-bottom:6px!important}

/* card selecionado */
.stApp [class*="st-key-kpi_"] button[kind="primary"],
.stApp [class*="st-key-kpi_"] button[data-testid="stBaseButton-primary"]{
  box-shadow:0 0 0 4px rgba(232,89,12,.40)!important;transform:translateY(-2px)}

/* cores por card */
.stApp .st-key-kpi_emitidos button,.stApp .st-key-kpi_dentro button{border-color:#15803d!important}
.stApp .st-key-kpi_emitidos button p:first-child,.stApp .st-key-kpi_dentro button p:first-child{color:#15803d!important}
.stApp .st-key-kpi_pendentes button{border-color:#c2410c!important}
.stApp .st-key-kpi_pendentes button p:first-child{color:#c2410c!important}
.stApp .st-key-kpi_fora button{border-color:#e8590c!important}
.stApp .st-key-kpi_fora button p:first-child{color:#e8590c!important}


/* ---- PERFORMANCE: caixa destacada no topo, mesma altura da caixa do relógio ---- */
.stApp .st-key-kpi_perf button{height:130px!important;min-height:130px!important;
  background:linear-gradient(135deg,#0b2a5b,#1d4ed8)!important;
  border:3px solid #e8590c!important;border-radius:16px!important;
  box-shadow:0 6px 18px rgba(11,42,91,.35)!important;justify-content:center!important}
.stApp .st-key-kpi_perf button p:first-child{color:#fff!important;
  font-size:clamp(2rem,3.2vw,3.4rem)!important;font-weight:800}
.stApp .st-key-kpi_perf button p:last-child{color:#cbd5e1!important}

/* ---- FILTRO DE DIAS: centralizado no cabeçalho ---- */
.stApp .st-key-dias_box{display:flex;justify-content:center;align-items:center}
.stApp .st-key-dias_box [data-testid="stPopover"],
.stApp .st-key-dias_box [data-testid="stExpander"]{display:flex;justify-content:center}
.stApp .st-key-dias_box button{padding:10px 22px!important;font-size:1rem;font-weight:700;
  border:2px solid var(--marca)!important;border-radius:12px!important;color:var(--marca)!important;
  box-shadow:0 4px 14px rgba(15,23,42,.07)}

/* ---- LOGO: sem card, só a imagem, alinhada ao centro vertical do relógio ---- */
.logo-box{box-sizing:border-box;height:130px;margin:0;background:transparent;border:0;
  box-shadow:none;display:flex;align-items:center;justify-content:flex-end;padding:0}
.logo-box img{max-width:100%;max-height:100%;object-fit:contain;display:block}
.logo-box,.logo-box+*{margin:0!important}
.stApp [data-testid="stMarkdownContainer"]:has(.logo-box){margin:0!important;padding:0!important}
.stApp [data-testid="stMarkdownContainer"]:has(.logo-box) p{margin:0!important}
"""

CSS_FILTROS = """
/* tabela com larguras fixas (mesmas proporções dos filtros) */
.nfe-board.fix{table-layout:fixed}
.nfe-board.fix thead th{white-space:normal;overflow-wrap:anywhere}
.nfe-board.fix td,
.nfe-board.fix td.nf,.nfe-board.fix td.dt,.nfe-board.fix td.stc{white-space:normal;overflow-wrap:anywhere}

/* barra de filtros: colunas sem espaço entre si, para casar com as colunas da tabela */
.stApp .st-key-filtros_kpi [data-testid="stHorizontalBlock"]{gap:0!important;align-items:flex-start}
.stApp .st-key-filtros_kpi [data-testid="stColumn"],
.stApp .st-key-filtros_kpi [data-testid="column"]{padding:0 4px;min-width:0}

/* filtro de dias + botão de relatório lado a lado */
.stApp .st-key-dias_box [data-testid="stHorizontalBlock"]{width:100%;gap:8px}
"""


# =============================================================================
# FORMATAÇÃO / FILTROS (funções puras)
# =============================================================================
def agora() -> datetime:
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo(FUSO))
    except Exception:  # Windows sem tzdata
        return datetime.now()


def fmt_data(ts: object) -> str:
    if ts is None or pd.isna(ts):
        return "—"
    ts = pd.Timestamp(ts)
    return ts.strftime("%d/%m/%Y") if (ts.hour == 0 and ts.minute == 0) else ts.strftime("%d/%m/%Y %H:%M")


def fmt_valor(v: object) -> str:
    if isinstance(v, (pd.Timestamp, datetime, date)) and not pd.isna(v):
        return fmt_data(v)
    return texto(v) or "—"


def esc(v: object) -> str:
    return html.escape(str(v), quote=True)


def aplicar_filtros(df: pd.DataFrame, f: dict) -> pd.DataFrame:
    """Filtros do quadro: CHAVE NF-e, NF-e, CLIENTE e CT-e. Ordem: mais recentes primeiro."""
    d = df

    # --- CHAVE NF-e: contém o trecho digitado ---
    chv = re.sub(r"\s+", "", str(f.get("chave", "")))
    if chv:
        d = d[d["__chave"].str.contains(chv, regex=False)]

    # --- NF-e: aceita parte do número e vários números (separados por vírgula, ; ou espaço) ---
    nfe_txt = str(f.get("nfe", "")).strip()
    if nfe_txt:
        tokens = [_num_nf(t) or re.sub(r"\D", "", t) for t in re.split(r"[,;\s]+", nfe_txt) if t]
        tokens = [t for t in tokens if t]
        if tokens:
            nums = d["__nf"].map(lambda v: _num_nf(v) or str(v))
            d = d[nums.map(lambda n: any(t in n for t in tokens)).astype(bool)]

    # --- Cliente: contém o trecho digitado (sem acento, maiúscula ou espaço) ---
    cli = normalizar(f.get("cliente", "")).replace(" ", "")
    if cli:
        d = d[d["__cliente"].map(lambda v: cli in normalizar(v).replace(" ", "")).astype(bool)]

    # --- CT-e (número): contém o trecho digitado ---
    cte_txt = normalizar(f.get("cte_txt", "")).replace(" ", "")
    if cte_txt:
        d = d[d["__cte_num"].map(lambda v: cte_txt in normalizar(v).replace(" ", "")).astype(bool)]

    return d.sort_values(["__lanc", "__linha"], ascending=[False, False],
                         na_position="last", kind="mergesort")


FILTROS_KPI_KEYS = ("f_chave", "f_nfe", "f_cliente", "f_cte")


def _alternar_kpi(k: str) -> None:
    """Callback do clique: marca o card; clicando no mesmo card, limpa (volta ao painel inicial).
    Sempre que o card muda, os filtros do card anterior são zerados."""
    ss = st.session_state
    ss["kpi_sel"] = None if ss.get("kpi_sel") == k else k
    for chave in FILTROS_KPI_KEYS:
        ss.pop(chave, None)


def cartoes(df: pd.DataFrame, resumo: dict | None = None) -> None:
    """Cards clicáveis. O clique grava o filtro em st.session_state['kpi_sel'] via callback;
    clicar de novo no mesmo card limpa o filtro (volta ao painel inicial)."""
    total = resumo["total_nf"] if resumo else len(df)   # só NF-e dentro da janela de dias
    itens = [("total", "Total de NF-e", total)]
    if resumo:
        perf = "—" if resumo["perf"] is None else f'{resumo["perf"]:.1f}%'.replace(".", ",")
        itens += [("emitidos", "CT-e Emitidos", resumo["emitidos"]),
                  ("pendentes", "CT-e Pendentes", resumo["pendentes"]),
                  ("dentro", "Dentro do prazo", resumo.get("dentro_prazo", 0)),
                  ("fora", "Fora do prazo", resumo.get("fora_prazo", 0)),
                  ("perf", "Performance", perf)]
    colunas = st.columns(len(itens))
    for col, (k, nome, v) in zip(colunas, itens):
        marcado = st.session_state.get("kpi_sel") == k
        col.button(f"{v}\n\n{nome}", key=f"kpi_{k}", use_container_width=True,
                   type="primary" if marcado else "secondary",
                   on_click=_alternar_kpi, args=(k,))

def colunas_do_painel(originais: list[str]) -> list[str]:
    """Cabeçalhos reais da planilha que correspondem a COLUNAS_PAINEL (na mesma ordem)."""
    achadas = []
    for nome in COLUNAS_PAINEL:
        c = next((o for o in originais if normalizar(o) == normalizar(nome)), None)
        if c:
            achadas.append(c)
    return achadas


# Largura relativa de cada coluna. A TABELA e a barra de FILTROS usam estes mesmos números,
# por isso cada filtro fica em cima da sua coluna. Para ajustar o alinhamento, mexa aqui.
LARGURAS = {"chave": 3.0, "nf": 1.3, "cliente": 2.4, "depositante": 2.4, "tipo": 1.2, "lanc": 2.2,
            "cte": 1.4, "cte_data": 2.2, "prazo": 2.0, "status": 1.6, "outra": 1.5}
CHAVE_POR_COLUNA = {"CHAVE NF E": "chave", "NF E": "nf", "CLIENTE": "cliente",
                    "DEPOSITANTE": "depositante", "TIPO": "tipo",
                    "DATA LANCAMENTO": "lanc"}


def colunas_tabela(originais: list[str], com_cte: bool) -> list[str]:
    """Chaves das colunas do quadro, na ordem em que aparecem."""
    ks = [CHAVE_POR_COLUNA.get(normalizar(c), "outra") for c in colunas_do_painel(originais)]
    if com_cte:
        ks += ["cte", "cte_data", "prazo", "status"]
    return ks


def quadro(d: pd.DataFrame, originais: list[str]) -> str:
    """Tabela central em HTML: colunas de COLUNAS_PAINEL (como na planilha) + colunas de CT-e e PRAZO, se houver."""
    colunas = colunas_do_painel(originais)
    com_cte = "__cte_status" in d.columns
    chaves = colunas_tabela(originais, com_cte)
    tot = sum(LARGURAS[k] for k in chaves)
    colgroup = "<colgroup>" + "".join(
        f'<col style="width:{100 * LARGURAS[k] / tot:.3f}%">' for k in chaves) + "</colgroup>"
    rotulos = [" ".join(str(c).split()) for c in colunas]
    if com_cte:
        rotulos += ["CT-e", "Data emissão CT-e", "Prazo", "Status CT-e"]
    cab = "".join("<th>" + esc(x) + "</th>" for x in rotulos)
    linhas = []
    for _, r in d.iterrows():
        tds = []
        for c in colunas:
            n = normalizar(c)
            cl = ("nf" if n == "NF E" else "chv" if n == "CHAVE NF E"
                  else "dim dt" if n in ("DATA LANCAMENTO", "CTE")
                  else "nf" if n == "TIPO" else "")
            tds.append(f'<td class="{cl}">{esc(fmt_valor(r[c]))}</td>')
        pend = False
        if com_cte:
            stt = r["__cte_status"]
            pend = stt == "PENDENTE"
            if stt:
                css = "st-emitida" if stt == "EMITIDO" else "st-pendente"
                tds.append(f'<td class="nf">{esc(r["__cte_num"] or "—")}</td>')
                tds.append(f'<td class="dim dt">{fmt_data(r["__cte_data"])}</td>')
                pz = r["__prazo"]
                if pz:
                    dtxt = f' · {int(r["__prazo_dias"])}d'
                    css_pz = "st-noprazo" if pz == "DENTRO DO PRAZO" else "st-fora"
                    tds.append(f'<td class="stc"><span class="st {css_pz}">{pz}{dtxt}</span></td>')
                else:
                    tds.append('<td class="dim">—</td>')
                tds.append(f'<td class="stc"><span class="st {css}">{esc(stt)}</span></td>')
            else:
                tds.append('<td class="dim">—</td>' * 4)
        classe_linha = "pend" if pend else ""
        linhas.append(f'<tr class="{classe_linha}">{"".join(tds)}</tr>')
    corpo = "".join(linhas)
    return (f'<div class="nfe-frame"><table class="nfe-board fix">{colgroup}'
            f'<thead><tr>{cab}</tr></thead><tbody>{corpo}</tbody></table></div>')


@st.cache_data(show_spinner=False, max_entries=2)
def _logo_b64(caminho: str, mtime_ns: int) -> str:
    return base64.b64encode(Path(caminho).read_bytes()).decode()


def _menu_relatorio(df: pd.DataFrame, resumo: dict) -> None:
    """Botão 'Baixar relatório' (ao lado do filtro de dias): gera o print do painel + Excel, baixa e envia por e-mail."""
    ss = st.session_state
    dias = int(ss.get("f_dias", DIAS_PADRAO))
    nome = f"relatorio_nfe_cte_{agora():%Y%m%d_%H%M}"
    rotulo = "⬇ Baixar relatório"
    caixa = st.popover(rotulo) if hasattr(st, "popover") else st.expander(rotulo)
    with caixa:
        if st.button("📸 Gerar relatório (print do painel)", key="btn_gerar_rel", use_container_width=True):
            with st.spinner("Gerando o print do painel e o Excel..."):
                corpo, png, erro = preparar_relatorio(df, resumo, dias)
                xlsx, erro_xlsx = gerar_excel(df, resumo, dias)
            ss["rel_pronto"] = {"corpo": corpo, "png": png, "erro": erro, "resumo": resumo,
                                "xlsx": xlsx, "erro_xlsx": erro_xlsx,
                                "dias": dias, "quando": agora(), "nome": nome}
        pronto = ss.get("rel_pronto")
        if pronto:
            st.caption(f"Gerado em {pronto['quando']:%d/%m/%Y %H:%M:%S} · últimos {pronto['dias']} dias")
            if pronto["erro"]:
                st.warning("Não consegui gerar o print; usei a versão em HTML. " + pronto["erro"])
            if pronto["png"]:
                st.download_button("⬇ Baixar print (.png)", pronto["png"], file_name=pronto["nome"] + ".png",
                                   mime="image/png", use_container_width=True)
            if pronto.get("xlsx"):
                st.download_button("⬇ Baixar planilha para OBS (.xlsx)", pronto["xlsx"],
                                   file_name=pronto["nome"] + ".xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True)
            elif pronto.get("erro_xlsx"):
                st.warning("Não consegui gerar o Excel. " + pronto["erro_xlsx"])
            st.download_button("⬇ Baixar como e-mail (.eml)",
                               montar_relatorio(pronto["corpo"], pronto["resumo"], rascunho=True,
                                                png=pronto["png"], xlsx=pronto.get("xlsx")).as_bytes(),
                               file_name=pronto["nome"] + ".eml", mime="message/rfc822", use_container_width=True)
        st.divider()
        if st.button("📧 Enviar relatório agora", key="btn_env_rel", use_container_width=True):
            with st.spinner("Gerando o print, o Excel e enviando..."):
                corpo, png, erro_print = preparar_relatorio(df, resumo, dias)
                xlsx, erro_xlsx = gerar_excel(df, resumo, dias)
                erro = enviar_relatorio(corpo, resumo, png, xlsx)
            if erro:
                st.toast(f"Falha ao enviar: {erro}", icon="⚠️")
            elif erro_print:
                st.toast("Enviado SEM o print (versão HTML): " + erro_print[:120], icon="⚠️")
            elif erro_xlsx:
                st.toast("Enviado SEM o Excel: " + erro_xlsx[:120], icon="⚠️")
            else:
                st.toast("Relatório com print e Excel enviado por e-mail", icon="📧")


def filtros_kpi(d: pd.DataFrame, originais: list[str]) -> pd.DataFrame:
    """Barra de filtros exibida SOMENTE quando um card (KPI) está selecionado.
    Filtros: CHAVE NF-e, NF-e, CLIENTE e CT-e (em cima das suas colunas)."""
    ss = st.session_state
    com_cte = "__cte_status" in d.columns
    chaves = colunas_tabela(originais, com_cte)
    f: dict = {}
    with st.container(key="filtros_kpi"):
        cols = st.columns([LARGURAS[k] for k in chaves])
        for col, k in zip(cols, chaves):
            with col:
                if k == "chave":
                    f["chave"] = st.text_input("Chave NF-e", key="f_chave", placeholder="Chave NF-e…",
                                               label_visibility="collapsed")
                elif k == "nf":
                    f["nfe"] = st.text_input("NF-e", key="f_nfe", placeholder="NF-e…",
                                             label_visibility="collapsed")
                elif k == "cliente":
                    f["cliente"] = st.text_input("Cliente", key="f_cliente", placeholder="Cliente…",
                                                 label_visibility="collapsed")
                elif k == "cte":
                    f["cte_txt"] = st.text_input("CT-e", key="f_cte", placeholder="CT-e…",
                                                 label_visibility="collapsed")
                else:
                    st.empty()   # coluna sem filtro: só mantém o alinhamento
    return aplicar_filtros(d, f)



# =============================================================================
# CSS DO PAINEL CT-e, ISOLADO DENTRO DA ABA (para não mexer no visual do painel de separação)
# =============================================================================
ESCOPO = ".st-key-cte_root"
_DESCARTAR = ("#MainMenu", "footer", '[data-testid="stToolbar"]', '[data-testid="stDecoration"]',
              "header[", '[data-testid="stSidebar"]', '[data-testid="stAppViewContainer"]',
              ":root", "html", "body")


def _separar(seletores: str) -> list[str]:
    """Divide 'a, b, c' nas vírgulas de fora de parênteses/colchetes."""
    partes, nivel, atual = [], 0, ""
    for ch in seletores:
        if ch in "([":
            nivel += 1
        elif ch in ")]":
            nivel -= 1
        if ch == "," and nivel == 0:
            partes.append(atual.strip())
            atual = ""
        else:
            atual += ch
    if atual.strip():
        partes.append(atual.strip())
    return partes


def _escopar(css: str, escopo: str) -> str:
    """Põe o prefixo da aba antes de cada seletor (e troca .stApp pelo prefixo)."""
    css = re.sub(r"/\*.*?\*/", "", css, flags=re.S)
    saida, i = [], 0
    while True:
        j = css.find("{", i)
        if j == -1:
            break
        cab, nivel, k = css[i:j].strip(), 1, j + 1
        while k < len(css) and nivel:
            nivel += (css[k] == "{") - (css[k] == "}")
            k += 1
        corpo = css[j + 1:k - 1]
        i = k
        if cab.startswith("@media"):
            interno = _escopar(corpo, escopo)
            if interno:
                saida.append(f"{cab}{{{interno}}}")
            continue
        novos = []
        for s in _separar(cab):
            if s.startswith(_DESCARTAR):
                continue
            if s == ".stApp":
                novos.append(escopo)
            elif s.startswith(".stApp"):
                novos.append(escopo + s[len(".stApp"):])
            else:
                novos.append(f"{escopo} {s}")
        if novos:
            saida.append(f"{','.join(novos)}{{{corpo}}}")
    return "\n".join(saida)


CSS_RAIZ = """
.st-key-cte_root{--marca:#0b2a5b;--destaque:#e8590c;color-scheme:light;color:#0f172a;
  padding:14px 18px 22px;border-radius:14px}
.st-key-cte_root,div[data-testid="stVerticalBlockBorderWrapper"].st-key-cte_root{
  background:#eef1f6!important;border:0!important}
.st-key-cte_root [data-testid="stVerticalBlockBorderWrapper"]{background:transparent!important;border:0!important}
"""


def css_escopado() -> str:
    """CSS do painel CT-e/NF-e, restrito ao container 'cte_root' (a aba do painel CT-e)."""
    return CSS_RAIZ + _escopar(CSS + CSS_TELAO + CSS_FILTROS, ESCOPO)


# =============================================================================
# DADOS DO PAINEL (lê as planilhas guardadas na sessão e cruza)
# =============================================================================
def preparar(dias: int) -> dict:
    """Lê (com cache) o relatório do WMS e a planilha de CT-e que estão em st.session_state
    ('arquivo' e 'arquivo_cte', cada um = (nome, bytes)) e cruza as chaves.

    Devolve {df, info, rel, resumo, erro, aviso_cte, dias}. resumo é None se não há CT-e carregado."""
    ss = st.session_state
    ss.setdefault("f_dias", DIAS_PADRAO)
    dias = int(dias)
    out = {"df": None, "info": None, "rel": None, "resumo": None, "erro": None,
           "aviso_cte": None, "dias": dias}
    wms, cte = ss.get("arquivo"), ss.get("arquivo_cte")
    if wms is None:
        out["erro"] = "Carregue o relatório do WMS."
        return out

    chave = (wms[0], len(wms[1]), cte[0] if cte else "", len(cte[1]) if cte else 0, dias, agora().date())
    memo = ss.get("_cte_memo")
    if memo and memo[0] == chave:
        return memo[1]

    try:
        df, info = ler_wms_cte(*wms)
    except ColunasAusentes as e:
        out["erro"] = (f"O arquivo {wms[0]} não parece ser o relatório do WMS: {e}. "
                       f"Esperado: colunas {COL_WMS_CHAVE} e {COL_WMS_TRANSP}.")
        return out
    except Exception as e:
        out["erro"] = f"Não foi possível ler {wms[0]}: {type(e).__name__}: {e}"
        return out

    rel = None
    if cte:
        try:
            rel = ler_cte(*cte)
        except Exception as e:
            out["aviso_cte"] = f"Não foi possível ler a planilha de CT-e {cte[0]}: {type(e).__name__}: {e}"

    df = df.copy()
    df["__na_janela"] = True          # sem planilha de CT-e: não há janela, conta tudo
    resumo = None
    if rel is not None:
        status_c, num_c, data_c, resumo = cruzar_cte(df, rel, dias, agora())
        if resumo:
            df["__cte_status"], df["__cte_num"], df["__cte_data"] = status_c, num_c, data_c
            df["__prazo"], df["__prazo_dias"] = calcular_prazo(df, agora())
            # mesma janela usada no cruzamento (últimos N dias, e nunca antes da 1ª data do CT-e)
            df["__na_janela"] = df["__lanc"].notna() & (df["__lanc"] >= resumo["inicio"])
            resumo["total_nf"] = int(df["__na_janela"].sum())
            resumo["dentro_prazo"] = int((df["__prazo"] == "DENTRO DO PRAZO").sum())
            resumo["fora_prazo"] = int((df["__prazo"] == "FORA DO PRAZO").sum())
    out.update(df=df, info=info, rel=rel, resumo=resumo)
    ss["ultima_leitura"] = agora()
    ss["_cte_memo"] = (chave, out)
    return out


def mapa_cte(df: pd.DataFrame | None) -> dict:
    """chave da NF-e -> (status CT-e, nº do CT-e, prazo, dias). Vazio se não houver cruzamento."""
    if df is None or "__cte_status" not in df.columns:
        return {}
    return {ch: (s, n, p, d) for ch, s, n, p, d in
            zip(df["__chave"], df["__cte_status"], df["__cte_num"], df["__prazo"], df["__prazo_dias"])}


# =============================================================================
# INTERFACE
# =============================================================================
def cabecalho_topo(resumo: dict | None = None, mostrar_dias: bool = False,
                   df: pd.DataFrame | None = None) -> None:
    """Título | filtro de DIAS + RELATÓRIO (lado a lado). Logo e relógio ficam no topo do app."""
    c_tit, c_dias = st.columns([2.6, 2.0], vertical_alignment="center")
    c_tit.markdown('<div class="nfe-title">PAINEL DE CONTROLE NF-e E CT-e</div>'
                   '<div class="nfe-sub">Acompanhamento de notas fiscais e conhecimentos de transporte</div>',
                   unsafe_allow_html=True)
    if mostrar_dias:
        with c_dias:
            with st.container(key="dias_box"):
                col_d, col_r = st.columns(2)
                with col_d:
                    atual = int(st.session_state.get("f_dias", DIAS_PADRAO))
                    rotulo = f"⚙ Dias: {atual}"
                    caixa = st.popover(rotulo) if hasattr(st, "popover") else st.expander(rotulo)
                    with caixa:
                        st.number_input("Cruzar CT-e dos últimos (dias)", min_value=1, max_value=365,
                                        step=1, key="f_dias")
                with col_r:
                    if resumo and df is not None:
                        _menu_relatorio(df, resumo)


def render(dados: dict) -> None:
    """Desenha o painel CT-e / NF-e (dentro da aba). 'dados' vem de preparar()."""
    ss = st.session_state
    if dados["erro"]:
        st.error(dados["erro"], icon="🚫")
        return
    df, info, resumo, rel = dados["df"], dados["info"], dados["resumo"], dados["rel"]

    # ---- barra de status --------------------------------------------------
    arq = Path(ss["arquivo"][0]).name
    arq_cte = Path(ss["arquivo_cte"][0]).name if ss.get("arquivo_cte") else "— (não carregado)"
    ult = ss.get("ultima_leitura") or agora()
    st.markdown(
        f'<div class="nfe-bar"><span><span class="nfe-dot {"ok" if rel is not None else "warn"}"></span>'
        f'<b>Atualizado</b></span><span>Relatório WMS <b>{esc(arq)}</b></span>'
        f'<span>CT-e <b>{esc(arq_cte)}</b></span>'
        f'<span>Última leitura <b>{ult:%d/%m/%Y %H:%M:%S}</b></span></div>', unsafe_allow_html=True)
    if dados["aviso_cte"]:
        st.markdown(f'<div class="nfe-foot" style="color:#b42318">{esc(dados["aviso_cte"])}</div>',
                    unsafe_allow_html=True)
    if rel is None:
        st.info("Planilha de CT-e não carregada. Recarregue a página e envie as duas planilhas para ver "
                "CT-e emitidos, pendentes e prazos.")

    # ---- cabeçalho (título + dias + relatório) e indicadores -----------------
    cabecalho_topo(resumo, mostrar_dias=rel is not None, df=df)
    cartoes(df, resumo)

    # ---- quadro: sem card selecionado mostra os mais recentes; com card, mostra tudo dele + filtros --
    d = aplicar_filtros(df, {})  # mais recentes primeiro (por DATA LANÇAMENTO)
    sel = ss.get("kpi_sel")
    card_ativo = sel in FILTRO_KPI and (sel == "total" or "__cte_status" in d.columns)

    # A chave do container muda com o card: ao trocar/voltar, o Streamlit troca o bloco
    # inteiro (filtros + info + tabela) em vez de remover elementos soltos do meio da tela.
    with st.container(key=f"area_{sel if card_ativo else 'inicio'}"):
        if card_ativo:
            col_f, valores, nome_f = FILTRO_KPI[sel]
            if col_f:
                d = d[d[col_f].isin(valores)]
            total_card = len(d)
            d = filtros_kpi(d, info["colunas"])   # filtros só aparecem com card selecionado
            contagem = (f'<b>{len(d)}</b> de <b>{total_card}</b>' if len(d) != total_card
                        else f'<b>{len(d)}</b>')
            linha_info = (f'<div class="nfe-foot">Mostrando: <b>{esc(nome_f)}</b> · {contagem} registro(s) · '
                          f'clique no card de novo para voltar</div>')
        else:
            d = d.head(LINHAS_NO_QUADRO)
            linha_info = '<div class="nfe-foot">&nbsp;</div>'

        if d.empty:
            corpo_quadro = '<div class="nfe-frame"><div class="nfe-empty">Nenhum registro</div></div>'
        else:
            corpo_quadro = quadro(d, info["colunas"])

        st.markdown(linha_info, unsafe_allow_html=True)
        st.markdown(corpo_quadro, unsafe_allow_html=True)
