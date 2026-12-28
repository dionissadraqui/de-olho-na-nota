import base64, html, io, json, smtplib, subprocess, sys, tempfile, time, unicodedata, uuid
from datetime import date, datetime
from email.message import EmailMessage
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import plotly.express as px
import streamlit as st
import streamlit.components.v1 as components

PASTA = Path(__file__).parent
DATAS = PASTA / "datas_separacao.json"
NOME_REMETENTE = "Painel Operacional"
SMTP_SERVER, SMTP_PORT, PAUSA = "smtp.gmail.com", 465, 1.5

st.set_page_config("Luft | Separação", page_icon=str(PASTA / "logo.png") if (PASTA / "logo.png").exists() else None, layout="wide")

# ---------------------------------------------------------------- TEMA (mesmo conteúdo do config.toml)
from streamlit import config as _config

_TEMA = {
    "theme.base": "dark",
    "theme.primaryColor": "#ffc400",
    "theme.backgroundColor": "#050b18",
    "theme.secondaryBackgroundColor": "#0a1f45",
    "theme.textColor": "#ffffff",
    "browser.gatherUsageStats": False,
}
_mudou = False
for _chave, _valor in _TEMA.items():
    if st.get_option(_chave) != _valor:
        _config.set_option(_chave, _valor)
        _mudou = True
if _mudou:
    st.rerun()  # recarrega uma vez para o tema valer

import painel_cte as pc  # painel CT-e / NF-e (arquivo painel_cte.py, na mesma pasta)

@st.cache_resource
def _pacotes_print():
    """Planilhas entregues ao navegador invisível que tira o print do e-mail (token -> arquivos)."""
    return {}

# A lista de e-mails fica em .streamlit/secrets.toml
try:
    DESTINATARIOS = list(dict.fromkeys(e.strip() for e in st.secrets["DESTINATARIOS"] if e.strip()))
except (FileNotFoundError, KeyError):
    DESTINATARIOS = []

def b64(nome):
    arquivo = PASTA / nome  # sem a imagem, o painel abre do mesmo jeito
    return base64.b64encode(arquivo.read_bytes()).decode() if arquivo.exists() else ""

def norm(v):
    return unicodedata.normalize("NFD", str(v)).encode("ascii", "ignore").decode().strip().upper()

def num(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(".", "").replace(",", "."))
    except ValueError:
        return 0.0

def br(n):
    return f"{n:,.0f}".replace(",", ".")

def kg(n):  # >= 1000 kg vira tonelada (sem casas decimais)
    n = float(n)
    if abs(n) >= 1000:
        return br(n / 1000) + " t"
    return br(n) + " kg"

_tok = st.query_params.get("print")
if _tok and st.session_state.get("arquivo") is None:  # sessão do navegador invisível: já vem com as planilhas
    _pacote = _pacotes_print().pop(_tok, None)
    if _pacote:
        st.session_state.arquivo, st.session_state.arquivo_cte, st.session_state.f_dias = _pacote
        st.session_state["_ja_abriu"] = True
carregado = st.session_state.get("arquivo") is not None
_abrindo = carregado and not st.session_state.get("_ja_abriu")  # barra verde ainda na tela
escuro = .3 if (not carregado or _abrindo) else .9
st.markdown(f"""<style>
.stApp{{background:linear-gradient(rgba(3,11,28,{escuro}),rgba(3,11,28,{escuro})),
 url(data:image/png;base64,{b64('fundo.png')}) center/100% 100% no-repeat fixed;transition:background .8s}}
header[data-testid="stHeader"]{{display:none}}
.block-container{{padding:5mm .8rem 1rem .8rem;max-width:100%;animation:entra .8s}}
.stMainBlockContainer{{padding-top:5mm!important}}
div[data-testid="stElementContainer"]:has(style),.stElementContainer:has(style){{display:none}}
@keyframes entra{{from{{opacity:0}}}}
html{{font-size:19px}}
div[data-testid="stHorizontalBlock"]:has(.topo-m){{background:transparent;padding:0 14px;align-items:center;gap:1rem;margin-bottom:-.4rem}}
.element-container:has(> .stMarkdown .topo-m),div[data-testid="stElementContainer"]:has(> .stMarkdown .topo-m){{display:none}}
.topo-m{{display:none}}
.topo-logo{{width:56px;display:block}}
.topo-tit{{font-size:2rem;font-weight:700;color:#fff;white-space:nowrap;text-shadow:0 2px 8px #000}}
.topo-tit.na-mao{{position:fixed;left:56vw;top:37vh;transform:translateY(-50%);font-size:2.8vw;line-height:1.15;
 z-index:40;pointer-events:none;text-shadow:0 0 4px #000,0 2px 10px #000,0 0 22px #000,0 0 30px #22a7ff}}
.topo-tit.na-mao span{{display:block;color:#ffc400}}
div[data-testid="stHorizontalBlock"]:has(.topo-m) .stButton>button{{white-space:nowrap;padding:.3rem .9rem}}
div[data-testid="stHorizontalBlock"]:has(.topo-m) .stButton{{display:flex;justify-content:center}}
div[data-testid="stMetric"]{{background:#0a1f45cc;border:1px solid #22a7ff;border-radius:14px;padding:12px;box-shadow:0 0 18px #22a7ff55}}
div[data-testid="stMetricLabel"] p{{font-size:1.15rem}}
div[data-testid="stMetricValue"]{{font-size:2.8rem;color:#ffc400}}
button[data-baseweb="tab"] p{{font-size:1.2rem}}
.stApp,.stApp p,.stApp label,.stApp li,[data-testid="stCaptionContainer"] *,[data-testid="stMarkdownContainer"]{{color:#fff}}
div[data-baseweb="tab-panel"]{{background:#030b1cf0;border-radius:14px;padding:14px;margin-top:4px}}
div[data-testid="stVerticalBlockBorderWrapper"]{{background:#0a1f45;border-radius:14px}}
.st-key-up_box{{position:fixed;left:50%;transform:translateX(-50%);bottom:54px;width:min(520px,94vw);z-index:50;
 background:#030b1cf2;border:1px solid #22a7ff;border-radius:12px;padding:8px 12px;box-shadow:0 0 16px #22a7ff66}}
.st-key-up_box [data-testid="stVerticalBlock"]{{gap:.5rem}}
[data-testid="stFileUploader"] [data-testid="stWidgetLabel"] p{{font-size:.75rem;color:#dbe7ff;margin:0}}
[data-testid="stFileUploader"] [data-testid="stWidgetLabel"] strong{{display:block;margin-bottom:2px;color:#ffc400;font-size:1rem}}
[data-testid="stFileUploader"] section{{background:#0a1f45;border:2px dashed #ffc400;border-radius:10px;padding:.35rem .6rem}}
[data-testid="stFileUploader"] section small{{font-size:.65rem}}
[data-testid="stFileUploader"] section button{{background:#15171c!important;border:1px solid #2f323b!important;color:#fff!important}}
[data-testid="stFileUploader"] section button *{{color:#fff!important}}
[data-testid="stFileUploader"] section small,[data-testid="stFileUploaderDropzoneInstructions"] *{{color:#9fb6d9!important}}
</style>""", unsafe_allow_html=True)

# ---------------------------------------------------------------- TEMA OPERACIONAL (só depois de carregar a planilha)
_TEMA_CSS = """<style>
.stApp{background:radial-gradient(ellipse at top,#0d2247 0,#050b18 62%) fixed,#050b18}
.stApp::before{content:"";position:fixed;inset:0;pointer-events:none;z-index:0;
 background-image:linear-gradient(#22a7ff0d 1px,transparent 1px),linear-gradient(90deg,#22a7ff0d 1px,transparent 1px);background-size:44px 44px}
div[data-testid="stMetric"]{background:linear-gradient(180deg,#0e1f3f,#0a1730);border:1px solid #1e3a66;border-left:6px solid #ffc400;box-shadow:none}
div[data-testid="stMetricValue"]{font-variant-numeric:tabular-nums;font-weight:800}
div[data-testid="stVerticalBlockBorderWrapper"]{background:#0a1730;border:1px solid #1e3a66}
div[data-testid="stAlert"]{background:#0a1f45;border:1px solid #22a7ff}
.regra{background:#07142bf2;border:2px solid #ffc400;border-radius:14px;padding:10px 16px 14px;margin:4px 0 12px;box-shadow:0 0 22px #ffc40033}
.regra-tit{font-size:.85rem;font-weight:800;letter-spacing:1.4px;color:#ffc400;margin-bottom:8px}
.regra-fluxo{display:flex;align-items:stretch;gap:10px;flex-wrap:wrap}
.passo{flex:1;min-width:200px;background:#0a1f45;border:1px solid #22a7ff;border-radius:10px;padding:8px 12px}
.passo small{display:block;color:#9fb6d9;font-size:.7rem;letter-spacing:1px}
.passo b{display:block;color:#ffc400;font-size:1.05rem;font-family:Consolas,monospace}
.passo em{font-style:normal;font-weight:800;color:#fff;display:block;white-space:normal;overflow-wrap:anywhere}
.passo b{overflow-wrap:anywhere}
.passo span{display:block;color:#9fb6d9;font-size:.85rem;margin-top:2px}
.passo.final{border:2px solid #ffc400;background:#2a2200}
.seta{align-self:center;color:#ffc400;font-size:1.3rem}
.aviso{border-left:6px solid #ffc400;background:#2a2200;padding:10px 14px;border-radius:8px;margin-bottom:10px}
.op-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:10px 0}
.op-card{background:linear-gradient(180deg,#0e1f3f,#0a1730);border:1px solid #1e3a66;border-top:5px solid var(--c);border-radius:10px;padding:10px 16px}
.op-v{font-size:2.6rem;font-weight:800;color:var(--c);line-height:1.1;font-variant-numeric:tabular-nums}
.op-l{font-size:1rem;font-weight:700;letter-spacing:.3px}
.op-s{font-size:.8rem;color:#9fb6d9;min-height:1em}
.op-card.alerta{animation:pulsa 1.8s infinite}
@keyframes pulsa{0%,100%{box-shadow:0 0 0 #ff4d4f00}50%{box-shadow:0 0 18px #ff4d4faa}}
[class*="st-key-card_az_"]{--c:#22a7ff}
[class*="st-key-card_am_"]{--c:#ffc400}
[class*="st-key-card_vm_"]{--c:#ff4d4f}
[class*="st-key-card_lj_"]{--c:#ff7a1a}
[class*="st-key-card_"] button{width:100%;height:auto;min-height:0;display:block;text-align:left;padding:10px 16px;
 background:linear-gradient(180deg,#0e1f3f,#0a1730);border:1px solid #1e3a66;border-top:5px solid var(--c);border-radius:10px}
[class*="st-key-card_"] button:hover{border-color:var(--c);box-shadow:0 0 16px var(--c)}
[class*="st-key-card_"] button div{width:100%;justify-content:flex-start;text-align:left}
[class*="st-key-card_"] button [data-testid="stMarkdownContainer"]{display:block}
[class*="st-key-card_"] button p{margin:0;white-space:normal;line-height:1.35;font-size:1rem;color:#fff!important}
[class*="st-key-card_"] button p:first-child{font-size:2.6rem;font-weight:800;line-height:1.1;color:var(--c)!important}
[class*="st-key-card_"] button p strong,[class*="st-key-card_"] button p em{display:block}
[class*="st-key-card_vm_"] button{animation:pulsa 1.8s infinite}
[class*="st-key-card_vm_"] button p:nth-child(n),[class*="st-key-card_am_aguardando"] button p:nth-child(n){display:inline;font-size:2.6vw;color:var(--c)!important;margin-right:.6rem}
[class*="st-key-card_vm_"] button p strong,[class*="st-key-card_am_aguardando"] button p strong{display:inline;font-weight:400}
[class*="st-key-card_vm_"] button p em,[class*="st-key-card_am_aguardando"] button p em{display:inline;font-weight:700}
[class*="st-key-card_am_ctepend"] button,[class*="st-key-card_lj_ctefora"] button{text-align:center}
[class*="st-key-card_am_ctepend"] button div,[class*="st-key-card_lj_ctefora"] button div{justify-content:center;text-align:center}
[class*="st-key-card_am_ctepend"] button p,[class*="st-key-card_lj_ctefora"] button p{text-align:center}
[class*="st-key-card_am_antiga"] button p strong,[class*="st-key-card_am_antiga"] button p em{display:inline}
[class*="st-key-card_am_antiga"] button p em{font-size:.8rem}
.seta-card{display:flex;align-items:center;justify-content:flex-start;gap:12px;box-sizing:border-box;min-height:106px;
 padding:10px 18px;background:linear-gradient(180deg,#0e1f3f,#0a1730);border:1px solid #1e3a66;border-top:5px solid #ffc400;border-radius:10px}
.seta-txt{font-size:2.1rem;font-weight:800;color:#ffc400;line-height:1.1;text-shadow:0 0 12px #ffc40066}
.seta-seta{flex:1;text-align:center;font-size:3.8rem;line-height:1;color:#ffc400;text-shadow:0 0 6px #ffc400,0 0 18px #ffc400,0 5px 12px #000;
 animation:piscaSeta 1s ease-in-out infinite}
@keyframes piscaSeta{0%,100%{opacity:1;transform:translateX(0)}50%{opacity:.15;transform:translateX(12px)}}
@media(max-width:900px){.op-grid{grid-template-columns:repeat(2,1fr)}}
</style>"""
if carregado and not _abrindo:
    st.markdown(_TEMA_CSS, unsafe_allow_html=True)

st.markdown("<style>" + pc.css_escopado() + "</style>", unsafe_allow_html=True)

# cabeçalho: título | botões | relógio e logo
ct, cm, cr = st.columns([6.0, 2.5, 3.8] if carregado else [5.5, 2.6, 3.8])
ct.markdown('<span class="topo-m"></span>', unsafe_allow_html=True)
if carregado:
    ct.markdown('<div class="topo-tit" style="line-height:1.15;font-size:2.1rem;color:#ffc400;white-space:normal">'
                'NOTAS AGUARDANDO<br>EMISSÃO DE CT-e E SEPARAÇÃO</div>', unsafe_allow_html=True)
enviar_clique = carregado and cm.button("📧 Enviar painel por e-mail", type="primary", disabled=not DESTINATARIOS)
def card_logo():
    """Procura a imagem 'card' na pasta do app (png, jpg, jpeg ou webp)."""
    for nome, tipo in (("card.png", "png"), ("card.jpg", "jpeg"), ("card.jpeg", "jpeg"), ("card.webp", "webp")):
        if (PASTA / nome).exists():
            return f'<img src="data:image/{tipo};base64,{b64(nome)}" alt="logo">'
    return '<span class="vazio">LOGO</span>'  # sem a imagem, o card aparece vazio

_CARDS_TOPO = """<style>
body{margin:0;background:transparent;font-family:Segoe UI,Arial,sans-serif}
.linha{display:flex;gap:10px;justify-content:flex-end;padding:0}
.cartao{box-sizing:border-box;width:4.4cm;height:2.8cm;border-radius:10px;overflow:hidden;
 background:linear-gradient(180deg,#0e1f3f,#0a1730);border:1px solid #1e3a66;border-top:4px solid #ffc400;
 display:flex;flex-direction:column;align-items:center;justify-content:center}
.cartao img{width:100%;height:100%;object-fit:contain;padding:4px;box-sizing:border-box}
#r{font-weight:700;font-size:30px;color:#ffc400;line-height:1.1;font-variant-numeric:tabular-nums}
#d{font-size:16px;color:#fff;margin-top:3px}
.vazio{color:#9fb6d9;font-size:12px;letter-spacing:1px}
</style>
<div class="linha">
  <div class="cartao"><div id="r"></div><div id="d"></div></div>
  <div class="cartao">__LOGO__</div>
</div>
<script>
function t(){const n=new Date(),o={timeZone:'America/Sao_Paulo'};r.textContent=n.toLocaleTimeString('pt-BR',o);d.textContent=n.toLocaleDateString('pt-BR',o)}t();setInterval(t,1000)
try{const h=window.parent.document.documentElement;h.lang='pt-BR';h.setAttribute('translate','no');h.classList.add('notranslate')}catch(e){}
</script>"""

with cr:
    components.html(_CARDS_TOPO.replace("__LOGO__", card_logo()), height=112)

if not carregado:
    # a caixa de upload fica no canto inferior esquerdo
    with st.container(key="up_box"):
        _c1, _c2 = st.columns(2)
        arq = _c1.file_uploader("**1 · Relatório do WMS**\n\nArraste o arquivo (.xlsx, .xls ou .csv)",
                                type=["xlsx", "xls", "csv"], key="up_wms")
        arq2 = _c2.file_uploader("**2 · CT-e emitidos**\n\nArraste o arquivo (.xlsx)",
                                 type=["xlsx", "xlsm"], key="up_cte")
        entrar = st.button("ENTRAR NO PAINEL", key="btn_entrar", type="primary",
                           use_container_width=True, disabled=arq is None)
    if entrar:
        st.session_state.arquivo = (arq.name, arq.getvalue())
        st.session_state.arquivo_cte = (arq2.name, arq2.getvalue()) if arq2 else None
        st.session_state.pop("_cte_memo", None)
        st.rerun()
    st.stop()

# ---------------------------------------------------------------- BARRA VERDE DE ABERTURA
_primeira = not st.session_state.get("_ja_abriu")
st.markdown("""<style>
@keyframes listras{from{background-position:0 0}to{background-position:40px 0}}
.carga-barra{height:100%;border-radius:10px;transition:width .6s ease;
 background:repeating-linear-gradient(45deg,#1fcf5a 0 14px,#17a846 14px 28px);background-size:40px 40px;
 animation:listras .8s linear infinite}
</style>""", unsafe_allow_html=True)
_carga = st.empty()

def barra(pct):
    if not _primeira:
        return
    _carga.markdown(
        '<div style="position:fixed;left:50%;top:68%;transform:translate(-50%,-50%);z-index:99999;'
        'width:min(560px,80vw);height:26px;border:2px solid #1fcf5a;border-radius:14px;padding:3px;'
        'background:#0a1730cc;box-sizing:border-box;box-shadow:0 0 18px #1fcf5a66">'
        f'<div class="carga-barra" style="width:{pct}%"></div></div>', unsafe_allow_html=True)

barra(10)
dados_cte = pc.preparar(int(st.session_state.get("f_dias", pc.DIAS_PADRAO)))
barra(55)

try:
    df = pc.ler_planilha(*st.session_state.arquivo)
    f1 = df[df["NF_TIPO"].map(norm) == "SAIDA"]
    f2 = f1[f1["DOCUMENTO_TRANSP_NOME"].map(norm).str.contains("LUFT")]
    itens = f2[f2["DATA_PROCESSAMENTO"].astype(str).str.strip() == ""].copy()
    itens["ID"] = itens["IDNOTAFISCAL"].astype(str)
    itens["PESO"] = itens["PESO_BRUTO"].map(num)
except Exception as e:
    _carga.empty()
    st.error(f"Não foi possível ler a planilha. Confira o arquivo e as colunas. Detalhe: {e}")
    st.stop()
barra(70)
if itens.empty:
    if _primeira:
        st.markdown(_TEMA_CSS, unsafe_allow_html=True)
    _carga.empty()
    st.session_state["_ja_abriu"] = True
    st.info("Nenhuma nota passou pelos três filtros (nada aguardando separação).")
    with st.container(key="cte_root"):
        pc.render(dados_cte)
    st.stop()
if "CHAVE_DE_ACESSO" not in itens.columns:
    itens["CHAVE_DE_ACESSO"] = ""

notas = itens.groupby("ID", as_index=False).agg(
    NOTA=("NOTA_FISCAL", "first"), CHAVE=("CHAVE_DE_ACESSO", "first"), DEPOSITANTE=("DEPOSITANTE", "first"),
    CLIENTE=("CLIENTE_DESTINATARIO", "first"), CIDADE=("CIDADE_DESTINO", "first"),
    UF=("UF_DESTINO", "first"), TRANSPORTADORA=("DOCUMENTO_TRANSP_NOME", "first"),
    ITENS=("ID", "size"), PESO=("PESO", "sum"))

# toda transportadora que contém LUFT vira uma só
notas["TRANSPORTADORA"] = notas["TRANSPORTADORA"].map(
    lambda t: "LUFT LOGISTICS LTDA - BARUERI" if "LUFT" in norm(t) else t)

datas = json.loads(DATAS.read_text()) if DATAS.exists() else {}
hoje = datetime.now(ZoneInfo("America/Sao_Paulo")).date()

def situacao(i):
    if not datas.get(i):
        return "Pendente"
    d = date.fromisoformat(datas[i])
    return "Atrasada" if d < hoje else "Hoje" if d == hoje else "Programada"

notas["SEPARAR_EM"] = notas["ID"].map(lambda i: date.fromisoformat(datas[i]) if datas.get(i) else None)
notas["SITUACAO"] = notas["ID"].map(situacao)

# ---------------------------------------------------------------- COLUNAS EXTRAS (somente leitura; não alteram nada acima)
def _col(nome):  # se a coluna não existir na planilha, o painel continua abrindo
    return itens[nome] if nome in itens.columns else pd.Series("", index=itens.index)

_valor = pd.DataFrame({"ID": itens["ID"], "V": _col("VALOR_TOTAL").map(num)}).groupby("ID")["V"].sum()
_emis = pd.to_datetime(pd.DataFrame({"ID": itens["ID"], "E": _col("DATA_EMISSAO")}).groupby("ID")["E"].first(),
                       dayfirst=True, errors="coerce")
notas["VALOR"] = notas["ID"].map(_valor).fillna(0.0)
notas["PESO_TXT"] = notas["PESO"].map(kg)
notas["EMISSAO"] = notas["ID"].map(_emis.dt.strftime("%d/%m/%Y")).fillna("")  # usada na tela e no cálculo dos dias
_lanc = pd.to_datetime(pd.DataFrame({"ID": itens["ID"], "L": _col("DATA_CADASTRO")}).groupby("ID")["L"].first(),
                       dayfirst=True, errors="coerce")
notas["LANCAMENTO"] = notas["ID"].map(_lanc.dt.strftime("%d/%m/%Y %H:%M")).fillna("")
notas["DIAS_AGUARDANDO"] = (pd.Timestamp(hoje) - notas["ID"].map(_emis.dt.normalize())).dt.days.fillna(0).clip(lower=0).astype(int)

# ---------------------------------------------------------------- CT-e DE CADA NOTA (cruza pela chave de acesso)
_mapa_cte = pc.mapa_cte(dados_cte["df"]) if dados_cte["resumo"] else {}

def cte_da_nota(ch):
    """(status, nº do CT-e, prazo) da nota, procurando a chave na planilha de CT-e."""
    if not dados_cte["resumo"]:
        return ("—", "", "")
    ch = pc._so_digitos(ch)
    if len(ch) != 44:
        return ("SEM CHAVE", "", "")
    est, num, pz, dd = _mapa_cte.get(ch, ("", "", "", None))
    if not est:
        return ("FORA DA JANELA", "", "")
    return (est, num, f"{pz} · {int(dd)}d" if pz and pd.notna(dd) else pz)

_cte = notas["CHAVE"].map(cte_da_nota)
notas["CTE_STATUS"] = _cte.map(lambda x: x[0])
notas["CTE_NUM"] = _cte.map(lambda x: x[1])
notas["CTE_PRAZO"] = _cte.map(lambda x: x[2])
barra(100)
if _primeira:
    time.sleep(0.4)
    st.markdown(_TEMA_CSS, unsafe_allow_html=True)
_carga.empty()
st.session_state["_ja_abriu"] = True

rankings = [
    ("Notas por situação", notas.SITUACAO.value_counts()),
    ("Notas por transportadora", notas.TRANSPORTADORA.value_counts().head(5)),
    ("Peso por UF", notas.groupby("UF").PESO.sum().nlargest(5)),
    ("Peso por depositante", notas.groupby("DEPOSITANTE").PESO.sum().nlargest(5))]

# ---------------------------------------------------------------- E-MAIL HTML
COR_SIT = {"Atrasada": "#d93025", "Hoje": "#f29900", "Programada": "#188038", "Pendente": "#80868b"}
PRIO = {"Atrasada": 0, "Hoje": 1, "Pendente": 2, "Programada": 3}
FONTE = "font-family:Segoe UI,Calibri,Arial,sans-serif;"

# ---------------------------------------------------------------- E-MAIL COM PRINT DO PAINEL
# O print é tirado por um navegador invisível (Playwright) que abre o próprio painel com um "token":
# o app reconhece o token, carrega as mesmas planilhas (sem upload) e o navegador fotografa a Visão geral.
# Roda num processo separado (no Windows o Playwright não funciona direto dentro do Streamlit).
_SCRIPT_PRINT = r'''
import sys
from playwright.sync_api import sync_playwright

url, saida = sys.argv[1], sys.argv[2]
ESCONDER = ('header[data-testid="stHeader"],'
            'div[data-testid="stHorizontalBlock"]:has(.topo-m) .stButton,'
            '[data-baseweb="tab-list"],[role="tablist"],button[role="tab"],'
            '[data-baseweb="tab-border"],[data-baseweb="tab-highlight"]'
            '{display:none!important}'
            'div[data-baseweb="tab-panel"]{margin-top:0!important}'
            '.seta-seta{animation:none!important;opacity:1!important;transform:none!important}')
ALTURA = """() => { const m = document.querySelector('[data-testid="stMain"]') || document.querySelector('section.main');
                    return m ? m.scrollHeight : document.body.scrollHeight; }"""
# some com o aviso "Help agents write better apps" (e qualquer caixa flutuante com esse texto)
LIMPAR = """() => {
  document.querySelectorAll('*').forEach(e => {
    if (e.children.length === 0 && /Help agents write better apps/.test(e.textContent)) {
      let n = e;
      while (n && n !== document.body) {
        const p = getComputedStyle(n).position;
        if (p === 'fixed' || p === 'absolute') { n.style.display = 'none'; break; }
        n = n.parentElement;
      }
    }
  });
}"""

ESCONDER_ABAS = """() => {
  document.querySelectorAll('[role="tablist"], button[role="tab"]').forEach(e => {
    e.style.setProperty('display', 'none', 'important');
    const p = e.parentElement;
    if (p && p.querySelectorAll('[role="tabpanel"]').length === 0) {
      p.style.setProperty('display', 'none', 'important');
    }
  });
}"""

def limpar(pag):
    for txt in ("Don't show again", "Don’t show again"):
        try:
            pag.get_by_text(txt).first.click(timeout=1500)
        except Exception:
            pass
    pag.evaluate(LIMPAR)
    pag.evaluate(ESCONDER_ABAS)

with sync_playwright() as p:
    nav = p.chromium.launch(args=["--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu"])
    pag = nav.new_page(viewport={"width": 1300, "height": 1000})
    pag.goto(url)
    pag.wait_for_selector(".topo-tit", timeout=180000)
    try:
        pag.wait_for_selector(".js-plotly-plot", timeout=60000)
    except Exception:
        pass
    pag.add_style_tag(content=ESCONDER)
    pag.wait_for_timeout(3000)
    limpar(pag)
    h = int(pag.evaluate(ALTURA))
    pag.set_viewport_size({"width": 1300, "height": max(900, min(h + 40, 6000))})
    pag.wait_for_timeout(2500)
    limpar(pag)
    pag.screenshot(path=saida)
    nav.close()
'''

def tirar_print():
    """Abre o painel numa janela invisível (com as mesmas planilhas) e devolve o print (PNG em bytes)."""
    pc._instalar_chromium()
    ss = st.session_state
    token = uuid.uuid4().hex
    _pacotes_print()[token] = (ss.arquivo, ss.get("arquivo_cte"), int(ss.get("f_dias", pc.DIAS_PADRAO)))
    url = f"http://localhost:{st.get_option('server.port')}/?print={token}"
    try:
        with tempfile.TemporaryDirectory() as tmp:
            saida = Path(tmp) / "painel.png"
            r = subprocess.run([sys.executable, "-c", _SCRIPT_PRINT, url, str(saida)],
                               capture_output=True, text=True, timeout=300)
            if r.returncode != 0 or not saida.exists():
                linhas = r.stderr.strip().splitlines()
                uteis = [l for l in linhas if any(k in l for k in ("Error", "error", "[err]", ".so"))]
                raise RuntimeError(" | ".join((uteis or linhas)[-8:]) or "erro desconhecido ao abrir o painel")
            return saida.read_bytes()
    finally:
        _pacotes_print().pop(token, None)

def resumo_email():
    """(html, texto) com os números principais: notas a separar x CT-e pendentes x fora do prazo."""
    r = dados_cte["resumo"]
    base = f"{br(len(notas))} notas aguardando separação ({kg(notas.PESO.sum())})"
    if not r:
        return f"<b>{br(len(notas))}</b> notas aguardando separação ({kg(notas.PESO.sum())}).", base + "."
    html_ = (f'<b>{br(len(notas))}</b> notas aguardando separação ({kg(notas.PESO.sum())}) · '
             f'<b>{br(r["pendentes"])}</b> CT-e pendentes · '
             f'<b style="color:#d93025">{br(r["fora_prazo"])}</b> CT-e fora do prazo.')
    return html_, f'{base} | CT-e pendentes: {r["pendentes"]} | fora do prazo: {r["fora_prazo"]}.'

def html_email_print(img_src, resumo_html):
    agora = datetime.now(ZoneInfo("America/Sao_Paulo"))
    saud = "Bom dia" if agora.hour < 12 else "Boa tarde" if agora.hour < 18 else "Boa noite"
    return f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width"></head>
<body style="margin:0;padding:0;background:#eef1f6">
<table width="100%" cellpadding="0" cellspacing="0" role="presentation" bgcolor="#eef1f6"><tr><td align="center" style="padding:20px 8px">
<table width="1000" cellpadding="0" cellspacing="0" role="presentation" style="max-width:1000px;width:100%">
<tr><td style="{FONTE}font-size:16px;color:#3c4043;padding:0 0 12px 2px"><b>{saud},</b> segue o painel de <b>NOTAS AGUARDANDO SEPARAÇÃO × CT-e PENDENTES</b>.</td></tr>
<tr><td><img src="{img_src}" width="1000" alt="Painel Acompanhamento Diário" style="display:block;width:100%;max-width:1000px;height:auto;border:1px solid #dbe3ef;border-radius:6px"></td></tr>
<tr><td style="{FONTE}font-size:11px;color:#80868b;padding:12px 2px 0 2px">Planilha em anexo: notas aguardando separação, com o status e o prazo do CT-e. Mensagem automática do Painel Acompanhamento Diário Luft.</td></tr>
</table></td></tr></table></body></html>"""

def planilha_email():
    """Excel: uma aba só, com todas as notas aguardando separação (Sumitomo primeiro) e o status do CT-e."""
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as Img
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    # cidade/UF destino de TODAS as notas do WMS (inclui entrada e já separadas), cruzando pela chave de acesso
    _w = df[["CHAVE_DE_ACESSO", "CIDADE_DESTINO", "UF_DESTINO"]].copy() if all(
        c in df.columns for c in ("CHAVE_DE_ACESSO", "CIDADE_DESTINO", "UF_DESTINO")) else pd.DataFrame(
        columns=["CHAVE_DE_ACESSO", "CIDADE_DESTINO", "UF_DESTINO"])
    _w["__ch"] = _w["CHAVE_DE_ACESSO"].map(pc._so_digitos)
    _w["CIDADE_DESTINO"] = _w["CIDADE_DESTINO"].astype(str).str.strip()
    _w["UF_DESTINO"] = _w["UF_DESTINO"].astype(str).str.strip()
    _w = _w[(_w["__ch"] != "") & (_w["CIDADE_DESTINO"] != "")].drop_duplicates("__ch")
    _cid_wms = dict(zip(_w["__ch"], _w["CIDADE_DESTINO"]))
    _uf_wms = dict(zip(_w["__ch"], _w["UF_DESTINO"]))

    t = notas.copy()
    t["EXTRA"] = False
    t["TIPO"] = "SAIDA"  # a fila de separação só tem notas de saída (filtro NF_TIPO = SAIDA do WMS)
    if dados_cte["resumo"]:  # NF-e pendentes de CT-e que o painel conta (entrada ou já separadas) e que não estão na lista de separação
        _dc0 = dados_cte["df"]
        _ch0 = set(notas.CHAVE.map(pc._so_digitos))
        _p0 = _dc0[_dc0["__na_janela"] & (_dc0["__cte_status"] == "PENDENTE") & ~_dc0["__chave"].isin(_ch0)]
        if len(_p0):
            _emi0 = _p0["__data_nfe"]
            _e0 = pd.DataFrame({
                "CHAVE": _p0["__chave"].values,
                "NOTA": _p0["__nf"].values, "DEPOSITANTE": _p0["DEPOSITANTE"].values if "DEPOSITANTE" in _p0.columns else "",
                "CLIENTE": _p0["__cliente"].values,
                "CIDADE": [_cid_wms.get(c, "") for c in _p0["__chave"]],
                "UF": [_uf_wms.get(c, "") for c in _p0["__chave"]],
                "TRANSPORTADORA": "LUFT LOGISTICS LTDA - BARUERI",
                "EMISSAO": _emi0.dt.strftime("%d/%m/%Y").fillna("").values,
                "DIAS_AGUARDANDO": (pd.Timestamp(hoje) - _emi0.dt.normalize()).dt.days.fillna(0).clip(lower=0).astype(int).values,
                "ITENS": 0, "PESO": 0.0,
                "SITUACAO": ["Entrada" if str(x).upper() == "ENTRADA" else "Já separada"
                             for x in (_p0["TIPO"].values if "TIPO" in _p0.columns else [""] * len(_p0))],
                "SEPARAR_EM": None, "CTE_NUM": _p0["__cte_num"].values, "CTE_STATUS": "PENDENTE",
                "TIPO": [str(x).strip().upper() or "—" for x in
                         (_p0["TIPO"].values if "TIPO" in _p0.columns else [""] * len(_p0))],
                "LANCAMENTO": _p0["__lanc"].dt.strftime("%d/%m/%Y %H:%M").fillna("").values,
                "CTE_PRAZO": [f"{p} · {int(d)}d" if p and pd.notna(d) else p
                              for p, d in zip(_p0["__prazo"], _p0["__prazo_dias"])],
                "EXTRA": True})
            t = pd.concat([t, _e0], ignore_index=True)
    # nota antiga (fora da janela de dias): na planilha, preenche o CT-e igual às outras
    t["ANTIGA"] = t.CTE_STATUS == "FORA DA JANELA"
    for i in t.index[t["ANTIGA"]]:
        _rel = dados_cte["rel"]
        _ach = _rel[_rel["chave"] == pc._so_digitos(t.at[i, "CHAVE"])]
        if len(_ach):
            t.at[i, "CTE_STATUS"] = "EMITIDO"
            t.at[i, "CTE_NUM"] = " / ".join(dict.fromkeys(_ach["cte"]))
            t.at[i, "CTE_PRAZO"] = ""
        else:
            _ref = pd.to_datetime(t.at[i, "LANCAMENTO"] or t.at[i, "EMISSAO"], dayfirst=True, errors="coerce")
            t.at[i, "CTE_STATUS"] = "PENDENTE"
            t.at[i, "CTE_PRAZO"] = ""
            if pd.notna(_ref):
                _d = (pd.Timestamp(hoje) - _ref.normalize()).days
                _pz = "FORA DO PRAZO" if _d > pc.PRAZO_DIAS else "DENTRO DO PRAZO"
                t.at[i, "CTE_PRAZO"] = f"{_pz} · {_d}d"

    t["CRIT"] = t.DEPOSITANTE.map(norm).str.contains("SUMITOMO")
    t["FORA"] = t.CTE_PRAZO.str.startswith("FORA")
    t = t.sort_values(["CRIT", "FORA", "DIAS_AGUARDANDO", "PESO"], ascending=False)

    colunas = [("Chave NF-e", 48), ("Nota", 14), ("Depositante", 44), ("Cliente", 44), ("CIDADE DESTINO", 24), ("UF DESTINO", 11),
               ("Transportadora", 34), ("Lançamento", 18), ("Dias", 7), ("Itens", 7), ("Peso (kg)", 13),
               ("Situação", 13), ("Separar em", 15), ("Tipo", 12), ("CT-e", 14), ("Status CT-e", 18), ("Prazo CT-e", 26)]
    wb = Workbook()
    ws = wb.active
    ws.title = "NF-e Separar x CT-e fora prazo"
    azul = PatternFill("solid", fgColor="0A1F45")
    linha_fina = Side(style="thin", color="B7C3D6")
    borda = Border(left=linha_fina, right=linha_fina, top=linha_fina, bottom=linha_fina)
    meio = Alignment(vertical="center", wrap_text=True)

    # cabeçalho: logo, empresa e título
    titulos = [("LUFT LOGISTICS", 20, "FFC400", 30), ("NOTAS AGUARDANDO SEPARAÇÃO × CT-e PENDENTES", 15, "FFFFFF", 24),
               (f"Gerado em {datetime.now(ZoneInfo('America/Sao_Paulo')):%d/%m/%Y %H:%M}", 11, "FFFFFF", 20)]
    for lin, (texto, tam, cor, altura) in enumerate(titulos, 1):
        for col in range(1, len(colunas) + 1):
            ws.cell(lin, col).fill = azul
        c = ws.cell(lin, 1, texto)
        c.font = Font(size=tam, bold=lin < 3, color=cor)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=14)  # indent 14 = começa depois do logo
        ws.row_dimensions[lin].height = altura

    for nome in ("logo.png", "card.png", "card.jpg", "card.jpeg"):
        if (PASTA / nome).exists():
            img = Img(str(PASTA / nome))
            escala = min(95 / img.width, 90 / img.height)
            img.width, img.height = int(img.width * escala), int(img.height * escala)
            ws.add_image(img, "A1")
            break

    for col, (nome, largura) in enumerate(colunas, 1):
        c = ws.cell(5, col, nome)
        c.fill, c.border, c.alignment = azul, borda, meio
        c.font = Font(bold=True, color="FFFFFF")
        ws.column_dimensions[c.column_letter].width = largura

    for lin, (_, r) in enumerate(t.iterrows(), 6):
        # coluna L "Separar em": Entrada / Já separada mostram a própria situação; as demais mostram a data
        if r.EXTRA:
            separar_em = r.SITUACAO
        elif pd.notna(r.SEPARAR_EM) and r.SEPARAR_EM:
            separar_em = r.SEPARAR_EM.strftime("%d/%m/%Y")
        else:
            separar_em = "?"
        valores = [pc._so_digitos(r.CHAVE), r.NOTA, r.DEPOSITANTE, r.CLIENTE, r.CIDADE, r.UF, r.TRANSPORTADORA, r.LANCAMENTO or "—",
                   int(r.DIAS_AGUARDANDO), "—" if r.EXTRA else int(r.ITENS), "—" if r.EXTRA else round(float(r.PESO)),
                   r.SITUACAO,
                   separar_em,
                   r.TIPO,
                   r.CTE_NUM or "—", r.CTE_STATUS, r.CTE_PRAZO or "—"]
        for col, v in enumerate(valores, 1):
            c = ws.cell(lin, col, v)
            c.border, c.alignment = borda, meio
            if col == 1:
                c.number_format = "@"  # chave como texto: o Excel não corta os 44 dígitos
            if r.CRIT:
                c.fill = PatternFill("solid", fgColor="FFD6D6")
                c.font = Font(bold=True, color="B00000")
        ws.cell(lin, 11).number_format = "#,##0"
        ws.cell(lin, 13).alignment = Alignment(horizontal="center", vertical="center")
        # destaque do CT-e (colunas 15 a 17): pendente = laranja, fora do prazo = laranja forte, emitido = verde
        if r.CTE_STATUS == "PENDENTE":
            for col in (15, 16, 17):
                c = ws.cell(lin, col)
                c.fill = PatternFill("solid", fgColor="FFE8D6")
                c.font = Font(bold=True, color="E8590C" if r.FORA else "C2410C")
        elif r.CTE_STATUS == "EMITIDO":
            for col in (15, 16, 17):
                ws.cell(lin, col).font = Font(color="15803D", bold=not r.CRIT)

    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A5:Q{ws.max_row}"
    ws.print_title_rows = "5:5"
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0

    if dados_cte["resumo"]:
        # aviso na linha 4, explicando por que os totais podem diferir do painel
        _n_pend1 = int(((t.CTE_STATUS == "PENDENTE") & ~t.ANTIGA).sum())
        _n_fora1 = int((t.CTE_PRAZO.str.startswith("FORA") & ~t.ANTIGA).sum())
        _n_ant = int(((t.CTE_STATUS == "PENDENTE") & t.ANTIGA).sum())
        _txt_ant = f"Há mais {_n_ant} pendente(s) anterior(es) à janela de dias. " if _n_ant else ""
        c = ws.cell(4, 1, f"CT-e pendentes: {br(_n_pend1)} · fora do prazo: {br(_n_fora1)} (mesmos números do painel). "
                          f"{_txt_ant}"
                          f"Linhas com Situação 'Entrada' ou 'Já separada' não estão na fila de separação, mas têm CT-e pendente.")
        c.font = Font(size=10, bold=True, color="B91C1C")
        c.alignment = Alignment(horizontal="left", vertical="center")

    saida = io.BytesIO()
    wb.save(saida)
    return saida.getvalue()

def enviar(destinos, png):
    usuario, senha = st.secrets["REMETENTE_EMAIL"], st.secrets["REMETENTE_SENHA_APP"]
    resumo_html, resumo_txt = resumo_email()
    corpo = html_email_print("cid:painelluft", resumo_html)
    anexo = planilha_email()
    falhas = []
    with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, timeout=30) as smtp:
        smtp.login(usuario, senha)
        msg = EmailMessage()
        msg["Subject"] = "NOTAS AGUARDANDO SEPARAÇÃO x CT-e PENDENTES"
        msg["From"] = f"{NOME_REMETENTE} <{usuario}>"
        msg["To"] = ", ".join(destinos)
        msg.set_content(f"Resumo: {resumo_txt}")
        msg.add_alternative(corpo, subtype="html")
        msg.get_body(preferencelist=("html",)).add_related(png, "image", "png", cid="<painelluft>")
        msg.add_attachment(anexo, maintype="application",
                           subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           filename=f"notas_a_separar_x_cte_{hoje:%d-%m-%Y}.xlsx")
        try:
            recusados = smtp.send_message(msg, to_addrs=list(destinos))
            falhas.extend(recusados.keys())
        except smtplib.SMTPRecipientsRefused as e:
            falhas.extend(e.recipients.keys())
        except smtplib.SMTPException:
            falhas.extend(destinos)
    return falhas

def disparar(destinos, png=None):
    try:
        with st.spinner("Tirando o print do painel e enviando... (pode levar um pouco)"):
            falhas = enviar(destinos, png or tirar_print())
        if falhas:
            st.warning("Falhou para: " + ", ".join(falhas))
        else:
            st.success("E-mails enviados.")
    except Exception as e:
        st.error(f"Não foi possível enviar. Confira o secrets.toml, a rede e se o Playwright está instalado. Detalhe: {e}")

if enviar_clique:
    disparar(DESTINATARIOS)

# ---------------------------------------------------------------- REGRA EM DESTAQUE (as colunas que mandam)
_sit = notas.SITUACAO.value_counts()
_atr, _pen = int(_sit.get("Atrasada", 0)), int(_sit.get("Pendente", 0))


# ---------------------------------------------------------------- CLIQUE: cards e gráficos abrem as notas da categoria
if "_v" not in st.session_state:
    st.session_state["_v"] = 0

def abrir(titulo, df, por=("PESO", False)):
    df = df.sort_values(por[0], ascending=por[1])
    st.session_state["abrir"] = (titulo, list(df.ID))

def card(cor, chave, valor, rotulo, sub, titulo, df, por=("PESO", False)):
    texto = f"{valor}\n\n**{rotulo}**" + (f" *{sub}*" if sub else "")
    if st.button(texto, key=f"card_{cor}_{chave}", use_container_width=True):
        abrir(titulo, df, por)

@st.dialog("Notas da categoria", width="large")
def detalhe(titulo, ids):
    sub = notas.set_index("ID").loc[ids].reset_index()
    st.markdown(f"### {titulo}")
    c1, c2, c3 = st.columns(3)
    c1.metric("Notas", br(len(sub)))
    c2.metric("Peso bruto", kg(sub.PESO.sum()))
    c3.metric("Espera máxima", f"{int(sub.DIAS_AGUARDANDO.max())} dias" if len(sub) else "—")
    st.dataframe(sub[["NOTA", "DEPOSITANTE", "CLIENTE", "CIDADE", "UF", "TRANSPORTADORA", "SEPARAR_EM",
                      "SITUACAO", "CTE_STATUS", "CTE_PRAZO", "PESO_TXT", "EMISSAO", "DIAS_AGUARDANDO"]],
                 hide_index=True, use_container_width=True,
                 column_config={"DEPOSITANTE": st.column_config.TextColumn("DEPOSITANTE", width="large"),
                                "SEPARAR_EM": st.column_config.DateColumn("Separar em", format="DD/MM/YYYY"),
                                "CTE_STATUS": st.column_config.TextColumn("Status CT-e"),
                                "CTE_PRAZO": st.column_config.TextColumn("Prazo CT-e"),
                                "PESO_TXT": st.column_config.TextColumn("Peso"),
                                "EMISSAO": st.column_config.TextColumn("Emissão"),
                                "DIAS_AGUARDANDO": st.column_config.NumberColumn("Dias desde emissão", format="%d")})

def tabela_cte(d):
    """Lista de NF-e (do painel CT-e) para o diálogo dos cards de CT-e."""
    d = d.sort_values("__prazo_dias", ascending=False, kind="mergesort")
    return pd.DataFrame({
        "NF-e": d["__nf"].values, "CLIENTE": d["__cliente"].values,
        "DEPOSITANTE": d["DEPOSITANTE"].values if "DEPOSITANTE" in d.columns else "",
        "TIPO": d["TIPO"].values if "TIPO" in d.columns else "",
        "DATA LANÇAMENTO": d["__lanc"].map(pc.fmt_data).values,
        "PRAZO": d["__prazo"].values,
        "DIAS": d["__prazo_dias"].fillna(0).astype(int).values})

def card_cte(cor, chave, valor, rotulo, sub, titulo, tabela):
    texto = f"{valor}\n\n**{rotulo}**" + (f" *{sub}*" if sub else "")
    if st.button(texto, key=f"card_{cor}_{chave}", use_container_width=True, disabled=tabela is None):
        st.session_state["abrir_cte"] = (titulo, tabela)

@st.dialog("CT-e", width="large")
def detalhe_cte(titulo, tabela):
    st.markdown(f"### {titulo}")
    c1, c2 = st.columns(2)
    c1.metric("NF-e", br(len(tabela)))
    c2.metric("Maior atraso", f"{int(tabela.DIAS.max())} dias" if len(tabela) else "—")
    st.dataframe(tabela, hide_index=True, use_container_width=True)

def resolver(titulo, p, fig):
    """Recebe o ponto clicado no gráfico e devolve (título, notas daquela categoria)."""
    x, y = str(p.get("x", "")), str(p.get("y", ""))
    n = notas
    if titulo.startswith("Agenda"):
        sit = fig.data[p.get("curve_number", 0)].name
        dia = n.SEPARAR_EM.map(lambda d: d.strftime("%d/%m") if pd.notna(d) and d else "")
        return f"Separar em {x} · {sit}", n[(dia == x) & (n.SITUACAO == sit)]
    if titulo.startswith("Tempo"):
        faixas = {"0–1 dias": (0, 1), "2–3 dias": (2, 3), "4–7 dias": (4, 7), "8–15 dias": (8, 15), "+15 dias": (16, 10**6)}
        a, b = faixas.get(x, (0, 0))
        return f"{x}", n[n.DIAS_AGUARDANDO.between(a, b)]
    if titulo.startswith("Cidades"):
        chave = (n.CIDADE.map(norm) + "/" + n.UF.map(norm)).replace("/", "SEM DESTINO")
        return f"Destino: {y}", n[chave == y]
    if titulo == "Peso por UF":
        return f"UF: {y}", n[n.UF.map(lambda v: str(v)[:28]) == y]
    if titulo == "Peso por depositante":
        nome = y.replace("<br>", " ")
        return f"Depositante: {nome}", n[n.DEPOSITANTE.map(lambda v: " ".join(str(v).split())) == nome]
    return None

def clicavel(fig):
    titulo = fig.layout.title.text
    ev = st.plotly_chart(fig, use_container_width=True, theme=None, on_select="rerun",
                         selection_mode="points", key=f"g_{titulo}_{st.session_state['_v']}")
    try:
        pts = ev.selection.points
    except Exception:
        pts = []
    if pts:
        res = resolver(titulo, pts[0], fig)
        if res:
            abrir(*res)
            st.session_state["_v"] += 1  # zera a seleção do gráfico para o próximo clique
            st.rerun()

# ---------------------------------------------------------------- ABAS
visao, cte_tab, email = st.tabs(["Visão geral", "Painel CT-e / NF-e", "Enviar por e-mail"])
with visao:
    # cards da frente: CT-e pendentes | CT-e fora do prazo
    _r, _dc = dados_cte["resumo"], dados_cte["df"]
    if _r:
        _pend = tabela_cte(_dc[_dc["__na_janela"] & (_dc["__cte_status"] == "PENDENTE")])
        _fora = tabela_cte(_dc[_dc["__na_janela"] & (_dc["__prazo"] == "FORA DO PRAZO")])
    k1, k2, k3 = st.columns([1.15, 1, 1])
    with k1:
        st.markdown('<div class="seta-card"><span class="seta-txt">CT-e PENDENTE</span>'
                    '<span class="seta-seta">➜</span></div>', unsafe_allow_html=True)
    with k2:
        card_cte("am", "ctepend", br(_r["pendentes"]) if _r else "—", "CT-e pendentes", "",
                 "CT-e pendentes (sem CT-e emitido)", _pend if _r else None)
    with k3:
        card_cte("lj", "ctefora", br(_r["fora_prazo"]) if _r else "—", "CT-e fora do prazo", "",
                 "CT-e fora do prazo", _fora if _r else None)
    st.write(f"Filtros: {br(len(df))} linhas → saída {br(len(f1))} → Luft {br(len(f2))} → sem processamento {br(len(itens))}")

    _ant = notas.loc[notas.DIAS_AGUARDANDO.idxmax()]
    _max = int(_ant.DIAS_AGUARDANDO)
    _antigas = notas[notas.DIAS_AGUARDANDO == _max]  # só as notas com a maior espera

    # card grande (mesmo estilo do Sumitomo): notas aguardando separação
    card("am", "aguardando", f"{br(len(notas))} notas", "NOTAS AGUARDANDO SEPARAÇÃO",
         f"{kg(notas.PESO.sum())}", "Todas as notas aguardando separação",
         notas, por=("DIAS_AGUARDANDO", False))

    # card crítico: Sumitomo (prioridade)
    _sum = notas[notas.DEPOSITANTE.map(norm).str.contains("SUMITOMO")]
    if len(_sum):
        card("vm", "sumitomo", f"{br(len(_sum))} notas", "🚨 SUMITOMO · CRÍTICO · PRIORIDADE",
             f"{kg(_sum.PESO.sum())} · aguardando separação", "SUMITOMO · crítico · prioridade", _sum)

    d1, d2, d3, d4 = st.columns(4)
    with d1:
        card("az", "dep", br(notas.DEPOSITANTE.nunique()), "Depositantes", "",
             "Notas por depositante", notas, por=("DEPOSITANTE", True))
    with d2:
        card("az", "cid", br(notas.CIDADE.map(norm).nunique()), "Cidades de destino", "",
             "Notas por cidade de destino", notas, por=("CIDADE", True))
    with d3:
        card("az", "uf", br(notas.UF.map(norm).replace("", pd.NA).nunique()), "UFs de destino", "",
             "Notas por UF de destino", notas, por=("UF", True))
    with d4:
        card("am", "antiga", f"{_max} dias", "Notas mais antigas", f"{br(len(_antigas))} nota(s)",
             f"Notas mais antigas · {_max} dias desde a emissão", _antigas, por=("PESO", False))

    def estilo(fig, h=300, horizontal=True):
        fig.update_layout(template="plotly_dark", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                          height=h, font=dict(size=17, color="#ffffff"), title_font_size=20, separators=",.",
                          margin=dict(l=0, r=110 if horizontal else 10, t=50, b=10), xaxis_title=None,
                          yaxis_title=None, xaxis_gridcolor="#ffffff22", yaxis_gridcolor="#ffffff22",
                          legend_title_text="", showlegend=not horizontal)
        if horizontal:
            fig.update_layout(yaxis_autorange="reversed")
        return fig

    graficos = []
    ag = (notas.dropna(subset=["SEPARAR_EM"]).groupby(["SEPARAR_EM", "SITUACAO"]).size()
          .reset_index(name="NOTAS").sort_values("SEPARAR_EM"))
    if len(ag):
        ag["DIA"] = ag["SEPARAR_EM"].map(lambda d: d.strftime("%d/%m"))
        fig = px.bar(ag, x="DIA", y="NOTAS", color="SITUACAO", color_discrete_map=COR_SIT, text_auto=True,
                     title="Agenda de separação (notas por dia)", category_orders={"DIA": list(ag["DIA"])})
        graficos.append(estilo(fig, horizontal=False))
    ordem_idade = ["0–1 dias", "2–3 dias", "4–7 dias", "8–15 dias", "+15 dias"]
    idade = (pd.cut(notas.DIAS_AGUARDANDO, [-1, 1, 3, 7, 15, 10**6], labels=ordem_idade)
             .value_counts().reindex(ordem_idade).fillna(0))
    fig = px.bar(x=idade.index.astype(str), y=idade.values, text_auto=",.0f", title="Tempo desde a emissão (notas)")
    fig.update_traces(marker_color=["#188038", "#7cb342", "#f29900", "#e8710a", "#d93025"], textposition="outside",
                      cliponaxis=False, textfont=dict(size=18, color="#ffffff"))
    graficos.append(estilo(fig, h=420, horizontal=False))
    cid = (notas.CIDADE.map(norm) + "/" + notas.UF.map(norm)).replace("/", "SEM DESTINO").value_counts().head(8)
    fig = px.bar(x=cid.values, y=list(cid.index), orientation="h", title="Cidades de destino (notas) · apoio à rota", text_auto=",.0f")
    fig.update_traces(marker_color="#22a7ff", textposition="outside", cliponaxis=False, textfont=dict(size=18, color="#ffffff"))
    graficos.append(estilo(fig))

    # gráficos de peso (UF e depositante): só são montados aqui, a tela é desenhada logo abaixo
    ranking_figs = {}
    for titulo, serie in rankings:
        if titulo in ("Notas por situação", "Notas por transportadora"):
            continue  # removidos da tela (o e-mail continua usando)
        import textwrap
        nomes = ["<br>".join(textwrap.wrap(str(x), 34, break_long_words=False, break_on_hyphens=False)) for x in serie.index]
        textos = [kg(v) if titulo.startswith("Peso") else br(v) for v in serie.values]
        fig = px.bar(x=serie.values, y=nomes, orientation="h", title=titulo, text=textos)
        fig.update_traces(marker_color="#22a7ff", textposition="outside", cliponaxis=False,
                          textfont=dict(size=18, color="#ffffff"))
        fig.update_layout(template="plotly_dark", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                          height=300, font=dict(size=17, color="#ffffff"), title_font_size=20, separators=",.",
                          margin=dict(l=0, r=60, t=50, b=10), xaxis_title=None, yaxis_title=None,
                          yaxis_autorange="reversed", xaxis_gridcolor="#ffffff22")
        if titulo == "Peso por depositante":
            fig.update_layout(height=420, bargap=.35)
            fig.update_yaxes(tickfont_size=14, automargin=True, ticksuffix="  ")
        ranking_figs[titulo] = fig

    # ordem dos gráficos na tela (a agenda só aparece quando houver datas preenchidas)
    todos = {g.layout.title.text: g for g in graficos if g is not None}
    todos.update(ranking_figs)
    ordem = ["Agenda de separação (notas por dia)",
             "Tempo desde a emissão (notas)",
             "Peso por depositante",
             "Cidades de destino (notas) · apoio à rota",
             "Peso por UF"]
    graficos = [todos[t] for t in ordem if t in todos]

    for i, fig in enumerate(graficos):
        if i % 2 == 0:
            gcols = st.columns(2)
        with gcols[i % 2]:
            with st.container(border=True):
                clicavel(fig)

    # abre a janela com as notas da categoria clicada (card ou gráfico)
    _ab = st.session_state.pop("abrir", None)
    _ab2 = st.session_state.pop("abrir_cte", None)
    if _ab:
        detalhe(*_ab)
    elif _ab2:
        detalhe_cte(*_ab2)


with cte_tab:
    with st.container(key="cte_root"):   # o painel CT-e abre aqui como sempre, com todas as funções
        pc.render(dados_cte)

with email:
    st.caption("O e-mail leva no corpo um print do painel principal (Notas aguardando separação × CT-e pendentes) "
               "e a planilha em anexo (notas a separar com o status e o prazo do CT-e).")
    st.download_button("📊 Baixar a planilha do e-mail", planilha_email(), f"notas_a_separar_{hoje}.xlsx")
    if st.button("📸 Gerar print agora"):
        try:
            with st.spinner("Abrindo o painel e tirando o print..."):
                st.session_state["print_png"] = tirar_print()
        except Exception as e:
            st.error(f"Não foi possível tirar o print. Detalhe: {e}")
    if st.session_state.get("print_png"):
        st.image(st.session_state["print_png"], caption="Prévia do print que vai no e-mail", use_container_width=True)
    else:
        st.info("Clique em “Gerar print agora” para ver a prévia. Se enviar sem gerar, o print é tirado na hora do envio.")
    if not DESTINATARIOS:
        st.warning("Nenhum destinatário. Confira a lista DESTINATARIOS no .streamlit/secrets.toml.")
    destinos = st.multiselect("Destinatários", DESTINATARIOS, default=DESTINATARIOS)
    ok = st.checkbox("Conferi a prévia e os destinatários")
    if st.button("Enviar e-mails", type="primary", disabled=not (ok and destinos)):
        disparar(destinos, st.session_state.get("print_png"))




#  python -m streamlit run app.py
