import datetime
import json
import os
import unicodedata
from urllib.parse import quote
from zoneinfo import ZoneInfo

import openpyxl
import streamlit as st
from fpdf import FPDF
from google import genai
from google.genai import types

try:
    from google.cloud import firestore
    from google.oauth2 import service_account
    HAS_FIRESTORE_LIB = True
except Exception:
    HAS_FIRESTORE_LIB = False

st.set_page_config(
    page_title="Casa do Eucalipto — Orçamentos",
    page_icon="🌲",
    layout="wide",
    initial_sidebar_state="collapsed",
)

TZ_BR = ZoneInfo("America/Sao_Paulo")
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, "Tabela_Completa_Casa_do_Eucalipto_2026-v6.xlsx")
CONFIG_LOCAL_FILE = os.path.join(BASE_DIR, "config_local.json")
FIREBASE_KEY_FILE = os.path.join(BASE_DIR, "firebase_key.json")
PEDIDO_LOCAL_FILE = os.path.join(BASE_DIR, "ultimo_pedido.json")
LOGO_FILE = os.path.join(BASE_DIR, "CasadoEucalipto-Logo-Saida.png")

LOJAS = {
    "Jaboticatubas": {
        "titulo": "Unidade Jaboticatubas",
        "endereco": "Rodovia MG-010, KM 54 - Jaboticatubas/MG",
        "horario": "Segunda a Sexta, das 07:30 as 17:00 | Sabado, das 07:30 as 12:00",
        "telefone": "(31) 98479-7788",
        "wpp_num": "5531984797788",
        "wpp_link": "https://api.whatsapp.com/send?phone=5531984797788",
    },
    "Ibirite": {
        "titulo": "Unidade Ibirite",
        "endereco": "Rodovia MG-040, 4039 - Ibirite/MG",
        "horario": "Segunda a Sexta, das 08:00 as 17:00 | Sabado, das 08:00 as 12:00",
        "telefone": "(31) 99940-6876",
        "wpp_num": "5531999406876",
        "wpp_link": "https://api.whatsapp.com/send?phone=5531999406876",
    },
}

# ==============================================================================
# ESTILO VISUAL (TEMA CLARO FORÇADO + RESPONSIVO PARA ANDROID E DESKTOP)
# ==============================================================================
st.markdown(
    """
    <style>
        #MainMenu {visibility: hidden;}
        footer {visibility: hidden;}
        header[data-testid="stHeader"] {background-color: #FAF9F6;}

        .stApp, [data-testid="stAppViewContainer"] {
            background-color: #FAF9F6 !important;
            color: #2C241D !important;
        }
        [data-testid="stSidebar"] {
            background-color: #EFECE4 !important;
            color: #2C241D !important;
        }
        .block-container {
            padding-top: 0.9rem;
            padding-bottom: 2.5rem;
            max-width: 1280px;
        }

        /* Alto contraste garantido mesmo com Android/Windows em Modo Escuro */
        label, .stMarkdown, .stText, p, span, h1, h2, h3, h4, div {
            color: #2C241D;
        }
        [data-testid="stExpander"] {
            background-color: #FFFFFF;
            border: 1px solid #DDD6CA;
            border-radius: 12px;
        }
        [data-testid="stExpander"] summary p {
            color: #2C241D !important;
            font-weight: 700 !important;
        }

        /* Abas otimizadas para toque no celular */
        .stTabs [data-baseweb="tab-list"] {
            gap: 6px;
            background-color: transparent;
            flex-wrap: wrap;
        }
        .stTabs [data-baseweb="tab"] {
            background-color: #EFECE4;
            color: #2C241D !important;
            border-radius: 10px;
            padding: 10px 14px;
            font-weight: 700;
            font-size: 0.92rem;
            min-height: 44px;
        }
        .stTabs [aria-selected="true"] {
            background-color: #466D29 !important;
            color: #FFFFFF !important;
        }
        .stTabs [aria-selected="true"] p {
            color: #FFFFFF !important;
        }

        /* Cabeçalho principal */
        .cde-header-box {
            background: linear-gradient(135deg, #3D5F24 0%, #5D8E38 100%);
            padding: 0.95rem 1.25rem;
            border-radius: 14px;
            margin-bottom: 0.85rem;
            box-shadow: 0 4px 14px rgba(61, 95, 36, 0.18);
        }
        .cde-header-box h2 {
            margin: 0;
            font-size: 1.32rem;
            font-weight: 800;
            color: #FFFFFF !important;
        }
        .cde-header-box p {
            margin: 0.25rem 0 0 0;
            font-size: 0.85rem;
            color: #EBF3E4 !important;
        }
        .logo-card {
            background: #FFFFFF;
            border: 1px solid #DDD6CA;
            border-radius: 14px;
            padding: 0.4rem 0.65rem;
            display: flex;
            align-items: center;
            justify-content: center;
            box-shadow: 0 2px 8px rgba(44, 36, 29, 0.06);
        }

        /* Cartões KPI */
        .kpi-card {
            background: #FFFFFF;
            border: 1px solid #DDD6CA;
            border-left: 4px solid #5D8E38;
            border-radius: 12px;
            padding: 0.8rem 0.95rem;
            margin-bottom: 0.5rem;
            box-shadow: 0 2px 6px rgba(44, 36, 29, 0.05);
        }
        .kpi-card.brown {
            border-left-color: #755739;
        }
        .kpi-card.highlight {
            background: #EBF3E4;
            border-color: #5D8E38;
        }
        .kpi-label {
            font-size: 0.74rem;
            text-transform: uppercase;
            letter-spacing: 0.4px;
            color: #4A423B !important;
            font-weight: 700;
            margin-bottom: 0.2rem;
        }
        .kpi-value {
            font-size: 1.28rem;
            font-weight: 800;
            color: #2C241D !important;
        }
        .kpi-sub {
            font-size: 0.76rem;
            color: #4A423B !important;
            margin-top: 0.15rem;
        }

        /* Botões grandes e fáceis de tocar no Android */
        div.stButton > button, div.stDownloadButton > button {
            min-height: 46px;
            border-radius: 10px;
            font-weight: 700;
            font-size: 0.95rem;
        }
        div.stButton > button[kind="primary"] {
            background-color: #466D29 !important;
            border-color: #466D29 !important;
            color: #FFFFFF !important;
        }
        div.stButton > button[kind="primary"] p {
            color: #FFFFFF !important;
        }
        div.stButton > button[kind="primary"]:hover {
            background-color: #5D8E38 !important;
            border-color: #5D8E38 !important;
        }
        div.stButton > button[kind="secondary"], div.stDownloadButton > button {
            background-color: #FFFFFF !important;
            border: 1.5px solid #5D8E38 !important;
            color: #2C241D !important;
        }
        div.stButton > button[kind="secondary"] p, div.stDownloadButton > button p {
            color: #2C241D !important;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# UTILITÁRIOS GERAIS
# ==============================================================================
def agora_br():
    return datetime.datetime.now(TZ_BR)


def normalizar(txt):
    s = unicodedata.normalize("NFKD", str(txt or "").lower())
    return "".join(ch for ch in s if not unicodedata.combining(ch))


def format_brl(val):
    return f"R$ {float(val or 0.0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def limpar_texto(txt):
    return str(txt or "").encode("latin-1", "replace").decode("latin-1")


def obter_secret(chave, padrao=""):
    try:
        if chave in st.secrets:
            return st.secrets[chave]
    except Exception:
        pass
    return os.environ.get(chave, padrao)


def carregar_config_local():
    if os.path.exists(CONFIG_LOCAL_FILE):
        try:
            with open(CONFIG_LOCAL_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass
    return {
        "api_key": str(obter_secret("GEMINI_API_KEY", "")),
        "app_password": str(obter_secret("APP_PASSWORD", "")),
    }


def salvar_config_local(api_key):
    cfg = carregar_config_local()
    cfg["api_key"] = (api_key or "").strip()
    try:
        with open(CONFIG_LOCAL_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def salvar_logo_local(uploaded_file):
    if uploaded_file is not None:
        with open(LOGO_FILE, "wb") as f:
            f.write(uploaded_file.getvalue())
        return True
    return False


def config_padrao():
    return {
        "loja": "Jaboticatubas",
        "cliente": "Cliente Balcao / WhatsApp",
        "parcelamento": "Ate 5x sem juros no cartao",
        "frete_valor": 0.0,
        "prazo": "Ate 5 dias uteis",
        "frete_cond": "A combinar",
        "exibir_avista": True,
        "validade": "5 dias",
    }


# ==============================================================================
# CONEXÃO COM CLOUD FIRESTORE (FIREBASE) + FALLBACK LOCAL
# ==============================================================================
@st.cache_resource(show_spinner=False)
def obter_firestore_client():
    if not HAS_FIRESTORE_LIB:
        return None, "Biblioteca google-cloud-firestore não instalada."

    # 1) Streamlit Cloud Secrets ([firebase])
    try:
        if "firebase" in st.secrets:
            fb_dict = dict(st.secrets["firebase"])
            if "private_key" in fb_dict and isinstance(fb_dict["private_key"], str):
                fb_dict["private_key"] = fb_dict["private_key"].replace("\\n", "\n")
            creds = service_account.Credentials.from_service_account_info(fb_dict)
            db = firestore.Client(credentials=creds, project=fb_dict.get("project_id"))
            return db, f"Conectado ({fb_dict.get('project_id', 'Firebase')})"
    except Exception as exc:
        return None, f"Erro nos Secrets [firebase]: {exc}"

    # 2) Arquivo local firebase_key.json
    if os.path.exists(FIREBASE_KEY_FILE):
        try:
            creds = service_account.Credentials.from_service_account_file(FIREBASE_KEY_FILE)
            db = firestore.Client(credentials=creds, project=creds.project_id)
            return db, f"Conectado ({creds.project_id})"
        except Exception as exc:
            return None, f"Erro no firebase_key.json: {exc}"

    return None, "Aguardando credenciais [firebase]"


def carregar_rascunho():
    db, _ = obter_firestore_client()
    if db is not None:
        try:
            doc = db.collection("cde_sistema").document("rascunho_atual").get()
            if doc.exists:
                data = doc.to_dict() or {}
                cfg = config_padrao()
                cfg.update(data.get("config", {}))
                itens = data.get("itens", [])
                return cfg, itens
        except Exception:
            pass

    if os.path.exists(PEDIDO_LOCAL_FILE):
        try:
            with open(PEDIDO_LOCAL_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                cfg = config_padrao()
                cfg.update(data.get("config", {}))
                return cfg, data.get("itens", [])
        except Exception:
            pass

    return config_padrao(), []


def salvar_rascunho(config, itens):
    payload = {
        "config": config,
        "itens": itens,
        "atualizado_em": agora_br().isoformat(),
    }
    db, _ = obter_firestore_client()
    if db is not None:
        try:
            db.collection("cde_sistema").document("rascunho_atual").set(payload)
        except Exception:
            pass

    try:
        with open(PEDIDO_LOCAL_FILE, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def gerar_numero_orcamento(loja_nome, out_dir):
    agora = agora_br()
    data_br = agora.strftime("%d/%m/%Y")
    hora_br = agora.strftime("%H:%M")
    data_arq = agora.strftime("%d-%m-%Y")
    hora_arq = agora.strftime("%Hh%M")

    prefixo_arq = f"Orcamento_{loja_nome}_{data_arq}_{hora_arq}"
    existentes = 0

    # Conta no Firestore (garante sequência 1, 2, 3 mesmo na nuvem)
    db, _ = obter_firestore_client()
    if db is not None:
        try:
            docs = (
                db.collection("cde_orcamentos")
                .where("loja", "==", loja_nome)
                .where("data_arq", "==", data_arq)
                .where("hora_arq", "==", hora_arq)
                .stream()
            )
            existentes = sum(1 for _ in docs)
        except Exception:
            pass

    # Também verifica arquivos locais caso esteja offline
    if os.path.exists(out_dir):
        locais = sum(
            1
            for nome in os.listdir(out_dir)
            if nome.startswith(prefixo_arq) and nome.lower().endswith(".pdf")
        )
        existentes = max(existentes, locais)

    seq = existentes + 1
    num_exibicao = f"{data_br} {hora_br} ({seq})"
    nome_arquivo = f"{prefixo_arq}-{seq}.pdf"
    doc_id = f"{loja_nome}_{data_arq}_{hora_arq}_{seq}"
    return {
        "data_br": data_br,
        "hora_br": hora_br,
        "data_arq": data_arq,
        "hora_arq": hora_arq,
        "seq": seq,
        "num_exibicao": num_exibicao,
        "nome_arquivo": nome_arquivo,
        "doc_id": doc_id,
    }


def salvar_orcamento_firestore(meta_num, config, itens, metricas):
    db, _ = obter_firestore_client()
    if db is None:
        return False
    try:
        registro = {
            "numero_orcamento": meta_num["num_exibicao"],
            "nome_arquivo": meta_num["nome_arquivo"],
            "data_br": meta_num["data_br"],
            "hora_br": meta_num["hora_br"],
            "data_arq": meta_num["data_arq"],
            "hora_arq": meta_num["hora_arq"],
            "seq": meta_num["seq"],
            "loja": config["loja"],
            "cliente": config["cliente"],
            "config": config,
            "itens": itens,
            "subtotal_mat": metricas["subtotal_mat"],
            "frete_valor": metricas["frete_val"],
            "total_venda": metricas["total_venda"],
            "total_avista": metricas["total_avista"],
            "peso_total_kg": metricas["peso_total"],
            "custo_total": metricas["custo_total"],
            "lucro_bruto": metricas["lucro_bruto"],
            "margem_pct": metricas["margem_pct"],
            "criado_em": agora_br().isoformat(),
        }
        db.collection("cde_orcamentos").document(meta_num["doc_id"]).set(registro)
        return True
    except Exception:
        return False


def listar_orcamentos_firestore(limite=40):
    db, _ = obter_firestore_client()
    if db is None:
        return []
    try:
        docs = (
            db.collection("cde_orcamentos")
            .order_by("criado_em", direction=firestore.Query.DESCENDING)
            .limit(limite)
            .stream()
        )
        lista = []
        for d in docs:
            item = d.to_dict() or {}
            item["_id"] = d.id
            lista.append(item)
        return lista
    except Exception:
        return []


def excluir_orcamento_firestore(doc_id):
    db, _ = obter_firestore_client()
    if db is None:
        return False
    try:
        db.collection("cde_orcamentos").document(doc_id).delete()
        return True
    except Exception:
        return False


def sincronizar_catalogo_firestore(catalogo):
    db, _ = obter_firestore_client()
    if db is None:
        return False, "Firestore não conectado."
    try:
        batch = db.batch()
        col_ref = db.collection("cde_catalogo")
        count = 0
        for item in catalogo:
            doc_ref = col_ref.document(item["codigo"])
            dados = {k: v for k, v in item.items() if k != "busca"}
            dados["atualizado_em"] = agora_br().isoformat()
            batch.set(doc_ref, dados)
            count += 1
            if count % 400 == 0:
                batch.commit()
                batch = db.batch()
        batch.commit()
        return True, f"{count} produtos sincronizados no Firestore!"
    except Exception as exc:
        return False, f"Erro ao sincronizar: {exc}"


# ==============================================================================
# LEITURA DIRETA DA PLANILHA V6 (COM CÁLCULO EXATO DAS FÓRMULAS)
# ==============================================================================
@st.cache_data(show_spinner=False)
def carregar_catalogo_v6_cached(mtime_ns):
    if not os.path.exists(EXCEL_FILE):
        return [], {"desc_forn": 0.10, "frete_ton": 190.0, "markup": 0.35}

    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=False)
    ws = wb["Custos e Vendas (Geral)"]

    desc_forn = float(ws["D4"].value or 0.10)
    frete_ton = float(ws["G4"].value or 190.0)
    markup = float(ws["J4"].value or 0.35)
    params = {"desc_forn": desc_forn, "frete_ton": frete_ton, "markup": markup}

    catalogo = []
    for r in range(7, ws.max_row + 1):
        cat = ws.cell(r, 1).value
        if not cat:
            continue

        comp = ws.cell(r, 2).value
        bitola = ws.cell(r, 3).value
        unid = str(ws.cell(r, 4).value or "UN").strip()
        status = str(ws.cell(r, 5).value or "Disponível").strip()
        preco_tab = ws.cell(r, 6).value
        peso = ws.cell(r, 7).value
        custo_cell = ws.cell(r, 10).value
        venda_cell = ws.cell(r, 11).value

        peso_f = float(peso) if isinstance(peso, (int, float)) else 0.0

        if isinstance(preco_tab, (int, float)):
            mat = float(preco_tab) * (1.0 - desc_forn)
            frt = (peso_f / 1000.0) * frete_ton
            custo_final = round(mat + frt, 2)
        elif isinstance(custo_cell, (int, float)):
            custo_final = round(float(custo_cell), 2)
        else:
            custo_final = 0.0

        if isinstance(venda_cell, (int, float)):
            preco_venda = round(float(venda_cell), 2)
        elif isinstance(venda_cell, str) and venda_cell.startswith("="):
            preco_venda = round(custo_final * (1.0 + markup), 2)
        else:
            preco_venda = 0.0

        cat_s = str(cat).strip()
        bit_s = str(bitola or "").strip()
        if cat_s == "Postes":
            comp_s = f"{float(comp):.2f}".replace(".", ",") + " m" if isinstance(comp, (int, float)) else str(comp or "")
            desc = f"Mourão / Poste Tratado {comp_s} ({bit_s})"
        elif cat_s == "Peças":
            comp_s = f"{float(comp):.2f}".replace(".", ",") + " m" if isinstance(comp, (int, float)) else str(comp or "")
            desc = f"Peça Roliça Tratada {comp_s} ({bit_s})"
        elif cat_s == "Linha B":
            comp_s = f"{float(comp):.2f}".replace(".", ",") + " m" if isinstance(comp, (int, float)) else str(comp or "")
            desc = f"Eucalipto Linha B {comp_s} ({bit_s})"
        else:
            if isinstance(comp, (int, float)) and str(comp) not in bit_s and f"{comp:.2f}".replace(".", ",") not in bit_s:
                comp_s = f"{float(comp):.2f}".replace(".", ",") + " m"
                desc = f"{bit_s} ({comp_s})" if bit_s else f"{cat_s} {comp_s}"
            else:
                desc = bit_s or cat_s

        codigo = f"V6-{r:03d}"
        busca_str = normalizar(f"{cat_s} {desc} {comp or ''} {bit_s} {unid} {status}")
        catalogo.append({
            "codigo": codigo,
            "categoria": cat_s,
            "descricao": desc,
            "unidade": unid,
            "status": status,
            "peso": peso_f,
            "custo": custo_final,
            "preco": preco_venda,
            "busca": busca_str,
        })

    return catalogo, params


def carregar_catalogo():
    mtime = os.stat(EXCEL_FILE).st_mtime_ns if os.path.exists(EXCEL_FILE) else 0
    return carregar_catalogo_v6_cached(mtime)


# ==============================================================================
# IA GEMINI (TEXTO, ÁUDIO DO CELULAR, PRINT DO WHATSAPP)
# ==============================================================================
@st.cache_resource(show_spinner=False)
def _obter_cliente_genai(api_key):
    return genai.Client(api_key=api_key.strip())


@st.cache_data(ttl=3600, show_spinner=False)
def _descobrir_modelos_disponiveis(api_key):
    client = _obter_cliente_genai(api_key)
    extras = []
    try:
        for m in client.models.list():
            nome = getattr(m, "name", "")
            if nome.startswith("models/"):
                nome = nome.split("/", 1)[1]
            if (
                "gemini" in nome
                and "embedding" not in nome
                and "imagen" not in nome
                and "veo" not in nome
                and "tts" not in nome
                and "1.5" not in nome
                and nome not in extras
            ):
                extras.append(nome)
    except Exception:
        pass
    return extras


def _modelos_rapidos():
    return [
        "gemini-2.5-flash",
        "gemini-2.5-flash-lite",
        "gemini-3.5-flash-lite",
        "gemini-3.8-flash",
    ]


def interpretar_pedido_ia(
    api_key,
    catalogo,
    texto="",
    audio_bytes=None,
    audio_mime=None,
    img_bytes=None,
    img_mime=None,
):
    client = _obter_cliente_genai(api_key)
    cat_enxuto = "\n".join([
        f"{c['codigo']}|{c['descricao']}|{c['unidade']}|{c['preco']:.2f}|{c['peso']}|{c['custo']:.2f}"
        for c in catalogo
    ])
    prompt = (
        "Extraia os itens do pedido (texto, audio ou imagem) para a Casa do Eucalipto "
        "e mapeie para o catalogo (COD|DESC|UNID|PRECO|PESO|CUSTO).\n"
        "Regras: comprimento rolico fracionado -> peca superior disponivel; "
        "ripas/reguas em metros -> pecas inteiras padrao arredondando para cima; "
        "item fora do catalogo -> codigo CUSTOM.\n"
        'Retorne APENAS JSON: {"loja":"Jaboticatubas","cliente":"Cliente Balcao / WhatsApp",'
        '"itens":[{"codigo":"","descricao":"","unidade":"UN","qtd":1,"preco":0.0,"peso":0.0,"custo":0.0}]}\n'
        f"CATALOGO:\n{cat_enxuto}"
    )

    contents = [prompt]
    if texto and texto.strip():
        contents.append(f"Texto: {texto.strip()}")
    if audio_bytes:
        contents.append(types.Part.from_bytes(data=audio_bytes, mime_type=audio_mime or "audio/wav"))
    if img_bytes:
        contents.append(types.Part.from_bytes(data=img_bytes, mime_type=img_mime or "image/png"))

    candidatos = list(_modelos_rapidos())
    primeiro_erro = None
    falhas = []
    testados = set()

    def _tentar_lista(lista_modelos):
        nonlocal primeiro_erro
        for modelo in lista_modelos:
            if modelo in testados:
                continue
            testados.add(modelo)
            try:
                resp = client.models.generate_content(
                    model=modelo,
                    contents=contents,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        temperature=0.1,
                    ),
                )
                return json.loads(resp.text)
            except Exception as exc:
                if primeiro_erro is None:
                    primeiro_erro = exc
                falhas.append(f"{modelo}: {exc}")
                msg = str(exc)
                if any(code in msg for code in ["503", "404", "429", "UNAVAILABLE", "NOT_FOUND"]):
                    continue
                raise
        return None

    resultado = _tentar_lista(candidatos)
    if resultado is not None:
        return resultado

    extras = _descobrir_modelos_disponiveis(api_key)
    resultado = _tentar_lista(extras[:4])
    if resultado is not None:
        return resultado

    raise RuntimeError("Falha em todos os modelos testados:\n" + "\n".join(falhas)) from primeiro_erro


# ==============================================================================
# GERADOR DE PDF (PADRÃO VISUAL CASA DO EUCALIPTO)
# ==============================================================================
def _texto_frete_condicao(config):
    frete_val = float(config.get("frete_valor") or 0.0)
    frete_cond = str(config.get("frete_cond") or "").strip()
    if frete_val > 0:
        valor_fmt = format_brl(frete_val)
        if not frete_cond or frete_cond.lower() == "a combinar":
            return f"{valor_fmt} (incluso no total)"
        if valor_fmt not in frete_cond:
            return f"{frete_cond} ({valor_fmt})"
        return frete_cond
    return frete_cond or "A combinar"


def gerar_pdf_orcamento(config, itens, meta_num=None):
    loja = LOJAS.get(config["loja"], LOJAS["Jaboticatubas"])
    out_dir = os.path.join(BASE_DIR, "Orcamentos_Gerados")
    os.makedirs(out_dir, exist_ok=True)

    if meta_num is None:
        meta_num = gerar_numero_orcamento(config["loja"], out_dir)

    hoje = meta_num["data_br"]
    num_orc = meta_num["num_exibicao"]
    nome_pdf = meta_num["nome_arquivo"]

    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_margins(14, 14, 14)
    pdf.add_page()

    if os.path.exists(LOGO_FILE):
        pdf.image(LOGO_FILE, x=14, y=12, h=20)
    else:
        pdf.set_xy(14, 14)
        pdf.set_font("Helvetica", "B", 16)
        pdf.set_text_color(93, 142, 56)
        pdf.cell(60, 6, "casa do", ln=1)
        pdf.set_xy(14, 20)
        pdf.set_font("Helvetica", "B", 18)
        pdf.set_text_color(117, 87, 57)
        pdf.cell(60, 7, "eucalipto", ln=1)

    pdf.set_xy(98, 14)
    pdf.set_font("Helvetica", "B", 10.5)
    pdf.set_text_color(93, 142, 56)
    pdf.cell(98, 5, limpar_texto(loja["titulo"]), align="R", ln=1)
    pdf.set_x(98)
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(74, 66, 59)
    pdf.cell(98, 4.2, limpar_texto(loja["endereco"]), align="R", ln=1)
    pdf.set_x(98)
    pdf.cell(98, 4.2, limpar_texto(loja["horario"]), align="R", ln=1)
    pdf.set_x(98)
    linha_contato = f"WhatsApp / Tel: {loja['telefone']} | www.casadoeucaliptomg.com.br"
    pdf.cell(98, 4.2, limpar_texto(linha_contato), align="R", ln=1)

    pdf.set_draw_color(93, 142, 56)
    pdf.set_line_width(0.9)
    pdf.line(14, 34, 196, 34)

    pdf.set_xy(14, 37)
    pdf.set_fill_color(117, 87, 57)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(104, 9, limpar_texto(f"  ORCAMENTO #{num_orc}"), fill=True)
    pdf.set_font("Helvetica", "", 8.5)
    txt_topo = f"Data: {hoje} | {config['cliente']}  "
    pdf.cell(78, 9, limpar_texto(txt_topo), align="R", fill=True, ln=1)

    pdf.set_xy(14, 50)
    pdf.set_fill_color(70, 109, 41)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9)
    w_cols = [88, 16, 18, 30, 30]
    headers = ["Descricao do Material / Servico", "Unid.", "Qtd", "Unitario", "Subtotal"]
    aligns = ["L", "C", "C", "R", "R"]
    for w, h, al in zip(w_cols, headers, aligns):
        pdf.cell(w, 7.5, limpar_texto(h), align=al, fill=True)
    pdf.ln()

    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(44, 36, 29)
    pdf.set_draw_color(226, 221, 213)
    pdf.set_line_width(0.2)

    subtotal_mat = 0.0
    peso_total = 0.0
    for idx, it in enumerate(itens):
        qtd = float(it.get("qtd") or 0.0)
        preco = float(it.get("preco") or 0.0)
        peso = float(it.get("peso") or 0.0)
        if qtd <= 0:
            continue
        sub = round(qtd * preco, 2)
        subtotal_mat += sub
        peso_total += qtd * peso
        qtd_fmt = f"{int(qtd)}" if qtd == int(qtd) else f"{qtd:.2f}".replace(".", ",")

        pdf.set_fill_color(250, 249, 246) if idx % 2 == 1 else pdf.set_fill_color(255, 255, 255)
        pdf.cell(w_cols[0], 7, limpar_texto(it.get("descricao", "")), border="B", align="L", fill=True)
        pdf.cell(w_cols[1], 7, limpar_texto(it.get("unidade", "UN")), border="B", align="C", fill=True)
        pdf.cell(w_cols[2], 7, qtd_fmt, border="B", align="C", fill=True)
        pdf.cell(w_cols[3], 7, format_brl(preco), border="B", align="R", fill=True)
        pdf.set_font("Helvetica", "B", 9)
        pdf.cell(w_cols[4], 7, format_brl(sub), border="B", align="R", fill=True, ln=1)
        pdf.set_font("Helvetica", "", 9)

    frete_val = float(config.get("frete_valor") or 0.0)
    total_geral = round(subtotal_mat + frete_val, 2)
    parcela_5x = round(total_geral / 5, 2)
    total_avista = round(total_geral * 0.93, 2)
    frete_resumo = _texto_frete_condicao(config)

    y_box = pdf.get_y() + 6
    if y_box > 220:
        pdf.add_page()
        y_box = 20

    pdf.set_xy(14, y_box)
    pdf.set_fill_color(250, 249, 246)
    pdf.set_draw_color(117, 87, 57)
    pdf.set_line_width(0.6)
    pdf.rect(14, y_box, 94, 42, style="DF")
    pdf.set_xy(17, y_box + 2.5)
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_text_color(117, 87, 57)
    pdf.cell(88, 5, "CONDICOES COMERCIAIS", ln=1)

    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(44, 36, 29)
    notas = [
        f"- Prazo de Entrega: {config['prazo']}",
        f"- Frete: {frete_resumo}",
        f"- Pagamento: {config['parcelamento']} (5x de {format_brl(parcela_5x)})",
        f"- Validade da Proposta: {config['validade']}",
        f"- Peso Estimado da Carga: ~{peso_total:,.0f} kg ({peso_total/1000:.2f} t)",
    ]
    for n in notas:
        pdf.set_x(17)
        pdf.cell(88, 5.2, limpar_texto(n), ln=1)

    h_tot = 42 if config["exibir_avista"] else 30
    pdf.set_xy(112, y_box)
    pdf.set_fill_color(235, 243, 228)
    pdf.set_draw_color(93, 142, 56)
    pdf.set_line_width(0.5)
    pdf.rect(112, y_box, 84, h_tot, style="DF")

    pdf.set_xy(115, y_box + 3)
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(42, 5, "Subtotal Materiais:")
    pdf.cell(36, 5, format_brl(subtotal_mat), align="R", ln=1)

    if frete_val > 0:
        pdf.set_x(115)
        pdf.cell(42, 5, "Frete / Entrega:")
        pdf.cell(36, 5, format_brl(frete_val), align="R", ln=1)

    pdf.set_x(115)
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(70, 109, 41)
    pdf.cell(42, 7, "TOTAL GERAL:")
    pdf.cell(36, 7, format_brl(total_geral), align="R", ln=1)

    pdf.set_x(115)
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(74, 66, 59)
    pdf.cell(78, 4.5, f"Em ate 5x de {format_brl(parcela_5x)} sem juros", ln=1)

    if config["exibir_avista"]:
        pdf.set_xy(115, pdf.get_y() + 2)
        pdf.set_fill_color(93, 142, 56)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 9.5)
        pdf.cell(44, 7.5, " A VISTA (7% DESC.):", fill=True)
        pdf.cell(34, 7.5, f"{format_brl(total_avista)} ", align="R", fill=True, ln=1)

    y_foot = y_box + max(42, h_tot) + 8
    pdf.set_draw_color(222, 216, 206)
    pdf.line(14, y_foot, 196, y_foot)
    pdf.set_xy(14, y_foot + 3)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.set_text_color(92, 84, 77)
    pdf.cell(120, 4.5, limpar_texto("Casa do Eucalipto - Madeira Tratada em Autoclave"), ln=1)
    pdf.set_x(14)
    pdf.set_font("Helvetica", "", 8)
    pdf.cell(120, 4.5, limpar_texto(f"{loja['endereco']} | {loja['telefone']}"), ln=0)

    pdf.set_xy(142, y_foot + 3)
    pdf.set_fill_color(93, 142, 56)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.cell(54, 8, "Falar no WhatsApp da Loja", align="C", fill=True, link=loja["wpp_link"])

    pdf_filename = os.path.join(out_dir, nome_pdf)
    pdf.output(pdf_filename)
    return pdf_filename, meta_num


def montar_resumo_whatsapp(config, itens, meta_num, metricas):
    loja = LOJAS.get(config["loja"], LOJAS["Jaboticatubas"])
    linhas = [
        f"*ORÇAMENTO CASA DO EUCALIPTO* #{meta_num['num_exibicao']}",
        f"Unidade: {loja['titulo']}",
        f"Cliente: {config['cliente']}",
        "",
        "*Itens:*",
    ]
    for it in itens:
        qtd = float(it.get("qtd") or 0)
        if qtd <= 0:
            continue
        qtd_fmt = f"{int(qtd)}" if qtd == int(qtd) else f"{qtd:.2f}".replace(".", ",")
        sub = round(qtd * float(it.get("preco") or 0), 2)
        linhas.append(f"• {qtd_fmt} {it.get('unidade', 'UN')} - {it.get('descricao')} ({format_brl(sub)})")

    linhas.append("")
    if metricas["frete_val"] > 0:
        linhas.append(f"Frete: {format_brl(metricas['frete_val'])}")
    linhas.append(f"*Total (até 5x sem juros): {format_brl(metricas['total_venda'])}*")
    if config.get("exibir_avista"):
        linhas.append(f"*À Vista (7% desc.): {format_brl(metricas['total_avista'])}*")
    linhas.append(f"Peso estimado: ~{metricas['peso_total']:,.0f} kg")
    return "\n".join(linhas)


# ==============================================================================
# TELA DE BLOQUEIO POR SENHA (PROTEÇÃO PARA ACESSO ONLINE NO CELULAR)
# ==============================================================================
cfg_local = carregar_config_local()
senha_configurada = str(obter_secret("APP_PASSWORD", cfg_local.get("app_password", ""))).strip()

if "autenticado" not in st.session_state:
    st.session_state.autenticado = False

if senha_configurada and not st.session_state.autenticado:
    col_l1, col_l2, col_l3 = st.columns([1, 1.4, 1])
    with col_l2:
        if os.path.exists(LOGO_FILE):
            st.image(LOGO_FILE, width=180)
        st.markdown("### 🔒 Acesso Restrito — Casa do Eucalipto")
        st.caption("Digite a senha de acesso para abrir os preços, custos e orçamentos.")
        senha_digitada = st.text_input("Senha / PIN de Acesso", type="password")
        if st.button("Entrar no Sistema", type="primary", use_container_width=True):
            if senha_digitada.strip() == senha_configurada:
                st.session_state.autenticado = True
                st.rerun()
            else:
                st.error("Senha incorreta.")
    st.stop()


# ==============================================================================
# INICIALIZAÇÃO DE ESTADOS
# ==============================================================================
if "config_atual" not in st.session_state or "itens_rascunho" not in st.session_state:
    cfg_init, itens_init = carregar_rascunho()
    st.session_state.config_atual = cfg_init
    st.session_state.itens_rascunho = itens_init
if "interpretacao_pronta" not in st.session_state:
    st.session_state.interpretacao_pronta = False
if "dados_interpretados" not in st.session_state:
    st.session_state.dados_interpretados = None
if "ultimo_pdf_bytes" not in st.session_state:
    st.session_state.ultimo_pdf_bytes = None
if "ultimo_pdf_nome" not in st.session_state:
    st.session_state.ultimo_pdf_nome = ""
if "ultimo_wpp_texto" not in st.session_state:
    st.session_state.ultimo_wpp_texto = ""

catalogo, params_v6 = carregar_catalogo()
db_client, db_status = obter_firestore_client()

# ==============================================================================
# BARRA LATERAL (STATUS FIRESTORE, CONFIGURAÇÕES E SINCRONIZAÇÃO)
# ==============================================================================
with st.sidebar:
    if os.path.exists(LOGO_FILE):
        st.image(LOGO_FILE, width=170)

    st.markdown("### ☁️ Nuvem (Firestore)")
    if db_client is not None:
        st.success(f"🟢 {db_status}")
    else:
        st.warning(f"🟡 {db_status}")
        st.caption("Configure `[firebase]` nos Secrets do Streamlit Cloud para sincronizar no celular.")

    if db_client is not None and st.button("☁️ Enviar Tabela v6 para Firestore", use_container_width=True):
        with st.spinner("Sincronizando catálogo..."):
            ok, msg = sincronizar_catalogo_firestore(catalogo)
        if ok:
            st.success(msg)
        else:
            st.error(msg)

    st.markdown("---")
    st.markdown("### 🤖 Chave API Gemini")
    api_key_secret = str(obter_secret("GEMINI_API_KEY", "")).strip()
    api_key_input = st.text_input(
        "Chave API Gemini",
        value=api_key_secret or cfg_local.get("api_key", ""),
        type="password",
        help="Se configurada nos Secrets do Streamlit Cloud, já carrega sozinha.",
    )
    if api_key_input.strip() and api_key_input.strip() != cfg_local.get("api_key", ""):
        salvar_config_local(api_key_input)

    st.markdown("---")
    st.markdown("### 📊 Tabela Base v6")
    st.caption(
        f"**{len(catalogo)} produtos** carregados\n\n"
        f"Desc. Forn.: {params_v6['desc_forn']*100:.0f}% | "
        f"Frete: R$ {params_v6['frete_ton']:.0f}/t | "
        f"Markup: {params_v6['markup']*100:.0f}%"
    )
    if os.name == "nt" and st.button("📂 Abrir Tabela v6 no Excel", use_container_width=True):
        if os.path.exists(EXCEL_FILE):
            os.startfile(EXCEL_FILE)
    if st.button("🔄 Recarregar Preços da v6", use_container_width=True):
        carregar_catalogo_v6_cached.clear()
        st.success("Tabela recarregada!")
        st.rerun()

    if senha_configurada:
        st.markdown("---")
        if st.button("🔒 Bloquear / Sair", use_container_width=True):
            st.session_state.autenticado = False
            st.rerun()


# ==============================================================================
# CABEÇALHO PRINCIPAL
# ==============================================================================
col_h1, col_h2 = st.columns([1.2, 5.2], vertical_alignment="center")
with col_h1:
    if os.path.exists(LOGO_FILE):
        st.markdown('<div class="logo-card">', unsafe_allow_html=True)
        st.image(LOGO_FILE, use_container_width=True)
        st.markdown('</div>', unsafe_allow_html=True)
with col_h2:
    status_pill = "☁️ Firestore Ativo" if db_client is not None else "💾 Modo Local"
    st.markdown(
        f"""
        <div class="cde-header-box">
            <h2>🌲 Casa do Eucalipto — Orçamentos ({status_pill})</h2>
            <p>Tabela v6 • Celular & Computador • Histórico na Nuvem • PDF e WhatsApp</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

aba_manual, aba_ia, aba_hist = st.tabs([
    "🛒 Orçamento & PDF",
    "🤖 Pedido por IA (Áudio/Foto)",
    "☁️ Histórico (Firestore)",
])

# ==============================================================================
# ABA 1: MONTAGEM RÁPIDA NO CELULAR / DESKTOP
# ==============================================================================
with aba_manual:
    cfg = st.session_state.config_atual

    with st.expander("📋 Cliente, Loja e Condições Comerciais", expanded=True):
        c1, c2 = st.columns(2)
        idx_loja = 0 if cfg["loja"] == "Jaboticatubas" else 1
        loja_sel = c1.selectbox("Unidade", ["Jaboticatubas", "Ibirite"], index=idx_loja)
        cliente_sel = c2.text_input("Nome do Cliente", value=cfg["cliente"])

        c3, c4 = st.columns(2)
        prazo_sel = c3.text_input("Prazo de Entrega", value=cfg["prazo"])
        frete_cond_sel = c4.text_input("Condição Frete", value=cfg["frete_cond"])

        c5, c6 = st.columns(2)
        frete_val_sel = c5.number_input("Frete Fixo (R$)", min_value=0.0, value=float(cfg["frete_valor"]), step=10.0)
        parc_sel = c6.text_input("Parcelamento", value=cfg["parcelamento"])

        c7, c8 = st.columns(2)
        val_sel = c7.text_input("Validade", value=cfg["validade"])
        avista_sel = c8.checkbox("Exibir 7% à Vista no PDF", value=bool(cfg["exibir_avista"]))

        frete_cond_final = (
            format_brl(frete_val_sel)
            if (frete_val_sel > 0 and frete_cond_sel.strip().lower() == "a combinar")
            else frete_cond_sel
        )

        nova_config = {
            "loja": loja_sel,
            "cliente": cliente_sel,
            "prazo": prazo_sel,
            "frete_cond": frete_cond_final,
            "frete_valor": frete_val_sel,
            "parcelamento": parc_sel,
            "exibir_avista": avista_sel,
            "validade": val_sel,
        }
        st.session_state.config_atual = nova_config

    # --- BUSCA RÁPIDA + CARRINHO (OPÇÃO A) ---
    st.markdown("#### 🔍 Adicionar Produto da Tabela v6")
    categorias = ["Todas"] + sorted(list({c["categoria"] for c in catalogo}))

    f1, f2 = st.columns([1.8, 3.2])
    cat_filtro = f1.selectbox("Categoria", categorias)
    termo_busca = f2.text_input(
        "Buscar produto (ex.: 2,20 8 | arame | telha | ripa)",
        placeholder="Digite medida, bitola ou nome...",
    )

    termos = normalizar(termo_busca).split()
    filtrados = [
        item
        for item in catalogo
        if (cat_filtro == "Todas" or item["categoria"] == cat_filtro)
        and all(t in item["busca"] for t in termos)
    ]

    if filtrados:
        opcoes_map = {}
        for it in filtrados:
            tag_status = " ⚠️ Sob consulta" if "consulta" in it["status"].lower() else ""
            label = f"{it['descricao']} ({it['unidade']}) — {format_brl(it['preco'])} | {it['peso']:.1f} kg{tag_status}"
            opcoes_map[label] = it

        a1, a2, a3 = st.columns([4.5, 1.3, 1.5])
        escolhido_lbl = a1.selectbox(
            f"Produtos encontrados ({len(filtrados)}):",
            list(opcoes_map.keys()),
        )
        qtd_add = a2.number_input("Qtd", min_value=0.5, value=1.0, step=1.0)
        a3.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        if a3.button("➕ Adicionar", type="primary", use_container_width=True):
            base = opcoes_map[escolhido_lbl]
            st.session_state.itens_rascunho.append({
                "codigo": base["codigo"],
                "descricao": base["descricao"],
                "unidade": base["unidade"],
                "qtd": float(qtd_add),
                "preco": float(base["preco"]),
                "peso": float(base["peso"]),
                "custo": float(base["custo"]),
            })
            salvar_rascunho(nova_config, st.session_state.itens_rascunho)
            st.rerun()
    else:
        st.info("Nenhum produto encontrado. Tente outro termo ou categoria.")

    with st.expander("➕ Adicionar item avulso (Furação / Serviço / Fora da tabela)"):
        av1, av2 = st.columns([3, 1])
        av_desc = av1.text_input("Descrição do item avulso", placeholder="Ex.: Furação em Mourão (por furo)")
        av_unid = av2.text_input("Unid.", value="UN")
        av3, av4, av5 = st.columns([1.2, 1.4, 1.4])
        av_qtd = av3.number_input("Qtd.", min_value=0.5, value=1.0, step=1.0, key="av_qtd")
        av_preco = av4.number_input("Preço Unit. (R$)", min_value=0.0, value=1.0, step=1.0, key="av_preco")
        av5.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        if av5.button("Incluir avulso", use_container_width=True) and av_desc.strip():
            st.session_state.itens_rascunho.append({
                "codigo": "CUSTOM",
                "descricao": av_desc.strip(),
                "unidade": av_unid.strip() or "UN",
                "qtd": float(av_qtd),
                "preco": float(av_preco),
                "peso": 0.0,
                "custo": 0.0,
            })
            salvar_rascunho(nova_config, st.session_state.itens_rascunho)
            st.rerun()

    # --- CARRINHO / ITENS DO ORÇAMENTO ---
    col_tit, col_limp = st.columns([4.5, 1.5])
    col_tit.markdown("#### 🧾 Itens do Orçamento")
    if col_limp.button("🗑️ Limpar Tudo", use_container_width=True):
        st.session_state.itens_rascunho = []
        st.session_state.ultimo_pdf_bytes = None
        salvar_rascunho(nova_config, [])
        st.rerun()

    edited_itens = st.data_editor(
        st.session_state.itens_rascunho,
        num_rows="dynamic",
        use_container_width=True,
        key="editor_itens_v3",
        column_config={
            "codigo": st.column_config.TextColumn("Cód.", width="small"),
            "descricao": st.column_config.TextColumn("Descrição", width="large"),
            "unidade": st.column_config.TextColumn("Unid.", width="small"),
            "qtd": st.column_config.NumberColumn("Qtd", min_value=0.0, step=1.0),
            "preco": st.column_config.NumberColumn("Venda (R$)", min_value=0.0, format="R$ %.2f"),
            "peso": st.column_config.NumberColumn("Peso (kg)", min_value=0.0, format="%.2f"),
            "custo": st.column_config.NumberColumn("Custo (Int.)", min_value=0.0, format="R$ %.2f"),
        },
    )
    st.session_state.itens_rascunho = edited_itens

    # --- PAINEL INTERNO (SÓ PARA VOCÊ - NÃO VAI NO PDF) ---
    subtotal_mat = round(sum(float(i.get("qtd") or 0) * float(i.get("preco") or 0) for i in edited_itens), 2)
    total_venda = round(subtotal_mat + frete_val_sel, 2)
    total_avista = round(total_venda * 0.93, 2)
    peso_total = round(sum(float(i.get("qtd") or 0) * float(i.get("peso") or 0) for i in edited_itens), 2)
    custo_total = round(sum(float(i.get("qtd") or 0) * float(i.get("custo") or 0) for i in edited_itens), 2)
    lucro_bruto = round(subtotal_mat - custo_total, 2)
    margem_pct = round((lucro_bruto / subtotal_mat * 100.0), 1) if subtotal_mat > 0 else 0.0
    itens_sem_custo = sum(1 for i in edited_itens if float(i.get("qtd") or 0) > 0 and float(i.get("custo") or 0) <= 0)

    metricas_atuais = {
        "subtotal_mat": subtotal_mat,
        "frete_val": frete_val_sel,
        "total_venda": total_venda,
        "total_avista": total_avista,
        "peso_total": peso_total,
        "custo_total": custo_total,
        "lucro_bruto": lucro_bruto,
        "margem_pct": margem_pct,
    }

    st.markdown("#### 🔒 Painel Interno (não sai no PDF do cliente)")
    k1, k2 = st.columns(2)
    k1.markdown(
        f"""
        <div class="kpi-card highlight">
            <div class="kpi-label">Total da Venda</div>
            <div class="kpi-value">{format_brl(total_venda)}</div>
            <div class="kpi-sub">À vista (7%): <b>{format_brl(total_avista)}</b></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k2.markdown(
        f"""
        <div class="kpi-card brown">
            <div class="kpi-label">Peso Total da Carga</div>
            <div class="kpi-value">{peso_total:,.0f} kg</div>
            <div class="kpi-sub">{peso_total/1000:.2f} toneladas estimadas</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k3, k4 = st.columns(2)
    k3.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-label">Custo Estimado (Materiais)</div>
            <div class="kpi-value">{format_brl(custo_total)}</div>
            <div class="kpi-sub">{'⚠️ ' + str(itens_sem_custo) + ' item(ns) sem custo na v6' if itens_sem_custo else 'Todos os itens com custo v6'}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    k4.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-label">Lucro Bruto & Margem</div>
            <div class="kpi-value">{format_brl(lucro_bruto)}</div>
            <div class="kpi-sub">Margem sobre materiais: <b>{margem_pct:.1f}%</b></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)
    b1, b2 = st.columns([1.2, 2.3])
    if b1.button("☁️ Salvar Rascunho na Nuvem", use_container_width=True):
        salvar_rascunho(nova_config, edited_itens)
        st.success("Rascunho sincronizado!")

    if b2.button("📄 GERAR PDF E SALVAR NO FIRESTORE", type="primary", use_container_width=True):
        itens_validos = [i for i in edited_itens if float(i.get("qtd") or 0) > 0]
        if not itens_validos:
            st.warning("Adicione pelo menos 1 item antes de gerar o PDF.")
        else:
            salvar_rascunho(nova_config, itens_validos)
            pdf_path, meta_num = gerar_pdf_orcamento(nova_config, itens_validos)
            salvou_nuvem = salvar_orcamento_firestore(meta_num, nova_config, itens_validos, metricas_atuais)
            with open(pdf_path, "rb") as f:
                st.session_state.ultimo_pdf_bytes = f.read()
            st.session_state.ultimo_pdf_nome = meta_num["nome_arquivo"]
            st.session_state.ultimo_wpp_texto = montar_resumo_whatsapp(
                nova_config, itens_validos, meta_num, metricas_atuais
            )
            msg_ok = f"Orçamento #{meta_num['num_exibicao']} gerado!"
            if salvou_nuvem:
                msg_ok += " Salvo no Firestore."
            st.success(msg_ok)
            if os.name == "nt":
                try:
                    os.startfile(pdf_path)
                except Exception:
                    pass

    if st.session_state.ultimo_pdf_bytes:
        st.markdown("---")
        d1, d2 = st.columns(2)
        with d1:
            st.download_button(
                "⬇️ Baixar PDF no Celular / PC",
                data=st.session_state.ultimo_pdf_bytes,
                file_name=st.session_state.ultimo_pdf_nome,
                mime="application/pdf",
                use_container_width=True,
            )
        with d2:
            wpp_url = f"https://api.whatsapp.com/send?text={quote(st.session_state.ultimo_wpp_texto)}"
            st.link_button(
                "📲 Enviar Resumo no WhatsApp",
                url=wpp_url,
                use_container_width=True,
            )
        with st.expander("📋 Ver texto formatado para copiar e colar no WhatsApp"):
            st.code(st.session_state.ultimo_wpp_texto, language="markdown")


# ==============================================================================
# ABA 2: INTERPRETAÇÃO POR IA (TEXTO, ÁUDIO DO CELULAR, PRINT DO WHATSAPP)
# ==============================================================================
with aba_ia:
    st.markdown("#### 🤖 Envie o pedido do cliente (Texto, Áudio ou Print)")
    texto_pedido = st.text_area(
        "✍️ Cole a mensagem do WhatsApp:",
        placeholder="Ex.: 15 mourões de 2,20 de 8 a 10 e 2 rolos de arame farpado de 500m",
        height=115,
    )
    col_m1, col_m2 = st.columns(2)
    with col_m1:
        audio_gravado = st.audio_input("🎙️ Gravar áudio pelo microfone do celular:")
    with col_m2:
        print_pedido = st.file_uploader(
            "📸 Enviar print ou foto da lista:",
            type=["png", "jpg", "jpeg", "webp"],
        )
        if print_pedido:
            st.image(print_pedido, width=240)

    status_box = st.empty()
    if st.button("🤖 Interpretar Pedido com IA", type="primary", use_container_width=True):
        chave_ativa = (api_key_input or api_key_secret or cfg_local.get("api_key", "")).strip()
        tem_texto = bool(texto_pedido and texto_pedido.strip())
        if not chave_ativa:
            status_box.error("Configure GEMINI_API_KEY nos Secrets ou na barra lateral esquerda.")
        elif not tem_texto and not audio_gravado and not print_pedido:
            status_box.warning("Digite um texto, grave um áudio ou envie um print antes de interpretar.")
        else:
            with st.spinner("Lendo pedido e cruzando com a tabela v6..."):
                res = interpretar_pedido_ia(
                    api_key=chave_ativa,
                    catalogo=catalogo,
                    texto=texto_pedido,
                    audio_bytes=audio_gravado.getvalue() if audio_gravado else None,
                    audio_mime=audio_gravado.type if audio_gravado else None,
                    img_bytes=print_pedido.getvalue() if print_pedido else None,
                    img_mime=print_pedido.type if print_pedido else None,
                )
            st.session_state.dados_interpretados = res
            st.session_state.interpretacao_pronta = True

    if st.session_state.interpretacao_pronta and st.session_state.dados_interpretados:
        res = st.session_state.dados_interpretados
        itens_res = res.get("itens", [])
        st.success(f"✅ {len(itens_res)} item(ns) identificado(s)!")
        for it in itens_res:
            st.write(
                f"• **{it.get('descricao')}** — Qtd: {it.get('qtd')} {it.get('unidade')} | "
                f"Unit.: {format_brl(float(it.get('preco', 0)))}"
            )
        if st.button("➡️ Jogar no Carrinho (Aba Orçamento & PDF)", type="primary", use_container_width=True):
            st.session_state.config_atual["loja"] = res.get("loja", st.session_state.config_atual["loja"])
            st.session_state.config_atual["cliente"] = res.get("cliente", st.session_state.config_atual["cliente"])
            st.session_state.itens_rascunho = itens_res
            salvar_rascunho(st.session_state.config_atual, itens_res)
            st.success("Pronto! Toque na aba '🛒 Orçamento & PDF' acima para revisar e gerar.")


# ==============================================================================
# ABA 3: HISTÓRICO NA NUVEM (CLOUD FIRESTORE)
# ==============================================================================
with aba_hist:
    st.markdown("#### ☁️ Histórico de Orçamentos Salvos no Firestore")
    if db_client is None:
        st.warning(
            "Firestore ainda não está conectado. Assim que você colar as credenciais `[firebase]` "
            "nos Secrets do Streamlit Cloud, todos os orçamentos gerados aparecerão aqui automaticamente."
        )
    else:
        fh1, fh2 = st.columns([3, 1.2])
        filtro_cli = fh1.text_input("Filtrar histórico por cliente, loja ou número:", placeholder="Ex.: Jaboticatubas, João, 02/12/2026...")
        fh2.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        if fh2.button("🔄 Atualizar Lista", use_container_width=True):
            st.rerun()

        historico = listar_orcamentos_firestore(limite=50)
        termo_h = normalizar(filtro_cli)
        if termo_h:
            historico = [
                h
                for h in historico
                if termo_h in normalizar(f"{h.get('numero_orcamento','')} {h.get('cliente','')} {h.get('loja','')}")
            ]

        if not historico:
            st.info("Nenhum orçamento encontrado no histórico do Firestore.")
        else:
            for idx_h, orc in enumerate(historico):
                num_lbl = orc.get("numero_orcamento", "Sem número")
                cli_lbl = orc.get("cliente", "Cliente")
                loja_lbl = orc.get("loja", "")
                tot_lbl = format_brl(orc.get("total_venda", 0))
                peso_lbl = f"{float(orc.get('peso_total_kg') or 0):,.0f} kg"

                with st.expander(f"📄 #{num_lbl} • {cli_lbl} ({loja_lbl}) — {tot_lbl} | {peso_lbl}"):
                    itens_orc = orc.get("itens", [])
                    for it in itens_orc:
                        st.write(
                            f"• {it.get('qtd')} {it.get('unidade')} — {it.get('descricao')} "
                            f"({format_brl(it.get('preco', 0))} un.)"
                        )
                    st.caption(
                        f"Lucro Bruto: {format_brl(orc.get('lucro_bruto', 0))} "
                        f"({float(orc.get('margem_pct') or 0):.1f}%)"
                    )
                    hb1, hb2, hb3 = st.columns(3)
                    if hb1.button("🛒 Abrir no Carrinho", key=f"load_{idx_h}_{orc['_id']}", use_container_width=True):
                        cfg_rec = config_padrao()
                        cfg_rec.update(orc.get("config", {}))
                        st.session_state.config_atual = cfg_rec
                        st.session_state.itens_rascunho = itens_orc
                        salvar_rascunho(cfg_rec, itens_orc)
                        st.success("Carregado no carrinho! Vá para a aba '🛒 Orçamento & PDF'.")

                    # Gera PDF sob demanda direto do registro do Firestore
                    cfg_pdf = config_padrao()
                    cfg_pdf.update(orc.get("config", {}))
                    meta_reemitir = {
                        "data_br": orc.get("data_br", ""),
                        "hora_br": orc.get("hora_br", ""),
                        "data_arq": orc.get("data_arq", ""),
                        "hora_arq": orc.get("hora_arq", ""),
                        "seq": orc.get("seq", 1),
                        "num_exibicao": num_lbl,
                        "nome_arquivo": orc.get("nome_arquivo", f"Orcamento_{orc['_id']}.pdf"),
                        "doc_id": orc["_id"],
                    }
                    pdf_re_path, _ = gerar_pdf_orcamento(cfg_pdf, itens_orc, meta_num=meta_reemitir)
                    with open(pdf_re_path, "rb") as f_re:
                        hb2.download_button(
                            "⬇️ Baixar PDF",
                            data=f_re.read(),
                            file_name=meta_reemitir["nome_arquivo"],
                            mime="application/pdf",
                            key=f"dl_{idx_h}_{orc['_id']}",
                            use_container_width=True,
                        )

                    if hb3.button("🗑️ Excluir", key=f"del_{idx_h}_{orc['_id']}", use_container_width=True):
                        excluir_orcamento_firestore(orc["_id"])
                        st.rerun()
