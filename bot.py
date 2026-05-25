import sys

# Garante UTF-8 no stdout/stderr mesmo quando rodando via Agendador de Tarefas
# (SYSTEM usa CP1252 por padrao, o que quebra emojis e acentos nos logs)
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

import os
import json
import sqlite3
import unicodedata
from datetime import datetime, date
from urllib.parse import urljoin, urlparse

import certifi
import pandas as pd
import requests
import urllib3
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# =========================
# CONFIG
# =========================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DB_PATH = os.getenv("DB_PATH", os.path.join(BASE_DIR, "radar_regulatorio.db"))
EXCEL_PATH = os.getenv("EXCEL_PATH", os.path.join(BASE_DIR, "radar_regulatorio_agua.xlsx"))
CLIENTES_JSON = os.getenv("CLIENTES_JSON", os.path.join(BASE_DIR, "clientes.json"))
REQUEST_TIMEOUT = int(os.getenv("REQUEST_TIMEOUT", "20"))
DIGEST_SUBJECT = os.getenv("DIGEST_SUBJECT", "[Radar Regulatório] Novidades do dia")
TEAMS_WEBHOOK_URL = os.getenv("TEAMS_WEBHOOK_URL", "https://generalwater.webhook.office.com/webhookb2/a87a9d5f-66a9-47e7-89ec-a9d0be0f1c38@6eee5430-d209-426b-a41f-d04d42ea63ed/IncomingWebhook/c4a5c30d967e46e69cfbad09428bc758/5b517ad3-644a-453e-b092-811512aee348/V214TMMc2eVjVs5HwIDKRiFmcJ1kDu9aKhQBNu2rpVkVk1").strip()

DOE_BUSCA_URL = "https://www.imprensaoficial.com.br/DO/BuscaSimplesDO.aspx"
DOE_SUMARIO_URL = "https://www.doe.sp.gov.br/sumario?journalName=Executivo&rootSectionName=Atos+Normativos"

DOE_MAX_CLIENTES_POR_EXECUCAO = 40
DOE_MAX_RESULTADOS_POR_TERMO = 20
DOE_MAX_RESULTADOS_FIXOS = 300

HEADERS = {"User-Agent": "Mozilla/5.0"}

# =========================
# FONTES REGULATÓRIAS
# =========================

FONTES = [
    {"orgao": "CETESB", "url": "https://www.cetesb.sp.gov.br/cetesb/noticias"},
    {"orgao": "SP Águas", "url": "https://www.spaguas.sp.gov.br/site/imprensa/"},
    {"orgao": "ANA", "url": "https://www.gov.br/ana/pt-br/assuntos/noticias-e-eventos/noticias"},
    {"orgao": "ARSESP", "url": "https://www.arsesp.sp.gov.br/SitePages/Consultas-Audiencias-Publicas.aspx"},
    {"orgao": "ARES-PCJ", "url": "https://www.arespcj.com.br/conteudo/resolucoes-ares-pcj"},
    {"orgao": "CONAMA", "url": "https://conama.mma.gov.br/consulta-publica"},
    {"orgao": "Ministério da Saúde", "url": "https://www.gov.br/saude/pt-br/assuntos/noticias/agencia-saude"},
    {"orgao": "IBAMA", "url": "https://www.gov.br/ibama/pt-br/assuntos/noticias/2026"},
    {"orgao": "PCJ", "url": "https://agencia.baciaspcj.org.br/noticias/"},
    {"orgao": "Médio Tietê", "url": "https://www.agenciasmt.com.br/listaNoticias.aspx"},
    {"orgao": "CONSEMA", "url": "https://semil.sp.gov.br/category/noticias/"},
    {"orgao": "MMA", "url": "https://www.gov.br/mma/pt-br/assuntos/noticias/ultimas-noticias"},
    {"orgao": "INEMA", "url": "https://www.ba.gov.br/noticias"},
    {"orgao": "INEA", "url": "https://www.inea.rj.gov.br/noticias/"},
]

# =========================
# TERMOS
# =========================

PALAVRAS_CHAVE = [
    "daee", "cetesb", "sp aguas", "sp águas", "sisagua", "sinir", "cvs",
    "outorga de direito de uso", "outorga", "dispensa de outorga",
    "licenca de execucao", "licença de execução", "parecer tecnico", "parecer técnico",
    "cadri", "mtr", "dmr", "auto de infracao", "auto de infração", "comunique-se",
    "poco tubular profundo", "poço tubular profundo", "lodo de eta", "lodo de ete",
    "reuso de agua", "reúso de água", "padrao de potabilidade", "padrão de potabilidade",
    "manancial subterraneo", "manancial subterrâneo", "interconexao de redes",
    "interconexão de redes", "residuos de saneamento", "resíduos de saneamento",
    "ugrhi", "portaria gm/ms 888", "portaria 888", "portaria daee 1630",
    "portaria mma 280", "decreto estadual 12.188", "decreto estadual 12188",
    "resolucao sima", "resolução sima", "deliberacao normativa",
    "deliberação normativa", "norma regulamentadora", "nr",
    "poço", "poco", "poço tubular", "poco tubular", "autorização de uso",
    "autorizacao de uso", "autorização para execução", "autorizacao para execucao"
]

PALAVRAS_FORTES = [
    "outorga", "dispensa de outorga", "licenca de execucao", "licença de execução",
    "parecer tecnico", "parecer técnico", "cadri", "mtr", "dmr",
    "auto de infracao", "auto de infração", "comunique-se",
    "portaria", "resolucao", "resolução", "deliberacao", "deliberação",
    "norma regulamentadora", "autorização de uso", "autorizacao de uso",
    "autorização para execução", "autorizacao para execucao"
]

INDICADORES_PUBLICACAO = [
    "noticia", "noticias", "resolucao", "resolucoes", "portaria", "portarias",
    "decisao", "decisoes", "deliberacao", "deliberacoes", "audiencia", "audiencias",
    "consulta-publica", "consultas-publicas", "comunicado", "comunicados",
    "boletim", "boletins", "mocao", "mocoes", "moção", "moções",
    "normativo", "ato", "atos"
]

TERMOS_DOE_RELEVANTES = [
    "secretaria de meio ambiente, infraestrutura e logistica",
    "secretaria de meio ambiente, infraestrutura e logística",
    "agencia de aguas do estado de sao paulo",
    "agência de águas do estado de são paulo",
    "sp aguas", "sp águas", "executivo", "atos normativos", "semil",
    "poço", "poco", "autorização de uso", "autorizacao de uso"
]

BLOQUEIOS_TEMA = [
    "seleção de bolsas", "selecao de bolsas", "bolsas", "bolsa", "bolsista", "bolsistas",
    "processo seletivo", "seleção pública", "selecao publica", "curso", "cursos",
    "capacitação", "capacitacao", "evento", "eventos", "seminário", "seminario",
    "workshop", "palestra", "palestras", "premiação", "premiacao", "estágio",
    "estagio", "pesquisa", "pesquisador", "pesquisadores", "nomeacao", "nomeação",
    "posse", "agenda institucional", "programacao cultural", "programação cultural"
]

# Nomes de clientes que são palavras comuns em português e geram falsos positivos
# ao buscar pelo nome — esses clientes SÓ batem por CNPJ
# Nomes/aliases que geram falsos positivos por serem palavras comuns ou topônimos.
# Clientes com nome/alias nesta lista SÓ batem por CNPJ — nunca por nome ou alias.
SOMENTE_CNPJ = {
    # Palavras comuns em textos legais
    "vigor",        # "em vigor", "entra em vigor", "vigora"
    "madeira",      # substantivo comum
    "continental",  # adjetivo comum
    "liberty",      # palavra inglesa comum
    # Bairros de SP — aparecem em endereços, nomes de empresas, etc.
    "anhembi",
    "tambore",
    "penha",
    "pinheiros",    # "SP PINHEIROS EMPREENDIMENTOS", "Rua Pinheiros", etc.
    "higienopolis",
    "itaquera",
    "taboao",
    "osasco",
    "guarulhos",
    "campinas",
    "barueri",
    "santana",
    "mooca",
    "lapa",
    "brooklin",
    "morumbi",
    "perdizes",
    # Cidades do interior — aparecem em atos de outorga como "município de X"
    "piracicaba",   # "município de Piracicaba" em DDOs de outorga
    "americana",
    "limeira",
    "sorocaba",
    "jundiai",
    "ribeirao preto",
    "sao jose dos campos",
}

# Mantém alias para compatibilidade com código legado
NOMES_AMBIGUOS = SOMENTE_CNPJ
ALIASES_AMBIGUOS = SOMENTE_CNPJ

BLOQUEIOS_SECAO = [
    "assuntos", "seguranca-hidrica", "segurança-hidrica", "/outorga",
    "institucional", "transparencia", "transparência",
    "canais-de-comunicacao", "canais-de-comunicação",
    "licitacoes", "licitações", "home", "pagina-inicial", "página-inicial",
    "legislacao", "legislação", "servicos", "serviços"
]

BLOQUEIOS_URL = [
    "unidades-de-suporte-a-decisao", "composicao", "estrutura", "quem-e-quem",
    "agenda", "e-agendas", "servidor", "contato", "corregedoria", "ouvidoria",
    "assessoria", "chefia", "gabinete", "telefones", "fale-conosco", "organizacional"
]

BLOQUEIOS_URL_EXTRA = [
    "/servicos/", "/sistemas/", "/consultas/", "/acesso-a-informacao/",
    "/institucional/", "/organograma/", "/transparencia/", "/documentacao/",
    "/comunicacao/", "/deputados", "/comissoes", "/processo-legislativo/",
    "/ouvidoria/", "/fale-conosco/", "/contato/", "/agenda/"
]

BLOQUEIOS_TITULO = [
    "agenda", "telefone", "telefones", "e-mail", "email",
    "corregedor", "corregedora", "corregedoria", "servidor", "servidores",
    "unidade", "unidades", "composição", "composicao", "estrutura",
    "quem é quem", "quem e quem", "contato", "gabinete", "chefia"
]

BLOQUEIOS_CONTEUDO = [
    "telefone", "telefones", "e-mail", "email", "ver agenda", "agenda anterior",
    "agenda do", "agenda da", "corregedora-geral", "corregedor-geral"
]

BLOQUEIOS_DOMINIO = [
    "transparencia.sp.gov.br",
    "spmaisdigital.sp.gov.br"
]

HOSTS_NAO_LER = [
    "servicos.ibama.gov.br",
    "siscom.ibama.gov.br",
    "recooperar.ibama.gov.br",
    "www.car.gov.br",
    "geoservico.ibram.df.gov.br"
]

IGNORAR_EXTENSOES = (
    ".pdf", ".jpg", ".jpeg", ".png", ".zip",
    ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx"
)

TITULOS_DOE_DESCARTAR = {
    "busca por palavra-chave",
    "busca por palavra chave",
    "busca por caderno",
    "busca avançada",
    "busca avancada",
    "ouvidoria",
    "transparência",
    "transparencia",
    "sic",
    "canal de denúncia",
    "canal de denuncia",
    "diário oficial",
    "diario oficial",
    "todos",
    "visualização estruturada",
    "visualizacao estruturada",
    "visualização em lista",
    "visualizacao em lista",
    "retrair tudo",
}

DDOE_ESTRUTURA_ALVO = "SECRETARIA DE MEIO AMBIENTE, INFRAESTRUTURA E LOGÍSTICA"
DOE_SUBORDINADA_ALVO = "Agência de Águas do Estado de São Paulo - SP"

# Termos que identificam publicações relevantes da SP Águas / SEMIL
_TERMOS_SPAGUAS = [
    "agencia de aguas do estado de sao paulo",
    "agência de águas do estado de são paulo",
    "sp aguas",
    "sp-aguas",
    "sp águas",
    "outorga",
    "autorizacao para execucao",
    "autorização para execução",
    "poco tubular",
    "poço tubular",
    "extrato de outorga",
    "dispensa de outorga",
    "secretaria de meio ambiente",
    "secretaria-de-meio-ambiente",
    "semil",
    "daee",
    "divisao do alto tiete",
    "divisao do medio tiete",
    "divisao do litoral",
    "divisao do paranapanema",
    "divisao do peixe",
    "gerencia do paraiba",
    "gerencia do mantiqueira",
    "superintendente de regulacao",
    "gerente de outorga",
]
# Termos que identificam o CAMINHO hierárquico da SEMIL no DOE
_CAMINHOS_SEMIL = [
    "secretaria-de-meio-ambiente-infraestrutura-e-logistica",
    "secretaria de meio ambiente, infraestrutura e logistica",
    "secretaria de meio ambiente infraestrutura",
    "sp-aguas",
    "sp aguas",
]

# =========================
# CLIENTES PADRÃO
# =========================

CLIENTES_PADRAO = [
    {"nome": "GENERAL WATER SANEAMENTO LTDA", "cnpj": "08154651000148", "aliases": ["GENERAL WATER", "GENERAL WATER SANEAMENTO"]},
    {"nome": "ALLERGAN PRODUTOS FARMACEUTICOS LTDA", "cnpj": "43426626000924", "aliases": ["ALLERGAN"]},
    {"nome": "ALPHAVILLE TENIS CLUBE", "cnpj": "48745913000163", "aliases": ["ALPHAVILLE TENIS CLUBE"]},
    {"nome": "ARCOR DO BRASIL LTDA", "cnpj": "54360656001701", "aliases": ["ARCOR"]},
    {"nome": "ARCOR DO BRASIL LTDA", "cnpj": "54360656000144", "aliases": ["ARCOR"]},
    {"nome": "CONDOMINIO GRAND PLAZA SHOPPING", "cnpj": "01993418000100", "aliases": ["GRAND PLAZA", "SHOPPING GRAND PLAZA", "GRAND PLAZA SHOPPING"]},
]

# =========================
# DATA DE REFERÊNCIA (para testes com datas passadas)
# =========================
# Sobrescreva via: python radar_regulatorio.py --data 2026-04-07
# Ou via env:      DATA_REF=2026-04-07 python radar_regulatorio.py

_DATA_REF: str | None = None  # None = usa hoje; "YYYY-MM-DD" = data de teste

def _get_data_ref() -> str:
    """Retorna a data de referência global (hoje ou data de teste)."""
    return _DATA_REF if _DATA_REF else date.today().isoformat()

# =========================
# UTIL
# =========================

def agora() -> datetime:
    return datetime.now()

def hoje_str() -> str:
    return _get_data_ref()

def normalizar(texto: str) -> str:
    if not texto:
        return ""
    texto = unicodedata.normalize("NFKD", texto).encode("ASCII", "ignore").decode("ASCII")
    return " ".join(texto.lower().split())

def normalizar_cnpj(cnpj: str) -> str:
    return "".join(ch for ch in (cnpj or "") if ch.isdigit())

def limitar_texto(texto: str, max_chars: int = 1200) -> str:
    texto = (texto or "").strip()
    if len(texto) <= max_chars:
        return texto
    return texto[:max_chars].rsplit(" ", 1)[0] + "..."

def contem_algum(texto: str, lista) -> bool:
    texto_norm = normalizar(texto)
    return any(normalizar(item) in texto_norm for item in lista)

def tem_palavra_forte(texto: str) -> bool:
    return contem_algum(texto, PALAVRAS_FORTES)

def tem_indicador_publicacao(titulo: str, link: str, conteudo: str = "") -> bool:
    return contem_algum(f"{titulo} {link} {conteudo}", INDICADORES_PUBLICACAO)

def eh_pagina_de_secao(titulo: str, link: str, conteudo: str = "") -> bool:
    return contem_algum(f"{titulo} {link} {conteudo}", BLOQUEIOS_SECAO)

def eh_tema_bloqueado(titulo: str, link: str, conteudo: str = "") -> bool:
    return contem_algum(f"{titulo} {link} {conteudo}", BLOQUEIOS_TEMA)

def url_bloqueada(link: str) -> bool:
    link_l = link.lower()
    if any(x in link_l for x in BLOQUEIOS_DOMINIO):
        return True
    if any(x in link_l for x in BLOQUEIOS_URL):
        return True
    if any(x in link_l for x in BLOQUEIOS_URL_EXTRA):
        return True
    return False

def host_bloqueado(url: str) -> bool:
    host = urlparse(url).netloc.lower()
    return host in HOSTS_NAO_LER

def titulo_normalizado(titulo: str) -> str:
    return normalizar(titulo or "")

def gerar_id_item(link: str, titulo: str) -> str:
    return f"{(link or '').strip()}||{titulo_normalizado(titulo)}"

def titulo_generico_doe(titulo: str) -> bool:
    return normalizar(titulo) in {normalizar(x) for x in TITULOS_DOE_DESCARTAR}

def link_interface_busca_doe(link: str) -> bool:
    link_l = (link or "").lower()
    return "buscasimpledo.aspx" in link_l and "#resultado-" in link_l

def _link_relevante_spaguas(texto: str) -> bool:
    """Verifica se o texto indica que o ato pertence à SEMIL/SP Águas."""
    if not texto:
        return False
    t = normalizar(texto)
    for caminho in _CAMINHOS_SEMIL:
        if normalizar(caminho) in t:
            return True
    return any(normalizar(term) in t for term in _TERMOS_SPAGUAS)

# =========================
# CLIENTES
# =========================

def carregar_clientes() -> list[dict]:
    if not os.path.exists(CLIENTES_JSON):
        print(f"⚠️ clientes.json não encontrado em: {CLIENTES_JSON}")
        return CLIENTES_PADRAO
    try:
        with open(CLIENTES_JSON, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) and data else CLIENTES_PADRAO
    except Exception as e:
        print(f"⚠️ Falha ao ler clientes.json: {e}; usando lista padrão.")
        return CLIENTES_PADRAO

def termos_busca_cliente(cliente: dict):
    termos = []
    nome = (cliente.get("nome") or "").strip()
    cnpj = normalizar_cnpj(cliente.get("cnpj", ""))
    aliases = cliente.get("aliases", []) or []

    if nome:
        termos.append(nome)

    for alias in aliases:
        alias = (alias or "").strip()
        if alias:
            termos.append(alias)

    if cnpj:
        termos.append(cnpj)

    vistos = set()
    saida = []
    for t in termos:
        chave = normalizar(t)
        if chave and chave not in vistos:
            vistos.add(chave)
            saida.append(t)

    return saida

# =========================
# BANCO
# =========================

def criar_banco():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    c.execute("""
        CREATE TABLE IF NOT EXISTS config (
            chave TEXT PRIMARY KEY,
            valor TEXT
        )
    """)

    c.execute("""
        CREATE TABLE IF NOT EXISTS itens (
            id_item TEXT PRIMARY KEY,
            link TEXT NOT NULL,
            titulo_norm TEXT NOT NULL,
            tipo TEXT,
            orgao TEXT,
            titulo TEXT,
            palavras TEXT,
            resumo TEXT,
            clientes TEXT,
            data_publicacao TEXT,
            data_coleta TEXT,
            digest_date TEXT
        )
    """)

    c.execute("PRAGMA table_info(itens)")
    colunas = [row[1] for row in c.fetchall()]

    if "id_item" not in colunas or "titulo_norm" not in colunas:
        c.execute("ALTER TABLE itens RENAME TO itens_old")

        c.execute("""
            CREATE TABLE itens (
                id_item TEXT PRIMARY KEY,
                link TEXT NOT NULL,
                titulo_norm TEXT NOT NULL,
                tipo TEXT,
                orgao TEXT,
                titulo TEXT,
                palavras TEXT,
                resumo TEXT,
                clientes TEXT,
                data_publicacao TEXT,
                data_coleta TEXT,
                digest_date TEXT,
                processo TEXT DEFAULT ''
            )
        """)

        c.execute("""
            SELECT link, tipo, orgao, titulo, palavras, resumo, clientes,
                   data_publicacao, data_coleta, digest_date
            FROM itens_old
        """)
        antigos = c.fetchall()

        for row in antigos:
            link, tipo, orgao, titulo, palavras, resumo, clientes, data_publicacao, data_coleta, digest_date = row
            tit_norm = titulo_normalizado(titulo)
            id_item = gerar_id_item(link, titulo)

            c.execute("""
                INSERT OR IGNORE INTO itens
                (id_item, link, titulo_norm, tipo, orgao, titulo, palavras, resumo, clientes,
                 data_publicacao, data_coleta, digest_date, processo)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                id_item, link, tit_norm, tipo, orgao, titulo, palavras, resumo, clientes,
                data_publicacao, data_coleta, digest_date, ""
            ))

        c.execute("DROP TABLE itens_old")

    # Migração incremental: adiciona colunas novas a bancos já existentes
    if "processo" not in colunas:
        c.execute("ALTER TABLE itens ADD COLUMN processo TEXT DEFAULT ''")
        print("Coluna 'processo' adicionada ao banco.")

    c.execute("CREATE INDEX IF NOT EXISTS idx_itens_link ON itens(link)")
    c.execute("CREATE INDEX IF NOT EXISTS idx_itens_digest_date ON itens(digest_date)")
    c.execute("CREATE INDEX IF NOT EXISTS idx_itens_link_titulo_norm ON itens(link, titulo_norm)")

    conn.commit()
    conn.close()

def ja_existe(link: str, titulo: str) -> bool:
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute(
        "SELECT 1 FROM itens WHERE link = ? AND titulo_norm = ?",
        ((link or "").strip(), titulo_normalizado(titulo))
    )
    r = c.fetchone()
    conn.close()
    return r is not None

def salvar_item(item: dict):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    id_item = gerar_id_item(item["link"], item["titulo"])
    tit_norm = titulo_normalizado(item["titulo"])

    c.execute("""
        INSERT OR IGNORE INTO itens
        (id_item, link, titulo_norm, tipo, orgao, titulo, palavras, resumo, clientes,
         data_publicacao, data_coleta, digest_date, processo)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        id_item,
        item["link"],
        tit_norm,
        item["tipo"],
        item["orgao"],
        item["titulo"],
        ", ".join(item["palavras"]),
        item["resumo"],
        ", ".join(item.get("clientes", [])),
        item["data_publicacao"],
        item["data_coleta"],
        item["digest_date"],
        item.get("processo", ""),
    ))
    conn.commit()
    conn.close()

def get_config(chave: str):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT valor FROM config WHERE chave = ?", (chave,))
    r = c.fetchone()
    conn.close()
    return r[0] if r else None

def set_config(chave: str, valor: str):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("INSERT OR REPLACE INTO config (chave, valor) VALUES (?, ?)", (chave, valor))
    conn.commit()
    conn.close()

def itens_do_dia():
    conn = sqlite3.connect(DB_PATH)
    df = pd.read_sql_query("""
        SELECT tipo, orgao, titulo, link, palavras, resumo, clientes,
               processo, data_publicacao, data_coleta, digest_date
        FROM itens
        WHERE digest_date = ?
        ORDER BY tipo, orgao, data_coleta
    """, conn, params=(hoje_str(),))
    conn.close()

    itens = []
    for _, row in df.iterrows():
        itens.append({
            "tipo":     row["tipo"],
            "orgao":    row["orgao"],
            "titulo":   row["titulo"],
            "link":     row["link"],
            "palavras": [p.strip() for p in str(row["palavras"] or "").split(",") if p.strip()],
            "resumo":   row["resumo"] or "",
            "clientes": [c.strip() for c in str(row["clientes"] or "").split(",") if c.strip()],
            "processo": row["processo"] or "",
        })
    return itens

# =========================
# HTTP
# =========================

def obter_resposta(url: str, max_tentativas: int = 3) -> requests.Response:
    import time as _time
    verify_ssl = certifi.where()
    if "spaguas.sp.gov.br" in url.lower():
        verify_ssl = False

    ultimo_erro = None
    for tentativa in range(1, max_tentativas + 1):
        try:
            r = requests.get(
                url,
                timeout=REQUEST_TIMEOUT,
                verify=verify_ssl,
                headers=HEADERS,
            )
            r.raise_for_status()
            return r
        except (requests.exceptions.ConnectionError,
                requests.exceptions.Timeout,
                requests.exceptions.ChunkedEncodingError) as e:
            ultimo_erro = e
            if tentativa < max_tentativas:
                espera = 2 ** tentativa
                print(f"   -> tentativa {tentativa}/{max_tentativas} falhou ({type(e).__name__}). Aguardando {espera}s...")
                _time.sleep(espera)
        except requests.exceptions.HTTPError as e:
            raise  # Erros 4xx/5xx não fazem sentido tentar de novo
    raise ultimo_erro

# =========================
# DOE - PLAYWRIGHT (CORRIGIDO)
# =========================


def _coletar_links_doe(page) -> list[dict]:
    """Extrai todos os <a> da página atual e devolve lista de {titulo, link}."""
    anchors = page.evaluate("""
        () => Array.from(document.querySelectorAll('a[href]')).map(a => ({
            text: (a.innerText || a.textContent || '').trim(),
            href: a.href || '',
        }))
    """)
    resultados = []
    vistos = set()
    for a in anchors:
        titulo = (a.get("text") or "").strip()
        href   = (a.get("href") or "").strip()
        if not titulo or not href:
            continue
        link = href if href.startswith("http") else urljoin("https://www.doe.sp.gov.br", href)
        if not link.startswith("http"):
            continue
        if titulo_generico_doe(titulo):
            continue
        if link_interface_busca_doe(link):
            continue
        if "doe.sp.gov.br" not in link and "imprensaoficial.com.br" not in link:
            continue
        chave = (titulo_normalizado(titulo), link)
        if chave in vistos:
            continue
        vistos.add(chave)
        resultados.append({"titulo": titulo, "link": link})
    return resultados




# =========================
# DOE - API OFICIAL
# =========================

DOE_API_BASE = "https://do-api-web-search.doe.sp.gov.br/v2"

DOE_API_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "pt-BR,pt;q=0.9",
    "Origin": "https://www.doe.sp.gov.br",
    "Referer": "https://www.doe.sp.gov.br/",
}

# JournalId fixo do caderno Executivo (descoberto por interceptação)
DOE_JOURNAL_ID_EXECUTIVO = "ca96256b-6ca1-407f-866e-567ef9430123"


def _doe_api_get(endpoint: str, params: dict = None, max_tentativas: int = 3) -> dict | list | None:
    import time as _time
    url = f"{DOE_API_BASE}/{endpoint}"
    for tentativa in range(1, max_tentativas + 1):
        try:
            r = requests.get(url, params=params, headers=DOE_API_HEADERS, timeout=REQUEST_TIMEOUT)
            print(f"[DOE API] {endpoint} → {r.status_code} {len(r.text)}chars")
            if r.status_code == 200 and r.text.strip() not in ("", "null", "[]", "{}"):
                return r.json()
            return None  # Resposta inválida — não faz sentido tentar de novo
        except (requests.exceptions.ConnectionError,
                requests.exceptions.Timeout) as e:
            if tentativa < max_tentativas:
                espera = 2 ** tentativa
                print(f"[DOE API] tentativa {tentativa}/{max_tentativas} falhou, aguardando {espera}s...")
                _time.sleep(espera)
            else:
                print(f"[DOE API] Erro {endpoint}: {e}")
        except Exception as e:
            print(f"[DOE API] Erro {endpoint}: {e}")
            return None
    return None


def _doe_buscar_conteudo_artigo(pub_id: str, slug: str = "") -> str:
    """
    Busca o conteúdo completo de um ato do DOE.
    Tenta primeiro via slug (link direto), depois via API.
    O subTitle da listagem tem ~150 chars — precisamos do texto integral
    com CNPJ, nome do requerente, coordenadas, etc.
    """
    # Tenta pelo slug (link da publicação) via requests
    if slug:
        url = slug if slug.startswith("http") else f"https://www.doe.sp.gov.br/{slug.lstrip('/')}"
        try:
            r = requests.get(url, headers=DOE_API_HEADERS, timeout=REQUEST_TIMEOUT)
            if r.status_code == 200 and len(r.text) > 200:
                soup = BeautifulSoup(r.text, "html.parser")
                for tag in soup(["script", "style", "noscript"]):
                    tag.decompose()
                # Procura o conteúdo principal
                for seletor in ["main", "article", "[class*='content']", "[class*='materia']", "body"]:
                    el = soup.select_one(seletor)
                    if el:
                        texto = el.get_text(" ", strip=True)
                        if len(texto) > 100:
                            return limitar_texto(" ".join(texto.split()), 25000)
        except Exception as e:
            print(f"   [DOE slug] erro {url[:60]}: {e}")

    # Tenta via API — o endpoint correto será descoberto via DevTools
    # Por enquanto tenta variações comuns
    if pub_id:
        for endpoint in [
            f"publications/{pub_id}",
            f"articles/{pub_id}",
            f"publication/{pub_id}",
        ]:
            try:
                r = requests.get(
                    f"{DOE_API_BASE}/{endpoint}",
                    headers=DOE_API_HEADERS,
                    timeout=REQUEST_TIMEOUT
                )
                if r.status_code == 200 and r.text.strip():
                    data = r.json()
                    if isinstance(data, dict):
                        conteudo = str(
                            data.get("content") or data.get("conteudo") or
                            data.get("body")    or data.get("texto")    or
                            data.get("fullText") or ""
                        ).strip()
                        if conteudo and len(conteudo) > 50:
                            soup = BeautifulSoup(conteudo, "html.parser")
                            return limitar_texto(soup.get_text(" ", strip=True), 25000)
            except Exception:
                pass

    return ""



def _extrair_items(data) -> list:
    """Extrai lista de items independente do formato da resposta da API."""
    if isinstance(data, list):
        return data
    if isinstance(data, dict):
        for chave in ["publications", "items", "data", "content", "results",
                      "articles", "atos", "publicacoes", "sections", "journals"]:
            v = data.get(chave)
            if isinstance(v, list):
                return v
    return []


def _extrair_publicacoes_structured(data) -> list:
    """
    Navega pela árvore do summary/structured e extrai todas as publicações.

    Estrutura:
    {
      "items": [
        {
          "id": "...", "name": "Atos Normativos",
          "children": [
            {
              "id": "...", "name": "INFORME DIÁRIO OFICIAL",
              "publications": [
                {"id": "...", "title": "...", "slug": "...", "subTitle": "..."},
                ...
              ]
            },
            {
              "id": "...", "name": "SECRETARIA DE MEIO AMBIENTE...",
              "children": [
                {
                  "id": "...", "name": "Agência de Águas - SP Águas",
                  "publications": [...]
                }
              ]
            }
          ]
        }
      ]
    }
    """
    publicacoes = []

    def _percorrer(node, caminho=""):
        """Recursivamente coleta publicações e anota o caminho hierárquico."""
        if not isinstance(node, dict):
            return
        nome = str(node.get("name") or node.get("title") or "")
        novo_caminho = f"{caminho} > {nome}" if caminho else nome

        # Coleta publicações deste nó
        pubs = node.get("publications") or []
        for pub in pubs:
            if isinstance(pub, dict):
                pub["_caminho"] = novo_caminho  # anota de onde veio
                publicacoes.append(pub)

        # Desce nos filhos
        for filho in (node.get("children") or []):
            _percorrer(filho, novo_caminho)

    # Ponto de entrada: pode ser o objeto raiz ou uma lista
    raiz = data if isinstance(data, dict) else {}
    items_raiz = raiz.get("items") or (data if isinstance(data, list) else [])

    for item in items_raiz:
        _percorrer(item)

    return publicacoes


def buscar_publicacoes_spaguas_playwright():
    """
    Coleta atos da SP Águas usando a API oficial do DOE-SP.

    API: https://do-api-web-search.doe.sp.gov.br/v2/
    Estrutura da resposta do summary/structured:
      {"items": [{"name": "Atos Normativos", "children": [
        {"name": "SECRETARIA...", "children": [
          {"name": "Agência de Águas - SP Águas", "publications": [
            {"title": "Extrato de Outorga...", "slug": "...", ...}
          ]}
        ]}
      ]}]}
    """
    resultados = []
    data_ref = hoje_str()

    try:
        dt = datetime.strptime(data_ref, "%Y-%m-%d")
        data_api = f"{dt.year}-{dt.month}-{dt.day}"
    except Exception:
        dt = datetime.now()
        data_api = f"{dt.year}-{dt.month}-{dt.day}"

    print(f"[DOE] Data: {data_ref} → {data_api}")

    # ── PASSO 1: Descobre sectionId de Atos Normativos ────────────────────────
    sections_resp = _doe_api_get("sections", {
        "journalId": DOE_JOURNAL_ID_EXECUTIVO,
        "date":      data_api,
    })
    sections = _extrair_items(sections_resp)
    print(f"[DOE API] {len(sections)} sections")

    section_id = None
    for s in sections:
        nome = str(s.get("name") or "").strip().lower()
        sid  = str(s.get("id")   or "").strip()
        seq  = str(s.get("sequence") or "")
        print(f"   section: {nome!r} seq={seq} id={sid}")
        if sid and ("atos normativos" in nome or seq == "1"):
            section_id = sid
            break
    if not section_id and sections:
        section_id = str(sections[0].get("id") or "").strip()
    if not section_id:
        print("[DOE API] ❌ Sem sectionId")
        return []
    print(f"[DOE API] SectionId: {section_id}")

    # ── PASSO 2: Busca summary/structured (árvore hierárquica completa) ───────
    params = {
        "Date":      data_api,
        "JournalId": DOE_JOURNAL_ID_EXECUTIVO,
        "SectionId": section_id,
    }
    structured = _doe_api_get("summary/structured", params)

    if structured:
        publicacoes = _extrair_publicacoes_structured(structured)
        print(f"[DOE API] {len(publicacoes)} publicações no structured")

        # Filtra só as da SP Águas / SEMIL pelo caminho hierárquico
        spaguas = []
        outras  = []
        for pub in publicacoes:
            caminho = pub.get("_caminho", "")
            if _link_relevante_spaguas(caminho) or _link_relevante_spaguas(pub.get("title","") + " " + pub.get("subTitle","")):
                spaguas.append(pub)
            else:
                outras.append(pub)

        print(f"[DOE API] SP Águas: {len(spaguas)} | Outras ignoradas: {len(outras)}")
        for pub in publicacoes[:8]:
            print(f"   [{pub.get('_caminho','?')[:60]}] {pub.get('title','')[:50]}")

        # IMPORTANTE: Processa APENAS atos da SEMIL/SP Águas
        # Nunca usa fallback para todas as publicações — evita ruído massivo
        alvo = spaguas
        print(f"[DOE API] Processando {len(alvo)} publicações SEMIL/SP Águas")

        vistos = set()
        for pub in alvo:
            titulo   = str(pub.get("title")    or pub.get("titulo") or pub.get("name") or "").strip()
            slug     = str(pub.get("slug")     or pub.get("url")    or pub.get("link") or "").strip()
            subtitulo = str(pub.get("subTitle") or pub.get("subtitle") or pub.get("conteudo") or "").strip()
            caminho  = pub.get("_caminho", "")
            pub_id   = str(pub.get("id") or "").strip()

            if not titulo:
                continue
            if titulo_generico_doe(titulo):
                continue

            # Monta link
            if slug and not slug.startswith("http"):
                link = f"https://www.doe.sp.gov.br/{slug.lstrip('/')}"
            elif slug.startswith("http"):
                link = slug
            else:
                link = (f"https://www.doe.sp.gov.br/ato/{pub_id}" if pub_id
                        else f"https://www.doe.sp.gov.br/sumario?journalName=Executivo"
                             f"&rootSectionName=Atos+Normativos&date={data_ref}")

            chave = (titulo_normalizado(titulo), link)
            if chave in vistos:
                continue
            vistos.add(chave)

            # Texto para busca de clientes = título + subtítulo + caminho
            texto_pub = f"{titulo} {subtitulo} {caminho}"

            print(f"[DOE] Pub: {titulo[:60]} | {caminho[-50:]}")

            resultados.append({
                "titulo":       titulo,
                "link":         link,
                "termo_origem": "doe_api_structured",
                "titulo_busca": titulo,
                "texto_pagina": limitar_texto(f"{caminho}\n{subtitulo}", 5000),
                "pub_id":       pub_id,
                "slug":         slug,
            })

    # ── PASSO 3: Fallback — summary/list paginado se structured falhou ────────
    if not resultados:
        print("[DOE API] Structured vazio — tentando summary/list paginado")
        pagina = 1
        while pagina <= 5:  # máximo 5 páginas (50 atos)
            r = _doe_api_get("summary/list", {**params, "Page": pagina})
            if not r:
                break
            pubs = _extrair_items(r)
            if not pubs:
                break
            print(f"[DOE API] Página {pagina}: {len(pubs)} publicações")
            for pub in pubs:
                titulo  = str(pub.get("title") or pub.get("titulo") or "").strip()
                slug    = str(pub.get("slug")  or pub.get("url")    or "").strip()
                sub     = str(pub.get("subTitle") or "").strip()
                pub_id  = str(pub.get("id") or "").strip()
                if not titulo or titulo_generico_doe(titulo):
                    continue
                if slug and not slug.startswith("http"):
                    link = f"https://www.doe.sp.gov.br/{slug.lstrip('/')}"
                elif slug.startswith("http"):
                    link = slug
                else:
                    link = f"https://www.doe.sp.gov.br/ato/{pub_id}" if pub_id else ""
                if not link:
                    continue
                resultados.append({
                    "titulo":       titulo,
                    "link":         link,
                    "termo_origem": "doe_api_list",
                    "titulo_busca": titulo,
                    "texto_pagina": limitar_texto(sub, 5000),
                })
            total_pages = r.get("pages") or r.get("totalPages") or 1
            if pagina >= int(total_pages):
                break
            pagina += 1

    print(f"[DOE] {len(resultados)} publicações encontradas.")
    return resultados[:DOE_MAX_RESULTADOS_FIXOS]


# =========================
# DOE - FALLBACK LEGADO
# =========================

def buscar_doe_por_termo(termo: str):
    """
    Fallback legado: busca no imprensaoficial.com.br e no doe.sp.gov.br.
    """
    links = []
    vistos = set()

    # ── Tenta imprensaoficial.com.br ─────────────────────────────────────────
    try:
        params = {"SearchWord": termo}
        r = requests.get(
            DOE_BUSCA_URL,
            params=params,
            timeout=REQUEST_TIMEOUT,
            verify=certifi.where(),
            headers=HEADERS,
        )
        r.raise_for_status()

        soup = BeautifulSoup(r.text, "html.parser")
        anchors = soup.find_all("a", href=True)
        print(f"[DEBUG DOE LEGADO] termo={termo!r} anchors_html={len(anchors)}")

        # Debug: mostra os primeiros anchors para entender o que está vindo
        for a in anchors[:5]:
            print(f"   anchor: texto={a.get_text(' ', strip=True)[:50]!r} href={a.get('href','')[:80]!r}")

        for a in anchors:
            titulo = a.get_text(" ", strip=True)
            href = a.get("href", "").strip()

            if not titulo or len(titulo) < 8:
                continue
            if titulo_generico_doe(titulo):
                continue

            link = href
            if link.startswith("/"):
                link = urljoin(DOE_BUSCA_URL, link)
            if not link.startswith("http"):
                continue
            if link_interface_busca_doe(link):
                continue

            link_l = link.lower()
            if "imprensaoficial.com.br" not in link_l and "doe.sp.gov.br" not in link_l:
                continue

            chave = (titulo_normalizado(titulo), link)
            if chave in vistos:
                continue
            vistos.add(chave)
            links.append({
                "titulo": titulo,
                "link": link,
                "termo_origem": termo,
                "titulo_busca": titulo,
                "texto_pagina": "",
            })

        print(f"[DEBUG DOE LEGADO] termo={termo!r} resultados_validos={len(links)}")

    except Exception as e:
        print(f"[DOE LEGADO] Erro busca imprensaoficial '{termo}': {e}")

    # ── Tenta também busca direta no doe.sp.gov.br ───────────────────────────
    try:
        r2 = requests.get(
            "https://www.doe.sp.gov.br/busca",
            params={"q": termo, "caderno": "executivo"},
            timeout=REQUEST_TIMEOUT,
            headers=HEADERS,
        )
        if r2.status_code == 200:
            soup2 = BeautifulSoup(r2.text, "html.parser")
            for a in soup2.find_all("a", href=True):
                titulo = a.get_text(" ", strip=True)
                href = a.get("href", "").strip()
                if not titulo or len(titulo) < 8:
                    continue
                if titulo_generico_doe(titulo):
                    continue
                link = href if href.startswith("http") else urljoin("https://www.doe.sp.gov.br", href)
                if "doe.sp.gov.br" not in link.lower():
                    continue
                chave = (titulo_normalizado(titulo), link)
                if chave in vistos:
                    continue
                vistos.add(chave)
                links.append({
                    "titulo": titulo,
                    "link": link,
                    "termo_origem": termo,
                    "titulo_busca": titulo,
                    "texto_pagina": "",
                })
    except Exception:
        pass

    return links[:DOE_MAX_RESULTADOS_POR_TERMO]

def cliente_bate_no_termo_origem(cliente: dict, termo_origem: str) -> bool:
    termo_norm = normalizar(termo_origem)
    nome = normalizar(cliente.get("nome", ""))
    cnpj = normalizar_cnpj(cliente.get("cnpj", ""))
    aliases = [normalizar(a) for a in cliente.get("aliases", []) if a]

    if nome and nome in termo_norm:
        return True
    if cnpj and cnpj in normalizar_cnpj(termo_origem):
        return True
    if any(alias and alias in termo_norm for alias in aliases):
        return True

    return False

def enriquecer_texto_doe(titulo: str, link: str, conteudo: str, termo_origem: str = "") -> str:
    partes = [titulo or "", link or "", conteudo or "", termo_origem or ""]
    return " ".join(p for p in partes if p).strip()

def resumo_doe(conteudo: str, termo_origem: str = "", titulo_busca: str = "") -> str:
    base = limitar_texto(conteudo or "", 1000)
    prefixos = []
    if termo_origem:
        prefixos.append(f"termo de origem: {termo_origem}")
    if titulo_busca:
        prefixos.append(f"titulo da busca: {titulo_busca}")
    if prefixos:
        return limitar_texto("[" + " | ".join(prefixos) + "] " + base, 1000)
    return base


def _extrair_processo_doe(link: str, titulo: str = "", resumo: str = "", slug: str = "") -> str:
    """Extrai o número de protocolo do DOE a partir do link, slug ou texto."""
    import re as _re
    # Tenta pelo link e pelo slug (ex: "atos/20250024677-ppx" ou URL completa)
    for txt in [link, slug]:
        if not txt:
            continue
        m = _re.search(r'/atos?/([0-9]+-[A-Za-z]+)', txt)
        if m:
            return m.group(1).upper()
        # Slug sem barra inicial: "atos/20250024677-ppx"
        m = _re.search(r'^atos?/([0-9]+-[A-Za-z]+)', txt)
        if m:
            return m.group(1).upper()
    # Fallback: padrão numérico no título ou resumo (ex: "20250024677-PPX")
    for texto in [titulo, resumo]:
        if not texto:
            continue
        m = _re.search(r'\b([0-9]{10,14}-[A-Z]{2,4})\b', texto.upper())
        if m:
            return m.group(1)
    return ""


def _extrair_vigencia(texto: str) -> str:
    """Extrai informação de vigência do texto do ato (ex: 'vigência de 60 meses')."""
    import re as _re
    if not texto:
        return ""
    m = _re.search(
        r'vig[eê]ncia\s+de\s+[^.;]{3,80}?(?:meses?|anos?)',
        texto, _re.IGNORECASE
    )
    if m:
        return m.group(0).strip()
    m = _re.search(
        r'(?:prazo|per[ií]odo)\s+de\s+[^.;]{3,80}?(?:meses?|anos?)',
        texto, _re.IGNORECASE
    )
    if m:
        return m.group(0).strip()
    return ""

# =========================
# COLETA GERAL
# =========================

def mesma_base_ou_relevante(link: str, fonte_url: str) -> bool:
    host_link = urlparse(link).netloc.lower()
    host_fonte = urlparse(fonte_url).netloc.lower()
    return host_link == host_fonte or host_link.endswith(host_fonte.replace("www.", ""))

def buscar_links(url: str):
    try:
        r = obter_resposta(url)
        soup = BeautifulSoup(r.text, "html.parser")
        links = []
        vistos = set()

        for a in soup.find_all("a", href=True):
            titulo = a.get_text(" ", strip=True)
            link = a["href"].strip()

            if len(titulo) < 8:
                continue
            if link.startswith("/"):
                link = urljoin(url, link)
            if not link.startswith("http"):
                continue
            if link.lower().endswith(IGNORAR_EXTENSOES):
                continue
            if url_bloqueada(link):
                continue
            if contem_algum(titulo, BLOQUEIOS_TITULO):
                continue
            if not mesma_base_ou_relevante(link, url):
                continue

            chave = (titulo, link)
            if chave in vistos:
                continue
            vistos.add(chave)
            links.append((titulo, link))

        return links[:25]

    except Exception as e:
        print(f"Erro em {url}: {e}")
        return []

def buscar_conteudo_pagina(url: str) -> str:
    if host_bloqueado(url):
        return ""

    try:
        r = obter_resposta(url)
        soup = BeautifulSoup(r.text, "html.parser")

        for tag in soup(["script", "style", "noscript", "svg"]):
            tag.decompose()

        candidatos = []

        for seletor in [
            "main", "article", ".content", ".conteudo", ".entry-content",
            ".post-content", "#content", "#conteudo", ".news-item",
            ".post", ".materia", ".noticia", ".content-core",
            ".container", ".wrapper", "section", ".card-body",
        ]:
            for item in soup.select(seletor):
                texto = item.get_text(" ", strip=True)
                if len(texto) > 120:
                    candidatos.append(texto)

        for attr in ["description", "og:description", "twitter:description"]:
            meta = soup.find("meta", attrs={"name": attr}) or soup.find("meta", attrs={"property": attr})
            if meta and meta.get("content"):
                candidatos.append(meta["content"].strip())

        texto_body = soup.get_text(" ", strip=True)
        if len(texto_body) > 120:
            candidatos.append(texto_body)

        if not candidatos:
            return ""

        texto = max(candidatos, key=len)
        texto = " ".join(texto.split())
        return limitar_texto(texto, 5000)

    except requests.exceptions.Timeout:
        print(f"   -> timeout: {url}")
        return ""
    except requests.exceptions.HTTPError as e:
        codigo = getattr(e.response, "status_code", "HTTP")
        print(f"   -> http {codigo}: {url}")
        return ""
    except requests.exceptions.SSLError:
        print(f"   -> ssl: {url}")
        return ""
    except Exception as e:
        print(f"   -> erro ao ler conteúdo: {url} | {e}")
        return ""

# =========================
# REGRAS
# =========================

def verificar_palavras(texto: str):
    if contem_algum(texto, BLOQUEIOS_CONTEUDO):
        return []

    encontrados = []
    texto_norm = normalizar(texto)
    for palavra in PALAVRAS_CHAVE:
        if normalizar(palavra) in texto_norm:
            encontrados.append(palavra)

    vistos = set()
    resultado = []
    for p in encontrados:
        k = normalizar(p)
        if k not in vistos:
            vistos.add(k)
            resultado.append(p)
    return resultado

def formatar_cnpj(cnpj_limpo: str) -> str:
    """Converte CNPJ limpo (14 dígitos) para formato XX.XXX.XXX/XXXX-XX."""
    c = cnpj_limpo.zfill(14)
    return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:14]}"


def encontrar_clientes_no_texto(texto: str, clientes: list[dict], debug: bool = False, apenas_nome_ou_cnpj: bool = False):
    """
    Busca clientes no texto usando SOMENTE o CNPJ.
    Nome e alias NÃO são usados — evita falsos positivos como
    "Nações Unidas" batendo em "Conferência das Nações Unidas",
    "Pinheiros" batendo em "SP Pinheiros Empreendimentos", etc.
    """
    import re as _re

    texto_original_lower = texto.lower()
    texto_so_digitos = "".join(ch for ch in texto if ch.isdigit())

    encontrados = []

    for cliente in clientes:
        cnpj_limpo = normalizar_cnpj(cliente.get("cnpj", ""))
        if not cnpj_limpo or len(cnpj_limpo) != 14:
            continue  # cliente sem CNPJ válido — ignora

        cnpj_formatado = formatar_cnpj(cnpj_limpo)

        # Busca CNPJ formatado (XX.XXX.XXX/XXXX-XX) — forma como aparece no DOE
        achou = cnpj_formatado.lower() in texto_original_lower

        # Fallback: CNPJ só com dígitos, com delimitadores para não pegar substrings
        if not achou:
            padrao_cnpj = r'(?<!\d)' + cnpj_limpo + r'(?!\d)'
            achou = bool(_re.search(padrao_cnpj, texto_so_digitos))

        if achou:
            if debug:
                print(f"   [MATCH] {cliente.get('nome','')} — cnpj: {cnpj_formatado}")
            encontrados.append(cliente.get("nome", ""))

    return encontrados

def eh_item_regulatorio_relevante(titulo: str, link: str, conteudo: str):
    texto_total = f"{titulo} {link} {conteudo}"
    palavras = verificar_palavras(texto_total)

    if not palavras:
        return False, []
    if eh_pagina_de_secao(titulo, link, conteudo):
        return False, []
    if eh_tema_bloqueado(titulo, link, conteudo):
        return False, []
    if not tem_indicador_publicacao(titulo, link, conteudo):
        return False, []
    if not tem_palavra_forte(texto_total):
        return False, []

    return True, palavras

# =========================
# EXCEL
# =========================

def limpar_regulatorios_doe(data: str = None):
    """Remove registros tipo='regulatorio' do DOE-SP do banco (eram falsos positivos)."""
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    if data:
        c.execute(
            "DELETE FROM itens WHERE tipo = 'regulatorio' AND orgao LIKE 'DOE-SP%' AND digest_date = ?",
            (data,)
        )
    else:
        c.execute("DELETE FROM itens WHERE tipo = 'regulatorio' AND orgao LIKE 'DOE-SP%'")
    removed = c.rowcount
    conn.commit()
    conn.close()
    if removed:
        print(f"🧹 Removidos {removed} registros regulatorio do DOE-SP do banco")


def atualizar_excel():
    conn = sqlite3.connect(DB_PATH)
    df = pd.read_sql_query("""
        SELECT tipo, orgao, titulo, link, palavras, clientes, resumo, data_publicacao, data_coleta, digest_date
        FROM itens
        WHERE digest_date = ?
        AND NOT (tipo = 'regulatorio' AND orgao LIKE 'DOE-SP%')
        ORDER BY tipo, orgao, data_coleta DESC
    """, conn, params=(hoje_str(),))
    conn.close()

    try:
        with pd.ExcelWriter(EXCEL_PATH, engine="openpyxl") as writer:
            if df.empty:
                pd.DataFrame(columns=[
                    "tipo", "orgao", "titulo", "link", "palavras", "clientes",
                    "resumo", "data_publicacao", "data_coleta", "digest_date"
                ]).to_excel(writer, sheet_name="Novidades_do_Dia", index=False)
            else:
                df.to_excel(writer, sheet_name="Novidades_do_Dia", index=False)

        print(f"✅ Excel atualizado: {EXCEL_PATH}")

    except PermissionError:
        timestamp = agora().strftime("%Y%m%d_%H%M%S")
        excel_fallback = EXCEL_PATH.replace(".xlsx", f"_{timestamp}.xlsx")

        with pd.ExcelWriter(excel_fallback, engine="openpyxl") as writer:
            if df.empty:
                pd.DataFrame(columns=[
                    "tipo", "orgao", "titulo", "link", "palavras", "clientes",
                    "resumo", "data_publicacao", "data_coleta", "digest_date"
                ]).to_excel(writer, sheet_name="Novidades_do_Dia", index=False)
            else:
                df.to_excel(writer, sheet_name="Novidades_do_Dia", index=False)

        print(f"⚠️ Arquivo original bloqueado. Excel salvo em: {excel_fallback}")

# =========================
# TEAMS
# =========================

def _lookup_fantasia(clientes: list[dict]) -> dict:
    """Retorna dicionário nome → fantasia a partir da lista de clientes."""
    resultado = {}
    for c in (clientes or []):
        nome = c.get("nome", "")
        if nome:
            resultado[nome] = c.get("fantasia") or nome
    return resultado


def _post_teams(payload: dict):
    """Envia payload JSON para o webhook do Teams."""
    resp = requests.post(
        TEAMS_WEBHOOK_URL,
        headers={"Content-Type": "application/json"},
        data=json.dumps(payload, ensure_ascii=False),
        timeout=REQUEST_TIMEOUT,
    )
    resp.raise_for_status()


def enviar_teams_resumo(itens_hoje, clientes=None, modo: str = "completo"):
    if not TEAMS_WEBHOOK_URL:
        print("   -> TEAMS_WEBHOOK_URL não configurado; envio ao Teams ignorado.")
        return

    fantasia_map = _lookup_fantasia(clientes)
    doe_clientes = [i for i in itens_hoje if i["tipo"] == "doe_cliente"]
    regulatorio  = [i for i in itens_hoje if i["tipo"] == "regulatorio"]
    data_fmt = datetime.strptime(hoje_str(), "%Y-%m-%d").strftime("%d/%m/%Y")

    # ── Modo: apenas fontes regulatórias ─────────────────────────────────────
    if modo == "fontes":
        if regulatorio:
            subtitulo = (
                "Para ciência de todos informo que, na data de hoje, "
                "foram identificadas publicações nos órgãos regulatórios:"
            )
            cor = "0076D7"
        else:
            subtitulo = (
                "Para ciência de todos informo que, na data de hoje, "
                "**não foram identificadas publicações** relevantes nos órgãos regulatórios."
            )
            cor = "28A745"

        secoes = [
            {
                "activityTitle": "**Prezados, bom dia!**",
                "activitySubtitle": f"Fontes Regulatórias — {data_fmt}",
                "text": subtitulo,
                "markdown": True,
            }
        ]
        if regulatorio:
            facts_reg = [
                {"name": item["orgao"], "value": item["titulo"]}
                for item in regulatorio[:15]
            ]
            secoes.append({
                "title": "📋 Publicações regulatórias",
                "facts": facts_reg,
                "markdown": True,
            })
        payload = {
            "@type":    "MessageCard",
            "@context": "http://schema.org/extensions",
            "themeColor": cor,
            "summary":  f"Radar Fontes Regulatórias — {data_fmt}",
            "sections": secoes,
        }
        _post_teams(payload)
        return

    # ── Modo: DOE (completo ou only-doe) ─────────────────────────────────────
    if doe_clientes:
        subtitulo = (
            "Para ciência de todos informo que, na data de hoje, "
            "foram publicados no Diário Oficial do Estado:"
        )
        cor = "0076D7"
    else:
        subtitulo = (
            "Para ciência de todos informo que, na data de hoje, "
            "**não foram identificadas publicações** no Diário Oficial do Estado "
            "relacionadas aos nossos clientes."
        )
        cor = "28A745"

    secoes = [
        {
            "activityTitle": "**Prezados, bom dia!**",
            "activitySubtitle": f"Diário Oficial — {data_fmt}" if modo == "doe" else f"Data: {data_fmt}",
            "text": subtitulo,
            "markdown": True,
        }
    ]

    # ── Uma seção por publicação DOE ──────────────────────────────────────────
    for item in doe_clientes:
        nomes = item.get("clientes") or []
        fantasias = list(dict.fromkeys(fantasia_map.get(n, n) for n in nomes if n))
        fantasia_str = ", ".join(fantasias) if fantasias else "—"

        processo = item.get("processo") or _extrair_processo_doe(
            item.get("link", ""), item.get("titulo", ""), item.get("resumo", "")
        )
        titulo_item = item.get("titulo", "")
        resumo_txt  = item.get("resumo", "")
        link_item   = item.get("link", "")

        titulo_secao = f"{fantasia_str} ({processo})" if processo else fantasia_str

        facts = [{"name": "Ato", "value": titulo_item}]
        vigencia = _extrair_vigencia(resumo_txt)
        if vigencia:
            facts.append({"name": "Vigência", "value": vigencia})
        if processo:
            facts.append({"name": "Processo", "value": processo})

        secao = {
            "title": titulo_secao,
            "facts": facts,
            "markdown": True,
        }
        if link_item:
            secao["potentialAction"] = [
                {
                    "@type": "OpenUri",
                    "name": "📄 Ver no DOE",
                    "targets": [{"os": "default", "uri": link_item}],
                }
            ]
        secoes.append(secao)

    # ── Seção de novidades regulatórias (só no modo completo) ─────────────────
    if modo == "completo" and regulatorio:
        facts_reg = [
            {"name": item["orgao"], "value": item["titulo"]}
            for item in regulatorio[:10]
        ]
        secoes.append({
            "title": "📋 Novidades regulatórias",
            "facts": facts_reg,
            "markdown": True,
        })

    payload = {
        "@type":    "MessageCard",
        "@context": "http://schema.org/extensions",
        "themeColor": cor,
        "summary":  f"Radar Regulatório — {data_fmt}",
        "sections": secoes,
    }
    _post_teams(payload)


def enviar_teams_erro(mensagem_erro: str):
    """Envia notificação de erro crítico para o Teams."""
    if not TEAMS_WEBHOOK_URL:
        return
    try:
        data_fmt = datetime.strptime(hoje_str(), "%Y-%m-%d").strftime("%d/%m/%Y")
        payload = {
            "@type":    "MessageCard",
            "@context": "http://schema.org/extensions",
            "themeColor": "FF0000",
            "summary":  "Radar Regulatório — ERRO",
            "sections": [
                {
                    "activityTitle":    "⚠️ Erro crítico no Radar Regulatório",
                    "activitySubtitle": f"Data: {data_fmt}",
                    "text": f"```\n{mensagem_erro[:1200]}\n```",
                    "markdown": True,
                }
            ],
        }
        _post_teams(payload)
    except Exception:
        pass  # Não propaga erro dentro do handler de erro


def enviar_teams_resumo_semanal(clientes=None):
    """Envia resumo consolidado da semana toda segunda-feira."""
    if not TEAMS_WEBHOOK_URL:
        return

    hoje = date.today()
    if hoje.weekday() != 0:   # 0 = segunda-feira
        return

    ano_semana = hoje.strftime("%Y-W%W")
    chave = f"digest_semanal_{ano_semana}"
    if get_config(chave):
        print("Resumo semanal desta semana ja foi enviado.")
        return

    from datetime import timedelta
    from collections import Counter

    data_inicio = (hoje - timedelta(days=7)).strftime("%Y-%m-%d")
    data_fim    = hoje.strftime("%Y-%m-%d")

    conn = sqlite3.connect(DB_PATH)
    df = pd.read_sql_query("""
        SELECT tipo, clientes, digest_date, titulo, link, processo
        FROM itens
        WHERE digest_date >= ? AND digest_date < ?
        AND tipo = 'doe_cliente'
        ORDER BY digest_date, clientes
    """, conn, params=(data_inicio, data_fim))
    conn.close()

    fantasia_map = _lookup_fantasia(clientes)
    data_ini_fmt = (hoje - timedelta(days=7)).strftime("%d/%m/%Y")
    data_fim_fmt = (hoje - timedelta(days=1)).strftime("%d/%m/%Y")

    if df.empty:
        secoes = [
            {
                "activityTitle": f"**Resumo Semanal — {data_ini_fmt} a {data_fim_fmt}**",
                "text": (
                    "Nenhuma publicação identificada no Diário Oficial do Estado "
                    "relacionada aos nossos clientes na semana."
                ),
                "markdown": True,
            }
        ]
    else:
        contagem: Counter = Counter()
        for _, row in df.iterrows():
            nomes = [n.strip() for n in str(row["clientes"] or "").split(",") if n.strip()]
            for nome in nomes:
                contagem[fantasia_map.get(nome, nome)] += 1

        facts = [
            {"name": fantasia, "value": f"{qtd} publicação(ões)"}
            for fantasia, qtd in contagem.most_common()
        ]
        secoes = [
            {
                "activityTitle": f"**Resumo Semanal — {data_ini_fmt} a {data_fim_fmt}**",
                "text": (
                    f"Total de publicações no DOE com clientes identificados: **{len(df)}**"
                ),
                "markdown": True,
            },
            {
                "title": "Publicações por cliente",
                "facts": facts,
                "markdown": True,
            },
        ]

    payload = {
        "@type":    "MessageCard",
        "@context": "http://schema.org/extensions",
        "themeColor": "6F42C1",
        "summary":  f"Radar Regulatório — Resumo Semanal {data_ini_fmt} a {data_fim_fmt}",
        "sections": secoes,
    }
    _post_teams(payload)
    set_config(chave, "1")
    print(f"Resumo semanal enviado ao Teams ({data_ini_fmt} a {data_fim_fmt}).")

# =========================
# PROCESSAMENTO
# =========================

def processar_fontes_regulatorias():
    total_novos = 0

    for fonte in FONTES:
        print(f"🔎 Verificando: {fonte['orgao']}")
        itens = buscar_links(fonte["url"])
        print(f"   -> {len(itens)} links encontrados")

        novos = 0
        for titulo, link in itens:
            if ja_existe(link, titulo):
                continue
            if contem_algum(titulo, BLOQUEIOS_TITULO):
                continue

            conteudo = buscar_conteudo_pagina(link)
            if conteudo and contem_algum(conteudo, BLOQUEIOS_CONTEUDO):
                continue

            ok, palavras = eh_item_regulatorio_relevante(titulo, link, conteudo)
            if not ok:
                continue

            salvar_item({
                "tipo": "regulatorio",
                "orgao": fonte["orgao"],
                "titulo": titulo,
                "link": link,
                "palavras": palavras,
                "clientes": [],
                "resumo": limitar_texto(conteudo, 1000) if conteudo else "",
                "data_publicacao": "",
                "data_coleta": agora().isoformat(timespec="seconds"),
                "digest_date": hoje_str(),
            })
            novos += 1
            total_novos += 1
            print(f"⚠️ NOVO REGULATÓRIO: {titulo}")

        print(f"   -> {novos} novos em {fonte['orgao']}")

    return total_novos

def buscar_conteudo_doe_playwright(url: str) -> str:
    """
    Lê o conteúdo de uma página do DOE-SP usando Playwright.
    Necessário porque o conteúdo dos atos é renderizado via JavaScript
    e não fica disponível no HTML estático lido pelo requests/BeautifulSoup.
    """
    if host_bloqueado(url):
        return ""
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page(
                user_agent=(
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/120.0.0.0 Safari/537.36"
                )
            )
            try:
                page.goto(url, wait_until="networkidle", timeout=30000)
                page.wait_for_timeout(2000)
                # Pega todo o texto visível da página
                texto = page.evaluate("""
                    () => {
                        // Remove scripts e estilos
                        document.querySelectorAll('script,style,noscript').forEach(e => e.remove());
                        return document.body ? document.body.innerText : '';
                    }
                """)
                return limitar_texto(" ".join((texto or "").split()), 25000)
            finally:
                browser.close()
    except Exception as e:
        print(f"   -> erro Playwright ao ler conteúdo: {url} | {e}")
        # Fallback: tenta requests normal
        return buscar_conteudo_pagina(url)


def processar_doe(clientes: list[dict]):
    """
    Coleta atos da SP Águas no DOE-SP.

    Estratégia corrigida:
    - Busca via Playwright os links dos atos da SP Águas
    - Para CADA ato encontrado, lê o conteúdo completo da página via Playwright
      (necessário pois o texto é renderizado por JS)
    - Busca nomes/CNPJs de clientes dentro do conteúdo do ato
    - Salva o ato se encontrar qualquer cliente, OU salva como regulatório
      se contiver palavras-chave relevantes (outorga, portaria, etc.)
    """
    total_novos = 0
    vistos_execucao = set()

    # Limpa regulatórios antigos do DOE do banco (política: DOE só salva com cliente)
    limpar_regulatorios_doe(hoje_str())

    print("🔎 DOE-SP: coletando atos da SP Águas via Playwright")
    resultados_contextuais = buscar_publicacoes_spaguas_playwright()
    print(f"   -> {len(resultados_contextuais)} atos encontrados no DOE")

    for item in resultados_contextuais:
        titulo = item["titulo"]
        link = item["link"]
        termo_origem = item.get("termo_origem", "")
        titulo_busca = item.get("titulo_busca", titulo)

        if titulo_generico_doe(titulo):
            continue
        if link_interface_busca_doe(link):
            continue

        chave_local = (titulo_normalizado(titulo), link)
        if chave_local in vistos_execucao:
            continue
        vistos_execucao.add(chave_local)

        if ja_existe(link, titulo):
            print(f"   [já existe] {titulo[:60]}")
            continue

        # Lê conteúdo do ato — usa texto_pagina se já vier embutido,
        # senão lê via Playwright (necessário pois DOE usa JS)
        texto_embutido = item.get("texto_pagina", "")
        if texto_embutido:
            conteudo = texto_embutido
            print(f"   📄 Usando texto embutido da página ({len(conteudo)} chars)")
        else:
            print(f"   📄 Lendo: {titulo[:70]}")
            conteudo = buscar_conteudo_doe_playwright(link)

        # O caminho hierárquico (ex: "Atos Normativos > SECRETARIA DE MEIO AMBIENTE > SP Águas")
        # vem no texto_pagina do item ANTES de ser sobrescrito pelo Playwright
        caminho_original = item.get("texto_pagina", "")

        # Determina se este ato é da SP Águas / SEMIL pelo caminho hierárquico
        # e pelo link (que contém "secretaria-de-meio-ambiente" nos atos da SEMIL)
        is_spaguas = (
            _link_relevante_spaguas(caminho_original)
            or _link_relevante_spaguas(titulo)
            or "secretaria-de-meio-ambiente" in link.lower()
            or "sp-aguas" in link.lower()
            or "sp-aguas" in titulo.lower()
        )

        texto_match = f"{titulo_busca} {titulo} {termo_origem} {conteudo}"
        palavras = verificar_palavras(texto_match)

        # Busca clientes no texto disponível
        print(f"   🔍 Buscando clientes no texto ({len(texto_match)} chars) [spaguas={is_spaguas}]...")

        if is_spaguas:
            # Para atos da SP Águas: usa busca completa (nome + CNPJ + alias com contexto)
            clientes_encontrados = encontrar_clientes_no_texto(texto_match, clientes, debug=True)
        else:
            # Para outros atos: exige nome completo OU CNPJ — não aceita alias
            # (evita falsos positivos como "piracicaba" em portarias de educação)
            clientes_encontrados = encontrar_clientes_no_texto(
                texto_match, clientes, debug=True, apenas_nome_ou_cnpj=True
            )

        pub_id = item.get("pub_id", "")
        slug   = item.get("slug", "") or item.get("link", "")

        if is_spaguas and not clientes_encontrados:
            # Para atos da SP Águas: sempre busca o conteúdo via Playwright
            # O subTitle/caminho da API NÃO contém o CNPJ do requerente —
            # o texto integral (com "CPF/CNPJ 09.281.025/0001-85") só está
            # na página renderizada por JavaScript
            print(f"   🔎 SP Águas: lendo página completa via Playwright...")
            conteudo_completo = buscar_conteudo_doe_playwright(link)
            if conteudo_completo and len(conteudo_completo) > 200:
                texto_match = f"{titulo_busca} {titulo} {termo_origem} {conteudo_completo}"
                palavras = verificar_palavras(texto_match)
                clientes_encontrados = encontrar_clientes_no_texto(
                    texto_match, clientes, debug=True
                )
                conteudo = conteudo_completo
                print(f"   📄 Playwright: {len(conteudo_completo)} chars")
        elif not clientes_encontrados and len(conteudo) < 500 and (pub_id or slug):
            # Para outros atos com texto curto: tenta via slug/API
            print(f"   🔎 Buscando conteúdo (id={pub_id[:8] if pub_id else '?'}...)...")
            conteudo_completo = _doe_buscar_conteudo_artigo(pub_id, slug)
            if conteudo_completo and len(conteudo_completo) > len(conteudo):
                texto_match = f"{titulo_busca} {titulo} {termo_origem} {conteudo_completo}"
                palavras = verificar_palavras(texto_match)
                clientes_encontrados = encontrar_clientes_no_texto(
                    texto_match, clientes, debug=True, apenas_nome_ou_cnpj=True
                )
                conteudo = conteudo_completo

        # Com a política de CNPJ obrigatório, a busca por título não é usada
        # (títulos dos atos nunca contêm o CNPJ diretamente)

        if clientes_encontrados:
            # Extrai o número do processo do link/slug para salvar no banco
            processo_num = _extrair_processo_doe(link, titulo, "", slug)

            # Ato menciona cliente — salva como doe_cliente
            salvar_item({
                "tipo": "doe_cliente",
                "orgao": "DOE-SP / SP Águas",
                "titulo": titulo,
                "link": link,
                "palavras": palavras,
                "clientes": clientes_encontrados,
                "resumo": resumo_doe(conteudo, termo_origem, titulo_busca),
                "data_publicacao": "",
                "data_coleta": agora().isoformat(timespec="seconds"),
                "digest_date": hoje_str(),
                "processo": processo_num,
            })
            total_novos += 1
            print(f"   ⚠️ CLIENTE ENCONTRADO: {titulo[:60]} | {', '.join(clientes_encontrados[:3])}")

        else:
            print(f"   [sem cliente] {titulo[:60]}")

    print(f"\n   -> {total_novos} novos itens em DOE-SP")
    return total_novos

# =========================
# MAIN
# =========================

def _perguntar(pergunta: str, opcoes: list[str]) -> str:
    """Exibe uma pergunta com opções numeradas e retorna a escolha do usuário."""
    print(f"\n{pergunta}")
    for i, op in enumerate(opcoes, 1):
        print(f"  {i}. {op}")
    while True:
        resp = input("👉 Digite o número da opção: ").strip()
        if resp.isdigit() and 1 <= int(resp) <= len(opcoes):
            return opcoes[int(resp) - 1]
        print(f"   ⚠️  Digite um número entre 1 e {len(opcoes)}.")


def _perguntar_data() -> str:
    """Pergunta ao usuário qual data usar e retorna no formato YYYY-MM-DD."""
    hoje = date.today()

    # Monta lista com hoje + últimos 7 dias para facilitar
    opcoes_data = []
    for i in range(8):
        d = hoje - __import__("datetime").timedelta(days=i)
        label = d.strftime("%d/%m/%Y")
        if i == 0:
            label += "  (hoje)"
        elif i == 1:
            label += "  (ontem)"
        opcoes_data.append(label)
    opcoes_data.append("Digitar outra data manualmente")

    escolha = _perguntar("📅 Qual data deseja processar?", opcoes_data)

    if escolha == "Digitar outra data manualmente":
        while True:
            raw = input("👉 Digite a data no formato DD/MM/AAAA: ").strip()
            try:
                d = datetime.strptime(raw, "%d/%m/%Y")
                return d.strftime("%Y-%m-%d")
            except ValueError:
                print("   ⚠️  Formato inválido. Use DD/MM/AAAA (ex: 07/04/2026).")
    else:
        # Extrai só a data do label (ex: "07/04/2026  (ontem)" → "2026-04-07")
        data_raw = escolha.split()[0]
        return datetime.strptime(data_raw, "%d/%m/%Y").strftime("%Y-%m-%d")


def main(retry_doe: bool = False, only_doe: bool = False, only_fontes: bool = False):
    import traceback

    print("=" * 55)
    if retry_doe:
        print("       RADAR REGULATÓRIO — RETRY DOE (09:00)")
    elif only_doe:
        print("       RADAR DOE — INICIALIZAÇÃO (08:00)")
    elif only_fontes:
        print("       RADAR FONTES REGULATÓRIAS — INICIALIZAÇÃO (08:00)")
    else:
        print("       RADAR REGULATÓRIO — INICIALIZAÇÃO (08:00)")
    print("=" * 55)

    global _DATA_REF
    _DATA_REF = date.today().strftime("%Y-%m-%d")

    criar_banco()
    clientes = carregar_clientes()

    print(f"Data de referência : {hoje_str()}")
    print(f"Clientes carregados: {len(clientes)}")

    global DOE_SUMARIO_URL
    DOE_SUMARIO_URL = (
        f"https://www.doe.sp.gov.br/sumario"
        f"?journalName=Executivo"
        f"&rootSectionName=Atos+Normativos"
        f"&date={hoje_str()}"
    )
    print(f"URL DOE            : {DOE_SUMARIO_URL}")
    print("=" * 55 + "\n")

    # Encerra em fins de semana (sabado=5, domingo=6)
    if date.today().weekday() >= 5:
        print("Fim de semana — execucao ignorada.")
        return

    # Determina o modo para uso em digest keys e mensagens
    if retry_doe:
        modo_str = "retry-doe"
        modo_teams = "doe"
    elif only_doe:
        modo_str = "only-doe"
        modo_teams = "doe"
    elif only_fontes:
        modo_str = "only-fontes"
        modo_teams = "fontes"
    else:
        modo_str = "principal"
        modo_teams = "completo"

    try:
        # ── Modo retry DOE ────────────────────────────────────────────────────
        if retry_doe:
            conn = sqlite3.connect(DB_PATH)
            count_doe = conn.execute(
                "SELECT COUNT(*) FROM itens WHERE tipo='doe_cliente' AND digest_date=?",
                (hoje_str(),)
            ).fetchone()[0]
            conn.close()

            if count_doe > 0:
                print(f"Retry DOE: {count_doe} ato(s) ja encontrados hoje — nada a fazer.")
                return

            print("Retry DOE: nenhum ato DOE encontrado as 08:00 — re-processando DOE...")

        # ── Processamento ─────────────────────────────────────────────────────
        total_novos = 0

        # Fontes regulatórias (pula em modo DOE ou retry)
        if not retry_doe and not only_doe:
            total_novos += processar_fontes_regulatorias()

        # DOE (pula em modo only-fontes)
        if not only_fontes:
            total_novos += processar_doe(clientes)

        try:
            atualizar_excel()
        except Exception as e:
            print(f"Falha ao atualizar Excel: {e}")

        # Filtra itens do dia conforme o modo
        itens_todos = itens_do_dia()
        if only_doe or retry_doe:
            itens_hoje = [i for i in itens_todos if i["tipo"] == "doe_cliente"]
        elif only_fontes:
            itens_hoje = [i for i in itens_todos if i["tipo"] == "regulatorio"]
        else:
            itens_hoje = itens_todos

        print(f"\n{'=' * 55}")
        print(f"Itens encontrados para {hoje_str()}: {len(itens_hoje)}")
        print("=" * 55)
        for i in itens_hoje:
            clientes_str = ", ".join(i["clientes"]) if i["clientes"] else "—"
            print(f"  [{i['tipo']}] {i['orgao']}")
            print(f"         {i['titulo'][:75]}")
            print(f"         clientes: {clientes_str}\n")

        # ── Envio ao Teams ────────────────────────────────────────────────────
        chave_digest = f"digest_{modo_str}_{hoje_str()}"
        doe_hoje = [i for i in itens_hoje if i["tipo"] == "doe_cliente"]

        if retry_doe:
            if doe_hoje:
                try:
                    enviar_teams_resumo(itens_hoje, clientes, modo=modo_teams)
                    set_config(chave_digest, "1")
                    print(f"Retry DOE: {len(doe_hoje)} ato(s) encontrado(s) — resumo enviado ao Teams.")
                except Exception as e:
                    print(f"Falha ao re-enviar resumo ao Teams: {e}")
            else:
                print("Retry DOE: DOE ainda sem publicacoes relevantes — sem re-envio.")
        else:
            if get_config(chave_digest):
                print("O resumo desta data ja foi enviado ao Teams anteriormente.")
            else:
                try:
                    enviar_teams_resumo(itens_hoje, clientes, modo=modo_teams)
                    set_config(chave_digest, "1")
                    print(f"Resumo diario ({modo_str}) enviado ao Teams.")
                except Exception as e:
                    print(f"Falha ao enviar resumo diario ao Teams: {e}")

            # Resumo semanal toda segunda-feira (apenas no modo completo ou only-doe)
            if not only_fontes:
                try:
                    enviar_teams_resumo_semanal(clientes)
                except Exception as e:
                    print(f"Falha ao enviar resumo semanal: {e}")

        print(f"\nExecucao finalizada. Total de novos: {total_novos}")

    except Exception as e:
        erro_completo = traceback.format_exc()
        print(f"\nERRO CRITICO:\n{erro_completo}")
        try:
            enviar_teams_erro(
                f"Erro na execucao de {hoje_str()} ({modo_str}):\n{e}\n\n{erro_completo[:800]}"
            )
        except Exception:
            pass
        raise


if __name__ == "__main__":
    import sys
    _args = sys.argv[1:]
    main(
        retry_doe="--retry-doe" in _args,
        only_doe="--only-doe" in _args,
        only_fontes="--only-fontes" in _args,
    )
