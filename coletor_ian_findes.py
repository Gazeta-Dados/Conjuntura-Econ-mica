import os
import re
import csv
import json
import hashlib
import asyncio
import unicodedata
from io import BytesIO
from datetime import datetime
from urllib.parse import urljoin, urlparse, parse_qs, unquote

import requests
import openpyxl
from bs4 import BeautifulSoup

try:
    import pdfplumber
    TEM_PDFPLUMBER = True
except ImportError:
    TEM_PDFPLUMBER = False

try:
    from pypdf import PdfReader
    TEM_PYPDF = True
except ImportError:
    TEM_PYPDF = False

try:
    from playwright.async_api import async_playwright
    TEM_PLAYWRIGHT = True
except ImportError:
    TEM_PLAYWRIGHT = False

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "atualizar")  # 'atualizar' ou 'apenas_tabular'

URL_PAGINA_IAN = "https://observatoriofindes.com.br/ian/"
URL_SHAREPOINT_XLSX = (
    "https://sesisenaies-my.sharepoint.com/:x:/g/personal/"
    "gidap_observatorio_findes_org_br/cQr35FjjB3SvQLE7J0qSSJqqEgUD9CYGfvd43WoG86GFYGhBug"
)
URL_SHAREPOINT_PDF = (
    "https://sesisenaies-my.sharepoint.com/personal/gidap_observatorio_findes_org_br/"
    "_layouts/15/onedrive.aspx?id=%2Fpersonal%2Fgidap%5Fobservatorio%5Ffindes%5Forg%5Fbr%2F"
    "Documents%2FBases%20do%20dashboard%20IAN%5FES%2FREFERENCIAL%2DTEORICO%5F2026%2Epdf"
    "&parent=%2Fpersonal%2Fgidap%5Fobservatorio%5Ffindes%5Forg%5Fbr%2FDocuments%2F"
    "Bases%20do%20dashboard%20IAN%5FES&share=cQoKdHXJZGHeQqDh8ECL7CFpEgUDP4NAxQLRcpew68%5Fa9nYAmQ"
)

PASTA_DADOS = "dados"
os.makedirs(PASTA_DADOS, exist_ok=True)

ARQUIVO_BRUTO = os.path.join(PASTA_DADOS, "ian_findes_bruto.json")
ARQUIVO_TABULAR_JSON = os.path.join(PASTA_DADOS, "ian_findes_tabular.json")
ARQUIVO_TABULAR_CSV = os.path.join(PASTA_DADOS, "ian_findes_tabular.csv")

# Visões derivadas prontas para análise
ARQUIVO_MUNICIPIOS_JSON = os.path.join(PASTA_DADOS, "ian_findes_municipios_clusters.json")
ARQUIVO_MUNICIPIOS_CSV = os.path.join(PASTA_DADOS, "ian_findes_municipios_clusters.csv")
ARQUIVO_METODOLOGIA_JSON = os.path.join(PASTA_DADOS, "ian_findes_clusters_metodologia.json")
ARQUIVO_METODOLOGIA_CSV = os.path.join(PASTA_DADOS, "ian_findes_clusters_metodologia.csv")

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
}

MUNICIPIOS_ES_IBGE = [
    ("3200102", "Afonso Cláudio"), ("3200169", "Água Doce do Norte"), ("3200136", "Águia Branca"),
    ("3200201", "Alegre"), ("3200300", "Alfredo Chaves"), ("3200359", "Alto Rio Novo"),
    ("3200409", "Anchieta"), ("3200508", "Apiacá"), ("3200607", "Aracruz"),
    ("3200706", "Atílio Vivácqua"), ("3200805", "Baixo Guandu"), ("3200904", "Barra de São Francisco"),
    ("3201001", "Boa Esperança"), ("3201100", "Bom Jesus do Norte"), ("3201159", "Brejetuba"),
    ("3201209", "Cachoeiro de Itapemirim"), ("3201308", "Cariacica"), ("3201407", "Castelo"),
    ("3201506", "Colatina"), ("3201605", "Conceição da Barra"), ("3201704", "Conceição do Castelo"),
    ("3201803", "Divino de São Lourenço"), ("3201902", "Domingos Martins"), ("3202009", "Dores do Rio Preto"),
    ("3202108", "Ecoporanga"), ("3202207", "Fundão"), ("3202256", "Governador Lindenberg"),
    ("3202306", "Guaçuí"), ("3202405", "Guarapari"), ("3202454", "Ibatiba"),
    ("3202504", "Ibiraçu"), ("3202553", "Ibitirama"), ("3202603", "Iconha"),
    ("3202652", "Irupi"), ("3202702", "Itaguaçu"), ("3202801", "Itapemirim"),
    ("3202900", "Itarana"), ("3203007", "Iúna"), ("3203056", "Jaguaré"),
    ("3203106", "Jerônimo Monteiro"), ("3203130", "João Neiva"), ("3203163", "Laranja da Terra"),
    ("3203205", "Linhares"), ("3203304", "Mantenópolis"), ("3203320", "Marataízes"),
    ("3203346", "Marechal Floriano"), ("3203353", "Marilândia"), ("3203403", "Mimoso do Sul"),
    ("3203502", "Montanha"), ("3203601", "Mucurici"), ("3203700", "Muniz Freire"),
    ("3203809", "Muqui"), ("3203908", "Nova Venécia"), ("3204005", "Pancas"),
    ("3204054", "Pedro Canário"), ("3204104", "Pinheiros"), ("3204203", "Piúma"),
    ("3204252", "Ponto Belo"), ("3204302", "Presidente Kennedy"), ("3204351", "Rio Bananal"),
    ("3204401", "Rio Novo do Sul"), ("3204500", "Santa Leopoldina"), ("3204559", "Santa Maria de Jetibá"),
    ("3204609", "Santa Teresa"), ("3204658", "São Domingos do Norte"), ("3204708", "São Gabriel da Palha"),
    ("3204807", "São José do Calçado"), ("3204906", "São Mateus"), ("3204955", "São Roque do Canaã"),
    ("3205002", "Serra"), ("3205010", "Sooretama"), ("3205036", "Vargem Alta"),
    ("3205069", "Venda Nova do Imigrante"), ("3205101", "Viana"), ("3205150", "Vila Pavão"),
    ("3205176", "Vila Valério"), ("3205200", "Vila Velha"), ("3205309", "Vitória"),
]

GUIAS_IGNORADAS = {"capa", "sumario", "sumário", "notas", "apresentacao", "apresentação"}


def limpar_texto(txt):
    if txt is None:
        return ""
    return re.sub(r"\s+", " ", str(txt)).strip()


def normalizar_chave(txt):
    sem_acento = "".join(
        c for c in unicodedata.normalize("NFD", str(txt or ""))
        if unicodedata.category(c) != "Mn"
    )
    return re.sub(r"\s+", " ", sem_acento).strip().lower()


MAPA_MUN_IBGE = {normalizar_chave(nome): (cod, nome) for cod, nome in MUNICIPIOS_ES_IBGE}
MAPA_COD_IBGE = {cod: nome for cod, nome in MUNICIPIOS_ES_IBGE}


def normalizar_numero(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 6)
    s = limpar_texto(val)
    if not s or s.lower() in ("-", "–", "—", "n/d", "na", "nan", "null", "none", "..."):
        return None
    negativo = False
    s_limpo = re.sub(r"[R$\s%p.p.]", "", s, flags=re.I)
    if re.fullmatch(r"\([\d.,]+\)", s_limpo):
        negativo = True
        s_limpo = s_limpo[1:-1]
    if "," in s_limpo and "." in s_limpo:
        s_limpo = s_limpo.replace(".", "").replace(",", ".")
    elif "," in s_limpo:
        s_limpo = s_limpo.replace(",", ".")
    try:
        num = float(s_limpo)
        if negativo:
            num = -abs(num)
        return round(num, 6)
    except ValueError:
        return None


def carregar_json(caminho, padrao):
    if os.path.exists(caminho):
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            print(f"   [AVISO] Falha ao ler {caminho}: {e}")
    return padrao


def salvar_json(caminho, dados):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def salvar_csv(caminho, registros, colunas_preferenciais=None):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    colunas = list(colunas_preferenciais) if colunas_preferenciais else []
    for r in registros:
        for k in r.keys():
            if k not in colunas:
                colunas.append(k)
    if not colunas:
        return
    with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=colunas, delimiter=",", extrasaction="ignore")
        writer.writeheader()
        for r in registros:
            writer.writerow({k: ("" if r.get(k) is None else r.get(k)) for k in colunas})


def gerar_urls_download_sharepoint(url):
    """Gera variações de URL de download direto para links públicos do SharePoint / OneDrive for Business."""
    urls_tentativa = []
    parsed = urlparse(url)
    qs = parse_qs(parsed.query)

    # Caso 1: URL do tipo onedrive.aspx?id=/personal/.../arquivo.pdf
    if "id" in qs and qs["id"]:
        doc_path = unquote(qs["id"][0])
        base_host = f"{parsed.scheme}://{parsed.netloc}"
        # Endpoint download.aspx do SharePoint
        personal_match = re.match(r"^(/personal/[^/]+)", doc_path)
        if personal_match:
            site_prefix = personal_match.group(1)
            urls_tentativa.append(f"{base_host}{site_prefix}/_layouts/15/download.aspx?SourceUrl={doc_path}")
        urls_tentativa.append(f"{base_host}{doc_path}")

    # Caso 2: Link de compartilhamento curto (/:x:/g/personal/...)
    if "download=1" not in url:
        sep = "&" if "?" in url else "?"
        urls_tentativa.append(f"{url}{sep}download=1")
    urls_tentativa.append(url)

    # Remove duplicadas preservando ordem
    unicas = []
    for u in urls_tentativa:
        if u not in unicas:
            unicas.append(u)
    return unicas


def validar_bytes_arquivo(conteudo, tipo_esperado):
    if not conteudo or len(conteudo) < 512:
        return False
    if tipo_esperado == "xlsx":
        return conteudo[:4] == b"PK\x03\x04" or conteudo[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    if tipo_esperado == "pdf":
        return b"%PDF" in conteudo[:1024]
    return False


async def baixar_sharepoint_com_fallback(url, tipo_esperado):
    """Tenta baixar o arquivo do SharePoint via requests (com sessão/cookies) e faz fallback via Playwright."""
    sess = requests.Session()
    sess.headers.update(HEADERS_HTTP)

    for candidato in gerar_urls_download_sharepoint(url):
        try:
            resp = sess.get(candidato, allow_redirects=True, timeout=60)
            if resp.status_code == 200 and validar_bytes_arquivo(resp.content, tipo_esperado):
                print(f"   [OK HTTP] Baixado ({len(resp.content)} bytes) via {candidato[:95]}...")
                return resp.content, candidato
        except Exception as e:
            print(f"   [AVISO HTTP] Falha em {candidato[:80]}: {e}")

    if not TEM_PLAYWRIGHT:
        return None, ""

    print(f"   [PLAYWRIGHT] Abrindo SharePoint para capturar download ({tipo_esperado})...")
    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--disable-blink-features=AutomationControlled", "--no-sandbox", "--disable-dev-shm-usage"],
        )
        context = await browser.new_context(
            accept_downloads=True,
            viewport={"width": 1366, "height": 900},
            locale="pt-BR",
            user_agent=HEADERS_HTTP["User-Agent"],
        )
        page = await context.new_page()
        conteudo_capturado = None
        url_final = url

        try:
            # Tenta interceptar o download disparado automaticamente ou por botão "Baixar"
            for candidato in gerar_urls_download_sharepoint(url):
                try:
                    async with page.expect_download(timeout=15000) as dl_info:
                        await page.goto(candidato, wait_until="domcontentloaded", timeout=45000)
                    download = await dl_info.value
                    tmp_path = await download.path()
                    if tmp_path and os.path.exists(tmp_path):
                        with open(tmp_path, "rb") as f:
                            dados = f.read()
                        if validar_bytes_arquivo(dados, tipo_esperado):
                            conteudo_capturado = dados
                            url_final = download.url or candidato
                            break
                except Exception:
                    pass

            if conteudo_capturado is None:
                await page.goto(url, wait_until="domcontentloaded", timeout=60000)
                await asyncio.sleep(5.0)
                # Procura botão Baixar / Download na barra do SharePoint/OneDrive
                seletores_btn = [
                    'button[name="Baixar"]',
                    'button[name="Download"]',
                    'button[aria-label*="Baixar"]',
                    'button[aria-label*="Download"]',
                    'button:has-text("Baixar")',
                    'button:has-text("Download")',
                ]
                for sel in seletores_btn:
                    btn = page.locator(sel).first
                    if await btn.count() > 0:
                        try:
                            async with page.expect_download(timeout=20000) as dl_info:
                                await btn.click()
                            download = await dl_info.value
                            tmp_path = await download.path()
                            if tmp_path and os.path.exists(tmp_path):
                                with open(tmp_path, "rb") as f:
                                    dados = f.read()
                                if validar_bytes_arquivo(dados, tipo_esperado):
                                    conteudo_capturado = dados
                                    url_final = download.url or url
                                    break
                        except Exception:
        # Mapeia colunas-chave se a guia tiver estrutura relacional (município, cluster, microrregião, ano, eixo, categoria, indicador, nota/valor e rankings)
        col_mun = next((j for j, c in enumerate(cab_norm) if any(k in c for k in ("municipio", "cidade", "nome_mun"))), None)
        col_cod = next((j for j, c in enumerate(cab_norm) if any(k in c for k in ("cod_ibge", "codigo_ibge", "ibge", "cod_mun"))), None)
        col_cluster = next((j for j, c in enumerate(cab_norm) if "cluster" in c or "agrupamento" in c), None)
        col_micro = next((j for j, c in enumerate(cab_norm) if "microrreg" in c or "regiao" in c), None)
        col_ano = next((j for j, c in enumerate(cab_norm) if c == "ano" or "edicao" in c), None)
        col_eixo = next((j for j, c in enumerate(cab_norm) if "eixo" in c), None)
        col_cat = next((j for j, c in enumerate(cab_norm) if "categoria" in c or "dimensao" in c), None)
        col_ind = next((j for j, c in enumerate(cab_norm) if "indicador" in c or "variavel" in c), None)
        col_nota = next((j for j, c in enumerate(cab_norm) if c in ("nota", "valor", "indice", "ian", "score", "pontuacao", "resultado")), None)

        # Colunas específicas de posição/ranking (estado, cluster, regional/microrregional e genérica)
        col_rank_est = next((j for j, c in enumerate(cab_norm) if ("rank" in c or "posic" in c or "classif" in c) and any(k in c for k in ("estad", "geral", "es", "total"))), None)
        col_rank_cl = next((j for j, c in enumerate(cab_norm) if ("rank" in c or "posic" in c or "classif" in c) and ("cluster" in c or "grupo" in c)), None)
        col_rank_reg = next((j for j, c in enumerate(cab_norm) if ("rank" in c or "posic" in c or "classif" in c) and ("regi" in c or "micro" in c)), None)
        col_rank = next((j for j, c in enumerate(cab_norm) if ("rank" in c or "posic" in c or "classif" in c) and j not in (col_rank_est, col_rank_cl, col_rank_reg)), None)

        for r_idx in range(idx_cab + 1, len(linhas)):
            row = linhas[r_idx]
            if not any(limpar_texto(c) for c in row):
                continue

            # Identifica município na linha
            cod_ibge, nome_mun = None, ""
            if col_cod is not None and col_cod < len(row):
                cod_ibge, nome_mun = identificar_municipio_es(row[col_cod])
            if not cod_ibge and col_mun is not None and col_mun < len(row):
                cod_ibge, nome_mun = identificar_municipio_es(row[col_mun])
            if not cod_ibge:
                for cel in row[:4]:
                    cod_ibge, nome_mun = identificar_municipio_es(cel)
                    if cod_ibge:
                        break

            cluster_val = limpar_texto(row[col_cluster]) if (col_cluster is not None and col_cluster < len(row)) else ""
            if not cluster_val:
                for cel in row:
                    s_cel = limpar_texto(cel)
                    if re.match(r"^cluster\s*\d+", normalizar_chave(s_cel)):
                        cluster_val = s_cel
                        break

            micro_val = limpar_texto(row[col_micro]) if (col_micro is not None and col_micro < len(row)) else ""

            ano_val = None
            if col_ano is not None and col_ano < len(row):
                n_ano = normalizar_numero(row[col_ano])
                if n_ano and 2015 <= int(n_ano) <= 2050:
                    ano_val = int(n_ano)

            eixo_val = limpar_texto(row[col_eixo]) if (col_eixo is not None and col_eixo < len(row)) else ""
            cat_val = limpar_texto(row[col_cat]) if (col_cat is not None and col_cat < len(row)) else ""
            ind_val = limpar_texto(row[col_ind]) if (col_ind is not None and col_ind < len(row)) else ""

            def ler_rank_col(idx_c):
                if idx_c is not None and idx_c < len(row):
                    v = normalizar_numero(row[idx_c])
                    return int(round(v)) if v is not None else None
                return None

            rank_est_val = ler_rank_col(col_rank_est)
            rank_cl_val = ler_rank_col(col_rank_cl)
            rank_reg_val = ler_rank_col(col_rank_reg)
            rank_gen_val = ler_rank_col(col_rank)

            # Infere o tipo de ranking caso exista apenas uma coluna genérica de ranking na guia
            if rank_gen_val is not None:
                ctx_guia = normalizar_chave(nome_guia)
                if "cluster" in ctx_guia and rank_cl_val is None:
                    rank_cl_val = rank_gen_val
                elif ("regi" in ctx_guia or "micro" in ctx_guia) and rank_reg_val is None:
                    rank_reg_val = rank_gen_val
                elif rank_est_val is None:
                    rank_est_val = rank_gen_val

            def obter_item_municipio(cod_m, nom_m, ano_m):
                m_item = mapa_municipios.setdefault(
                    (cod_m, ano_m),
                    {
                        "codigo_ibge": cod_m,
                        "municipio": nom_m,
                        "microrregiao": micro_val,
                        "cluster": cluster_val,
                        "ano": ano_m,
                        "ian_geral": None,
                        "ranking_estado": None,
                        "ranking_cluster": None,
                        "ranking_regional": None,
                        "eixo_infraestrutura": None,
                        "ranking_eixo_infraestrutura": None,
                        "eixo_potencial_mercado": None,
                        "ranking_eixo_potencial_mercado": None,
                        "eixo_capital_humano": None,
                        "ranking_eixo_capital_humano": None,
                        "eixo_gestao_publica": None,
                        "ranking_eixo_gestao_publica": None,
                    },
                )
                if cluster_val and not m_item["cluster"]:
                    m_item["cluster"] = cluster_val
                if micro_val and not m_item["microrregiao"]:
                    m_item["microrregiao"] = micro_val
                return m_item

            # Caso A: Tabela longa (já tem coluna explícita de indicador/nota)
            if col_nota is not None and col_nota < len(row):
                val_num = normalizar_numero(row[col_nota])
                if val_num is not None:
                    eixo_final = eixo_val or identificar_eixo_ian(f"{nome_guia} {cat_val} {ind_val}")
                    ind_final = ind_val or cat_val or eixo_final or nome_guia
                    reg = {
                        "fonte_extracao": "ian_findes_sharepoint",
                        "data_coleta": data_coleta[:10],
                        "guia_ordem": idx_guia,
                        "guia": nome_guia,
                        "codigo_ibge": cod_ibge or "",
                        "municipio": nome_mun or (limpar_texto(row[col_mun]) if col_mun is not None and col_mun < len(row) else ""),
                        "microrregiao": micro_val,
                        "cluster": cluster_val,
                        "ano": ano_val,
                        "eixo": eixo_final,
                        "categoria": cat_val,
                        "indicador": ind_final,
                        "ranking_estado": rank_est_val,
                        "ranking_cluster": rank_cl_val,
                        "ranking_regional": rank_reg_val,
                        "valor": val_num,
                        "url_arquivo": url_origem,
                    }
                    registros_completos.append(reg)

                    if cod_ibge and ano_val:
                        m_item = obter_item_municipio(cod_ibge, nome_mun, ano_val)
                        low_ind = normalizar_chave(ind_final)
                        eh_nivel_eixo = (not cat_val) and (
                            not ind_val
                            or low_ind in (
                                "infraestrutura", "potencial de mercado", "capital humano",
                                "gestao publica", "gestao fiscal", "nota do eixo", "indice do eixo"
                            )
                        )
                        if (low_ind in ("ian", "ian geral", "nota ian", "indice geral", "geral") or eixo_final == "IAN Geral") and not cat_val:
                            m_item["ian_geral"] = val_num
                            if rank_est_val is not None:
                                m_item["ranking_estado"] = rank_est_val
                            if rank_cl_val is not None:
                                m_item["ranking_cluster"] = rank_cl_val
                            if rank_reg_val is not None:
                                m_item["ranking_regional"] = rank_reg_val
                        elif eixo_final == "Infraestrutura" and eh_nivel_eixo:
                            m_item["eixo_infraestrutura"] = val_num
                            if rank_est_val is not None:
                                m_item["ranking_eixo_infraestrutura"] = rank_est_val
                        elif eixo_final == "Potencial de Mercado" and eh_nivel_eixo:
                            m_item["eixo_potencial_mercado"] = val_num
                            if rank_est_val is not None:
                                m_item["ranking_eixo_potencial_mercado"] = rank_est_val
                        elif eixo_final == "Capital Humano" and eh_nivel_eixo:
                            m_item["eixo_capital_humano"] = val_num
                            if rank_est_val is not None:
                                m_item["ranking_eixo_capital_humano"] = rank_est_val
                        elif eixo_final == "Gestão Pública" and eh_nivel_eixo:
                            m_item["eixo_gestao_publica"] = val_num
                            if rank_est_val is not None:
                                m_item["ranking_eixo_gestao_publica"] = rank_est_val
                continue

            # Caso B: Tabela larga (colunas = anos 2019..2026, eixos, indicadores e colunas de ranking)
            rotulo_base = nome_mun or ind_val or cat_val or limpar_texto(row[0])
            cols_ja_lidas = {col_mun, col_cod, col_cluster, col_micro, col_ano, col_eixo, col_cat, col_ind, col_rank, col_rank_est, col_rank_cl, col_rank_reg}

            for c_idx, val_cel in enumerate(row):
                if c_idx in cols_ja_lidas:
                    continue
                val_num = normalizar_numero(val_cel)
                if val_num is None:
                    continue

                col_nome = cabecalho[c_idx] if c_idx < len(cabecalho) else f"Coluna_{c_idx + 1}"
                col_low = normalizar_chave(col_nome)
                m_ano_col = re.search(r"\b(20\d{2})\b", col_nome)
                ano_final = int(m_ano_col.group(1)) if m_ano_col else ano_val
                eixo_final = eixo_val or identificar_eixo_ian(f"{nome_guia} {col_nome} {cat_val}")

                eh_col_ranking = any(k in col_low for k in ("rank", "posic", "classif", "colocac"))
                r_est_col = int(round(val_num)) if (eh_col_ranking and any(k in col_low for k in ("estad", "geral", "es", "total"))) else rank_est_val
                r_cl_col = int(round(val_num)) if (eh_col_ranking and ("cluster" in col_low or "grupo" in col_low)) else rank_cl_val
                r_reg_col = int(round(val_num)) if (eh_col_ranking and ("regi" in col_low or "micro" in col_low)) else rank_reg_val

                registros_completos.append({
                    "fonte_extracao": "ian_findes_sharepoint",
                    "data_coleta": data_coleta[:10],
                    "guia_ordem": idx_guia,
                    "guia": nome_guia,
                    "codigo_ibge": cod_ibge or "",
                    "municipio": nome_mun or rotulo_base,
                    "microrregiao": micro_val,
                    "cluster": cluster_val,
                    "ano": ano_final,
                    "eixo": eixo_final,
                    "categoria": cat_val,
                    "indicador": col_nome,
                    "ranking_estado": r_est_col,
                    "ranking_cluster": r_cl_col,
                    "ranking_regional": r_reg_col,
                    "valor": val_num,
                    "url_arquivo": url_origem,
                })

                if cod_ibge and ano_final:
                    m_item = obter_item_municipio(cod_ibge, nome_mun, ano_final)
                    low_full = normalizar_chave(f"{nome_guia} {col_nome}")

                    if eh_col_ranking:
                        pos_int = int(round(val_num))
                        if "infraestrutura" in low_full:
                            m_item["ranking_eixo_infraestrutura"] = pos_int
                        elif "potencial" in low_full and "mercado" in low_full:
                            m_item["ranking_eixo_potencial_mercado"] = pos_int
                        elif "capital humano" in low_full:
                            m_item["ranking_eixo_capital_humano"] = pos_int
                        elif "gestao publica" in low_full or "gestao fiscal" in low_full:
                            m_item["ranking_eixo_gestao_publica"] = pos_int
                        elif "cluster" in low_full or "grupo" in low_full:
                            m_item["ranking_cluster"] = pos_int
                        elif "regi" in low_full or "micro" in low_full:
                            m_item["ranking_regional"] = pos_int
                        else:
                            m_item["ranking_estado"] = pos_int
                    else:
                        if "infraestrutura" in low_full:
                            m_item["eixo_infraestrutura"] = val_num
                        elif "potencial" in low_full and "mercado" in low_full:
                            m_item["eixo_potencial_mercado"] = val_num
                        elif "capital humano" in low_full:
                            m_item["eixo_capital_humano"] = val_num
                        elif "gestao publica" in low_full or "gestao fiscal" in low_full:
                            m_item["eixo_gestao_publica"] = val_num
                        elif "ian" in low_full or re.fullmatch(r"20\d{2}", limpar_texto(col_nome)):
                            if m_item["ian_geral"] is None:
                                m_item["ian_geral"] = val_num
                                if r_est_col is not None:
                                    m_item["ranking_estado"] = r_est_col
                                if r_cl_col is not None:
                                    m_item["ranking_cluster"] = r_cl_col
                                if r_reg_col is not None:
                                    m_item["ranking_regional"] = r_reg_col

    # Calcula automaticamente as posições (Estado, Cluster e Microrregião) caso alguma guia da planilha não traga a coluna explícita
    por_ano = {}
    for item in mapa_municipios.values():
        if item.get("ano") and item.get("ian_geral") is not None:
            por_ano.setdefault(item["ano"], []).append(item)

    for ano_k, itens_ano in por_ano.items():
        # Ranking Estadual (1º a 78º no ES)
        ord_est = sorted(itens_ano, key=lambda x: x["ian_geral"], reverse=True)
        for pos, it in enumerate(ord_est, start=1):
            if it["ranking_estado"] is None:
                it["ranking_estado"] = pos

        # Ranking por Cluster
        grupos_cl = {}
        for it in itens_ano:
            if it.get("cluster"):
                grupos_cl.setdefault(it["cluster"], []).append(it)
        for itens_cl in grupos_cl.values():
            for pos, it in enumerate(sorted(itens_cl, key=lambda x: x["ian_geral"], reverse=True), start=1):
                if it["ranking_cluster"] is None:
                    it["ranking_cluster"] = pos

        # Ranking Regional (Microrregião)
        grupos_reg = {}
        for it in itens_ano:
            if it.get("microrregiao"):
                grupos_reg.setdefault(it["microrregiao"], []).append(it)
        for itens_reg in grupos_reg.values():
            for pos, it in enumerate(sorted(itens_reg, key=lambda x: x["ian_geral"], reverse=True), start=1):
                if it["ranking_regional"] is None:
                    it["ranking_regional"] = pos

        # Rankings Estaduais por Eixo
        for campo_nota, campo_rank in [
            ("eixo_infraestrutura", "ranking_eixo_infraestrutura"),
            ("eixo_potencial_mercado", "ranking_eixo_potencial_mercado"),
            ("eixo_capital_humano", "ranking_eixo_capital_humano"),
            ("eixo_gestao_publica", "ranking_eixo_gestao_publica"),
        ]:
            com_nota = [it for it in itens_ano if it.get(campo_nota) is not None]
            for pos, it in enumerate(sorted(com_nota, key=lambda x: x[campo_nota], reverse=True), start=1):
                if it[campo_rank] is None:
                    it[campo_rank] = pos

    lista_municipios = sorted(
        mapa_municipios.values(),
        key=lambda x: (x.get("ano") or 0, x.get("ranking_estado") or 999, x.get("municipio") or ""),
    )
    return registros_completos, lista_municipios


def extrair_metodologia_clusters_pdf(paginas_pdf, url_pdf, lista_municipios):
    """Extrai a explicação metodológica de cada cluster do Referencial Teórico PDF e associa os municípios."""
    texto_completo = "\n".join(p.get("texto", "") for p in paginas_pdf)
    linhas = [limpar_texto(l) for l in texto_completo.splitlines() if limpar_texto(l)]

    # Mapeia municípios por cluster a partir da planilha Excel
    muns_por_cluster = {}
    for m in lista_municipios:
        cl = limpar_texto(m.get("cluster"))
        mun = limpar_texto(m.get("municipio"))
        if cl and mun:
            muns_por_cluster.setdefault(cl, set()).add(mun)

    clusters_blocos = {}
    cluster_atual = None

    for linha in linhas:
        low = normalizar_chave(linha)
        m_cl = re.match(r"^(cluster\s*[1-6])\b[:\-–\s]*(.*)$", low)
        if m_cl and len(linha) <= 95:
            num_cl = re.search(r"[1-6]", m_cl.group(1)).group(0)
            cluster_atual = f"Cluster {num_cl}"
            titulo_extra = re.sub(r"^cluster\s*[1-6]\b[:\-–\s]*", "", linha, flags=re.I).strip()
            bloco = clusters_blocos.setdefault(
                cluster_atual,
                {"titulo_cluster": titulo_extra, "paragrafos": []},
            )
            if titulo_extra and not bloco["titulo_cluster"]:
                bloco["titulo_cluster"] = titulo_extra
            continue

        if cluster_atual:
            # Encerra captura se entrar em outro capítulo grande
            if re.match(r"^(\d+\.\s+[A-ZÁÉÍÓÚÂÊÔÃÕÇ]{4,}|refer[êe]ncias|anexo|ap[êe]ndice)", linha):
                cluster_atual = None
                continue
            if len(linha) >= 25 and not low.startswith(("fonte:", "elaboracao:", "figura ", "tabela ", "grafico ")):
                clusters_blocos[cluster_atual]["paragrafos"].append(linha)

    registros_metodologia = []
    todos_nomes_clusters = sorted(
        set(list(clusters_blocos.keys()) + list(muns_por_cluster.keys())),
        key=lambda x: x,
    )

    for cl_nome in todos_nomes_clusters:
        info_pdf = clusters_blocos.get(cl_nome, {})
        descricao = limpar_texto(" ".join(info_pdf.get("paragrafos", [])))
        if len(descricao) > 1800:
            descricao = descricao[:1800].rsplit(" ", 1)[0] + "..."

        # Busca municípios correspondentes na planilha
        muns = sorted(muns_por_cluster.get(cl_nome, set()))
        if not muns:
            for k_m, v_m in muns_por_cluster.items():
                if normalizar_chave(cl_nome) in normalizar_chave(k_m):
                    muns = sorted(v_m)
                    break

        registros_metodologia.append({
            "fonte": "Referencial Teórico IAN-ES (Observatório Findes)",
            "cluster": cl_nome,
            "titulo_perfil": info_pdf.get("titulo_cluster", ""),
            "qtd_municipios": len(muns),
            "municipios_integrantes": ", ".join(muns),
            "explicacao_metodologica": descricao,
            "url_referencial_pdf": url_pdf,
        })

    return registros_metodologia


async def main():
    os.makedirs(PASTA_DADOS, exist_ok=True)
    base_bruta = carregar_json(
        ARQUIVO_BRUTO,
        {
            "ultima_atualizacao": "",
            "planilha": {},
            "referencial_pdf": {},
        },
    )

    agora_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    if MODO_EXECUCAO != "apenas_tabular":
        links_aux = descobrir_links_pagina_ian()
        urls_xlsx = [URL_SHAREPOINT_XLSX] + [u for u in links_aux["xlsx"] if u != URL_SHAREPOINT_XLSX]
        urls_pdf = [URL_SHAREPOINT_PDF] + [u for u in links_aux["pdf"] if u != URL_SHAREPOINT_PDF]

        print("[IAN-FINDES] Baixando base de dados oficial (.xlsx)...")
        for u_x in urls_xlsx:
            bytes_x, url_x_final = await baixar_sharepoint_com_fallback(u_x, "xlsx")
            if bytes_x:
                sha_x = hashlib.sha256(bytes_x).hexdigest()
                if base_bruta.get("planilha", {}).get("sha256") != sha_x or not base_bruta.get("planilha", {}).get("guias"):
                    guias = ler_todas_as_guias_xlsx(bytes_x)
                    base_bruta["planilha"] = {
                        "coletado_em": agora_str,
                        "url_origem": u_x,
                        "url_download": url_x_final,
                        "sha256": sha_x,
                        "total_guias": len(guias),
                        "guias": guias,
                    }
                    print(f"   [OK PLANILHA] {len(guias)} guias extraídas: {list(guias.keys())}")
                else:
                    print("   [IAN-FINDES] Planilha Excel sem alterações.")
                break

        print("[IAN-FINDES] Baixando Referencial Teórico 2026 (.pdf) com a explicação dos clusters...")
        for u_p in urls_pdf:
            bytes_p, url_p_final = await baixar_sharepoint_com_fallback(u_p, "pdf")
            if bytes_p:
                sha_p = hashlib.sha256(bytes_p).hexdigest()
                if base_bruta.get("referencial_pdf", {}).get("sha256") != sha_p or not base_bruta.get("referencial_pdf", {}).get("paginas"):
                    paginas_pdf = extrair_texto_pdf(bytes_p)
                    base_bruta["referencial_pdf"] = {
                        "coletado_em": agora_str,
                        "url_origem": u_p,
                        "url_download": url_p_final,
                        "sha256": sha_p,
                        "total_paginas": len(paginas_pdf),
                        "paginas": paginas_pdf,
                    }
                    print(f"   [OK PDF] {len(paginas_pdf)} páginas extraídas do Referencial Teórico.")
                else:
                    print("   [IAN-FINDES] Referencial Teórico PDF sem alterações.")
                break

        base_bruta["ultima_atualizacao"] = agora_str
        salvar_json(ARQUIVO_BRUTO, base_bruta)

    guias_salvas = (base_bruta.get("planilha") or {}).get("guias") or {}
    url_planilha = (base_bruta.get("planilha") or {}).get("url_origem", URL_SHAREPOINT_XLSX)
    paginas_salvas = (base_bruta.get("referencial_pdf") or {}).get("paginas") or []
    url_pdf = (base_bruta.get("referencial_pdf") or {}).get("url_origem", URL_SHAREPOINT_PDF)

    registros_tabular, lista_municipios = tabularizar_base_ian(
        guias_salvas, url_planilha, base_bruta.get("ultima_atualizacao", agora_str)
    )
    metodologia_clusters = extrair_metodologia_clusters_pdf(paginas_salvas, url_pdf, lista_municipios)

    salvar_json(ARQUIVO_TABULAR_JSON, registros_tabular)
    salvar_csv(ARQUIVO_TABULAR_CSV, registros_tabular)

    salvar_json(ARQUIVO_MUNICIPIOS_JSON, lista_municipios)
    salvar_csv(ARQUIVO_MUNICIPIOS_CSV, lista_municipios)

    salvar_json(ARQUIVO_METODOLOGIA_JSON, metodologia_clusters)
    salvar_csv(ARQUIVO_METODOLOGIA_CSV, metodologia_clusters)

    print(
        f"[IAN-FINDES] Concluído! "
        f"Base completa: {len(registros_tabular)} linhas ({ARQUIVO_TABULAR_CSV}) | "
        f"Municípios/Clusters: {len(lista_municipios)} linhas ({ARQUIVO_MUNICIPIOS_CSV}) | "
        f"Explicação dos Clusters: {len(metodologia_clusters)} clusters ({ARQUIVO_METODOLOGIA_CSV})"
    )


if __name__ == "__main__":
    asyncio.run(main())
```
```markdown:Workflow Conjuntura Econômica (incluindo IAN-Findes):.github/workflows/atualizar_conjuntura.yml
name: Robô Conjuntura Econômica ES

on:
  schedule:
    # Execução automática mensal (dia 12 às 08h BRT / 11h UTC)
    - cron: '0 11 12 * *'

  workflow_dispatch:
    inputs:
      fonte:
        description: 'Fonte de dados para coletar'
        required: true
        default: 'ian_findes'
        type: choice
        options:
          - ian_findes
          - iae_findes
          - ijsn_panorama
          - ijsn_servicos
          - novo_caged
          - todas
      modo_execucao:
        description: 'Modo de execução'
        required: true
        default: 'atualizar'
        type: choice
        options:
          - atualizar
          - apenas_tabular

permissions:
  contents: write

jobs:
  coletar_conjuntura_es:
    runs-on: ubuntu-latest
    timeout-minutes: 30

    steps:
      - name: 1. Baixar repositório
        uses: actions/checkout@v4

      - name: 2. Configurar Python 3.11
        uses: actions/setup-python@v5
        with:
          python-version: '3.11'

      - name: 3. Instalar dependências Python
        run: |
          pip install requests beautifulsoup4 openpyxl xlrd pandas pypdf pdfplumber py7zr

      - name: 4. Instalar Chromium (somente se a fonte exigir navegador)
        if: ${{ github.event_name == 'schedule' || inputs.fonte == 'ian_findes' || inputs.fonte == 'ijsn_servicos' || inputs.fonte == 'todas' }}
        run: |
          pip install playwright
          playwright install chromium
          playwright install-deps chromium

      - name: 5. Coletar IAN-Findes (Ambiente de Negócios e Clusters)
        if: ${{ github.event_name == 'schedule' || inputs.fonte == 'ian_findes' || inputs.fonte == 'todas' }}
        env:
          MODO_EXECUCAO: ${{ github.event_name == 'schedule' && 'atualizar' || inputs.modo_execucao }}
        run: python coletor_ian_findes.py

      - name: 6. Coletar IAE-Findes (Planilhas Oficiais)
        if: ${{ github.event_name == 'schedule' || inputs.fonte == 'iae_findes' || inputs.fonte == 'todas' }}
        env:
          MODO_EXECUCAO: ${{ github.event_name == 'schedule' && 'atualizar' || inputs.modo_execucao }}
        run: python coletor_iae_findes.py

      - name: 7. Coletar Panorama Econômico IJSN (Resumos Analíticos)
        if: ${{ github.event_name == 'schedule' || inputs.fonte == 'ijsn_panorama' || inputs.fonte == 'todas' }}
        env:
          MODO_EXECUCAO: ${{ github.event_name == 'schedule' && 'atualizar' || inputs.modo_execucao }}
        run: python coletor_ijsn_conjuntura.py

      - name: 8. Coletar IJSN Serviços
        if: ${{ github.event_name == 'schedule' || inputs.fonte == 'ijsn_servicos' || inputs.fonte == 'todas' }}
        env:
          MODO_EXECUCAO: ${{ github.event_name == 'schedule' && 'atualizar' || inputs.modo_execucao }}
        run: python coletor_ijsn_servicos.py

      - name: 9. Coletar Novo CAGED (Microdados Oficiais)
        if: ${{ github.event_name == 'schedule' || inputs.fonte == 'novo_caged' || inputs.fonte == 'todas' }}
        env:
          MODO_EXECUCAO: ${{ github.event_name == 'schedule' && 'atualizar' || inputs.modo_execucao }}
        run: python coletor_caged_microdados.py

      - name: 10. Salvar JSONs e CSVs atualizados no repositório
        run: |
          git config --local user.email "github-actions[bot]@users.noreply.github.com"
          git config --local user.name "Robô Conjuntura ES"
          mkdir -p dados
          git add dados/
          if ! git diff --staged --quiet; then
            git commit -m "Atualização Conjuntura (${{ github.event.inputs.fonte || 'todas' }}) - $(date +'%Y-%m-%d')"
            for i in 1 2 3; do
              git pull --rebase origin ${{ github.ref_name }} && git push origin ${{ github.ref_name }} && break
              sleep 3
            done
          else
            echo "Nenhuma alteração nova em dados/ para comitar."
          fi
```

Criei o **`coletor_ian_findes.py`** e atualizei o workflow **`.github/workflows/atualizar_conjuntura.yml`** com a opção **`ian_findes`**.

### O que o `coletor_ian_findes.py` faz:
1. **Baixa automaticamente as duas fontes oficiais do SharePoint do Observatório Findes** (tentando primeiro o download HTTP direto via `download.aspx`/`?download=1` e usando o Playwright como fallback caso o SharePoint exija sessão de navegador):
   - A planilha Excel (`.xlsx`) com todos os **78 municípios do ES**, seus respectivos **clusters (Clusters 1 a 6)**, os **4 eixos** (*Infraestrutura*, *Potencial de Mercado*, *Capital Humano* e *Gestão Pública*), categorias e os **42 indicadores**;
   - O **Referencial Teórico 2026 (`.pdf`)**, extraindo a **explicação metodológica de cada cluster** e vinculando os municípios integrantes de cada grupo.
2. **Arquivos gerados na pasta `dados/`:**
   - `dados/ian_findes_tabular.csv` (e `.json`) — série completa com todas as guias, municípios, clusters, anos, eixos, categorias e indicadores;
   - `dados/ian_findes_municipios_clusters.csv` (e `.json`) — tabela consolidada por município e ano com o **cluster** e as notas do IAN Geral e dos 4 eixos;
   - `dados/ian_findes_clusters_metodologia.csv` (e `.json`) — explicação detalhada de cada cluster extraída do Referencial Teórico 2026 + lista de cidades de cada cluster;
   - `dados/ian_findes_bruto.json` — backup bruto das guias da planilha e do texto do PDF.
