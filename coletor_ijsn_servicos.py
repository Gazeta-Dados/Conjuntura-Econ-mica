import os
import re
import csv
import json
import hashlib
import asyncio
from io import BytesIO
from datetime import datetime
from urllib.parse import urljoin

import requests
import openpyxl
from bs4 import BeautifulSoup
from playwright.async_api import async_playwright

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

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "atualizar")  # 'atualizar' ou 'apenas_tabular'

URL_SERVICOS_IJSN = "https://ijsn.es.gov.br/publicacoes/boletins/servicos"

PASTA_DADOS = "dados"
os.makedirs(PASTA_DADOS, exist_ok=True)

ARQUIVO_BRUTO = os.path.join(PASTA_DADOS, "ijsn_servicos_bruto.json")
ARQUIVO_TABULAR_JSON = os.path.join(PASTA_DADOS, "ijsn_servicos_tabular.json")
ARQUIVO_TABULAR_CSV = os.path.join(PASTA_DADOS, "ijsn_servicos_tabular.csv")
ARQUIVO_RESUMO_JSON = os.path.join(PASTA_DADOS, "ijsn_servicos_resumo_mensal.json")
ARQUIVO_RESUMO_CSV = os.path.join(PASTA_DADOS, "ijsn_servicos_resumo_mensal.csv")

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    )
}

MESES_MAP = {
    "jan": 1, "janeiro": 1, "fev": 2, "fevereiro": 2, "mar": 3, "marco": 3, "março": 3,
    "abr": 4, "abril": 4, "mai": 5, "maio": 5, "jun": 6, "junho": 6,
    "jul": 7, "julho": 7, "ago": 8, "agosto": 8, "set": 9, "setembro": 9,
    "out": 10, "outubro": 10, "nov": 11, "novembro": 11, "dez": 12, "dezembro": 12,
}

MESES_NOME = {
    1: "Jan", 2: "Fev", 3: "Mar", 4: "Abr", 5: "Mai", 6: "Jun",
    7: "Jul", 8: "Ago", 9: "Set", 10: "Out", 11: "Nov", 12: "Dez"
}

GUIAS_IGNORADAS = {"Capa", "Sumário", "Notas", "Dicionário"}


def limpar_texto(txt):
    if txt is None:
        return ""
    return re.sub(r"\s+", " ", str(txt)).strip()


def normalizar_numero(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 6)
    s = limpar_texto(val)
    if not s or s.lower() in ("-", "–", "—", "n/d", "na", "nan", "null", "none", "..."):
        return None
    negativo = False
    s_limpo = re.sub(r"[R$\s%p.p.]", "", s)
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
        with open(caminho, "r", encoding="utf-8") as f:
            return json.load(f)
    return padrao


def salvar_json(caminho, dados):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def salvar_csv(caminho, registros):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    if not registros:
        return
    colunas = []
    for r in registros:
        for k in r.keys():
            if k not in colunas:
                colunas.append(k)
    with open(caminho, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=colunas, delimiter=",", extrasaction="ignore")
        writer.writeheader()
        for r in registros:
            writer.writerow({k: ("" if r.get(k) is None else r.get(k)) for k in colunas})


def extrair_periodo(texto):
    t = limpar_texto(texto)
    if not t:
        return None, None, ""

    m_iso = re.search(r"\b(20\d{2})[/\-](0?[1-9]|1[0-2])\b", t)
    if m_iso:
        ano = int(m_iso.group(1))
        mes = int(m_iso.group(2))
        return ano, mes, f"{MESES_NOME[mes]}/{ano}"

    m_mes_ano = re.search(
        r"\b(jan(?:eiro)?|fev(?:ereiro)?|mar(?:ço|co)?|abr(?:il)?|mai(?:o)?|jun(?:ho)?|"
        r"jul(?:ho)?|ago(?:sto)?|set(?:embro)?|out(?:ubro)?|nov(?:embro)?|dez(?:embro)?)"
        r"[\s/.\-]*(?:de\s*)?(20\d{2}|\d{2})\b",
        t,
        re.I
    )
    if m_mes_ano:
        mes_str = m_mes_ano.group(1).lower()
        mes = MESES_MAP.get(mes_str) or MESES_MAP.get(mes_str[:3])
        ano_raw = int(m_mes_ano.group(2))
        ano = ano_raw if ano_raw >= 2000 else (2000 + ano_raw)
        if mes:
            return ano, mes, f"{MESES_NOME[mes]}/{ano}"

    m_ano = re.search(r"\b(20\d{2})\b", t)
    if m_ano:
        ano = int(m_ano.group(1))
        return ano, None, str(ano)

    return None, None, ""


def linha_e_rodape_ou_nota(texto):
    t = limpar_texto(texto).lower()
    if not t:
        return True
    return t.startswith(("fonte:", "elaboração:", "elaboracao:", "nota:", "notas:", "* ", "** "))


def extrair_links_servicos(html):
    soup = BeautifulSoup(html, "html.parser")
    planilhas = []
    pdfs = []
    vistos = set()

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        full_url = urljoin(URL_SERVICOS_IJSN, href)
        if full_url in vistos or full_url.rstrip("/") == URL_SERVICOS_IJSN.rstrip("/"):
            continue

        container = a.find_parent(["tr", "li", "div", "article", "section"])
        contexto = limpar_texto(container.get_text(" | ", strip=True)) if container else ""
        titulo_link = limpar_texto(a.get_text(" ", strip=True))
        texto_comb = f"{titulo_link} {contexto}".lower()

        eh_excel = (
            re.search(r"\.(xlsx|xls|csv)(\?|#|$)", full_url.lower()) is not None
            or re.search(r"\b(xlsx|xls|excel|planilha|tabela)\b", texto_comb) is not None
        )
        eh_pdf = (
            re.search(r"\.pdf(\?|#|$)", full_url.lower()) is not None
            or ("servi" in texto_comb and ("boletim" in texto_comb or "download" in full_url.lower() or "media" in full_url.lower()))
        )

        if not eh_excel and not eh_pdf:
            continue

        vistos.add(full_url)
        m_data = re.search(r"\b(\d{2}/\d{2}/\d{4})\b", contexto)
        dt_pub = datetime.min
        if m_data:
            try:
                dt_pub = datetime.strptime(m_data.group(1), "%d/%m/%Y")
            except ValueError:
                dt_pub = datetime.min

        item = {
            "url": full_url,
            "titulo": titulo_link or contexto[:140],
            "contexto": contexto[:350],
            "data_publicacao": m_data.group(1) if m_data else "",
            "dt_pub": dt_pub,
        }

        if eh_excel and ".pdf" not in full_url.lower():
            planilhas.append(item)
        elif eh_pdf:
            pdfs.append(item)

    planilhas.sort(key=lambda x: x["dt_pub"], reverse=True)
    pdfs.sort(key=lambda x: x["dt_pub"], reverse=True)
    for lista in (planilhas, pdfs):
        for c in lista:
            c.pop("dt_pub", None)

    return planilhas, pdfs


async def localizar_arquivos_servicos():
    planilhas, pdfs = [], []
    try:
        resp = requests.get(URL_SERVICOS_IJSN, headers=HEADERS_HTTP, timeout=30)
        if resp.status_code == 200 and len(resp.text) > 1000:
            planilhas, pdfs = extrair_links_servicos(resp.text)
    except Exception as e:
        print(f"   [AVISO] Falha HTTP direta em Serviços IJSN: {e}")

    if not planilhas and not pdfs:
        async with async_playwright() as p:
            browser = await p.chromium.launch(
                headless=True,
                args=["--disable-blink-features=AutomationControlled", "--no-sandbox"],
            )
            page = await browser.new_page(locale="pt-BR")
            try:
                await page.goto(URL_SERVICOS_IJSN, wait_until="networkidle", timeout=60000)
                await asyncio.sleep(3.0)
                planilhas, pdfs = extrair_links_servicos(await page.content())
            finally:
                await browser.close()

    return planilhas[:2], pdfs[:3]


def ler_planilha_bytes(conteudo_bytes, url_arquivo):
    ext = os.path.splitext(url_arquivo.split("?")[0].lower())[1]
    guias = {}

    if ext == ".csv":
        texto = conteudo_bytes.decode("utf-8-sig", errors="replace")
        delim = ";" if texto.count(";") > texto.count(",") else ","
        linhas = [row for row in csv.reader(texto.splitlines(), delimiter=delim) if any(limpar_texto(c) for c in row)]
        guias["CSV"] = linhas
        return guias

    if ext == ".xls":
        import pandas as pd
        excel_dict = pd.read_excel(BytesIO(conteudo_bytes), sheet_name=None, header=None)
        for nome_guia, df in excel_dict.items():
            linhas = []
            for _, row in df.iterrows():
                valores = [
                    v.strftime("%Y-%m-%d") if isinstance(v, datetime) else (None if pd.isna(v) else v)
                    for v in row.tolist()
                ]
                if any(v is not None and limpar_texto(v) != "" for v in valores):
                    linhas.append(valores)
            guias[limpar_texto(nome_guia)] = linhas
        return guias

    wb = openpyxl.load_workbook(BytesIO(conteudo_bytes), data_only=True, read_only=True)
    for nome_guia in wb.sheetnames:
        ws = wb[nome_guia]
        linhas = []
        for row in ws.iter_rows(values_only=True):
            valores = [
                v.strftime("%Y-%m-%d") if isinstance(v, datetime) else v
                for v in row
            ]
            if any(v is not None and limpar_texto(v) != "" for v in valores):
                linhas.append(valores)
        guias[limpar_texto(nome_guia)] = linhas
    wb.close()
    return guias


def extrair_conteudo_pdf(conteudo_bytes):
    paginas_texto = []
    tabelas_extraidas = []

    if TEM_PDFPLUMBER:
        with pdfplumber.open(BytesIO(conteudo_bytes)) as pdf:
            for idx_pag, page in enumerate(pdf.pages, start=1):
                txt = page.extract_text() or ""
                if txt.strip():
                    paginas_texto.append({"pagina": idx_pag, "texto": txt})

                for tbl in page.extract_tables() or []:
                    linhas_limpas = [
                        [limpar_texto(cel) for cel in row]
                        for row in tbl
                        if any(limpar_texto(cel) for cel in row)
                    ]
                    if len(linhas_limpas) >= 2:
                        tabelas_extraidas.append({
                            "pagina": idx_pag,
                            "linhas": linhas_limpas,
                        })
    elif TEM_PYPDF:
        reader = PdfReader(BytesIO(conteudo_bytes))
        for idx_pag, page in enumerate(reader.pages, start=1):
            txt = page.extract_text() or ""
            if txt.strip():
                paginas_texto.append({"pagina": idx_pag, "texto": txt})
    else:
        raise RuntimeError("Instale 'pdfplumber' ou 'pypdf' para ler os boletins PDF do IJSN.")

    return paginas_texto, tabelas_extraidas


def classificar_atividade_servicos(texto):
    t = limpar_texto(texto).lower()
    if "turismo" in t:
        return "Atividades Turísticas"
    if "família" in t or "familias" in t:
        return "Serviços Prestados às Famílias"
    if "informação" in t or "informacao" in t or "comunicação" in t or "comunicacao" in t:
        return "Informação e Comunicação"
    if "profission" in t or "administrativ" in t:
        return "Serviços Profissionais, Administrativos e Complementares"
    if "transport" in t or "armazenagem" in t or "correio" in t:
        return "Transportes, Serviços Auxiliares e Correio"
    if "outros serviços" in t or "outros servicos" in t:
        return "Outros Serviços"
    if "volume" in t:
        return "Volume de Serviços (Geral)"
    if "receita nominal" in t:
        return "Receita Nominal de Serviços (Geral)"
    return "Serviços Geral (PMS)"


def tabularizar_planilha_servicos(doc_xlsx):
    registros = []
    titulo_doc = doc_xlsx.get("titulo", "Planilha Serviços IJSN")
    data_pub = doc_xlsx.get("data_publicacao", "")
    url_arq = doc_xlsx.get("url", "")

    for nome_guia, linhas in doc_xlsx.get("guias", {}).items():
        if nome_guia in GUIAS_IGNORADAS or len(linhas) < 2:
            continue

        max_cols = max((len(r) for r in linhas), default=0)
        primeira_num = len(linhas)
        for i, r in enumerate(linhas):
            if any(normalizar_numero(c) is not None for c in r[1:]):
                primeira_num = i
                break

        inicio_cab = max(0, primeira_num - 3)
        cabecalhos = {}
        for c_idx in range(max_cols):
            partes = []
            for r_idx in range(inicio_cab, primeira_num):
                if c_idx < len(linhas[r_idx]):
                    t = limpar_texto(linhas[r_idx][c_idx])
                    if t and not linha_e_rodape_ou_nota(t) and t not in partes:
                        partes.append(t)
            cabecalhos[c_idx] = " | ".join(partes) if partes else f"Coluna_{c_idx + 1}"

        for r_idx in range(primeira_num, len(linhas)):
            row = linhas[r_idx]
            rotulos = []
            for c_idx in range(min(len(row), max_cols)):
                val = row[c_idx]
                txt = limpar_texto(val)
                if txt and normalizar_numero(val) is None and txt not in rotulos:
                    rotulos.append(txt)
                elif rotulos:
                    break

            rotulo_linha = " | ".join(rotulos) if rotulos else f"Linha_{r_idx + 1}"
            if linha_e_rodape_ou_nota(rotulo_linha):
                continue

            ano_l, mes_l, comp_l = extrair_periodo(rotulo_linha)

            for c_idx, val in enumerate(row):
                num_val = normalizar_numero(val)
                if num_val is None:
                    continue

                col_cab = cabecalhos.get(c_idx, f"Coluna_{c_idx + 1}")
                ano_c, mes_c, comp_c = extrair_periodo(col_cab)

                ano_f = ano_c or ano_l
                mes_f = mes_c or mes_l
                comp_f = comp_c or comp_l
                indicador_full = f"{nome_guia} | {rotulo_linha}" if nome_guia not in rotulo_linha else rotulo_linha

                registros.append({
                    "fonte_extracao": "excel_ijsn_servicos",
                    "arquivo_origem": titulo_doc,
                    "url_arquivo": url_arq,
                    "data_publicacao": data_pub,
                    "segmento": classificar_atividade_servicos(f"{nome_guia} {rotulo_linha} {col_cab}"),
                    "indicador": indicador_full,
                    "metrica_ou_coluna": col_cab,
                    "ano": ano_f,
                    "mes_num": mes_f,
                    "mes": MESES_NOME.get(mes_f, "") if mes_f else "",
                    "competencia": comp_f,
                    "valor_bruto": limpar_texto(val),
                    "valor_numerico": num_val,
                })

    return registros


def tabularizar_pdf_servicos(doc_pdf):
    registros = []
    titulo_doc = doc_pdf.get("titulo", "Boletim Serviços IJSN")
    data_pub = doc_pdf.get("data_publicacao", "")
    url_arq = doc_pdf.get("url", "")
    ano_doc, mes_doc, comp_doc = extrair_periodo(f"{titulo_doc} {doc_pdf.get('contexto', '')} {data_pub}")

    for tbl in doc_pdf.get("tabelas", []):
        linhas = tbl.get("linhas") or []
        if len(linhas) < 2:
            continue
        cabecalho = linhas[0]
        for row in linhas[1:]:
            rotulo = limpar_texto(row[0]) if row else ""
            if not rotulo or len(rotulo) < 2 or linha_e_rodape_ou_nota(rotulo):
                continue

            for c_idx in range(1, len(row)):
                val_num = normalizar_numero(row[c_idx])
                if val_num is None:
                    continue
                col_nome = limpar_texto(cabecalho[c_idx]) if c_idx < len(cabecalho) else f"Coluna_{c_idx + 1}"
                a_col, m_col, comp_col = extrair_periodo(col_nome)
                ano_f = a_col or ano_doc
                mes_f = m_col or mes_doc
                comp_f = comp_col or comp_doc

                registros.append({
                    "fonte_extracao": "pdf_ijsn_servicos",
                    "arquivo_origem": titulo_doc,
                    "url_arquivo": url_arq,
                    "data_publicacao": data_pub,
                    "segmento": classificar_atividade_servicos(f"{rotulo} {col_nome}"),
                    "indicador": rotulo,
                    "metrica_ou_coluna": col_nome or "Valor",
                    "ano": ano_f,
                    "mes_num": mes_f,
                    "mes": MESES_NOME.get(mes_f, "") if mes_f else "",
                    "competencia": comp_f,
                    "valor_bruto": limpar_texto(row[c_idx]),
                    "valor_numerico": val_num,
                })

    regex_ind = re.compile(
        r"^([A-Za-zÀ-ÿ0-9\s/()–\-]{6,95}?)\s*[:\-–]\s*(-?\d{1,3}(?:\.\d{3})*(?:,\d+)?|-?\d+(?:,\d+)?)\s*(%|p\.p\.)?\b"
    )
    for pag in doc_pdf.get("paginas_texto", []):
        for linha in pag.get("texto", "").splitlines():
            l_limpa = limpar_texto(linha)
            m = regex_ind.match(l_limpa)
            if m:
                ind_nome = limpar_texto(m.group(1))
                val_num = normalizar_numero(m.group(2))
                unidade = limpar_texto(m.group(3) or "Valor")
                if val_num is not None and not re.search(r"\b(página|tabela|gráfico|fonte)\b", ind_nome, re.I):
                    registros.append({
                        "fonte_extracao": "pdf_ijsn_servicos",
                        "arquivo_origem": titulo_doc,
                        "url_arquivo": url_arq,
                        "data_publicacao": data_pub,
                        "segmento": classificar_atividade_servicos(ind_nome),
                        "indicador": ind_nome,
                        "metrica_ou_coluna": unidade,
                        "ano": ano_doc,
                        "mes_num": mes_doc,
                        "mes": MESES_NOME.get(mes_doc, "") if mes_doc else "",
                        "competencia": comp_doc,
                        "valor_bruto": f"{m.group(2)} {unidade}".strip(),
                        "valor_numerico": val_num,
                    })

    return registros


def chave_registro_servicos(reg):
    return (
        limpar_texto(reg.get("fonte_extracao")),
        limpar_texto(reg.get("segmento")),
        limpar_texto(reg.get("indicador")).lower(),
        limpar_texto(reg.get("metrica_ou_coluna")).lower(),
        str(reg.get("ano") or ""),
        str(reg.get("mes_num") or ""),
        limpar_texto(reg.get("competencia")),
    )


def mesclar_preservando_historico(novos_registros):
    existentes = carregar_json(ARQUIVO_TABULAR_JSON, [])
    mapa = {chave_registro_servicos(r): r for r in existentes}
    for r in novos_registros:
        mapa[chave_registro_servicos(r)] = r

    consolidado = list(mapa.values())
    consolidado.sort(
        key=lambda x: (
            x.get("ano") or 0,
            x.get("mes_num") or 0,
            x.get("segmento") or "",
            x.get("indicador") or "",
        )
    )
    return consolidado


def gerar_resumo_mensal_servicos(consolidado):
    por_comp = {}

    for r in consolidado:
        comp = limpar_texto(r.get("competencia"))
        if not comp:
            continue

        item = por_comp.setdefault(
            comp,
            {
                "ano": r.get("ano"),
                "mes_num": r.get("mes_num"),
                "mes": r.get("mes") or "",
                "competencia": comp,
                "volume_margem_sazonal_es_pct": None,
                "volume_interanual_es_pct": None,
                "volume_acum_ano_es_pct": None,
                "volume_acum_12m_es_pct": None,
                "receita_nominal_interanual_es_pct": None,
                "turismo_interanual_es_pct": None,
                "volume_interanual_br_pct": None,
            },
        )

        texto_full = limpar_texto(f"{r.get('indicador')} {r.get('metrica_ou_coluna')}").lower()
        val = r.get("valor_numerico")
        if val is None:
            continue

        eh_brasil = "brasil" in texto_full and "espírito santo" not in texto_full and "espirito santo" not in texto_full
        eh_receita = "receita nominal" in texto_full
        eh_turismo = "turismo" in texto_full

        if eh_brasil:
            if ("mesmo mês" in texto_full or "interanual" in texto_full or "12 meses" not in texto_full) and not eh_receita:
                if item["volume_interanual_br_pct"] is None:
                    item["volume_interanual_br_pct"] = val
            continue

        if eh_turismo:
            if item["turismo_interanual_es_pct"] is None:
                item["turismo_interanual_es_pct"] = val
        elif eh_receita:
            if item["receita_nominal_interanual_es_pct"] is None:
                item["receita_nominal_interanual_es_pct"] = val
        else:
            if "sazonal" in texto_full or "mês imediatamente anterior" in texto_full or "margem" in texto_full:
                item["volume_margem_sazonal_es_pct"] = val
            elif "12 meses" in texto_full:
                item["volume_acum_12m_es_pct"] = val
            elif "acumulado no ano" in texto_full or "acumulada no ano" in texto_full:
                item["volume_acum_ano_es_pct"] = val
            elif "mesmo mês" in texto_full or "interanual" in texto_full or "ano anterior" in texto_full:
                item["volume_interanual_es_pct"] = val

    saida = [
        por_comp[k]
        for k in sorted(por_comp.keys(), key=lambda c: (por_comp[c]["ano"] or 0, por_comp[c]["mes_num"] or 0, c))
    ]
    salvar_json(ARQUIVO_RESUMO_JSON, saida)
    salvar_csv(ARQUIVO_RESUMO_CSV, saida)
    print(f"[IJSN SERVIÇOS - RESUMO] {len(saida)} competências consolidadas em {ARQUIVO_RESUMO_CSV}.")


async def main():
    base_bruta = carregar_json(
        ARQUIVO_BRUTO,
        {
            "ultima_atualizacao": "",
            "planilhas": {},
            "pdfs": {},
        },
    )

    novos_registros = []

    if MODO_EXECUCAO == "apenas_tabular":
        for doc_x in base_bruta.get("planilhas", {}).values():
            novos_registros.extend(tabularizar_planilha_servicos(doc_x))
        for doc_p in base_bruta.get("pdfs", {}).values():
            novos_registros.extend(tabularizar_pdf_servicos(doc_p))
    else:
        agora_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        planilhas_meta, pdfs_meta = await localizar_arquivos_servicos()
        print(f"[IJSN SERVIÇOS] Encontradas {len(planilhas_meta)} planilhas e {len(pdfs_meta)} boletins PDF.")

        for meta in planilhas_meta:
            try:
                resp = requests.get(meta["url"], headers=HEADERS_HTTP, timeout=60)
                resp.raise_for_status()
                conteudo = resp.content
                sha256 = hashlib.sha256(conteudo).hexdigest()

                if sha256 in base_bruta["planilhas"]:
                    doc_x = base_bruta["planilhas"][sha256]
                else:
                    guias = ler_planilha_bytes(conteudo, meta["url"])
                    doc_x = {
                        "coletado_em": agora_str,
                        "titulo": meta["titulo"],
                        "contexto": meta["contexto"],
                        "data_publicacao": meta["data_publicacao"],
                        "url": meta["url"],
                        "sha256": sha256,
                        "guias": guias,
                    }
                    base_bruta["planilhas"][sha256] = doc_x

                regs_x = tabularizar_planilha_servicos(doc_x)
                novos_registros.extend(regs_x)
                print(f"   [OK EXCEL] {meta['titulo']} ({meta['data_publicacao']}) -> {len(regs_x)} registros.")
            except Exception as e:
                print(f"   [AVISO EXCEL] Erro em {meta['url']}: {e}")

        for meta in pdfs_meta:
            try:
                resp = requests.get(meta["url"], headers=HEADERS_HTTP, timeout=60)
                resp.raise_for_status()
                conteudo = resp.content
                sha256 = hashlib.sha256(conteudo).hexdigest()

                if sha256 in base_bruta["pdfs"]:
                    doc_p = base_bruta["pdfs"][sha256]
                else:
                    paginas_txt, tabelas = extrair_conteudo_pdf(conteudo)
                    doc_p = {
                        "coletado_em": agora_str,
                        "titulo": meta["titulo"],
                        "contexto": meta["contexto"],
                        "data_publicacao": meta["data_publicacao"],
                        "url": meta["url"],
                        "sha256": sha256,
                        "total_paginas": len(paginas_txt),
                        "paginas_texto": paginas_txt,
                        "tabelas": tabelas,
                    }
                    base_bruta["pdfs"][sha256] = doc_p

                regs_p = tabularizar_pdf_servicos(doc_p)
                novos_registros.extend(regs_p)
                print(f"   [OK PDF] {meta['titulo']} ({meta['data_publicacao']}) -> {len(regs_p)} registros.")
            except Exception as e:
                print(f"   [AVISO PDF] Erro em {meta['url']}: {e}")

        base_bruta["ultima_atualizacao"] = agora_str
        salvar_json(ARQUIVO_BRUTO, base_bruta)

    consolidado = mesclar_preservando_historico(novos_registros)
    salvar_json(ARQUIVO_TABULAR_JSON, consolidado)
    salvar_csv(ARQUIVO_TABULAR_CSV, consolidado)
    gerar_resumo_mensal_servicos(consolidado)

    print(
        f"[IJSN SERVIÇOS] Novos/atualizados: {len(novos_registros)} | "
        f"Total histórico tabular: {len(consolidado)}"
    )


if __name__ == "__main__":
    asyncio.run(main())
