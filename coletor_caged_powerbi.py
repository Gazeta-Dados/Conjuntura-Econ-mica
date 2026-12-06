import os
import re
import csv
import json
import asyncio
import unicodedata
from datetime import datetime
from playwright.async_api import async_playwright

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "atualizar")  # 'atualizar' ou 'apenas_tabular'

URL_NOVO_CAGED_PBI = (
    "https://app.powerbi.com/view?"
    "r=eyJrIjoiNWI5NWI0ODEtYmZiYy00Mjg3LTkzNWUtY2UyYjIwMDE1YWI2IiwidCI6IjNlYzkyOTY5LTVhNTEtNGYxOC04YWM5LWVmOThmYmFmYTk3OCJ9"
    "&pageName=ReportSectionb52b07ec3b5f3ac6c749"
)

PASTA_DADOS = "dados"
os.makedirs(PASTA_DADOS, exist_ok=True)

ARQUIVO_BRUTO = os.path.join(PASTA_DADOS, "caged_es_bruto.json")

# 1. Tabulação por UF (todas as UFs, ano e mês: adm, desliga, saldo e estoque)
ARQUIVO_UF_JSON = os.path.join(PASTA_DADOS, "caged_uf_mensal.json")
ARQUIVO_UF_CSV = os.path.join(PASTA_DADOS, "caged_uf_mensal.csv")

# 2. Tabulação do ES por ano, mês e cidade (adm, desliga, saldo, estoque e tempo de emprego)
ARQUIVO_ES_CIDADE_JSON = os.path.join(PASTA_DADOS, "caged_es_municipios_mensal.json")
ARQUIVO_ES_CIDADE_CSV = os.path.join(PASTA_DADOS, "caged_es_municipios_mensal.csv")

# 3. Tabulação do ES por ano, mês, subclasse (com hierarquia completa e detalhamento do trabalhador)
ARQUIVO_ES_SUBCLASSE_JSON = os.path.join(PASTA_DADOS, "caged_es_subclasse_detalhado.json")
ARQUIVO_ES_SUBCLASSE_CSV = os.path.join(PASTA_DADOS, "caged_es_subclasse_detalhado.csv")

# Mantém também os arquivos de resumo mensais legados para compatibilidade com consumidores anteriores
ARQUIVO_RESUMO_JSON = os.path.join(PASTA_DADOS, "caged_es_resumo_mensal.json")
ARQUIVO_RESUMO_CSV = os.path.join(PASTA_DADOS, "caged_es_resumo_mensal.csv")

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    )
}

UFS_BRASIL = {
    "11": ("RO", "Rondônia"),
    "12": ("AC", "Acre"),
    "13": ("AM", "Amazonas"),
    "14": ("RR", "Roraima"),
    "15": ("PA", "Pará"),
    "16": ("AP", "Amapá"),
    "17": ("TO", "Tocantins"),
    "21": ("MA", "Maranhão"),
    "22": ("PI", "Piauí"),
    "23": ("CE", "Ceará"),
    "24": ("RN", "Rio Grande do Norte"),
    "25": ("PB", "Paraíba"),
    "26": ("PE", "Pernambuco"),
    "27": ("AL", "Alagoas"),
    "28": ("SE", "Sergipe"),
    "29": ("BA", "Bahia"),
    "31": ("MG", "Minas Gerais"),
    "32": ("ES", "Espírito Santo"),
    "33": ("RJ", "Rio de Janeiro"),
    "35": ("SP", "São Paulo"),
    "41": ("PR", "Paraná"),
    "42": ("SC", "Santa Catarina"),
    "43": ("RS", "Rio Grande do Sul"),
    "50": ("MS", "Mato Grosso do Sul"),
    "51": ("MT", "Mato Grosso"),
    "52": ("GO", "Goiás"),
    "53": ("DF", "Distrito Federal"),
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
    ("3205176", "Vila Valério"), ("3205200", "Vila Velha"), ("3205309", "Vitória")
]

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


def normalizar_chave_texto(txt):
    sem_acento = "".join(
        c for c in unicodedata.normalize("NFD", str(txt or ""))
        if unicodedata.category(c) != "Mn"
    )
    return re.sub(r"\s+", " ", sem_acento).strip().lower()


MAPA_MUN_IBGE = {normalizar_chave_texto(nome): (cod, nome) for cod, nome in MUNICIPIOS_ES_IBGE}
MAPA_UF_SIGLA = {sigla.lower(): (cod, sigla, nome) for cod, (sigla, nome) in UFS_BRASIL.items()}
MAPA_UF_NOME = {normalizar_chave_texto(nome): (cod, sigla, nome) for cod, (sigla, nome) in UFS_BRASIL.items()}


def limpar_texto(txt):
    if txt is None:
        return ""
    return re.sub(r"\s+", " ", str(txt)).strip()


def normalizar_numero(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 4)
    s = limpar_texto(val)
    if not s or s.lower() in ("-", "–", "—", "n/d", "na", "nan", "null", "none"):
        return None
    negativo = False
    s_limpo = re.sub(r"[R$\s%]", "", s)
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
        return round(num, 4)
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
    if not registros:
        return
    colunas = list(colunas_preferenciais) if colunas_preferenciais else []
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

    m_yyyymm = re.fullmatch(r"(20\d{2})(0[1-9]|1[0-2])", t)
    if m_yyyymm:
        ano = int(m_yyyymm.group(1))
        mes = int(m_yyyymm.group(2))
        return ano, mes, f"{MESES_NOME[mes]}/{ano}"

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

    chave_mes = normalizar_chave_texto(t)
    if chave_mes in MESES_MAP:
        mes = MESES_MAP[chave_mes]
        return None, mes, MESES_NOME[mes]

    m_ano = re.fullmatch(r"(20\d{2})", t)
    if m_ano:
        ano = int(m_ano.group(1))
        return ano, None, str(ano)

    return None, None, ""


def decodificar_dsr_powerbi(payload, contexto_aba="Geral", escopo_coleta="geral"):
    extraidos = []
    if not isinstance(payload, dict):
        return extraidos

    results = payload.get("results") or []
    for res in results:
        data = (res.get("result") or {}).get("data") or {}
        descriptor = data.get("descriptor") or {}
        selects = descriptor.get("Select") or []

        nomes_colunas = []
        for s in selects:
            nm = s.get("Name") or s.get("Value") or ""
            nm_limpo = re.sub(r"^[A-Za-z]+\(([^)]+)\)$", r"\1", nm).split(".")[-1]
            nomes_colunas.append(limpar_texto(nm_limpo))

        dsr = data.get("dsr") or {}
        for ds in dsr.get("DS") or []:
            value_dicts = ds.get("ValueDicts") or {}
            for ph in ds.get("PH") or []:
                dm0 = ph.get("DM0") or []
                linha_anterior = []

                for row_obj in dm0:
                    if not isinstance(row_obj, dict):
                        continue

                    c_vals = row_obj.get("C") or []
                    r_mask = row_obj.get("R", 0)
                    schema = row_obj.get("S") or []

                    dict_refs = {}
                    for idx_s, s_item in enumerate(schema):
                        if "DN" in s_item:
                            dict_refs[idx_s] = s_item["DN"]

                    valores_linha = []
                    c_ptr = 0
                    total_cols = max(len(nomes_colunas), len(c_vals) + bin(r_mask).count("1"))

                    for col_i in range(total_cols):
                        if (r_mask >> col_i) & 1 and col_i < len(linha_anterior):
                            val = linha_anterior[col_i]
                        elif c_ptr < len(c_vals):
                            raw_v = c_vals[c_ptr]
                            c_ptr += 1
                            dn_key = dict_refs.get(col_i)
                            if dn_key and dn_key in value_dicts and isinstance(raw_v, int):
                                lista_d = value_dicts[dn_key]
                                val = lista_d[raw_v] if 0 <= raw_v < len(lista_d) else raw_v
                            else:
                                val = raw_v
                        else:
                            val = None
                        valores_linha.append(val)

                    linha_anterior = list(valores_linha)
                    if any(v is not None for v in valores_linha):
                        pares_col_val = {
                            (nomes_colunas[i] if i < len(nomes_colunas) else f"Coluna_{i + 1}"): valores_linha[i]
                            for i in range(len(valores_linha))
                        }
                        extraidos.append({
                            "aba": contexto_aba,
                            "escopo": escopo_coleta,
                            "colunas": nomes_colunas,
                            "valores": valores_linha,
                            "campos": pares_col_val,
                        })

    return extraidos


async def selecionar_filtro_es(page, selecionar=True):
    status = await page.evaluate(r"""async (deveSelecionar) => {
        const textosAlvo = ['espírito santo', 'espirito santo', 'es', '32 - espírito santo', '32 - espirito santo'];

        const itensSlicer = Array.from(document.querySelectorAll('.slicerText, .slicerItemContainer, [role="option"], [role="checkbox"]'));
        for (const el of itensSlicer) {
            const txt = (el.innerText || el.getAttribute('title') || '').trim().toLowerCase();
            if (textosAlvo.includes(txt)) {
                const marcado = el.getAttribute('aria-checked') === 'true' ||
                                el.classList.contains('selected') ||
                                (el.parentElement && el.parentElement.classList.contains('selected'));
                if (deveSelecionar && !marcado) {
                    el.click();
                    await new Promise(r => setTimeout(r, 2500));
                    return 'selecionado_es:' + txt;
                }
                if (!deveSelecionar && marcado) {
                    el.click();
                    await new Promise(r => setTimeout(r, 2500));
                    return 'limpo_es:' + txt;
                }
                return (deveSelecionar ? 'ja_selecionado_es:' : 'ja_sem_filtro_es:') + txt;
            }
        }

        const dropdowns = Array.from(document.querySelectorAll('.slicer-dropdown-menu, [aria-label*="UF"], [aria-label*="Estado"]'));
        for (const dd of dropdowns) {
            try {
                dd.click();
                await new Promise(r => setTimeout(r, 1200));
                const opcoes = Array.from(document.querySelectorAll('.slicerText, [role="option"]'));
                for (const op of opcoes) {
                    const txt = (op.innerText || op.getAttribute('title') || '').trim().toLowerCase();
                    if (textosAlvo.includes(txt)) {
                        op.click();
                        await new Promise(r => setTimeout(r, 2500));
                        return 'dropdown_es:' + txt;
                    }
                }
            } catch (e) {}
        }
        return 'filtro_uf_nao_alterado';
    }""", selecionar)
    return status


async def coletar_novo_caged():
    resultado = {
        "sucesso": False,
        "url_fonte": URL_NOVO_CAGED_PBI,
        "filtro_es_status": "",
        "abas_visitadas": [],
        "total_respostas_api": 0,
        "registros_brutos": [],
        "quadros_visuais": [],
        "erro": "",
    }

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--disable-blink-features=AutomationControlled", "--no-sandbox", "--disable-dev-shm-usage"],
        )
        context = await browser.new_context(
            viewport={"width": 1440, "height": 950},
            locale="pt-BR",
            user_agent=HEADERS_HTTP["User-Agent"],
        )
        page = await context.new_page()

        estado_coleta = {"aba": "Pagina_Inicial", "escopo": "todas_ufs"}
        payloads_api = []

        async def on_response(response):
            try:
                u = response.url
                if ("querydata" in u or "conceptualschema" in u) and response.status == 200:
                    ct = response.headers.get("content-type", "")
                    if "application/json" in ct:
                        body = await response.json()
                        payloads_api.append({
                            "aba": estado_coleta["aba"],
                            "escopo": estado_coleta["escopo"],
                            "url": u,
                            "body": body,
                        })
            except Exception:
                pass

        page.on("response", on_response)

        try:
            await page.goto(URL_NOVO_CAGED_PBI, wait_until="domcontentloaded", timeout=75000)
            await asyncio.sleep(7.0)

            nomes_abas = await page.evaluate(r"""() => {
                const seletores = [
                    'button[role="tab"]',
                    '.navigation-wrapper button',
                    '.pageNavigator button',
                    'li[role="tab"]',
                    '[data-testid="page-navigation-item"]'
                ];
                const nomes = [];
                const vistos = new Set();
                seletores.forEach(sel => {
                    document.querySelectorAll(sel).forEach(el => {
                        const nm = (el.innerText || el.getAttribute('aria-label') || '').trim();
                        if (nm && !vistos.has(nm) && nm.length < 80) {
                            vistos.add(nm);
                            nomes.push(nm);
                        }
                    });
                });
                return nomes;
            }""")
            resultado["abas_visitadas"] = nomes_abas

            estado_coleta["escopo"] = "todas_ufs"
            await selecionar_filtro_es(page, selecionar=False)
            await asyncio.sleep(2.5)

            for nome_aba in nomes_abas[:4]:
                estado_coleta["aba"] = nome_aba
                clicou = await page.evaluate(r"""(alvo) => {
                    const seletores = [
                        'button[role="tab"]',
                        '.navigation-wrapper button',
                        '.pageNavigator button',
                        'li[role="tab"]',
                        '[data-testid="page-navigation-item"]'
                    ];
                    for (const sel of seletores) {
                        for (const el of document.querySelectorAll(sel)) {
                            const nm = (el.innerText || el.getAttribute('aria-label') || '').trim();
                            if (nm === alvo) {
                                el.click();
                                return true;
                            }
                        }
                    }
                    return false;
                }""", nome_aba)
                if clicou:
                    await asyncio.sleep(3.5)

            estado_coleta["escopo"] = "espirito_santo"
            status_filtro = await selecionar_filtro_es(page, selecionar=True)
            resultado["filtro_es_status"] = status_filtro
            await asyncio.sleep(3.0)

            for nome_aba in (nomes_abas or ["Pagina_Inicial"]):
                estado_coleta["aba"] = nome_aba
                clicou = await page.evaluate(r"""(alvo) => {
                    const seletores = [
                        'button[role="tab"]',
                        '.navigation-wrapper button',
                        '.pageNavigator button',
                        'li[role="tab"]',
                        '[data-testid="page-navigation-item"]'
                    ];
                    for (const sel of seletores) {
                        for (const el of document.querySelectorAll(sel)) {
                            const nm = (el.innerText || el.getAttribute('aria-label') || '').trim();
                            if (nm === alvo) {
                                el.click();
                                return true;
                            }
                        }
                    }
                    return false;
                }""", nome_aba)
                if clicou:
                    await asyncio.sleep(3.5)
                    await selecionar_filtro_es(page, selecionar=True)
                    await asyncio.sleep(1.5)

            quadros_tela = await page.evaluate(r"""() => {
                const out = [];
                const vistos = new Set();
                document.querySelectorAll('.visualContainer, .card, svg text, [aria-label]').forEach(el => {
                    const txt = (el.innerText || el.getAttribute('aria-label') || '').trim();
                    if (txt.length > 6 && txt.length < 600 && !vistos.has(txt)) {
                        vistos.add(txt);
                        out.push(txt);
                    }
                });
                return out.slice(0, 300);
            }""")
            resultado["quadros_visuais"] = quadros_tela

            linhas_decodificadas = []
            for item in payloads_api:
                if "querydata" in item["url"]:
                    linhas_decodificadas.extend(
                        decodificar_dsr_powerbi(
                            item["body"],
                            contexto_aba=item.get("aba", "Geral"),
                            escopo_coleta=item.get("escopo", "geral"),
                        )
                    )

            resultado["total_respostas_api"] = len(payloads_api)
            resultado["registros_brutos"] = linhas_decodificadas
            resultado["sucesso"] = len(linhas_decodificadas) > 0 or len(quadros_tela) > 5

        except Exception as e:
            resultado["erro"] = str(e)
            print(f"   [ERRO NOVO CAGED] Falha na coleta do painel: {e}")
        finally:
            await browser.close()

    return resultado


def identificar_uf_registro(campos, rotulos):
    for nome_col, val in campos.items():
        if val is None:
            continue
        col_low = normalizar_chave_texto(nome_col)
        v_str = limpar_texto(val)
        v_low = normalizar_chave_texto(v_str)

        if any(k in col_low for k in ("uf", "unidade da federacao", "estado", "sigla uf", "cod uf")):
            v_limpo = re.sub(r"^\d{2}\s*[-–]\s*", "", v_low).strip()
            if v_limpo in MAPA_UF_SIGLA:
                cod, sigla, nome = MAPA_UF_SIGLA[v_limpo]
                return cod, sigla, nome
            if v_limpo in MAPA_UF_NOME:
                cod, sigla, nome = MAPA_UF_NOME[v_limpo]
                return cod, sigla, nome
            if v_str in UFS_BRASIL:
                sigla, nome = UFS_BRASIL[v_str]
                return v_str, sigla, nome

    for r in rotulos:
        chave = normalizar_chave_texto(r)
        chave_limpa = re.sub(r"^\d{2}\s*[-–]\s*", "", chave).strip()
        if chave_limpa in MAPA_UF_SIGLA:
            cod, sigla, nome = MAPA_UF_SIGLA[chave_limpa]
            return cod, sigla, nome
        if chave_limpa in MAPA_UF_NOME:
            cod, sigla, nome = MAPA_UF_NOME[chave_limpa]
            return cod, sigla, nome

    return None, None, None


def identificar_municipio_es(campos, rotulos):
    for nome_col, val in campos.items():
        if val is None:
            continue
        col_low = normalizar_chave_texto(nome_col)
        v_str = limpar_texto(val)
        if v_str in dict(MUNICIPIOS_ES_IBGE):
            return v_str, dict(MUNICIPIOS_ES_IBGE)[v_str]
        if "municipio" in col_low or "cidade" in col_low:
            chave = re.sub(r"\s*[\-/]\s*es$", "", normalizar_chave_texto(v_str)).strip()
            if chave in MAPA_MUN_IBGE:
                return MAPA_MUN_IBGE[chave]

    for r in rotulos:
        chave = re.sub(r"\s*[\-/]\s*es$", "", normalizar_chave_texto(r)).strip()
        if chave in MAPA_MUN_IBGE:
            return MAPA_MUN_IBGE[chave]

    return None, None


def extrair_hierarquia_cnae(campos, rotulos):
    hier = {
        "grande_agrupamento_cnae": "",
        "secao_cnae": "",
        "divisao_cnae": "",
        "grupo_cnae": "",
        "classe_cnae": "",
        "subclasse_cnae": "",
    }

    for nome_col, val in campos.items():
        if val is None or normalizar_numero(val) is not None:
            continue
        txt = limpar_texto(val)
        low = normalizar_chave_texto(nome_col)
        if not txt:
            continue

        if "grande agrupamento" in low or "grupamento" in low:
            hier["grande_agrupamento_cnae"] = txt
        elif "secao" in low:
            hier["secao_cnae"] = txt
        elif "divisao" in low:
            hier["divisao_cnae"] = txt
        elif "grupo" in low and "subgrupo" not in low:
            hier["grupo_cnae"] = txt
        elif "classe" in low and "subclasse" not in low:
            hier["classe_cnae"] = txt
        elif "subclasse" in low or "cnae" in low or "atividade" in low or "setor" in low:
            if not hier["subclasse_cnae"]:
                hier["subclasse_cnae"] = txt

    if not hier["subclasse_cnae"]:
        for r in rotulos:
            chave = normalizar_chave_texto(r)
            if re.match(r"^\d{7}\b", r.strip()) or "subclasse" in chave:
                hier["subclasse_cnae"] = r
                break

    if not hier["subclasse_cnae"]:
        for r in rotulos:
            chave = normalizar_chave_texto(r)
            if not chave or chave in MAPA_MUN_IBGE or chave in MAPA_UF_SIGLA or chave in MAPA_UF_NOME:
                continue
            if chave in MESES_MAP or re.fullmatch(r"20\d{2}", chave):
                continue
            if chave in ("masculino", "feminino", "homem", "mulher", "brasileira", "estrangeira"):
                continue
            hier["subclasse_cnae"] = r
            break

    return hier


def extrair_detalhes_trabalhador(campos, rotulos):
    det = {
        "genero": "",
        "faixa_idade": "",
        "nacionalidade": "",
        "tipo_contrato": "",
        "filtro_aprendiz": "",
        "filtro_intermitente": "",
        "filtro_temporario": "",
        "filtro_estrangeiro": "",
    }

    for nome_col, val in campos.items():
        if val is None or normalizar_numero(val) is not None:
            continue
        txt = limpar_texto(val)
        low = normalizar_chave_texto(nome_col)
        if not txt:
            continue

        if any(k in low for k in ("sexo", "genero")):
            det["genero"] = txt
        elif any(k in low for k in ("idade", "faixa etaria")):
            det["faixa_idade"] = txt
        elif "nacionalidade" in low:
            det["nacionalidade"] = txt
        elif any(k in low for k in ("tipo de contrato", "contrato", "vinculo")):
            det["tipo_contrato"] = txt
        elif "aprendiz" in low:
            det["filtro_aprendiz"] = txt
        elif "intermitente" in low:
            det["filtro_intermitente"] = txt
        elif "temporario" in low:
            det["filtro_temporario"] = txt
        elif "estrangeiro" in low:
            det["filtro_estrangeiro"] = txt

    for r in rotulos:
        low_r = normalizar_chave_texto(r)
        if not det["genero"] and low_r in ("masculino", "feminino", "homem", "mulher", "nao informado"):
            det["genero"] = r
        if not det["faixa_idade"] and re.search(r"\b(\d{1,2}\s*(?:a|ate|-)\s*\d{1,2}|65\s*(?:anos|\+)|menos de 18)\b", low_r):
            det["faixa_idade"] = r
        if not det["nacionalidade"] and any(k in low_r for k in ("brasileir", "estrangeir", "naturaliz")):
            det["nacionalidade"] = r
        if not det["tipo_contrato"] and any(k in low_r for k in ("prazo indeterminado", "prazo determinado", "intermitente", "aprendiz", "temporario")):
            det["tipo_contrato"] = r

    return det


def aplicar_metrica_no_mapa(mapa_dest, col_medida, valor_num):
    nome_low = normalizar_chave_texto(col_medida)
    if not nome_low or valor_num is None:
        return

    if "tempo" in nome_low and ("emprego" in nome_low or "medio" in nome_low or "meses" in nome_low):
        mapa_dest["tempo_medio_emprego_meses"] = round(float(valor_num), 2)
    elif "admiss" in nome_low and "salario" not in nome_low:
        mapa_dest["admissoes"] = int(round(valor_num))
    elif ("deslig" in nome_low or "demiss" in nome_low) and "salario" not in nome_low:
        mapa_dest["desligamentos"] = int(round(valor_num))
    elif "saldo" in nome_low:
        mapa_dest["saldo_empregos"] = int(round(valor_num))
    elif "estoque" in nome_low:
        mapa_dest["estoque_vinculos"] = int(round(valor_num))


def extrair_periodo_e_campos(campos, vals, cols):
    ano, mes_num, comp = None, None, ""
    rotulos = []
    medidas = []

    for nome_col, v in campos.items():
        col_low = normalizar_chave_texto(nome_col)
        num = normalizar_numero(v)

        if num is None and v is not None:
            v_str = limpar_texto(v)
            a_tmp, m_tmp, c_tmp = extrair_periodo(v_str)
            if a_tmp and not ano:
                ano = a_tmp
            if m_tmp and not mes_num:
                mes_num = m_tmp
            if c_tmp and not comp:
                comp = c_tmp
            if not a_tmp and not m_tmp and v_str:
                rotulos.append(v_str)
        elif num is not None:
            v_int_str = str(int(num)) if float(num).is_integer() else ""
            if re.fullmatch(r"20\d{2}(0[1-9]|1[0-2])", v_int_str):
                a_tmp, m_tmp, c_tmp = extrair_periodo(v_int_str)
                ano = a_tmp or ano
                mes_num = m_tmp or mes_num
                comp = c_tmp or comp
            elif float(num).is_integer() and 2000 <= int(num) <= 2050 and "ano" in col_low:
                ano = int(num)
            elif float(num).is_integer() and 1 <= int(num) <= 12 and ("mes" in col_low or "compet" in col_low):
                mes_num = int(num)
            else:
                medidas.append((nome_col, num))

    if not comp and ano and mes_num:
        comp = f"{MESES_NOME[mes_num]}/{ano}"
    elif not comp and ano:
        comp = str(ano)

    if not campos and vals:
        for idx_v, v in enumerate(vals):
            col_n = cols[idx_v] if idx_v < len(cols) else f"Metrica_{idx_v + 1}"
            num = normalizar_numero(v)
            if num is None and v is not None:
                rotulos.append(limpar_texto(v))
            elif num is not None:
                medidas.append((col_n, num))

    return ano, mes_num, comp, rotulos, medidas


def construir_tabulacoes_caged(dados_pbi, data_coleta):
    linhas_brutas = (dados_pbi or {}).get("registros_brutos") or []

    mapa_uf = {}
    mapa_es_cid = {}
    mapa_es_sub = {}

    for item in linhas_brutas:
        aba = item.get("aba") or "Geral"
        escopo = item.get("escopo") or "geral"
        cols = item.get("colunas") or []
        vals = item.get("valores") or []
        campos = item.get("campos") or {}
        if not vals and not campos:
            continue

        ano, mes_num, comp, rotulos, medidas = extrair_periodo_e_campos(campos, vals, cols)
        if not medidas:
            continue

        cod_uf, uf_sigla, uf_nome = identificar_uf_registro(campos, rotulos)
        cod_mun, nome_mun = identificar_municipio_es(campos, rotulos)
        hier_cnae = extrair_hierarquia_cnae(campos, rotulos)
        det_trab = extrair_detalhes_trabalhador(campos, rotulos)

        tem_recorte_setorial_ou_perfil = any(
            v for k, v in {**hier_cnae, **det_trab}.items() if v
        )

        if cod_uf and not cod_mun and not tem_recorte_setorial_ou_perfil:
            chave_u = (cod_uf, ano or 0, mes_num or 0, comp)
            reg_u = mapa_uf.setdefault(
                chave_u,
                {
                    "fonte_extracao": "powerbi_novo_caged",
                    "data_coleta": data_coleta[:10],
                    "codigo_uf": cod_uf,
                    "uf": uf_sigla,
                    "estado": uf_nome,
                    "ano": ano,
                    "mes_num": mes_num,
                    "mes": MESES_NOME.get(mes_num, "") if mes_num else "",
                    "competencia": comp,
                    "admissoes": None,
                    "desligamentos": None,
                    "saldo_empregos": None,
                    "estoque_vinculos": None,
                },
            )
            for col_m, val_m in medidas:
                aplicar_metrica_no_mapa(reg_u, col_m, val_m)

        eh_es = (cod_uf == "32") or (cod_mun is not None) or (escopo == "espirito_santo")
        if not eh_es and cod_uf is None:
            eh_es = True

        if not eh_es:
            continue

        if cod_mun and not tem_recorte_setorial_ou_perfil:
            chave_c = (cod_mun, ano or 0, mes_num or 0, comp)
            reg_c = mapa_es_cid.setdefault(
                chave_c,
                {
                    "fonte_extracao": "powerbi_novo_caged",
                    "data_coleta": data_coleta[:10],
                    "codigo_uf": "32",
                    "uf": "ES",
                    "codigo_ibge": cod_mun,
                    "municipio": nome_mun,
                    "ano": ano,
                    "mes_num": mes_num,
                    "mes": MESES_NOME.get(mes_num, "") if mes_num else "",
                    "competencia": comp,
                    "admissoes": None,
                    "desligamentos": None,
                    "saldo_empregos": None,
                    "estoque_vinculos": None,
                    "tempo_medio_emprego_meses": None,
                },
            )
            for col_m, val_m in medidas:
                aplicar_metrica_no_mapa(reg_c, col_m, val_m)

        if tem_recorte_setorial_ou_perfil or (not cod_uf and not cod_mun):
            chave_s = (
                ano or 0,
                mes_num or 0,
                comp,
                cod_mun or "",
                normalizar_chave_texto(hier_cnae["grande_agrupamento_cnae"]),
                normalizar_chave_texto(hier_cnae["secao_cnae"]),
                normalizar_chave_texto(hier_cnae["divisao_cnae"]),
                normalizar_chave_texto(hier_cnae["grupo_cnae"]),
                normalizar_chave_texto(hier_cnae["classe_cnae"]),
                normalizar_chave_texto(hier_cnae["subclasse_cnae"]),
                normalizar_chave_texto(det_trab["genero"]),
                normalizar_chave_texto(det_trab["faixa_idade"]),
                normalizar_chave_texto(det_trab["nacionalidade"]),
                normalizar_chave_texto(det_trab["tipo_contrato"]),
                normalizar_chave_texto(det_trab["filtro_aprendiz"]),
                normalizar_chave_texto(det_trab["filtro_intermitente"]),
                normalizar_chave_texto(det_trab["filtro_temporario"]),
                normalizar_chave_texto(det_trab["filtro_estrangeiro"]),
            )
            reg_s = mapa_es_sub.setdefault(
                chave_s,
                {
                    "fonte_extracao": "powerbi_novo_caged",
                    "data_coleta": data_coleta[:10],
                    "codigo_uf": "32",
                    "uf": "ES",
                    "codigo_ibge": cod_mun or "",
                    "municipio": nome_mun or "",
                    "ano": ano,
                    "mes_num": mes_num,
                    "mes": MESES_NOME.get(mes_num, "") if mes_num else "",
                    "competencia": comp,
                    "grande_agrupamento_cnae": hier_cnae["grande_agrupamento_cnae"],
                    "secao_cnae": hier_cnae["secao_cnae"],
                    "divisao_cnae": hier_cnae["divisao_cnae"],
                    "grupo_cnae": hier_cnae["grupo_cnae"],
                    "classe_cnae": hier_cnae["classe_cnae"],
                    "subclasse_cnae": hier_cnae["subclasse_cnae"],
                    "genero": det_trab["genero"],
                    "faixa_idade": det_trab["faixa_idade"],
                    "nacionalidade": det_trab["nacionalidade"],
                    "tipo_contrato": det_trab["tipo_contrato"],
                    "filtro_aprendiz": det_trab["filtro_aprendiz"],
                    "filtro_intermitente": det_trab["filtro_intermitente"],
                    "filtro_temporario": det_trab["filtro_temporario"],
                    "filtro_estrangeiro": det_trab["filtro_estrangeiro"],
                    "admissoes": None,
                    "desligamentos": None,
                    "saldo_empregos": None,
                    "estoque_vinculos": None,
                    "tempo_medio_emprego_meses": None,
                    "aba_painel": aba,
                },
            )
            for col_m, val_m in medidas:
                aplicar_metrica_no_mapa(reg_s, col_m, val_m)

    return list(mapa_uf.values()), list(mapa_es_cid.values()), list(mapa_es_sub.values())


def mesclar_historico(caminho_existente, novos, fn_chave, fn_sort):
    existentes = carregar_json(caminho_existente, [])
    mapa = {fn_chave(r): r for r in existentes}
    for r in novos:
        mapa[fn_chave(r)] = r
    consolidado = list(mapa.values())
    consolidado.sort(key=fn_sort)
    return consolidado


def gerar_resumo_mensal_es(consolidado_uf, consolidado_cid, consolidado_sub):
    por_comp = {}

    for r in consolidado_uf:
        if r.get("codigo_uf") != "32":
            continue
        comp = limpar_texto(r.get("competencia"))
        if not comp:
            continue
        item = por_comp.setdefault(
            comp,
            {
                "codigo_ibge": "32",
                "ente": "Espírito Santo",
                "ano": r.get("ano"),
                "mes_num": r.get("mes_num"),
                "mes": r.get("mes") or "",
                "competencia": comp,
                "admissoes": None,
                "desligamentos": None,
                "saldo_empregos": None,
                "estoque_vinculos": None,
                "tempo_medio_emprego_meses": None,
            },
        )
        for k in ("admissoes", "desligamentos", "saldo_empregos", "estoque_vinculos"):
            if r.get(k) is not None:
                item[k] = r.get(k)

    for fonte_lista in (consolidado_cid, consolidado_sub):
        for r in fonte_lista:
            comp = limpar_texto(r.get("competencia"))
            if comp in por_comp and r.get("tempo_medio_emprego_meses") is not None:
                if por_comp[comp].get("tempo_medio_emprego_meses") is None:
                    por_comp[comp]["tempo_medio_emprego_meses"] = r.get("tempo_medio_emprego_meses")

    saida = [
        por_comp[k]
        for k in sorted(por_comp.keys(), key=lambda c: (por_comp[c]["ano"] or 0, por_comp[c]["mes_num"] or 0, c))
    ]
    salvar_json(ARQUIVO_RESUMO_JSON, saida)
    salvar_csv(ARQUIVO_RESUMO_CSV, saida)


async def main():
    base_bruta = carregar_json(
        ARQUIVO_BRUTO,
        {
            "ultima_atualizacao": "",
            "painel": {},
        },
    )

    agora_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    if MODO_EXECUCAO == "apenas_tabular":
        painel_salvo = base_bruta.get("painel") or {}
        novos_uf, novos_cid, novos_sub = construir_tabulacoes_caged(
            painel_salvo, base_bruta.get("ultima_atualizacao", agora_str)
        )
    else:
        print("Coletando Painel Power BI do Novo CAGED (UFs, ES Municípios e ES Subclasse/Perfil)...")
        dados_pbi = await coletar_novo_caged()
        if dados_pbi.get("sucesso"):
            base_bruta["painel"] = dados_pbi
            base_bruta["ultima_atualizacao"] = agora_str
            salvar_json(ARQUIVO_BRUTO, base_bruta)
        novos_uf, novos_cid, novos_sub = construir_tabulacoes_caged(
            base_bruta.get("painel") or {}, agora_str
        )

    cols_uf = [
        "fonte_extracao", "data_coleta", "codigo_uf", "uf", "estado",
        "ano", "mes_num", "mes", "competencia",
        "admissoes", "desligamentos", "saldo_empregos", "estoque_vinculos",
    ]
    consolidado_uf = mesclar_historico(
        ARQUIVO_UF_JSON,
        novos_uf,
        lambda r: (str(r.get("codigo_uf") or ""), int(r.get("ano") or 0), int(r.get("mes_num") or 0), limpar_texto(r.get("competencia"))),
        lambda r: (int(r.get("ano") or 0), int(r.get("mes_num") or 0), str(r.get("uf") or "")),
    )
    salvar_json(ARQUIVO_UF_JSON, consolidado_uf)
    salvar_csv(ARQUIVO_UF_CSV, consolidado_uf, cols_uf)

    cols_cid = [
        "fonte_extracao", "data_coleta", "codigo_uf", "uf", "codigo_ibge", "municipio",
        "ano", "mes_num", "mes", "competencia",
        "admissoes", "desligamentos", "saldo_empregos", "estoque_vinculos", "tempo_medio_emprego_meses",
    ]
    consolidado_cid = mesclar_historico(
        ARQUIVO_ES_CIDADE_JSON,
        novos_cid,
        lambda r: (str(r.get("codigo_ibge") or ""), int(r.get("ano") or 0), int(r.get("mes_num") or 0), limpar_texto(r.get("competencia"))),
        lambda r: (int(r.get("ano") or 0), int(r.get("mes_num") or 0), str(r.get("codigo_ibge") or "")),
    )
    salvar_json(ARQUIVO_ES_CIDADE_JSON, consolidado_cid)
    salvar_csv(ARQUIVO_ES_CIDADE_CSV, consolidado_cid, cols_cid)

    cols_sub = [
        "fonte_extracao", "data_coleta", "codigo_uf", "uf", "codigo_ibge", "municipio",
        "ano", "mes_num", "mes", "competencia",
        "grande_agrupamento_cnae", "secao_cnae", "divisao_cnae", "grupo_cnae", "classe_cnae", "subclasse_cnae",
        "genero", "faixa_idade", "nacionalidade", "tipo_contrato",
        "filtro_aprendiz", "filtro_intermitente", "filtro_temporario", "filtro_estrangeiro",
        "admissoes", "desligamentos", "saldo_empregos", "estoque_vinculos", "tempo_medio_emprego_meses",
        "aba_painel",
    ]
    consolidado_sub = mesclar_historico(
        ARQUIVO_ES_SUBCLASSE_JSON,
        novos_sub,
        lambda r: (
            int(r.get("ano") or 0),
            int(r.get("mes_num") or 0),
            limpar_texto(r.get("competencia")),
            str(r.get("codigo_ibge") or ""),
            normalizar_chave_texto(r.get("grande_agrupamento_cnae")),
            normalizar_chave_texto(r.get("secao_cnae")),
            normalizar_chave_texto(r.get("divisao_cnae")),
            normalizar_chave_texto(r.get("grupo_cnae")),
            normalizar_chave_texto(r.get("classe_cnae")),
            normalizar_chave_texto(r.get("subclasse_cnae")),
            normalizar_chave_texto(r.get("genero")),
            normalizar_chave_texto(r.get("faixa_idade")),
            normalizar_chave_texto(r.get("nacionalidade")),
            normalizar_chave_texto(r.get("tipo_contrato")),
            normalizar_chave_texto(r.get("filtro_aprendiz")),
            normalizar_chave_texto(r.get("filtro_intermitente")),
            normalizar_chave_texto(r.get("filtro_temporario")),
            normalizar_chave_texto(r.get("filtro_estrangeiro")),
        ),
        lambda r: (
            int(r.get("ano") or 0),
            int(r.get("mes_num") or 0),
            str(r.get("codigo_ibge") or ""),
            str(r.get("subclasse_cnae") or ""),
        ),
    )
    salvar_json(ARQUIVO_ES_SUBCLASSE_JSON, consolidado_sub)
    salvar_csv(ARQUIVO_ES_SUBCLASSE_CSV, consolidado_sub, cols_sub)

    gerar_resumo_mensal_es(consolidado_uf, consolidado_cid, consolidado_sub)

    print(
        f"[NOVO CAGED] UFs: {len(consolidado_uf)} ({ARQUIVO_UF_CSV}) | "
        f"ES Cidades: {len(consolidado_cid)} ({ARQUIVO_ES_CIDADE_CSV}) | "
        f"ES Subclasse/Perfil: {len(consolidado_sub)} ({ARQUIVO_ES_SUBCLASSE_CSV})"
    )


if __name__ == "__main__":
    asyncio.run(main())
