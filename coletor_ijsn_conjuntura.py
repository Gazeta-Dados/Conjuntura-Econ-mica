import os
import re
import csv
import json
import asyncio
import unicodedata
from datetime import datetime
from urllib.parse import urljoin
from playwright.async_api import async_playwright

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "atualizar")  # 'atualizar' ou 'apenas_tabular'

URL_CONJUNTURA_IJSN = "https://ijsn.es.gov.br/paineis-interativos/conjuntura-economica"

PASTA_DADOS = "dados"
os.makedirs(PASTA_DADOS, exist_ok=True)

ARQUIVO_BRUTO = os.path.join(PASTA_DADOS, "conjuntura_es_bruto.json")
ARQUIVO_GERAL_JSON = os.path.join(PASTA_DADOS, "conjuntura_es_geral.json")
ARQUIVO_GERAL_CSV = os.path.join(PASTA_DADOS, "conjuntura_es_geral.csv")
ARQUIVO_SUBSETORES_JSON = os.path.join(PASTA_DADOS, "conjuntura_es_subsetores.json")
ARQUIVO_SUBSETORES_CSV = os.path.join(PASTA_DADOS, "conjuntura_es_subsetores.csv")

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    )
}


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


def extrair_periodo(texto):
    t = limpar_texto(texto)
    if not t:
        return None, ""
    low = normalizar_chave(t)

    m_tri_ano = re.search(r"\b([1-4])\s*(?:o|º|°)?\s*(?:tri|trimestre)[\s/.\-]*(?:de\s*)?(20\d{2})\b", low)
    if m_tri_ano:
        tri = int(m_tri_ano.group(1))
        ano = int(m_tri_ano.group(2))
        return ano, f"{tri}º Tri/{ano}"

    m_ano_tri = re.search(r"\b(20\d{2})[\s./\-]*[tT]?([1-4])\b", low)
    if m_ano_tri:
        ano = int(m_ano_tri.group(1))
        tri = int(m_ano_tri.group(2))
        return ano, f"{tri}º Tri/{ano}"

    m_iso = re.search(r"\b(20\d{2})[/\-](0?[1-9]|1[0-2])\b", t)
    if m_iso:
        ano = int(m_iso.group(1))
        mes = int(m_iso.group(2))
        return ano, f"{mes:02d}/{ano}"

    m_mes_ano = re.search(
        r"\b(jan(?:eiro)?|fev(?:ereiro)?|mar(?:ço|co)?|abr(?:il)?|mai(?:o)?|jun(?:ho)?|"
        r"jul(?:ho)?|ago(?:sto)?|set(?:embro)?|out(?:ubro)?|nov(?:embro)?|dez(?:embro)?)"
        r"[\s/.\-]*(?:de\s*)?(20\d{2})\b",
        low,
    )
    if m_mes_ano:
        ano = int(m_mes_ano.group(2))
        return ano, f"{m_mes_ano.group(1)[:3].capitalize()}/{ano}"

    m_ano = re.fullmatch(r"(19\d{2}|20\d{2})", t)
    if m_ano:
        ano = int(m_ano.group(1))
        return ano, str(ano)

    m_ano_solto = re.search(r"\b(20\d{2})\b", t)
    if m_ano_solto:
        ano = int(m_ano_solto.group(1))
        return ano, str(ano)

    return None, ""


def identificar_setor_macro(texto):
    low = normalizar_chave(texto)
    if "industr" in low or "extrativ" in low or "transformac" in low or "construc" in low:
        return "Indústria"
    if "comerc" in low or "varej" in low or "atacad" in low or "veiculo" in low:
        return "Comércio"
    if "servic" in low or "transporte" in low or "alojamento" in low or "alimentacao" in low or "tic" in low:
        return "Serviços"
    if "agricult" in low or "agropec" in low or "pecuaria" in low:
        return "Agropecuária"
    if "inflac" in low or "ipca" in low or "preco" in low:
        return "Inflação"
    if "trabalho" in low or "emprego" in low or "desemprego" in low or "caged" in low or "pnad" in low:
        return "Mercado de Trabalho"
    if "comercio exterior" in low or "export" in low or "import" in low or "balanca" in low:
        return "Comércio Exterior"
    return ""


def decodificar_dsr_powerbi(payload, contexto_aba="Geral", contexto_filtro=""):
    extraidos = []
    if not isinstance(payload, dict):
        return extraidos

    for res in payload.get("results") or []:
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
                        pares = {
                            (nomes_colunas[i] if i < len(nomes_colunas) else f"Coluna_{i + 1}"): valores_linha[i]
                            for i in range(len(valores_linha))
                        }
                        extraidos.append({
                            "aba": contexto_aba,
                            "filtro": contexto_filtro,
                            "colunas": nomes_colunas,
                            "valores": valores_linha,
                            "campos": pares,
                        })

    return extraidos


async def aceitar_cookies_ijsn(page):
    try:
        clicou = await page.evaluate(r"""() => {
            const botoes = Array.from(document.querySelectorAll('button, a, input[type="button"]'));
            for (const b of botoes) {
                const txt = (b.innerText || b.value || '').trim().toLowerCase();
                if (txt === 'aceitar todos' || txt === 'aceitar tudo e fechar' || txt.includes('aceitar todos')) {
                    b.click();
                    return txt;
                }
            }
            return '';
        }""")
        if clicou:
            print(f"   [COOKIES IJSN] Banner aceito: '{clicou}'")
            await asyncio.sleep(3.0)
    except Exception:
        pass


async def coletar_conjuntura_ijsn():
    resultado = {
        "sucesso": False,
        "url_pagina": URL_CONJUNTURA_IJSN,
        "urls_powerbi": [],
        "abas_visitadas": [],
        "filtros_explorados": [],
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

        estado = {"aba": "Pagina_Inicial", "filtro": "padrao"}
        payloads_api = []
        urls_pbi = set()

        async def on_response(response):
            try:
                u = response.url
                if "powerbi.com" in u or "app.powerbi.com" in u:
                    urls_pbi.add(u)
                if ("querydata" in u or "conceptualschema" in u) and response.status == 200:
                    ct = response.headers.get("content-type", "")
                    if "application/json" in ct:
                        body = await response.json()
                        payloads_api.append({
                            "aba": estado["aba"],
                            "filtro": estado["filtro"],
                            "url": u,
                            "body": body,
                        })
            except Exception:
                pass

        page.on("response", on_response)

        try:
            await page.goto(URL_CONJUNTURA_IJSN, wait_until="networkidle", timeout=90000)
            await asyncio.sleep(4.0)
            await aceitar_cookies_ijsn(page)

            # Aguarda o iframe do Power BI ser injetado na página após aceitar cookies
            try:
                await page.wait_for_selector('iframe[src*="powerbi"]', timeout=15000)
            except Exception:
                pass

            iframes_src = await page.evaluate(r"""() => {
                return Array.from(document.querySelectorAll('iframe'))
                    .map(f => f.src || f.getAttribute('data-src') || '')
                    .filter(Boolean);
            }""")
            html_pagina = await page.content()
            links_regex = re.findall(r'https://app\.powerbi\.com/view\?[^"\'\s<>]+', html_pagina)

            url_embed_pbi = ""
            for src in iframes_src:
                full_src = urljoin(URL_CONJUNTURA_IJSN, src)
                if "powerbi" in full_src.lower():
                    urls_pbi.add(full_src)
                    if not url_embed_pbi:
                        url_embed_pbi = full_src
            for lk in links_regex:
                lk_limpo = lk.replace("&amp;", "&")
                urls_pbi.add(lk_limpo)
                if not url_embed_pbi:
                    url_embed_pbi = lk_limpo

            print(f"   [DEBUG IJSN] Iframes encontrados: {len(iframes_src)} | URL PowerBI: {url_embed_pbi[:120]}")

            pbi_page = page
            if url_embed_pbi:
                pbi_page = await context.new_page()
                pbi_page.on("response", on_response)
                await pbi_page.goto(url_embed_pbi, wait_until="networkidle", timeout=90000)
                await asyncio.sleep(7.0)

            resultado["urls_powerbi"] = sorted(urls_pbi)

            # Procura tanto abas padrão do rodapé do Power BI quanto botões de navegação internos do painel
            nomes_abas = await pbi_page.evaluate(r"""() => {
                const seletores = [
                    'button[role="tab"]',
                    '.navigation-wrapper button',
                    '.pageNavigator button',
                    'li[role="tab"]',
                    '[data-testid="page-navigation-item"]',
                    '.visual-actionButton [aria-label]',
                    '[role="button"][aria-label]'
                ];
                const out = [];
                const vistos = new Set();
                const ignorar = new Set(['fechar', 'close', 'menu', 'ajuda', 'help', 'zoom in', 'zoom out', 'reset']);
                seletores.forEach(sel => {
                    document.querySelectorAll(sel).forEach(el => {
                        const nm = (el.innerText || el.getAttribute('aria-label') || '').trim();
                        if (nm && !vistos.has(nm) && nm.length >= 2 && nm.length < 70 && !ignorar.has(nm.toLowerCase())) {
                            vistos.add(nm);
                            out.push(nm);
                        }
                    });
                });
                return out.slice(0, 25);
            }""")
            resultado["abas_visitadas"] = nomes_abas
            print(f"   [DEBUG IJSN] Abas/botões detectados ({len(nomes_abas)}): {nomes_abas}")

            abas_para_visitar = nomes_abas if nomes_abas else ["Pagina_Inicial"]

            for nome_aba in abas_para_visitar:
                estado["aba"] = nome_aba
                estado["filtro"] = f"aba:{nome_aba}"
                if nomes_abas:
                    await pbi_page.evaluate(r"""(alvo) => {
                        const seletores = [
                            'button[role="tab"]',
                            '.navigation-wrapper button',
                            '.pageNavigator button',
                            'li[role="tab"]',
                            '[data-testid="page-navigation-item"]',
                            '.visual-actionButton [aria-label]',
                            '[role="button"][aria-label]'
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
                    await asyncio.sleep(4.0)

                # Abre dropdowns de filtros na aba para revelar opções ocultas (anos, subsetores, atividades)
                await pbi_page.evaluate(r"""async () => {
                    const dds = Array.from(document.querySelectorAll('.slicer-dropdown-menu'));
                    for (const dd of dds) {
                        try {
                            dd.click();
                            await new Promise(r => setTimeout(r, 900));
                        } catch (e) {}
                    }
                }""")

                opcoes_aba = await pbi_page.evaluate(r"""() => {
                    const els = Array.from(document.querySelectorAll('.slicerText, [role="option"], [role="checkbox"], option'));
                    const achados = [];
                    const vistos = new Set();
                    for (const el of els) {
                        const txt = (el.innerText || el.getAttribute('title') || '').trim();
                        if (txt && txt.length < 130 && !vistos.has(txt)) {
                            vistos.add(txt);
                            achados.push(txt);
                        }
                    }
                    return achados.slice(0, 80);
                }""")

                for op_txt in opcoes_aba[:40]:
                    clicou_op = await pbi_page.evaluate(r"""(alvo) => {
                        const els = Array.from(document.querySelectorAll('.slicerText, [role="option"], [role="checkbox"]'));
                        for (const el of els) {
                            const txt = (el.innerText || el.getAttribute('title') || '').trim();
                            if (txt === alvo) {
                                el.click();
                                return true;
                            }
                        }
                        return false;
                    }""", op_txt)
                    if clicou_op:
                        estado["filtro"] = f"{nome_aba} | {op_txt}"
                        resultado["filtros_explorados"].append(estado["filtro"])
                        await asyncio.sleep(2.0)

                quadros = await pbi_page.evaluate(r"""() => {
                    const out = [];
                    const vistos = new Set();
                    document.querySelectorAll('.visualContainer, .card, svg text, [aria-label]').forEach(el => {
                        const txt = (el.innerText || el.getAttribute('aria-label') || '').trim();
                        if (txt.length > 5 && txt.length < 600 && !vistos.has(txt)) {
                            vistos.add(txt);
                            out.push(txt);
                        }
                    });
                    return out.slice(0, 250);
                }""")
                resultado["quadros_visuais"].extend(quadros)

            linhas_decodificadas = []
            for item in payloads_api:
                if "querydata" in item["url"]:
                    linhas_decodificadas.extend(
                        decodificar_dsr_powerbi(
                            item["body"],
                            contexto_aba=item.get("aba", "Geral"),
                            contexto_filtro=item.get("filtro", ""),
                        )
                    )

            resultado["total_respostas_api"] = len(payloads_api)
            resultado["registros_brutos"] = linhas_decodificadas
            resultado["sucesso"] = len(linhas_decodificadas) > 0 or len(resultado["quadros_visuais"]) > 5
            print(
                f"   [DEBUG IJSN] Respostas API: {len(payloads_api)} | "
                f"Linhas DSR decodificadas: {len(linhas_decodificadas)} | "
                f"Quadros visuais: {len(resultado['quadros_visuais'])}"
            )

        except Exception as e:
            resultado["erro"] = str(e)
            print(f"   [ERRO CONJUNTURA IJSN] Falha na coleta: {e}")
        finally:
            await browser.close()

    return resultado


def processar_conjuntura(dados_brutos, data_coleta):
    linhas = (dados_brutos or {}).get("registros_brutos") or []

    mapa_geral = {}
    mapa_subsetores = {}

    for item in linhas:
        aba = limpar_texto(item.get("aba") or "Geral")
        filtro = limpar_texto(item.get("filtro") or "")
        campos = item.get("campos") or {}
        if not campos:
            continue

        ano = None
        periodo = ""
        rotulos_texto = []
        medidas = {}

        for nome_col, v in campos.items():
            num = normalizar_numero(v)
            if num is None and v is not None:
                v_str = limpar_texto(v)
                a_tmp, p_tmp = extrair_periodo(v_str)
                if a_tmp and not ano:
                    ano = a_tmp
                if p_tmp and not periodo:
                    periodo = p_tmp
                if v_str and not p_tmp:
                    rotulos_texto.append((nome_col, v_str))
            elif num is not None:
                col_low = normalizar_chave(nome_col)
                if float(num).is_integer() and 1990 <= int(num) <= 2050 and "ano" in col_low:
                    ano = int(num)
                    if not periodo:
                        periodo = str(ano)
                else:
                    medidas[nome_col or f"Metrica_{len(medidas) + 1}"] = num

        if not medidas:
            continue

        if not ano:
            ano, periodo_filtro = extrair_periodo(f"{aba} {filtro}")
            if periodo_filtro and not periodo:
                periodo = periodo_filtro

        texto_contexto = f"{aba} {filtro} " + " ".join(r_val for _, r_val in rotulos_texto)
        setor_macro = identificar_setor_macro(texto_contexto)

        subsetor = ""
        for col_n, r_val in rotulos_texto:
            col_low = normalizar_chave(col_n)
            if any(k in col_low for k in ("subsetor", "setor", "atividade", "segmento", "categoria", "grupo", "divisao", "classe")):
                subsetor = r_val
                break
        if not subsetor and rotulos_texto:
            for _, r_val in rotulos_texto:
                if not re.fullmatch(r"(19|20)\d{2}", r_val) and len(r_val) > 2:
                    subsetor = r_val
                    break

        if setor_macro in ("Indústria", "Comércio", "Serviços", "Agropecuária") or subsetor:
            setor_final = setor_macro or "Outros Setores"
            chave_sub = (
                ano or 0,
                normalizar_chave(periodo),
                normalizar_chave(setor_final),
                normalizar_chave(subsetor),
                normalizar_chave(aba),
            )
            reg_sub = mapa_subsetores.setdefault(
                chave_sub,
                {
                    "fonte_extracao": "ijsn_conjuntura_economica",
                    "data_coleta": data_coleta[:10],
                    "uf": "ES",
                    "ano": ano,
                    "periodo": periodo,
                    "setor": setor_final,
                    "subsetor": subsetor,
                    "aba_painel": aba,
                },
            )
            reg_sub.update(medidas)
        else:
            chave_ger = (
                ano or 0,
                normalizar_chave(periodo),
                normalizar_chave(aba),
                normalizar_chave(subsetor),
            )
            reg_ger = mapa_geral.setdefault(
                chave_ger,
                {
                    "fonte_extracao": "ijsn_conjuntura_economica",
                    "data_coleta": data_coleta[:10],
                    "uf": "ES",
                    "ano": ano,
                    "periodo": periodo,
                    "indicador_ou_tema": subsetor or setor_macro or aba,
                    "aba_painel": aba,
                },
            )
            reg_ger.update(medidas)

    lista_geral = sorted(
        mapa_geral.values(),
        key=lambda r: (int(r.get("ano") or 0), str(r.get("periodo") or ""), str(r.get("indicador_ou_tema") or "")),
    )
    lista_sub = sorted(
        mapa_subsetores.values(),
        key=lambda r: (
            int(r.get("ano") or 0),
            str(r.get("periodo") or ""),
            str(r.get("setor") or ""),
            str(r.get("subsetor") or ""),
        ),
    )
    return lista_geral, lista_sub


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
        geral, subsetores = processar_conjuntura(
            painel_salvo, base_bruta.get("ultima_atualizacao", agora_str)
        )
    else:
        print("Coletando Conjuntura Econômica do IJSN (todos os anos, setores e subsetores)...")
        dados_pbi = await coletar_conjuntura_ijsn()
        base_bruta["painel"] = dados_pbi
        base_bruta["ultima_atualizacao"] = agora_str
        salvar_json(ARQUIVO_BRUTO, base_bruta)
        geral, subsetores = processar_conjuntura(dados_pbi, agora_str)

    cols_geral = ["fonte_extracao", "data_coleta", "uf", "ano", "periodo", "indicador_ou_tema", "aba_painel"]
    cols_sub = ["fonte_extracao", "data_coleta", "uf", "ano", "periodo", "setor", "subsetor", "aba_painel"]

    salvar_json(ARQUIVO_GERAL_JSON, geral)
    salvar_csv(ARQUIVO_GERAL_CSV, geral, cols_geral)

    salvar_json(ARQUIVO_SUBSETORES_JSON, subsetores)
    salvar_csv(ARQUIVO_SUBSETORES_CSV, subsetores, cols_sub)

    print(
        f"[CONJUNTURA IJSN] Geral: {len(geral)} ({ARQUIVO_GERAL_CSV}) | "
        f"Setores/Subsetores: {len(subsetores)} ({ARQUIVO_SUBSETORES_CSV})"
    )


if __name__ == "__main__":
    asyncio.run(main())
