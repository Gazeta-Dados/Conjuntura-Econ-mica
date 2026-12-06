import os
import re
import csv
import json
import hashlib
import unicodedata
from io import BytesIO
from datetime import datetime
from urllib.parse import urljoin

import requests
import openpyxl
from bs4 import BeautifulSoup

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "atualizar")  # 'atualizar' ou 'apenas_tabular'

URL_IAE_FINDES = "https://observatoriofindes.com.br/iae-findes/"

PASTA_DADOS = "dados"
os.makedirs(PASTA_DADOS, exist_ok=True)

ARQUIVO_BRUTO = os.path.join(PASTA_DADOS, "iae_findes_bruto.json")
ARQUIVO_TABULAR_JSON = os.path.join(PASTA_DADOS, "iae_findes_tabular.json")
ARQUIVO_TABULAR_CSV = os.path.join(PASTA_DADOS, "iae_findes_tabular.csv")

# Arquivos derivados de resumo (geral e setorial)
ARQUIVO_GERAL_JSON = os.path.join(PASTA_DADOS, "iae_findes_geral.json")
ARQUIVO_GERAL_CSV = os.path.join(PASTA_DADOS, "iae_findes_geral.csv")
ARQUIVO_SUBSETORES_JSON = os.path.join(PASTA_DADOS, "iae_findes_subsetores.json")
ARQUIVO_SUBSETORES_CSV = os.path.join(PASTA_DADOS, "iae_findes_subsetores.csv")

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    )
}

GUIAS_IGNORADAS = {"capa", "sumario", "sumário", "notas", "dicionario", "dicionário", "apresentacao", "apresentação"}
MAPA_ROMANO_TRIM = {"I": "1T", "II": "2T", "III": "3T", "IV": "4T"}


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


def linha_e_rodape_ou_nota(texto):
    t = normalizar_chave(texto)
    if not t:
        return True
    prefixos = (
        "fonte:",
        "elaboracao:",
        "nota:",
        "notas:",
        "obs:",
        "observacao:",
        "* ",
        "** ",
        "*** ",
    )
    return any(t.startswith(p) for p in prefixos)


def extrair_ano_trimestre(texto):
    """Extrai (ano, trimestre padronizado '1T'..'4T') de rótulos como '2026.II', '2º tri/2026', '2026 T2', 'II', etc."""
    t = limpar_texto(texto)
    if not t:
        return None, ""

    t_limpo = re.sub(r"[*ᵖpP¹²³]+$", "", t).strip()
    low = normalizar_chave(t_limpo)

    m_ano_rom = re.search(r"\b(19\d{2}|20\d{2})[./\-_T\s]+(IV|III|II|I)\b", t_limpo, re.I)
    if m_ano_rom:
        return int(m_ano_rom.group(1)), MAPA_ROMANO_TRIM.get(m_ano_rom.group(2).upper(), "")

    m_ano_num = re.search(r"\b(19\d{2}|20\d{2})[./\-_T\s]+([1-4])(?:o|º|°|t|ºt)?\b", low)
    if m_ano_num:
        return int(m_ano_num.group(1)), f"{m_ano_num.group(2)}T"

    m_tri_ano = re.search(
        r"\b([1-4])\s*(?:o|º|°)?\s*(?:t(?:rim(?:estre)?)?)[\s/.\-]*(?:de\s*)?(20\d{2}|\d{2})\b",
        low,
    )
    if m_tri_ano:
        tri = m_tri_ano.group(1)
        ano_raw = int(m_tri_ano.group(2))
        ano = ano_raw if ano_raw >= 2000 else (2000 + ano_raw)
        return ano, f"{tri}T"

    m_ano = re.search(r"\b(19\d{2}|20\d{2})\b", t_limpo)
    ano = int(m_ano.group(1)) if m_ano else None

    trim = ""
    m_num = re.search(r"\b([1-4])\s*(?:o|º|°)?\s*(?:t(?:rim(?:estre)?)?)\b", low)
    if m_num:
        trim = f"{m_num.group(1)}T"
    else:
        m_rom = re.fullmatch(r"(IV|III|II|I)", t_limpo, re.I)
        if m_rom:
            trim = MAPA_ROMANO_TRIM.get(m_rom.group(1).upper(), "")

    return ano, trim


def classificar_setor_iae(texto):
    low = normalizar_chave(texto)
    if "agro" in low or "agricult" in low or "pecuaria" in low:
        return "Agropecuária"
    if "extrativ" in low:
        return "Indústria Extrativa"
    if "transformac" in low:
        return "Indústria de Transformação"
    if "construc" in low:
        return "Construção Civil"
    if "eletric" in low or "energia" in low or "saneamento" in low or "siup" in low:
        return "Eletricidade, Gás e Água (SIUP)"
    if "industr" in low:
        return "Indústria (Geral)"
    if "comerc" in low or "varej" in low:
        return "Comércio"
    if "transport" in low or "correio" in low:
        return "Transportes, Armazenagem e Correio"
    if "alojamento" in low or "alimentacao" in low:
        return "Alojamento e Alimentação"
    if "informac" in low or "comunicac" in low:
        return "Informação e Comunicação"
    if "financ" in low or "segur" in low:
        return "Atividades Financeiras e Seguros"
    if "imobiliar" in low:
        return "Atividades Imobiliárias"
    if "administrac" in low or "public" in low or "apu" in low:
        return "Administração Pública"
    if "servic" in low:
        return "Serviços (Geral)"
    if "imposto" in low:
        return "Impostos sobre Produtos"
    if "iae" in low or "pib" in low or "geral" in low or "total" in low or "valor adicionado" in low:
        return "IAE-Findes (Geral / PIB ES)"
    return "IAE-Findes (Geral / PIB ES)"


def localizar_ultima_planilha_iae():
    """Localiza e ordena as planilhas Excel (.xlsx/.xls) publicadas em https://observatoriofindes.com.br/iae-findes/."""
    resp = requests.get(URL_IAE_FINDES, headers=HEADERS_HTTP, timeout=45)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")

    # Mapeia abas/painéis de ano do Elementor/WordPress (ex.: tab 2026, 2025, 2024...)
    mapa_anos_paineis = {}
    anos_tabs = []
    for el in soup.find_all(["button", "a", "div", "li", "span"]):
        txt_el = limpar_texto(el.get_text(" ", strip=True))
        if re.fullmatch(r"20\d{2}", txt_el):
            ano_tab = int(txt_el)
            anos_tabs.append(ano_tab)
            ctrl = el.get("aria-controls") or (el.get("href", "").lstrip("#") if el.get("href", "").startswith("#") else "")
            if ctrl:
                mapa_anos_paineis[ctrl] = ano_tab

    paineis_conteudo = soup.find_all(attrs={"role": "tabpanel"})
    if len(paineis_conteudo) == len(anos_tabs) and anos_tabs:
        for painel, ano_tab in zip(paineis_conteudo, anos_tabs):
            pid = painel.get("id")
            if pid:
                mapa_anos_paineis[pid] = ano_tab

    candidatos = []
    vistos = set()

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        full_url = urljoin(URL_IAE_FINDES, href)
        if full_url in vistos:
            continue

        # Sobe até 6 níveis na árvore HTML para capturar o cabeçalho da seção ("Planilhas") e o painel do ano ("2026")
        ancestrais_txt = []
        ano_painel = None
        eh_secao_planilhas = False
        curr = a.parent
        for _ in range(7):
            if not curr or getattr(curr, "name", None) in (None, "body", "html"):
                break
            cid = curr.get("id") or ""
            if cid in mapa_anos_paineis and ano_painel is None:
                ano_painel = mapa_anos_paineis[cid]
            txt_anc = limpar_texto(curr.get_text(" | ", strip=True))
            if txt_anc and len(txt_anc) <= 600:
                ancestrais_txt.append(txt_anc)
                if "planilhas" in normalizar_chave(txt_anc):
                    eh_secao_planilhas = True
            curr = curr.parent

        contexto = ancestrais_txt[0] if ancestrais_txt else ""
        contexto_amplo = " | ".join(ancestrais_txt[:3])
        titulo_link = limpar_texto(a.get_text(" ", strip=True))
        nome_arq = os.path.basename(full_url.split("?")[0])
        texto_comb = f"{titulo_link} {nome_arq} {contexto_amplo}"
        low_comb = normalizar_chave(texto_comb)

        eh_excel = (
            re.search(r"\.(xlsx|xls)(\?|#|$)", full_url.lower()) is not None
            or eh_secao_planilhas
            or "planilha" in low_comb
        )
        eh_outro_doc = re.search(r"\.(pdf|pptx|ppt|docx|doc)(\?|#|$)", full_url.lower()) is not None

        if eh_excel and not eh_outro_doc:
            vistos.add(full_url)
            ano_txt, trim = extrair_ano_trimestre(f"{nome_arq} {titulo_link} {contexto_amplo}")
            m_upload = re.search(r"/uploads/(20\d{2})/(0[1-9]|1[0-2])/", full_url)
            upload_ano = int(m_upload.group(1)) if m_upload else 0
            upload_ord = int(f"{m_upload.group(1)}{m_upload.group(2)}") if m_upload else 0

            # Prioriza: ano explícito no nome do arquivo -> ano do painel/aba (ex.: 2026) -> ano do upload -> ano do texto
            ano_arq, _ = extrair_ano_trimestre(nome_arq)
            ano_final = ano_arq or ano_painel or upload_ano or ano_txt or 0
            trim_num = int(trim[0]) if trim and trim[0].isdigit() else 0

            candidatos.append({
                "url": full_url,
                "titulo": titulo_link or nome_arq,
                "arquivo": nome_arq,
                "contexto": contexto[:350],
                "ano_edicao": ano_final,
                "trimestre_edicao": trim,
                "trim_num": trim_num,
                "upload_ord": upload_ord,
            })

    if not candidatos:
        raise RuntimeError(
            "Nenhuma planilha Excel (.xlsx/.xls) encontrada em https://observatoriofindes.com.br/iae-findes/."
        )

    candidatos.sort(
        key=lambda x: (x["ano_edicao"], x["trim_num"], x["upload_ord"]),
        reverse=True,
    )

    print(f"[IAE-FINDES] {len(candidatos)} planilhas localizadas na página:")
    for c in candidatos[:5]:
        print(f"   - {c['ano_edicao']} {c['trimestre_edicao']} | {c['titulo']} -> {c['url']}")

    escolhida = candidatos[0]
    escolhida.pop("trim_num", None)
    escolhida.pop("upload_ord", None)
    return escolhida, candidatos


def ler_todas_as_guias(conteudo_bytes, url_arquivo):
    ext = os.path.splitext(url_arquivo.split("?")[0].lower())[1]
    guias = {}

    if ext == ".xls":
        import pandas as pd
        excel_dict = pd.read_excel(BytesIO(conteudo_bytes), sheet_name=None, header=None)
        for nome_guia, df in excel_dict.items():
            nome_limpo = limpar_texto(nome_guia)
            linhas = []
            for _, row in df.iterrows():
                valores = [
                    v.strftime("%Y-%m-%d") if isinstance(v, datetime) else (None if pd.isna(v) else v)
                    for v in row.tolist()
                ]
                if any(v is not None and limpar_texto(v) != "" for v in valores):
                    linhas.append(valores)
            if nome_limpo and linhas:
                guias[nome_limpo] = linhas
        return guias

    wb = openpyxl.load_workbook(BytesIO(conteudo_bytes), data_only=True, read_only=True)
    for nome_guia in wb.sheetnames:
        nome_limpo = limpar_texto(nome_guia)
        ws = wb[nome_guia]
        linhas = []
        for row in ws.iter_rows(values_only=True):
            valores = [
                v.strftime("%Y-%m-%d") if isinstance(v, datetime) else v
                for v in row
            ]
            if any(v is not None and limpar_texto(v) != "" for v in valores):
                linhas.append(valores)
        if nome_limpo and linhas:
            guias[nome_limpo] = linhas
    wb.close()
    return guias


def construir_cabecalho_coluna(linhas, c_idx, primeira_num):
    inicio_cab = max(0, primeira_num - 4)
    partes_periodo = []
    partes_desc = []

    for r_idx in range(inicio_cab, primeira_num):
        if c_idx >= len(linhas[r_idx]):
            continue
        t = limpar_texto(linhas[r_idx][c_idx])
        if not t or linha_e_rodape_ou_nota(t):
            continue
        ano_c, trim_c = extrair_ano_trimestre(t)
        if ano_c or trim_c:
            if t not in partes_periodo:
                partes_periodo.append(t)
        elif t not in partes_desc:
            partes_desc.append(t)

    if partes_periodo:
        periodo_limpo = " | ".join(partes_periodo)
        if partes_desc:
            return f"{partes_desc[-1]} | {periodo_limpo}"
        return periodo_limpo

    if partes_desc:
        return " | ".join(partes_desc)
    return f"Coluna_{c_idx + 1}"


def extrair_tabular_iae(doc_bruto):
    registros = []
    ano_ed = doc_bruto.get("ano_edicao")
    trim_ed = doc_bruto.get("trimestre_edicao", "")
    arquivo_origem = doc_bruto.get("arquivo") or doc_bruto.get("titulo", "")
    url_arquivo = doc_bruto.get("url", "")

    for idx_guia, (nome_guia_raw, linhas) in enumerate(doc_bruto.get("guias", {}).items(), start=1):
        nome_guia = limpar_texto(nome_guia_raw)
        if not nome_guia or normalizar_chave(nome_guia) in GUIAS_IGNORADAS or not linhas:
            continue

        max_cols = max((len(r) for r in linhas), default=0)
        if max_cols == 0:
            continue

        primeira_num = len(linhas)
        for i, r in enumerate(linhas):
            nums_linha = [
                normalizar_numero(c) for c in r[1:]
                if normalizar_numero(c) is not None
            ]
            if nums_linha and not all(float(n).is_integer() and 1995 <= int(n) <= 2050 for n in nums_linha):
                primeira_num = i
                break

        titulo_tabela = nome_guia
        for r_top in linhas[:max(1, primeira_num - 2)]:
            txts_top = [limpar_texto(c) for c in r_top if limpar_texto(c) and not linha_e_rodape_ou_nota(c)]
            if txts_top:
                titulo_tabela = " | ".join(txts_top)
                break

        cabecalhos = {
            c_idx: construir_cabecalho_coluna(linhas, c_idx, primeira_num)
            for c_idx in range(max_cols)
        }

        ultimo_ano_col = None
        anos_trim_cols = {}
        for c_idx in range(max_cols):
            a_c, t_c = extrair_ano_trimestre(cabecalhos[c_idx])
            if a_c:
                ultimo_ano_col = a_c
            elif t_c and ultimo_ano_col:
                a_c = ultimo_ano_col
            anos_trim_cols[c_idx] = (a_c, t_c)

        ultimo_ano_linha = None

        for r_idx in range(primeira_num, len(linhas)):
            row = linhas[r_idx]
            rotulos = []
            for c_idx in range(min(len(row), max_cols)):
                val = row[c_idx]
                txt = limpar_texto(val)
                a_cel, t_cel = extrair_ano_trimestre(txt)
                eh_celula_periodo = (c_idx <= 1) and (a_cel is not None or t_cel != "")
                if txt and (normalizar_numero(val) is None or eh_celula_periodo) and txt not in rotulos:
                    rotulos.append(txt)
                elif rotulos:
                    break

            rotulo_linha = " | ".join(rotulos) if rotulos else f"Linha_{r_idx + 1}"
            if linha_e_rodape_ou_nota(rotulo_linha):
                continue

            ano_linha, trim_linha = extrair_ano_trimestre(rotulo_linha)
            if ano_linha:
                ultimo_ano_linha = ano_linha
            elif trim_linha and ultimo_ano_linha:
                ano_linha = ultimo_ano_linha

            for c_idx, val in enumerate(row):
                if c_idx < len(rotulos):
                    continue

                num_val = normalizar_numero(val)
                if num_val is None:
                    continue

                col_cab = cabecalhos.get(c_idx, f"Coluna_{c_idx + 1}")
                ano_col, trim_col = anos_trim_cols.get(c_idx, (None, ""))

                ano_final = ano_col or ano_linha
                trim_final = trim_col or trim_linha
                competencia = (
                    f"{ano_final}-{trim_final}"
                    if (ano_final and trim_final)
                    else (str(ano_final) if ano_final else trim_final)
                )

                setor = classificar_setor_iae(f"{nome_guia} {titulo_tabela} {rotulo_linha} {col_cab}")

                registros.append({
                    "fonte_extracao": "planilha_iae_findes",
                    "edicao_ano": ano_ed,
                    "edicao_trimestre": trim_ed,
                    "arquivo_origem": arquivo_origem,
                    "url_arquivo": url_arquivo,
                    "guia_ordem": idx_guia,
                    "guia": nome_guia,
                    "titulo_tabela": titulo_tabela,
                    "setor": setor,
                    "linha_excel": r_idx + 1,
                    "coluna_excel": c_idx + 1,
                    "indicador_ou_atividade": rotulo_linha,
                    "metrica_ou_coluna": col_cab,
                    "ano": ano_final,
                    "trimestre": trim_final,
                    "competencia": competencia,
                    "valor_bruto": limpar_texto(val),
                    "valor_numerico": num_val,
                })

    return registros


def gerar_visoes_resumo(consolidado, data_coleta):
    """Gera iae_findes_geral.csv e iae_findes_subsetores.csv a partir da tabela completa do IAE-Findes."""
    geral = []
    subsetores = []

    for r in consolidado:
        item = {
            "fonte_extracao": "planilha_iae_findes",
            "data_coleta": data_coleta[:10],
            "uf": "ES",
            "ano": r.get("ano"),
            "trimestre": r.get("trimestre"),
            "competencia": r.get("competencia"),
            "setor": r.get("setor"),
            "indicador": r.get("indicador_ou_atividade"),
            "metrica": r.get("metrica_ou_coluna"),
            "guia": r.get("guia"),
            "valor": r.get("valor_numerico"),
        }
        if r.get("setor") == "IAE-Findes (Geral / PIB ES)":
            geral.append(item)
        else:
            subsetores.append(item)

    salvar_json(ARQUIVO_GERAL_JSON, geral)
    salvar_csv(ARQUIVO_GERAL_CSV, geral)

    salvar_json(ARQUIVO_SUBSETORES_JSON, subsetores)
    salvar_csv(ARQUIVO_SUBSETORES_CSV, subsetores)


def main():
    os.makedirs(PASTA_DADOS, exist_ok=True)
    base_bruta = carregar_json(
        ARQUIVO_BRUTO,
        {
            "ultima_atualizacao": "",
            "ultimo_arquivo": {},
            "historico_arquivos": {},
        },
    )

    hist = base_bruta.setdefault("historico_arquivos", {})
    agora_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    if MODO_EXECUCAO == "apenas_tabular":
        doc_bruto = base_bruta.get("ultimo_arquivo") or {}
        if not doc_bruto.get("guias") and hist:
            doc_bruto = list(hist.values())[-1]
    else:
        escolhida, todas_planilhas = localizar_ultima_planilha_iae()
        resp = requests.get(escolhida["url"], headers=HEADERS_HTTP, timeout=90)
        resp.raise_for_status()
        conteudo = resp.content
        sha256 = hashlib.sha256(conteudo).hexdigest()

        if sha256 in hist and hist[sha256].get("guias"):
            doc_bruto = hist[sha256]
            print(f"[IAE-FINDES] Planilha sem alterações ({escolhida['arquivo']}). Reprocessando série completa.")
        else:
            guias = ler_todas_as_guias(conteudo, escolhida["url"])
            doc_bruto = {
                "coletado_em": agora_str,
                "ano_edicao": escolhida["ano_edicao"],
                "trimestre_edicao": escolhida["trimestre_edicao"],
                "titulo": escolhida["titulo"],
                "arquivo": escolhida["arquivo"],
                "contexto": escolhida["contexto"],
                "url": escolhida["url"],
                "sha256": sha256,
                "total_guias": len(guias),
                "guias": guias,
            }
            hist[sha256] = doc_bruto

        base_bruta["ultima_atualizacao"] = agora_str
        base_bruta["ultimo_arquivo"] = doc_bruto
        base_bruta["catalogo_planilhas_pagina"] = todas_planilhas
        salvar_json(ARQUIVO_BRUTO, base_bruta)

    registros = extrair_tabular_iae(doc_bruto) if doc_bruto.get("guias") else []
    consolidado = sorted(
        registros,
        key=lambda x: (
            x.get("guia_ordem") or 999,
            x.get("ano") or 0,
            x.get("trimestre") or "",
            x.get("linha_excel") or 0,
            x.get("coluna_excel") or 0,
        ),
    )

    salvar_json(ARQUIVO_TABULAR_JSON, consolidado)
    salvar_csv(ARQUIVO_TABULAR_CSV, consolidado)
    gerar_visoes_resumo(consolidado, base_bruta.get("ultima_atualizacao", agora_str))

    guias_lidas = list((doc_bruto.get("guias") or {}).keys())
    anos_cobertos = sorted({r["ano"] for r in consolidado if r.get("ano")})
    print(
        f"[IAE-FINDES] Guias lidas ({len(guias_lidas)}): {guias_lidas} | "
        f"Total tabular: {len(consolidado)} registros ({ARQUIVO_TABULAR_CSV}) | "
        f"Anos cobertos: {anos_cobertos}"
    )


if __name__ == "__main__":
    main()
