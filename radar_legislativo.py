# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import re
import sys
import time
import zipfile
import tempfile
import threading
from html import unescape
from pathlib import Path
from collections import Counter
import tkinter as tk
from tkinter import filedialog, messagebox

import pandas as pd

try:
    import requests
except Exception:
    requests = None

try:
    import customtkinter as ctk
    from PIL import Image
except Exception:
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(
        "Dependências ausentes",
        "Instale as dependências:\\n\\npip install customtkinter pillow pandas openpyxl requests"
    )
    raise

APP_TITLE = "RADAR LEGISLATIVO"
SUBTITLE = "Análise Automatizada de Publicações e Proposições"
ASSINATURA = "Desenvolvido por Deivid Brito"
VERSAO = "1.0.0"

COLUNAS_MANTER = ["Title", "Url", "Domain", "Tags", "Engagement Score"]

MAPEAMENTO_APELIDOS = {}

PADRAO_PROPOSICAO = re.compile(
    r"\b(PLP|PL|PEC|MPV|MP|PDL|PRC|REQ|RIC|RCP|INC|MSC)\s*"
    r"(?:n[ºo°.]*)?\s*([\d.]{1,7})(?:[/\-](\d{2,4}))?",
    re.IGNORECASE,
)

PADRAO_EXTENSO = [
    (re.compile(r"\bprojeto\s+de\s+lei\s+complementar\s*(?:n[ºo°.]*)?\s*([\d.]{1,7})(?:[/\-](\d{2,4}))?", re.I), "PLP"),
    (re.compile(r"\bprojeto\s+de\s+lei\s*(?:n[ºo°.]*)?\s*([\d.]{1,7})(?:[/\-](\d{2,4}))?", re.I), "PL"),
    (re.compile(r"\bmedida\s+provis[oó]ria\s*(?:n[ºo°.]*)?\s*([\d.]{1,7})(?:[/\-](\d{2,4}))?", re.I), "MPV"),
    (re.compile(r"\bprojeto\s+de\s+decreto\s+legislativo\s*(?:n[ºo°.]*)?\s*([\d.]{1,7})(?:[/\-](\d{2,4}))?", re.I), "PDL"),
]

PADRAO_PORTUGAL = re.compile(
    r"\b(?:projeto|projecto)\s+de\s+lei\s+n\.?[ºo°]?\s*\d+\s*/\s*(?:X|IX|IV|V?I{0,3}|X[VI]{0,4}|XVII|XVIII)\s*/\s*\d+\.?ª?",
    re.I
)

PADRAO_PORTUGAL_CURTO = re.compile(
    r"\b\d+\s*/\s*(?:XIV|XV|XVI|XVII|XVIII)\s*/\s*\d+\.?ª?\b",
    re.I
)

def texto_tem_proposicao_portugal(texto: str) -> bool:
    """
    Detecta formatos da Assembleia da República de Portugal, como:
    Projeto de Lei n.º 198/XVI/1.ª
    Esses formatos não devem virar PL brasileiro.
    """
    txt = str(texto or "")
    return bool(PADRAO_PORTUGAL.search(txt) or PADRAO_PORTUGAL_CURTO.search(txt))



# =========================
# Classificação de Escopo Legislativo
# =========================

TERMOS_SENADO = (
    "senado", "senador", "senadora", "senadores", "senadoras",
    "ccj do senado", "cae", "comissão de assuntos econômicos",
    "comissao de assuntos economicos", "presidente do senado",
    "plenário do senado", "plenario do senado", "davi alcolumbre",
)

TERMOS_SENADO_BC = (
    "banco central", "bc", "autonomia do banco central", "autonomia financeira do bc",
    "autonomia financeira do banco central", "campos neto", "autoridade monetária",
    "autoridade monetaria", "pec do banco central",
)

TERMOS_CAMARA_MUNICIPAL = (
    "câmara municipal", "camara municipal", "vereador", "vereadora",
    "vereadores", "vereadoras", "prefeitura", "prefeito", "prefeita",
    "município", "municipio", "municipal", "lei municipal",
)

TERMOS_ASSEMBLEIA = (
    "assembleia legislativa", "assembléia legislativa", "alep", "alerj",
    "alesp", "alepe", "alba", "deputado estadual", "deputada estadual",
    "deputados estaduais", "lei estadual", "governo estadual",
)

TERMOS_CAMARA_DEPUTADOS = (
    "câmara dos deputados", "camara dos deputados", "câmara federal",
    "camara federal", "deputado federal", "deputada federal",
    "deputados federais", "presidente da câmara", "presidente da camara",
    "plenário da câmara", "plenario da camara", "comissão da câmara",
    "comissao da camara",
)

ESCOPO_FORA_DA_CAMARA = (
    "Senado Federal provável",
    "Câmara Municipal provável",
    "Assembleia Legislativa provável",
)

def contexto_fora_da_camara(escopo: str) -> bool:
    """Indica quando o texto aponta claramente para outra Casa Legislativa."""
    return str(escopo or "") in ESCOPO_FORA_DA_CAMARA


def deve_consultar_api_para_projeto(projeto: str, escopo: str) -> bool:
    """
    Regra v7.5.2:
    - Projeto com ano pode ser validado na Câmara, mesmo se o texto mencionar outra Casa.
    - Projeto sem ano + contexto claro de outra Casa não deve inferir ano na API da Câmara.
    """
    if projeto_com_ano(projeto) or projeto_tem_ano(projeto):
        return True
    if contexto_fora_da_camara(escopo):
        return False
    return True



TERMOS_PARTIDO_PL = (
    "partido liberal", " presidente do pl", " do pl ", " no pl ",
    " pelo pl", " bancada do pl", " diretório do pl", " diretorio do pl",
    " pl mulher", " pl jovem", " filiado ao pl", " filiada ao pl",
    "flávio bolsonaro", "flavio bolsonaro", "valdemar costa neto",
    "pl 22", "pl-22", "número 22", "numero 22",
    "partido do bolsonaro", "partido de bolsonaro",
    "presidente nacional do pl", "presidente do partido liberal",
    "sigla do pl", "candidato do pl", "candidata do pl",
)

TERMOS_CONTEXTO_LEGISLATIVO_FORTE = (
    "projeto de lei", "proposição", "proposicao", "proposta legislativa",
    "tramitação", "tramitacao", "comissão", "comissao", "relator",
    "relatora", "parecer", "votação", "votacao", "aprovado", "aprovada",
    "plenário", "plenario", "câmara dos deputados", "camara dos deputados",
    "senado", "ccj", "mesa diretora", "despacho", "ementa",
    "medida provisória", "medida provisoria", "decreto legislativo",
)

def projeto_tem_ano(projeto: str) -> bool:
    return "/" in str(projeto)

def texto_tem_contexto_legislativo_forte(texto: str) -> bool:
    txt = str(texto or "").lower()
    return any(t in txt for t in TERMOS_CONTEXTO_LEGISLATIVO_FORTE)

def parece_partido_pl(texto: str) -> bool:
    txt = f" {str(texto or '').lower()} "
    return any(t in txt for t in TERMOS_PARTIDO_PL)

def filtrar_ambiguos_sem_ano(texto: str, projetos: list[str]) -> tuple[list[str], list[dict]]:
    """
    Regra conservadora:
    - PL sem ano + contexto de Partido Liberal => não é projeto.
    - Qualquer proposição sem ano e sem contexto legislativo forte => revisão manual.
    """
    aceitos = []
    ambiguos = []

    contexto_forte = texto_tem_contexto_legislativo_forte(texto)
    contexto_partido_pl = parece_partido_pl(texto)

    for p in projetos:
        sigla = str(p).split()[0].upper() if str(p).split() else ""
        sem_ano = not projeto_tem_ano(p)

        if sigla == "PL" and contexto_partido_pl and sem_ano:
            # Contexto claro de partido: não deve ir para Tags e nem virar projeto da Câmara.
            ambiguos.append({
                "Projeto": p,
                "Motivo_Ambiguidade": "PL sem ano em contexto de Partido Liberal/política partidária",
                "Decisao": "Não preencher Tags; revisão manual",
                "Confianca": "Alta",
            })
            continue

        if sem_ano and not contexto_forte:
            ambiguos.append({
                "Projeto": p,
                "Motivo_Ambiguidade": "Proposição sem ano e sem contexto legislativo suficiente",
                "Decisao": "Não preencher Tags; revisão manual",
                "Confianca": "Média",
            })
            continue

        aceitos.append(p)

    return aceitos, ambiguos

def classificar_escopo_texto(texto: str, projetos: list[str]) -> dict:
    txt = str(texto or "").lower()
    projetos_txt = " ".join(projetos).lower()

    if "pec 65" in projetos_txt and any(t in txt for t in TERMOS_SENADO_BC):
        return {
            "Escopo": "Senado Federal provável",
            "Motivo": "Texto menciona PEC 65 junto com Banco Central/BC/autonomia do BC",
            "Decisao": "Não preencher Tags da Câmara",
            "Confianca_Escopo": "Alta",
        }

    if any(t in txt for t in TERMOS_SENADO):
        return {
            "Escopo": "Senado Federal provável",
            "Motivo": "Texto menciona Senado/senador/comissão do Senado",
            "Decisao": "Não preencher Tags da Câmara",
            "Confianca_Escopo": "Alta",
        }

    if any(t in txt for t in TERMOS_CAMARA_MUNICIPAL):
        return {
            "Escopo": "Câmara Municipal provável",
            "Motivo": "Texto menciona Câmara Municipal/vereador/prefeitura/município",
            "Decisao": "Não preencher Tags da Câmara",
            "Confianca_Escopo": "Alta",
        }

    if any(t in txt for t in TERMOS_ASSEMBLEIA):
        return {
            "Escopo": "Assembleia Legislativa provável",
            "Motivo": "Texto menciona Assembleia Legislativa/deputado estadual/lei estadual",
            "Decisao": "Não preencher Tags da Câmara",
            "Confianca_Escopo": "Alta",
        }

    if any(t in txt for t in TERMOS_CAMARA_DEPUTADOS):
        return {
            "Escopo": "Câmara dos Deputados provável",
            "Motivo": "Texto menciona Câmara dos Deputados/deputado federal",
            "Decisao": "Pode validar/preencher Tags",
            "Confianca_Escopo": "Alta",
        }

    return {
        "Escopo": "Indefinido",
        "Motivo": "Sem indicação clara de Senado, Câmara Municipal ou Assembleia Legislativa",
        "Decisao": "Validar pela regra normal",
        "Confianca_Escopo": "Média",
    }


MINIMAL_STYLES_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="0"/>
<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>'''

def resource_path(relative_path: str) -> str:
    try:
        base_path = Path(sys._MEIPASS)  # type: ignore[attr-defined]
    except Exception:
        base_path = Path(__file__).parent
    return str(base_path / relative_path)

def reparar_styles_xlsx(caminho: Path) -> Path:
    tmp = Path(tempfile.gettempdir()) / f"radar_reparado_{int(time.time()*1000)}.xlsx"
    with zipfile.ZipFile(caminho, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/styles.xml":
                data = MINIMAL_STYLES_XML.encode("utf-8")
            zout.writestr(item, data)
    return tmp

def localizar_linha_cabecalho(caminho: Path, sheet_name=0) -> int:
    bruto = pd.read_excel(caminho, sheet_name=sheet_name, header=None, dtype=str, engine="openpyxl")
    for i, row in bruto.iterrows():
        valores = {str(v).strip().lower() for v in row.dropna().tolist()}
        if "title" in valores and "url" in valores:
            return int(i)
    raise ValueError("Não encontrei a linha de cabeçalho com Title e Url.")

def ler_planilha_exportada(caminho_original: Path) -> tuple[pd.DataFrame, dict]:
    info = {"arquivo_reparado": False, "aba_usada": None, "linha_cabecalho": None, "colunas_originais": 0}
    caminho = caminho_original
    try:
        xl = pd.ExcelFile(caminho, engine="openpyxl")
    except Exception:
        caminho = reparar_styles_xlsx(caminho_original)
        info["arquivo_reparado"] = True
        xl = pd.ExcelFile(caminho, engine="openpyxl")
    ultimo_erro = None
    for aba in xl.sheet_names:
        try:
            header_row = localizar_linha_cabecalho(caminho, sheet_name=aba)
            df = pd.read_excel(caminho, sheet_name=aba, header=header_row, dtype=str, engine="openpyxl")
            df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed")]
            df.columns = [str(c).strip() for c in df.columns]
            if "Title" in df.columns and "Url" in df.columns:
                info["aba_usada"] = aba
                info["linha_cabecalho"] = header_row + 1
                info["colunas_originais"] = len(df.columns)
                return df, info
        except Exception as e:
            ultimo_erro = e
    raise RuntimeError(f"Não foi possível ler o Excel. Último erro: {ultimo_erro}")

def encontrar_coluna(df: pd.DataFrame, nome: str):
    alvo = nome.strip().lower()
    for c in df.columns:
        if str(c).strip().lower() == alvo:
            return c
    return None

def normalizar(sigla: str, numero: str, ano: str | None) -> str | None:
    sigla = sigla.upper().strip()
    if sigla == "MP":
        sigla = "MPV"
    numero_limpo = str(numero).replace(".", "").strip()
    if not numero_limpo.isdigit():
        return None
    if ano:
        ano = str(ano).strip()
        if len(ano) == 2:
            ano = "20" + ano
        return f"{sigla} {int(numero_limpo)}/{ano}"
    return f"{sigla} {int(numero_limpo)}"


def extrair_proposicao_principal_de_emenda(texto: str) -> list[str]:
    """
    Captura casos como:
    EMC 1 PEC 221/2019
    EMP 2 PL 1234/2024
    Emenda 1 à PEC 221/2019
    Retorna a proposição principal: PEC 221/2019, PL 1234/2024 etc.
    """
    txt = str(texto or "")
    encontrados = []

    padroes = [
        re.compile(r"\b(?:EMC|EMP|EMENDA)\s*(?:n[ºo°.]*)?\s*\d+\s+(?:à|a|ao|do|da)?\s*(PLP|PL|PEC|MPV|MP|PDL|PRC|REQ|RIC|RCP|INC|MSC)\s*(?:n[ºo°.]*)?\s*([\d.]{1,7})(?:[/\-](\d{2,4}))?", re.I),
        re.compile(r"\b(?:EMC|EMP)\s*\d+\s*(PLP|PL|PEC|MPV|MP|PDL|PRC|REQ|RIC|RCP|INC|MSC)\s*([\d.]{1,7})(?:[/\-](\d{2,4}))?", re.I),
    ]

    for padrao in padroes:
        for m in padrao.finditer(txt):
            norm = normalizar(m.group(1), m.group(2), m.group(3))
            if norm:
                encontrados.append(norm)

    return encontrados

def rede_do_post(url: str, domain: str = "") -> str:
    texto = f"{url or ''} {domain or ''}".lower()
    if "bsky.app" in texto:
        return "Bluesky"
    if "youtube.com" in texto or "youtu.be" in texto:
        return "YouTube"
    if "instagram.com" in texto:
        return "Instagram"
    if "facebook.com" in texto or "fb.com" in texto:
        return "Facebook"
    if "twitter.com" in texto or "x.com" in texto:
        return "X/Twitter"
    return "Ignorado"

def extrair_projetos(texto: str) -> list[str]:
    """
    v7.4 - Precisão + Prioridade Link Câmara.

    Regra:
    - Só identifica proposições citadas explicitamente no texto/link.
    - Não transforma tema solto em projeto automaticamente.
    - Exemplo: "escala 6x1" NÃO vira PEC 1105/2024.
    - Se aparecer PEC 221/2019, usa exatamente PEC 221/2019.
    """
    txt = str(texto or "")
    if texto_tem_proposicao_portugal(txt):
        return []

    txt_l = txt.lower()
    encontrados = []

    # Captura proposição principal em casos como EMC 1 PEC 221/2019.
    encontrados.extend(extrair_proposicao_principal_de_emenda(txt))

    # Captura siglas oficiais: PL, PLP, PEC, MPV, PDL etc.
    for m in PADRAO_PROPOSICAO.finditer(txt):
        inicio = max(0, m.start() - 35)
        fim = min(len(txt_l), m.end() + 35)
        contexto = txt_l[inicio:fim]
        sigla = m.group(1).upper()

        # v7.5: evita tratar PL como Projeto de Lei quando o contexto indica Partido Liberal.
        # Exemplo: "Flávio Bolsonaro PL 22" = partido/número eleitoral, não Projeto de Lei.
        contexto_amplo = txt_l[max(0, m.start() - 120): min(len(txt_l), m.end() + 120)]
        termos_partido = (
            "partido", "partido liberal", "flávio bolsonaro", "flavio bolsonaro",
            "bolsonaro", "valdemar", "presidente do pl", "presidente nacional do pl",
            " pelo pl", " do pl", " no pl", "pl 22", "pl-22",
            "número 22", "numero 22", "candidato do pl", "candidata do pl",
            "filiado ao pl", "filiada ao pl", "bancada do pl",
        )
        if sigla == "PL" and not m.group(3) and any(x in contexto_amplo for x in termos_partido):
            continue

        norm = normalizar(m.group(1), m.group(2), m.group(3))
        if norm:
            encontrados.append(norm)

    # Captura formas por extenso: Projeto de Lei 123/2024 etc.
    for regex, sigla in PADRAO_EXTENSO:
        for m in regex.finditer(txt):
            norm = normalizar(sigla, m.group(1), m.group(2))
            if norm:
                encontrados.append(norm)

    return deduplicar_lista_preservando_ordem(encontrados)

def combinar_tags(tags_atuais, projetos: list[str]) -> str:
    partes = []
    atual = "" if pd.isna(tags_atuais) else str(tags_atuais).strip()
    if atual and atual.lower() != "nan":
        partes.extend([p.strip() for p in re.split(r";|,", atual) if p.strip()])
    partes.extend(projetos)
    return "; ".join(deduplicar_lista_preservando_ordem(partes))

def _situacao_atual_proposicao(prop_id) -> str:
    if requests is None or not prop_id:
        return ""
    try:
        url = f"https://dadosabertos.camara.leg.br/api/v2/proposicoes/{prop_id}"
        r = requests.get(url, timeout=8)
        if not r.ok:
            return ""
        dados = r.json().get("dados", {})
        status = dados.get("statusProposicao", {}) or {}
        partes = []
        regime = status.get("regime") or dados.get("regime")
        descricao = status.get("descricaoSituacao") or status.get("descricao") or dados.get("descricaoSituacao")
        despacho = status.get("despacho") or dados.get("despacho")
        apreciacao = status.get("apreciacao") or dados.get("apreciacao")
        orgao = status.get("siglaOrgao") or dados.get("siglaOrgao")
        if descricao: partes.append(str(descricao))
        if orgao: partes.append(f"Órgão: {orgao}")
        if regime: partes.append(f"Regime: {regime}")
        if apreciacao: partes.append(f"Apreciação: {apreciacao}")
        if despacho: partes.append(str(despacho))
        return " | ".join(partes).strip() if partes else "Proposição localizada na Câmara; status atual não informado pela API"
    except Exception:
        return ""

def _montar_resultado_api(projeto_original: str, prop: dict, metodo: str, confianca: str) -> dict:
    sigla = prop.get("siglaTipo", "") or ""
    numero = prop.get("numero", "") or ""
    ano = prop.get("ano", "") or ""
    projeto_normalizado = f"{sigla} {numero}/{ano}".strip() if sigla and numero and ano else projeto_original
    situacao = _situacao_atual_proposicao(prop.get("id")) or "Proposição localizada; situação atual não retornada pela API"
    prop_id = prop.get("id", "")
    return {
        "Projeto_Normalizado": projeto_normalizado,
        "Projeto_Original": projeto_original,
        "Validado_Camara": "Sim",
        "Situacao": situacao,
        "Ementa": prop.get("ementa", "") or "",
        "URI_Camara": prop.get("uri", "") or "",
        "ID_Proposicao": prop_id,
        "Link_Camara": link_camara_por_id(prop_id),
        "Observacao_API": "",
        "Metodo_Validacao": metodo,
        "Confianca_API": confianca,
    }

def consultar_camara(projeto: str, cache: dict) -> dict:
    if projeto in cache:
        return cache[projeto]

    resultado = {
        "Projeto_Normalizado": projeto,
        "Projeto_Original": projeto,
        "Validado_Camara": "Não",
        "Situacao": "Proposição não localizada na base oficial da Câmara",
        "Ementa": "",
        "URI_Camara": "",
        "ID_Proposicao": "",
        "Link_Camara": "",
        "Observacao_API": "",
        "Metodo_Validacao": "Não localizado",
        "Confianca_API": "Baixa",
    }

    if requests is None:
        resultado["Situacao"] = "Biblioteca requests não instalada; API não consultada"
        cache[projeto] = resultado
        return resultado

    def finalizar(prop: dict, metodo: str, confianca: str):
        return _montar_resultado_api(projeto, prop, metodo, confianca)

    def numero_limpo(n):
        try:
            return str(int(str(n).replace(".", "").strip()))
        except Exception:
            return str(n).replace(".", "").strip()

    try:
        if " " not in str(projeto):
            resultado["Situacao"] = "Informação insuficiente para validação"
            cache[projeto] = resultado
            return resultado

        url = "https://dadosabertos.camara.leg.br/api/v2/proposicoes"

        partes = str(projeto).split()
        sigla = partes[0].strip().upper()
        resto = partes[1].strip()

        numero = resto
        ano = None
        if "/" in resto:
            numero, ano = resto.split("/", 1)

        numero_api = numero_limpo(numero)

        # Estratégia 1: filtro direto
        if ano:
            tentativas = [
                {"siglaTipo": sigla, "numero": numero_api, "ano": ano, "itens": 10},
                {"siglaTipo": sigla, "numero": numero, "ano": ano, "itens": 10},
            ]

            for params in tentativas:
                r = requests.get(url, params=params, timeout=12)
                if r.ok:
                    dados = r.json().get("dados", [])
                    for prop in dados:
                        if (
                            str(prop.get("siglaTipo", "")).upper() == sigla
                            and str(prop.get("numero", "")) == numero_api
                            and str(prop.get("ano", "")) == str(ano)
                        ):
                            resultado = finalizar(prop, "Direto: sigla + número + ano", "Alta")
                            cache[projeto] = resultado
                            return resultado
                    if dados:
                        # Se a API trouxe algo no filtro direto, aproveita o primeiro.
                        resultado = finalizar(dados[0], "Direto: filtro API retornou resultado aproximado", "Média")
                        cache[projeto] = resultado
                        return resultado

            # Estratégia 2: keywords com formas diferentes
            keywords_list = [
                f"{sigla} {numero_api}/{ano}",
                f"{sigla} {numero_api} {ano}",
                f"{numero_api}/{ano}",
                f"{sigla} {numero_api}",
            ]

            for kw in keywords_list:
                params_kw = {"keywords": kw, "itens": 20, "ordem": "DESC", "ordenarPor": "ano"}
                r_kw = requests.get(url, params=params_kw, timeout=12)
                if r_kw.ok:
                    dados_kw = r_kw.json().get("dados", [])
                    for prop in dados_kw:
                        if (
                            str(prop.get("siglaTipo", "")).upper() == sigla
                            and str(prop.get("numero", "")) == numero_api
                            and str(prop.get("ano", "")) == str(ano)
                        ):
                            resultado = finalizar(prop, f"Fallback keywords: {kw}", "Alta")
                            cache[projeto] = resultado
                            return resultado

            resultado["Situacao"] = "Não encontrado na Câmara com sigla, número e ano informados"
            cache[projeto] = resultado
            return resultado

        # Sem ano: busca conservadora por sigla/número.
        params = {
            "siglaTipo": sigla,
            "numero": numero_api,
            "ordem": "DESC",
            "ordenarPor": "ano",
            "itens": 10,
        }
        r = requests.get(url, params=params, timeout=12)

        if r.ok:
            dados = r.json().get("dados", [])
            if len(dados) == 1:
                resultado = finalizar(dados[0], "Busca sem ano: único resultado encontrado", "Média")
                cache[projeto] = resultado
                return resultado

            if len(dados) > 1:
                resultado["Projeto_Normalizado"] = projeto
                resultado["Validado_Camara"] = "Não"
                resultado["Situacao"] = "Revisão manual: proposição sem ano e múltiplos resultados encontrados na API da Câmara"
                resultado["Observacao_API"] = "Não foi inferido ano automaticamente para evitar associação incorreta"
                resultado["Metodo_Validacao"] = "Sem ano; múltiplos resultados; não normalizado"
                resultado["Confianca_API"] = "Baixa"
                cache[projeto] = resultado
                return resultado

        resultado["Situacao"] = "Informação insuficiente ou proposição não localizada sem o ano"
        cache[projeto] = resultado
        return resultado

    except Exception as e:
        resultado["Situacao"] = f"Erro na consulta à API da Câmara: {e}"
        cache[projeto] = resultado
        return resultado


def encontrar_colunas_autor(df: pd.DataFrame) -> list[str]:
    """
    v7.0: mantém apenas uma coluna principal de autor.
    Preferência: Author. Se não existir, usa Thread Author como fallback.
    """
    prioridade = ["author", "thread author", "page author", "display name", "user name", "username", "screen name"]
    mapa = {str(c).strip().lower(): c for c in df.columns}
    for nome in prioridade:
        if nome in mapa:
            return [mapa[nome]]
    for c in df.columns:
        nome = str(c).strip().lower()
        if "author" in nome or "autor" in nome:
            return [c]
    return []


def link_camara_por_id(prop_id) -> str:
    """Cria link direto para a ficha de tramitação no site da Câmara."""
    if prop_id in (None, "", "nan"):
        return ""
    try:
        return f"https://www.camara.leg.br/proposicoesWeb/fichadetramitacao?idProposicao={int(prop_id)}"
    except Exception:
        return f"https://www.camara.leg.br/proposicoesWeb/fichadetramitacao?idProposicao={prop_id}"


def primeiro_link_camara(tags: str, dados_api_projetos: dict) -> str:
    """Retorna o primeiro link da Câmara relacionado às Tags do post."""
    if not tags:
        return ""
    partes = [p.strip() for p in re.split(r";|,", str(tags)) if p.strip()]
    for p in partes:
        dados = dados_api_projetos.get(p, {})
        link = dados.get("Link_Camara", "")
        if link:
            return link
    return ""


def deduplicar_lista_preservando_ordem(itens: list[str]) -> list[str]:
    vistos = set()
    saida = []
    for item in itens:
        chave = str(item).strip().upper()
        if chave and chave not in vistos:
            vistos.add(chave)
            saida.append(str(item).strip())
    return saida


def dados_api_completos(dados: dict) -> bool:
    """Define quando uma consulta da Câmara está suficientemente completa."""
    if not dados:
        return False
    if dados.get("Validado_Camara") != "Sim":
        return False
    if not dados.get("ID_Proposicao"):
        return False
    if not dados.get("Link_Camara"):
        return False
    return True


def consultar_camara_robusto(projeto: str, cache: dict, tentativas: int = 2) -> dict:
    """
    Consulta a Câmara com pequena revalidação.
    Evita ficar com Validado=Sim sem ID/Link.
    """
    dados = consultar_camara(projeto, cache)

    if dados_api_completos(dados):
        return dados

    # Se ficou incompleto, remove do cache e tenta novamente.
    for _ in range(max(0, tentativas - 1)):
        try:
            cache.pop(projeto, None)
        except Exception:
            pass
        dados = consultar_camara(projeto, cache)
        if dados_api_completos(dados):
            return dados

    # Se validou mas sem link, não deixa como "Sim" silencioso.
    if dados.get("Validado_Camara") == "Sim" and not dados.get("Link_Camara"):
        dados["Situacao"] = dados.get("Situacao") or "Proposição localizada, mas link/ID não retornado pela API"
        dados["Observacao_API"] = "Validado pela API, mas sem ID/Link; conferir manualmente"
    return dados



def encontrar_colunas_links(df: pd.DataFrame, col_url_principal=None) -> list[str]:
    """
    Detecta colunas que podem conter links externos/matérias associadas ao post.
    A ideia é tentar ler esses links quando o post não trouxer o projeto no texto.
    """
    termos = ("url", "link", "links", "expanded", "expanded url", "resolved", "canonical")
    colunas = []
    for c in df.columns:
        nome = str(c).strip().lower()
        if col_url_principal is not None and c == col_url_principal:
            continue
        if any(t in nome for t in termos):
            colunas.append(c)
    return colunas


def extrair_urls_do_texto(texto: str) -> list[str]:
    if not texto:
        return []
    urls = re.findall(r"https?://[^\s<>\"]+", str(texto))
    limpas = []
    for u in urls:
        u = u.strip().rstrip(").,;\"'")
        if u and u not in limpas:
            limpas.append(u)
    return limpas


def urls_para_leitura(row, colunas_link: list[str]) -> list[str]:
    """
    v7.0: monta URLs candidatas sem quebrar quando não houver colunas extras.
    Analisa no máximo 1 link externo por post para manter desempenho.
    """
    urls = []

    for col in (colunas_link or []):
        try:
            valor = row.get(str(col), "")
        except Exception:
            valor = ""
        urls.extend(extrair_urls_do_texto(valor))

    urls.extend(extrair_urls_do_texto(row.get("Title", "")))

    url_principal = row.get("Url", "")
    urls.extend(extrair_urls_do_texto(url_principal))
    if isinstance(url_principal, str) and url_principal.startswith("http"):
        urls.append(url_principal)

    redes_sociais = (
        "twitter.com", "x.com", "facebook.com", "fb.com",
        "instagram.com", "bsky.app", "youtube.com", "youtu.be",
    )

    saida = []
    for u in urls:
        ul = str(u).lower()
        if any(r in ul for r in redes_sociais):
            continue
        if u not in saida:
            saida.append(u)

    return saida[:1]

def texto_visivel_html(html: str) -> str:
    """
    Extrai texto básico de HTML sem depender de BeautifulSoup.
    suficiente para pegar título, meta description e primeiros parágrafos.
    """
    if not html:
        return ""

    partes = []

    for padrao in [
        r"<title[^>]*>(.*?)</title>",
        r'<meta[^>]+name=["\\\']description["\\\'][^>]+content=["\\\'](.*?)["\\\']',
        r'<meta[^>]+property=["\\\']og:description["\\\'][^>]+content=["\\\'](.*?)["\\\']',
        r"<h1[^>]*>(.*?)</h1>",
        r"<h2[^>]*>(.*?)</h2>",
        r"<p[^>]*>(.*?)</p>",
    ]:
        for m in re.finditer(padrao, html, flags=re.I | re.S):
            partes.append(m.group(1))
            if len(partes) >= 12:
                break
        if len(partes) >= 12:
            break

    bruto = " ".join(partes) if partes else html[:12000]
    bruto = re.sub(r"<script.*?</script>", " ", bruto, flags=re.I | re.S)
    bruto = re.sub(r"<style.*?</style>", " ", bruto, flags=re.I | re.S)
    bruto = re.sub(r"<[^>]+>", " ", bruto)
    bruto = unescape(bruto)
    bruto = re.sub(r"\s+", " ", bruto).strip()
    return bruto[:6000]


def ler_conteudo_link(url: str, timeout: int = 5) -> str:
    """
    Lê o conteúdo de uma página em segundo plano.
    Não abre navegador. Apenas baixa o HTML e extrai texto.
    """
    if requests is None:
        return ""

    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) RadarLegislativoOpenSource/1.0"
        }
        r = requests.get(url, headers=headers, timeout=timeout, allow_redirects=True)
        if not r.ok:
            return ""
        ctype = r.headers.get("content-type", "").lower()
        if "text" not in ctype and "html" not in ctype and "json" not in ctype:
            return ""
        return texto_visivel_html(r.text)
    except Exception:
        return ""


def limpar_engagement_score(valor) -> float:
    """Converte a coluna Engagement Score para número."""
    if pd.isna(valor):
        return 0.0
    texto = str(valor).strip()
    if not texto or texto.lower() == "nan":
        return 0.0
    texto = texto.replace(" ", "")
    texto = texto.replace(".", "")
    texto = texto.replace(",", ".")
    texto = re.sub(r"[^0-9.\-]", "", texto)
    try:
        return float(texto)
    except Exception:
        return 0.0


def formatar_engagement_score(valor: float):
    """Mantém número limpo no Excel; se for inteiro, salva como inteiro."""
    try:
        if float(valor).is_integer():
            return int(valor)
        return round(float(valor), 2)
    except Exception:
        return valor


def projeto_com_ano(projeto: str) -> bool:
    return "/" in str(projeto)


def validar_previamente_com_api_camara(projetos: list[str], cache_api: dict) -> dict:
    """
    Valida primeiro proposições completas, com número e ano.
    Regra v5.4: se sigla + número + ano existir na API da Câmara, é Câmara dos Deputados,
    mesmo que o texto mencione município, programa municipal, assembleia legislativa etc.
    """
    resultado = {}
    for p in projetos:
        if projeto_com_ano(p):
            dados = consultar_camara_robusto(p, cache_api)
            resultado[p] = dados
    return resultado


def aplicar_acabamento_excel(caminho_saida: Path):
    """
    v7.5.1
    Aplica acabamento visual e garante hyperlinks em todas as linhas com Link_Camara.
    - Tags/Projeto ficam clicáveis quando houver Link_Camara.
    - A coluna Link_Camara exibe "🔗 Abrir Projeto" em vez da URL longa.
    """
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except Exception:
        return

    try:
        wb = load_workbook(caminho_saida)
        verde = "00543C"
        branco = "FFFFFF"

        for ws in wb.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            for cell in ws[1]:
                cell.font = Font(bold=True, color=branco)
                cell.fill = PatternFill("solid", fgColor=verde)
                cell.alignment = Alignment(horizontal="center", vertical="center")

            for col in ws.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    try:
                        max_len = max(max_len, len(str(cell.value)) if cell.value is not None else 0)
                    except Exception:
                        pass
                ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 55)

        def header_map(ws):
            return {str(cell.value).strip(): cell.column for cell in ws[1] if cell.value is not None}

        def aplicar_links_na_aba(nome_aba: str, colunas_projeto: list[str]):
            if nome_aba not in wb.sheetnames:
                return

            ws = wb[nome_aba]
            h = header_map(ws)
            col_link = h.get("Link_Camara")
            if not col_link:
                return

            col_proj = None
            for nome_col in colunas_projeto:
                if nome_col in h:
                    col_proj = h[nome_col]
                    break

            for row in range(2, ws.max_row + 1):
                link_cell = ws.cell(row, col_link)
                link = link_cell.value

                if not link:
                    continue

                link_str = str(link).strip()
                if not link_str.startswith("http"):
                    # Se a célula já foi alterada visualmente, tenta preservar hyperlink existente.
                    if link_cell.hyperlink and link_cell.hyperlink.target:
                        link_str = link_cell.hyperlink.target
                    else:
                        continue

                # Coluna Link_Camara limpa e clicável
                link_cell.value = "🔗 Abrir Projeto"
                link_cell.hyperlink = link_str
                link_cell.style = "Hyperlink"

                # Coluna do projeto/tag também clicável
                if col_proj:
                    proj_cell = ws.cell(row, col_proj)
                    if proj_cell.value:
                        proj_cell.hyperlink = link_str
                        proj_cell.style = "Hyperlink"

        aplicar_links_na_aba("Publicacoes", ["Tags"])
        aplicar_links_na_aba("Ranking Projetos", ["Projeto"])
        aplicar_links_na_aba("Todos Projetos", ["Projeto_Normalizado", "Projeto_Encontrado"])

        # Ajuste de largura específico para Link_Camara após trocar URL por texto curto
        for ws in wb.worksheets:
            h = header_map(ws)
            col_link = h.get("Link_Camara")
            if col_link:
                ws.column_dimensions[get_column_letter(col_link)].width = 18

        wb.save(caminho_saida)

    except Exception:
        # Não quebra o processamento se o acabamento falhar.
        return


def processar_arquivo(caminho_entrada: Path, caminho_saida: Path, usar_api: bool, callback=None) -> dict:
    inicio = time.time()
    def etapa(pct, msg):
        if callback:
            callback(pct, msg)
    etapa(10, "Lendo planilha e identificando cabeçalho...")
    df_original, info = ler_planilha_exportada(caminho_entrada)
    total_bruto = len(df_original)
    etapa(20, "Localizando colunas e preparando base...")
    col_title = encontrar_coluna(df_original, "Title")
    col_url = encontrar_coluna(df_original, "Url")
    col_domain = encontrar_coluna(df_original, "Domain")
    col_tags = encontrar_coluna(df_original, "Tags")
    col_eng = encontrar_coluna(df_original, "Engagement Score")
    colunas_autor = encontrar_colunas_autor(df_original)
    colunas_link = encontrar_colunas_links(df_original, col_url_principal=col_url)
    colunas_usar_link = list(colunas_link or [])

    # v7.0: variáveis seguras para evitar erros quando o Excel não trouxer colunas extras.
    if colunas_autor is None:
        colunas_autor = []
    if colunas_link is None:
        colunas_link = []
    if not col_title or not col_url:
        raise RuntimeError("Colunas Title e Url não foram localizadas no arquivo.")
    if col_tags is None:
        df_original["Tags"] = ""
        col_tags = "Tags"
    if col_domain is None:
        df_original["Domain"] = ""
        col_domain = "Domain"
    if col_eng is None:
        df_original["Engagement Score"] = ""
        col_eng = "Engagement Score"
    colunas_base = [col_title, col_url, col_domain, col_tags, col_eng]
    colunas_exportar_autor = [c for c in colunas_autor if c not in colunas_base]
    df = df_original[colunas_base + colunas_exportar_autor].copy()
    df.columns = ["Title", "Url", "Domain", "Tags", "Engagement Score"] + [str(c).strip() for c in colunas_exportar_autor]
    etapa(30, "Filtrando redes sociais permitidas...")
    df["Rede"] = [rede_do_post(u, d) for u, d in zip(df["Url"], df["Domain"])]
    ignorados = df[df["Rede"] == "Ignorado"].copy()
    df = df[df["Rede"] != "Ignorado"].reset_index(drop=True)
    # Garante que a leitura de links nunca quebre quando o arquivo não tiver colunas extras de link.
    try:
        colunas_link_internas
    except NameError:
        colunas_link_internas = []

    # v7.0: fallback de segurança para variáveis opcionais de links/autores.
    try:
        colunas_exportar_autor
    except NameError:
        colunas_exportar_autor = []
    try:
        colunas_usar_link
    except NameError:
        colunas_usar_link = []
    try:
        colunas_link_internas
    except NameError:
        colunas_link_internas = [str(c).strip() for c in colunas_usar_link] if colunas_usar_link else []

    df["Situacao"] = ""
    df["Link_Camara"] = ""
    df["Fonte_Identificacao"] = ""
    df["Link_Analisado"] = ""
    df["Escopo"] = ""
    df["Motivo_Escopo"] = ""
    contador = Counter()
    engagement_por_projeto = Counter()
    auditoria = []
    escopo_linhas = []
    todos_projetos_linhas = []
    cache_api = {}
    cache_links = {}
    dados_api_projetos = {}
    total = max(len(df), 1)
    for idx, row in df.iterrows():
        if idx % 25 == 0:
            etapa(min(35 + int((idx / total) * 45), 80), f"Processando publicações... {idx}/{len(df)}")
        texto = f"{row.get('Title','')} {row.get('Url','')}"
        conteudo_link = ""
        fonte_identificacao = "Título/URL do post"
        link_analisado = ""
        engagement_post = limpar_engagement_score(row.get("Engagement Score", 0))
        encontrados = deduplicar_lista_preservando_ordem(extrair_projetos(texto))
        fonte_identificacao = "Título/URL do post"
        link_analisado = ""

        # v6.2: leitura de link otimizada.
        # Só lê link quando não encontrou projeto no título/URL e apenas no modo profissional.
        # Usa cache para não baixar o mesmo link mais de uma vez.
        if not encontrados and usar_api:
            urls_candidatas = urls_para_leitura(row, colunas_link_internas)
            if urls_candidatas and idx % 10 == 0:
                etapa(min(80, 35 + int((idx / total) * 45)), f"Lendo link externo quando necessário... {idx}/{len(df)} | Links únicos: {len(cache_links)}")

            for url_link in urls_candidatas:
                if url_link in cache_links:
                    conteudo_link = cache_links[url_link]
                else:
                    conteudo_link = ler_conteudo_link(url_link)
                    cache_links[url_link] = conteudo_link

                if not conteudo_link:
                    continue

                encontrados_link = deduplicar_lista_preservando_ordem(extrair_projetos(conteudo_link))
                if encontrados_link:
                    encontrados = encontrados_link
                    fonte_identificacao = "Conteúdo do link associado"
                    link_analisado = url_link
                    break

        df.at[idx, "Fonte_Identificacao"] = fonte_identificacao
        df.at[idx, "Link_Analisado"] = link_analisado

        escopo_info = classificar_escopo_texto(texto + " " + conteudo_link, encontrados)
        df.at[idx, "Escopo"] = escopo_info["Escopo"]
        df.at[idx, "Motivo_Escopo"] = escopo_info["Motivo"]

        # v5.5: prioridade absoluta da API da Câmara para projetos completos.
        # Se sigla + número + ano forem validados pela API, o projeto é Câmara dos Deputados,
        # mesmo que o texto mencione município, municipal, assembleia, estadual etc.
        prevalidacao_api = validar_previamente_com_api_camara(encontrados, cache_api) if usar_api else {}
        projetos_api_confirmados = []
        projetos_confirmados_originais = set()

        for p, dados in prevalidacao_api.items():
            dados_api_projetos[p] = dados
            if dados.get("Validado_Camara") == "Sim":
                p_norm = dados.get("Projeto_Normalizado", p)
                projetos_api_confirmados.append(p_norm)
                projetos_confirmados_originais.add(p)
                dados_api_projetos[p_norm] = dados

        encontrados_filtrados, ambiguos = filtrar_ambiguos_sem_ano(texto, encontrados)

        # v7.4:
        # Se houver projeto completo validado na base de Dados Abertos da Câmara,
        # ele deve entrar com Tags/Situação/Link_Camara mesmo que o texto mencione
        # Senado, Câmara Municipal ou Assembleia. O contexto textual vira apenas referência.
        if projetos_api_confirmados:
            df.at[idx, "Escopo"] = "Câmara dos Deputados validado pela API"
            df.at[idx, "Motivo_Escopo"] = "Projeto explícito validado nos Dados Abertos da Câmara; contexto textual usado apenas como referência"

        for item in ambiguos:
            # Não registra como ambíguo se o mesmo projeto foi confirmado pela API.
            if item["Projeto"] in projetos_confirmados_originais:
                continue
            escopo_linhas.append({
                "Linha_Processada": idx + 2,
                "Rede": row.get("Rede", ""),
                "Projeto": item["Projeto"],
                "Escopo": "Indefinido / Revisão manual",
                "Motivo": item["Motivo_Ambiguidade"],
                "Decisao": item["Decisao"],
                "Confianca_Escopo": item["Confianca"],
                "Titulo": str(row.get("Title", ""))[:500],
                "Url": row.get("Url", ""),
            })

        for p in encontrados:
            dados_todos = prevalidacao_api.get(p, {})
            if usar_api and not dados_todos and deve_consultar_api_para_projeto(p, escopo_info["Escopo"]):
                dados_todos = consultar_camara_robusto(p, cache_api)
                dados_api_projetos[p] = dados_todos

            if usar_api and not dados_todos and not deve_consultar_api_para_projeto(p, escopo_info["Escopo"]):
                dados_todos = {
                    "Projeto_Normalizado": p,
                    "Projeto_Original": p,
                    "Validado_Camara": "Não",
                    "Situacao": "",
                    "Ementa": "",
                    "URI_Camara": "",
                    "ID_Proposicao": "",
                    "Link_Camara": "",
                    "Observacao_API": "Sem ano e contexto indica outra Casa Legislativa; não foi inferido ano na API da Câmara",
                    "Metodo_Validacao": "Não consultado por segurança",
                    "Confianca_API": "Baixa",
                }

            escopo_registro = escopo_info["Escopo"]
            motivo_registro = escopo_info["Motivo"]
            decisao_registro = escopo_info["Decisao"]

            if dados_todos.get("Validado_Camara") == "Sim" and projeto_com_ano(p):
                escopo_registro = "Câmara dos Deputados validado pela API"
                motivo_registro = "Projeto explícito validado nos Dados Abertos da Câmara; mantém Link_Camara mesmo com contexto de outra Casa"
                decisao_registro = "Preencher Tags da Câmara"

            todos_projetos_linhas.append({
                "Linha_Processada": idx + 2,
                "Rede": row.get("Rede", ""),
                "Projeto_Encontrado": p,
                "Projeto_Normalizado": dados_todos.get("Projeto_Normalizado", p),
                "Escopo_Contexto": escopo_registro,
                "Motivo_Escopo": motivo_registro,
                "Decisao": decisao_registro,
                "Validado_Camara": dados_todos.get("Validado_Camara", ""),
                "Situacao": dados_todos.get("Situacao", ""),
                "ID_Proposicao": dados_todos.get("ID_Proposicao", ""),
                "Link_Camara": dados_todos.get("Link_Camara", ""),
                "Ementa": dados_todos.get("Ementa", ""),
                "Observacao_API": dados_todos.get("Observacao_API", ""),
                "Engagement Score": row.get("Engagement Score", ""),
                "Fonte_Identificacao": fonte_identificacao,
                "Link_Analisado": link_analisado,
                "Title": str(row.get("Title", ""))[:500],
                "Url": row.get("Url", ""),
            })

        for p in encontrados_filtrados:
            if p in projetos_confirmados_originais:
                escopo_linhas.append({
                    "Linha_Processada": idx + 2,
                    "Rede": row.get("Rede", ""),
                    "Projeto": p,
                    "Escopo": "Câmara dos Deputados validado pela API",
                    "Motivo": "Projeto explícito validado nos Dados Abertos da Câmara; mantém Link_Camara mesmo com contexto de outra Casa",
                    "Decisao": "Preencher Tags da Câmara",
                    "Confianca_Escopo": "Alta",
                    "Titulo": str(row.get("Title", ""))[:500],
                    "Url": row.get("Url", ""),
                })
            else:
                escopo_linhas.append({
                    "Linha_Processada": idx + 2,
                    "Rede": row.get("Rede", ""),
                    "Projeto": p,
                    "Escopo": escopo_info["Escopo"],
                    "Motivo": escopo_info["Motivo"],
                    "Decisao": escopo_info["Decisao"],
                    "Confianca_Escopo": escopo_info["Confianca_Escopo"],
                    "Titulo": str(row.get("Title", ""))[:500],
                    "Url": row.get("Url", ""),
                })

        if ambiguos and not encontrados_filtrados and not projetos_api_confirmados:
            df.at[idx, "Escopo"] = "Indefinido / Revisão manual"
            df.at[idx, "Motivo_Escopo"] = "; ".join(sorted({a["Motivo_Ambiguidade"] for a in ambiguos}))

        if projetos_api_confirmados:
            encontrados_para_tags = projetos_api_confirmados
        elif escopo_info["Escopo"] in ESCOPO_FORA_DA_CAMARA:
            encontrados_para_tags = []
        else:
            encontrados_para_tags = encontrados_filtrados

        if usar_api and encontrados_para_tags and not projetos_api_confirmados:
            encontrados_validados = []
            for p in encontrados_para_tags:
                if not deve_consultar_api_para_projeto(p, escopo_info["Escopo"]):
                    continue
                dados_api = consultar_camara_robusto(p, cache_api)
                dados_api_projetos[p] = dados_api
                if dados_api.get("Validado_Camara") == "Sim":
                    p_norm = dados_api.get("Projeto_Normalizado", p)
                    encontrados_validados.append(p_norm)
                    dados_api_projetos[p_norm] = dados_api
            encontrados_para_tags = encontrados_validados

        if encontrados_para_tags:
            df.at[idx, "Tags"] = combinar_tags(row.get("Tags", ""), encontrados_para_tags)

            situacoes_post = []
            for p_sit in encontrados_para_tags:
                dados_sit = dados_api_projetos.get(p_sit, {}) if usar_api else {}
                situacao = dados_sit.get("Situacao", "")
                if situacao:
                    situacoes_post.append(f"{p_sit}: {situacao}" if len(encontrados_para_tags) > 1 else situacao)
            if situacoes_post:
                df.at[idx, "Situacao"] = "; ".join(situacoes_post)

            link_post = primeiro_link_camara(df.at[idx, "Tags"], dados_api_projetos) if usar_api else ""
            if link_post:
                df.at[idx, "Link_Camara"] = link_post

            if escopo_info["Escopo"] == "Indefinido" and usar_api and not projetos_api_confirmados:
                df.at[idx, "Escopo"] = "Câmara dos Deputados validado pela API"
                df.at[idx, "Motivo_Escopo"] = "Projeto localizado na API da Câmara dos Deputados"

        for p in encontrados_para_tags:
            contador[p] += 1
            engagement_por_projeto[p] += engagement_post
            dados_api = dados_api_projetos.get(p, {}) if usar_api else {}
            auditoria.append({
                "Linha_Processada": idx + 2, "Rede": row.get("Rede", ""), "Projeto": p,
                "Escopo": df.at[idx, "Escopo"],
                "Confianca": dados_api.get("Confianca_API", "Alta" if "/" in p else "Média"),
                "Metodo_Validacao": dados_api.get("Metodo_Validacao", "Regex sem API"),
                "Titulo": str(row.get("Title", ""))[:500], "Url": row.get("Url", ""),
            })
    etapa(85, "Montando ranking e resumo...")
    ranking_linhas = []
    for projeto, freq in contador.items():
        linha = {"Projeto": projeto, "Link_Camara": "", "Frequencia": freq, "Engagement Score": formatar_engagement_score(engagement_por_projeto.get(projeto, 0)), "Escopo": "Câmara dos Deputados"}
        if usar_api:
            dados_api = dados_api_projetos.get(projeto, {})
            linha.update({
                "Link_Camara": dados_api.get("Link_Camara", ""),
                "Validado_Camara": dados_api.get("Validado_Camara", "Sim" if projeto in contador else "Não"),
                "Situacao": dados_api.get("Situacao", ""), "Ementa": dados_api.get("Ementa", ""),
                "URI_Camara": dados_api.get("URI_Camara", ""), "ID_Proposicao": dados_api.get("ID_Proposicao", ""),
                "Observacao_API": dados_api.get("Observacao_API", ""),
                "Metodo_Validacao": dados_api.get("Metodo_Validacao", ""),
                "Confianca_API": dados_api.get("Confianca_API", ""), "Projeto_Original": dados_api.get("Projeto_Original", projeto),
            })
        ranking_linhas.append(linha)
    ranking = pd.DataFrame(ranking_linhas)
    if not ranking.empty:
        ranking = ranking.sort_values("Frequencia", ascending=False)
    else:
        ranking = pd.DataFrame(columns=["Projeto", "Link_Camara", "Frequencia", "Engagement Score"])
    resumo = pd.DataFrame([
        {"Indicador": "Versão", "Valor": f"Radar Legislativo v{VERSAO}"},
        {"Indicador": "Desenvolvedor", "Valor": ASSINATURA},
        {"Indicador": "Arquivo reparado automaticamente", "Valor": "SIM" if info.get("arquivo_reparado") else "NÃO"},
        {"Indicador": "Aba usada", "Valor": info.get("aba_usada")},
        {"Indicador": "Linha do cabeçalho", "Valor": info.get("linha_cabecalho")},
        {"Indicador": "Colunas originais", "Valor": info.get("colunas_originais")},
        {"Indicador": "Colunas mantidas", "Valor": ", ".join(COLUNAS_MANTER)},
        {"Indicador": "Colunas de autor detectadas", "Valor": ", ".join([str(c) for c in colunas_exportar_autor]) if colunas_exportar_autor else "Nenhuma"},
        {"Indicador": "Colunas de link detectadas", "Valor": ", ".join([str(c) for c in colunas_usar_link]) if colunas_usar_link else "Nenhuma"},
        {"Indicador": "Posts brutos", "Valor": total_bruto},
        {"Indicador": "Posts analisados redes sociais", "Valor": len(df)},
        {"Indicador": "X/Twitter", "Valor": int((df["Rede"] == "X/Twitter").sum())},
        {"Indicador": "Facebook", "Valor": int((df["Rede"] == "Facebook").sum())},
        {"Indicador": "Bluesky", "Valor": int((df["Rede"] == "Bluesky").sum())},
        {"Indicador": "Instagram", "Valor": int((df["Rede"] == "Instagram").sum())},
        {"Indicador": "YouTube", "Valor": int((df["Rede"] == "YouTube").sum())},
        {"Indicador": "Sites/blogs/portais ignorados", "Valor": len(ignorados)},
        {"Indicador": "Projetos únicos encontrados na Câmara", "Valor": len(contador)},
        {"Indicador": "Registros classificados por escopo", "Valor": len(escopo_linhas)},
        {"Indicador": "Registros para revisão manual", "Valor": sum(1 for x in escopo_linhas if "Revisão manual" in str(x.get("Escopo", "")) or "revisão manual" in str(x.get("Decisao", "")).lower())},
        {"Indicador": "Links externos lidos (únicos)", "Valor": len(cache_links)},
        {"Indicador": "Modo API Câmara", "Valor": "SIM" if usar_api else "NÃO"},
        {"Indicador": "Tempo de execução (segundos)", "Valor": round(time.time() - inicio, 2)},
    ])
    auditoria_df = pd.DataFrame(auditoria)
    if auditoria_df.empty:
        auditoria_df = pd.DataFrame(columns=["Linha_Processada", "Rede", "Projeto", "Escopo", "Confianca", "Metodo_Validacao", "Titulo", "Url"])

    escopo_df = pd.DataFrame(escopo_linhas)
    if escopo_df.empty:
        escopo_df = pd.DataFrame(columns=[
            "Linha_Processada", "Rede", "Projeto", "Escopo", "Motivo",
            "Decisao", "Confianca_Escopo", "Titulo", "Url"
        ])

    todos_projetos_df = pd.DataFrame(todos_projetos_linhas)
    if todos_projetos_df.empty:
        todos_projetos_df = pd.DataFrame(columns=[
            "Linha_Processada", "Rede", "Projeto_Encontrado", "Projeto_Normalizado",
            "Escopo_Contexto", "Motivo_Escopo", "Validado_Camara", "Situacao",
            "ID_Proposicao", "Link_Camara", "Ementa", "Observacao_API", "Engagement Score", "Fonte_Identificacao", "Link_Analisado", "Title", "Url"
        ])

    ignorados_export = ignorados[["Title", "Url", "Domain", "Tags", "Engagement Score", "Rede"]].copy()
    etapa(92, "Gravando arquivo Excel final...")
    with pd.ExcelWriter(caminho_saida, engine="openpyxl") as writer:
        colunas_posts = ["Title", "Url", "Domain"] + [str(c).strip() for c in colunas_exportar_autor] + ["Tags", "Engagement Score", "Situacao", "Link_Camara", "Fonte_Identificacao", "Link_Analisado", "Escopo", "Motivo_Escopo"]
        df[colunas_posts].to_excel(writer, sheet_name="Publicacoes", index=False)
        resumo.to_excel(writer, sheet_name="Resumo Geral", index=False)
        ranking.to_excel(writer, sheet_name="Ranking Projetos", index=False)
        auditoria_df.to_excel(writer, sheet_name="Auditoria", index=False)
        escopo_df.to_excel(writer, sheet_name="Classificacao Escopo", index=False)
        todos_projetos_df.to_excel(writer, sheet_name="Todos Projetos", index=False)
        ignorados_export.to_excel(writer, sheet_name="Itens Ignorados", index=False)
    aplicar_acabamento_excel(caminho_saida)

    tempo = round(time.time() - inicio, 2)
    etapa(100, "Processamento concluído. Escolha onde salvar o arquivo.")
    return {"saida": str(caminho_saida), "tempo": tempo, "posts": len(df), "ignorados": len(ignorados), "projetos": len(contador), "modo_api": usar_api}

VERDE_CAMARA = "#00543C"
VERDE_CAMARA_2 = "#006B4F"
VERDE_ESCURO = "#003D2C"
VERDE_CLARO = "#F2F7F4"
BRANCO = "#FFFFFF"
CINZA_TEXTO = "#40514A"
CINZA_SUAVE = "#F7FAF8"
AMARELO = "#FFC928"

class RadarApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} - v{VERSAO}")
        self.geometry("1060x760")
        self.minsize(1000, 720)
        self.configure(fg_color=VERDE_CLARO)
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("green")
        self.selected_file = tk.StringVar(value="")
        self.percent = tk.StringVar(value="0%")
        self.mode = tk.StringVar(value="1")
        self.status = tk.StringVar(value="Selecione um arquivo para iniciar.")
        self._build_ui()

    def _load_image(self, path: str, size: tuple[int, int]):
        p = resource_path(path)
        if not Path(p).exists():
            return None
        img = Image.open(p)
        return ctk.CTkImage(light_image=img, dark_image=img, size=size)

    def _build_ui(self):
        header = ctk.CTkFrame(self, fg_color=VERDE_CAMARA, corner_radius=0, height=190)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)
        header_inner = ctk.CTkFrame(header, fg_color="transparent")
        header_inner.pack(fill="both", expand=True, padx=34, pady=22)
        logo_card = ctk.CTkFrame(header_inner, fg_color=VERDE_CAMARA, corner_radius=18, width=290, height=130)
        logo_card.pack(side="left", padx=(0, 34), pady=8)
        logo_card.pack_propagate(False)
        camara_img = self._load_image("assets/radar_legislativo.png", (230, 70))
        if camara_img:
            ctk.CTkLabel(logo_card, text="", image=camara_img).pack(expand=True)
        else:
            ctk.CTkLabel(logo_card, text="RADAR\nLEGISLATIVO", text_color=BRANCO, font=ctk.CTkFont(size=22, weight="bold")).pack(expand=True)
        title_box = ctk.CTkFrame(header_inner, fg_color="transparent")
        title_box.pack(side="left", fill="both", expand=True)
        ctk.CTkLabel(title_box, text=APP_TITLE, text_color=BRANCO, font=ctk.CTkFont(size=42, weight="bold")).pack(anchor="w", pady=(12, 0))
        ctk.CTkLabel(title_box, text=SUBTITLE, text_color="#DCEFE6", font=ctk.CTkFont(size=18)).pack(anchor="w", pady=(4, 0))
        ctk.CTkLabel(title_box, text="Desenvolvido por Deivid Brito\n", text_color="#BFE4D3", font=ctk.CTkFont(size=13), justify="left").pack(anchor="w", pady=(18, 0))
        main = ctk.CTkFrame(self, fg_color=BRANCO, corner_radius=22)
        main.pack(fill="both", expand=True, padx=34, pady=28)
        left = ctk.CTkFrame(main, fg_color="transparent")
        left.pack(side="left", fill="both", expand=True, padx=32, pady=30)
        right = ctk.CTkFrame(main, fg_color=CINZA_SUAVE, corner_radius=18, width=300)
        right.pack(side="right", fill="y", padx=(0, 30), pady=30)
        right.pack_propagate(False)
        ctk.CTkLabel(left, text="1. Selecione o arquivo Excel exportado", text_color=VERDE_CAMARA, font=ctk.CTkFont(size=22, weight="bold")).pack(anchor="w")
        file_row = ctk.CTkFrame(left, fg_color="transparent")
        file_row.pack(fill="x", pady=(14, 28))
        ctk.CTkEntry(file_row, textvariable=self.selected_file, height=46, corner_radius=10, placeholder_text="Nenhum arquivo selecionado", font=ctk.CTkFont(size=13)).pack(side="left", fill="x", expand=True, padx=(0, 12))
        ctk.CTkButton(file_row, text="📁 Selecionar arquivo", height=46, corner_radius=10, fg_color=VERDE_CAMARA_2, hover_color=VERDE_CAMARA, font=ctk.CTkFont(size=14, weight="bold"), command=self.select_file).pack(side="right")
        ctk.CTkLabel(left, text="2. Escolha o modo de execução", text_color=VERDE_CAMARA, font=ctk.CTkFont(size=22, weight="bold")).pack(anchor="w", pady=(0, 14))
        mode_frame = ctk.CTkFrame(left, fg_color="transparent")
        mode_frame.pack(fill="x", pady=(0, 22))
        ctk.CTkRadioButton(mode_frame, text="⚡  Modo Rápido — sem consulta à API pública", variable=self.mode, value="1", text_color="#1F2D2A", font=ctk.CTkFont(size=16)).pack(anchor="w", pady=7)
        ctk.CTkRadioButton(mode_frame, text="🏛️  Modo Profissional — com consulta à API pública", variable=self.mode, value="2", text_color="#1F2D2A", font=ctk.CTkFont(size=16)).pack(anchor="w", pady=7)
        ctk.CTkLabel(left, text="O modo rápido faz a extração local. O modo profissional consulta dados públicos e pode demorar mais.", text_color=CINZA_TEXTO, wraplength=610, font=ctk.CTkFont(size=13)).pack(anchor="w", pady=(0, 22))
        self.start_button = ctk.CTkButton(left, text="🚀  INICIAR PROCESSAMENTO", height=62, corner_radius=14, fg_color=VERDE_CAMARA, hover_color=VERDE_ESCURO, font=ctk.CTkFont(size=19, weight="bold"), command=self.start_processing)
        self.start_button.pack(fill="x", pady=(4, 26))
        ctk.CTkLabel(left, text="Progresso do processamento", text_color=VERDE_CAMARA, font=ctk.CTkFont(size=19, weight="bold")).pack(anchor="w")
        progress_row = ctk.CTkFrame(left, fg_color="transparent")
        progress_row.pack(fill="x", pady=(12, 10))
        self.progress_bar = ctk.CTkProgressBar(progress_row, height=22, progress_color=AMARELO, corner_radius=12)
        self.progress_bar.pack(side="left", fill="x", expand=True)
        self.progress_bar.set(0)
        ctk.CTkLabel(progress_row, textvariable=self.percent, text_color=VERDE_CAMARA, font=ctk.CTkFont(size=16, weight="bold"), width=58).pack(side="right", padx=(12, 0))
        ctk.CTkLabel(left, textvariable=self.status, text_color="#1F2D2A", font=ctk.CTkFont(size=14), wraplength=620, justify="left").pack(anchor="w", pady=(0, 10))
        self.log_box = ctk.CTkTextbox(left, height=115, fg_color="#F8FBF9", text_color="#1F2D2A", corner_radius=12)
        self.log_box.pack(fill="both", expand=True, pady=(6, 0))
        self._log("Pronto para iniciar.")
        ctk.CTkLabel(right, text="Escopo da análise", text_color=VERDE_CAMARA, font=ctk.CTkFont(size=19, weight="bold")).pack(anchor="w", padx=22, pady=(24, 10))
        scope_text = "✓ X/Twitter\n✓ Facebook\n✓ Bluesky\n✓ Instagram\n✓ YouTube\n\nClassifica escopo:\n• Câmara dos Deputados\n• Senado Federal\n• Câmara Municipal\n• Assembleia Legislativa\n• Ambíguos para revisão\n• Todos os projetos encontrados\n\nIgnora automaticamente:\n• Sites\n• Blogs\n• Portais de notícia"
        ctk.CTkLabel(right, text=scope_text, text_color="#1F2D2A", font=ctk.CTkFont(size=15), justify="left").pack(anchor="w", padx=22, pady=(0, 28))
        ctk.CTkLabel(right, text="Entrada de dados", text_color=CINZA_TEXTO, font=ctk.CTkFont(size=13, weight="bold")).pack(anchor="w", padx=22, pady=(8, 6))
        bw_img = self._load_image("assets/radar_legislativo.png", (160, 44))
        if bw_img:
            ctk.CTkLabel(right, text="", image=bw_img).pack(anchor="w", padx=22, pady=(0, 18))
        else:
            ctk.CTkLabel(right, text="Brandwatch", text_color=CINZA_TEXTO).pack(anchor="w", padx=22)

    def _log(self, msg: str):
        self.log_box.insert("end", f"• {msg}\\n")
        self.log_box.see("end")

    def select_file(self):
        file_path = filedialog.askopenfilename(title="Selecione o Excel exportado", filetypes=[("Arquivos Excel", "*.xlsx *.xls"), ("Todos os arquivos", "*.*")])
        if file_path:
            self.selected_file.set(file_path)
            self.status.set("Arquivo selecionado. Escolha o modo e inicie o processamento.")
            self._log(f"Arquivo selecionado: {Path(file_path).name}")

    def start_processing(self):
        arquivo = self.selected_file.get().strip()
        if not arquivo:
            messagebox.showwarning("Arquivo obrigatório", "Selecione o arquivo Excel antes de iniciar.")
            return
        self.start_button.configure(state="disabled", text="PROCESSANDO...")
        self._update_progress(0.08, "8% - Iniciando processamento...")
        self._log("Iniciando processamento.")
        threading.Thread(target=self._run_process, args=(arquivo, self.mode.get()), daemon=True).start()

    def _run_process(self, arquivo: str, modo: str):
        try:
            entrada = Path(arquivo)
            temp_saida = Path(tempfile.gettempdir()) / f"{entrada.stem}_PROCESSADO_{int(time.time())}.xlsx"
            def cb(pct, msg):
                self._update_progress(pct/100, f"{pct}% - {msg}")
            resultado = processar_arquivo(entrada, temp_saida, usar_api=(modo == "2"), callback=cb)
            self.after(0, lambda: self._ask_save_final(temp_saida, resultado))
        except Exception as e:
            self._update_progress(0.0, "Erro durante o processamento.")
            self._thread_log(f"Erro: {e}")
            self.after(0, lambda: self.start_button.configure(state="normal", text="🚀  INICIAR PROCESSAMENTO"))
            self.after(0, lambda: messagebox.showerror("Erro", str(e)))

    def _ask_save_final(self, arquivo_gerado: Path, resultado: dict):
        try:
            destino = filedialog.asksaveasfilename(
                title="Salvar resultado do Radar Legislativo",
                defaultextension=".xlsx",
                initialdir=str(Path(self.selected_file.get()).parent),
                initialfile=Path(self.selected_file.get()).stem + "_PROCESSADO.xlsx",
                filetypes=[("Arquivo Excel", "*.xlsx")]
            )
            if not destino:
                self._update_progress(1.0, "100% - Processamento concluído. Arquivo mantido temporariamente.")
                self._log(f"Arquivo gerado em: {arquivo_gerado}")
                self.start_button.configure(state="normal", text="🚀  INICIAR PROCESSAMENTO")
                messagebox.showinfo("Concluído", f"Processamento concluído.\\n\\nArquivo gerado em:\\n{arquivo_gerado}")
                return
            import shutil
            destino_path = Path(destino)
            destino_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(arquivo_gerado, destino_path)
            self._update_progress(1.0, "100% - Processamento concluído e arquivo salvo com sucesso.")
            self._log(f"Arquivo salvo em: {destino_path}")
            self._log(f"Posts analisados: {resultado.get('posts')} | Projetos únicos: {resultado.get('projetos')}")
            self.start_button.configure(state="normal", text="🚀  INICIAR PROCESSAMENTO")
            messagebox.showinfo("Concluído", f"Processamento concluído com sucesso.\\n\\nArquivo salvo em:\\n{destino_path}")
        except Exception as e:
            self._update_progress(1.0, "100% - Processado, mas houve erro ao salvar no local escolhido.")
            self._log(f"Erro ao salvar: {e}")
            self.start_button.configure(state="normal", text="🚀  INICIAR PROCESSAMENTO")
            messagebox.showerror("Erro ao salvar", str(e))

    def _update_progress(self, value: float, text: str):
        self.after(0, lambda: self.progress_bar.set(value))
        self.after(0, lambda: self.percent.set(f"{int(value * 100)}%"))
        self.after(0, lambda: self.status.set(text))

    def _thread_log(self, msg: str):
        self.after(0, lambda: self._log(msg))

if __name__ == "__main__":
    app = RadarApp()
    app.mainloop()
