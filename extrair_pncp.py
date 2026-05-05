"""
Extrai licitações do PNCP filtradas por termos no objeto, com itens e vencedores, e gera Excel.

A listagem vem de /api/consulta/v1/contratacoes/proposta. Itens e resultados são obtidos via
/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{sequencial}/... (endpoint público GET), pois o path
/consulta/v1/contratacoes/.../itens não está disponível na API de consulta.
"""

from __future__ import annotations

import logging
import sys
import time
from datetime import date, datetime, timedelta
from typing import Any

import pandas as pd
import requests
from openpyxl.utils import get_column_letter
from tqdm import tqdm

# --- Parâmetros configuráveis ---
DIAS_RETROATIVOS = 90
TERMOS_FILTRO = ["almoxarifado virtual", "almoxarifado-virtual"]
MODALIDADES = [6, 7, 1, 2]  # 6=Pregão Eletrônico, 7=Pregão Presencial, 1/2=Leilão
ARQUIVO_SAIDA = "almoxarifado_virtual_resultados.xlsx"
PAUSA_ENTRE_REQUESTS = 1.5  # segundos, para não sobrecarregar o servidor

# A API de consulta rejeita tamanhoPagina=500; valores como 50 costumam funcionar (mínimo 10).
TAMANHO_PAGINA_CONTRATACOES = 50

CONSULTA_BASE = "https://pncp.gov.br/api/consulta/v1"
PNCP_BASE = "https://pncp.gov.br/api/pncp/v1"

USER_AGENT = "Mozilla/5.0 (compatible; extrair-pncp/1.0; +https://pncp.gov.br)"
MAX_RETRIES = 3

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    datefmt="%H:%M:%S",
    stream=sys.stdout,
)
log = logging.getLogger("extrair_pncp")


def _norm_text(s: str | None) -> str:
    if not s:
        return ""
    return s.casefold()


def objeto_bate_filtro(objeto: str | None, termos: list[str]) -> bool:
    o = _norm_text(objeto)
    return any(_norm_text(t) in o for t in termos)


def map_esfera(esfera_id: Any) -> str:
    if esfera_id is None:
        return ""
    raw = str(esfera_id).strip()
    m = {
        "1": "Federal",
        "2": "Estadual",
        "3": "Municipal",
        "F": "Federal",
        "E": "Estadual",
        "M": "Municipal",
    }
    return m.get(raw, raw)


def data_publicacao_compra(compra: dict[str, Any]) -> str | None:
    for k in ("dataPublicacaoResultado", "dataPublicacao", "dataPublicacaoPncp"):
        v = compra.get(k)
        if v:
            return str(v).split("T")[0].split(" ")[0]
    return None


def montar_link_pncp(cnpj: str, ano: int | str, sequencial: int | str) -> str:
    return f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{sequencial}"


def codigo_catalogo_item(item: dict[str, Any]) -> str | None:
    for k in ("catalogoItemId", "codigoItem", "catalogoCodigoItem"):
        v = item.get(k)
        if v is not None and str(v).strip() != "":
            return str(v)
    cat = item.get("catalogo")
    if isinstance(cat, dict):
        for k in ("id", "codigo", "codigoItem"):
            v = cat.get(k)
            if v is not None:
                return str(v)
    return None


def cnpj_fornecedor(res: dict[str, Any]) -> str | None:
    v = res.get("numeroCnpjFornecedor") or res.get("niFornecedor")
    if v is None:
        return None
    s = str(v).strip()
    return s or None


def session_with_headers() -> requests.Session:
    s = requests.Session()
    s.headers.update(
        {
            "User-Agent": USER_AGENT,
            "Accept": "application/json",
        }
    )
    return s


def get_json(
    session: requests.Session,
    url: str,
    *,
    params: dict | None = None,
    retornar_none_se_404: bool = False,
) -> Any | None:
    last_err: Exception | None = None
    for attempt in range(MAX_RETRIES):
        try:
            r = session.get(url, params=params, timeout=120)
            if retornar_none_se_404 and r.status_code == 404:
                time.sleep(PAUSA_ENTRE_REQUESTS)
                return None
            r.raise_for_status()
            time.sleep(PAUSA_ENTRE_REQUESTS)
            return r.json()
        except (requests.RequestException, ValueError) as e:
            last_err = e
            wait = 2**attempt
            log.warning("Falha na requisição (tentativa %s/%s): %s", attempt + 1, MAX_RETRIES, e)
            time.sleep(wait)
    assert last_err is not None
    raise last_err


def buscar_contratacoes_pagina(
    session: requests.Session,
    modalidade_id: int,
    data_inicial: str,
    data_final: str,
    pagina: int,
) -> dict[str, Any]:
    url = f"{CONSULTA_BASE}/contratacoes/proposta"
    params = {
        "modalidadeId": modalidade_id,
        "dataInicial": data_inicial,
        "dataFinal": data_final,
        "pagina": pagina,
        "tamanhoPagina": TAMANHO_PAGINA_CONTRATACOES,
    }
    return get_json(session, url, params=params)


def buscar_itens_compra(session: requests.Session, cnpj: str, ano: int, sequencial: int) -> list[dict[str, Any]]:
    url = f"{PNCP_BASE}/orgaos/{cnpj}/compras/{ano}/{sequencial}/itens"
    data = get_json(session, url, params={"pagina": 1, "tamanhoPagina": 500})
    if isinstance(data, list):
        return data
    if isinstance(data, dict) and isinstance(data.get("data"), list):
        return data["data"]
    return []


def buscar_resultados_item(
    session: requests.Session, cnpj: str, ano: int, sequencial: int, num_item: int
) -> list[dict[str, Any]]:
    url = f"{PNCP_BASE}/orgaos/{cnpj}/compras/{ano}/{sequencial}/itens/{num_item}/resultados"
    data = get_json(session, url, retornar_none_se_404=True)
    if data is None:
        return []
    if isinstance(data, list):
        return data
    if isinstance(data, dict) and isinstance(data.get("data"), list):
        return data["data"]
    return []


def coletar_compras_filtradas(
    session: requests.Session, data_inicial: str, data_final: str
) -> list[dict[str, Any]]:
    vistos: set[tuple[str, int, int]] = set()
    filtradas: list[dict[str, Any]] = []

    for modalidade_id in MODALIDADES:
        pagina = 1
        total_paginas = 1
        while pagina <= total_paginas:
            log.info(
                "Modalidade %s — buscando página %s (de %s)",
                modalidade_id,
                pagina,
                total_paginas if pagina > 1 else "?",
            )
            resp = buscar_contratacoes_pagina(session, modalidade_id, data_inicial, data_final, pagina)
            total_paginas = int(resp.get("totalPaginas") or 1)
            lote = resp.get("data") or []
            n_match = 0
            for c in lote:
                if not objeto_bate_filtro(c.get("objetoCompra"), TERMOS_FILTRO):
                    continue
                org = c.get("orgaoEntidade") or {}
                cnpj = str(org.get("cnpj") or "").strip()
                ano = c.get("anoCompra")
                seq = c.get("sequencialCompra")
                if not cnpj or ano is None or seq is None:
                    continue
                chave = (cnpj, int(ano), int(seq))
                if chave in vistos:
                    continue
                vistos.add(chave)
                filtradas.append(c)
                n_match += 1
            log.info(
                "Modalidade %s — página %s: %s contratações na página, %s passaram no filtro (acumulado único: %s)",
                modalidade_id,
                pagina,
                len(lote),
                n_match,
                len(filtradas),
            )
            pagina += 1

    return filtradas


def montar_linhas_detalhe(session: requests.Session, compras: list[dict[str, Any]]) -> list[dict[str, Any]]:
    linhas: list[dict[str, Any]] = []
    for compra in tqdm(compras, desc="Contratações (itens/resultados)", unit="compra"):
        org = compra.get("orgaoEntidade") or {}
        uo = compra.get("unidadeOrgao") or {}
        cnpj = str(org.get("cnpj") or "").strip()
        ano = int(compra["anoCompra"])
        sequencial = int(compra["sequencialCompra"])
        esfera_raw = org.get("esferaId")
        link = montar_link_pncp(cnpj, ano, sequencial)
        data_pub = data_publicacao_compra(compra)

        itens = buscar_itens_compra(session, cnpj, ano, sequencial)
        log.info(
            "Compra %s — %s itens",
            compra.get("numeroControlePNCP"),
            len(itens),
        )

        for item in itens:
            num_item = item.get("numeroItem")
            if num_item is None:
                continue
            num_item = int(num_item)
            resultados = buscar_resultados_item(session, cnpj, ano, sequencial, num_item)

            qtd = item.get("quantidade")
            try:
                qtd_f = float(qtd) if qtd is not None else None
            except (TypeError, ValueError):
                qtd_f = None

            vu_est = item.get("valorUnitarioEstimado")
            try:
                vu_est_f = float(vu_est) if vu_est is not None else None
            except (TypeError, ValueError):
                vu_est_f = None

            if not resultados:
                vu = vu_est_f
                vt = (qtd_f * vu) if qtd_f is not None and vu is not None else item.get("valorTotal")
                try:
                    vt_f = float(vt) if vt is not None else None
                except (TypeError, ValueError):
                    vt_f = None
                linhas.append(
                    {
                        "Data publicação": data_pub,
                        "Órgão": org.get("razaoSocial"),
                        "UF": uo.get("ufSigla"),
                        "Município": uo.get("municipioNome"),
                        "Esfera": map_esfera(esfera_raw),
                        "Modalidade": compra.get("modalidadeNome"),
                        "Nº pregão / processo": compra.get("numeroControlePNCP"),
                        "Objeto": compra.get("objetoCompra"),
                        "Nº item": num_item,
                        "Código catálogo": codigo_catalogo_item(item),
                        "Descrição item": item.get("descricao"),
                        "Unidade": item.get("unidadeMedida"),
                        "Quantidade": qtd_f,
                        "Valor unitário (R$)": vu,
                        "Valor total (R$)": vt_f,
                        "Vencedor (razão social)": None,
                        "CNPJ vencedor": None,
                        "Situação resultado": None,
                        "Link PNCP": link,
                    }
                )
                continue

            for res in resultados:
                vu_h = res.get("valorUnitarioHomologado")
                try:
                    vu_h_f = float(vu_h) if vu_h is not None else None
                except (TypeError, ValueError):
                    vu_h_f = None
                vu = vu_h_f if vu_h_f is not None else vu_est_f

                vt_h = res.get("valorTotalHomologado")
                try:
                    vt_h_f = float(vt_h) if vt_h is not None else None
                except (TypeError, ValueError):
                    vt_h_f = None
                if vt_h_f is None and qtd_f is not None and vu is not None:
                    vt_h_f = qtd_f * vu
                elif vt_h_f is None:
                    try:
                        vt_h_f = float(item.get("valorTotal")) if item.get("valorTotal") is not None else None
                    except (TypeError, ValueError):
                        vt_h_f = None

                linhas.append(
                    {
                        "Data publicação": data_pub,
                        "Órgão": org.get("razaoSocial"),
                        "UF": uo.get("ufSigla"),
                        "Município": uo.get("municipioNome"),
                        "Esfera": map_esfera(esfera_raw),
                        "Modalidade": compra.get("modalidadeNome"),
                        "Nº pregão / processo": compra.get("numeroControlePNCP"),
                        "Objeto": compra.get("objetoCompra"),
                        "Nº item": num_item,
                        "Código catálogo": codigo_catalogo_item(item),
                        "Descrição item": item.get("descricao"),
                        "Unidade": item.get("unidadeMedida"),
                        "Quantidade": qtd_f,
                        "Valor unitário (R$)": vu,
                        "Valor total (R$)": vt_h_f,
                        "Vencedor (razão social)": res.get("nomeRazaoSocialFornecedor"),
                        "CNPJ vencedor": cnpj_fornecedor(res),
                        "Situação resultado": res.get("situacaoCompraItemResultadoNome"),
                        "Link PNCP": link,
                    }
                )

    return linhas


def _vencedores_unicos(gr: pd.DataFrame) -> str:
    venc = gr["Vencedor (razão social)"].dropna().astype(str).str.strip()
    venc = venc[venc != ""]
    uniq: list[str] = []
    for x in venc:
        if x not in uniq:
            uniq.append(x)
    return " | ".join(uniq)


def resumo_por_pregao(df: pd.DataFrame) -> pd.DataFrame:
    cols = [
        "Nº pregão / processo",
        "Data publicação",
        "Órgão",
        "UF",
        "Qtd. itens distintos",
        "Vencedores",
        "Valor total homologado (R$)",
        "Link PNCP",
    ]
    if df.empty:
        return pd.DataFrame(columns=cols)

    gkey = "Nº pregão / processo"
    rows: list[dict[str, Any]] = []
    for key, gr in df.groupby(gkey, dropna=False):
        soma = pd.to_numeric(gr["Valor total (R$)"], errors="coerce").sum(min_count=1)
        rows.append(
            {
                gkey: key,
                "Data publicação": gr["Data publicação"].iloc[0],
                "Órgão": gr["Órgão"].iloc[0],
                "UF": gr["UF"].iloc[0],
                "Qtd. itens distintos": int(gr["Nº item"].nunique()),
                "Vencedores": _vencedores_unicos(gr),
                "Valor total homologado (R$)": float(soma) if soma is not None and not pd.isna(soma) else None,
                "Link PNCP": gr["Link PNCP"].iloc[0],
            }
        )
    return pd.DataFrame(rows, columns=cols)


def aplicar_formato_excel(caminho: str) -> None:
    from openpyxl import load_workbook

    wb = load_workbook(caminho)
    money_fmt = '[$R$-416] #,##0.00'

    colunas_moeda_itens = {"Valor unitário (R$)", "Valor total (R$)"}
    colunas_moeda_resumo = {"Valor total homologado (R$)"}

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ws.freeze_panes = "A2"
        header = [c.value for c in ws[1]]
        for j, name in enumerate(header, start=1):
            if sheet_name == "Itens detalhados" and name in colunas_moeda_itens:
                for row in range(2, ws.max_row + 1):
                    ws.cell(row=row, column=j).number_format = money_fmt
            if sheet_name == "Resumo por pregão" and name in colunas_moeda_resumo:
                for row in range(2, ws.max_row + 1):
                    ws.cell(row=row, column=j).number_format = money_fmt

        for j in range(1, ws.max_column + 1):
            letra = get_column_letter(j)
            maxlen = 0
            for row in range(1, min(ws.max_row, 500) + 1):
                cell = ws.cell(row=row, column=j)
                v = cell.value
                if v is None:
                    continue
                L = len(str(v))
                if L > maxlen:
                    maxlen = L
            ws.column_dimensions[letra].width = min(max(10, maxlen + 2), 60)

    wb.save(caminho)


def main() -> None:
    hoje = date.today()
    inicio = hoje - timedelta(days=DIAS_RETROATIVOS)
    data_inicial = inicio.strftime("%Y%m%d")
    data_final = hoje.strftime("%Y%m%d")
    log.info("Período: %s a %s", data_inicial, data_final)

    session = session_with_headers()
    compras = coletar_compras_filtradas(session, data_inicial, data_final)
    log.info("Total de contratações únicas após filtro: %s", len(compras))

    linhas = montar_linhas_detalhe(session, compras)
    df_itens = pd.DataFrame(linhas)
    df_resumo = resumo_por_pregao(df_itens)

    caminho = ARQUIVO_SAIDA
    with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
        df_itens.to_excel(writer, sheet_name="Itens detalhados", index=False)
        df_resumo.to_excel(writer, sheet_name="Resumo por pregão", index=False)

    aplicar_formato_excel(caminho)

    n_itens = len(df_itens)
    total_rs = pd.to_numeric(df_itens["Valor total (R$)"], errors="coerce").sum(min_count=1)
    total_rs_f = float(total_rs) if total_rs is not None and not pd.isna(total_rs) else 0.0

    print()
    print("--- Resumo ---")
    print(f"Contratações encontradas (com filtro): {len(compras)}")
    print(f"Total de linhas no detalhe (itens/resultados): {n_itens}")
    print(f"Valor total homologado (soma dos totais por linha): R$ {total_rs_f:,.2f}")
    print(f"Arquivo salvo: {caminho}")


if __name__ == "__main__":
    main()
