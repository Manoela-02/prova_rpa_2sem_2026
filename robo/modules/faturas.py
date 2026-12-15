import asyncio
from collections import Counter, defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import logging
from pathlib import Path
import re
import time

from openpyxl import Workbook, load_workbook
import requests

COLUNAS_FATURAS = [
    "arquivo",
    "numero",
    "documento",
    "razao_social",
    "categoria",
    "emissao",
    "vencimento",
    "moeda",
    "valor_original",
    "cotacao",
    "valor_brl",
    "email_contato",
]
COLUNAS_PENDENCIAS = ["arquivo", "motivo"]
COLUNAS_RESUMO = ["razao_social", "qtd_faturas", "total_brl"]
COLUNAS_ANOMALIAS = ["arquivo", "tipo", "detalhe"]


def _somente_digitos(valor: str | None) -> str:
    if not valor:
        return ""
    return "".join(ch for ch in str(valor) if ch.isdigit())


def _formatar_documento(doc_bruto: str | None) -> str:
    if not doc_bruto:
        return ""
    digitos = _somente_digitos(doc_bruto)
    if len(digitos) == 14:
        return f"{digitos[:2]}.{digitos[2:5]}.{digitos[5:8]}/{digitos[8:12]}-{digitos[12:]}"
    if len(digitos) == 9:
        return digitos
    return doc_bruto.strip()


def _parse_valor_decimal(valor_str: str | None) -> Decimal | None:
    if not valor_str:
        return None
    limpo = valor_str.replace("R$", "").replace("USD", "").replace("EUR", "").strip()
    if not limpo:
        return None
    if "," in limpo:
        limpo = limpo.replace(".", "").replace(",", ".")
    try:
        val = Decimal(limpo)
    except InvalidOperation:
        return None
    return val if val.is_finite() and val > Decimal("0") else None


def _normalizar_data(data_str: str | None) -> str | None:
    if not data_str:
        return None
    m = re.search(r"\b(\d{2}/\d{2}/\d{4}|\d{4}-\d{2}-\d{2})\b", data_str.strip())
    if not m:
        return None
    bruto = m.group(1)
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(bruto, fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return None


def _extrair_texto_pdf(caminho_pdf: Path) -> str:
    try:
        from pypdf import PdfReader
        from pypdf.errors import PdfReadError, PdfStreamError

        try:
            leitor = PdfReader(str(caminho_pdf))
        except (PdfStreamError, PdfReadError, Exception):
            return ""
        return "\n".join((pagina.extract_text() or "") for pagina in leitor.pages)
    except ImportError:
        import pdfplumber

        with pdfplumber.open(str(caminho_pdf)) as pdf:
            return "\n".join((pagina.extract_text() or "") for pagina in pdf.pages)


def _extrair_campos_fatura(texto: str) -> dict[str, str | None]:
    numero_m = re.search(r"\b(NF-\d{4}-\d{4})\b", texto, re.IGNORECASE)
    cnpj_m = re.search(r"\b\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}\b|\b\d{14}\b", texto)
    nif_m = re.search(r"(?:\bNIF[:\s-]*)?(\b\d{9}\b)", texto, re.IGNORECASE)
    email_m = re.search(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b", texto)

    datas = re.findall(r"\b(?:\d{2}/\d{2}/\d{4}|\d{4}-\d{2}-\d{2})\b", texto)
    emissao = _normalizar_data(datas[0]) if len(datas) >= 1 else None
    vencimento = _normalizar_data(datas[1]) if len(datas) >= 2 else None

    valor_m = re.search(
        r"(?:R\$\s*|US\$\s*|USD\s*|EUR\s*|Total\s*:?\s*(?:R\$|US\$|USD|EUR)?\s*|Valor\s*(?:Total|L[ií]quido|Bruto)?\s*:?\s*(?:R\$|US\$|USD|EUR)?\s*)([0-9]{1,3}(?:[.,][0-9]{3})*(?:[.,][0-9]{2})|[0-9]+(?:[.,][0-9]{2}))",
        texto,
        re.IGNORECASE,
    )

    doc_raw = cnpj_m.group(0) if cnpj_m else (nif_m.group(1) if nif_m else None)
    return {
        "numero": numero_m.group(1).upper() if numero_m else None,
        "documento": _formatar_documento(doc_raw) if doc_raw else None,
        "emissao": emissao,
        "vencimento": vencimento,
        "valor_bruto": valor_m.group(1) if valor_m else None,
        "email_contato": email_m.group(0) if email_m else None,
    }


def _carregar_fornecedores(caminho_planilha: Path) -> dict[str, dict[str, str]]:
    wb = load_workbook(caminho_planilha, read_only=False, data_only=True)
    try:
        nome_aba = "fornecedores" if "fornecedores" in wb.sheetnames else wb.sheetnames[0]
        linhas_ws = wb[nome_aba].iter_rows(values_only=True)
        cabecalho = next(linhas_ws, None)
        if not cabecalho:
            return {}
        colunas = {str(c).strip().lower(): i for i, c in enumerate(cabecalho) if c is not None}
        idx_doc = colunas.get("documento") if "documento" in colunas else colunas.get("cnpj")
        idx_razao = colunas.get("razao_social") or colunas.get("fornecedor") or colunas.get("nome")
        idx_cat = colunas.get("categoria")
        idx_moeda = colunas.get("moeda")

        mapa: dict[str, dict[str, str]] = {}
        for linha in linhas_ws:
            if idx_doc is None or idx_doc >= len(linha) or linha[idx_doc] is None:
                continue
            chave = "".join(ch for ch in str(linha[idx_doc]) if ch.isdigit())
            if not chave:
                continue
            moeda_raw = (
                str(linha[idx_moeda]).strip().upper()
                if idx_moeda is not None and idx_moeda < len(linha) and linha[idx_moeda]
                else "BRL"
            )
            mapa[chave] = {
                "razao_social": (
                    str(linha[idx_razao]).strip()
                    if idx_razao is not None and idx_razao < len(linha) and linha[idx_razao]
                    else ""
                ),
                "categoria": (
                    str(linha[idx_cat]).strip()
                    if idx_cat is not None and idx_cat < len(linha) and linha[idx_cat]
                    else ""
                ),
                "moeda": moeda_raw or "BRL",
            }
        return mapa
    finally:
        wb.close()

def _converter_brl(valor_original: Decimal, cotacao: Decimal) -> Decimal:
    return (valor_original * cotacao).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def gerar_relatorio_faturas_xlsx(
    faturas_validas: list[dict],
    pendencias: list[dict[str, str]],
    limite_alcada: Decimal,
    caminho_saida: Path,
) -> Path:
    contagem_numeros = Counter(item["numero"] for item in faturas_validas)
    anomalias: list[dict[str, str]] = []
    resumo_map: dict[str, dict] = defaultdict(
        lambda: {"razao_social": "", "qtd_faturas": 0, "total_brl": Decimal("0.00")}
    )

    for item in faturas_validas:
        valor_brl = Decimal(str(item["valor_brl"]))
        razao = item["razao_social"]
        resumo_map[razao]["razao_social"] = razao
        resumo_map[razao]["qtd_faturas"] += 1
        resumo_map[razao]["total_brl"] += valor_brl

        if contagem_numeros[item["numero"]] > 1:
            anomalias.append(
                {
                    "arquivo": item["arquivo"],
                    "tipo": "NUMERO_DUPLICADO",
                    "detalhe": f"Número {item['numero']} aparece em múltiplos PDFs.",
                }
            )
        dt_emissao = datetime.strptime(item["emissao"], "%d/%m/%Y")
        dt_vencimento = datetime.strptime(item["vencimento"], "%d/%m/%Y")
        if dt_vencimento < dt_emissao:
            anomalias.append(
                {
                    "arquivo": item["arquivo"],
                    "tipo": "VENCIMENTO_ANTES_EMISSAO",
                    "detalhe": f"Vencimento {item['vencimento']} anterior à emissão {item['emissao']}.",
                }
            )
        if valor_brl > limite_alcada:
            anomalias.append(
                {
                    "arquivo": item["arquivo"],
                    "tipo": "VALOR_ACIMA_ALCADA",
                    "detalhe": f"Valor em BRL {valor_brl:.2f} acima do limite {limite_alcada:.2f}.",
                }
            )

    faturas_ord = sorted(faturas_validas, key=lambda x: x["numero"])
    pendencias_ord = sorted(pendencias, key=lambda x: x["arquivo"])
    resumo_ord = sorted(resumo_map.values(), key=lambda x: x["total_brl"], reverse=True)
    anomalias_ord = sorted(anomalias, key=lambda x: (x["arquivo"], x["tipo"]))

    wb = Workbook()
    ws_fat = wb.active
    ws_fat.title = "faturas"
    ws_fat.append(COLUNAS_FATURAS)
    for row in faturas_ord:
        ws_fat.append([row.get(col, "") for col in COLUNAS_FATURAS])

    ws_pend = wb.create_sheet("pendencias")
    ws_pend.append(COLUNAS_PENDENCIAS)
    for row in pendencias_ord:
        ws_pend.append([row.get(col, "") for col in COLUNAS_PENDENCIAS])

    ws_res = wb.create_sheet("resumo_fornecedor")
    ws_res.append(COLUNAS_RESUMO)
    for row in resumo_ord:
        ws_res.append([row["razao_social"], row["qtd_faturas"], float(row["total_brl"])])

    ws_anom = wb.create_sheet("anomalias")
    ws_anom.append(COLUNAS_ANOMALIAS)
    for row in anomalias_ord:
        ws_anom.append([row.get(col, "") for col in COLUNAS_ANOMALIAS])

    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(caminho_saida)
    return caminho_saida


async def _buscar_cotacoes_async(base_url_api: str, timeout: float = 10.0) -> dict[str, Decimal]:
    def _consultar(moeda: str) -> tuple[str, Decimal]:
        url = f"{base_url_api.rstrip('/')}/api/cotacao/{moeda}-BRL"
        resp = requests.get(url, timeout=timeout)
        resp.raise_for_status()
        dados = resp.json()
        bloco = dados.get(f"{moeda}BRL", dados)
        return moeda, Decimal(str(bloco["bid"]))

    pares = await asyncio.gather(
        asyncio.to_thread(_consultar, "USD"),
        asyncio.to_thread(_consultar, "EUR"),
    )
    return dict(pares)


def processar_faturas(
    pasta_faturas: Path,
    caminho_fornecedores: Path,
    caminho_saida: Path,
    base_url_api: str = "http://localhost:8000",
    limite_alcada: Decimal = Decimal("10000.00"),
    timeout: float = 10.0,
    logger: logging.Logger | None = None,
) -> Path:
    log = logger or logging.getLogger("robo_faturas")
    cadastro = _carregar_fornecedores(caminho_fornecedores)

    t0 = time.perf_counter()
    cotacoes = asyncio.run(_buscar_cotacoes_async(base_url_api=base_url_api, timeout=timeout))
    cotacoes["BRL"] = Decimal("1.00")
    log.info("Cotações obtidas em paralelo em %.2fs", time.perf_counter() - t0)

    faturas_validas: list[dict] = []
    pendencias: list[dict[str, str]] = []

    pdfs = sorted(pasta_faturas.glob("*.pdf")) if pasta_faturas.exists() else []
    for pdf in pdfs:
        try:
            texto = _extrair_texto_pdf(pdf)
        except Exception as exc:
            log.warning("PDF ilegível %s: %s", pdf.name, exc)
            pendencias.append({"arquivo": pdf.name, "motivo": "ARQUIVO_ILEGIVEL"})
            continue

        campos = _extrair_campos_fatura(texto)
        obrigatorios = ("numero", "documento", "emissao", "vencimento", "valor_bruto", "email_contato")
        faltando = next((c for c in obrigatorios if not campos.get(c)), None)
        if faltando:
            pendencias.append({"arquivo": pdf.name, "motivo": f"CAMPO_AUSENTE:{faltando}"})
            continue

        chave_doc = _somente_digitos(campos["documento"])
        fornecedor = cadastro.get(chave_doc)
        if not fornecedor:
            pendencias.append({"arquivo": pdf.name, "motivo": "FORNECEDOR_NAO_CADASTRADO"})
            continue

        valor_orig = _parse_valor_decimal(campos["valor_bruto"])
        if valor_orig is None:
            pendencias.append({"arquivo": pdf.name, "motivo": "CAMPO_AUSENTE:valor_original"})
            continue

        moeda = fornecedor.get("moeda") or "BRL"
        cotacao = cotacoes.get(moeda, Decimal("1.00"))
        valor_brl = _converter_brl(valor_orig, cotacao)

        faturas_validas.append(
            {
                "arquivo": pdf.name,
                "numero": campos["numero"],
                "documento": campos["documento"],
                "razao_social": fornecedor.get("razao_social", ""),
                "categoria": fornecedor.get("categoria", ""),
                "emissao": campos["emissao"],
                "vencimento": campos["vencimento"],
                "moeda": moeda,
                "valor_original": f"{valor_orig:.2f}",
                "cotacao": f"{cotacao:.4f}",
                "valor_brl": f"{valor_brl:.2f}",
                "email_contato": campos["email_contato"],
            }
        )

    return gerar_relatorio_faturas_xlsx(
        faturas_validas=faturas_validas,
        pendencias=pendencias,
        limite_alcada=limite_alcada,
        caminho_saida=caminho_saida,
    )
