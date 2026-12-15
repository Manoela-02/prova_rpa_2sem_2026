from concurrent.futures import ThreadPoolExecutor
import csv
from decimal import Decimal
import json
import logging
from pathlib import Path
import queue
import threading
import time
from typing import Any

from openpyxl import load_workbook
import requests

COLUNAS_LANCAMENTOS_ERP = [
    "id_lancamento",
    "origem",
    "documento",
    "fornecedor",
    "valor_brl",
    "status",
    "http_status",
    "tentativas",
    "detalhe",
]


def _carregar_itens_faturas_xlsx(caminho_relatorio: Path) -> list[dict[str, Any]]:
    if not caminho_relatorio.exists():
        return []
    wb = load_workbook(caminho_relatorio, read_only=True, data_only=True)
    try:
        if "faturas" not in wb.sheetnames:
            return []
        linhas = wb["faturas"].iter_rows(values_only=True)
        cabecalho = next(linhas, None)
        if not cabecalho:
            return []
        idx = {str(col).strip().lower(): i for i, col in enumerate(cabecalho) if col is not None}
        itens: list[dict[str, Any]] = []
        for linha in linhas:
            numero = str(linha[idx["numero"]]).strip() if "numero" in idx and idx["numero"] < len(linha) and linha[idx["numero"]] else ""
            valor_brl = linha[idx["valor_brl"]] if "valor_brl" in idx and idx["valor_brl"] < len(linha) else None
            if not numero or valor_brl is None:
                continue
            itens.append(
                {
                    "id_lancamento": numero,
                    "origem": "faturas",
                    "documento": str(linha[idx["documento"]]).strip() if "documento" in idx and idx["documento"] < len(linha) and linha[idx["documento"]] else "",
                    "fornecedor": str(linha[idx["razao_social"]]).strip() if "razao_social" in idx and idx["razao_social"] < len(linha) and linha[idx["razao_social"]] else "",
                    "valor_brl": f"{Decimal(str(valor_brl)):.2f}",
                }
            )
        return itens
    finally:
        wb.close()


def _enviar_com_retry(
    url_erp: str,
    payload: dict[str, Any],
    headers: dict[str, str],
    max_retries: int,
    timeout: float,
    backoff_base: float,
    logger: logging.Logger,
) -> tuple[str, int | None, int, str]:
    tentativa = 0
    while True:
        tentativa += 1
        try:
            resp = requests.post(url_erp, json=payload, headers=headers, timeout=timeout)
            status_code = resp.status_code

            if status_code in (200, 201):
                return "SUCESSO", status_code, tentativa, resp.text.strip()[:200]

            if status_code == 503 and tentativa <= max_retries:
                espera = backoff_base * (2 ** (tentativa - 1))
                logger.warning(
                    "ERP retornou 503 para %s (tentativa %d/%d). Aguardando %.2fs...",
                    payload.get("id_lancamento"),
                    tentativa,
                    max_retries,
                    espera,
                )
                time.sleep(espera)
                continue

            return "ERRO", status_code, tentativa, resp.text.strip()[:200]

        except requests.RequestException as exc:
            if tentativa <= max_retries:
                espera = backoff_base * (2 ** (tentativa - 1))
                logger.warning(
                    "Falha de rede no ERP para %s (tentativa %d/%d): %s. Aguardando %.2fs...",
                    payload.get("id_lancamento"),
                    tentativa,
                    max_retries,
                    exc,
                    espera,
                )
                time.sleep(espera)
                continue
            return "ERRO", None, tentativa, str(exc)[:200]


def enviar_lancamentos_erp(
    itens: list[dict[str, Any]],
    base_url_api: str = "http://localhost:8000",
    erp_token: str = "",
    caminho_saida_csv: Path = Path("saida/lancamentos_erp.csv"),
    max_retries: int = 3,
    timeout: float = 10.0,
    num_workers: int = 4,
    backoff_base: float = 0.5,
    logger: logging.Logger | None = None,
) -> Path:
    log = logger or logging.getLogger("robo_erp")
    url_erp = f"{base_url_api.rstrip('/')}/api/erp/lancamentos"
    headers = {"Content-Type": "application/json"}
    if erp_token:
        headers["Authorization"] = f"Bearer {erp_token}"

    fila: queue.Queue[dict[str, Any] | None] = queue.Queue()
    resultados: list[dict[str, Any]] = []
    lock_resultados = threading.Lock()

    for item in itens:
        fila.put(item)
    for _ in range(max(1, num_workers)):
        fila.put(None)

    def _worker() -> None:
        while True:
            item = fila.get()
            try:
                if item is None:
                    return
                payload = {
                    "id_lancamento": item["id_lancamento"],
                    "origem": item.get("origem", "faturas"),
                    "documento": item.get("documento", ""),
                    "fornecedor": item.get("fornecedor", ""),
                    "valor_brl": str(item["valor_brl"]),
                }
                status, http_status, tentativas, detalhe = _enviar_com_retry(
                    url_erp=url_erp,
                    payload=payload,
                    headers=headers,
                    max_retries=max_retries,
                    timeout=timeout,
                    backoff_base=backoff_base,
                    logger=log,
                )
                registro = {
                    "id_lancamento": item["id_lancamento"],
                    "origem": item.get("origem", "faturas"),
                    "documento": item.get("documento", ""),
                    "fornecedor": item.get("fornecedor", ""),
                    "valor_brl": str(item["valor_brl"]),
                    "status": status,
                    "http_status": http_status if http_status is not None else "",
                    "tentativas": tentativas,
                    "detalhe": detalhe,
                }
                with lock_resultados:
                    resultados.append(registro)
            finally:
                fila.task_done()

    with ThreadPoolExecutor(max_workers=max(1, num_workers)) as pool:
        futures = [pool.submit(_worker) for _ in range(max(1, num_workers))]
        fila.join()
        for fut in futures:
            fut.result()

    resultados_ordenados = sorted(resultados, key=lambda r: r["id_lancamento"])
    caminho_saida_csv.parent.mkdir(parents=True, exist_ok=True)
    with caminho_saida_csv.open("w", newline="", encoding="utf-8") as arq:
        writer = csv.DictWriter(arq, fieldnames=COLUNAS_LANCAMENTOS_ERP)
        writer.writeheader()
        writer.writerows(resultados_ordenados)

    return caminho_saida_csv


def executar_erp(
    caminho_relatorio_faturas: Path,
    caminho_saida_csv: Path,
    base_url_api: str = "http://localhost:8000",
    erp_token: str = "",
    max_retries: int = 3,
    timeout: float = 10.0,
    num_workers: int = 4,
    logger: logging.Logger | None = None,
) -> Path:
    itens = _carregar_itens_faturas_xlsx(caminho_relatorio_faturas)
    return enviar_lancamentos_erp(
        itens=itens,
        base_url_api=base_url_api,
        erp_token=erp_token,
        caminho_saida_csv=caminho_saida_csv,
        max_retries=max_retries,
        timeout=timeout,
        num_workers=num_workers,
        logger=logger,
    )


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")
    saida = executar_erp(
        caminho_relatorio_faturas=Path("saida/relatorio_faturas.xlsx"),
        caminho_saida_csv=Path("saida/lancamentos_erp.csv"),
    )
    print(json.dumps({"arquivo_gerado": str(saida)}, ensure_ascii=False))
