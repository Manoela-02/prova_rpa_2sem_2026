import csv
from decimal import Decimal, InvalidOperation
from pathlib import Path
import time
from urllib.parse import urljoin
from urllib.robotparser import RobotFileParser

from bs4 import BeautifulSoup
import requests

COLUNAS_CATALOGO = ["sku", "nome", "fornecedor", "preco", "em_promocao"]


def _parse_preco(texto: str | None) -> Decimal | None:
    if not texto:
        return None
    limpo = " ".join(texto.split()).replace("R$", "").replace("USD", "").strip()
    if not limpo:
        return None
    if "," in limpo:
        limpo = limpo.replace(".", "").replace(",", ".")
    try:
        valor = Decimal(limpo)
    except InvalidOperation:
        return None
    return valor if valor.is_finite() and valor > Decimal("0") else None


def _carregar_robots(base_url: str, user_agent: str, timeout: float = 10.0) -> tuple[RobotFileParser, float]:
    robots_url = urljoin(base_url.rstrip("/") + "/", "/robots.txt")
    parser = RobotFileParser()
    parser.set_url(robots_url)
    delay = 0.0
    try:
        resp = requests.get(robots_url, headers={"User-Agent": user_agent}, timeout=timeout)
        if resp.status_code == 200:
            linhas = resp.text.splitlines()
            parser.parse(linhas)
            crawl_delay = parser.crawl_delay(user_agent) or parser.crawl_delay("*")
            if crawl_delay is not None:
                delay = float(crawl_delay)
    except requests.RequestException:
        pass
    return parser, delay


def raspar_catalogo(
    url_inicial: str = "http://localhost:8000/catalogo/",
    user_agent: str = "ContaFacilBot/1.0",
    timeout: float = 10.0,
) -> list[dict[str, str]]:
    parser, crawl_delay = _carregar_robots(url_inicial, user_agent=user_agent, timeout=timeout)
    session = requests.Session()
    session.headers.update({"User-Agent": user_agent})

    url_atual: str | None = url_inicial
    visitadas: set[str] = set()
    itens: list[dict[str, str]] = []

    while url_atual and url_atual not in visitadas:
        visitadas.add(url_atual)
        if not parser.can_fetch(user_agent, url_atual):
            break

        if crawl_delay > 0:
            time.sleep(crawl_delay)

        resp = session.get(url_atual, timeout=timeout)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")

        for card in soup.select(".produto, .card-produto, article"):
            sku_el = card.select_one("[data-sku], .sku")
            nome_el = card.select_one(".nome, .titulo, h2, h3")
            forn_el = card.select_one(".fornecedor, .marca")
            promo_el = card.select_one(".preco-promocional, .promocao, .preco-promo")
            reg_el = card.select_one(".preco-regular, .preco, .valor")

            sku = " ".join((sku_el.get("data-sku") or sku_el.get_text() if sku_el else "").split())
            nome = " ".join((nome_el.get_text() if nome_el else "").split())
            fornecedor = " ".join((forn_el.get_text() if forn_el else "").split())
            preco_promo = _parse_preco(promo_el.get_text() if promo_el else None)
            preco_reg = _parse_preco(reg_el.get_text() if reg_el else None)

            if not sku or not nome:
                continue

            em_promo = preco_promo is not None
            preco_efetivo = preco_promo if em_promo else preco_reg
            if preco_efetivo is None:
                continue

            itens.append(
                {
                    "sku": sku,
                    "nome": nome,
                    "fornecedor": fornecedor,
                    "preco": f"{preco_efetivo:.2f}",
                    "em_promocao": "sim" if em_promo else "nao",
                }
            )

        prox_link = soup.find("a", string=lambda t: t and "próxima" in t.strip().lower())
        if not prox_link or not prox_link.get("href"):
            prox_link = soup.select_one("a.proxima, a[rel='next']")
        url_atual = urljoin(url_atual, prox_link["href"]) if prox_link and prox_link.get("href") else None

    itens.sort(key=lambda item: item["sku"])
    return itens


def salvar_catalogo_csv(itens: list[dict[str, str]], caminho_saida: Path) -> Path:
    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    with caminho_saida.open("w", encoding="utf-8", newline="") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=COLUNAS_CATALOGO, delimiter=",")
        escritor.writeheader()
        escritor.writerows(itens)
    return caminho_saida
