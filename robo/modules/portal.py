import csv
import json
import logging
from pathlib import Path
import time
from typing import Any
from urllib.parse import urljoin

from selenium import webdriver
from selenium.common.exceptions import NoAlertPresentException, TimeoutException, WebDriverException
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select, WebDriverWait

COLUNAS_PORTAL = [
    "referencia",
    "acao",
    "status",
    "mensagem_alerta",
    "detalhe",
]


def _criar_driver(headless: bool = False) -> webdriver.Chrome:
    opcoes = Options()
    if headless:
        opcoes.add_argument("--headless=new")
    opcoes.add_argument("--no-sandbox")
    opcoes.add_argument("--disable-dev-shm-usage")
    opcoes.add_argument("--window-size=1366,768")
    opcoes.add_argument("--disable-gpu")
    opcoes.add_argument("--disable-extensions")
    opcoes.add_argument("--no-first-run")
    opcoes.add_argument("--no-default-browser-check")
    return webdriver.Chrome(options=opcoes)


def _fazer_login(driver: webdriver.Chrome, wait: WebDriverWait, url_login: str, usuario: str, senha: str) -> None:
    driver.get(url_login)
    campo_user = wait.until(EC.presence_of_element_located((By.ID, "usuario")))
    campo_senha = wait.until(EC.presence_of_element_located((By.ID, "senha")))
    botao_entrar = wait.until(EC.element_to_be_clickable((By.ID, "entrar")))

    campo_user.clear()
    campo_user.send_keys(usuario)
    campo_senha.clear()
    campo_senha.send_keys(senha)
    botao_entrar.click()

    wait.until(lambda d: "faturas.html" in d.current_url or d.find_elements(By.ID, "tabela-faturas"))
    wait.until(EC.visibility_of_element_located((By.ID, "conteudo")))


def _coletar_links_pagina(driver: webdriver.Chrome, wait: WebDriverWait, base_url: str) -> list[tuple[str, str]]:
    wait.until(EC.visibility_of_element_located((By.ID, "conteudo")))
    time.sleep(0.3)
    linhas = driver.find_elements(By.CSS_SELECTOR, "#tabela-faturas tbody tr")
    itens: list[tuple[str, str]] = []
    for tr in linhas:
        num = (tr.get_attribute("data-numero") or "").strip()
        links = tr.find_elements(By.CSS_SELECTOR, "a.aprovar")
        if not links:
            continue
        href = (links[0].get_attribute("href") or "").strip()
        if not href:
            continue
        url_completa = urljoin(base_url, href)
        if not num:
            celulas = tr.find_elements(By.CSS_SELECTOR, "td.numero")
            num = celulas[0].text.strip() if celulas else url_completa
        itens.append((num, url_completa))
    return itens


def _aprovar_fatura_na_pagina(
    driver: webdriver.Chrome,
    wait: WebDriverWait,
    url_fatura: str,
    numero_fatura: str,
    observacao: str,
    janela_principal: str,
    logger: logging.Logger,
) -> dict[str, Any]:
    driver.get(url_fatura)
    wait.until(EC.presence_of_element_located((By.ID, "centro-custo")))

    def _select_pronto(d: webdriver.Chrome) -> bool:
        el = d.find_element(By.ID, "centro-custo")
        if el.get_attribute("disabled") is not None:
            return False
        opcoes_validas = [
            o for o in el.find_elements(By.TAG_NAME, "option")
            if (o.get_attribute("value") or "").strip() != ""
        ]
        return len(opcoes_validas) > 0

    wait.until(_select_pronto)
    controle_cc = Select(driver.find_element(By.ID, "centro-custo"))
    opcoes_validas = [
        o for o in controle_cc.options
        if (o.get_attribute("value") or "").strip() != ""
    ]
    valor_cc = (opcoes_validas[0].get_attribute("value") or "").strip()
    controle_cc.select_by_value(valor_cc)

    wait.until(EC.frame_to_be_available_and_switch_to_it((By.ID, "frame-observacao")))
    try:
        campo_obs = wait.until(EC.presence_of_element_located((By.ID, "observacao")))
        campo_obs.clear()
        campo_obs.send_keys(observacao)
    finally:
        driver.switch_to.default_content()

    handles_antes = list(driver.window_handles)
    botao_aprovar = wait.until(EC.element_to_be_clickable((By.ID, "aprovar")))
    botao_aprovar.click()

    alerta = wait.until(EC.alert_is_present())
    msg_alerta = (alerta.text or "").strip()
    alerta.accept()

    def _resultado_pronto(d):
        links = d.find_elements(By.ID, "link-comprovante")
        if links and links[0].is_displayed():
            return "link"
        res = d.find_elements(By.ID, "resultado")
        if res and (res[0].text or "").strip():
            return "resultado"
        return False

    estado_pos = wait.until(_resultado_pronto)
    if estado_pos != "link":
        res_el = driver.find_element(By.ID, "resultado")
        msg_res = (res_el.text or "").strip()
        if "fatura aprovada" in msg_res.lower():
            links_internos = res_el.find_elements(By.TAG_NAME, "a")
            if links_internos:
                links_internos[0].click()
            else:
                return {
                    "referencia": numero_fatura,
                    "acao": "aprovar_fatura",
                    "status": "APROVADA",
                    "mensagem_alerta": msg_alerta,
                    "detalhe": f"CC={valor_cc} | {msg_res.splitlines()[0]}",
                }
        else:
            status_res = "BLOQUEADA" if "limite" in msg_res.lower() or "alcada" in msg_res.lower() else "ERRO"
            return {
                "referencia": numero_fatura,
                "acao": "aprovar_fatura",
                "status": status_res,
                "mensagem_alerta": msg_alerta,
                "detalhe": f"CC={valor_cc} | {msg_res}",
            }

    link_comp = driver.find_element(By.ID, "link-comprovante")
    link_comp.click()

    wait.until(lambda d: len(d.window_handles) > len(handles_antes))
    novas_abas = [h for h in driver.window_handles if h not in handles_antes and h != janela_principal]
    info_comprovante = ""

    if novas_abas:
        aba_comp = novas_abas[0]
        driver.switch_to.window(aba_comp)
        try:
            def _protocolo_carregado(d: webdriver.Chrome) -> bool:
                els = d.find_elements(By.ID, "protocolo")
                if not els:
                    return False
                return bool((els[0].text or "").strip())

            WebDriverWait(driver, 10.0).until(_protocolo_carregado)
            protocolo = driver.find_element(By.ID, "protocolo").text.strip()
            comp_num = driver.find_elements(By.ID, "comp-numero")
            comp_cc = driver.find_elements(By.ID, "comp-centro-custo")
            num_txt = comp_num[0].text.strip() if comp_num else numero_fatura
            cc_txt = comp_cc[0].text.strip() if comp_cc else valor_cc
            info_comprovante = f"CC={cc_txt} | Fatura={num_txt} | Protocolo={protocolo}"
        finally:
            driver.close()
            driver.switch_to.window(janela_principal)

    return {
        "referencia": numero_fatura,
        "acao": "aprovar_fatura",
        "status": "APROVADA",
        "mensagem_alerta": msg_alerta,
        "detalhe": info_comprovante or f"CC={valor_cc}",
    }


def executar_portal(
    url_login: str = "http://localhost:8000/portal/login.html",
    usuario: str = "robo.contas",
    senha: str = "Rpa@2026",
    caminho_saida_csv: Path = Path("saida/portal_aprovacoes.csv"),
    timeout: float = 15.0,
    headless: bool = True,
    max_paginas: int = 20,
    observacao: str = "Aprovado automaticamente via RPA ContaFacil BPO.",
    logger: logging.Logger | None = None,
) -> Path:
    log = logger or logging.getLogger("robo_portal")
    driver = _criar_driver(headless=headless)
    driver.set_page_load_timeout(timeout)
    wait = WebDriverWait(driver, timeout)
    registros: list[dict[str, Any]] = []

    try:
        _fazer_login(driver, wait, url_login=url_login, usuario=usuario, senha=senha)
        janela_principal = driver.current_window_handle
        url_lista = driver.current_url
        pagina_atual = 1
        urls_visitadas: set[str] = set()

        while pagina_atual <= max_paginas:
            if driver.current_url != url_lista:
                driver.get(url_lista)
            itens_pagina = _coletar_links_pagina(driver, wait, base_url=driver.current_url)

            for num_fatura, url_fatura in itens_pagina:
                if url_fatura in urls_visitadas:
                    continue
                urls_visitadas.add(url_fatura)
                try:
                    registro = _aprovar_fatura_na_pagina(
                        driver=driver,
                        wait=wait,
                        url_fatura=url_fatura,
                        numero_fatura=num_fatura,
                        observacao=observacao,
                        janela_principal=janela_principal,
                        logger=log,
                    )
                    registros.append(registro)
                except (TimeoutException, NoAlertPresentException, WebDriverException) as exc:
                    driver.switch_to.default_content()
                    if driver.current_window_handle != janela_principal and janela_principal in driver.window_handles:
                        driver.switch_to.window(janela_principal)
                    registros.append(
                        {
                            "referencia": num_fatura,
                            "acao": "aprovar_fatura",
                            "status": "ERRO",
                            "mensagem_alerta": "",
                            "detalhe": str(exc).splitlines()[0][:200],
                        }
                    )

            driver.get(url_lista)
            wait.until(EC.visibility_of_element_located((By.ID, "conteudo")))
            botoes_prox = driver.find_elements(By.ID, "proxima")
            if not botoes_prox:
                break
            btn_prox = botoes_prox[0]
            if not btn_prox.is_enabled() or btn_prox.get_attribute("disabled") is not None:
                break

            info_antes = driver.find_element(By.ID, "info-pagina").text.strip()
            btn_prox.click()
            wait.until(lambda d: d.find_element(By.ID, "info-pagina").text.strip() != info_antes)
            url_lista = driver.current_url
            pagina_atual += 1

        caminho_saida_csv.parent.mkdir(parents=True, exist_ok=True)
        with caminho_saida_csv.open("w", newline="", encoding="utf-8") as arq:
            writer = csv.DictWriter(arq, fieldnames=COLUNAS_PORTAL)
            writer.writeheader()
            writer.writerows(registros)

        return caminho_saida_csv
    finally:
        driver.quit()


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")
    saida = executar_portal()
    print(json.dumps({"arquivo_gerado": str(saida)}, ensure_ascii=False))

