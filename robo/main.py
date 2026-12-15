
import argparse
from decimal import Decimal
import json
from pathlib import Path
import sys

try:
    from robo.config.settings import Configuracoes, exibir_configuracoes
    from robo.modules.catalogo import raspar_catalogo, salvar_catalogo_csv
    from robo.modules.email import executar_email
    from robo.modules.erp import executar_erp
    from robo.modules.faturas import processar_faturas
    from robo.modules.lote import executar_processamento_lotes
    from robo.modules.portal import executar_portal
except ModuleNotFoundError:
    RAIZ_ROBO = Path(__file__).resolve().parent
    if str(RAIZ_ROBO) not in sys.path:
        sys.path.insert(0, str(RAIZ_ROBO))
    from config.settings import Configuracoes, exibir_configuracoes
    from modules.catalogo import raspar_catalogo, salvar_catalogo_csv
    from modules.email import executar_email
    from modules.erp import executar_erp
    from modules.faturas import processar_faturas
    from modules.lote import executar_processamento_lotes
    from modules.portal import executar_portal

COMANDOS_ORDENADOS = ("lote", "catalogo", "faturas", "erp", "portal", "email")
TODOS_COMANDOS = (
    "config",
    "lote",
    "desktop",
    "catalogo",
    "faturas",
    "erp",
    "portal",
    "email",
    "tudo",
)


def _caminho_estado(config: Configuracoes) -> Path:
    return Path(
        getattr(
            config,
            "caminho_estado",
            Path(__file__).resolve().parent / "estado" / "estado.json",
        )
    )


def _carregar_estado(caminho: Path) -> dict:
    if not caminho.exists():
        return {"concluidos": []}
    try:
        dados = json.loads(caminho.read_text(encoding="utf-8"))
        if isinstance(dados, dict) and isinstance(dados.get("concluidos"), list):
            return dados
    except Exception:
        pass
    return {"concluidos": []}


def _marcar_concluido(caminho: Path, comando: str) -> None:
    estado = _carregar_estado(caminho)
    concluidos = list(estado.get("concluidos", []))
    if comando not in concluidos:
        concluidos.append(comando)
    estado["concluidos"] = concluidos
    caminho.parent.mkdir(parents=True, exist_ok=True)
    caminho.write_text(
        json.dumps(estado, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _limpar_estado_se_solicitado(config: Configuracoes, limpar_estado: bool) -> None:
    if not limpar_estado:
        return
    caminho_estado = _caminho_estado(config)
    if caminho_estado.exists():
        caminho_estado.unlink()


def executar_comando(
    comando: str,
    config: Configuracoes,
    limpar_estado: bool = False,
    usar_estado: bool = False,
) -> int:
    raiz_robo = Path(__file__).resolve().parent
    raiz_repo = raiz_robo.parent
    caminho_estado = _caminho_estado(config)

    if usar_estado and comando in COMANDOS_ORDENADOS:
        estado_atual = _carregar_estado(caminho_estado)
        if comando in estado_atual.get("concluidos", []):
            print(f"Etapa '{comando}' já concluída no estado; pulando.")
            return 0

    try:
        if comando == "config":
            exibir_configuracoes(config)
            return 0

        if comando == "lote":
            limite_alcada = Decimal(
                str(
                    getattr(config, "limite_alcada", None)
                    or getattr(config, "LIMITE_ALCADA", "10000.00")
                )
            )
            limite_marketing = Decimal(
                str(
                    getattr(config, "limite_marketing", None)
                    or getattr(config, "LIMITE_MARKETING", "5000.00")
                )
            )
            planilha = Path(
                getattr(config, "caminho_fornecedores", None)
                or getattr(config, "CAMINHO_FORNECEDORES", None)
                or raiz_repo / "dados" / "fornecedores.xlsx"
            )
            executar_processamento_lotes(
                caminho_planilha=planilha,
                limite_alcada=limite_alcada,
                limite_marketing=limite_marketing,
            )
            if usar_estado:
                _marcar_concluido(caminho_estado, comando)
            return 0

        if comando == "catalogo":
            ra = getattr(config, "ra", None) or getattr(config, "RA", "6326244")
            user_agent = (
                getattr(config, "user_agent_catalogo", None)
                or getattr(config, "USER_AGENT_CATALOGO", None)
                or f"ContaFacilBot/1.0 (RA {ra})"
            )
            url_catalogo = (
                getattr(config, "url_catalogo", None)
                or getattr(config, "URL_CATALOGO", None)
                or "http://localhost:8000/catalogo/"
            )
            timeout = float(
                getattr(config, "timeout_segundos", None)
                or getattr(config, "TIMEOUT_SEGUNDOS", 10.0)
            )

            itens = raspar_catalogo(
                url_inicial=url_catalogo,
                user_agent=user_agent,
                timeout=timeout,
            )
            salvar_catalogo_csv(
                itens=itens,
                caminho_saida=raiz_robo / "saida" / "catalogo.csv",
            )
            if usar_estado:
                _marcar_concluido(caminho_estado, comando)
            return 0

        if comando == "faturas":
            pasta_faturas = Path(
                getattr(config, "caminho_faturas", None)
                or getattr(config, "CAMINHO_FATURAS", None)
                or raiz_repo / "dados" / "faturas"
            )
            planilha_forn = Path(
                getattr(config, "caminho_fornecedores", None)
                or getattr(config, "CAMINHO_FORNECEDORES", None)
                or raiz_repo / "dados" / "fornecedores.xlsx"
            )
            url_api = (
                getattr(config, "url_api", None)
                or getattr(config, "URL_API", None)
                or getattr(config, "base_url_api", None)
                or "http://localhost:8000"
            )
            limite_alcada = Decimal(
                str(
                    getattr(config, "limite_alcada", None)
                    or getattr(config, "LIMITE_ALCADA", "10000.00")
                )
            )
            timeout = float(
                getattr(config, "timeout_segundos", None)
                or getattr(config, "TIMEOUT_SEGUNDOS", 10.0)
            )

            processar_faturas(
                pasta_faturas=pasta_faturas,
                caminho_fornecedores=planilha_forn,
                caminho_saida=raiz_robo / "saida" / "relatorio_faturas.xlsx",
                base_url_api=url_api,
                limite_alcada=limite_alcada,
                timeout=timeout,
            )
            if usar_estado:
                _marcar_concluido(caminho_estado, comando)
            return 0

        if comando == "erp":
            url_api = (
                getattr(config, "url_api", None)
                or getattr(config, "URL_API", None)
                or getattr(config, "base_url_api", None)
                or "http://localhost:8000"
            )
            erp_token = (
                getattr(config, "erp_token", None)
                or getattr(config, "ERP_TOKEN", None)
                or ""
            )
            max_retries = int(
                getattr(config, "max_retries", None)
                or getattr(config, "MAX_RETRIES", 3)
            )
            timeout = float(
                getattr(config, "timeout_segundos", None)
                or getattr(config, "TIMEOUT_SEGUNDOS", 10.0)
            )

            executar_erp(
                caminho_relatorio_faturas=raiz_robo / "saida" / "relatorio_faturas.xlsx",
                caminho_saida_csv=raiz_robo / "saida" / "lancamentos_erp.csv",
                base_url_api=url_api,
                erp_token=erp_token,
                max_retries=max_retries,
                timeout=timeout,
            )
            if usar_estado:
                _marcar_concluido(caminho_estado, comando)
            return 0

        if comando == "portal":
            url_portal = (
                getattr(config, "url_portal", None)
                or getattr(config, "URL_PORTAL", None)
                or "http://localhost:8000/portal/login.html"
            )
            usuario_portal = (
                getattr(config, "portal_usuario", None)
                or getattr(config, "PORTAL_USER", None)
                or "robo.contas"
            )
            senha_portal = (
                getattr(config, "portal_senha", None)
                or getattr(config, "PORTAL_PASSWORD", None)
                or "Rpa@2026"
            )
            timeout = float(
                getattr(config, "timeout_segundos", None)
                or getattr(config, "TIMEOUT_SEGUNDOS", 10.0)
            )

            executar_portal(
                url_login=url_portal,
                usuario=usuario_portal,
                senha=senha_portal,
                caminho_saida_csv=raiz_robo / "saida" / "portal_aprovacoes.csv",
                timeout=timeout,
            )
            if usar_estado:
                _marcar_concluido(caminho_estado, comando)
            return 0

        if comando == "email":
            executar_email(
                pasta_saida=raiz_robo / "saida",
                config=config,
            )
            if usar_estado:
                _marcar_concluido(caminho_estado, comando)
            return 0

        if comando == "tudo":
            _limpar_estado_se_solicitado(config, limpar_estado)
            for etapa in COMANDOS_ORDENADOS:
                codigo = executar_comando(
                    etapa,
                    config=config,
                    limpar_estado=False,
                    usar_estado=True,
                )
                if codigo != 0:
                    return codigo
            return 0

        print(f"Comando '{comando}' ainda não implementado.")
        return 1
    except Exception as exc:
        print(f"Falha ao executar '{comando}': {exc}")
        return 1


def menu_interativo(config: Configuracoes) -> int:
    while True:
        print("\n=== ContaFacil BPO - Contas a Pagar ===")
        for idx, cmd in enumerate(TODOS_COMANDOS, start=1):
            print(f"{idx} - {cmd}")
        print("0 - Sair")

        opcao = input("Escolha uma opção: ").strip()
        if opcao == "0":
            return 0

        if not opcao.isdigit() or not (1 <= int(opcao) <= len(TODOS_COMANDOS)):
            print("Opção inválida.")
            continue

        comando = TODOS_COMANDOS[int(opcao) - 1]
        limpar = (
            comando == "tudo"
            and input("Limpar estado antes? (s/N): ").strip().lower() == "s"
        )
        executar_comando(comando, config=config, limpar_estado=limpar)


def construir_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="CLI do robô de automação")
    parser.add_argument(
        "comando",
        nargs="?",
        choices=TODOS_COMANDOS,
        help="Comando a executar",
    )
    parser.add_argument(
        "--limpar-estado",
        action="store_true",
        help="Limpa o estado antes de executar 'tudo'",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = construir_parser()
    args = parser.parse_args(argv)
    config = Configuracoes.carregar_do_ambiente()

    if args.comando is None:
        return menu_interativo(config)
    return executar_comando(
        args.comando,
        config=config,
        limpar_estado=args.limpar_estado,
    )


if __name__ == "__main__":
    sys.exit(main())

