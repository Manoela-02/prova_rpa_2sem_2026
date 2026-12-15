import csv
from datetime import datetime
from decimal import Decimal, InvalidOperation
import logging
from pathlib import Path

from openpyxl import load_workbook

COLUNAS_RESULTADO = [
    "arquivo_lote",
    "id_pagamento",
    "cnpj_fornecedor",
    "categoria",
    "valor",
    "vencimento",
    "status",
]


def _somente_digitos(valor) -> str:
    if valor is None:
        return ""
    return "".join(ch for ch in str(valor) if ch.isdigit())


def _diretorio_lotes(base_dir: Path | None = None) -> Path:
    raiz = base_dir if base_dir is not None else Path(__file__).resolve().parent.parent.parent
    for candidato in (raiz / "dados" / "lotes", Path.cwd() / "dados" / "lotes"):
        if candidato.exists():
            return candidato
    raise FileNotFoundError(f"Diretório de lotes não encontrado: {raiz / 'dados' / 'lotes'}")


def _calcular_digito_cnpj(base: str, pesos: list[int]) -> str:
    soma = sum(int(digito) * peso for digito, peso in zip(base, pesos))
    resto = soma % 11
    return "0" if resto < 2 else str(11 - resto)


def normalizar_data(data) -> str:
    if data is None:
        raise ValueError("Data não pode ser nula.")
    texto = str(data).strip()
    if not texto:
        raise ValueError("Data vazia.")
    for formato in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(texto, formato).strftime("%d/%m/%Y")
        except ValueError:
            continue
    raise ValueError(f"Data inválida ou em formato não suportado: {data!r}")


def normalizar_valor(valor) -> Decimal:
    if valor is None:
        raise ValueError("Valor monetário não pode ser nulo.")
    texto = str(valor).replace("R$", "").strip()
    if not texto:
        raise ValueError("Valor monetário vazio.")
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    try:
        resultado = Decimal(texto)
    except InvalidOperation as exc:
        raise ValueError(f"Valor monetário inválido: {valor!r}") from exc
    if not resultado.is_finite():
        raise ValueError(f"Valor monetário não finito: {valor!r}")
    return resultado


def validar_cnpj(cnpj) -> bool:
    if cnpj is None:
        return False
    digitos = _somente_digitos(cnpj)
    if len(digitos) != 14 or len(set(digitos)) == 1:
        return False
    dv1 = _calcular_digito_cnpj(digitos[:12], [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2])
    if digitos[12] != dv1:
        return False
    dv2 = _calcular_digito_cnpj(digitos[:13], [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2])
    return digitos[13] == dv2


def consultar_categoria_fornecedor(caminho_planilha: str | Path, cnpj: str) -> str | None:
    caminho = Path(caminho_planilha)
    if not caminho.exists():
        raise FileNotFoundError(f"Planilha de fornecedores não encontrada: {caminho}")
    cnpj_alvo = _somente_digitos(cnpj)
    if len(cnpj_alvo) != 14:
        return None

    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        if "fornecedores" not in wb.sheetnames:
            raise ValueError("Aba 'fornecedores' não encontrada na planilha.")
        linhas = wb["fornecedores"].iter_rows(values_only=True)
        cabecalho = next(linhas, None)
        if not cabecalho:
            return None
        colunas = {str(nome).strip().lower(): idx for idx, nome in enumerate(cabecalho) if nome is not None}
        idx_doc, idx_cat = colunas.get("documento"), colunas.get("categoria")
        if idx_doc is None or idx_cat is None:
            raise ValueError("Colunas 'documento' e 'categoria' são obrigatórias na aba 'fornecedores'.")
        for linha in linhas:
            if idx_doc < len(linha) and idx_cat < len(linha) and _somente_digitos(linha[idx_doc]) == cnpj_alvo:
                cat = linha[idx_cat]
                return str(cat).strip() if cat is not None else None
        return None
    finally:
        wb.close()


def decidir_status_pagamento(
    valor: Decimal | str | int | float | None,
    cnpj: str,
    categoria: str | None,
    limite_alcada: Decimal = Decimal("10000.00"),
    limite_marketing: Decimal = Decimal("5000.00"),
) -> str:
    if valor is None or isinstance(valor, bool):
        return "ERRO_CRITICO"
    if isinstance(valor, Decimal):
        valor_decimal = valor
    else:
        try:
            valor_decimal = Decimal(str(valor).strip().replace(",", "."))
        except InvalidOperation:
            return "ERRO_CRITICO"
    if not valor_decimal.is_finite() or valor_decimal <= Decimal("0"):
        return "ERRO_CRITICO"
    if not validar_cnpj(cnpj):
        return "REJEITADO_CADASTRO"
    limite = limite_marketing if (categoria or "").strip().lower() == "marketing" else limite_alcada
    return "AUDITORIA" if valor_decimal > limite else "APROVADO"


def configurar_logger(caminho_log: str | Path | None = None) -> logging.Logger:
    logger = logging.getLogger("robo_lote")
    logger.setLevel(logging.INFO)
    logger.propagate = False
    if logger.handlers:
        return logger
    formato = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    console = logging.StreamHandler()
    console.setFormatter(formato)
    logger.addHandler(console)
    if caminho_log is not None:
        log_path = Path(caminho_log)
        log_path.parent.mkdir(parents=True, exist_ok=True)
        arquivo = logging.FileHandler(log_path, encoding="utf-8")
        arquivo.setFormatter(formato)
        logger.addHandler(arquivo)
    return logger


def processar_lotes_csv(
    caminho_planilha: str | Path,
    arquivos: list[str] | None = None,
    base_dir: Path | None = None,
    limite_alcada: Decimal = Decimal("10000.00"),
    limite_marketing: Decimal = Decimal("5000.00"),
    logger: logging.Logger | None = None,
) -> list[dict]:
    log = logger or logging.getLogger("robo_lote")
    diretorio = _diretorio_lotes(base_dir)
    resultados: list[dict] = []

    for nome_arquivo in arquivos or ["lote_01.csv", "lote_02.csv", "lote_03.csv"]:
        caminho_csv = diretorio / nome_arquivo
        if not caminho_csv.exists():
            raise FileNotFoundError(f"Arquivo de lote não encontrado: {caminho_csv}")
        log.info("Processando %s", nome_arquivo)

        with caminho_csv.open("r", encoding="utf-8-sig", newline="") as arquivo:
            for indice, linha in enumerate(csv.DictReader(arquivo, delimiter=";"), start=2):
                id_pgto = (linha.get("id_pagamento") or "").strip()
                cnpj_bruto = (linha.get("cnpj_fornecedor") or "").strip()
                valor_bruto = (linha.get("valor") or "").strip()
                data_bruta = (linha.get("vencimento") or "").strip()

                try:
                    valor_norm = normalizar_valor(valor_bruto)
                except ValueError as exc:
                    log.error("Break em %s linha %d (id=%s): %s", nome_arquivo, indice, id_pgto, exc)
                    break

                if valor_norm <= Decimal("0"):
                    log.error("Break em %s linha %d (id=%s): valor <= 0 (%s)", nome_arquivo, indice, id_pgto, valor_norm)
                    break

                try:
                    data_norm = normalizar_data(data_bruta)
                except ValueError as exc:
                    log.warning("Continue em %s linha %d (id=%s): %s", nome_arquivo, indice, id_pgto, exc)
                    continue

                categoria = consultar_categoria_fornecedor(caminho_planilha, cnpj_bruto)
                status = decidir_status_pagamento(
                    valor=valor_norm,
                    cnpj=cnpj_bruto,
                    categoria=categoria,
                    limite_alcada=limite_alcada,
                    limite_marketing=limite_marketing,
                )
                resultados.append(
                    {
                        "arquivo_lote": nome_arquivo,
                        "id_pagamento": id_pgto,
                        "cnpj_fornecedor": cnpj_bruto,
                        "categoria": categoria or "",
                        "valor": str(valor_norm),
                        "vencimento": data_norm,
                        "status": status,
                    }
                )
    return resultados


def salvar_resultado_lote(
    resultados: list[dict],
    caminho_saida: str | Path = Path("saida/lote_resultado.csv"),
) -> Path:
    destino = Path(caminho_saida)
    destino.parent.mkdir(parents=True, exist_ok=True)
    with destino.open("w", encoding="utf-8-sig", newline="") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=COLUNAS_RESULTADO, delimiter=";")
        escritor.writeheader()
        for item in resultados:
            escritor.writerow({col: item.get(col, "") for col in COLUNAS_RESULTADO})
    return destino


def executar_processamento_lotes(
    caminho_planilha: str | Path,
    arquivos: list[str] | None = None,
    base_dir: Path | None = None,
    caminho_saida: str | Path | None = None,
    caminho_log: str | Path | None = None,
    limite_alcada: Decimal = Decimal("10000.00"),
    limite_marketing: Decimal = Decimal("5000.00"),
) -> Path:
    raiz = base_dir if base_dir is not None else Path(__file__).resolve().parent.parent.parent
    pasta_saida = raiz / "saida"
    pasta_saida.mkdir(parents=True, exist_ok=True)
    destino_csv = Path(caminho_saida) if caminho_saida is not None else pasta_saida / "lote_resultado.csv"
    destino_log = Path(caminho_log) if caminho_log is not None else pasta_saida / "processamento.log"
    logger = configurar_logger(destino_log)
    resultados = processar_lotes_csv(
        caminho_planilha=caminho_planilha,
        arquivos=arquivos,
        base_dir=raiz,
        limite_alcada=limite_alcada,
        limite_marketing=limite_marketing,
        logger=logger,
    )
    return salvar_resultado_lote(resultados=resultados, caminho_saida=destino_csv)
