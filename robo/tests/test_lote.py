from decimal import Decimal
from pathlib import Path
import sys
import pytest

RAIZ_ROBO = Path(__file__).resolve().parent.parent
if str(RAIZ_ROBO) not in sys.path:
    sys.path.insert(0, str(RAIZ_ROBO))

from modules.lote import normalizar_data, normalizar_valor, validar_cnpj


def test_normalizar_valor_validos():
    assert normalizar_valor("R$ 1.250,50") == Decimal("1250.50")
    assert normalizar_valor("399.90") == Decimal("399.90")
    assert normalizar_valor("450,9") == Decimal("450.9")


@pytest.mark.parametrize("entrada", ["", "abc", "NaN", None])
def test_normalizar_valor_invalidos(entrada):
    with pytest.raises(ValueError):
        normalizar_valor(entrada)


def test_validar_cnpj_validos():
    cnpj_valido = "11222333000181"
    cnpj_mascarado = "11.222.333/0001-81"
    assert validar_cnpj(cnpj_mascarado) is True
    assert validar_cnpj(cnpj_valido) is True


@pytest.mark.parametrize(
    "entrada",
    [
        "1122233300018",
        "11222333000182",
        "11111111111111",
        None,
    ],
)
def test_validar_cnpj_invalidos(entrada):
    assert validar_cnpj(entrada) is False


def test_normalizar_data_formatos_validos():
    assert normalizar_data("13/12/2026") == "13/12/2026"
    assert normalizar_data("2026-12-13") == "13/12/2026"


@pytest.mark.parametrize(
    "entrada",
    [
        "31/02/2026",
        "",
        "   ",
        "13-12-2026",
        "2026/12/13",
        None,
    ],
)
def test_normalizar_data_invalidas(entrada):
    with pytest.raises(ValueError):
        normalizar_data(entrada)

def test_normalizar_data_formatos_validos():
    assert normalizar_data("05/12/2026") == "05/12/2026"
    assert normalizar_data("2026-12-06") == "06/12/2026"


@pytest.mark.parametrize(
    "entrada",
    [
        "31/02/2026",
        None,
        "",
        "2026/12/06",
    ],
)
def test_normalizar_data_invalidas(entrada):
    with pytest.raises(ValueError):
        normalizar_data(entrada)

from openpyxl import Workbook
import pytest

from modules.lote import consultar_categoria_fornecedor


def _criar_planilha_customizada(tmp_path, nome_aba="fornecedores", cabecalho=None, linhas=None):
    caminho = tmp_path / "fornecedores_teste.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = nome_aba
    ws.append(cabecalho or ["documento", "razao_social", "categoria", "email", "moeda"])
    for linha in linhas or []:
        ws.append(linha)
    wb.save(caminho)
    return caminho


def test_consultar_categoria_cnpj_tamanho_invalido(tmp_path):
    planilha = _criar_planilha_customizada(
        tmp_path,
        linhas=[["11.222.333/0001-81", "Empresa Teste", "TI", "ti@teste.com", "BRL"]],
    )
    assert consultar_categoria_fornecedor(planilha, "123456") is None


def test_consultar_categoria_aba_inexistente(tmp_path):
    planilha = _criar_planilha_customizada(tmp_path, nome_aba="outra_aba")
    with pytest.raises(ValueError):
        consultar_categoria_fornecedor(planilha, "11222333000181")


def test_consultar_categoria_coluna_obrigatoria_ausente(tmp_path):
    planilha = _criar_planilha_customizada(
        tmp_path,
        cabecalho=["documento", "razao_social"],
        linhas=[["11.222.333/0001-81", "Empresa Teste"]],
    )
    with pytest.raises(ValueError):
        consultar_categoria_fornecedor(planilha, "11222333000181")

from decimal import Decimal
import pytest

from modules.lote import decidir_status_pagamento


@pytest.mark.parametrize(
    ("valor", "cnpj", "categoria", "status_esperado"),
    [
        (None, "11.222.333/0001-81", "Tecnologia", "ERRO_CRITICO"),
        (Decimal("0.00"), "11.222.333/0001-81", "Tecnologia", "ERRO_CRITICO"),
        (Decimal("-150.00"), "11.222.333/0001-81", "Tecnologia", "ERRO_CRITICO"),
        (Decimal("12500.00"), "11.222.333/0001-81", "Tecnologia", "AUDITORIA"),
        (Decimal("6000.00"), "11.222.333/0001-81", "Marketing", "AUDITORIA"),
        (Decimal("5000.00"), "11.222.333/0001-81", "Marketing", "APROVADO"),
        (Decimal("800.00"), "11.222.333/0001-81", None, "APROVADO"),
        (Decimal("800.00"), "11.222.333/0001-81", "", "APROVADO"),
    ],
)
def test_decidir_status_pagamento_cenarios_regras(valor, cnpj, categoria, status_esperado):
    assert decidir_status_pagamento(valor=valor, cnpj=cnpj, categoria=categoria) == status_esperado

import csv
from pathlib import Path

from openpyxl import Workbook

from modules.lote import (
    COLUNAS_RESULTADO,
    executar_processamento_lotes,
    processar_lotes_csv,
)

CNPJ_VALIDO = "11.222.333/0001-81"
CNPJ_INVALIDO = "11.222.333/0001-82"


def _criar_planilha_fornecedores(caminho: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "fornecedores"
    ws.append(["documento", "categoria"])
    ws.append([CNPJ_VALIDO, "Marketing"])
    wb.save(caminho)
    return caminho


def _criar_csv_lote(caminho: Path, linhas: list[list[str]]) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    with caminho.open("w", encoding="utf-8-sig", newline="") as arquivo:
        escritor = csv.writer(arquivo, delimiter=";")
        escritor.writerow(["id_pagamento", "cnpj_fornecedor", "valor", "vencimento"])
        escritor.writerows(linhas)


def test_processar_lotes_break_e_continue(tmp_path):
    planilha = _criar_planilha_fornecedores(tmp_path / "fornecedores.xlsx")

    _criar_csv_lote(
        tmp_path / "dados" / "lotes" / "lote_01.csv",
        [
            ["PG-01", CNPJ_VALIDO, "6.000,00", "2026-12-10"],
            ["PG-02", CNPJ_VALIDO, "1.200,00", "31/02/2026"],
            ["PG-03", CNPJ_VALIDO, "0,00", "15/12/2026"],
            ["PG-04", CNPJ_VALIDO, "500,00", "20/12/2026"],
        ],
    )
    _criar_csv_lote(
        tmp_path / "dados" / "lotes" / "lote_02.csv",
        [
            ["PG-05", CNPJ_INVALIDO, "800,00", "25/12/2026"],
        ],
    )

    resultados = processar_lotes_csv(
        caminho_planilha=planilha,
        arquivos=["lote_01.csv", "lote_02.csv"],
        base_dir=tmp_path,
    )

    ids = [item["id_pagamento"] for item in resultados]
    assert ids == ["PG-01", "PG-05"]
    assert resultados[0]["status"] == "AUDITORIA"
    assert resultados[0]["vencimento"] == "10/12/2026"
    assert resultados[1]["status"] == "REJEITADO_CADASTRO"


def test_executar_processamento_lotes_gera_csv_e_log(tmp_path):
    planilha = _criar_planilha_fornecedores(tmp_path / "fornecedores.xlsx")
    _criar_csv_lote(
        tmp_path / "dados" / "lotes" / "lote_01.csv",
        [
            ["PG-10", CNPJ_VALIDO, "3.000,00", "10/12/2026"],
            ["PG-11", CNPJ_VALIDO, "1.000,00", "data-invalida"],
            ["PG-12", CNPJ_VALIDO, "-50,00", "12/12/2026"],
        ],
    )

    saida_csv = tmp_path / "saida" / "lote_resultado.csv"
    saida_log = tmp_path / "saida" / "processamento.log"

    caminho_gerado = executar_processamento_lotes(
        caminho_planilha=planilha,
        arquivos=["lote_01.csv"],
        base_dir=tmp_path,
        caminho_saida=saida_csv,
        caminho_log=saida_log,
    )

    assert caminho_gerado == saida_csv
    assert saida_csv.exists()
    assert saida_log.exists()

    with saida_csv.open("r", encoding="utf-8-sig", newline="") as arquivo:
        leitor = csv.reader(arquivo, delimiter=";")
        cabecalho = next(leitor)
        linhas = list(leitor)

    assert cabecalho == COLUNAS_RESULTADO
    assert len(linhas) == 1
    assert linhas[0][1] == "PG-10"
    assert linhas[0][-1] == "APROVADO"

    conteudo_log = saida_log.read_text(encoding="utf-8")
    assert "Continue" in conteudo_log
    assert "Break" in conteudo_log
