import pytest

from robo.config.settings import converter_bool


def test_valores_verdadeiros():
    for valor in ("true", "1", "yes", " TRUE ", "Yes"):
        assert converter_bool(valor) is True


def test_valores_falsos():
    for valor in ("false", "0", "no", " FALSE ", "No"):
        assert converter_bool(valor) is False


def test_booleanos_diretos():
    assert converter_bool(True) is True
    assert converter_bool(False) is False


def test_valor_invalido_gera_value_error():
    with pytest.raises(ValueError):
        converter_bool("talvez")
