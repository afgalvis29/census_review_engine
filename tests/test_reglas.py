"""Unit tests for the land-use classification rules (sample values only)."""
from modulos import reglas


def test_residential_gets_commercial_code_when_nonresidential_units_remain():
    codigo, _, nota = reglas.codigo_para_cargue("012", "Residencial Estrato 2", "2", "Mixto")
    assert codigo == "0201" and "comercial" in nota


def test_existing_nonresidential_code_is_respected():
    assert reglas.codigo_para_cargue("0501", "Gran productor", "", "Mixto")[0] == "0501"


def test_residential_code_follows_stratum():
    assert reglas.codigo_para_cargue("0201", "Pequ. Prod. Comercial", "3", "Residencial")[0] == "013"


def test_missing_stratum_is_left_for_manual_review():
    codigo, _, nota = reglas.codigo_para_cargue("0201", "", "", "Residencial")
    assert codigo == "" and "a mano" in nota


def test_multi_unit_buildings_never_go_to_bulk_load():
    assert reglas.codigo_para_cargue("072", "Multiusuario", "2", "Mixto")[0] == ""


def test_class_from_units():
    assert reglas.clase(3) == "Mixto" and reglas.clase(0) == "Residencial"
