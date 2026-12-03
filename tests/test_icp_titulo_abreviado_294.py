"""TASK-294: o título da ICP usa o município abreviado (Planilha1, coluna C); a leitura do título o devolve completo e não o joga na placa."""
from services.icp_titulo import dados, ler_titulo


def test_sao_lourenco_abreviado():
    r = ler_titulo("OLBV -EXT MT  U PL 1234 SAO L DA MATA")
    assert r["municipio"] == "SAO LOURENCO DA MATA" and r["placa"] == "PL 1234"
    assert ler_titulo("OLBV -EXT MT  U  SÃO L DA MATA")["municipio"] == "SAO LOURENCO DA MATA"
    assert "placa" not in ler_titulo("OLBV -EXT MT  U  SÃO L DA MATA")


def test_outros_abreviados_e_nome_completo():
    assert ler_titulo("OLBV -EXT MT  U PL 9 JAB GUARARAPES")["municipio"] == "JABOATAO DOS GUARARAPES"
    assert ler_titulo("OLBV -EXT MT  U  SAO LOURENCO DA MATA")["municipio"] == "SAO LOURENCO DA MATA"
    assert ler_titulo("OLBV -EXT MT  U  TIMBAUBA")["municipio"] == "TIMBAUBA"          # a Planilha1 tem TIMBAUBA como abreviação de outro: ignorada


def test_toda_abreviacao_aponta_para_municipio_da_lista():
    d = dados()
    assert len(d["municipios_abreviados"]) >= 30
    assert set(d["municipios_abreviados"].values()) <= set(d["municipios"]) | {m.upper() for m in d["municipios"]}
