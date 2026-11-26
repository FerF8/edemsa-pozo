from pathlib import Path

import pytest

from pozo import cli
from pozo.factura import ParseError, parse_factura_texto

FIXTURES = Path(__file__).parent / "fixtures"


@pytest.fixture
def carpeta(tmp_path, monkeypatch):
    """PDFs falsos con nombres arbitrarios; cada uno «contiene» el texto de una fixture."""
    contenido = {
        "factura_1505416_2364794.pdf": "factura_11-2025.txt",
        "cualquier cosa.pdf": "factura_02-2025.txt",
        "1505416_1-2025.pdf": "factura_01-2025.txt",
        "LuzFinca26AGO26.pdf": None,  # no es una factura de EDEMSA
        "copia de enero.pdf": "factura_01-2025.txt",  # mes repetido
    }
    for nombre in contenido:
        (tmp_path / nombre).write_bytes(b"%PDF")

    def falso_parse(path):
        fixture = contenido[Path(path).name]
        if fixture is None:
            raise ParseError("No encontré el NIC en la factura")
        return parse_factura_texto((FIXTURES / fixture).read_text(encoding="utf-8"))

    monkeypatch.setattr(cli, "parse_factura", falso_parse)
    return tmp_path


def test_lote_usa_el_mes_de_la_factura_y_no_el_nombre(carpeta, capsys):
    salida = carpeta / "repartos"
    assert cli.main(["lote", "--carpeta", str(carpeta), "--salida", str(salida)]) == 0

    generados = sorted(p.name for p in salida.glob("*.xlsx"))
    assert generados == ["2025-01.xlsx", "2025-02.xlsx", "2025-11.xlsx"]

    errores = capsys.readouterr().err
    assert "Salteo LuzFinca26AGO26.pdf" in errores
    assert "mismo mes" in errores


def test_lote_sin_facturas_validas_falla(tmp_path, monkeypatch, capsys):
    (tmp_path / "otra.pdf").write_bytes(b"%PDF")

    def falla(path):
        raise ParseError("No encontré el NIC en la factura")

    monkeypatch.setattr(cli, "parse_factura", falla)
    assert cli.main(["lote", "--carpeta", str(tmp_path), "--salida", str(tmp_path / "r")]) == 1
    assert "Ningún PDF" in capsys.readouterr().err
