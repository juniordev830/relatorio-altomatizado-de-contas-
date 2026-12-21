from pathlib import Path
import subprocess
import sys

from openpyxl import Workbook


def test_cli_and_html_report_rows_excluded_from_totals_and_months(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    for row in [
        ["Produto", "Total", "Data"],
        ["Livro", 20, "13/12/2026"],
        [None, None, None],
        ["Valor válido sem data", 15, "data desconhecida"],
        ["Rótulo descartado", "valor inválido", "10/12/2026"],
        [None, 90, "05/12/2026"],
    ]:
        sheet.append(row)
    source = tmp_path / "ficticio.xlsx"
    workbook.save(source)

    script = Path(__file__).resolve().parents[1] / "gerar_relatorio.py"
    report = tmp_path / "relatorio.html"
    command = [sys.executable, str(script), str(source), "--saida", str(report)]
    validation = subprocess.run(
        [*command, "--validar"], check=True, capture_output=True, encoding="utf-8",
    )
    assert not report.exists()
    notes = [
        "Linhas descartadas dos totais: 2.",
        "Registros incluídos nos totais, mas sem mês no gráfico: 1.",
    ]
    for note in notes:
        assert note in validation.stdout

    subprocess.run(command, check=True, capture_output=True, encoding="utf-8")
    html = report.read_text(encoding="utf-8")
    for note in notes:
        assert note in html
    assert '<div class="valor">35.00</div>' in html
    assert "Rótulo descartado" not in html


def test_missing_date_column_is_explained_without_changing_totals(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    for row in [
        ["Produto", "Total"],
        ["Categoria fictícia A", 20],
        ["Categoria fictícia B", 15],
        ["Registro fictício descartado", "sem valor"],
    ]:
        sheet.append(row)
    source = tmp_path / "sem-datas-ficticio.xlsx"
    workbook.save(source)
    original = source.read_bytes()

    script = Path(__file__).resolve().parents[1] / "gerar_relatorio.py"
    report = tmp_path / "relatorio.html"
    command = [sys.executable, str(script), str(source), "--saida", str(report)]
    note = "Coluna de data ausente (Data): 2 registros nos totais, mas sem gráfico mensal."
    validation = subprocess.run(
        [*command, "--validar"], check=True, capture_output=True,
        encoding="utf-8", timeout=30,
    )
    assert not report.exists()
    assert note in validation.stdout
    assert "Linhas descartadas dos totais: 1." in validation.stdout

    subprocess.run(command, check=True, capture_output=True, encoding="utf-8", timeout=30)
    html = report.read_text(encoding="utf-8")
    assert note in html
    assert "Linhas descartadas dos totais: 1." in html
    assert '<div class="valor">35.00</div>' in html
    assert "<h2>Evolução no tempo</h2>" not in html
    assert source.read_bytes() == original


def test_disabled_dates_do_not_warn_about_missing_column(monkeypatch):
    import pandas as pd

    monkeypatch.syspath_prepend(str(Path(__file__).resolve().parents[1]))
    import gerar_relatorio

    monkeypatch.setattr(gerar_relatorio, "COLUNA_DATA", None)
    frame = pd.DataFrame({"Produto": ["Categoria fictícia"], "Total": [10]})
    assert gerar_relatorio.avisos_importacao(frame) == []


def test_cli_treats_blank_category_like_an_empty_cell_and_recovers_after_edit(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    for row in [
        ["Produto", "Total", "Data"],
        ["Categoria fictícia A", 20, "13/12/2026"],
        [" \t\u00a0", 90, "05/12/2026"],
        [None, 40, "05/12/2026"],
    ]:
        sheet.append(row)

    source = tmp_path / "categorias-ficticias.xlsx"
    report = tmp_path / "relatorio.html"
    script = Path(__file__).resolve().parents[1] / "gerar_relatorio.py"
    command = [sys.executable, str(script), str(source), "--saida", str(report)]

    for replacement, records, discarded, total in [
        (" \t\u00a0", 1, 2, "20.00"),
        ("Categoria fictícia B", 2, 1, "110.00"),
    ]:
        sheet["A3"] = replacement
        workbook.save(source)
        original = source.read_bytes()
        options = dict(check=True, capture_output=True, encoding="utf-8", timeout=30)
        validation = subprocess.run([*command, "--validar"], **options)
        note = f"Linhas descartadas dos totais: {discarded}."
        assert note in validation.stdout
        assert f"Planilha válida: {records} registros e {records} categorias." in validation.stdout
        subprocess.run(command, **options)
        html = report.read_text(encoding="utf-8")
        assert note in html
        assert f'<div class="valor">{total}</div>' in html
        assert ("Categoria fictícia B" in html) == (records == 2)
        assert source.read_bytes() == original


def test_excel_booleans_are_not_amounts(tmp_path):
    import json

    workbook = Workbook()
    sheet = workbook.active
    for row in [["Produto", "Total"], ["Booleano A", True], ["Booleano B", False],
                ["Valor válido", 20], ["Zero válido", 0], ["Texto numérico", "2.50"]]:
        sheet.append(row)
    source = tmp_path / "valores-ficticios.xlsx"
    workbook.save(source)
    original = source.read_bytes()
    script = Path(__file__).resolve().parents[1] / "gerar_relatorio.py"
    report = tmp_path / "relatorio.html"
    command = [sys.executable, str(script), str(source), "--saida", str(report)]
    validation = subprocess.run([*command, "--validar-json"], check=True,
                                capture_output=True, encoding="utf-8", timeout=30)
    summary = json.loads(validation.stdout)
    assert summary["registros_validos"] == 3
    assert summary["linhas_descartadas"] == 2
    subprocess.run(command, check=True, capture_output=True, encoding="utf-8", timeout=30)
    html = report.read_text(encoding="utf-8")
    assert '<div class="valor">22.50</div>' in html
    assert "Booleano A" not in html and "Booleano B" not in html
    assert source.read_bytes() == original
