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
