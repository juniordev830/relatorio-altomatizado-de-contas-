import sys
from pathlib import Path
import subprocess

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from gerar_relatorio import montar_html


def test_report_escapes_untrusted_category_values():
    malicious = '<script>alert("xss")</script>'
    frame = pd.DataFrame({"Produto": [malicious], "Total": [10.0]})

    html = montar_html(frame, {})

    assert "<script>alert" not in html
    assert "&lt;script&gt;" in html
    assert "&lt;/script&gt;" in html



def test_load_data_discards_non_finite_amounts(tmp_path):
    import gerar_relatorio

    frame = pd.DataFrame({
        "Produto": ["válido", "infinito", "negativo infinito", "ausente"],
        "Total": [12.5, float("inf"), float("-inf"), None],
    })
    source = tmp_path / "valores.xlsx"
    frame.to_excel(source, index=False)

    result = gerar_relatorio.carregar_dados(source, 0)

    assert result["Produto"].tolist() == ["válido"]
    assert result["Total"].tolist() == [12.5]


def test_load_data_rejects_only_non_finite_amounts(tmp_path):
    import pytest
    import gerar_relatorio

    frame = pd.DataFrame({"Produto": ["infinito"], "Total": [float("inf")]})
    source = tmp_path / "valores.xlsx"
    frame.to_excel(source, index=False)

    with pytest.raises(ValueError, match="não possui registros válidos"):
        gerar_relatorio.carregar_dados(source, 0)


def test_parse_sheet_selector():
    import gerar_relatorio

    assert gerar_relatorio.parse_aba("2") == 2
    assert gerar_relatorio.parse_aba("Vendas") == "Vendas"

def test_validate_flag_skips_chart_generation_and_file_write(monkeypatch, tmp_path, capsys):
    import gerar_relatorio

    input_file = tmp_path / "dados.xlsx"
    input_file.write_bytes(b"teste")
    output_file = tmp_path / "relatorio.html"
    frame = pd.DataFrame({"Produto": ["A", "B", "A"], "Total": [10, 20, 30]})

    monkeypatch.setattr(gerar_relatorio, "carregar_dados", lambda *_: frame)
    monkeypatch.setattr(gerar_relatorio, "grafico_por_categoria",
                        lambda *_: (_ for _ in ()).throw(AssertionError("Não deveria gerar gráfico")))
    monkeypatch.setattr(sys, "argv", ["gerar_relatorio.py", str(input_file),
                                     "--validar", "--saida", str(output_file)])

    gerar_relatorio.main()

    assert not output_file.exists()
    assert "3 registros e 2 categorias" in capsys.readouterr().out


def test_cli_preserves_excel_file_when_output_points_to_input(tmp_path):
    source = tmp_path / "dados.xlsx"
    pd.DataFrame({"Produto": ["A"], "Total": [10]}).to_excel(source, index=False)
    original = source.read_bytes()
    alias = tmp_path / "relatorio.html"
    alias.hardlink_to(source)
    script = Path(__file__).resolve().parents[1] / "gerar_relatorio.py"

    result = subprocess.run(
        [sys.executable, str(script), str(source), "--saida", str(alias)],
        capture_output=True, text=True, encoding="utf-8",
    )
    assert result.returncode == 2
    assert "diferente da planilha" in result.stderr
    assert source.read_bytes() == original

    result = subprocess.run(
        [sys.executable, str(script), str(source), "--saida", str(source), "--validar"],
        capture_output=True, text=True, encoding="utf-8",
    )
    assert result.returncode == 0
    assert source.read_bytes() == original


def test_atomic_report_replaces_previous_content(tmp_path):
    from gerar_relatorio import salvar_relatorio

    output = tmp_path / "report.html"
    output.write_text("anterior", encoding="utf-8")
    salvar_relatorio(output, "relatório novo")
    assert output.read_text(encoding="utf-8") == "relatório novo"
    assert list(tmp_path.iterdir()) == [output]


def test_atomic_report_preserves_previous_content_on_sync_failure(tmp_path, monkeypatch):
    import pytest
    import gerar_relatorio

    output = tmp_path / "report.html"
    output.write_text("anterior", encoding="utf-8")

    def fail(_fd):
        raise OSError("falha simulada")

    monkeypatch.setattr(gerar_relatorio.os, "fsync", fail)
    with pytest.raises(OSError, match="falha simulada"):
        gerar_relatorio.salvar_relatorio(output, "novo")
    assert output.read_text(encoding="utf-8") == "anterior"
    assert list(tmp_path.iterdir()) == [output]


def test_cli_report_identifies_the_selected_workbook_without_its_directory(tmp_path):
    directory = tmp_path / "pasta-privada-do-exemplo"
    directory.mkdir()
    source = directory / "contas & receitas.xlsx"
    pd.DataFrame({"Produto": ["A", "B"], "Total": [12.5, 7.5]}).to_excel(source, index=False)
    output = tmp_path / "resultado.html"
    script = Path(__file__).resolve().parents[1] / "gerar_relatorio.py"

    result = subprocess.run(
        [sys.executable, str(script), str(source), "--saida", str(output)],
        capture_output=True, text=True, encoding="utf-8", timeout=30,
    )

    assert result.returncode == 0, result.stderr
    html = output.read_text(encoding="utf-8")
    assert "Gerado a partir de <b>contas &amp; receitas.xlsx</b>" in html
    assert "pasta-privada-do-exemplo" not in html
    assert "vendas_exemplo.xlsx" not in html


def test_spreadsheet_dates_keep_brazilian_iso_and_native_calendar_months(tmp_path):
    from datetime import datetime
    from gerar_relatorio import carregar_dados

    source = tmp_path / "meses.xlsx"
    pd.DataFrame({
        "Data": ["04/05/2026", "2026-04-05", datetime(2026, 5, 7),
                 "31/02/2026", 12345, "2026-06-01T00:15:00+03:00"],
        "Produto": ["A"] * 6,
        "Total": [10, 20, 30, 40, 50, 60],
    }).to_excel(source, index=False)

    result = carregar_dados(source, 0)
    assert result["Data"].dt.strftime("%Y-%m-%d").fillna("").tolist() == [
        "2026-05-04", "2026-04-05", "2026-05-07", "", "", "2026-06-01",
    ]
    by_month = result.groupby(pd.Grouper(key="Data", freq="MS"))["Total"].sum()
    assert by_month.tolist() == [20, 40, 60]
    assert result["Total"].sum() == 210


def test_report_labels_the_scrollable_summary_for_mobile_and_keyboard():
    frame = pd.DataFrame({"Produto": ["Uma categoria"], "Total": [12.5]})
    html = montar_html(frame, {})

    assert '<meta name="viewport" content="width=device-width, initial-scale=1">' in html
    assert '<h2 id="titulo-tabela">Tabela resumo por Produto</h2>' in html
    assert '<div class="table-scroll" role="region" aria-labelledby="titulo-tabela" tabindex="0">' in html
    assert '<table border="1" class="dataframe tabela">' in html


def test_report_rejects_linked_or_special_destination(tmp_path):
    import os
    import pytest
    from gerar_relatorio import salvar_relatorio

    original = tmp_path / 'original.html'
    original.write_text('anterior')
    alias = tmp_path / 'alias.html'
    alias.hardlink_to(original)
    with pytest.raises(ValueError, match='regular'):
        salvar_relatorio(alias, 'novo')
    assert alias.samefile(original)
    if hasattr(os, 'symlink'):
        link = tmp_path / 'link.html'
        link.symlink_to(original)
        with pytest.raises(ValueError, match='regular'):
            salvar_relatorio(link, 'novo')
        assert link.is_symlink()
    if hasattr(os, 'mkfifo'):
        fifo = tmp_path / 'fifo.html'
        os.mkfifo(fifo)
        with pytest.raises(ValueError, match='regular'):
            salvar_relatorio(fifo, 'novo')
        assert fifo.is_fifo()
    assert original.read_text() == 'anterior'


def test_report_preserves_detected_concurrent_output(tmp_path, monkeypatch):
    import pytest
    import gerar_relatorio

    output = tmp_path / 'relatorio.html'
    output.write_text('anterior')
    sync = gerar_relatorio.os.fsync

    def edit(fd):
        sync(fd)
        output.write_text('mudanca concorrente')

    monkeypatch.setattr(gerar_relatorio.os, 'fsync', edit)
    with pytest.raises(ValueError, match='alterad'):
        gerar_relatorio.salvar_relatorio(output, 'novo')
    assert output.read_text() == 'mudanca concorrente'
    assert list(tmp_path.iterdir()) == [output]


def test_cli_rejects_output_link_and_preserves_source(tmp_path):
    source = tmp_path / 'dados.xlsx'
    pd.DataFrame({'Produto': ['Item fictício'], 'Total': [10]}).to_excel(source, index=False)
    original = source.read_bytes()
    previous = tmp_path / 'previous.html'
    previous.write_text('relatorio anterior')
    alias = tmp_path / 'report.html'
    alias.hardlink_to(previous)
    script = Path(__file__).resolve().parents[1] / 'gerar_relatorio.py'
    result = subprocess.run([sys.executable, str(script), str(source), '--saida', str(alias)],
                            capture_output=True, text=True, timeout=30)
    assert result.returncode == 2
    assert 'arquivo regular' in result.stderr
    assert 'Traceback' not in result.stderr
    assert alias.samefile(previous)
    assert previous.read_text() == 'relatorio anterior'
    assert source.read_bytes() == original


def test_report_does_not_overwrite_new_destination_after_last_check(tmp_path, monkeypatch):
    """A competing creation after the last observation must win."""
    import pytest
    import gerar_relatorio

    output = tmp_path / "relatorio.html"
    original = gerar_relatorio._estado_saida
    calls = 0

    def race(path):
        nonlocal calls
        state = original(path)
        calls += 1
        if calls == 2:
            output.write_text("outra gravação", encoding="utf-8")
        return state

    monkeypatch.setattr(gerar_relatorio, "_estado_saida", race)
    with pytest.raises(ValueError, match="alterad"):
        gerar_relatorio.salvar_relatorio(output, "novo")
    assert output.read_text(encoding="utf-8") == "outra gravação"
    assert list(tmp_path.iterdir()) == [output]


def test_report_publishes_new_destination_completely(tmp_path):
    from gerar_relatorio import salvar_relatorio

    output = tmp_path / "relatorio.html"
    salvar_relatorio(output, "novo completo")
    assert output.read_text(encoding="utf-8") == "novo completo"
    assert list(tmp_path.iterdir()) == [output]
