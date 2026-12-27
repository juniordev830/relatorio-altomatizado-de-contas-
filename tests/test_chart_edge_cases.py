import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import pandas as pd
import gerar_relatorio as report
def test_pie_handles_zero_and_negative_totals():
    for values in ([0, 0], [-5, 3], [-1, -2]):
        frame = pd.DataFrame({report.COLUNA_CATEGORIA: ["A", "B"], report.COLUNA_VALOR: values})
        assert report.grafico_pizza(frame)
def test_temporal_skips_invalid_dates():
    frame = pd.DataFrame({report.COLUNA_DATA: [pd.NaT], report.COLUNA_VALOR: [1]})
    assert report.grafico_temporal(frame) is None


def test_svg_charts_preserve_signed_values_and_labels():
    from base64 import b64decode
    from xml.etree import ElementTree as ET

    frame = pd.DataFrame({
        report.COLUNA_CATEGORIA: ["A & B < Sul", "Norte"],
        report.COLUNA_VALOR: [12.5, -4.0],
        report.COLUNA_DATA: pd.to_datetime(["2026-01-01", "2026-03-01"]),
    })
    bars = report.grafico_por_categoria(frame)
    line = report.grafico_temporal(frame)
    pie = report.grafico_pizza(frame)
    payloads = [ET.fromstring(b64decode(value)) for value in (bars, line, pie)]
    ns = {"s": "http://www.w3.org/2000/svg"}
    assert len(payloads[0].findall(".//s:rect", ns)) == 2
    assert "A & B < Sul" in " ".join(payloads[0].itertext())
    assert "-4.00" in " ".join(payloads[0].itertext())
    assert "2026-02" in " ".join(payloads[1].itertext())
    assert "Participação indisponível" in " ".join(payloads[2].itertext())
    html = report.montar_html(frame, {"Barras": bars, "Linha": line, "Pizza": pie})
    assert html.count("data:image/svg+xml;base64,") == 3


def test_svg_pie_lists_percentages_with_single_and_multiple_categories():
    from base64 import b64decode

    for values, percentages in [([1, 0], ["100.0%", "0.0%"]), ([1, 3], ["25.0%", "75.0%"])]:
        frame = pd.DataFrame({report.COLUNA_CATEGORIA: ["A", "B"], report.COLUNA_VALOR: values})
        decoded = b64decode(report.grafico_pizza(frame)).decode()
        for part in percentages:
            assert part in decoded


def test_monthly_table_provides_chart_equivalent_without_images():
    frame = pd.DataFrame({
        report.COLUNA_CATEGORIA: ["A", "B", "C", "D", "E"],
        report.COLUNA_VALOR: [1e16, 3.25, -1e16, -4.5, 9],
        report.COLUNA_DATA: pd.to_datetime(["2026-01-01", "2026-01-02", "2026-01-03",
                                          "2026-03-01", None]),
    })
    html = report.montar_html(frame, {"Evolução no tempo": report.grafico_temporal(frame)})
    assert '<caption>Totais mensais (dados do gráfico)</caption>' in html
    assert '<th scope="col">Mês</th>' in html
    for month, amount in [("2026-01", "3.25"), ("2026-02", "0.00"), ("2026-03", "-4.50")]:
        assert f'<tr><th scope="row">{month}</th><td>{amount}</td></tr>' in html
    assert 'aria-labelledby="titulo-mensal" tabindex="0"' in html


def test_monthly_table_not_rendered_without_valid_dates():
    frame = pd.DataFrame({report.COLUNA_CATEGORIA: ["A"], report.COLUNA_VALOR: [10],
                          report.COLUNA_DATA: [pd.NaT]})
    assert 'id="titulo-mensal"' not in report.montar_html(frame, {})
    assert 'id="titulo-mensal"' not in report.montar_html(frame.drop(columns=report.COLUNA_DATA), {})
