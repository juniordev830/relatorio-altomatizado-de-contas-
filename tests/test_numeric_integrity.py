"""Synthetic workbooks covering numeric aggregation boundaries."""
import sys
import subprocess
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import gerar_relatorio as report


def test_large_integer_sum_does_not_wrap(tmp_path):
    source = tmp_path / "dados.xlsx"
    pd.DataFrame({"Produto": ["A", "A"], "Total": [9e18, 9e18]}).to_excel(source,index=False)
    frame = report.carregar_dados(source, 0)
    assert frame["Total"].sum() == 18e18
    assert report._totais_por_categoria(frame).iloc[0] == 18e18
    assert "18,000,000,000,000,000,000.00" in report.montar_html(frame, {})


def test_overflow_rejected_without_touching_previous_report(tmp_path):
    source = tmp_path / "dados.xlsx"
    output = tmp_path / "anterior.html"
    pd.DataFrame({"Produto": ["A", "B"], "Total": [1e308, 1e308]}).to_excel(source,index=False)
    original = source.read_bytes()
    output.write_bytes(b"previous")
    for flags in ([], ["--validar"], ["--validar-json"]):
        result = subprocess.run([sys.executable, str(ROOT/"gerar_relatorio.py"), str(source),
                                 "--saida", str(output), *flags],capture_output=True,timeout=30)
        assert result.returncode == 2
        assert b"intervalo" in result.stderr
        assert source.read_bytes() == original
        assert output.read_bytes() == b"previous"
        if flags == ["--validar-json"]:
            assert result.stdout == b""


def test_single_extreme_finite_value_does_not_round_to_infinity(tmp_path):
    source = tmp_path / "dados.xlsx"
    pd.DataFrame({"Produto": ["A"], "Total": [1e308]}).to_excel(source, index=False)
    frame = report.carregar_dados(source, 0)
    html = report.montar_html(frame, {})
    assert ">inf<" not in html and ">NaN<" not in html
    assert f"{1e308:.2f}" in html
