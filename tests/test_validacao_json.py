import json
from pathlib import Path
import subprocess
import sys

import pytest
from openpyxl import Workbook

SCRIPT = Path(__file__).resolve().parents[1] / "gerar_relatorio.py"


@pytest.mark.parametrize("tem_coluna_data", [True, False])
def test_validacao_json_acusa_cobertura_sem_expor_dados(tmp_path, tem_coluna_data):
    workbook = Workbook()
    sheet = workbook.create_sheet("Aba fictícia")
    sheet.append(["Produto", "Total", "Data"] if tem_coluna_data else ["Produto", "Total"])
    sheet.append(["Item fictício A", 10, "2026-12-13"] if tem_coluna_data else ["Item fictício A", 10])
    sheet.append(["Item fictício A", 7])
    sheet.append(["Item fictício B", 14])
    sheet.append(["Item fictício C", "desconhecido"])
    source = tmp_path / "entrada.xlsx"
    workbook.save(source)
    previous = source.read_bytes()
    report = tmp_path / "relatorio.html"
    report.write_bytes(b"relatorio anterior")

    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(source), "--aba", "Aba fictícia",
         "--saida", str(report), "--validar-json"],
        capture_output=True, encoding="utf-8", timeout=30,
    )
    assert result.returncode == 0, result.stderr
    assert result.stderr == ""
    assert json.loads(result.stdout) == {
        "registros_validos": 3,
        "categorias": 2,
        "linhas_descartadas": 1,
        "coluna_data_presente": tem_coluna_data,
        "registros_sem_mes": 2 if tem_coluna_data else 3,
    }
    assert report.read_bytes() == b"relatorio anterior"
    assert source.read_bytes() == previous


def test_validacao_json_rejeita_entrada_invalida_sem_saida_parcial(tmp_path):
    workbook = Workbook()
    workbook.active.append(["coluna que não corresponde"])
    source = tmp_path / "entrada.xlsx"
    workbook.save(source)
    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(source), "--validar-json"],
        capture_output=True, encoding="utf-8", timeout=30,
    )
    assert result.returncode == 2
    assert result.stdout == ""
    assert "Colunas obrigatórias ausentes" in result.stderr


@pytest.mark.parametrize("caso", ["arquivo", "aba"])
def test_validacao_json_nao_expoe_caminho_ou_nome_de_aba_em_erros(tmp_path, caso):
    source = tmp_path / "nome-confidencial-ficticio.xlsx"
    workbook = Workbook()
    workbook.active.append(["Produto", "Total"])
    workbook.active.append(["Item fictício", 10])
    workbook.save(source)
    original = source.read_bytes()
    report = tmp_path / "relatorio.html"
    report.write_bytes(b"relatorio anterior")

    filename, extra = (
        (tmp_path / "inexistente-confidencial-ficticio.xlsx", [])
        if caso == "arquivo" else (source, ["--aba", "aba-confidencial-ficticia"])
    )
    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(filename), "--saida", str(report),
         "--validar-json", *extra],
        capture_output=True, encoding="utf-8", timeout=30,
    )
    assert result.returncode == 2
    assert result.stdout == ""
    assert "confidencial" not in result.stderr
    assert str(tmp_path) not in result.stderr
    assert "Traceback" not in result.stderr
    assert report.read_bytes() == b"relatorio anterior"
    assert source.read_bytes() == original


def test_validacao_json_recusa_diretorio_sem_expor_caminho(tmp_path):
    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(tmp_path), "--validar-json"],
        capture_output=True, encoding="utf-8", timeout=30,
    )
    assert result.returncode == 2
    assert result.stdout == ""
    assert str(tmp_path) not in result.stderr
    assert "arquivo regular" in result.stderr


def test_validacao_json_recusa_fifo_sem_bloquear(tmp_path):
    import os

    if not hasattr(os, "mkfifo"):
        pytest.skip("FIFO indisponível neste sistema")
    source = tmp_path / "fifo-confidencial-ficticio.xlsx"
    os.mkfifo(source)
    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(source), "--validar-json"],
        capture_output=True, encoding="utf-8", timeout=10,
    )
    assert result.returncode == 2
    assert result.stdout == ""
    assert "arquivo regular" in result.stderr
    assert "confidencial" not in result.stderr
