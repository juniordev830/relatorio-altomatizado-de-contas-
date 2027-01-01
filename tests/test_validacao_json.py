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


def test_resumo_json_agrega_valores_sem_identificadores(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Produto", "Total", "Data"])
    sheet.append(["Privado A", 30.5, "2026-12-31"])
    sheet.append(["Privado B", -12, "2027-01-01"])
    sheet.append(["Privado B", 0, "data inválida"])
    sheet.append(["Privado C", "inválido"])
    source = tmp_path / "privado.xlsx"
    workbook.save(source)
    original = source.read_bytes()
    report = tmp_path / "relatorio.html"
    report.write_bytes(b"anterior")
    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(source), "--saida", str(report), "--resumo-json"],
        capture_output=True, encoding="utf-8", timeout=30,
    )
    assert result.returncode == 0, result.stderr
    assert result.stderr == ""
    assert "Privado" not in result.stdout and "privado" not in result.stdout
    data = json.loads(result.stdout)
    assert data == {
        "registros_validos": 3, "categorias": 2, "linhas_descartadas": 1,
        "coluna_data_presente": True, "registros_sem_mes": 1,
        "total": 18.5, "media": 18.5 / 3,
        "registros_positivos": 1, "registros_negativos": 1, "registros_zero": 1,
        "total_positivo": 30.5, "total_negativo": -12.0,
    }
    assert source.read_bytes() == original and report.read_bytes() == b"anterior"


def test_resumo_json_recusa_aba_sem_expor_dados(tmp_path):
    workbook = Workbook()
    workbook.active.append(["Produto", "Total"])
    workbook.active.append(["Item", 10])
    source = tmp_path / "confidencial.xlsx"
    workbook.save(source)
    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(source), "--aba", "confidencial",
         "--resumo-json"], capture_output=True, encoding="utf-8", timeout=30,
    )
    assert result.returncode == 2
    assert result.stdout == ""
    assert "confidencial" not in result.stderr
    assert str(tmp_path) not in result.stderr
    assert "Traceback" not in result.stderr


@pytest.mark.parametrize("tem_data", [True, False])
def test_resumo_mensal_json(tmp_path, tem_data):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Produto", "Total", "Data"] if tem_data else ["Produto", "Total"])
    for produto, valor, data in [
        ("Privado A", 30.5, "2026-12-31T23:50:00-03:00"),
        ("Privado B", -12, "2027-02-01"),
        ("Privado C", 0, "01/02/2027"),
        ("Privado D", 5, "data inválida"),
        ("Privado E", "inválido", "2027-03-01"),
    ]:
        sheet.append([produto, valor, data] if tem_data else [produto, valor])
    source = tmp_path / "privado.xlsx"
    workbook.save(source)
    original = source.read_bytes()
    report = tmp_path / "relatorio.html"
    report.write_bytes(b"anterior")
    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(source), "--saida", str(report), "--resumo-mensal-json"],
        capture_output=True, encoding="utf-8", timeout=30,
    )
    assert result.returncode == 0, result.stderr
    assert result.stderr == ""
    assert "rivado" not in result.stdout
    assert json.loads(result.stdout) == {
        "registros_validos": 4, "categorias": 4, "linhas_descartadas": 1,
        "coluna_data_presente": tem_data, "registros_sem_mes": 1 if tem_data else 4,
        "meses": [
            {"mes": "2026-12", "registros": 1, "total": 30.5},
            {"mes": "2027-02", "registros": 2, "total": -12.0},
        ] if tem_data else [],
        "sem_mes": {"registros": 1 if tem_data else 4, "total": 5.0 if tem_data else 23.5},
    }
    assert source.read_bytes() == original and report.read_bytes() == b"anterior"

    conflito = subprocess.run(
        [sys.executable, str(SCRIPT), str(source), "--resumo-mensal-json", "--resumo-json"],
        capture_output=True, encoding="utf-8", timeout=30,
    )
    assert conflito.returncode == 2 and conflito.stdout == ""


@pytest.mark.parametrize("tem_data", [True, False])
def test_movimento_mensal_json(tmp_path, tem_data):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Produto", "Total", "Data"] if tem_data else ["Produto", "Total"])
    for produto, valor, data in [
        ("Fictício A", 100, "2026-12-31T23:00:00-03:00"),
        ("Fictício B", -100, "2026-12-01"),
        ("Fictício C", 0, "2026-12-02"),
        ("Fictício D", 7.5, "2027-02-01"),
        ("Fictício E", -2, "inválida"),
        ("Fictício F", "inválido", "2027-03-01"),
    ]:
        sheet.append([produto, valor, data] if tem_data else [produto, valor])
    entrada = tmp_path / "ficticio.xlsx"
    workbook.save(entrada)
    original = entrada.read_bytes()
    saida = tmp_path / "anterior.html"
    saida.write_text("anterior")
    args = [sys.executable, str(SCRIPT), str(entrada), "--saida", str(saida)]
    result = subprocess.run(args + ["--movimento-mensal-json"], capture_output=True,
                            encoding="utf-8", timeout=30)
    assert result.returncode == 0, result.stderr
    assert not result.stderr and "Fictício" not in result.stdout
    data = json.loads(result.stdout)
    def grupo(n, p, neg, z, tp, tn, total):
        return {"registros": n, "registros_positivos": p, "registros_negativos": neg,
                "registros_zero": z, "total_positivo": tp, "total_negativo": tn,
                "total": total}
    assert data == {
        "registros_validos": 5, "categorias": 5, "linhas_descartadas": 1,
        "coluna_data_presente": tem_data, "registros_sem_mes": 1 if tem_data else 5,
        "meses": [
            {"mes": "2026-12", **grupo(3, 1, 1, 1, 100, -100, 0)},
            {"mes": "2027-02", **grupo(1, 1, 0, 0, 7.5, 0, 7.5)},
        ] if tem_data else [],
        "sem_mes": grupo(1, 0, 1, 0, 0, -2, -2) if tem_data else grupo(5, 2, 2, 1, 107.5, -102, 5.5),
    }
    assert entrada.read_bytes() == original and saida.read_text() == "anterior"
    conflito = subprocess.run(args + ["--movimento-mensal-json", "--resumo-mensal-json"],
                              capture_output=True, encoding="utf-8", timeout=30)
    assert conflito.returncode == 2 and not conflito.stdout


def test_movimento_mensal_conserva_residuo_e_grupo_vazio(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Produto", "Total", "Data"])
    for valor in (10**16, 1, -(10**16)):
        sheet.append(["Fictício", valor, "2027-01-01"])
    entrada = tmp_path / "entrada.xlsx"
    workbook.save(entrada)
    result = subprocess.run([sys.executable, str(SCRIPT), str(entrada),
                             "--movimento-mensal-json"], capture_output=True,
                            encoding="utf-8", timeout=30)
    assert result.returncode == 0, result.stderr
    data = json.loads(result.stdout)
    assert data["meses"][0]["total"] == 1
    assert data["meses"][0]["registros_positivos"] == 2
    assert all(value == 0 for value in data["sem_mes"].values())
