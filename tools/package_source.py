"""Build a private deterministic source bundle with the existing demo workbook."""
import argparse
from pathlib import Path
from zipfile import ZIP_STORED, ZipFile, ZipInfo

ROOT = Path(__file__).resolve().parents[1]
FILES = (
    "README.md", "CHANGELOG.md", "VERSION", "requirements.txt",
    "gerar_relatorio.py", "graficos_svg.py", "vendas_exemplo.xlsx",
    "docs/ENGENHARIA_REVERSA.md", "docs/GUIA_DE_VALIDACAO.md",
    "docs/specs/001-aviso-de-importacao.md",
    "docs/specs/002-avisar-coluna-de-data-ausente.md",
    "docs/specs/003-categoria-em-branco.md",
    "tests/test_chart_edge_cases.py", "tests/test_gerar_relatorio.py",
    "tests/test_import_coverage.py", "tests/test_validacao_json.py",
    "tests/test_numeric_integrity.py", "tools/package_source.py",
    "tools/verify_source.py", "tools/benchmark.py",
)


def build(output: Path) -> None:
    assets = []
    for name in sorted(FILES):
        path = ROOT / name
        if not path.is_file() or path.resolve() != path:
            raise ValueError(f"expected regular source file: {name}")
        assets.append((name, path.read_bytes()))
    output.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output, "x", compression=ZIP_STORED) as archive:
        for name, data in assets:
            info = ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.create_system = 3
            info.external_attr = 0o100644 << 16
            archive.writestr(info, data)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path,
                        default=ROOT / "dist/relatorio-contas-0.1.1-source.zip")
    build(parser.parse_args().output)
