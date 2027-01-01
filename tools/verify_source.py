"""Compare two source bundles and exercise an independent extraction."""
import hashlib
import json
from pathlib import Path
import subprocess
import sys
import tempfile
from zipfile import ZipFile

from package_source import FILES, build

with tempfile.TemporaryDirectory() as directory:
    root = Path(directory)
    first, second = root / "a.zip", root / "b.zip"
    build(first)
    build(second)
    data = first.read_bytes()
    if data != second.read_bytes():
        raise RuntimeError("source packages differ")
    source = root / "source"
    with ZipFile(first) as archive:
        if archive.testzip() or archive.namelist() != sorted(FILES):
            raise RuntimeError("invalid source package")
        archive.extractall(source)
    subprocess.run([sys.executable, "-m", "pytest", "-q"], cwd=source, check=True)
    fixture = source / "vendas_exemplo.xlsx"
    original = fixture.read_bytes()
    out = source / "verify.html"
    args = [sys.executable, "gerar_relatorio.py", fixture.name, "--saida", out.name]
    summary = json.loads(subprocess.check_output(args + ["--validar-json"], cwd=source))
    if summary["registros_validos"] != 180 or summary["categorias"] != 6 or out.exists():
        raise RuntimeError("unexpected validation result")
    aggregate = json.loads(subprocess.check_output(args + ["--resumo-json"], cwd=source))
    if (aggregate["registros_positivos"] + aggregate["registros_negativos"] + aggregate["registros_zero"]
            != summary["registros_validos"] or out.exists()):
        raise RuntimeError("unexpected aggregate result")
    monthly = json.loads(subprocess.check_output(args + ["--resumo-mensal-json"], cwd=source))
    if (sum(item["registros"] for item in monthly["meses"]) + monthly["sem_mes"]["registros"]
            != summary["registros_validos"] or out.exists()):
        raise RuntimeError("unexpected monthly result")
    movimento = json.loads(subprocess.check_output(args + ["--movimento-mensal-json"], cwd=source))
    grupos = [*movimento["meses"], movimento["sem_mes"]]
    if (sum(item["registros"] for item in grupos) != summary["registros_validos"]
            or any(item["registros_positivos"] + item["registros_negativos"] + item["registros_zero"]
                   != item["registros"] for item in grupos) or out.exists()):
        raise RuntimeError("unexpected signed monthly result")
    subprocess.run(args, cwd=source, check=True)
    html = out.read_text(encoding="utf-8")
    if html.count("data:image/svg+xml;base64,") != 3 or fixture.read_bytes() != original:
        raise RuntimeError("unexpected report or modified input")
    print(f"Source ZIP: {len(data)} bytes SHA-256 {hashlib.sha256(data).hexdigest()}")
