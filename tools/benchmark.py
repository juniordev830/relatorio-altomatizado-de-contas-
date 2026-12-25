"""Synthetic HTML generation benchmark, excludes subprocess initialization and disk."""
from pathlib import Path
from statistics import median
from time import perf_counter
import sys
import pandas as pd
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import gerar_relatorio as report

for size in (10, 1000, 10000):
    frame = pd.DataFrame({"Produto": [f"Categoria {i % 10}" for i in range(size)],
                          "Total": [12.5] * size,
                          "Data": pd.to_datetime(["2026-12-25"] * size)})
    times = []
    for _ in range(4):
        start = perf_counter()
        images = {"Barras": report.grafico_por_categoria(frame),
                  "Linha": report.grafico_temporal(frame),
                  "Participação": report.grafico_pizza(frame)}
        html = report.montar_html(frame, images)
        times.append((perf_counter() - start) * 1000)
        assert html.count("data:image/svg+xml;base64,") == 3
    print(size, f"{median(times[1:]):.3f} ms")
