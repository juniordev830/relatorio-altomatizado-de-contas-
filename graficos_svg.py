"""Gráficos vetoriais autocontidos para o relatório HTML, sem bibliotecas gráficas."""

from base64 import b64encode
from html import escape
from math import isfinite

CORES = ("#235789", "#af4416", "#28784c", "#7e479c", "#98650e", "#246d74")


def _texto(x, y, valor):
    return f'<text x="{x}" y="{y}">{escape(str(valor))}</text>'


def _svg(largura, altura, partes):
    corpo = "".join(partes)
    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{largura}" height="{altura}" '
        f'viewBox="0 0 {largura} {altura}" font-family="sans-serif" font-size="14" '
        f'fill="#222">{corpo}</svg>'
    )
    return b64encode(svg.encode("utf-8")).decode("ascii")


def _indisponivel(motivo):
    return _svg(800, 48, [_texto(12, 30, motivo)])


def _rotulo(valor):
    original = str(valor)
    return original if len(original) <= 26 else original[:25] + "…"


def _eixo(valores, inicio, fim):
    # Normaliza antes de subtrair extremos de sinais opostos, para evitar overflow.
    escala = max(1e-300, max(map(abs, valores), default=0))
    minimo = min(0, min(valores, default=0)) / escala
    maximo = max(0, max(valores, default=0)) / escala
    amplitude = maximo - minimo
    return lambda valor: (
        inicio + (valor / escala - minimo) / amplitude * (fim - inicio)
        if amplitude else (inicio + fim) / 2
    )


def barras(pares):
    pares = list(pares)
    valores = [float(v) for _, v in pares]
    if not all(map(isfinite, valores)):
        return _indisponivel("Gráfico indisponível: totais fora do intervalo numérico.")
    altura = 34 + 27 * len(pares)
    pos = _eixo(valores, 220, 645)
    zero = pos(0)
    partes = [f'<line x1="{zero}" x2="{zero}" y1="8" y2="{altura-10}" stroke="#59636f"/>']
    for i, ((nome, _), valor) in enumerate(zip(pares, valores)):
        y = 12 + 27 * i
        x = pos(valor)
        partes.append(f'<g><title>{escape(str(nome))}: {valor:,.2f}</title>')
        partes.append(_texto(10, y + 14, _rotulo(nome)))
        partes.append(f'<rect x="{min(x, zero)}" y="{y}" width="{abs(x-zero)}" '
                      f'height="18" fill="{CORES[0 if valor >= 0 else 1]}"/>')
        partes.append(_texto(652, y + 14, f"{valor:,.2f}"))
        partes.append('</g>')
    return _svg(800, altura, partes)


def linha(pares):
    pares = list(pares)
    valores = [float(v) for _, v in pares]
    if not valores or not all(map(isfinite, valores)):
        return _indisponivel("Gráfico indisponível: totais fora do intervalo numérico.")
    pos = _eixo(valores, 225, 24)
    pontos = [(70 + 675 * i / max(1, len(pares) - 1), pos(v)) for i, v in enumerate(valores)]
    partes = []
    for nivel in sorted(set([0, min(valores), max(valores)])):
        y = pos(nivel)
        partes.extend([f'<line x1="67" x2="755" y1="{y}" y2="{y}" stroke="#9ca7b1"/>',
                       _texto(5, y + 4, f"{nivel:.3g}")])
    coords = " ".join(f"{x:.2f},{y:.2f}" for x, y in pontos)
    partes.append(f'<polyline points="{coords}" fill="none" stroke="{CORES[1]}" stroke-width="2"/>')
    rotulos = {round(i * (len(pares) - 1) / min(7, len(pares) - 1))
               for i in range(min(8, len(pares)))} if len(pares) > 1 else {0}
    for i, ((mes, _), v, (x, y)) in enumerate(zip(pares, valores, pontos)):
        partes.append(f'<circle cx="{x}" cy="{y}" r="3" fill="{CORES[1]}">'
                      f'<title>{mes:%Y-%m}: {v:,.2f}</title></circle>')
        if i in rotulos:
            partes.append(_texto(x - 26, 251, f"{mes:%Y-%m}"))
    return _svg(800, 270, partes)


def participacao(pares):
    pares = list(pares)
    valores = [float(v) for _, v in pares]
    if not all(map(isfinite, valores)):
        return _indisponivel("Gráfico indisponível: totais fora do intervalo numérico.")
    if not any(valores) or min(valores) < 0:
        return _indisponivel("Participação indisponível: totais negativos ou soma zero.")
    escala = max(valores)
    total = sum(v / escala for v in valores)
    partes = []
    inicio = 0.0
    for i, ((nome, _), valor) in enumerate(zip(pares, valores)):
        percentual = 100 * (valor / escala) / total
        cor = CORES[i % len(CORES)]
        if percentual:
            # Uma circunferência normalizada a 100 unidades permite fatias de 100%.
            partes.append(
                f'<circle cx="120" cy="120" r="78" pathLength="100" fill="none" '
                f'stroke="{cor}" stroke-width="46" stroke-dasharray="{percentual} {100-percentual}" '
                f'stroke-dashoffset="{-inicio}" transform="rotate(-90 120 120)">'
                f'<title>{escape(str(nome))}: {percentual:.1f}%</title></circle>'
            )
        y = 24 + 22 * i
        partes.append(f'<g><title>{escape(str(nome))}</title>'
                      f'<circle cx="250" cy="{y-5}" r="5" fill="{cor}"/>'
                      f'{_texto(264, y, _rotulo(nome))}{_texto(560, y, f"{percentual:.1f}%")}</g>')
        inicio += percentual
    return _svg(800, max(240, 34 + 22 * len(pares)), partes)
