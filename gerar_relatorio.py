"""
Automação: gera um relatório em HTML (com gráficos) a partir de uma planilha Excel.

COMO USAR
---------
1. Instale as dependências (uma vez só):
   python -m pip install -r requirements.txt  # em um ambiente virtual

2. Ajuste as configurações na seção "CONFIGURAÇÕES" abaixo:
   - ARQUIVO_ENTRADA: caminho do seu .xlsx
   - COLUNA_DATA, COLUNA_CATEGORIA, COLUNA_VALOR: nomes das colunas na sua planilha

3. Rode:
   python gerar_relatorio.py

O script gera "relatorio.html" na mesma pasta, com resumo estatístico e gráficos.
"""

import math
import json
import pandas as pd
import argparse
import os
import stat
from html import escape
from graficos_svg import barras, linha, participacao
from pathlib import Path
from re import fullmatch
from datetime import date, datetime
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError
from openpyxl.utils.exceptions import InvalidFileException
from tempfile import NamedTemporaryFile

# ============================================================
# CONFIGURAÇÕES — ajuste aqui para a sua planilha
# ============================================================
ARQUIVO_ENTRADA = "vendas_exemplo.xlsx"   # caminho do seu arquivo .xlsx
ABA = 0                                   # nome ou índice da aba (0 = primeira)

COLUNA_DATA = "Data"                      # coluna com datas (ou None se não tiver)
COLUNA_CATEGORIA = "Produto"              # coluna categórica principal (ex: produto, região)
COLUNA_VALOR = "Total"                    # coluna numérica a somar/analisar

ARQUIVO_SAIDA = "relatorio.html"
# ============================================================


def _data_calendario(valor):
    """Valida texto brasileiro/ISO ou uma data nativa, sem inferir época numérica."""
    try:
        if isinstance(valor, str):
            texto = valor.strip()
            if fullmatch(r"[0-9]{1,2}/[0-9]{1,2}/[0-9]{4}", texto):
                valor = datetime.strptime(texto, "%d/%m/%Y")
            elif fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}(?:[T ].+)?", texto):
                iso = texto[:-1] + "+00:00" if texto.endswith("Z") else texto
                valor = datetime.fromisoformat(iso)
            else:
                return pd.NaT
        if not isinstance(valor, date) or pd.isna(valor):
            return pd.NaT
        # Agrupamento mensal usa a data escrita na planilha, não a data em UTC.
        return datetime(valor.year, valor.month, valor.day)
    except (ValueError, OverflowError):
        return pd.NaT


class ErroValidacao(ValueError):
    """Diagnóstico controlado, sem valores ou caminhos da planilha."""


def carregar_dados(caminho: str, aba) -> pd.DataFrame:
    """Lê a planilha e faz limpeza básica."""
    # Keep Excel flags distinct from numeric 0/1 before pandas infers types.
    df = pd.read_excel(
        caminho, sheet_name=aba,
        # Literal category labels (e.g. "NA", "NULL", "001") are not
        # missing-value tokens or numeric codes. Empty cells remain missing.
        dtype={COLUNA_CATEGORIA: object},
        keep_default_na=False, na_values=[""],
        converters={COLUNA_VALOR: lambda valor: str(valor) if isinstance(valor, bool) else valor},
    )

    required = [column for column in (COLUNA_CATEGORIA, COLUNA_VALOR) if column]
    missing = [column for column in required if column not in df.columns]
    if missing:
        raise ErroValidacao(f"Colunas obrigatórias ausentes: {', '.join(missing)}")

    # remove linhas totalmente vazias
    df = df.dropna(how="all")
    linhas_preenchidas = len(df)
    df[COLUNA_VALOR] = pd.to_numeric(df[COLUNA_VALOR], errors="coerce")
    df = df.dropna(subset=[COLUNA_CATEGORIA, COLUNA_VALOR])
    # A category made only of whitespace is missing, but keep real labels intact.
    categorias_em_branco = df[COLUNA_CATEGORIA].map(
        lambda valor: isinstance(valor, str) and not valor.strip()
    )
    df = df.loc[~categorias_em_branco]
    # Exclude +/- infinity: these values survive dropna and corrupt totals/charts.
    df = df[df[COLUNA_VALOR].map(math.isfinite)]
    if df.empty:
        raise ErroValidacao("A planilha não possui registros válidos após a limpeza.")

    # Use floating point throughout: pandas otherwise aggregates integer
    # Excel columns as int64, silently wrapping large totals. Bound absolute
    # accumulation, including monthly/category subsets and intermediate sums.
    df = df.copy()
    df[COLUNA_VALOR] = df[COLUNA_VALOR].astype("float64")
    try:
        math.fsum(abs(v) for v in df[COLUNA_VALOR])
    except OverflowError:
        raise ErroValidacao("Totais fora do intervalo numérico suportado.") from None

    # converte a coluna de data, se existir
    if COLUNA_DATA and COLUNA_DATA in df.columns:
        df[COLUNA_DATA] = pd.to_datetime(df[COLUNA_DATA].map(_data_calendario), errors="coerce")

    df.attrs["linhas_descartadas"] = linhas_preenchidas - len(df)
    return df


def resumo_importacao(df: pd.DataFrame) -> dict:
    tem_data = COLUNA_DATA in df.columns if COLUNA_DATA else None
    sem_mes = int(df[COLUNA_DATA].isna().sum()) if tem_data else len(df)
    return {
        "registros_validos": len(df),
        "categorias": int(df[COLUNA_CATEGORIA].nunique()),
        "linhas_descartadas": int(df.attrs.get("linhas_descartadas", 0)),
        "coluna_data_presente": tem_data,
        "registros_sem_mes": sem_mes if tem_data is not None else None,
    }


def avisos_importacao(df: pd.DataFrame) -> list[str]:
    resumo = resumo_importacao(df)
    avisos = []
    descartadas = resumo["linhas_descartadas"]
    if descartadas:
        avisos.append(f"Linhas descartadas dos totais: {descartadas}.")
    if resumo["coluna_data_presente"] is False:
        avisos.append(
            f"Coluna de data ausente ({COLUNA_DATA}): "
            f"{len(df)} registros nos totais, mas sem gráfico mensal."
        )
    elif resumo["registros_sem_mes"]:
        avisos.append(
            f"Registros incluídos nos totais, mas sem mês no gráfico: {resumo['registros_sem_mes']}."
        )
    return avisos


def _somar(valores):
    """Soma binária compensada: conserva resíduos de cancelamentos."""
    return math.fsum(valores)


def _totais_por_categoria(df):
    return df.groupby(COLUNA_CATEGORIA)[COLUNA_VALOR].agg(_somar).sort_values(ascending=False)


def grafico_por_categoria(df: pd.DataFrame) -> str:
    """Gráfico de barras: soma do valor por categoria."""
    return barras(_totais_por_categoria(df).items())


def _totais_mensais(df: pd.DataFrame) -> pd.Series | None:
    """Agregação compartilhada pelo gráfico e pela tabela mensal."""
    if not COLUNA_DATA or COLUNA_DATA not in df.columns or not df[COLUNA_DATA].notna().any():
        return None
    return df.groupby(pd.Grouper(key=COLUNA_DATA, freq="MS"))[COLUNA_VALOR].agg(_somar)


def grafico_temporal(df: pd.DataFrame) -> str | None:
    """Gráfico de linha: evolução do valor ao longo do tempo."""
    serie = _totais_mensais(df)
    return linha(serie.items()) if serie is not None else None


def grafico_pizza(df: pd.DataFrame) -> str:
    """Gráfico circular: participação percentual por categoria."""
    return participacao(_totais_por_categoria(df).items())


def parse_aba(value: str):
    """Converte o seletor da aba para índice inteiro ou nome literal."""
    try:
        return int(value)
    except ValueError:
        return value


def montar_html(df: pd.DataFrame, imgs: dict, *, nome_planilha: str = ARQUIVO_ENTRADA) -> str:
    """Monta o relatório HTML final."""
    total = _somar(df[COLUNA_VALOR])
    qtd_registros = len(df)
    media = total / qtd_registros
    categorias = df.groupby(COLUNA_CATEGORIA)[COLUNA_VALOR]
    totais = categorias.agg(_somar)
    top_categoria = totais.idxmax()
    contagens = categorias.count()

    tabela_resumo = (
        pd.DataFrame({"Total": totais, "Média": totais / contagens, "Registros": contagens})
        .sort_values("Total", ascending=False)
        .to_html(classes="tabela", float_format=lambda value: f"{value:.2f}")
    )

    blocos_grafico = ""
    for titulo, img_b64 in imgs.items():
        if img_b64:
            blocos_grafico += f"""
            <div class="grafico">
                <h2>{escape(titulo)}</h2>
                <img src="data:image/svg+xml;base64,{img_b64}" alt="{escape(titulo, quote=True)}">
            </div>
            """

    serie_mensal = _totais_mensais(df)
    bloco_mensal = ""
    if serie_mensal is not None:
        linhas = "".join(
            f'<tr><th scope="row">{mes:%Y-%m}</th><td>{valor:.2f}</td></tr>'
            for mes, valor in serie_mensal.items()
        )
        bloco_mensal = f"""
        <h2 id="titulo-mensal">Evolução mensal em tabela</h2>
        <p>Meses sem registros entre datas válidas têm total zero.
           Registros sem mês válido não entram nesta tabela.</p>
        <div class="table-scroll" role="region" aria-labelledby="titulo-mensal" tabindex="0">
            <table class="tabela">
                <caption>Totais mensais (dados do gráfico)</caption>
                <thead><tr><th scope="col">Mês</th><th scope="col">Total ({escape(COLUNA_VALOR)})</th></tr></thead>
                <tbody>{linhas}</tbody>
            </table>
        </div>
        """

    avisos = avisos_importacao(df)
    bloco_avisos = ""
    if avisos:
        itens = "".join(f"<li>{escape(aviso)}</li>" for aviso in avisos)
        bloco_avisos = f"<section><h2>Cobertura da importação</h2><ul>{itens}</ul></section>"

    html = f"""<!DOCTYPE html>
<html lang="pt-br">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Relatório de Dados</title>
<style>
    * {{ box-sizing: border-box; }}
    body {{ font-family: Arial, sans-serif; max-width: 76rem; margin: auto; padding: clamp(16px, 4vw, 40px); color: #222; background: #f7f7f9; }}
    h1 {{ color: #2c3e50; }}
    h2 {{ color: #34495e; margin-top: 30px; }}
    .cards {{ display: flex; gap: 20px; margin: 20px 0 40px 0; flex-wrap: wrap; }}
    .card {{ background: white; border-radius: 10px; padding: 20px 25px; box-shadow: 0 1px 4px rgba(0,0,0,0.1); min-width: min(160px, 100%); max-width: 100%; }}
    .card .valor {{ font-size: 24px; font-weight: bold; color: #4C72B0; overflow-wrap: anywhere; }}
    .card .label {{ font-size: 13px; color: #595959; margin-top: 4px; }}
    .grafico {{ background: white; border-radius: 10px; padding: 20px; margin-bottom: 25px; box-shadow: 0 1px 4px rgba(0,0,0,0.1); }}
    .grafico img {{ display: block; max-width: 100%; height: auto; }}
    .table-scroll {{ max-width: 100%; overflow-x: auto; }}
    .table-scroll:focus-visible {{ outline: 2px solid #285b83; outline-offset: 2px; }}
    table.tabela {{ border-collapse: collapse; width: 100%; background: white; }}
    table.tabela th, table.tabela td {{ border: 1px solid #ddd; padding: 8px 12px; text-align: right; }}
    table.tabela th {{ background: #4C72B0; color: white; }}
    table.tabela td:first-child, table.tabela th:first-child {{ text-align: left; }}
    table.tabela caption {{ padding: 8px; font-weight: bold; text-align: left; }}
    footer {{ margin-top: 40px; font-size: 12px; color: #595959; }}
</style>
</head>
<body>
    <h1>Relatório de Dados</h1>
    <p>Gerado a partir de <b>{escape(nome_planilha)}</b> em {datetime.now().strftime('%d/%m/%Y %H:%M')}</p>

    <div class="cards">
        <div class="card"><div class="valor">{total:,.2f}</div><div class="label">Total ({escape(COLUNA_VALOR)})</div></div>
        <div class="card"><div class="valor">{media:,.2f}</div><div class="label">Média ({escape(COLUNA_VALOR)})</div></div>
        <div class="card"><div class="valor">{qtd_registros}</div><div class="label">Registros</div></div>
        <div class="card"><div class="valor">{escape(str(top_categoria))}</div><div class="label">Top {escape(COLUNA_CATEGORIA)}</div></div>
    </div>

    {bloco_avisos}

    {blocos_grafico}
    {bloco_mensal}

    <h2 id="titulo-tabela">Tabela resumo por {escape(COLUNA_CATEGORIA)}</h2>
    <div class="table-scroll" role="region" aria-labelledby="titulo-tabela" tabindex="0">{tabela_resumo}</div>

    <footer>Relatório gerado automaticamente via script Python.</footer>
</body>
</html>"""
    return html


def _estado_saida(destino: Path):
    """Identifica uma saída regular existente, ou um caminho ainda livre."""
    try:
        info = destino.lstat()
    except FileNotFoundError:
        return None
    if not stat.S_ISREG(info.st_mode) or info.st_nlink != 1:
        raise ErroValidacao("A saída deve ser um arquivo regular sem links simbólicos ou físicos múltiplos.")
    return (info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns, info.st_ctime_ns)


def salvar_relatorio(saida: Path, html: str) -> None:
    """Substitui o relatório somente depois de gravar o HTML completo."""
    destino = Path(saida)
    anterior = _estado_saida(destino)
    temporario = None
    try:
        with NamedTemporaryFile(
            mode="w", encoding="utf-8", dir=destino.parent, delete=False
        ) as arquivo:
            temporario = Path(arquivo.name)
            arquivo.write(html)
            arquivo.flush()
            os.fsync(arquivo.fileno())
        if _estado_saida(destino) != anterior:
            raise ErroValidacao("A saída foi alterada durante a gravação; relatório preservado.")
        temporario.replace(destino)
    finally:
        if temporario is not None:
            temporario.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description="Gera um relatório HTML a partir de uma planilha Excel.")
    parser.add_argument("arquivo", nargs="?", default=ARQUIVO_ENTRADA, help="Caminho do arquivo .xlsx")
    parser.add_argument("--aba", type=parse_aba, default=ABA, help="Índice (0-based) ou nome da aba")
    parser.add_argument("--saida", default=ARQUIVO_SAIDA, help="Caminho do HTML gerado")
    validacao = parser.add_mutually_exclusive_group()
    validacao.add_argument("--validar", action="store_true", help="Valida a planilha sem gerar gráficos ou HTML")
    validacao.add_argument("--validar-json", action="store_true", help="Valida a planilha e imprime somente contagens em JSON")
    args = parser.parse_args()

    caminho = Path(args.arquivo)
    saida = Path(args.saida)
    try:
        if not caminho.is_file():
            parser.error("A entrada deve ser um arquivo regular existente.")

        if not (args.validar or args.validar_json) and saida.exists() and saida.samefile(caminho):
            parser.error("O arquivo de saída deve ser diferente da planilha de entrada.")
        if not args.validar_json:
            print(f"Lendo {caminho} ...")
        df = carregar_dados(str(caminho), args.aba)
    except ErroValidacao as error:
        parser.error(str(error))
    except (ValueError, OSError, BadZipFile, InvalidFileException,
            ParseError, KeyError, IndexError, EOFError) as error:
        # Bibliotecas podem incluir nome da aba, caminho e dados internos em erros.
        if args.validar_json:
            parser.error("Não foi possível ler a planilha ou selecionar a aba.")
        parser.error(str(error))
    if args.validar_json:
        print(json.dumps(resumo_importacao(df)))
        return
    print(f"{len(df)} linhas carregadas.")
    for aviso in avisos_importacao(df):
        print(aviso)
    if args.validar:
        print(f"Planilha válida: {len(df)} registros e {df[COLUNA_CATEGORIA].nunique()} categorias.")
        return

    print("Gerando gráficos...")
    imgs = {
        f"Total por {COLUNA_CATEGORIA}": grafico_por_categoria(df),
        "Evolução no tempo": grafico_temporal(df),
        f"Participação por {COLUNA_CATEGORIA}": grafico_pizza(df),
    }

    print("Montando relatório...")
    html = montar_html(df, imgs, nome_planilha=caminho.name)

    try:
        salvar_relatorio(saida, html)
    except (OSError, ErroValidacao) as error:
        parser.error(str(error))
    print(f"Relatório salvo em: {args.saida}")


if __name__ == "__main__":
    main()
