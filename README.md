# Relatório Automatizado de Contas

**Navegação** · [Funcionalidades](#funcionalidades) · [Requisitos](#requisitos) · [Instalação](#instalação) · [Código e estudo](docs/ENGENHARIA_REVERSA.md)

Versão **0.1.1** — aplicação Python que gera um relatório HTML com indicadores, gráficos e uma tabela-resumo a partir de uma planilha Excel (.xlsx).

Os gráficos de totais por categoria, evolução mensal e participação são SVGs embutidos. O HTML abre offline e não precisa de arquivos de imagem separados. A evolução mensal também fica disponível em uma tabela navegável por teclado, com cabeçalhos semânticos, os mesmos totais do gráfico (inclusive meses intermediários sem registros, com zero) e indicação de que datas inválidas ficam de fora. Sem nenhuma data válida, nem o gráfico nem a tabela mensal são exibidos.
## Mapa de arquitetura

<!-- mapa-arquitetura: referencia-2026-12-17 -->

A planilha é lida sem ser alterada. O HTML final só substitui a saída anterior depois de ser escrito por completo. As etapas indicadas pertencem ao mesmo módulo Python.

```mermaid
flowchart TD
  subgraph APP["Componentes do projeto"]
    X("Planilha de demonstração<br/>vendas_exemplo.xlsx")
    I("Entrada regular e diagnóstico<br/>gerar_relatorio.py · main")
    R("Cabeçalhos sem ambiguidade e validação numérica<br/>gerar_relatorio.py · carregar_dados")
    A("Agregação compensada<br/>gerar_relatorio.py · _somar")
    J("Resumo agregado JSON<br/>total, mês e sinal; sem nomes ou dias individuais")
    G("Gráficos embutidos<br/>graficos_svg.py")
    H("Indicadores e tabelas HTML<br/>gerar_relatorio.py · montar_html")
    S("Gravação validada / criação exclusiva<br/>gerar_relatorio.py · salvar_relatorio")
    X -->|"fornece os dados de exemplo"| I
    I -->|"lê e normaliza as colunas"| R
    R -->|"fornece linhas válidas"| A
    A -->|"resume valores e contagens"| J
    A -->|"fornece totais agrupados"| G
    A -->|"fornece indicadores"| H
    G -->|"incorpora imagens"| H
    H -->|"entrega o HTML completo"| S
  end
  classDef card fill:#f1f3ff,stroke:#8b80ad,color:#222440;
  class X,I,R,A,J,G,H,S card;
  style APP fill:#e4e8fb,stroke:#9b8cba,color:#232642;
```

Código e dados: [`vendas_exemplo.xlsx`](vendas_exemplo.xlsx) · [`gerar_relatorio.py`](gerar_relatorio.py).

## Funcionalidades

- Lê dados de uma planilha de entrada.
- Valida as colunas configuradas e trata linhas inválidas.
- Gera um relatório HTML para consulta no navegador.
- Mantém uma planilha de exemplo para facilitar a execução local.

## Requisitos

- Python 3
- Dependências listadas em `requirements.txt`

## Instalação

```bash
python -m venv .venv
```

Ative o ambiente virtual:

```bash
# Windows PowerShell
.\.venv\Scripts\Activate.ps1

# Linux/macOS
source .venv/bin/activate
```

Instale as dependências:

```bash
python -m pip install -r requirements.txt
```

## Gerar um relatório

Com a planilha de exemplo, grave a primeira saída com outro nome para
preservar o `relatorio.html` que já vem no repositório:

```bash
python gerar_relatorio.py vendas_exemplo.xlsx --aba 0 --saida relatorio-demo.html
```

A saída HTML é gravada em um arquivo temporário no mesmo diretório e substitui o relatório anterior somente após a gravação completa. Se a gravação falhar, o relatório anterior é preservado. A saída deve ser um caminho novo ou um arquivo regular sem links físicos múltiplos: links simbólicos, FIFOs e outros destinos especiais são recusados. Antes da substituição, a identidade, o tamanho e os metadados de modificação são comparados com os observados no início da escrita. Se uma mudança for detectada, a saída é preservada. Na criação de um caminho novo, a publicação usa um link físico exclusivo para impedir sobrescrita mesmo após a última conferência; requer suporte a links físicos no sistema de arquivos. Para substituir um relatório existente, não há trava entre escritores nem garantia contra alterações entre a última conferência e a substituição ou trocas de diretórios ancestrais; trabalhe em diretórios confiáveis.

Abra `relatorio-demo.html` no navegador. A planilha demonstrativa tem 180
registros válidos em seis categorias. Para usar outra planilha, passe o
caminho do arquivo como primeiro argumento. Use `--aba 0` para a primeira
aba, `--aba 1` para a segunda, ou passe o nome da aba entre aspas. O relatório identifica a planilha selecionada pelo nome do arquivo, sem incluir seu diretório.

## Validar uma planilha sem gerar relatório

Para conferir as colunas e os dados válidos antes de gerar arquivos:

```bash
python gerar_relatorio.py vendas_exemplo.xlsx --validar
```

O comando informa quantas linhas válidas e categorias foram identificadas. Não gera gráficos nem arquivo HTML. A validação e o HTML avisam quantas linhas preenchidas foram descartadas dos totais. Também indicam quantos registros estão nos totais, mas ficaram fora do gráfico mensal por não terem data válida. Se a coluna de data configurada estiver ausente, o aviso identifica a coluna e informa quantos registros entram apenas nos totais. A data continua opcional.

Na coluna de valores, células booleanas do Excel (VERDADEIRO/FALSO) são
descartadas, não convertidas em 1 ou 0. Valores numéricos iguais a zero
continuam válidos.

A coluna de categorias preserva rótulos de texto como `NA`, `NULL` e
`001`. Eles não são marcadores automáticos de ausência nem são convertidos
em números; `001` e `1` escritos como texto formam categorias distintas.
Células realmente vazias, rótulos só com espaços e erros do Excel continuam
fora dos totais. Para preservar zeros à esquerda, grave o código como
texto na própria planilha, não apenas como formatação visual de uma célula
numérica. Valores e datas continuam sujeitos às respectivas validações.

Para usar a checagem em scripts, execute
`python gerar_relatorio.py vendas_exemplo.xlsx --validar-json`. A saída
contém apenas um objeto JSON com `registros_validos`, `categorias`,
`linhas_descartadas`, `coluna_data_presente` e `registros_sem_mes`,
sem nomes de categorias, valores da planilha ou caminho do arquivo.
Se a análise de datas estiver desativada, os dois últimos campos são
`null`. Em caso de erro, a mensagem vai para stderr e o código de
saída é 2. Os erros previstos de leitura ou seleção de aba neste modo
usam mensagens genéricas, sem devolver nomes de arquivos, diretórios ou abas;
as mensagens de validação de colunas e valores permanecem explicativas. A CLI
rejeita entradas que não sejam arquivos regulares existentes (por exemplo,
diretórios ou FIFOs) antes da leitura. A validação não cria nem substitui
relatórios. Não é uma sandbox para planilhas hostis; aceite somente arquivos
e diretórios confiáveis.

## Configuração das colunas

Os nomes das colunas esperadas estão configurados no início de `gerar_relatorio.py`. Ajuste `COLUNA_DATA`, `COLUNA_CATEGORIA` e `COLUNA_VALOR` para corresponder ao cabeçalho do seu arquivo.

Cabeçalhos configurados repetidos são recusados antes da importação (inclusive a coluna de data quando configurada). Isso impede que a renomeação automática do pandas selecione silenciosamente apenas uma coluna. Cabeçalhos auxiliares não utilizados podem repetir-se. Uma entrada ambígua não substitui a saída anterior.

O gráfico mensal aceita células de data do Excel, texto brasileiro `DD/MM/AAAA` e datas ISO `AAAA-MM-DD` (com ou sem horário). Usa a data de calendário escrita, sem mudar o dia por causa de fuso. Datas inválidas, ausentes ou números sem formato de data ficam fora do gráfico mensal; seus valores válidos continuam nos totais gerais.

Confira se a planilha contém os dados esperados antes de gerar o relatório. O script valida entradas e informa problemas de leitura para evitar produzir um relatório incompleto silenciosamente.

## Estrutura

```text
.
├── gerar_relatorio.py
├── requirements.txt
├── vendas_exemplo.xlsx
├── relatorio.html              # exemplo/saída HTML versionada
├── documentacao_projeto.docx
└── README.md
```

## Limitações e melhorias futuras

- Permitir configurar as colunas por argumentos de linha de comando.
- Adicionar mensagens de validação mais detalhadas e exportação em outros formatos.

O arquivo de exemplo contém dados demonstrativos; substitua-o por dados autorizados e evite publicar informações financeiras pessoais ou confidenciais.

### Resumo agregado de valores

`python gerar_relatorio.py vendas_exemplo.xlsx --resumo-json` valida a
entrada e retorna as contagens de importação, total, média, contagens de
valores positivos, negativos e zero e somas positivas e negativas. Usa a
mesma soma compensada do HTML e não cria nem substitui arquivos. Os campos
não incluem nomes de categorias, datas individuais ou caminhos, mas
valores agregados podem revelar informações em conjuntos pequenos. Para
compartilhar somente contagens, prefira `--validar-json`.
Os modos JSON são mutuamente exclusivos, e o resumo não representa
contabilidade fiscal nem aritmética decimal exata.

### Resumo por mês

`python gerar_relatorio.py vendas_exemplo.xlsx --resumo-mensal-json`
retorna as contagens de importação e, para cada mês observado, a soma
compensada e a quantidade de registros. Registros sem data válida
(inclusive quando a coluna não existe) aparecem separadamente em
`sem_mes`. Meses vazios são omitidos. A referência é a data escrita na
planilha, sem conversão para UTC. Não cria HTML, não altera a planilha
e não divulga categorias nem dias individuais. Meses e valores agregados
ainda podem ser sensíveis; não equivalem a anonimização nem contabilidade
fiscal. Use `--validar-json` quando somente contagens forem necessárias.

### Movimento por mês e sinal

`python gerar_relatorio.py vendas_exemplo.xlsx --movimento-mensal-json`
distingue, para cada mês observado e para o grupo `sem_mes`, a quantidade
e soma dos valores positivos e negativos, a quantidade de zeros e o total
compensado. Assim um saldo líquido zero não esconde lançamentos de sinais
opostos. Os sinais são matemáticos, não classificações de receita ou
despesa. A soma compensada do total usa os valores originais do grupo:
em ponto flutuante ela pode diferir da soma dos subtotais já arredondados.
Os mesmos critérios de importação e privacidade do resumo mensal se aplicam;
não há gravação de HTML nem alteração da entrada. Não é anonimização nem
contabilidade fiscal.

## Validação e manutenção

Após instalar as dependências do projeto, rode os testes na raiz:

```bash
python -m pip install pytest
python -m pytest -q
```

O GitHub Actions verifica a suíte em Python 3.11.

Para revisar alterações neste projeto, consulte o [guia técnico de validação](docs/GUIA_DE_VALIDACAO.md), com comandos, cenários de regressão e próximos incrementos.

## Código e roteiro de estudo

Onde incluiria a validação de uma coluna monetária sem acoplar a regra ao HTML? O [guia de engenharia reversa](docs/ENGENHARIA_REVERSA.md) reúne o mapa dos módulos e uma pergunta técnica baseada no projeto.

Mantido por [João Junior](https://github.com/juniordev830).

## Segurança numérica e pacote local

Os valores finitos são importados em ponto flutuante de 64 bits, evitando
que somas de inteiros grandes retornem valores negativos por estouro de
int64. Se a soma absoluta dos valores não couber em ponto flutuante finito,
a validação falha (código 2), inclusive em `--validar-json`, sem substituir
um relatório existente. A tabela formata duas casas diretamente, sem
multiplicar valores grandes no arredondamento. Totais gerais, por categoria
e por mês usam soma compensada (`math.fsum`), incluindo a média calculada
a partir da soma e contagem. Isso preserva resíduos representáveis em
cancelamentos como 10¹⁶ + 1 − 10¹⁶, mas não recupera precisão perdida
na importação nem garante cálculo decimal exato. Este é um relatório
analítico aproximado, não uma escrituração de centavos exatos ou ferramenta
contábil/fiscal; confira os números na fonte autorizada antes de decisões.

Após instalar as dependências e pytest, execute:

```sh
python tools/package_source.py
python tools/verify_source.py
python tools/benchmark.py
```

O ZIP inclui código, documentação textual, testes e planilha demonstrativa
já existente, mas não os relatórios gerados, documento binário de apoio,
dependências instaladas ou dados pessoais. O verificador compara duas
gerações idênticas, extrai em pasta temporária, executa os testes e verifica
a geração dos três gráficos e a preservação da planilha original.
O relatório inclui valores, categorias e nome de arquivo: não o publique
sem revisar e autorizar seus dados. Use somente arquivos Excel e diretórios
privados de confiança. Não há criptografia, integração fiscal ou envio externo.
Para reverter, execute a versão anterior em outro checkout e preserve os
arquivos originais. Não há licença autoral declarada; o pacote é privado
para validação do mantenedor, sem autorização de redistribuição comercial.
