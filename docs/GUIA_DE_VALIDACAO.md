# Guia de verificação e manutenção

O projeto lê uma planilha Excel e gera um HTML com indicadores, gráficos e resumo por categoria. A versão adaptada para lançamentos PJ também está em `auxiliar-NF-pj/relatorios/`; manter esta implementação como referência original, evitando divergência silenciosa.

## Rotina reproduzível

```bash
python -m pip install -r requirements.txt
python gerar_relatorio.py vendas_exemplo.xlsx --saida relatorio.html
python -m pytest tests -q
```

Abra o HTML gerado no navegador e confirme que tabelas, valores e gráficos correspondem à planilha de entrada.

## Casos de teste relevantes

- Planilha sem `Produto` ou `Total` deve explicar quais colunas faltam.
- Cabeçalhos configurados duplicados (Produto, Total ou Data) devem gerar código 2, sem substituir o relatório anterior; cabeçalhos auxiliares duplicados são permitidos.
- Dados vazios, infinitos e não numéricos não podem gerar gráficos enganosos.
- Datas ausentes não devem produzir uma série temporal inventada.
- Valores negativos ou soma zero devem desativar a interpretação percentual em pizza.
- Rótulos de texto como NA, NULL, 001 e 1 devem permanecer distintos; categoria vazia ou só com espaços deve ser descartada. Validação JSON e HTML devem concordar.
- Texto vindo de células deve ser escapado no HTML, especialmente rótulos de categorias.
- Compare um arquivo Excel pequeno com soma manual antes de aceitar relatórios grandes.

## Evolução sugerida

Separar regras de limpeza, agregação e apresentação em módulos testáveis; permitir nomes de colunas parametrizados via CLI; padronizar exemplos sintéticos e aumentar testes de entradas inválidas. Nunca versionar planilhas de clientes ou relatórios com dados pessoais.

## Validação adicional — versão 0.1.1

`python tools/verify_source.py` compara ZIPs e testa a extração com as
dependências instaladas. Os novos testes usam planilhas fictícias e
conferem o resultado acima de int64, a recusa de estouro de acumulação
e a preservação de um relatório anterior e da planilha. O teste de cancelamento
usa três valores fictícios (10¹⁶, 1, −10¹⁶), exige total 1 e média 0,33
no HTML e confere os SVGs de categoria, mês e participação. A soma compensada
não transforma ponto flutuante em aritmética decimal exata.

Medição local, Python 3.12, pandas 2.2.3, Linux: mediana de três execuções
após uma de aquecimento, gerando os três SVGs e HTML com dez categorias
fictícias. Não inclui abertura Excel, disco ou inicialização do processo.

| Linhas | Tempo (ms) |
|---:|---:|
| 10 | 4,616 |
| 1.000 | 3,059 |
| 10.000 | 6,664 |

Não é teste de carga ou SLA. A planilha inteira é lida na memória;
não aceite arquivos não confiáveis ou muito grandes. O pacote não inclui
dependências e o resultado da instalação depende das versões resolvidas.

- Executar `--resumo-json` em planilha fictícia com positivos, negativos, zeros e linhas inválidas. Conferir contagens, soma compensada, ausência de rótulos e integridade dos arquivos; erros de leitura não devem revelar caminho ou aba.

- Para um relatório inicialmente inexistente, simular a criação concorrente imediatamente após a última conferência. A publicação exclusiva deve recusar a sobrescrita, preservar o arquivo concorrente e limpar o temporário. A substituição de um relatório existente continua sujeita à janela de concorrência documentada.

### Resumo mensal JSON

Execute `python gerar_relatorio.py vendas_exemplo.xlsx --resumo-mensal-json`.
Confira a ordem dos meses observados, contagens e somas compensadas,
separação de registros sem data válida e preservação da planilha e da saída.
A suíte testa datas com fuso, lacunas de meses, coluna ausente e opções conflitantes.

### Movimento mensal por sinal

Execute `python gerar_relatorio.py vendas_exemplo.xlsx --movimento-mensal-json`.
Para cada grupo, verifique que positivos + negativos + zeros é igual ao
número de registros. Valores opostos podem anular o saldo sem anular as
contagens; o total usa soma compensada mesmo quando os subtotais já
arredondados perdem um resíduo. O grupo sem data válida permanece separado.
Confira também que a planilha e eventual HTML anterior não são modificados.
