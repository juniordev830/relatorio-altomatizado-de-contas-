# Histórico

## Não lançado

- Adiciona movimento mensal agregado por sinal, preservando o total compensado e separando datas inválidas.

- Publica relatórios novos sem sobrescrever uma criação concorrente no caminho de saída.

- Adiciona resumo mensal JSON, separando registros sem data válida.
- Adiciona resumo JSON agregado de valores e contagens, sem gerar HTML nem revelar rótulos ou datas.

- Recusa cabeçalhos configurados duplicados antes da normalização pelo pandas, preservando o relatório anterior em entradas ambíguas.

- Acrescenta a tabela mensal acessível com a mesma agregação do gráfico, sem depender da leitura visual do SVG.

- Segurança da saída HTML: recusa destinos especiais e múltiplos links físicos; evita substituir mudanças concorrentes detectadas.

- Preserva códigos textuais de categoria e rótulos como NA/NULL, evitando perdas e agrupamentos indevidos na importação.

- Evita expor caminhos e nomes de abas nos erros previstos de validação JSON.
- Rejeita entradas que não sejam arquivos regulares antes da leitura.

## 0.1.1

- Usa soma compensada em indicadores, tabelas e gráficos para preservar resíduos representáveis.
- Evita estouro silencioso de inteiros nas somas importadas.
- Recusa agregações cuja soma absoluta excede a faixa numérica finita.
- Formata a tabela sem arredondamento intermediário que poderia gerar infinito.
- Adiciona regressões e validação de pacote fonte reproduzível.
