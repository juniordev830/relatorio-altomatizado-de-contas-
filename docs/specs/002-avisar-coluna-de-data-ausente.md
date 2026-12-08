# Aviso de cobertura quando a coluna de data não existe

Se uma coluna configurada para datas não estiver na aba selecionada, a validação em CLI e o relatório HTML informam seu nome e quantos registros válidos entram nos totais sem entrar no gráfico mensal. O aviso também aparece quando houver linhas descartadas, sem contá-las como registros válidos.

A data continua opcional: a ausência não impede gerar os demais gráficos e totais. Datas inválidas numa coluna presente mantêm o aviso anterior. Não se emite aviso de coluna ausente quando a configuração de datas foi intencionalmente desativada. O comando de validação não gera nem substitui arquivos.
