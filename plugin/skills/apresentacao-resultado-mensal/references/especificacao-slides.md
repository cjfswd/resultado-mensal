# Especificação dos slides

Medidas em polegadas, slide 16:9 (13,333 x 7,5). `x0` e `x1` são os limites do conteúdo (`layout.x_min` e `layout.x_max` do dados.json; padrão 0,74 e largura - 0,74). `cw = x1 - x0`.

## Convenções gerais

- **Cores** (hex, chaves de `layout.cores`): primaria 2E83C3, escura 2C3C43, positivo 2E946B, alerta E09F3E, negativo C0392B, texto_secundario 6B7B82, card EEF6FB, grade DDE3E6. Tons claros das classes ABC: A FBEEEC, B FCF4E8, C ECF6F1.
- **Título**: placeholder de título do layout "Somente Título"/"Title Only". Com logo, a logo fica no layout em x 0,55, y 0,32, largura ~2,0, e o título vai para a direita dela, na mesma linha, ancorado ao centro. Sem placeholder, criar caixa de texto 32pt na cor primária.
- **Subtítulo**: y 1,55, 13pt, texto_secundario.
- **Conteúdo**: a partir de y 2,05.
- **Rodapé**: y = altura - 0,75, 10pt, texto_secundario. Só notas de leitura, nunca fonte.
- **Card**: retângulo arredondado (ajuste 0,08), fundo `card`, sem borda e sem sombra, três linhas alinhadas à esquerda: rótulo 11pt cinza, valor em negrito (20pt até 3 cards, 16pt com 4 a 5, 14pt com 6) na cor indicada, nota 10pt cinza. Linha de cards ocupa `cw` com espaço de 0,2 entre eles.
- **Tabela**: estilo "No Style, No Grid" ({2D5ABB26-0587-4C30-8999-92F81FD0307C}), cabeçalho com fundo de cor e texto branco em negrito, linhas alternando branco e F6FAFC, primeira coluna à esquerda e as demais à direita, 10pt, altura de linha 0,29 a 0,3.
- **Gráficos**: sempre nativos (python-pptx `add_chart`), sem legenda quando houver uma série, eixos e grades em `grade`, rótulos de dados como rich text (permite duas cores no mesmo rótulo).
- **Números**: R$ no padrão brasileiro; percentuais com 2 casas e vírgula; rótulos de faturamento em "mil" (ex.: 330 mil), arredondando meio para cima.

## Slides

1. **Capa** (layout "Slide de Título"/"Title Slide"): título `titulo` ou "Resultado {ano}"; subtítulo "Faturamento {empresa} | Janeiro a {mês}" e, numa segunda linha, os nomes das frentes separados por " | ". Remover placeholders vazios. Logo, se houver.
2. **Resultado: introdução**: 4 cards: Acumulado (soma Jan a M, nota "Jan a {M}"), Média mensal (acumulado ÷ meses com faturamento), Mês M (valor e variação vs janeiro, verde se positivo e vermelho se negativo), Peso da maior frente (acumulado da frente ÷ acumulado total). Abaixo, em y 3,55, uma frase de 16pt (`textos.intro_resultado`).
3. **Balancete** (1 ou mais slides): blocos em duas colunas de largura (cw - 0,2) ÷ 2. Blocos: Receita (cabeçalho primaria, uma linha por frente), cada grupo de despesa (cabeçalho na cor do grupo, todas as contas), Totais (cabeçalho positivo "Total Receita"; linhas Total Despesa e Lucro). Cabeçalho de cada bloco = nome, total e % da receita. Colunas: nome, valor (1,35) e % (0,75). Quando a coluna enche, passar para a próxima coluna e depois para um novo slide "(2/2)".
4. **Faturamento {frente}** (um slide por frente): subtítulo "{descrição} · valores faturados por mês, Jan a {M}/{ano}". 3 cards em y 2,05, altura 0,95: Acumulado Jan a M, Média mensal (meses com faturamento), M vs M-1 (verde/vermelho). Gráfico de linha com marcadores em y 3,15, altura 3,3, largura cw: linha 2,75pt primaria, marcador círculo 8 com borda branca, eixo Y de 0 até 1,25 x o máximo, formato `#,##0," mil"`. Rótulo acima de cada ponto: linha 1 = valor em "mil" (10pt negrito, escura); linha 2 = variação sobre o mês anterior (9pt negrito): "▲ +x,xx%" verde, "▼ -x,xx%" vermelho, "0,00%" cinza, "início" azul quando o mês anterior é zero, nada em janeiro ou quando os dois meses são zero. Rodapé: "Percentual = variação em relação ao mês anterior."
5. **Ticket médio da receita** (se houver pacientes): cards por frente (receita ÷ pacientes) + card Geral em vermelho; tabela Frente | Receita do mês | Pacientes | Ticket médio | % da receita, com linha Total em `card`, 12pt, em y 3,5.
6. **Resultado: conclusão**: até 5 itens empilhados a partir de y 2,15, um a cada 0,8: círculo numerado (0,42, cores primaria, positivo, alerta, escura), título 15pt negrito e texto 13pt cinza à direita. Depois, caixa arredondada "Resumo: ..." 12pt com fundo `card`, a 0,15 do último item.
7. **Composição: introdução**: 3 cards: Receita, Despesa total (% da receita), Lucro (% da receita, verde ou vermelho) + frase de 16pt.
8. **Sintético: barras** (se houver `sintetico`): legenda dos grupos (quadrado da cor + nome + % da despesa) em y 2,02; barras horizontais em y 2,35, altura 4,1, ordenadas do maior para o menor (eixo de categorias invertido), cada barra na cor do grupo, eixo de valores oculto, máximo 1,45 x o maior valor, gap 45. Rótulo fora da barra, sem quebra de linha: "R$ valor" em negrito + "  x,xx%" cinza (% da despesa).
9. **Analítico: {grupo}** (um por grupo; mais de 15 contas divide em partes): linha de subtítulo 14pt "{grupo}  R$ total  x,xx% da receita de R$ receita"; barras horizontais com todas as contas do grupo, na cor do grupo, rótulos em R$ com centavos + % sobre a **receita**, altura = mín(4,55, máx(3,0, 0,42 x n + 0,6)). Rodapé "% sobre a receita total do mês."
10. **Curva ABC das despesas**: ordenar todas as contas com valor > 0; % = valor ÷ despesa total; acumulado; classe A se o acumulado anterior < 80%, B se < 95%, senão C. 3 cards (fundo no tom claro da classe, valor na cor da classe: vermelho A, laranja B, verde C) com "% da despesa" e "n contas · R$". Gráfico em y 3,2, altura 3,5: colunas (categorias = número da conta), cada coluna na cor da classe, eixo em "mil"; linha "Acumulado" num eixo secundário à direita (0 a 120%, formato 0%), com rótulo só nos pontos de corte A/B e B/C. python-pptx não cria gráfico combinado direto: criar o gráfico de colunas e acrescentar ao `plotArea` um `c:lineChart` com a série acumulada (valores literais), um `c:catAx` oculto e um `c:valAx` à direita (`crosses=max`), com novos ids de eixo.
11. **Curva ABC: contas**: duas tabelas lado a lado (14 linhas cada; mais contas geram mais slides) com colunas # (0,28) | Conta | Valor (0,98) | % (0,58) | Acum. (0,64) | Cl. (0,28), 9pt, margens 0,04. Colunas # e Cl. com fundo na cor forte da classe e texto branco em negrito; o resto da linha no tom claro da classe. Rodapé colorido: "Classe A: até 80% do valor acumulado  Classe B: até 95%  Classe C: restante", com cada "Classe X" na sua cor.
12. **Ticket médio por paciente** (se houver `ticket_custo`): cards por categoria (valor ÷ base_pacientes) + Ticket total; tabela Categoria | Total do mês | Por paciente | % do ticket (66% da largura) e, ao lado, tabela Frente | pacientes da base.
13. **DRE: barras**: colunas Receita Bruta, (-) Deduções, Receita Líquida, (-) CSP, Lucro Bruto, (-) Despesas Operacionais, (-) Outros (só se houver), Lucro Líquido. Resultados em primaria, saídas em alerta, lucro em positivo (negativo se prejuízo). Rótulo: valor (negrito) e, abaixo, % da receita bruta. Eixo oculto, máximo 1,18 x receita.
14. **Composição: conclusão**: mesmo formato do slide 6 (cores positivo, primaria, alerta, negativo).
15. **Análise SWOT**: 4 quadrantes 2 x 2 (altura 2,42, espaço 0,2 x 0,15, a partir de y 1,98): fundo claro (verde ECF6F1, vermelho FBEEEC, azul EBF3FA, laranja FCF4E8), círculo com S/W/O/T, título 15pt na cor ("Forças  Internas, a favor" etc.) e até 4 bullets de 11pt com marcador na cor do quadrante.
16. **Pontos de melhoria** (3 por slide): 3 cards verticais (altura 3,9, espaço 0,25) com círculo numerado de 0,5, título 14pt negrito em y 3,0 e texto 12pt em y 4,0.

## Notas do apresentador

Introduções, conclusões, SWOT e melhorias levam 2 a 3 frases curtas nas notas do slide.

## Verificação final

- Abrir/renderizar e conferir: títulos numa linha, rótulos sem corte, valores das tabelas sem quebra, nada sobre a decoração do template.
- Totais impressos (receita, despesa, lucro e margem) iguais ao balancete.
