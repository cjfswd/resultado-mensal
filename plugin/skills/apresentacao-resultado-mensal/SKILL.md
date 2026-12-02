---
name: apresentacao-resultado-mensal
description: Gera a apresentação mensal de resultado financeiro (.pptx) a partir do balancete do mês e de um template de layout opcional - faturamento por frente de receita, balancete, analítico, curva ABC, tickets médios, DRE, SWOT e pontos de melhoria. Use quando o usuário pedir a apresentação de resultado, fechamento ou balancete do mês.
---

# Apresentação mensal de resultado

Monta um deck de resultado mensal em PowerPoint em três etapas:

1. **Entrada de dados**: ler os arquivos do usuário (balancete, planilha de faturamento, prints) e organizar os números num `dados.json` no formato de `references/schema-dados.md`.
2. **Entrada de layout**: usar o template `.pptx` do usuário (identidade visual) e a logo, se fornecidos. Sem template, usar um layout 16:9 limpo.
3. **Saída**: gerar o `.pptx` com python-pptx seguindo `references/especificacao-slides.md`, com gráficos nativos e editáveis.

Exemplo de dados com empresa e números fictícios: `examples/dados-exemplo.json`.

## Passo 1: coletar as entradas

Pedir ao usuário, se não vierem anexadas:

- **Balancete do mês**: receita por frente de receita (convênios, particulares, serviços) e todas as contas de despesa agrupadas (ex.: Administrativa, Operacional, Imposto/Taxa).
- **Faturamento mensal** de janeiro até o mês de referência, por frente.
- **Pacientes/clientes do mês** por frente, para o ticket médio da receita. Opcional.
- **Custos para ticket por paciente** (ex.: medicamento, insumo, locação) e a base de pacientes. Opcional.
- **DRE**: deduções, custo dos serviços (CSP) e despesas operacionais. Opcional.
- **Template .pptx e logo**. Opcionais.

Nunca inventar ou estimar números. Se faltar algo essencial (receita, despesas, faturamento), perguntar. Se o último mês do faturamento estiver parcial (mês em aberto), avisar e usar como referência o último mês fechado.

## Passo 2: organizar os dados

Seguir `references/schema-dados.md`:

- `faturamento_mensal` de cada frente tem um valor por mês, de janeiro até `mes_referencia` (0 para meses sem faturamento).
- Listar **todas** as contas de despesa com os nomes exatos do balancete, inclusive as zeradas.
- `sintetico` (opcional) agrupa contas pequenas dentro da própria categoria com nomes claros (ex.: "Estrutura do escritório"). Nunca usar "Demais itens" ou "Outros" genéricos. Explicar o agrupamento em `textos.nota_sintetico`.
- Conferir antes de gerar: soma das frentes = receita do balancete; soma das contas de cada grupo = total do grupo (diferença máxima de R$ 0,01).
- Se dois documentos trouxerem valores diferentes para a mesma frente, avisar o usuário. Gráficos de faturamento usam a planilha de faturamento; balancete e tickets usam o balancete.

## Passo 3: escrever os textos

Frases curtas e objetivas, sempre com números do próprio mês:

- **Conclusão do resultado**: 4 leituras, uma por frente (título com o número principal + uma linha) e um resumo.
- **Conclusão da composição**: 4 leituras (margem, custo dos serviços, estrutura e impostos, frente de menor margem) e um resumo.
- **SWOT**: até 4 itens por quadrante, baseados nos dados.
- **Pontos de melhoria**: 3 ou 6 ações, cada uma com título e 1 a 2 linhas.

Recomendações tributárias, jurídicas ou trabalhistas devem ser apresentadas como "avaliar com a contabilidade/assessoria", nunca como recomendação fechada.

## Passo 4: gerar o .pptx

Escrever um script Python com python-pptx (instalar com `pip install python-pptx pillow` se faltar) que lê o `dados.json` e monta os slides na ordem e no formato de `references/especificacao-slides.md`:

- Com template: abrir o arquivo, remover os slides de exemplo dele e usar seus layouts ("Somente Título"/"Title Only" para conteúdo e "Slide de Título"/"Title Slide" para a capa). Colocar a logo no layout de conteúdo, não em cada slide.
- Manter o conteúdo entre `layout.x_min` e `layout.x_max`, para não cobrir decorações laterais do template.
- Gráficos sempre nativos; a Curva ABC usa colunas com uma linha de percentual acumulado num eixo secundário (detalhes na especificação).

## Passo 5: revisar e entregar

1. Renderizar os slides e conferir: títulos em uma linha, rótulos de gráfico sem cortar, valores das tabelas sem quebra, nada sobre a decoração do template.
2. Conferir receita, despesa, lucro e margem contra o balancete.
3. Entregar o .pptx com um resumo curto: números-chave do mês e pontos a confirmar (divergências, dados assumidos).

## Regras de estilo

- Percentuais com 2 casas decimais e vírgula; valores em R$ no padrão brasileiro.
- Não citar fonte nos slides; rodapés só com notas de leitura.
- Não usar o caractere travessão (em dash) nos textos.
- Sem gráficos de pizza ou treemap; usar barras, colunas e linhas.
