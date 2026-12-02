---
name: apresentacao-resultado-mensal
description: Gera a apresentação mensal de resultado financeiro (.pptx) a partir do balancete do mês e de um template de layout opcional - faturamento por frente de receita, balancete, analítico, curva ABC, tickets médios, DRE, SWOT e pontos de melhoria. Use quando o usuário pedir a apresentação de resultado, fechamento ou balancete do mês.
---

# Apresentação mensal de resultado

Monta um deck de resultado mensal em PowerPoint em três etapas:

1. **Entrada de dados**: Claude lê os arquivos do usuário (balancete, planilha de faturamento, prints) e preenche um `dados.json` no formato de `references/schema-dados.md`.
2. **Entrada de layout**: o usuário fornece um template `.pptx` com a identidade visual (opcional) e uma logo (opcional). Sem template, o deck sai num layout 16:9 limpo.
3. **Saída**: `scripts/gerar_apresentacao.py` gera o `.pptx` com gráficos nativos e editáveis.

Exemplo completo com dados fictícios: `examples/dados-exemplo.json`.

## Passo 1: coletar as entradas

Pedir ao usuário, se não vierem anexadas:

- **Balancete do mês**: receita por frente de receita (convênios, particulares, serviços) e todas as contas de despesa agrupadas (ex.: Administrativa, Operacional, Imposto/Taxa).
- **Faturamento mensal** de janeiro até o mês de referência, por frente.
- **Pacientes/clientes do mês** por frente (para o ticket médio da receita). Opcional.
- **Custos para ticket por paciente** (ex.: medicamento, insumo, locação) e a base de pacientes. Opcional.
- **DRE**: deduções, custo dos serviços (CSP) e despesas operacionais. Opcional.
- **Template .pptx e logo**. Opcionais.

Nunca inventar ou estimar números. Se faltar algo essencial (receita, despesas, faturamento), perguntar. Se o último mês do faturamento estiver parcial (mês em aberto), avisar e usar como mês de referência o último mês fechado.

## Passo 2: montar o dados.json

Seguir `references/schema-dados.md`. Pontos importantes:

- `faturamento_mensal` de cada frente tem um valor por mês, de janeiro até `mes_referencia` (use 0 para meses sem faturamento).
- Liste **todas** as contas de despesa com os nomes exatos do balancete, inclusive as zeradas.
- `sintetico` (opcional) agrupa contas pequenas dentro da própria categoria com nomes claros (ex.: "Estrutura do escritório"). Nunca usar "Demais itens" ou "Outros" genéricos. Explique o agrupamento em `textos.nota_sintetico`.
- Antes de gerar, conferir: soma das frentes = receita total do balancete; soma das contas de cada grupo = total do grupo (diferença máxima de R$ 0,01). Informe `receita_total` e `total` de cada grupo para o script também conferir.
- Se dois documentos trouxerem valores diferentes para a mesma frente (ex.: aba de faturamento e balancete), avisar o usuário. Gráficos de faturamento usam a planilha de faturamento; balancete e tickets usam o balancete.

## Passo 3: escrever os textos

Preencher `textos` com frases curtas e objetivas, sempre com números do próprio mês:

- `resultado_conclusao`: 4 leituras, uma por frente (título com o número principal + uma linha de explicação) e `resultado_resumo`.
- `composicao_conclusao`: 4 leituras (margem, custo dos serviços, estrutura e impostos, frente de menor margem) e `composicao_resumo`.
- `swot`: 4 itens por quadrante, todos baseados nos dados.
- `melhorias`: 3 ou 6 ações, cada uma com título e 1 a 2 linhas.

Se `resultado_conclusao` ou `composicao_conclusao` ficarem vazios, o script gera uma versão automática a partir dos números.

Recomendações tributárias, jurídicas ou trabalhistas devem ser apresentadas como "avaliar com a contabilidade/assessoria", nunca como recomendação fechada.

## Passo 4: gerar

```bash
python scripts/gerar_apresentacao.py --dados dados.json --saida resultado.pptx \
    [--template template.pptx] [--logo logo.png]
```

- O script remove os slides que vierem no template e usa os layouts dele ("Somente Título"/"Title Only" para conteúdo e "Slide de Título"/"Title Slide" para a capa).
- Com `--logo`, a logo vai para o layout de conteúdo (canto superior esquerdo) e o título é deslocado para o lado dela.
- Se o template tiver decoração em uma lateral, ajuste `layout.x_min` e `layout.x_max` (polegadas) para manter o conteúdo na área livre.
- Cores em `layout.cores` (hex sem #): `primaria`, `escura`, `positivo`, `alerta`, `negativo`, `texto_secundario`, `card`.

Dependências: `python-pptx`, `lxml`, `Pillow` (`pip install python-pptx pillow`).

## Passo 5: revisar

1. Abrir/renderizar o `.pptx` e conferir: títulos em uma linha, rótulos de gráfico sem cortar, tabelas sem quebra de valores, nada sobre a decoração do template.
2. Conferir os totais impressos pelo script (receita, despesa, lucro e margem) contra o balancete.
3. Entregar com um resumo curto: números-chave do mês e pontos a confirmar (divergências, dados assumidos).

## Estrutura gerada

1. Capa
2. Resultado: introdução (acumulado, média, mês de referência, peso da maior frente)
3. Balancete (1 ou mais slides, tabelas por grupo + totais)
4. Faturamento por frente (linha Jan a M com valor e variação % mês a mês)
5. Ticket médio da receita (receita da frente ÷ pacientes)
6. Resultado: conclusão
7. Composição: introdução (receita, despesa, lucro)
8. Sintético: barras (se `sintetico` informado)
9. Analítico: um slide por grupo de despesa, todas as contas, % sobre a receita
10. Curva ABC das despesas (classes A até 80%, B até 95%, C restante) + tabela de contas
11. Ticket médio por paciente (se `ticket_custo` informado)
12. DRE: barras em cascata
13. Composição: conclusão
14. Análise SWOT (se informada)
15. Pontos de melhoria (se informados)

## Regras de estilo

- Percentuais com 2 casas decimais e vírgula; valores em R$ no padrão brasileiro.
- Não citar fonte nos slides; rodapés só com notas de leitura.
- Não usar o caractere travessão (em dash) nos textos.
- Gráficos sempre nativos (editáveis no PowerPoint); sem pizza e sem treemap.
