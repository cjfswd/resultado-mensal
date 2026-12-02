# Resultado Mensal

Plugin para Claude que gera a **apresentação mensal de resultado financeiro** em PowerPoint (.pptx) a partir do balancete do mês.

## O que faz

- **Entrada de dados**: você anexa o balancete, a planilha de faturamento e, se quiser, a contagem de pacientes/clientes. Claude organiza tudo num `dados.json`.
- **Entrada de layout**: você anexa o template `.pptx` da sua empresa e a logo (opcionais).
- **Saída**: um `.pptx` com gráficos nativos e editáveis:
  - faturamento mensal por frente de receita, com variação % mês a mês;
  - balancete em tabelas;
  - analítico por grupo de despesa;
  - curva ABC das despesas;
  - ticket médio da receita e ticket de custo por paciente;
  - DRE em cascata;
  - introduções, conclusões, análise SWOT e pontos de melhoria.

## Instalação

No Claude Code:

```
/plugin install resultado-mensal --marketplace cjfswd/resultado-mensal
```

No claude.ai, depois de aprovado na loja: procure "Resultado Mensal" no diretório de plugins. Também dá para baixar só a skill (pasta `skills/apresentacao-resultado-mensal`) compactada em ZIP e enviar em Customize > Skills > Upload a skill.

## Como usar

Depois de instalar, peça algo como:

> Monte a apresentação de resultado de setembro. Segue o balancete, a planilha de faturamento e o template da empresa.

Claude vai pedir o que faltar, conferir os totais e entregar o arquivo.

## Uso direto do script

```bash
pip install python-pptx pillow
python skills/apresentacao-resultado-mensal/scripts/gerar_apresentacao.py \
  --dados skills/apresentacao-resultado-mensal/examples/dados-exemplo.json \
  --saida exemplo.pptx [--template template.pptx] [--logo logo.png]
```

O formato completo do arquivo de dados está em `skills/apresentacao-resultado-mensal/references/schema-dados.md`.

## Privacidade

O plugin não envia dados para nenhum serviço externo. Todo o processamento acontece localmente no ambiente do Claude. O exemplo incluído usa uma empresa e números fictícios.

## Licença

MIT
