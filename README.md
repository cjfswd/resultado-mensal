# Resultado Mensal

Plugin para Claude que gera a **apresentação mensal de resultado financeiro** em PowerPoint (.pptx) a partir do balancete do mês.

## O que faz

- **Entrada de dados**: você anexa o balancete, a planilha de faturamento e, se quiser, a contagem de pacientes/clientes. Claude organiza tudo num `dados.json`.
- **Entrada de layout**: você anexa o template `.pptx` da sua empresa e a logo (opcionais).
- **Saída**: um `.pptx` com gráficos nativos e editáveis: faturamento mensal por frente com variação % mês a mês, balancete, analítico por grupo de despesa, curva ABC, ticket médio da receita e de custo por paciente, DRE em cascata, introduções, conclusões, análise SWOT e pontos de melhoria.

## Estrutura do repositório

- `plugin/`: o plugin (skill, especificação dos slides, formato dos dados e exemplo fictício).
- `ferramentas/gerar_apresentacao.py`: gerador opcional em Python que produz o mesmo deck direto do `dados.json`, para uso fora do Claude ou para resultados idênticos todo mês.

## Instalação

No Claude Code:

```
/plugin marketplace add cjfswd/resultado-mensal
/plugin install resultado-mensal@resultado-mensal
```

No claude.ai, depois de aprovado no diretório: procure "Resultado Mensal" na lista de plugins. Também dá para compactar a pasta `plugin/skills/apresentacao-resultado-mensal` em ZIP e enviar em Customize > Skills > Upload a skill.

## Como usar

> Monte a apresentação de resultado de setembro. Segue o balancete, a planilha de faturamento e o template da empresa.

Claude pede o que faltar, confere os totais e entrega o arquivo.

## Gerador opcional

```bash
pip install python-pptx pillow
python ferramentas/gerar_apresentacao.py \
  --dados plugin/skills/apresentacao-resultado-mensal/examples/dados-exemplo.json \
  --saida exemplo.pptx [--template template.pptx] [--logo logo.png]
```

## Privacidade

O plugin não envia dados para nenhum serviço externo. O exemplo incluído usa uma empresa e números fictícios.

## Licença

MIT
