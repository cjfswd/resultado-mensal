# Resultado Mensal

Skill para Claude que gera a apresentação mensal de resultado financeiro em PowerPoint (.pptx) a partir do balancete do mês e de um template de layout opcional.

- Entrada de dados: balancete, faturamento mensal por frente e, se houver, pacientes/clientes e custos por paciente.
- Entrada de layout: template .pptx e logo (opcionais).
- Saída: .pptx com faturamento por frente (variação % mês a mês), balancete, analítico, curva ABC, tickets médios, DRE, SWOT e pontos de melhoria, com gráficos nativos e editáveis.

Instalação no Claude Code:

```
/plugin install resultado-mensal --marketplace cjfswd/resultado-mensal
```

Peça, por exemplo: "Monte a apresentação de resultado de setembro com este balancete e este template."

O plugin não envia dados para serviços externos. O exemplo incluído usa uma empresa e números fictícios.

Licença: MIT
