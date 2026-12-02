# Formato do dados.json

Todos os valores em reais (número, sem formatação). Meses de 1 a 12.

```json
{
  "empresa": "Clínica Exemplo",
  "ano": 2026,
  "mes_referencia": 9,
  "titulo": "Resultado 2026",                       // opcional
  "subtitulo": "Faturamento ... | Janeiro a Setembro", // opcional
  "receita_total": 265500.00,                        // opcional, usado para conferência

  "layout": {
    "x_min": 0.74,          // margem esquerda do conteúdo (polegadas)
    "x_max": 12.6,          // limite direito do conteúdo (use menos se o template tiver decoração à direita)
    "fonte": null,          // opcional: força uma fonte nos textos criados
    "logo": null,           // opcional: caminho da logo (ou use --logo)
    "cores": {"primaria": "2E83C3", "escura": "2C3C43", "positivo": "2E946B",
               "alerta": "E09F3E", "negativo": "C0392B", "texto_secundario": "6B7B82", "card": "EEF6FB"}
  },

  "frentes": [
    {
      "nome": "Convênio Alfa",
      "descricao": "Atendimento domiciliar Convênio Alfa",   // opcional (subtítulo do slide)
      "faturamento_mensal": [350000, 290000, ...],           // Jan até mes_referencia
      "receita_mes": 200470.00,                              // receita do mês no balancete
      "pacientes": 18                                        // opcional (ticket médio da receita)
    }
  ],

  "despesas": {
    "grupos": [
      {
        "nome": "Despesa Administrativa",
        "nome_curto": "Administrativa",     // título do slide analítico
        "cor": "escura",                    // chave de layout.cores
        "total": 56977.20,                  // opcional, conferência
        "contas": [{"nome": "Equipe administrativa", "valor": 59220.00}]
      }
    ]
  },

  "sintetico": [                            // opcional: contas agrupadas para o slide Sintético
    {"grupo": "Despesa Administrativa", "nome": "Estrutura do escritório", "valor": 8610.00}
  ],

  "dre": {"deducoes": 53760.00, "csp": 130200.00, "despesas_operacionais": 62000.00,
          "depreciacao": 0, "resultado_financeiro": 0},           // opcional

  "ticket_custo": {                                               // opcional
    "titulo": "Ticket médio por paciente ID",
    "rotulo_base": "pacientes ID",
    "base_pacientes": 45,
    "categorias": [{"nome": "Medicamento", "valor": 3444.00}],
    "base_por_frente": [{"nome": "Convênio Alfa", "pacientes": 9}]
  },

  "textos": {                                                     // opcional
    "intro_resultado": "frase única",
    "resultado_conclusao": [{"titulo": "Convênio Alfa: -39,69% no ano", "texto": "uma linha"}],
    "resultado_resumo": "uma frase",
    "intro_composicao": "frase única",
    "composicao_conclusao": [{"titulo": "Margem de 3,21%", "texto": "uma linha"}],
    "composicao_resumo": "uma frase",
    "nota_sintetico": "o que entrou em cada agrupamento",
    "swot": {"forcas": [], "fraquezas": [], "oportunidades": [], "ameacas": [], "subtitulo": "opcional"},
    "melhorias": [{"titulo": "Diversificar a receita", "texto": "1 a 2 linhas"}]
  }
}
```

Os comentários `//` acima são só explicativos: o arquivo real deve ser JSON válido (sem comentários).

## Cálculos feitos pelo script

| Indicador | Fórmula |
|---|---|
| Receita do mês | soma de `receita_mes` das frentes |
| Despesa do mês | soma de todas as contas |
| Lucro / margem | receita - despesa; lucro ÷ receita |
| Variação mês a mês | (mês - mês anterior) ÷ mês anterior; "início" quando o anterior é zero |
| Ticket médio da receita | `receita_mes` ÷ `pacientes` |
| Curva ABC | contas ordenadas; classe A se o acumulado anterior < 80%, B se < 95%, C restante |
| Ticket por paciente | valor da categoria ÷ `base_pacientes` |
| DRE | Receita Bruta, Receita Líquida (- deduções), Lucro Bruto (- CSP), Lucro Líquido (- despesas operacionais - outros) |
