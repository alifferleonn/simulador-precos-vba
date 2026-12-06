# Simulador de Preços em Excel/VBA

Planilha com macros em VBA que calcula o **preço final de venda** a partir do custo do produto, para atingir o **lucro líquido desejado**. Considera frete, tarifa de importação, impostos e comissão.

Projeto pessoal que leva para o Excel a mesma regra de negócio de um simulador de preços web usado por uma equipe comercial.

## Como o cálculo funciona

```
Custo total  = (Custo + Frete) × (1 + Tarifa de importação)
Preço final  = Custo total ÷ (1 − Imposto − Comissão − Lucro líquido alvo)
Lucro líquido = Preço final × (1 − Imposto − Comissão) − Custo total
```

**Exemplo** (Produto A): custo R$ 100, frete R$ 8, tarifa 12%, imposto 18%, comissão 5%, lucro alvo 20%.

| Etapa | Valor |
|---|---|
| Custo total | R$ 120,96 |
| Preço final | R$ 212,21 |
| Lucro líquido | R$ 42,44 (20% do preço) |

## Macros

| Macro | O que faz |
|---|---|
| `CalcularPrecos` | Calcula preço final e lucro líquido de todos os produtos da aba **Produtos** e preenche a coluna Status. |
| `ImportarCSV` | Importa produtos de um arquivo CSV (separado por `;`) e recalcula. |
| `GerarRelatorio` | Cria a aba **Relatorio** com preço, lucro, margem líquida e total de lucro. |

### Validações
- Custo vazio ou não numérico: linha marcada como "Custo invalido".
- Imposto + comissão + lucro alvo somando 100% ou mais: linha marcada com erro, sem divisão por zero.

## Como usar

1. Baixe `Simulador_Precos.xlsm` e abra no Excel desktop (VBA não roda no Excel online).
2. Habilite as macros quando o Excel pedir.
3. Preencha as colunas A a G da aba **Produtos**.
4. Clique em **Calcular preços** (ou Alt+F8 e `CalcularPrecos`).
5. Para gerar o resumo, clique em **Gerar relatório**.

### Formato do CSV

```
Produto;Custo;Frete;Tarifa;Imposto;Comissao;LucroAlvo
Produto E;80;5;0,10;0,18;0,05;0,20
```

Percentuais em decimal (0,18 = 18%).

## Estrutura

```
Simulador_Precos.xlsm   Planilha com as macros
ModuloSimulador.bas     Código VBA (importável pelo editor: Alt+F11)
README.md
```

## Decisões técnicas

- Os números são lidos das células com uma função própria (`Num`), em vez de `Val()`. O `Val()` só entende ponto como decimal e zerava os percentuais num Excel em português (vírgula decimal).
- O preço é arredondado em duas casas, como num preço real de venda.

## Tecnologias

Excel, VBA

## Autor

Aliffer Leonn: [LinkedIn](https://linkedin.com/in/alifferleonn) · [GitHub](https://github.com/alifferleonn)
