# Raio-X da Carteira

Painel para analisar uma carteira de investimentos brasileira a partir dos extratos da **Área do Investidor da B3**. Ele mostra:

- a evolução do patrimônio e do dinheiro colocado;
- a rentabilidade **ponderada pelo dinheiro** (TIR/MWR) e **por cotas** (TWR);
- a comparação com CDI, Selic, IPCA, IFIX, Ibovespa, dólar e S&P 500 em reais, com os mesmos aportes e resgates nas mesmas datas;
- o resultado por ativo e por classe (preço médio, lucro ou prejuízo em cada venda, proventos);
- a posição atual.

O painel é um único `index.html`. Os dados não vão para nenhum servidor: você abre o seu `carteira.json`, ele é lido no navegador e fica guardado só ali (IndexedDB), com histórico de versões.

## Uso rápido

1. Abra `index.html` no navegador (é preciso internet para carregar a biblioteca de gráficos).
2. Clique em **Abrir carteira.json**. Sem arquivo, o painel mostra dados de exemplo inventados.

## Gerar o `carteira.json`

`scripts/build.py` monta o arquivo a partir dos extratos da B3 e de séries de mercado. Requer Python 3 e `openpyxl`.

```
b3-raw/
  movimentacao-AAAA-MM-DD-*.xlsx   # Extratos > Movimentação (Excel), período completo
  posicao-AAAA-MM-DD-*.xlsx        # Minha carteira > Posição (Excel)
mercado/
  precos-yahoo-*.json              # {"PETR4.SA": {"t": [unix...], "c": [fechamento...], "ev": {"splits": {...}}}, "^BVSP": ..., "^GSPC": ...}
  PrecoTaxaTesouroDireto.csv       # Tesouro Transparente (preços e taxas históricos)
  bcb-mensal.json                  # {"meses": ["2019-10", ...], "CDI_indice": [...], "SELIC_indice": [...], "IPCA_indice": [...], "PTAX": [...]}
  ifix-b3-mensal.json              # {"pontos": [["2019-10-31", 2791.98], ...]}  (opcional; sem ele usa XFIX11)
manual/
  ajustes.json                     # opcional, veja abaixo
```

Depois rode:

```bash
python3 scripts/build.py
```

O script gera, em `dados/`:

- `carteira.json`: o arquivo que o painel lê;
- `operacoes.csv`;
- `patrimonio_mensal.csv`;
- `conferencia.txt`: confere as quantidades com a posição da B3 e lista as estimativas.

As séries de mercado são públicas:

- preços de ações e FIIs: endpoint de gráficos do Yahoo Finance;
- CDI, Selic, PTAX e IPCA: Banco Central, SGS séries 12, 11, 1 e 433;
- preços do Tesouro Direto: Tesouro Transparente;
- IFIX: estatísticas de índices da B3.

### `manual/ajustes.json`

Eventos que a B3 registra sem contrapartida e precisam de ajuste manual:

```json
{
  "ignorar_creditos": [["2024-01-08", "ABCD11"]],
  "incorporacoes": [["2024-11-08", "NOVO11", "VELHO11"]],
  "saidas_reais": {"CDBXXXX": ["2024-05-10", 1000.0]},
  "congelar_rendimento_em": {"CDBXXXX": "2024-03-01"},
  "valor_cota_entrada": {"1234567FII": 100},
  "nomes": {"1234567FII": "ABCD11"},
  "data_base": "2024-12-31"
}
```

- `ignorar_creditos`: créditos que só convertem recibos ou subscrições já contados em outro lançamento.
- `incorporacoes`: o ativo novo recebe a posição e o custo do antigo.
- `saidas_reais`: valor bruto recebido fora da B3 (por exemplo, pagamento do FGC).
- `congelar_rendimento_em`: data em que um título parou de render.
- `valor_cota_entrada`: valor por cota na entrada de fundos fechados sem registro de aplicação.
- `nomes`: nome de exibição para códigos de balcão.

## Como os números são calculados

- **Patrimônio mensal:** quantidade × preço no fim de cada mês. CDB, LCA e fundos fechados são interpolados entre a aplicação e o resgate, ou entre a aplicação e o valor atual da B3.
- **Fluxos:**
  - compras e aplicações contam como entrada;
  - vendas, resgates e vencimentos contam como saída;
  - proventos também contam como saída, porque caem na conta da corretora e deixam de estar investidos.
- **TIR (MWR):** taxa anual que iguala os fluxos ao patrimônio final. **TWR:** produto dos retornos mensais (método de cotas).
- **Comparação com índices:** cada índice recebe os mesmos fluxos, nas mesmas datas.
- **Resultado por ativo:** preço médio, resultado realizado nas vendas, proventos e, para o que ainda está na carteira, o resultado se vendesse hoje.

## Limitações

- A avaliação é mensal, e os fluxos de cada mês são agrupados no fim do mês.
- Ativos sem histórico de preço usam o último preço negociado.
- Saídas que a B3 registra sem valor são estimadas pelo CDI, a menos que `saidas_reais` informe o valor.
- Fundos de investimento comuns, previdência e cripto não aparecem na B3.
