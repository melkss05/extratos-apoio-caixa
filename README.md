# Padronização de extratos para apoio à caixa financeira

Desenvolvi esta rotina para organizar os extratos usados na conferência de recebimentos. Cada banco apresenta datas, históricos e valores de uma forma diferente. O [script em Python](extratos.py) reúne as movimentações em **um único arquivo Excel, com uma aba por origem**, para facilitar a consulta durante a baixa.

A equipe usa o consolidado para conferir os lançamentos. A baixa dos títulos continua a cargo da equipe.

## Tratamento por origem

| Arquivo de entrada | Tratamento |
|---|---|
| Extrato_Itau.xlsx | Localiza o cabeçalho, separa os valores pelo sinal e padroniza históricos de PIX. |
| Extrato_Santander.xlsx | Localiza as colunas de crédito e débito e trata as datas. A coluna Saldo mostra o líquido do lançamento. |
| Extrato_BB.xlsx | Usa os indicadores C e D e distingue linhas de saldo de movimentações. |
| Extrato_USD.xlsx | Trata operações em dólares e identifica saldos. Não há conversão cambial. |

A tabela DE-PARA relaciona os históricos a descrições e classificações. O openpyxl aplica a formatação ao arquivo final.

## Execução

Crie a pasta `Extratos` ao lado do script e inclua os arquivos nos formatos esperados pelo código. A planilha `base_depara.xlsx` usa as colunas A–B para Itaú, E–F para Santander, I–K para BB e N–O para USD. Os dados bancários e a tabela interna não estão publicados.

```bash
python -m pip install -r requirements.txt
python extratos.py
```

O resultado fica em `Extratos/Consolidado/Extratos_Consolidados.xlsx`. Confira as mensagens de processamento e as abas geradas antes de usar o arquivo. Uma entrada com erro pode ficar de fora do consolidado.

Os nomes de contrapartes e caminhos internos foram substituídos na versão de portfólio.
