# nubank-gastos

Organizador financeiro local para extratos da **Nubank**. Lê os CSVs da conta e da fatura do cartão, separa o que é gasto seu do que é de outra pessoa, categoriza tudo e gera uma planilha Excel e um resumo semanal com orçamento, fatura e parcelas futuras.

Tudo roda no seu computador. Nenhum dado bancário sai da sua máquina, e você não precisa dar senha do banco para nenhum app.

> *English:* a local, privacy-first tool that turns Nubank (Brazil) account and credit-card CSV exports into a categorized Excel workbook and a weekly budget report. Rules are plain CSV files, so you can adapt the classification without writing code.

## O que ele faz

- Junta vários extratos (conta e cartão) e **descarta duplicatas**, mesmo com períodos sobrepostos.
- Classifica cada lançamento por **dono**: seu, de terceiros (ex.: compra de um familiar no seu cartão), repasse, amigo, renda ou interno (pagamento de fatura, caixinhas).
- **Aprende** com você: o que você marca à mão na planilha vira regra para as próximas vezes.
- Categoriza por texto da descrição (Alimentação, Transporte, Mercado...) com regras editáveis.
- Gera um JSON com a semana, o mês, o ritmo de gasto, o orçamento (com alerta a partir de 80%), a sua parte da fatura e as parcelas que ainda vêm.

## Instalação

Precisa de Python 3.10 ou mais novo.

```
git clone https://github.com/peypey00-lab/nubank-gastos.git
cd nubank-gastos
pip install -r requirements.txt
```

## Teste rápido com dados fictícios

```
cp exemplos/*.csv entrada/
python gastos.py
python avaliacao.py --fim 2026-12-15
```

Abra `Gastos_Nubank.xlsx`: as linhas amarelas são as que o script não soube classificar.

## Uso no dia a dia

1. No app da Nubank, peça o extrato da conta (CSV) e o da fatura (CSV). Eles chegam por e-mail.
2. Coloque os `.csv` em `entrada/`. Arquivo repetido não tem problema.
3. Rode `python gastos.py`.
4. Abra `Gastos_Nubank.xlsx`. Nas linhas amarelas (Dono "?"), escolha o dono na coluna F. Se quiser, troque a categoria na coluna H. Salve e feche.
5. Rode `python gastos.py` de novo: ele aprende as marcações.
6. Rode `python avaliacao.py` para gerar `painel/dados.json` com os números da semana.

Lançamentos copiados à mão (de um print do app, por exemplo) podem ir em `entrada/manual*.csv`, no formato do extrato da conta. Eles são descartados sozinhos quando o extrato oficial daquele dia chega.

## Donos

| Dono | Significado |
|---|---|
| Meu | gasto seu |
| Terceiro | compra de outra pessoa feita no seu cartão ou conta; fica fora dos seus gastos |
| Repasse | dinheiro de outra pessoa que só passa pela sua conta; não é renda nem gasto |
| Amigo | empréstimo a amigo (saída) ou devolução (entrada); o resumo mostra quem ainda deve |
| Renda | salário, 13º, renda extra |
| Interno | pagamento de fatura, caixinhas (RDB), transferência entre contas suas |

## Arquivos que você edita

- `regras.csv`: quem é o dono. `contem` = o texto aparece na descrição; `igual` = descrição exata. Dono `?` = sempre perguntar.
- `categorias.csv`: categoria por texto da descrição. A ordem importa: vale a primeira linha que casar (por isso `99 FOOD` vem antes de `FOOD`).
- `orcamento.csv`: orçamento por mês. `tipo` = `entrada`, `compromisso` ou `categoria` (com o mesmo nome usado em `categorias.csv`).
- `config.csv`: renda de referência, meta de reserva e quanto há na caixinha da fatura.

Os arquivos que vêm no repositório são exemplos: troque pelos seus.

## Privacidade

O `.gitignore` já impede que `entrada/`, a planilha gerada, `marcacoes.csv` e `painel/` sejam enviados ao Git. Se fizer um fork, confira antes de dar push que nenhum extrato real foi junto.

## Licença

MIT. Projeto independente, sem ligação com a Nubank.
