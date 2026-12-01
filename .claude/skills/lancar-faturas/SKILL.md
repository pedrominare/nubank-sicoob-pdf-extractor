---
name: lancar-faturas
description: Lança na planilha CONTAS-PB.xlsx (aba DESPESAS) os lançamentos das faturas de cartão de um mês (Nubank, Sicoob, Santander, PicPay) que estão em faturas-pagas/<ano>/<mes>. Use quando o Pedro pedir para varrer/lançar/alimentar a planilha com as faturas do mês, ou rodar o fechamento mensal de cartões.
---

<!-- BEGIN skill lancar-faturas -->
# Lançar faturas do mês na planilha

Fluxo mensal: extrair os PDFs de `faturas-pagas/<ano>/<mes>/`, conferir os totais com as faturas e gravar em
`G:\Meu Drive\Documentos\CONTAS-PB.xlsx`, aba `DESPESAS`.
Argumento esperado: o mês/pasta (ex.: `2027/janeiro`). Se não vier, pergunte.

## Colunas da DESPESAS
`DESCRICAO | VALOR | TIPOS | FORMA_PGTO | REFERENCIA`
- **TIPOS fica em branco.** O Pedro classifica; nunca preencha.
- REFERENCIA = último dia do mês da pasta (`dezembro` -> 31/12).
- FORMA_PGTO: `CREDITO PICPAY`, `CREDITO SANTANDER`, `CREDITO SICOOB` e `CREDITO NUBANK`.
- Ordem dos blocos: PicPay, Santander, Sicoob, Nubank. Os débitos (DEBITO NUBANK/SICOOB) o Pedro lança à mão.

## Regras por banco
- **Nubank:** entram todas as transações de todos os cartões, inclusive o 8162 (bloco "Compras de Carmem"), com a
  descrição crua (`•••• 0539 ...`). O bloco "Pagamentos e Financiamentos" não entra. Estornos e "IOF de volta"
  entram **negativos**.
- **Sicoob:** entram os gastos e os encargos (anuidade, desconto da anuidade, proteção perda/roubo, IOF).
  SALDO ANTERIOR e PAGAMENTO-BOLETO não entram.
- **Santander:** em geral é um único lançamento, a parcela `MP*DECOMOBILIDF NN/12`, que o Pedro chama de
  `MESA NN/12` (o script renomeia sozinho). O pagamento de fatura (valor negativo) não entra.
- **PicPay:** não tem extrator. Leia o PDF (blocos "Picpay Card" / "Picpay Card final XXXX"; "PAGAMENTO DE
  FATURA" não entra) e passe cada item com `--extra`. **Atenção:** o arquivo `PicPay_Fatura_MMAAAA` costuma
  ser de vencimento do mês anterior. Confira se esses itens já estão no bloco do mês anterior e pergunte ao
  Pedro antes de lançar de novo (em 12/2026 só a anuidade estava faltando).

## Passo a passo
Rode no repo `P:\github\nubank-sicoob-pdf-extractor` com `PYTHONIOENCODING=utf-8` e `.venv/Scripts/python.exe`.

1. **Simulação:**
   ```
   .venv/Scripts/python.exe .claude/skills/lancar-faturas/alimentar_planilha.py faturas-pagas/<ano>/<mes> \
       --extra "DESC;VALOR;CREDITO PICPAY"
   ```
2. **Conciliação: obrigatória antes de gravar.** Compare o total por cartão impresso com o PDF:
   - Nubank: soma = "Total de compras de todos os cartões" + "IOF de compras internacionais" + "Outros
     lançamentos" (página "RESUMO DA FATURA ATUAL"). Para conferir: Fatura anterior − Pagamento recebido + soma
     = Total a pagar.
   - Sicoob: soma = "Total da Fatura" quando houver pagamento integral da anterior (gastos `TOTAL` + encargos).
   - Santander: soma = "Total Despesas/Débitos no Brasil" (+ Exterior).
   - PicPay: confira os `--extra` com os itens do PDF.
   Se algo não bater, **não grave**. Investigue o extrator (`src/extractor.py`), corrija e rode de novo.
3. **Gravar:** repita o comando com `--gravar`. O script:
   - recusa se já houver linhas com essa REFERENCIA (evita lançamento duplicado);
   - avisa quando a maioria das linhas de um cartão é igual às de meses recentes (fatura já lançada?);
   - começa na primeira linha sem DESCRICAO/VALOR (sobrescreve as linhas-modelo que só têm TIPOS/FORMA/REF,
     limpando TIPOS);
   - copia o estilo da última linha preenchida;
   - faz backup em `faturas-pagas/<ano>/<mes>/CONTAS-PB.backup-<data>.xlsx` antes de salvar.
4. **Verificação:** releia a planilha com openpyxl (primeira e última linha gravadas, REFERENCIA e formato) e
   reporte: intervalo de linhas, total por cartão vs fatura, o que ficou de fora e por quê.

## Cuidados
- Se o Excel estiver com a planilha aberta (`~$CONTAS-PB.xlsx` em `G:\Meu Drive\Documentos\`), peça para fechar.
- Nunca altere linhas de meses anteriores sem pedido explícito. Só aponte problemas (ex.: estornos positivos
  lançados antes da correção do sinal "−", nas linhas 4518, 4720, 4974, 5212, 5236 e 5260).
- `faturas-pagas/` contém dados financeiros: nunca commitar.
<!-- END skill lancar-faturas -->
