# BEGIN lancar-faturas: alimenta CONTAS-PB.xlsx (aba DESPESAS) com as faturas de um mes
"""
Uso:
  python alimentar_planilha.py <pasta_do_mes> [--ref AAAA-MM-DD] [--xlsx CAMINHO]
                               [--extra "DESC;VALOR;FORMA_PGTO"]... [--gravar]

Sem --gravar roda em modo simulacao (dry-run): mostra as linhas e os totais por cartao.
Regras (combinadas com o Pedro):
  - REFERENCIA = ultimo dia do mes da pasta (ex.: .../2026/dezembro -> 2026-12-31).
  - TIPOS fica em branco (o Pedro classifica).
  - Ordem dos blocos: PicPay (via --extra), Santander, Sicoob, Nubank.
  - Santander: so valores positivos (ignora "PAGAMENTO DE FATURA").
  - Sicoob: gastos + encargos (anuidade, desconto, protecao, IOF); ignora SALDO ANTERIOR e PAGAMENTO.
  - Nubank: todas as transacoes (todos os cartoes), sem o bloco de pagamentos.
  - PicPay: sem extrator; lancamentos entram via --extra.
"""
from __future__ import annotations

import argparse
import calendar
import copy
import datetime as dt
import shutil
import sys
from collections import defaultdict
from pathlib import Path

REPO = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(REPO))

import openpyxl  # noqa: E402

from src.extractor import (  # noqa: E402
    NubankTransactionsExtractor,
    SantanderCardStatementExtractor,
    SicoobCardStatementExtractor,
    detect_bank,
)

XLSX_PADRAO = r"G:\Meu Drive\Documentos\CONTAS-PB.xlsx"
ABA = "DESPESAS"
MESES = {
    "janeiro": 1, "fevereiro": 2, "marco": 3, "março": 3, "abril": 4, "maio": 5, "junho": 6,
    "julho": 7, "agosto": 8, "setembro": 9, "outubro": 10, "novembro": 11, "dezembro": 12,
}
# nomes que o Pedro usa no lugar da descricao crua da fatura
RENOMEAR = {"MP*DECOMOBILIDF": "MESA"}
ORDEM = ["CREDITO PICPAY", "CREDITO SANTANDER", "CREDITO SICOOB", "CREDITO NUBANK"]

valor = NubankTransactionsExtractor._parse_brl_string_to_float


def ref_da_pasta(pasta: Path) -> dt.datetime:
    mes = MESES[pasta.name.lower()]
    ano = int(pasta.parent.name)
    return dt.datetime(ano, mes, calendar.monthrange(ano, mes)[1])


def renomear(desc: str) -> str:
    for de, para in RENOMEAR.items():
        desc = desc.replace(de, para)
    return desc


def extrair(pdf: Path, ano: int) -> list[tuple[str, float, str]]:
    nome = pdf.name.lower()
    if "picpay" in nome:
        print(f"  [aviso] {pdf.name}: PicPay sem extrator -> use --extra")
        return []
    banco = detect_bank(pdf)
    linhas: list[tuple[str, float, str]] = []
    if banco == "santander":
        r = SantanderCardStatementExtractor(ano).extract(pdf)
        for t in r.transacoes:
            v = valor(t.valor)
            if v and v > 0:
                linhas.append((renomear(t.descricao), v, "CREDITO SANTANDER"))
    elif banco == "sicoob":
        r = SicoobCardStatementExtractor(ano).extract(pdf)
        for t in r.transacoes:
            linhas.append((t.descricao, valor(t.valor), "CREDITO SICOOB"))
        for t in r.pagamentos_e_financiamentos:
            if t.descricao.startswith(("SALDO ANTERIOR", "PAGAMENTO")):
                continue
            linhas.append((t.descricao, valor(t.valor), "CREDITO SICOOB"))
    else:
        r = NubankTransactionsExtractor(ano, holder_name=None).extract(pdf)
        for t in r.transacoes:
            linhas.append((t.descricao, valor(t.valor), "CREDITO NUBANK"))
    sem_valor = [l for l in linhas if l[1] is None]
    if sem_valor:
        raise SystemExit(f"{pdf.name}: linhas sem valor, revisar extrator: {sem_valor}")
    print(f"  {pdf.name}: {banco}, {len(linhas)} linhas")
    return linhas


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("pasta")
    ap.add_argument("--ref", help="AAAA-MM-DD (default: ultimo dia do mes da pasta)")
    ap.add_argument("--xlsx", default=XLSX_PADRAO)
    ap.add_argument("--extra", action="append", default=[], help='"DESC;VALOR;FORMA_PGTO"')
    ap.add_argument("--gravar", action="store_true")
    a = ap.parse_args()

    pasta = Path(a.pasta).resolve()
    ref = dt.datetime.fromisoformat(a.ref) if a.ref else ref_da_pasta(pasta)
    print(f"Pasta: {pasta}\nREFERENCIA: {ref.date()}")

    linhas: list[tuple[str, float, str]] = []
    for e in a.extra:
        d, v, f = (x.strip() for x in e.split(";"))
        linhas.append((d, float(v.replace(",", ".")), f.upper()))
    for pdf in sorted(p for p in pasta.iterdir() if p.suffix.lower() == ".pdf"):
        linhas += extrair(pdf, ref.year)
    linhas.sort(key=lambda l: ORDEM.index(l[2]) if l[2] in ORDEM else len(ORDEM))

    wb = openpyxl.load_workbook(a.xlsx)
    ws = wb[ABA]

    # trava contra lancamento duplicado: ja existe algo com esta REFERENCIA e descricao?
    ja = [r for r in range(2, ws.max_row + 1)
          if ws.cell(r, 5).value == ref and ws.cell(r, 1).value not in (None, "")]
    if ja:
        raise SystemExit(f"Ja existem {len(ja)} linhas com REFERENCIA {ref.date()} "
                         f"(linhas {ja[0]}..{ja[-1]}). Nada gravado.")

    # aviso por cartao: se a maioria das linhas (desc+valor) ja existe nos meses recentes,
    # provavelmente a fatura ja foi lancada (ex.: PicPay de novembro na pasta de dezembro).
    # Recorrentes (Netflix etc.) repetem todo mes, por isso o aviso e por proporcao.
    anteriores = {(str(ws.cell(r, 1).value).strip().upper(), ws.cell(r, 2).value)
                  for r in range(max(2, ws.max_row - 800), ws.max_row + 1)
                  if ws.cell(r, 1).value}
    por_cartao: dict[str, list[bool]] = defaultdict(list)
    for d, v, f in linhas:
        por_cartao[f].append((d.strip().upper(), round(v, 2)) in anteriores)
    for f, hits in por_cartao.items():
        if len(hits) >= 3 and sum(hits) / len(hits) > 0.5:
            print(f"  [aviso] {f}: {sum(hits)}/{len(hits)} linhas iguais a meses recentes "
                  f"- fatura ja lancada?")

    # primeira linha livre: ultima com DESCRICAO ou VALOR preenchidos + 1
    # (linhas "modelo" so com TIPOS/FORMA/REFERENCIA sao sobrescritas)
    ultima = max(r for r in range(2, ws.max_row + 1)
                 if ws.cell(r, 1).value not in (None, "") or ws.cell(r, 2).value is not None)
    inicio, modelo = ultima + 1, ultima

    tot: dict[str, float] = defaultdict(float)
    for i, (d, v, f) in enumerate(linhas):
        r = inicio + i
        tot[f] += v
        if a.gravar:
            for c, val in zip(range(1, 6), (d, round(v, 2), None, f, ref)):
                cel = ws.cell(r, c)
                cel.value = val
                cel._style = copy.copy(ws.cell(modelo, c)._style)
        else:
            print(f"{r}\t{f}\t{v:>10.2f}\t{d}")

    print(f"\n{len(linhas)} linhas: {inicio} -> {inicio + len(linhas) - 1}")
    for f in sorted(tot, key=lambda k: ORDEM.index(k) if k in ORDEM else 99):
        print(f"  {f:<20} R$ {tot[f]:>12,.2f}")

    if a.gravar:
        bkp = pasta / f"CONTAS-PB.backup-{dt.date.today().isoformat()}.xlsx"
        shutil.copy2(a.xlsx, bkp)
        print(f"Backup: {bkp}")
        wb.save(a.xlsx)
        print(f"Gravado em {a.xlsx}")
    else:
        print("(simulacao - use --gravar para salvar)")


if __name__ == "__main__":
    main()
# END lancar-faturas
