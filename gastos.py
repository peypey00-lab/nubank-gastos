"""
Organiza os extratos CSV da Nubank (conta e cartão) numa planilha Excel,
separando o que é gasto seu do que é de outra pessoa, renda ou movimentação interna.

Uso:
    python gastos.py            -> lê entrada/*.csv e gera Gastos_Nubank.xlsx
    (depois de marcar os "?" no Excel, rode de novo: ele aprende as marcações)

Formatos aceitos:
    Fatura do cartão:  date,title,amount          (amount positivo = compra)
    Extrato da conta:  Data,Valor,Identificador,Descrição  (Valor negativo = saída)

Convenção de sinal na planilha: negativo = saiu dinheiro, positivo = entrou.
"""
import csv
import hashlib
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation

PASTA = Path(__file__).parent
ENTRADA = PASTA / "entrada"
REGRAS = PASTA / "regras.csv"
MARCACOES = PASTA / "marcacoes.csv"
CATEGORIAS = PASTA / "categorias.csv"
SAIDA = PASTA / "Gastos_Nubank.xlsx"

DONOS = ["Meu", "Terceiro", "Repasse", "Amigo", "Renda", "Interno", "?"]
# Meu         = gasto meu
# Terceiro    = compra de outra pessoa feita no meu cartão/conta (ex.: um familiar)
# Repasse     = dinheiro de outra pessoa que só passa pela minha conta. Não é renda nem gasto.
# Amigo       = empréstimo a amigo (saída) ou devolução (entrada)
# Renda       = salário, 13º, renda extra
# Interno     = pagamento de fatura, aplicação/resgate RDB: não conta (evita contar 2x)
# ?           = ainda não sei -> marcar no Excel

AMARELO = PatternFill("solid", fgColor="FFF2CC")
CINZA = PatternFill("solid", fgColor="EDEDED")


def ler_regras():
    regras = []
    if REGRAS.exists():
        with open(REGRAS, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f, delimiter=";"):
                if r.get("texto", "").strip():
                    regras.append((r["tipo"].strip(), r["texto"].strip().upper(), r["dono"].strip()))
    # regras "igual" (aprendidas) têm prioridade sobre "contem"
    regras.sort(key=lambda x: 0 if x[0] == "igual" else 1)
    return regras


def ler_marcacoes():
    m = {}
    if MARCACOES.exists():
        with open(MARCACOES, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f, delimiter=";"):
                m[r["id"]] = (r["dono"], r.get("obs", "") or "", r.get("categoria", "") or "")
    return m


def ler_categorias():
    cats = []
    if CATEGORIAS.exists():
        with open(CATEGORIAS, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f, delimiter=";"):
                if r.get("texto", "").strip():
                    cats.append((r["texto"].strip().upper(), r["categoria"].strip()))
    return cats


def categorizar(desc, cats):
    """Primeira regra de categorias.csv cujo texto aparece na descrição (a ordem importa)."""
    d = desc.upper()
    return next((c for t, c in cats if t in d), "Outros")


def tem_regra(desc, regras):
    """True se alguma regra casa com a descrição (inclusive regra com dono '?' = sempre perguntar)."""
    d = desc.upper()
    return any((t == "igual" and d == x) or (t == "contem" and x in d) for t, x, _ in regras)


def meio(l):
    """Crédito (cartão), Débito, Pix ou Conta (RDB, fatura, empréstimo...)."""
    if l["origem"] == "Cartão":
        return "Crédito"
    d = l["desc"].upper()
    if "DÉBITO" in d:
        return "Débito"
    if "PIX" in d:
        return "Pix"
    return "Conta"


def classificar(desc, regras):
    d = desc.upper()
    for tipo, texto, dono in regras:
        if (tipo == "igual" and d == texto) or (tipo == "contem" and texto in d):
            return dono
    return "?"


def num(s):
    """Aceita '53.10', '53,10', '- 27,00', '1.234,56'."""
    s = s.replace(" ", "").replace("R$", "")
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    return float(s)


def ler_csvs():
    linhas = []
    arquivos = sorted(ENTRADA.glob("*.csv"))
    if not arquivos:
        sys.exit(f"Nenhum CSV em {ENTRADA}. Coloque os arquivos da Nubank lá.")
    vistos = set()
    for arq in arquivos:
        with open(arq, encoding="utf-8-sig", newline="") as f:
            leitor = csv.DictReader(f)
            cab = [c.strip().lower() for c in (leitor.fieldnames or [])]
            ocorr = defaultdict(int)
            for r in leitor:
                r = {k.strip().lower(): (v or "").strip() for k, v in r.items() if k}
                if "title" in cab:  # fatura do cartão
                    data = datetime.strptime(r["date"], "%Y-%m-%d").date()
                    desc = r["title"]
                    valor = -num(r["amount"])
                    origem = "Cartão"
                    chave = f"C|{data}|{desc}|{valor}"
                    ocorr[chave] += 1
                    chave += f"|{ocorr[chave]}"
                elif "identificador" in cab:  # extrato da conta
                    data = datetime.strptime(r["data"], "%d/%m/%Y").date()
                    desc = r["descrição"] if "descrição" in r else r.get("descricao", "")
                    valor = num(r["valor"])
                    origem = "Conta (manual)" if arq.name.lower().startswith("manual") else "Conta"
                    chave = f"A|{r['identificador']}"
                else:
                    print(f"[aviso] formato desconhecido, pulei: {arq.name}")
                    break
                tid = hashlib.sha1(chave.encode()).hexdigest()[:12]
                if tid in vistos:  # mesmo lançamento em dois arquivos
                    continue
                vistos.add(tid)
                linhas.append({"id": tid, "data": data, "desc": desc, "valor": valor,
                               "origem": origem, "arquivo": arq.name})
    # Lançamento manual (manual*.csv, tirado de print do app) só vale enquanto não
    # existe extrato oficial daquele dia; quando o oficial chega, o manual é descartado.
    dias_oficiais = {l["data"] for l in linhas if l["origem"] == "Conta"}
    antes = len(linhas)
    linhas = [l for l in linhas if not (l["origem"] == "Conta (manual)" and l["data"] in dias_oficiais)]
    if len(linhas) < antes:
        print(f"Descartei {antes - len(linhas)} lançamento(s) manual(is): o extrato oficial já cobre esses dias.")
    linhas.sort(key=lambda x: (x["data"], x["origem"]))
    return linhas


def aprender_da_planilha(regras_atuais):
    """Lê o xlsx anterior: guarda marcação por linha e aprende regras por descrição."""
    if not SAIDA.exists():
        return 0, 0
    wb = load_workbook(SAIDA, data_only=True)
    if "Lançamentos" not in wb.sheetnames:
        return 0, 0
    ws = wb["Lançamentos"]
    cab = [c.value for c in ws[1]]
    i = {n: cab.index(n) for n in ("ID", "Descrição", "Dono", "Obs")}
    ic = cab.index("Categoria") if "Categoria" in cab else None
    cats = ler_categorias()
    marc = ler_marcacoes()
    por_desc = defaultdict(set)
    novas_marc = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        tid, desc, dono, obs = row[i["ID"]], row[i["Descrição"]], row[i["Dono"]], row[i["Obs"]] or ""
        if not tid or dono not in DONOS:
            continue
        cat = (row[ic] or "") if ic is not None else ""
        # compara com a categoria que o script escreveu (coluna oculta CatAuto), não com a regra de hoje
        cat_auto = row[cab.index("CatAuto")] if "CatAuto" in cab else categorizar(desc, cats)
        cat_antiga = marc.get(tid, ("", "", ""))[2]
        cat_manual = cat if cat and (cat != cat_auto or cat == cat_antiga) else ""
        auto = classificar(desc, regras_atuais)
        if (dono != "?" and (dono != auto or tid in marc)) or cat_manual:
            novo = (dono, obs, cat_manual)
            if marc.get(tid) != novo:
                novas_marc += 1
            marc[tid] = novo
        if dono != "?":
            por_desc[desc.upper()].add(dono)
    with open(MARCACOES, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["id", "dono", "obs", "categoria"])
        for k, (d, o, c) in marc.items():
            w.writerow([k, d, o, c])
    # aprende regra "igual" só quando a descrição sempre recebeu o mesmo dono
    existentes = {(t, x) for t, x, _ in regras_atuais}
    novas_regras = []
    for desc, donos in por_desc.items():
        if len(donos) == 1 and ("igual", desc) not in existentes and not tem_regra(desc, regras_atuais):
            novas_regras.append(("igual", desc, donos.pop()))
    if novas_regras:
        with open(REGRAS, "a", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            for t, x, d in novas_regras:
                w.writerow([t, x, d])
    return novas_marc, len(novas_regras)


def gerar(linhas, regras, marc):
    wb = Workbook()
    ws = wb.active
    ws.title = "Lançamentos"
    cab = ["Data", "Mês", "Origem", "Descrição", "Valor", "Dono", "Meio", "Categoria", "Obs", "ID", "Arquivo", "CatAuto"]
    ws.append(cab)
    cats = ler_categorias()
    pend = 0
    for l in linhas:
        dono, obs, cat = marc.get(l["id"], (classificar(l["desc"], regras), "", ""))
        cat_auto = categorizar(l["desc"], cats)
        cat = cat or cat_auto
        pend += dono == "?"
        ws.append([l["data"], l["data"].strftime("%Y-%m"), l["origem"], l["desc"],
                   l["valor"], dono, meio(l), cat, obs, l["id"], l["arquivo"], cat_auto])
        r = ws.max_row
        ws.cell(r, 1).number_format = "DD/MM/YYYY"
        ws.cell(r, 5).number_format = 'R$ #,##0.00;[Red]-R$ #,##0.00'
        if dono == "?":
            for c in range(1, 10):
                ws.cell(r, c).fill = AMARELO
        elif dono == "Interno":
            for c in range(1, 10):
                ws.cell(r, c).fill = CINZA
    n = ws.max_row
    dv = DataValidation(type="list", formula1='"' + ",".join(DONOS) + '"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(f"F2:F{max(n, 2)}")
    nomes_cat = sorted({c for _, c in cats} | {"Outros"})
    dvc = DataValidation(type="list", formula1='"' + ",".join(nomes_cat) + '"', allow_blank=True)
    ws.add_data_validation(dvc)
    dvc.add(f"H2:H{max(n, 2)}")
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:L{n}"
    for col, w in zip("ABCDEFGHIJK", [11, 9, 8, 48, 13, 13, 9, 15, 24, 14, 24]):
        ws.column_dimensions[col].width = w
    ws.column_dimensions["J"].hidden = True
    ws.column_dimensions["K"].hidden = True
    ws.column_dimensions["L"].hidden = True

    # Resumo com fórmulas: muda sozinho quando você troca o Dono no Excel
    rs = wb.create_sheet("Resumo")
    rs.append(["Mês", "Meus gastos", "Compras de terceiros", "Emprestei a amigos", "Amigos devolveram",
               "Renda", "Pendentes (?)", "Meus gastos no crédito", "Meus gastos no débito/Pix"])
    meses = sorted({l["data"].strftime("%Y-%m") for l in linhas})
    L = f"Lançamentos!$B$2:$B${n}"
    V = f"Lançamentos!$E$2:$E${n}"
    D = f"Lançamentos!$F$2:$F${n}"
    M = f"Lançamentos!$G$2:$G${n}"
    for i, m in enumerate(meses, start=2):
        rs.append([m,
                   f'=-SUMIFS({V},{L},A{i},{D},"Meu")',
                   f'=-SUMIFS({V},{L},A{i},{D},"Terceiro")',
                   f'=-SUMIFS({V},{L},A{i},{D},"Amigo",{V},"<0")',
                   f'=SUMIFS({V},{L},A{i},{D},"Amigo",{V},">0")',
                   f'=SUMIFS({V},{L},A{i},{D},"Renda")',
                   f'=COUNTIFS({L},A{i},{D},"?")',
                   f'=-SUMIFS({V},{L},A{i},{D},"Meu",{M},"Crédito")',
                   f'=-SUMIFS({V},{L},A{i},{D},"Meu",{M},"<>Crédito")'])
    t = rs.max_row + 1
    rs.append(["TOTAL"] + [f"=SUM({c}2:{c}{t-1})" for c in "BCDEFGHI"])
    for row in rs.iter_rows(min_row=2, max_col=9, min_col=2):
        for c in row:
            if c.column != 7:
                c.number_format = 'R$ #,##0.00;[Red]-R$ #,##0.00'
    for c in rs[1] + rs[t]:
        c.font = Font(bold=True)
    for col in "ABCDEFGHI":
        rs.column_dimensions[col].width = 17
    rs["A1"].alignment = Alignment(wrap_text=True)
    rs.cell(t + 2, 1, "Compras de terceiros ficam fora dos seus gastos. Repasses não entram no resumo.")

    try:
        wb.save(SAIDA)
    except PermissionError:
        sys.exit("Feche o Gastos_Nubank.xlsx no Excel e rode de novo.")
    return pend


def main():
    regras = ler_regras()
    nm, nr = aprender_da_planilha(regras)
    if nm or nr:
        print(f"Aprendi {nm} marcação(ões) manuais e {nr} regra(s) nova(s).")
        regras = ler_regras()
    linhas = ler_csvs()
    pend = gerar(linhas, regras, ler_marcacoes())
    print(f"{len(linhas)} lançamentos -> {SAIDA.name}. Pendentes para marcar: {pend}.")


if __name__ == "__main__":
    main()
