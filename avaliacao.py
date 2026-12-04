"""
Gera os números da avaliação financeira semanal a partir de Gastos_Nubank.xlsx.

Uso:
    python avaliacao.py                 -> semana que termina hoje
    python avaliacao.py --fim 2026-11-29

Saída: painel/dados.json (para o painel) e o mesmo JSON no terminal.
Os números são exatos; a interpretação fica com quem lê (você ou um assistente de IA).
"""
import argparse
import calendar
import json
import re
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook

PASTA = Path(__file__).parent
PLANILHA = PASTA / "Gastos_Nubank.xlsx"
SAIDA = PASTA / "painel" / "dados.json"

ORCAMENTO = PASTA / "orcamento.csv"
CONFIG = PASTA / "config.csv"
ALERTA = 0.8            # avisa quando a categoria passa de 80% do orçado
# renda_referencia e meta_reserva vêm de config.csv


def ler_csv(caminho):
    import csv
    if not caminho.exists():
        return []
    with open(caminho, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f, delimiter=";"))


def ler_config():
    return {r["chave"]: r["valor"] for r in ler_csv(CONFIG)}


def pessoa(desc):
    m = re.search(r"(?:Pix|Recebida|Enviada) - ([^-•]+?)(?:\s+-|$)", desc, re.I)
    if not m:
        return None
    return m.group(1).strip().split()[0].title()  # só o primeiro nome


def carregar():
    ws = load_workbook(PLANILHA, data_only=True)["Lançamentos"]
    cab = [c.value for c in ws[1]]
    ix = {n: cab.index(n) for n in ("Data", "Origem", "Descrição", "Valor", "Dono", "Meio", "Categoria", "Obs", "Arquivo")}
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        d = r[ix["Data"]]
        d = d.date() if isinstance(d, datetime) else d
        out.append({"data": d, "origem": r[ix["Origem"]], "desc": r[ix["Descrição"]],
                    "valor": float(r[ix["Valor"]]), "dono": r[ix["Dono"]], "meio": r[ix["Meio"]],
                    "cat": r[ix["Categoria"]] or "Outros", "obs": r[ix["Obs"]] or "", "arquivo": r[ix["Arquivo"]] or ""})
    return out


def resumo(ls):
    meu = [l for l in ls if l["dono"] == "Meu"]
    cats = defaultdict(float)
    for l in meu:
        cats[l["cat"]] += -l["valor"]
    interno = [l for l in ls if l["dono"] == "Interno"]
    aplic = sum(-l["valor"] for l in interno if "APLICAÇÃO RDB" in l["desc"].upper())
    resg = sum(l["valor"] for l in interno if "RESGATE RDB" in l["desc"].upper())
    terc = -sum(l["valor"] for l in ls if l["dono"] == "Terceiro")
    return {
        "meus_gastos": round(-sum(l["valor"] for l in meu), 2),
        "meus_gastos_credito": round(-sum(l["valor"] for l in meu if l["meio"] == "Crédito"), 2),
        "meus_gastos_debito_pix": round(-sum(l["valor"] for l in meu if l["meio"] != "Crédito"), 2),
        "compras_terceiros": round(terc, 2),
        "renda": round(sum(l["valor"] for l in ls if l["dono"] == "Renda"), 2),
        "reserva_aplicada": round(aplic, 2),
        "reserva_resgatada": round(resg, 2),
        "por_categoria": {k: round(v, 2) for k, v in sorted(cats.items(), key=lambda x: -x[1])},
        "maiores_gastos_meus": [
            {"data": l["data"].isoformat(), "desc": l["desc"][:90], "valor": round(-l["valor"], 2)}
            for l in sorted(meu, key=lambda x: x["valor"])[:5]],
        "pendentes": sum(l["dono"] == "?" for l in ls),
        "lancamentos": len(ls),
    }


def orcamento(todos, fim):
    """Orçado x gasto do mês de `fim`; sem orçamento para ele, mostra o plano do mês seguinte."""
    linhas = ler_csv(ORCAMENTO)
    meses = sorted({r["mes"] for r in linhas})
    alvo = fim.strftime("%Y-%m")
    if alvo not in meses:
        prox = (fim.replace(day=1) + timedelta(days=32)).strftime("%Y-%m")
        if prox not in meses:
            return None
        alvo = prox
    doms = [l for l in todos if l["data"].strftime("%Y-%m") == alvo]
    meu = [l for l in doms if l["dono"] == "Meu"]
    gasto_cat = defaultdict(float)
    for l in meu:
        gasto_cat[l["cat"]] += -l["valor"]
    aplic = sum(-l["valor"] for l in doms if l["dono"] == "Interno" and "APLICAÇÃO RDB" in l["desc"].upper())
    entradas, saidas, alertas = [], [], []
    for r in (r for r in linhas if r["mes"] == alvo):
        orc = float(r["orcado"])
        if r["tipo"] == "entrada":
            entradas.append({"item": r["item"], "previsto": orc, "dia": r.get("dia", ""), "obs": r.get("obs", "")})
            continue
        if r["tipo"] == "categoria":
            g = round(gasto_cat.pop(r["item"], 0.0), 2)
        elif r["item"].lower().startswith("poupança"):
            g = round(aplic, 2)
        else:
            g = None
        pct = round(g / orc * 100, 1) if (g is not None and orc) else None
        if g is None:
            status = "compromisso"
        elif orc == 0:
            status = "estourou" if g > 0 else "ok"
        else:
            status = "estourou" if g > orc else ("atenção" if g >= ALERTA * orc else "ok")
        if r["tipo"] == "categoria" and status in ("atenção", "estourou"):
            alertas.append(f'{r["item"]}: R$ {g:.2f} de R$ {orc:.2f} ({status})')
        saidas.append({"item": r["item"], "tipo": r["tipo"], "orcado": orc, "gasto": g,
                       "pct": pct, "status": status, "dia": r.get("dia", ""), "obs": r.get("obs", "")})
    for cat, g in gasto_cat.items():   # gasto em categoria sem orçamento
        if g > 0:
            saidas.append({"item": cat, "tipo": "categoria", "orcado": 0.0, "gasto": round(g, 2),
                           "pct": None, "status": "sem orçamento", "obs": ""})
            alertas.append(f"{cat}: R$ {g:.2f} sem orçamento")
    tot_e = round(sum(e["previsto"] for e in entradas), 2)
    tot_s = round(sum(x["orcado"] for x in saidas), 2)
    recebido = round(sum(l["valor"] for l in doms if l["dono"] == "Renda"), 2)
    # calendário: entradas e compromissos com data, em ordem, com o acumulado (a partir do saldo de hoje)
    datados = [{"dia": e["dia"], "item": e["item"], "valor": e["previsto"]} for e in entradas if e["dia"]]
    datados += [{"dia": x["dia"], "item": x["item"], "valor": -x["orcado"]} for x in saidas if x.get("dia")]
    datados.sort(key=lambda x: (x["dia"], -x["valor"]))
    acum = 0.0
    for c in datados:
        acum += c["valor"]
        c["acumulado"] = round(acum, 2)
    return {"mes": alvo, "e_plano_futuro": alvo != fim.strftime("%Y-%m"), "calendario": datados,
            "entradas": entradas, "total_entradas_previstas": tot_e, "renda_recebida": recebido,
            "saidas": saidas, "total_orcado": tot_s, "margem": round(tot_e - tot_s, 2),
            "gasto_total_categorias": round(sum(-l["valor"] for l in meu), 2), "alertas": alertas}


def fatura(todos):
    """Fatura mais recente do cartão (CSV Nubank_AAAA-MM-DD.csv): sua parte, a de terceiros, reserva e parcelas futuras."""
    cartao = [l for l in todos if l["origem"] == "Cartão" and l["dono"] not in ("Interno",)]
    datas = sorted({m.group(1) for l in cartao if (m := re.search(r"(\d{4}-\d{2}-\d{2})", l["arquivo"]))})
    if not datas:
        return None
    venc = datas[-1]
    ls = [l for l in cartao if venc in l["arquivo"]]
    sua = round(-sum(l["valor"] for l in ls if l["dono"] == "Meu"), 2)
    terc = round(-sum(l["valor"] for l in ls if l["dono"] == "Terceiro"), 2)
    cfg = ler_config()
    reservado = float(cfg.get("reserva_fatura", 0) or 0)
    parcelas = []
    for l in ls:
        m = re.search(r"Parcela (\d+)/(\d+)", l["desc"], re.I)
        if m:
            n, tot = int(m.group(1)), int(m.group(2))
            for k in range(n + 1, tot + 1):
                parcelas.append({"parcela": f"{k}/{tot}", "descricao": l["desc"].split(" - ")[0][:30],
                                 "valor": round(-l["valor"], 2), "dono": l["dono"], "faturas_a_frente": k - n})
    return {"arquivo_vencimento": venc, "sua_parte": sua, "parte_terceiros": terc, "total": round(sua + terc, 2),
            "reservado": reservado, "reservado_em": cfg.get("reserva_fatura_data", ""),
            "falta_cobrir": round(max(sua - reservado, 0), 2), "parcelas_futuras": parcelas}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--fim", help="último dia da semana (AAAA-MM-DD); padrão: hoje")
    a = ap.parse_args()
    fim = date.fromisoformat(a.fim) if a.fim else date.today()
    ini = fim - timedelta(days=6)
    todos = carregar()
    ultimo_dado = max(l["data"] for l in todos)

    semana = [l for l in todos if ini <= l["data"] <= fim]
    anterior = [l for l in todos if ini - timedelta(days=7) <= l["data"] < ini]
    mes = [l for l in todos if l["data"].year == fim.year and l["data"].month == fim.month]

    dias_mes = calendar.monthrange(fim.year, fim.month)[1]
    dia_ref = min(fim, ultimo_dado).day if mes else fim.day
    rm = resumo(mes)
    ritmo = rm["meus_gastos"] / dia_ref * dias_mes if dia_ref else 0
    cfg = ler_config()
    meta_reserva = float(cfg.get("meta_reserva", 0) or 0)
    renda_ref = rm["renda"] or float(cfg.get("renda_referencia", 0) or 0)

    # amigos: saldo em aberto por pessoa (todo o histórico). negativo = te devem
    # sem nome na descrição (ex.: compra feita para o amigo), procura o nome na coluna Obs
    linhas_amigo = [l for l in todos if l["dono"] == "Amigo"]
    conhecidos = {pessoa(l["desc"]) for l in linhas_amigo} - {None}
    amigos = defaultdict(float)
    for l in linhas_amigo:
        nome = pessoa(l["desc"]) or next((n for n in conhecidos if n.lower() in l["obs"].lower()), "?")
        amigos[nome] += l["valor"]
    amigos = {k: round(v, 2) for k, v in amigos.items() if abs(v) >= 0.01}

    # série semanal (seg–dom) do mês, para o gráfico
    serie = []
    d = date(fim.year, fim.month, 1)
    d -= timedelta(days=d.weekday())
    while d <= fim:
        s = [l for l in todos if d <= l["data"] <= d + timedelta(days=6) and l["data"].month == fim.month]
        r = resumo(s)
        serie.append({"semana": d.isoformat(), "meu": r["meus_gastos"], "terceiros": r["compras_terceiros"]})
        d += timedelta(days=7)

    dados = {
        "gerado_em": datetime.now().isoformat(timespec="minutes"),
        "semana": {"inicio": ini.isoformat(), "fim": fim.isoformat(), **resumo(semana)},
        "semana_anterior_meus_gastos": resumo(anterior)["meus_gastos"],
        "mes": {"ano_mes": fim.strftime("%Y-%m"), "dias_com_dados": dia_ref, "dias_no_mes": dias_mes,
                "renda_referencia": renda_ref,
                "ritmo_projetado_meus_gastos": round(ritmo, 2),
                "sobra_projetada": round(renda_ref - ritmo, 2),
                "meta_reserva": meta_reserva,
                "reserva_liquida": round(rm["reserva_aplicada"] - rm["reserva_resgatada"], 2),
                **rm},
        "amigos_em_aberto": amigos,
        "serie_semanal": serie,
        "dados_ate": ultimo_dado.isoformat(),
        "dados_desatualizados": (fim - ultimo_dado).days > 2,
        "orcamento": orcamento(todos, fim),
        "fatura": fatura(todos),
    }
    orc, fat = dados["orcamento"], dados["fatura"]
    # ---- tabelas para o painel (uma lista de linhas por gráfico) ----
    def limpa(desc):
        d = re.sub(r"^(Transferência enviada pelo Pix|Compra no débito via NuPay|Compra no débito) - ", "", desc, flags=re.I)
        return d.split(" - ")[0].strip()[:40]

    seg0 = min(l["data"] for l in todos)
    seg0 -= timedelta(days=seg0.weekday())
    semanas, d = [], seg0
    while d <= fim:
        r = resumo([l for l in todos if d <= l["data"] <= d + timedelta(days=6)])
        semanas.append({"semana": d.isoformat(), "rotulo": d.strftime("%d/%m"),
                        "meus_gastos": r["meus_gastos"], "compras_terceiros": r["compras_terceiros"]})
        d += timedelta(days=7)
    sem, ant = dados["semana"]["meus_gastos"], dados["semana_anterior_meus_gastos"]
    dados["painel"] = {
        "resumo": [{
            "semana_inicio": ini.isoformat(), "semana_fim": fim.isoformat(),
            "gasto_semana": sem, "gasto_semana_anterior": ant,
            "variacao_semana_pct": round((sem - ant) / ant * 100, 1) if ant else None,
            "mes": fim.strftime("%Y-%m"), "gasto_mes": rm["meus_gastos"],
            "renda_referencia": renda_ref, "ritmo_projetado": round(ritmo, 2),
            "sobra_projetada": round(renda_ref - ritmo, 2),
            "reserva_liquida": dados["mes"]["reserva_liquida"], "meta_reserva": meta_reserva,
            "compras_terceiros_mes": rm["compras_terceiros"],
            "credito_semana": dados["semana"]["meus_gastos_credito"],
            "debito_pix_semana": dados["semana"]["meus_gastos_debito_pix"],
            "credito_mes": rm["meus_gastos_credito"], "debito_pix_mes": rm["meus_gastos_debito_pix"],
            "dados_ate": ultimo_dado.isoformat()}],
        "semanas": semanas,
        "categorias": [{"categoria": k, "valor": v} for k, v in rm["por_categoria"].items()],
        "maiores": [{"data": m["data"], "descricao": limpa(m["desc"]), "valor": m["valor"]}
                    for m in dados["semana"]["maiores_gastos_meus"]],
        "amigos": [{"nome": k, "saldo": v} for k, v in sorted(amigos.items(), key=lambda x: x[1])],
        "orcamento": ([{"item": x["item"], "tipo": x["tipo"], "orcado": x["orcado"], "gasto": x["gasto"],
                        "pct": x["pct"], "status": x["status"]} for x in orc["saidas"]] if orc else []),
        "orcamento_resumo": ([{"mes": orc["mes"], "plano_futuro": orc["e_plano_futuro"],
                               "entradas_previstas": orc["total_entradas_previstas"],
                               "total_orcado": orc["total_orcado"], "margem": orc["margem"],
                               "alertas": len(orc["alertas"])}] if orc else []),
        "fatura": ([{k: fat[k] for k in ("arquivo_vencimento", "sua_parte", "parte_terceiros", "total",
                                          "reservado", "falta_cobrir")}] if fat else []),
        "parcelas": (fat["parcelas_futuras"] if fat else []),
        "calendario": (orc["calendario"] if orc else []),
        "meta": [{"label": "avaliacao.py", "value": Path(__file__).read_text(encoding="utf-8"),
                  "type": "code", "lang": "python"},
                 {"label": "Entrada", "value": "Gastos_Nubank.xlsx (extratos Nubank classificados)"}],
    }
    SAIDA.parent.mkdir(exist_ok=True)
    SAIDA.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
    # arquivo que vai para o painel online: só as tabelas, sem o resto
    (SAIDA.parent / "painel.json").write_text(json.dumps(dados["painel"], ensure_ascii=False), encoding="utf-8")
    print(json.dumps(dados, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
