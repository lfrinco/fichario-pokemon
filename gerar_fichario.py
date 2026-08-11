#!/usr/bin/env python3
"""Gera o bloco DATA (o desenho do fichário) a partir do catálogo (Excel) + layout.

Layout do fichário (definido pelo dono em 2026-08-11):
  P.1        🔥 Coleção Charmander (cartas da linha Charmander)
  P.2        🔥⚡ reserva — decidir Pikachu ou Charmander
  P.3–12     ★ Iniciais & Ícones (molde fixo, como sempre foi)
  P.13–14    reserva das Iniciais
  P.15–18    ⭐ Lendários (4 páginas, molde fixo)
  P.19–20    reserva dos Lendários
  P.21+      🎯 Master Set — SÓ os Pokémon 001–086 (sem treinador, energia ou secreta)
  restante   Reserva geral até a P.78

Chamado automaticamente pelo sincronizar.py — o fichário se reorganiza a cada mudança.
"""
import json, re, unicodedata
from datetime import date
from pathlib import Path

PASTA = Path(__file__).resolve().parent
HTML = PASTA / "fichario_pokemon.html"
EXCEL = PASTA / "Fichario_Catalogacao.xlsx"
LAYOUT = PASTA / "fichario_layout.json"
TOTAL_PAGINAS = 78
FIN_ABREV = [("F", "H"), ("RF", "RH"), ("N", "N"), ("?", "?")]  # melhor acabamento primeiro


def norm(s):
    s = unicodedata.normalize("NFD", (s or "").lower().strip())
    return "".join(c for c in s if not unicodedata.combining(c))


def gerar_data():
    import openpyxl
    layout = json.loads(LAYOUT.read_text(encoding="utf-8"))
    SEC = layout["secoes"]
    html = HTML.read_text(encoding="utf-8")
    SETS = json.loads(re.search(r"^const SETS = (.*);$", html, re.M).group(1))
    por_set = {s["code"]: s for s in SETS}

    # ---- catálogo: uma "pilha" de cópias por linha ----
    ws = openpyxl.load_workbook(EXCEL)["Cartas"]
    pilhas = []   # {code,num,nome,cat,tipo,estagio,fins:{F:n,...},colocadas:0,paginas:[]}
    for i in range(2, ws.max_row + 1):
        nome = ws.cell(i, 3).value
        if not nome:
            continue
        code = str(ws.cell(i, 1).value)
        num = ws.cell(i, 2).value
        num = str(num).zfill(3) if num not in (None, "") else None
        fins = {}
        for chave, col in [("N", 4), ("RF", 5), ("F", 6), ("?", 7)]:
            v = ws.cell(i, col).value
            try:
                if v and int(float(v)) > 0:
                    fins[chave] = int(float(v))
            except (TypeError, ValueError):
                pass
        cartinfo = None
        if code in por_set and num:
            cartinfo = next((c for c in por_set[code]["cartas"] if c[0] == num), None)
        pilhas.append({
            "code": code, "num": num, "nome": str(nome), "n2": norm(str(nome)),
            "cat": cartinfo[3] if cartinfo else ("E" if norm(str(nome)).startswith("energia") else "P"),
            "tipo": (cartinfo[4] if cartinfo else "") or "",
            "estagio": (cartinfo[5] if cartinfo else "") or "",
            "fins": fins, "colocadas": 0, "paginas": [],
        })

    def total(p):
        return sum(p["fins"].values())

    def pega_copia(p, pagina):
        """Consome 1 cópia (melhor acabamento primeiro). Devolve o código do acabamento."""
        for fin, abrev in FIN_ABREV:
            if p["fins"].get(fin, 0) > p.get("usadas_" + fin, 0):
                p["usadas_" + fin] = p.get("usadas_" + fin, 0) + 1
                p["colocadas"] += 1
                p["paginas"].append(pagina)
                return abrev
        return None

    def disponivel(p):
        return total(p) - p["colocadas"]

    def acha(nome, so_pokemon=True):
        n = norm(nome)
        cands = [p for p in pilhas if p["n2"] == n and disponivel(p) > 0 and (not so_pokemon or p["cat"] == "P")]
        cands.sort(key=lambda p: (p["code"] != "CRI", p["num"] or "999"))
        return cands[0] if cands else None

    paginas = []

    # ---- P.21+ Master Set primeiro (reserva as cópias CRI) — só Pokémon 001–086 ----
    cri = por_set["CRI"]
    master_cartas = [c for c in cri["cartas"] if c[3] == "P" and int(c[0]) <= cri["oficial"]]
    master_slots = []
    master_por_num = {p["num"]: p for p in pilhas if p["code"] == "CRI" and p["num"]}
    npag_master = -(-len(master_cartas) // 9)
    for idx, c in enumerate(master_cartas):
        pg = 21 + idx // 9
        dono = master_por_num.get(c[0])
        if dono and disponivel(dono) > 0:
            pega_copia(dono, pg)
            master_slots.append({"t": "carta", "fam": "Master Set CRI", "nome": c[1], "abrev": c[0], "estagio": "", "rep": 0})
        else:
            master_slots.append({"t": "falta", "fam": "Master Set CRI", "nome": f"{c[0]} {c[1]}"})
    while len(master_slots) % 9:
        master_slots.append({"t": "livre"})

    # ---- P.3–12 Iniciais (molde) ----
    pags_iniciais = []
    for j, molde in enumerate(layout["iniciais"]):
        pg = 3 + j
        slots = []
        for ref in molde:
            if not ref:
                slots.append({"t": "livre"})
                continue
            p = acha(ref["nome"])
            if p:
                ab = pega_copia(p, pg)
                slots.append({"t": "carta", "fam": ref["fam"], "nome": ref["nome"], "abrev": ab, "estagio": p["estagio"], "rep": 0})
            else:
                slots.append({"t": "falta", "fam": ref["fam"], "nome": ref["nome"]})
        pags_iniciais.append(slots)

    # ---- P.15–18 Lendários (molde) ----
    pags_lend = []
    for j, molde in enumerate(layout["lendarios"]):
        pg = 15 + j
        slots = []
        for ref in molde:
            if not ref:
                slots.append({"t": "livre"})
                continue
            p = acha(ref["nome"])
            if p:
                ab = pega_copia(p, pg)
                slots.append({"t": "carta", "fam": ref["fam"], "nome": ref["nome"], "abrev": ab, "estagio": p["estagio"], "rep": 0})
            else:
                slots.append({"t": "falta", "fam": ref["fam"], "nome": ref["nome"]})
        pags_lend.append(slots)

    # ---- P.1 Charmander (o que sobrar da linha) ----
    linha_char = [p for p in pilhas if p["cat"] == "P" and re.search(r"charmander|charmeleon|charizard", p["n2"])]
    slots1 = []
    for p in sorted(linha_char, key=lambda x: (x["code"], x["num"] or "999")):
        if disponivel(p) > 0 and len(slots1) < 9:
            ab = pega_copia(p, 1)
            slots1.append({"t": "carta", "fam": "Charmander", "nome": p["nome"], "abrev": ab, "estagio": p["estagio"], "rep": 0})
    if not slots1:
        slots1.append({"t": "falta", "fam": "__pagina_charmander__", "nome": "Charmander"})
    while len(slots1) < 9:
        slots1.append({"t": "livre"})

    # ---- monta as páginas ----
    paginas.append({"n": 1, "secao": SEC["charmander"], "kind": "cartas", "slots": slots1})
    paginas.append({"n": 2, "ate": None, "secao": SEC["decidir"], "kind": "reserva", "slots": []})
    for j, slots in enumerate(pags_iniciais):
        paginas.append({"n": 3 + j, "secao": SEC["iniciais"], "kind": "cartas", "slots": slots})
    paginas.append({"n": 13, "ate": 14, "secao": SEC["iniciais"], "kind": "reserva", "slots": []})
    for j, slots in enumerate(pags_lend):
        paginas.append({"n": 15 + j, "secao": SEC["lendarios"], "kind": "cartas", "slots": slots})
    paginas.append({"n": 19, "ate": 20, "secao": SEC["lendarios"], "kind": "reserva", "slots": []})
    for j in range(npag_master):
        paginas.append({"n": 21 + j, "secao": SEC["master"], "kind": "cartas", "slots": master_slots[j*9:(j+1)*9]})
    prox = 21 + npag_master
    if prox <= TOTAL_PAGINAS:
        paginas.append({"n": prox, "ate": TOTAL_PAGINAS, "secao": "Reserva geral", "kind": "reserva", "slots": []})

    # ---- famílias ----
    donos = {}
    for p in pilhas:
        if p["cat"] == "P":
            donos.setdefault(p["n2"], []).append(p)
    familias = []
    em_familia = set()
    for f in layout["familias"]:
        exibidos, faltantes, pags, reps, unicos = [], [], set(), 0, 0
        for e in f["esperados"]:
            ps = donos.get(norm(e), [])
            if ps:
                em_familia.add(norm(e))
                unicos += 1
                melhor = ps[0]
                exibidos.append({"nome": e, "abrev": next((a for fin, a in FIN_ABREV if melhor["fins"].get(fin)), "?"),
                                 "estagio": melhor["estagio"] or "?"})
                for p in ps:
                    pags.update(p["paginas"])
                    reps += disponivel(p)
            else:
                faltantes.append(e)
        if unicos:
            familias.append({"nome": f["nome"], "tipo": f["tipo"], "unicos": unicos, "repetidas": reps,
                             "toploader": 0, "exibidos": exibidos, "esperados": f["esperados"],
                             "faltantes": faltantes, "completa": not faltantes, "paginas": sorted(pags)})
    for n2, ps in donos.items():
        if n2 in em_familia:
            continue
        p = ps[0]
        pags = sorted({pg for x in ps for pg in x["paginas"]})
        familias.append({"nome": p["nome"], "tipo": p["tipo"] or "Outros", "unicos": 1,
                         "repetidas": sum(disponivel(x) for x in ps), "toploader": 0,
                         "exibidos": [{"nome": p["nome"], "abrev": "?", "estagio": p["estagio"] or "?"}],
                         "esperados": [p["nome"]], "faltantes": [], "completa": True, "paginas": pags})

    # ---- cartas / treinadores / repetidas ----
    cartas, treinadores = [], []
    fam_de = {}
    for f in layout["familias"]:
        for e in f["esperados"]:
            fam_de[norm(e)] = f["nome"]
    for p in pilhas:
        ab = next((a for fin, a in FIN_ABREV if p["fins"].get(fin)), "?")
        if p["cat"] == "P":
            cartas.append({"nome": p["nome"], "familia": fam_de.get(p["n2"], p["nome"]),
                           "estagio": p["estagio"] or "", "abrev": ab, "qtdTotal": total(p),
                           "repetidas": disponivel(p), "tipo": p["tipo"] or "",
                           "paginas": sorted(set(p["paginas"]))})
        else:
            setnome = por_set.get(p["code"], {}).get("planilha", p["code"])
            treinadores.append({"nome": p["nome"], "categoria": "Energia" if p["cat"] == "E" else (p["estagio"] or "Treinador"),
                                "set": setnome, "abrev": ab, "qtdTotal": total(p),
                                "repetidas": total(p), "paginas": []})
    rep_total = sum(disponivel(p) for p in pilhas)

    return {
        "atualizadoEm": str(date.today()),
        "regra": "Charmander → Iniciais → Lendários → Master Set (só Pokémon 001–086); repetidas e o resto na caixa",
        "paginas": paginas,
        "familias": familias,
        "treinadores": treinadores,
        "toploader": [],
        "cartas": cartas,
        "repTotal": rep_total,
    }


def regravar_data():
    data = gerar_data()
    linha = "const DATA = " + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\n"
    src = HTML.read_text(encoding="utf-8").splitlines(keepends=True)
    di = next(i for i, l in enumerate(src) if l.startswith("const DATA = "))
    src[di] = linha
    HTML.write_text("".join(src), encoding="utf-8")
    return data


if __name__ == "__main__":
    d = regravar_data()
    tot = sum(1 for p in d["paginas"] for s in p["slots"] if s["t"] == "carta")
    falta = sum(1 for p in d["paginas"] for s in p["slots"] if s["t"] == "falta")
    print(f"fichário gerado: {len(d['paginas'])} blocos de página · {tot} bolsos preenchidos · {falta} esperando · {d['repTotal']} na caixa")
