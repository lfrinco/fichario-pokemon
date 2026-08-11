#!/usr/bin/env python3
"""Sincroniza o app com o Excel do fichário.

Uso normal: nada — o fichario_servidor.py usa este módulo e aplica tudo sozinho.
Uso manual: python3 sincronizar.py   (procura o fichario_atualizacoes*.json mais
novo aqui e em ~/Downloads, aplica no Excel e atualiza o app)
"""
import json, re, sys, shutil, unicodedata
from pathlib import Path
from datetime import datetime

PASTA = Path(__file__).resolve().parent
EXCEL = PASTA / "Fichario_Catalogacao.xlsx"
HTML = PASTA / "fichario_pokemon.html"
FIN_COL = {"Normal": 4, "Reverse Foil": 5, "Foil": 6}  # colunas D/E/F; G = "?"


def norm(s):
    s = unicodedata.normalize("NFD", (s or "").lower().strip())
    return "".join(c for c in s if not unicodedata.combining(c))


def parse_codigo(codigo):
    m = re.match(r"([A-Z]+)\s+(\d+)", codigo or "")
    return (m.group(1), m.group(2)) if m else (None, None)


def parse_resumo(resumo):
    return {fin: int(q) for q, fin in re.findall(r"(\d+)\s*×\s*(Normal|Reverse Foil|Foil)", resumo or "")}


def aplicar_itens(itens):
    """Aplica itens (kinds nova/editar/consegui) no Excel. Retorna lista-resumo."""
    import openpyxl
    shutil.copy(EXCEL, PASTA / "Fichario_Catalogacao_backup_antes_sync.xlsx")
    wb = openpyxl.load_workbook(EXCEL)
    ws = wb["Cartas"]
    linhas = {}
    for i in range(2, ws.max_row + 1):
        code, num, nome = ws.cell(i, 1).value, ws.cell(i, 2).value, ws.cell(i, 3).value
        if not nome:
            continue
        if num:
            linhas[(str(code), str(num).zfill(3))] = i
        linhas[(str(code), "n:" + norm(str(nome)))] = i

    def linha_para(code, num, nome):
        # com número, só casa por número — nome sozinho pode acertar OUTRA versão da mesma espécie
        i = linhas.get((code, num)) if num else linhas.get((code, "n:" + norm(nome)))
        if i:
            return i
        i = ws.max_row + 1
        ws.cell(i, 1, code); ws.cell(i, 2, num or ""); ws.cell(i, 3, nome)
        ws.cell(i, 8, f"=SUM(D{i}:G{i})")
        if num: linhas[(code, num)] = i
        linhas[(code, "n:" + norm(nome))] = i
        return i

    def soma_obs(i, texto):
        if not texto:
            return
        atual = ws.cell(i, 9).value or ""
        if texto not in str(atual):
            ws.cell(i, 9, (str(atual) + " · " if atual else "") + texto)

    log = []
    remover = []
    for p in itens:
        kind = p.get("kind")
        if kind == "remover":
            code, num = parse_codigo(p.get("codigo"))
            i = linhas.get((code, num)) if num else linhas.get((code or "?", "n:" + norm(p.get("nome", ""))))
            if i:
                remover.append((i, p))
            else:
                log.append(f"REMOVER (não achei): {p.get('codigo','')} {p.get('nome','')}")
            continue
        if kind == "nova":
            code, num = parse_codigo(p.get("codigo"))
            i = linha_para(code or "?", num, p.get("nome", "?"))
            col = FIN_COL.get(p.get("acab"), 7)
            ws.cell(i, col, int(p.get("qtd") or 1))
            log.append(f"NOVA  {p.get('codigo','')} {p.get('nome','')}: {p.get('qtd',1)}× {p.get('acab','?')}")
        elif kind == "editar":
            code, num = parse_codigo(p.get("codigo"))
            i = linha_para(code or "?", num, p.get("nome", "?"))
            qs = parse_resumo(p.get("resumo"))
            if qs:
                for fin, col in FIN_COL.items():
                    ws.cell(i, col, qs.get(fin, "") or "")
                ws.cell(i, 7, "")
            soma_obs(i, p.get("obs"))
            log.append(f"EDIT  {p.get('codigo','')} {p.get('nome','')}: {p.get('resumo') or p.get('obs','')}")
        elif kind == "consegui":
            i = linha_para("?", None, p.get("nome", "?"))
            ws.cell(i, 7, int(ws.cell(i, 7).value or 0) + 1)
            soma_obs(i, f"meta conseguida no fichário (família {p.get('fam','?')})")
            log.append(f"META  {p.get('nome','')} (família {p.get('fam','?')})")
    # remoções por último, de baixo pra cima (os índices das outras linhas não mudam antes da hora)
    for i, p in sorted(remover, reverse=True):
        ws.delete_rows(i)
        log.append(f"DEL   {p.get('codigo','')} {p.get('nome','')} — removida da planilha")
    if remover:
        # openpyxl não reancora fórmulas ao deletar linha; refaz a coluna Total
        for i in range(2, ws.max_row + 1):
            if ws.cell(i, 3).value:
                ws.cell(i, 8, f"=SUM(D{i}:G{i})")
    wb.save(EXCEL)
    return log


def gerar_plan():
    """Lê o Excel e devolve o dicionário PLAN {norm_nome: [[code, txt, nome], ...]}."""
    import openpyxl
    wb = openpyxl.load_workbook(EXCEL, data_only=False)
    ws = wb["Cartas"]
    plan = {}
    for i in range(2, ws.max_row + 1):
        code, nome = ws.cell(i, 1).value, ws.cell(i, 3).value
        if not nome:
            continue
        num = ws.cell(i, 2).value
        num = str(num).zfill(3) if num not in (None, "") else None
        partes, qs = [], {}
        for chave, rot, col in [("N", "Normal", 4), ("RF", "Reverse Foil", 5), ("F", "Foil", 6), ("?", "?", 7)]:
            v = ws.cell(i, col).value
            if v and str(v).strip():
                partes.append(f"{v}× {rot}" if rot != "?" else f"{v}× (?)")
                try:
                    qs[chave] = int(float(v))
                except (TypeError, ValueError):
                    pass
        txt = " + ".join(partes) or "1×"
        if "toploader" in str(ws.cell(i, 9).value or ""):
            txt += " ★"
        plan.setdefault(norm(str(nome)), []).append([str(code), txt, str(nome), qs, num])
    return plan


def regravar_plan_no_html(plan):
    linha = "const PLAN = " + json.dumps(plan, ensure_ascii=False, separators=(",", ":")) + ";\n"
    src = HTML.read_text(encoding="utf-8").splitlines(keepends=True)
    src = [l for l in src if not l.startswith("const PLAN = ")]
    di = next(i for i, l in enumerate(src) if l.startswith("const SETS = "))
    src.insert(di + 1, linha)
    HTML.write_text("".join(src), encoding="utf-8")


def sincronizar(itens):
    """Aplica itens + atualiza o PLAN e o fichário (DATA) do app. Retorna (log, plan)."""
    log = aplicar_itens(itens)
    plan = gerar_plan()
    regravar_plan_no_html(plan)
    import gerar_fichario
    gerar_fichario.regravar_data()
    return log, plan


def _acha_json():
    cands = list(PASTA.glob("fichario_atualizacoes*.json"))
    dl = Path.home() / "Downloads"
    if dl.is_dir():
        cands += list(dl.glob("fichario_atualizacoes*.json"))
    return max(cands, key=lambda p: p.stat().st_mtime) if cands else None


def main():
    try:
        import openpyxl  # noqa
    except ImportError:
        sys.exit("Falta o openpyxl — rode:  pip3 install openpyxl")
    alvo = _acha_json()
    if not alvo:
        sys.exit("Nenhum fichario_atualizacoes*.json encontrado (baixe pelo app primeiro).")
    itens = json.loads(alvo.read_text(encoding="utf-8")).get("itens", [])
    if not itens:
        sys.exit(f"{alvo.name} está vazio.")
    log, _ = sincronizar(itens)
    dest = PASTA / "sincronizados"
    dest.mkdir(exist_ok=True)
    alvo.rename(dest / f"{datetime.now():%Y%m%d_%H%M%S}_{alvo.name}")
    print(f"✅ {len(itens)} atualização(ões) aplicadas em {EXCEL.name}:")
    for l in log:
        print("  ", l)
    print("PLAN do app atualizado. Lembrete: no app, '✅ Já apliquei — limpar fila'.")


if __name__ == "__main__":
    main()
