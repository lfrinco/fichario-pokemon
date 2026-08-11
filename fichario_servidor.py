#!/usr/bin/env python3
"""Servidor local do fichário — sincronização automática com o Excel.

Rode:  python3 fichario_servidor.py
Abra:  http://localhost:8787  (no iPhone, na mesma rede: http://IP-do-Mac:8787)

Com o app aberto por aqui, cada mudança (marcar carta, corrigir quantidade,
meta conseguida) é aplicada NA HORA no Fichario_Catalogacao.xlsx — sem baixar
arquivo, sem rodar script, sem limpar fila.
"""
import json, socket
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import sincronizar

PASTA = Path(__file__).resolve().parent
PORTA = 8787


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *a, **kw):
        super().__init__(*a, directory=str(PASTA), **kw)

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            self.path = "/fichario_pokemon.html"
        return super().do_GET()

    def do_POST(self):
        if self.path != "/aplicar":
            self.send_error(404)
            return
        try:
            tamanho = int(self.headers.get("Content-Length", 0))
            corpo = json.loads(self.rfile.read(tamanho) or b"{}")
            itens = corpo.get("itens", [])
            if itens:
                log, plan = sincronizar.sincronizar(itens)
            else:
                log, plan = [], sincronizar.gerar_plan()
            resposta = json.dumps({"ok": True, "aplicadas": len(itens), "log": log, "plan": plan},
                                  ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(resposta)))
            self.end_headers()
            self.wfile.write(resposta)
            for l in log:
                print("  ", l)
        except Exception as e:
            erro = json.dumps({"ok": False, "erro": str(e)}).encode("utf-8")
            self.send_response(500)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(erro)))
            self.end_headers()
            self.wfile.write(erro)
            print("ERRO ao aplicar:", e)

    def log_message(self, fmt, *args):
        pass  # silencioso (só loga as aplicações acima)


def ip_local():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "IP-do-Mac"


if __name__ == "__main__":
    try:
        import openpyxl  # noqa
    except ImportError:
        raise SystemExit("Falta o openpyxl — rode:  pip3 install openpyxl")
    servidor = ThreadingHTTPServer(("0.0.0.0", PORTA), Handler)
    print(f"🟢 Fichário no ar: http://localhost:{PORTA}")
    print(f"   No iPhone (mesma rede Wi-Fi): http://{ip_local()}:{PORTA}")
    print("   Cada mudança no app é aplicada direto no Excel. Ctrl+C para parar.")
    servidor.serve_forever()
