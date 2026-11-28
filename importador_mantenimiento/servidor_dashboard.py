#!/usr/bin/env python3
"""
Sirve esta carpeta en http://127.0.0.1:8765/ para que el navegador pueda cargar
mantenimientos.db por HTTP (JavaScript no puede leer rutas D:\\ directamente).
"""
from __future__ import annotations

import http.server
import os
import socketserver
import threading
import webbrowser

ROOT = os.path.dirname(os.path.abspath(__file__))
PORT = 8765
INDEX = "sqlite-dashboard.html"


class Handler(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=ROOT, **kwargs)


def main() -> None:
    os.chdir(ROOT)
    url = f"http://127.0.0.1:{PORT}/{INDEX}"
    with socketserver.TCPServer(("", PORT), Handler) as httpd:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
        print(f"Dashboard: {url}")
        print("(Cierra esta ventana con Ctrl+C para detener el servidor.)")
        httpd.serve_forever()


if __name__ == "__main__":
    main()
