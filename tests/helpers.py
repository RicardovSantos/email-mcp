import asyncio
import hashlib

import httpx
import pytest

import server as s

PNG = b"\x89PNG\r\n\x1a\n" + b"0" * 40
PDF = b"%PDF-1.4\n" + b"0" * 40


def run(c):
    return asyncio.run(c)


def codigo(prev):
    return prev.split("Código: ")[1].split()[0]


def publico(monkeypatch, ip="93.184.216.34"):
    monkeypatch.setattr(s.socket, "getaddrinfo", lambda host, port, **k: [(2, 1, 6, "", (ip, port))])


def servidor_falso(monkeypatch, handler):
    real = httpx.AsyncClient

    def fabrica(*a, **k):
        k["transport"] = httpx.MockTransport(handler)
        return real(*a, **k)

    monkeypatch.setattr(s.httpx, "AsyncClient", fabrica)


@pytest.fixture
def base(tmp_path, monkeypatch):
    """Banco temporário, envio ligado, e SMTP/Zepto/Graph substituídos por gravadores."""
    monkeypatch.setattr(s, "DATA_DIR", tmp_path)
    monkeypatch.setattr(s, "DB_LOCAL", tmp_path / "t.db")
    monkeypatch.setattr(s, "ENVIO_LIGADO", True)
    monkeypatch.setattr(s, "APAGAR_LIGADO", True)
    monkeypatch.setattr(s, "LIMITE_ENVIOS_HORA", 30)
    monkeypatch.setattr(s, "COPIA_OCULTA_PARA", "")
    s.init_sqlite()
    saidas = {"smtp": [], "zepto": [], "graph": []}

    def smtp(conta, msg, destinos):
        saidas["smtp"].append((conta.apelido, msg, destinos))

    monkeypatch.setattr(s, "_smtp_enviar", smtp)

    async def graph(conta, metodo, caminho, **k):
        saidas["graph"].append((metodo, caminho, k.get("corpo")))
        return {"id": "RASCUNHO"}

    monkeypatch.setattr(s, "_graph", graph)
    return saidas
