import pytest

import server as s
from helpers import base, run  # noqa: F401


def test_apagar_desligado_recusa(base, monkeypatch):
    monkeypatch.setattr(s, "APAGAR_LIGADO", False)
    with pytest.raises(ValueError, match="desligado"):
        run(s.apagar_email(["E-00000000"]))
    with pytest.raises(ValueError, match="desligado"):
        run(s.apagar_emails_em_lote(remetente="spam@exemplo.com"))


def test_lote_sem_filtro_e_recusado(base):
    assert "Recusado" in run(s.apagar_emails_em_lote())
    assert "Recusado" in run(s.apagar_emails_em_lote(remetente="a"))


def test_lote_move_para_lixeira_e_registra(base, monkeypatch):
    movidos = []

    async def uids(*a, **k):
        return ["1", "2", "3"]

    monkeypatch.setattr(s, "_imap_uids_lote", lambda c, crit, pasta: ["1", "2", "3"])
    monkeypatch.setattr(s, "_imap_mover_para_lixeira",
                        lambda c, pasta, u: movidos.extend(u) or [{"message_id": f"<{i}@x>", "de": "s@exemplo.com", "assunto": "oferta"} for i in u])
    out = run(s.apagar_emails_em_lote(conta="casa", remetente="s@exemplo.com"))
    assert "3 e-mail(s) movido(s)" in out and movidos == ["1", "2", "3"]
    assert "L-" in out
    assert "oferta" in s.historico_limpezas() or "lote" in s.historico_limpezas()


def test_lote_respeita_limite(base, monkeypatch):
    monkeypatch.setattr(s, "LIMITE_LOTE", 2)
    monkeypatch.setattr(s, "_imap_uids_lote", lambda c, crit, pasta: ["1", "2", "3", "4"])
    movidos = []
    monkeypatch.setattr(s, "_imap_mover_para_lixeira",
                        lambda c, pasta, u: movidos.extend(u) or [{"message_id": "", "de": "", "assunto": ""} for _ in u])
    out = run(s.apagar_emails_em_lote(conta="casa", termo="promo"))
    assert len(movidos) == 2 and "Parei em 2" in out


def test_restaurar_desfaz_lote_uma_vez(base, monkeypatch):
    lote = s._novo_lote("teste", [("casa", "INBOX", {"message_id": "<1@x>", "de": "a", "assunto": "s"})])
    chamadas = []
    monkeypatch.setattr(s, "_imap_restaurar", lambda c, itens: (chamadas.append(len(itens)) or len(itens), []))
    assert "1 de 1" in run(s.restaurar_emails(lote))
    assert "já foi restaurado" in run(s.restaurar_emails(lote))
    assert chamadas == [1]


def test_restaurar_lote_inexistente(base):
    assert "não encontrado" in run(s.restaurar_emails("L-NADA"))


def test_ref_desconhecida(base):
    with pytest.raises(ValueError, match="não encontrado"):
        s._resolver_ref("E-deadbeef")
