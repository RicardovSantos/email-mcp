import hashlib
import json
import time

import httpx
import pytest

import server as s
from helpers import PDF, PNG, base, codigo, publico, run, servidor_falso  # noqa: F401


def preparar(**k):
    args = dict(conta="casa", para="amigo@exemplo.net", assunto="Oi", corpo="Olá!")
    args.update(k)
    return run(s.preparar_envio(**args))


# ------------------------------------------------------- duas etapas

def test_preparar_nao_envia(base):
    prev = preparar()
    assert "NADA FOI ENVIADO" in prev
    assert base["smtp"] == []


def test_confirmar_envia_uma_vez(base):
    cod = codigo(preparar())
    assert run(s.confirmar_envio(cod)).startswith("✅ Enviado")
    assert len(base["smtp"]) == 1
    assert "já foi usado" in run(s.confirmar_envio(cod))
    assert len(base["smtp"]) == 1


def test_enviar_agora_nao_existe():
    assert not hasattr(s, "enviar_agora")
    nomes = {t.name for t in run(s.mcp.list_tools())}
    assert "enviar_agora" not in nomes
    assert {"preparar_envio", "confirmar_envio", "cancelar_envio"} <= nomes


def test_codigo_desconhecido(base):
    assert "não encontrado" in run(s.confirmar_envio("EM-ZZZZZZ"))


def test_cancelar_descarta_e_apaga_texto(base):
    cod = codigo(preparar())
    assert "descartado" in s.cancelar_envio(cod)
    assert "já foi usado" in run(s.confirmar_envio(cod))
    assert base["smtp"] == []
    with s._sqlite() as c:
        assert c.execute("SELECT payload FROM pendentes WHERE codigo=?", (cod,)).fetchone()[0] == "{}"


def test_codigo_expira(base, monkeypatch):
    cod = codigo(preparar())
    with s._sqlite() as c:
        c.execute("UPDATE pendentes SET criado_em = ?", (time.time() - 3600,))
    assert "expirou" in run(s.confirmar_envio(cod))
    assert base["smtp"] == []


def test_texto_some_depois_de_enviar(base):
    cod = codigo(preparar(corpo="segredo do corpo"))
    run(s.confirmar_envio(cod))
    with s._sqlite() as c:
        assert "segredo do corpo" not in c.execute("SELECT payload FROM pendentes").fetchone()[0]


def test_envio_desligado(base, monkeypatch):
    monkeypatch.setattr(s, "ENVIO_LIGADO", False)
    with pytest.raises(ValueError, match="desligado"):
        preparar()


def test_conta_sem_envio(base):
    with pytest.raises(ValueError, match="sem envio"):
        preparar(conta="antiga")


def test_conta_desconhecida(base):
    with pytest.raises(ValueError, match="não existe"):
        preparar(conta="outra")


def test_confirmar_recusa_se_envio_foi_desligado(base, monkeypatch):
    cod = codigo(preparar())
    monkeypatch.setattr(s, "ENVIO_LIGADO", False)
    r = run(s.confirmar_envio(cod))
    assert "Falhou" in r and base["smtp"] == []


def test_limite_por_hora_no_preparo_nao_bloqueia_mas_na_confirmacao_sim(base, monkeypatch):
    cod = codigo(preparar())
    monkeypatch.setattr(s, "LIMITE_ENVIOS_HORA", 1)
    s._registrar_envio("prévia", "X", "casa", "r", True)
    assert "Limite" in run(s.confirmar_envio(cod))
    assert base["smtp"] == []


def test_falha_e_registrada_e_consome_codigo(base, monkeypatch):
    def quebra(*a, **k):
        raise RuntimeError("smtp caiu")

    monkeypatch.setattr(s, "_smtp_enviar", quebra)
    cod = codigo(preparar())
    assert "Falhou" in run(s.confirmar_envio(cod))
    assert "já foi usado" in run(s.confirmar_envio(cod))
    assert "smtp caiu" in s.historico_envios()


# ------------------------------------------------------- validações

@pytest.mark.parametrize("para", ["sem-arroba", "a@b", "x y@exemplo.com", "<a@exemplo.com>>", ""])
def test_destinatario_invalido(base, para):
    with pytest.raises(ValueError):
        preparar(para=para)


def test_mais_de_20_destinatarios(base):
    with pytest.raises(ValueError, match="20"):
        preparar(para=",".join(f"u{i}@exemplo.com" for i in range(21)))


@pytest.mark.parametrize("campo,valor", [("assunto", "Oi\r\nBcc: alvo@exemplo.com"), ("assunto", "a\nb"), ("de", "x@y.com\nBcc: z")])
def test_quebra_de_linha_em_cabecalho_e_recusada(base, campo, valor):
    with pytest.raises(ValueError, match="quebra de linha"):
        preparar(conta="loja", **{campo: valor})
    assert base["smtp"] == []


def test_assunto_e_corpo_obrigatorios(base):
    with pytest.raises(ValueError, match="assunto"):
        preparar(assunto=" ")
    with pytest.raises(ValueError, match="vazio"):
        preparar(corpo=" ")


def test_zepto_remetente_nao_liberado(base):
    with pytest.raises(ValueError, match="não liberado"):
        preparar(conta="loja", de="outro@exemplo.com")


def test_zepto_envia_com_token_e_remetente(base, monkeypatch):
    chamadas = []

    def handler(req):
        chamadas.append((str(req.url), req.headers.get("authorization"), json.loads(req.content)))
        return httpx.Response(200, json={"request_id": "REQ1"})

    servidor_falso(monkeypatch, handler)
    cod = codigo(preparar(conta="loja", de="financeiro@exemplo.com.br"))
    assert chamadas == []
    assert "✅" in run(s.confirmar_envio(cod))
    url, auth, corpo = chamadas[0]
    assert url == "https://api.zeptomail.com/v1.1/email"
    assert auth == "Zoho-enczapikey token-falso"
    assert corpo["from"]["address"] == "financeiro@exemplo.com.br"


def test_cco_automatico_so_quando_configurado(base, monkeypatch):
    monkeypatch.setattr(s, "COPIA_OCULTA_PARA", "arquivo@exemplo.com")
    run(s.confirmar_envio(codigo(preparar())))
    assert "arquivo@exemplo.com" in base["smtp"][0][2]
    assert "Bcc" not in base["smtp"][0][1]  # não aparece no cabeçalho


def test_smtp_monta_mensagem_sem_cabecalho_injetado(base):
    run(s.confirmar_envio(codigo(preparar(assunto="Olá mundo"))))
    msg = base["smtp"][0][1]
    assert msg["Subject"] == "Olá mundo" and msg["To"] == "amigo@exemplo.net"
    assert msg["Bcc"] is None


def test_outlook_envia_pelo_graph(base):
    cod = codigo(preparar(conta="trabalho"))
    assert base["graph"] == []
    assert "✅" in run(s.confirmar_envio(cod))
    assert base["graph"][0][1] == "/me/sendMail"


# ------------------------------------------------------- anexos / SSRF

@pytest.mark.parametrize("url", [
    "http://exemplo.com/a.pdf", "ftp://exemplo.com/a.pdf", "file:///etc/passwd",
    "https://u:p@exemplo.com/a.pdf", "https:///a.pdf",
])
def test_anexo_esquema_invalido(url, monkeypatch):
    publico(monkeypatch)
    with pytest.raises(ValueError):
        run(s._baixar_anexo_url(url))


@pytest.mark.parametrize("ip", [
    "127.0.0.1", "10.0.0.5", "172.16.3.4", "192.168.1.10", "169.254.169.254",
    "100.64.0.1", "::1", "fe80::1", "fc00::1", "::ffff:127.0.0.1",
])
def test_anexo_ip_nao_publico_bloqueado(ip, monkeypatch):
    publico(monkeypatch, ip)
    with pytest.raises(ValueError, match="não é público"):
        run(s._baixar_anexo_url("https://interno.exemplo/a.pdf"))


def test_anexo_publico_e_baixado(base, monkeypatch):
    publico(monkeypatch)
    servidor_falso(monkeypatch, lambda r: httpx.Response(200, content=PDF, headers={"content-type": "application/pdf"}))
    nome, tipo, dados = run(s._baixar_anexo_url("https://exemplo.com/docs/proposta.pdf"))
    assert (nome, tipo, dados) == ("proposta.pdf", "application/pdf", PDF)


def test_anexo_redirect_para_rede_interna_bloqueado(monkeypatch):
    visitados = []

    def resolve(host, port, **k):
        return [(2, 1, 6, "", ("169.254.169.254" if host == "interno.exemplo" else "93.184.216.34", port))]

    monkeypatch.setattr(s.socket, "getaddrinfo", resolve)

    def handler(req):
        visitados.append(req.url.host)
        return httpx.Response(302, headers={"location": "https://interno.exemplo/segredo"})

    servidor_falso(monkeypatch, handler)
    with pytest.raises(ValueError, match="não é público"):
        run(s._baixar_anexo_url("https://exemplo.com/a.pdf"))
    assert visitados == ["exemplo.com"]


def test_anexo_redirect_publico_e_seguido(monkeypatch):
    publico(monkeypatch)

    def handler(req):
        if req.url.path == "/a":
            return httpx.Response(302, headers={"location": "https://cdn.exemplo.com/b.png"})
        return httpx.Response(200, content=PNG, headers={"content-type": "image/png"})

    servidor_falso(monkeypatch, handler)
    assert run(s._baixar_anexo_url("https://exemplo.com/a"))[2] == PNG


def test_anexo_redirects_demais_e_recusado(monkeypatch):
    publico(monkeypatch)
    servidor_falso(monkeypatch, lambda r: httpx.Response(302, headers={"location": "https://exemplo.com/o"}))
    with pytest.raises(ValueError, match="demais"):
        run(s._baixar_anexo_url("https://exemplo.com/a"))


def test_anexo_limite_de_tamanho(monkeypatch):
    publico(monkeypatch)
    monkeypatch.setattr(s, "LIMITE_ANEXO_BYTES", 1000)
    servidor_falso(monkeypatch, lambda r: httpx.Response(200, content=b"0" * 5000))
    with pytest.raises(ValueError, match="limite"):
        run(s._baixar_anexo_url("https://exemplo.com/a.bin"))


def test_anexo_limite_sem_content_length(monkeypatch):
    publico(monkeypatch)
    monkeypatch.setattr(s, "LIMITE_ANEXO_BYTES", 1000)

    async def gera():
        for _ in range(10):
            yield b"0" * 400

    servidor_falso(monkeypatch, lambda r: httpx.Response(200, content=gera()))
    with pytest.raises(ValueError, match="limite"):
        run(s._baixar_anexo_url("https://exemplo.com/a.bin"))


def test_anexo_pagina_html_recusada(monkeypatch):
    publico(monkeypatch)
    servidor_falso(monkeypatch, lambda r: httpx.Response(200, content=b"<html/>", headers={"content-type": "text/html"}))
    with pytest.raises(ValueError, match="HTML"):
        run(s._baixar_anexo_url("https://exemplo.com/a"))


def test_nome_do_anexo_e_saneado(monkeypatch):
    publico(monkeypatch)
    servidor_falso(monkeypatch, lambda r: httpx.Response(200, content=PDF, headers={"content-type": "application/pdf"}))
    nome = run(s._baixar_anexo_url("https://exemplo.com/a%0d%0aBcc:x/%2e%2e%2fsegredo.pdf"))[0]
    assert "\n" not in nome and "\r" not in nome and "/" not in nome and ":" not in nome


def test_url_interna_nao_gera_pendente(base, monkeypatch):
    publico(monkeypatch, "10.0.0.8")
    with pytest.raises(ValueError):
        preparar(anexos_urls=["https://interno.exemplo/a.pdf"])
    with s._sqlite() as c:
        assert c.execute("SELECT count(*) FROM pendentes").fetchone()[0] == 0


def test_anexo_que_muda_depois_da_previa_nao_e_enviado(base, monkeypatch):
    publico(monkeypatch)
    conteudo = {"v": PDF}
    servidor_falso(monkeypatch, lambda r: httpx.Response(200, content=conteudo["v"], headers={"content-type": "application/pdf"}))
    cod = codigo(preparar(anexos_urls=["https://exemplo.com/a.pdf"]))
    conteudo["v"] = PDF + b"TROCADO"
    r = run(s.confirmar_envio(cod))
    assert "mudou" in r and base["smtp"] == []


def test_anexo_igual_e_enviado(base, monkeypatch):
    publico(monkeypatch)
    servidor_falso(monkeypatch, lambda r: httpx.Response(200, content=PDF, headers={"content-type": "application/pdf"}))
    cod = codigo(preparar(anexos_urls=["https://exemplo.com/a.pdf"]))
    assert "✅" in run(s.confirmar_envio(cod))
    assert any(p.get_filename() == "a.pdf" for p in base["smtp"][0][1].iter_attachments())
