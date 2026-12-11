<p align="center"><img src="docs/images/banner.svg" alt="email-mcp" width="100%"></p>

<p align="center">
  <a href="https://github.com/RicardovSantos/email-mcp/actions/workflows/ci.yml"><img src="https://github.com/RicardovSantos/email-mcp/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <img src="https://img.shields.io/badge/python-3.12-3776ab" alt="Python 3.12">
  <img src="https://img.shields.io/badge/licen%C3%A7a-MIT-green" alt="MIT">
</p>

Servidor [MCP](https://modelcontextprotocol.io) que dá ao Claude (ou a outro cliente MCP) acesso às suas **contas de e-mail**: ler e buscar em várias contas de uma vez, enviar e mover para a Lixeira com restauração.

**Leitura livre. Enviar sempre passa por prévia + código + confirmação. Apagar só move para a Lixeira e vem desligado.**

```
Cliente MCP ──(MCP)──> email-mcp ──┬──> Gmail / IMAP genérico   (IMAP + SMTP com senha de app)
                                   ├──> Outlook / Microsoft 365 (Microsoft Graph, login uma vez)
                                   └──> ZeptoMail               (só envio, remetentes do seu domínio)
```

<p align="center"><img src="docs/images/fluxo-confirmacao.svg" alt="Nenhum envio sai sem prévia, código e confirmação" width="90%"></p>

> **Atenção:** este servidor lê sua caixa de entrada e pode enviar e-mails em seu nome. E-mail é a porta de entrada mais comum de *prompt injection*. Leia o [SECURITY.md](SECURITY.md) antes de ligar.

## Por que eu fiz este MCP

| Problema | Solução |
|---|---|
| Meus e-mails ficam espalhados em várias contas, e eu queria enviar pelo domínio da empresa sem abrir cada caixa. | Leitura unificada com uma referência curta por e-mail, envio pelo domínio com prévia e confirmação, e apagar que só manda para a Lixeira, em lote que dá para restaurar. |

## Ferramentas

| Grupo | Ferramenta | O que faz |
|---|---|---|
| Leitura | `listar_contas` | Contas configuradas, o que cada uma faz e se está conectada |
| | `nao_lidos` | Não lidos de todas as contas de uma vez |
| | `buscar_emails` | Busca por termo, remetente, assunto, datas, marketing, pasta (no Gmail aceita a sintaxe de busca do Gmail) |
| | `ler_email`, `ler_conversa` | Lê um e-mail ou o fio inteiro. Avisa quando o "Responder para" difere do remetente |
| | `baixar_anexo` | Mostra imagem; extrai texto de PDF e de arquivos de texto |
| | `marcar_como_lido` | Marca como lido ou não lido |
| Envio | `preparar_envio` | **Só prepara**: valida tudo e devolve prévia + código. Responde no mesmo fio com `responder_a` |
| | `confirmar_envio` | Envia de verdade, depois do OK do usuário. Código de uso único |
| | `cancelar_envio`, `historico_envios` | Descarta uma prévia; histórico com falhas |
| Lixeira | `apagar_email`, `apagar_emails_em_lote` | Move para a Lixeira (**só com `APAGAR_LIGADO=true`**). Lote exige filtro |
| | `restaurar_emails`, `historico_limpezas` | Desfaz um lote inteiro |
| Conexão | `conectar_outlook`, `concluir_conexao_outlook` | Login Microsoft por código no navegador (uma vez por conta) |
| | `status_do_servico` | Testa o login em cada conta e mostra os interruptores |

Cada e-mail aparece com uma referência curta `E-xxxxxxxx`, usada nas outras ferramentas. Não existe exclusão permanente: os provedores esvaziam a Lixeira sozinhos (cerca de 30 dias).

Travas: limite de envios por hora (`LIMITE_ENVIOS_HORA`), no máximo 20 destinatários por e-mail, cabeçalhos sem quebra de linha, lote de no máximo `LIMITE_LOTE` e-mails, lote sem filtro recusado, cópia oculta opcional de tudo que sai (`COPIA_OCULTA_PARA`).

## Configuração

Copie `.env.example` para `.env`. **Segredos só vão no `.env` ou no painel de variáveis do servidor, nunca no Git.**

| Variável | O que é | Segredo? |
|---|---|---|
| `MCP_SECRET` | Segmento secreto da URL (24+ caracteres). **Obrigatório**; sem ele o servidor não sobe. `openssl rand -hex 24` | **Sim** |
| `CONTAS_JSON` | Lista das contas em JSON (apelido, provedor, e-mail…). As senhas ficam em variáveis próprias, citadas em `senha_env` | Não (sem senhas) |
| `SENHA_*` (nomes à sua escolha) | Senha de app de cada conta Gmail/IMAP | **Sim** |
| `ZEPTO_TOKEN` | Token "Send Mail" do ZeptoMail | **Sim** |
| `MS_CLIENT_ID` | ID do app no Azure (Outlook/Microsoft 365) | Não |
| `ENVIO_LIGADO`, `APAGAR_LIGADO` | Interruptores. **Padrão: desligados** | Não |
| `LIMITE_ENVIOS_HORA`, `LIMITE_LOTE`, `COPIA_OCULTA_PARA`, `LIMITE_ANEXO_MB`, `VALIDADE_CODIGO_MIN`, `FUSO`, `DATA_DIR`, `PORT`, `ZEPTO_URL` | Opcionais (padrões em `.env.example`) | Não |

### Gmail
1. Ative a verificação em duas etapas na conta Google.
2. Em `myaccount.google.com/apppasswords`, crie uma senha de app e coloque as 16 letras na variável da conta.

### Outlook, Hotmail e Microsoft 365
1. No portal do Azure → **Registros de aplicativo** → novo registro (contas organizacionais e pessoais, sem URI de redirecionamento).
2. Em **Autenticação**, permita *fluxos de cliente público*. Em **Permissões de API** (Graph, delegadas): `Mail.ReadWrite`, `Mail.Send`, `User.Read`.
3. Copie o ID do aplicativo para `MS_CLIENT_ID`. Depois do deploy, peça "conecta o outlook": você digita um código em `microsoft.com/devicelogin`. O token fica em `/data` (permissão 600) e se renova sozinho.

Contas de faculdade/empresa podem exigir aprovação do administrador do tenant.

### ZeptoMail (só envio)
Pegue o token *Send Mail* do seu Mail Agent e liste em `remetentes` apenas endereços do domínio verificado.

### Subir

```bash
docker compose up -d --build
```

O endpoint é `https://SEU-DOMINIO/<MCP_SECRET>/mcp`; qualquer outro caminho devolve 404 e `/health` responde sem segredo. Publique atrás de proxy reverso com HTTPS e monte um volume em `/data`. Adicione como *conector personalizado* no cliente MCP.

**Ordem de liberação recomendada:** suba com envio e apagar desligados e teste `status_do_servico` e `nao_lidos`; depois `APAGAR_LIGADO=true` (teste apagar e restaurar um e-mail); por fim `ENVIO_LIGADO=true` e mande um teste para você mesmo.

## Anexos de envio

Passe **URLs https públicas que devolvam o arquivo direto**. O servidor baixa o arquivo (host público, redirects validados, limite de tamanho), guarda o hash na prévia e **recusa o envio se o arquivo mudar** entre a prévia e a confirmação.

## Testes

```bash
pip install -r requirements.txt pytest
python -m pytest -q
```

Os testes não usam contas, rede nem banco reais: simulam IMAP/SMTP, Graph e ZeptoMail.

## Licença

MIT. Veja [LICENSE](LICENSE).
