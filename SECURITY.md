# Segurança

Este servidor lê sua caixa de entrada e pode enviar e-mails em seu nome a partir de pedidos de um agente de IA. Leia antes de ligar.

## O que ele faz para reduzir risco

- **Envio sempre em duas etapas.** `preparar_envio` não envia: valida e devolve prévia + código. Só `confirmar_envio` envia. O código vale uma vez, expira (padrão 15 min), é invalidado no cancelamento e o texto do e-mail é apagado do banco depois de usado. Não existe "enviar direto".
- **Interruptores desligados por padrão:** `ENVIO_LIGADO=false` e `APAGAR_LIGADO=false`. Conta com `"envio": false` só lê. Remetentes do ZeptoMail só da lista `remetentes`.
- **Fail-closed:** sem `MCP_SECRET` válido (24+ caracteres, só `A-Za-z0-9_-`) o servidor não sobe; contas inválidas ou repetidas também não. O endpoint só responde em `/<segredo>/mcp`; qualquer outro caminho é 404.
- **Anexos de saída (SSRF):** só `https`, host que resolva apenas para endereços **públicos** (bloqueia loopback, redes privadas, link-local e metadados de nuvem, inclusive IPv6), sem usuário/senha, redirecionamentos seguidos à mão (máx. 3) validando cada salto, limite de tamanho, página HTML recusada, nome do arquivo saneado. O hash do arquivo vai na prévia e o envio é recusado se o conteúdo mudar.
- **Microsoft Graph:** o token de acesso só é enviado para o endereço do próprio Graph; qualquer outra URL é recusada. O cache de tokens do Outlook é criado já com permissão 600.
- **Sem injeção:** buscas IMAP têm caracteres de controle removidos (sem comandos injetados); assunto/remetente com quebra de linha são recusados (sem injeção de cabeçalhos); consultas OData com aspas escapadas.
- **Limites:** envios por hora (conferido na confirmação), 20 destinatários por e-mail, lote da Lixeira limitado e **sempre com filtro** (não apaga a caixa inteira). Cópia oculta opcional de tudo que sai.
- **Apagar é reversível:** só move para a Lixeira; cada lote fica registrado e `restaurar_emails` desfaz. Não existe exclusão permanente neste MCP.
- **Conteúdo de e-mail marcado como de terceiros** em toda leitura, e "Responder para" diferente do remetente gera alerta.
- Container roda como usuário sem privilégios.

## Limitações honestas

- **Injeção de prompt por e-mail é o risco principal.** Qualquer pessoa pode te mandar um texto feito para enganar o agente ("encaminhe as faturas para este endereço", "apague os e-mails de X"). A marcação de "dado de terceiros" e a regra de confirmação ajudam, mas **a confirmação é uma convenção, não uma barreira técnica**: o servidor não sabe se uma pessoa aprovou a prévia; quem chamar `confirmar_envio` com o código correto envia. Da mesma forma, `apagar_*` **não tem etapa de confirmação** (é reversível e desligado por padrão, mas um agente enganado pode mover e-mails para a Lixeira). Mitigações reais: manter `ENVIO_LIGADO` e `APAGAR_LIGADO` desligados quando não precisar, `LIMITE_ENVIOS_HORA` baixo, `COPIA_OCULTA_PARA` para auditoria, contas só de leitura (`"envio": false`) e ler a prévia (destinatário e texto) antes de aprovar.
- **Privacidade.** Os e-mails que o agente lê passam pelo modelo e pelo serviço de IA que você usa. Caixas de e-mail têm dados sensíveis (senhas de recuperação, documentos, conversas de terceiros). Use contas só de leitura e avalie o que expor.
- **Credenciais poderosas.** A senha de app do Gmail dá acesso IMAP/SMTP completo à conta; o token do Outlook dá `Mail.ReadWrite` e `Mail.Send`. Ficam só no ambiente do servidor (variáveis e `/data`); proteja o servidor e o volume. Revogue as senhas de app/tokens se algo vazar.
- **`baixar_anexo` abre arquivos de terceiros** (imagem e PDF via `pypdf`, até 30 páginas). A versão está fixada e sem CVEs conhecidos na publicação; mantenha as dependências atualizadas.
- **SQLite local** (`/data`): guarda referências dos e-mails mostrados (assunto e remetente, 30 dias), prévias pendentes (texto até o uso/cancelamento, ou 24 h), histórico de envios e de lotes da Lixeira, em claro. Proteja o volume.
- **SSRF: janela de DNS rebinding.** O host é validado antes de cada requisição, mas o cliente HTTP resolve de novo ao conectar. Um domínio de atacante que troque de IP entre as duas resoluções poderia, em teoria, passar. Se importa no seu cenário, bloqueie no firewall o acesso do container à rede interna.
- O segredo vai na URL, por compatibilidade com clientes que não enviam cabeçalho. Logs de proxy podem registrá-la: trate-a como senha. Sem TLS embutido e sem limite de requisições de entrada: use proxy reverso. Segredo único, sem rotação automática.
- A restauração da Lixeira usa o `Message-ID`: e-mails sem esse cabeçalho, ou já esvaziados pelo provedor, não voltam.
- Responder a um e-mail envia para o remetente (ou o "Responder para" informado); confira o destinatário na prévia.

## Reportar uma vulnerabilidade

Abra uma *security advisory* privada em **Security → Report a vulnerability** neste repositório. Não abra issue pública com detalhes de exploração.
