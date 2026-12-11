import json
import os

# Tudo fictício: nenhuma conta, senha ou domínio reais.
os.environ["MCP_SECRET"] = "s" * 40
os.environ["SENHA_CASA"] = "senhafalsa"
os.environ["CONTAS_JSON"] = json.dumps([
    {"apelido": "casa", "provedor": "gmail", "email": "pessoa@exemplo.com", "senha_env": "SENHA_CASA"},
    {"apelido": "trabalho", "provedor": "outlook", "email": "pessoa@exemplo.org", "tenant": "consumers"},
    {"apelido": "loja", "provedor": "zeptomail", "nome": "Loja Exemplo",
     "remetentes": ["contato@exemplo.com.br", "financeiro@exemplo.com.br"]},
    {"apelido": "antiga", "provedor": "gmail", "email": "antiga@exemplo.com", "senha_env": "SENHA_ANTIGA", "envio": False},
])
os.environ["ZEPTO_TOKEN"] = "token-falso"
os.environ["DATA_DIR"] = "/tmp/email-mcp-testes"
