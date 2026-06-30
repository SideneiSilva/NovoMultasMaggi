import os


def carregar_env(caminho=".env"):
    if not os.path.exists(caminho):
        return

    with open(caminho, "r", encoding="utf-8") as arquivo:
        for linha in arquivo:
            linha = linha.strip()

            if not linha or linha.startswith("#") or "=" not in linha:
                continue

            chave, valor = linha.split("=", 1)
            os.environ.setdefault(chave.strip(), valor.strip().strip('"').strip("'"))


carregar_env()

EMAIL_USER = os.getenv("EMAIL_USER", "")
EMAIL_PASS = os.getenv("EMAIL_PASS", "")

IMAP_HOST = os.getenv("IMAP_HOST", "imap.zoho.com")
IMAP_PORT = int(os.getenv("IMAP_PORT", "993"))
SMTP_HOST = os.getenv("SMTP_HOST", "smtp.zoho.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "465"))
PASTA_EMAIL = os.getenv("PASTA_EMAIL", "INBOX")
ASSUNTO_ALVO = os.getenv("ASSUNTO_ALVO", "Informação de Autuação")
EMAIL_RELATORIO_DESTINO = os.getenv(
    "EMAIL_RELATORIO_DESTINO",
    (
        "douglas.lopes@smart.log.br,"
        "fernanda.almeida@smart.log.br,"
        "sidenei.silva@smart.log.br"
    ),
)


def validar_credenciais_email():
    if not EMAIL_USER or EMAIL_USER == "seu_email@smart.log.br":
        raise Exception("Configure EMAIL_USER no arquivo .env.")

    if not EMAIL_PASS or EMAIL_PASS == "sua_senha_de_aplicativo_do_zoho":
        raise Exception("Configure EMAIL_PASS no arquivo .env.")
