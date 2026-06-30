import email
import imaplib
import os
import re
import smtplib
import sys
import tempfile
import unicodedata
from datetime import datetime
from email.header import decode_header
from email.message import EmailMessage

import pdfplumber
from google.oauth2 import service_account
from googleapiclient.discovery import build

from config import (
    EMAIL_PASS,
    EMAIL_USER,
    IMAP_HOST,
    IMAP_PORT,
    PASTA_EMAIL,
    SMTP_HOST,
    SMTP_PORT,
    validar_credenciais_email,
)


if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")


# ============================================================
# CONFIGURAÇÕES
# ============================================================

ASSUNTO_ALVO = "FATURA/BOLETO | MAGGI MOBILITY"
TEXTO_NOME_PDF = "Fatura"
PASTA_EMAIL_PROCESSADOS = "Multas_RH_Processados"

CAMINHO_CREDENCIAIS_GOOGLE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "Credenciais",
    "credenciais.json",
)
GOOGLE_SPREADSHEET_ID = "1FWmDdPl6_Fa9hsusHrYVhG1prV9IIywIKSUQiTBHh5g"
GOOGLE_NOME_ABA = "MULTAS_MAGGI"
GOOGLE_SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

CABECALHO_AIT = "AIT"
CABECALHO_VALOR_FATURADO = "ValorFaturado"
CABECALHO_TAXA_ADM = "TaxaADM"
DESTINATARIOS_RESUMO = [
    "douglas.lopes@smart.log.br",
    "fernanda.almeida@smart.log.br",
    "sidenei.silva@smart.log.br",
]


# ============================================================
# FUNÇÕES AUXILIARES
# ============================================================

def normalizar_texto(texto):
    texto = str(texto or "").replace("\xa0", " ").strip().lower()
    texto = unicodedata.normalize("NFD", texto)
    texto = "".join(
        caractere
        for caractere in texto
        if unicodedata.category(caractere) != "Mn"
    )
    return re.sub(r"\s+", " ", texto)


def normalizar_ait(ait):
    return re.sub(r"[^A-Z0-9]", "", str(ait or "").upper())


def decodificar_cabecalho(valor):
    if not valor:
        return ""

    partes = []

    for trecho, charset in decode_header(valor):
        if not isinstance(trecho, bytes):
            partes.append(trecho)
            continue

        try:
            partes.append(trecho.decode(charset or "utf-8", errors="replace"))
        except (LookupError, UnicodeError):
            partes.append(trecho.decode("latin1", errors="replace"))

    return "".join(partes).strip()


def assunto_corresponde(assunto):
    return normalizar_texto(ASSUNTO_ALVO) in normalizar_texto(assunto)


def nome_pdf_corresponde(nome_arquivo):
    nome_normalizado = normalizar_texto(nome_arquivo)
    return (
        nome_normalizado.endswith(".pdf")
        and normalizar_texto(TEXTO_NOME_PDF) in nome_normalizado
    )


def conectar_email():
    validar_credenciais_email()
    conexao = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT)
    conexao.login(EMAIL_USER, EMAIL_PASS)
    return conexao


def obter_conteudo_mensagem(dados_mensagem):
    return next(
        (
            item[1]
            for item in dados_mensagem
            if isinstance(item, tuple) and len(item) > 1
        ),
        None,
    )


def obter_pdfs_fatura(mensagem):
    anexos = []

    for parte in mensagem.walk():
        nome_arquivo = decodificar_cabecalho(parte.get_filename())

        if nome_arquivo and nome_pdf_corresponde(nome_arquivo):
            anexos.append((nome_arquivo, parte.get_payload(decode=True)))

    return anexos


def salvar_pdf_temporario(conteudo_pdf):
    if not conteudo_pdf:
        return None

    arquivo = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")

    try:
        arquivo.write(conteudo_pdf)
        return arquivo.name
    finally:
        arquivo.close()


def extrair_texto_pdf(caminho_pdf):
    textos_paginas = []

    with pdfplumber.open(caminho_pdf) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text() or ""

            if texto.strip():
                textos_paginas.append(texto.strip())

    return "\n".join(textos_paginas)


def extrair_multas_faturadas(texto_pdf):
    """Extrai AIT, valor faturado e taxa administrativa de cada multa."""
    texto_linear = re.sub(r"\s+", " ", texto_pdf or "").strip()
    padrao_item = re.compile(
        r"MULTA\s*:\s*AIT\s*:\s*([A-Z0-9.-]+)"
        r"(.*?)"
        r"(?=MULTA\s*:\s*AIT\s*:|$)",
        flags=re.IGNORECASE,
    )
    padrao_valor = re.compile(r"R\$\s*([0-9.]+,[0-9]{2})", re.IGNORECASE)
    padrao_taxa_adm = re.compile(
        r"TAXA\s*(?:DE\s*)?"
        r"(?:ADMINISTRATIVA|ADMINISTRAÇÃO|ADMINISTRACAO|ADM\.?).*?"
        r"R\$\s*([0-9.]+,[0-9]{2})",
        re.IGNORECASE,
    )
    multas = []

    for item in padrao_item.finditer(texto_linear):
        ait = normalizar_ait(item.group(1))
        detalhes_item = item.group(2)
        valor_encontrado = padrao_valor.search(detalhes_item)
        taxa_encontrada = padrao_taxa_adm.search(detalhes_item)

        if ait and valor_encontrado:
            multas.append({
                "ait": ait,
                "valor_faturado": f"R$ {valor_encontrado.group(1)}",
                "taxa_adm": (
                    f"R$ {taxa_encontrada.group(1)}"
                    if taxa_encontrada
                    else ""
                ),
            })

    return multas


def consolidar_multas(multas):
    """Remove repetições e separa AITs com dados divergentes."""
    dados_por_ait = {}

    for multa in multas:
        dados = dados_por_ait.setdefault(
            multa["ait"],
            {"valor_faturado": set(), "taxa_adm": set()},
        )

        for campo in ("valor_faturado", "taxa_adm"):
            valor = multa.get(campo, "")

            if valor:
                dados[campo].add(valor)

    consolidadas = {}
    conflitos = {}

    for ait, dados in dados_por_ait.items():
        campos_conflitantes = {
            campo: sorted(valores)
            for campo, valores in dados.items()
            if len(valores) > 1
        }

        if campos_conflitantes:
            conflitos[ait] = campos_conflitantes
            continue

        consolidadas[ait] = {
            campo: next(iter(valores)) if valores else ""
            for campo, valores in dados.items()
        }

    return consolidadas, conflitos


def nome_coluna_google(numero_coluna):
    nome = ""

    while numero_coluna:
        numero_coluna, resto = divmod(numero_coluna - 1, 26)
        nome = chr(65 + resto) + nome

    return nome


def localizar_coluna(cabecalhos, nome_procurado):
    procurado = normalizar_texto(nome_procurado).replace(" ", "")

    for indice, cabecalho in enumerate(cabecalhos):
        atual = normalizar_texto(cabecalho).replace(" ", "")

        if atual == procurado:
            return indice

    raise ValueError(
        f"A coluna '{nome_procurado}' não foi encontrada "
        f"na aba {GOOGLE_NOME_ABA}."
    )


def conectar_google_sheets():
    if not os.path.isfile(CAMINHO_CREDENCIAIS_GOOGLE):
        raise FileNotFoundError(
            f"Credencial do Google não encontrada: {CAMINHO_CREDENCIAIS_GOOGLE}"
        )

    credenciais = service_account.Credentials.from_service_account_file(
        CAMINHO_CREDENCIAIS_GOOGLE,
        scopes=GOOGLE_SCOPES,
    )
    return build("sheets", "v4", credentials=credenciais, cache_discovery=False)


def atualizar_google_sheets(multas_consolidadas):
    resultado = {
        "atualizados": 0,
        "ja_atualizados": 0,
        "nao_encontrados": [],
    }

    if not multas_consolidadas:
        return resultado

    servico = conectar_google_sheets()
    resposta = (
        servico.spreadsheets()
        .values()
        .get(
            spreadsheetId=GOOGLE_SPREADSHEET_ID,
            range=f"'{GOOGLE_NOME_ABA}'!A:ZZ",
            valueRenderOption="FORMATTED_VALUE",
        )
        .execute()
    )
    linhas = resposta.get("values", [])

    if not linhas:
        raise ValueError(f"A aba {GOOGLE_NOME_ABA} está vazia.")

    indice_ait = localizar_coluna(linhas[0], CABECALHO_AIT)
    indice_valor = localizar_coluna(linhas[0], CABECALHO_VALOR_FATURADO)
    indice_taxa_adm = localizar_coluna(linhas[0], CABECALHO_TAXA_ADM)
    linhas_por_ait = {}

    for numero_linha, linha in enumerate(linhas[1:], start=2):
        valor_ait = linha[indice_ait] if len(linha) > indice_ait else ""
        ait = normalizar_ait(valor_ait)

        if ait:
            linhas_por_ait.setdefault(ait, []).append((numero_linha, linha))

    atualizacoes = []
    campos_google = {
        "valor_faturado": indice_valor,
        "taxa_adm": indice_taxa_adm,
    }

    for ait, dados_multa in multas_consolidadas.items():
        ocorrencias = linhas_por_ait.get(ait, [])

        if not ocorrencias:
            resultado["nao_encontrados"].append(ait)
            continue

        for numero_linha, linha in ocorrencias:
            for campo, indice_coluna in campos_google.items():
                novo_valor = dados_multa.get(campo, "")

                # Um dado não identificado no PDF nunca apaga o que já existe.
                if not novo_valor:
                    continue

                valor_atual = (
                    linha[indice_coluna]
                    if len(linha) > indice_coluna
                    else ""
                )

                if normalizar_texto(valor_atual) == normalizar_texto(novo_valor):
                    resultado["ja_atualizados"] += 1
                    continue

                letra_coluna = nome_coluna_google(indice_coluna + 1)
                atualizacoes.append({
                    "range": (
                        f"'{GOOGLE_NOME_ABA}'!"
                        f"{letra_coluna}{numero_linha}"
                    ),
                    "majorDimension": "ROWS",
                    "values": [[novo_valor]],
                })

    if atualizacoes:
        (
            servico.spreadsheets()
            .values()
            .batchUpdate(
                spreadsheetId=GOOGLE_SPREADSHEET_ID,
                body={
                    "valueInputOption": "RAW",
                    "data": atualizacoes,
                },
            )
            .execute()
        )

    resultado["atualizados"] = len(atualizacoes)
    return resultado


def montar_resumo_final(
    totais,
    multas_extraidas,
    conflitos,
    resultado_google,
    aits_sem_taxa,
):
    aits_unicas = {multa["ait"] for multa in multas_extraidas}
    multas_para_detalhes = []
    aits_adicionadas = set()

    for multa in multas_extraidas:
        ait = multa["ait"]

        if ait in aits_adicionadas:
            continue

        aits_adicionadas.add(ait)
        multas_para_detalhes.append(multa)

    linhas = [
        "=" * 80,
        "RESUMO - FATURAS MAGGI MOBILITY",
        "=" * 80,
        f"PDFs de fatura encontrados: {totais['pdfs_encontrados']}",
        f"PDFs lidos com sucesso: {totais['pdfs_lidos']}",
        f"PDFs com erro: {totais['pdfs_com_erro']}",
        (
            f"E-mails movidos para {PASTA_EMAIL_PROCESSADOS}: "
            f"{totais['emails_movidos']}"
        ),
        f"E-mails mantidos por segurança: {totais['emails_mantidos']}",
        f"Itens de multa extraídos: {len(multas_extraidas)}",
        f"AITs únicas para validação: {len(aits_unicas)}",
        f"Campos atualizados no Sheets: {resultado_google['atualizados']}",
        (
            "Campos que já estavam atualizados: "
            f"{resultado_google['ja_atualizados']}"
        ),
        f"AITs não encontradas: {len(resultado_google['nao_encontrados'])}",
        f"AITs sem TaxaADM identificada: {len(aits_sem_taxa)}",
        f"AITs com valores conflitantes: {len(conflitos)}",
        "",
        "-" * 80,
        "DETALHES DOS PROCESSADOS",
        "-" * 80,
        "",
    ]

    if multas_para_detalhes:
        for multa in multas_para_detalhes:
            linhas.append(
                f"AIT: {multa['ait']} | "
                f"ValorFaturado: {multa['valor_faturado']} | "
                f"TaxaADM: {multa.get('taxa_adm') or 'Não identificada'}"
            )
    else:
        linhas.append("Nenhuma multa foi extraída dos PDFs.")

    linhas.extend([
        "",
        "-" * 80,
        "DETALHES DAS PENDÊNCIAS",
        "-" * 80,
    ])

    tem_pendencias = bool(
        resultado_google["nao_encontrados"]
        or aits_sem_taxa
        or conflitos
    )

    if not tem_pendencias:
        linhas.append("Nenhuma pendência identificada.")

    for ait in resultado_google["nao_encontrados"]:
        linhas.append(f"NÃO ENCONTRADA | AIT: {ait}")

    for ait in aits_sem_taxa:
        linhas.append(f"TAXA NÃO IDENTIFICADA | AIT: {ait}")

    for ait, campos in conflitos.items():
        detalhes = " | ".join(
            f"{campo}: {', '.join(valores)}"
            for campo, valores in campos.items()
        )
        linhas.append(f"CONFLITO | AIT: {ait} | {detalhes}")

    linhas.extend([
        f"Término: {datetime.now():%d/%m/%Y %H:%M:%S}",
        "=" * 80,
    ])
    return "\n".join(linhas)


def enviar_resumo_email(conteudo_resumo):
    validar_credenciais_email()
    mensagem = EmailMessage()
    mensagem["From"] = EMAIL_USER
    mensagem["To"] = ", ".join(DESTINATARIOS_RESUMO)
    mensagem["Subject"] = (
        "Resumo de faturamento de multas - MAGGI MOBILITY - "
        f"{datetime.now():%d/%m/%Y %H:%M}"
    )
    mensagem.set_content(conteudo_resumo)

    with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, timeout=30) as smtp:
        smtp.login(EMAIL_USER, EMAIL_PASS)
        smtp.send_message(mensagem)


def mover_emails_processados(emails_uid):
    if not emails_uid:
        return 0, 0

    movidos = 0
    falhas = 0
    conexao = conectar_email()

    try:
        status, _ = conexao.select(PASTA_EMAIL)

        if status != "OK":
            return 0, len(emails_uid)

        for email_uid in emails_uid:
            status, _ = conexao.uid(
                "MOVE",
                email_uid,
                PASTA_EMAIL_PROCESSADOS,
            )

            if status == "OK":
                movidos += 1
            else:
                falhas += 1
    finally:
        try:
            conexao.logout()
        except Exception:
            pass

    return movidos, falhas


# ============================================================
# PROCESSAMENTO
# ============================================================

def processar_pdf(nome_arquivo, conteudo_pdf):
    caminho_pdf = None

    try:
        caminho_pdf = salvar_pdf_temporario(conteudo_pdf)

        if not caminho_pdf:
            raise ValueError("O anexo PDF está vazio.")

        texto_pdf = extrair_texto_pdf(caminho_pdf)

        if not texto_pdf:
            raise ValueError(
                "PDF sem texto extraível; o documento pode estar escaneado."
            )

        multas = extrair_multas_faturadas(texto_pdf)

        if not multas:
            raise ValueError("Nenhuma multa foi identificada no PDF.")

        print(f"PDF lido: {nome_arquivo}")
        print(f"Multas encontradas: {len(multas)}")

        for multa in multas:
            print(
                f"AIT: {multa['ait']} | "
                f"ValorFaturado: {multa['valor_faturado']} | "
                f"TaxaADM: {multa['taxa_adm'] or 'Não identificada'}"
            )

        return multas
    finally:
        if caminho_pdf and os.path.exists(caminho_pdf):
            try:
                os.remove(caminho_pdf)
            except OSError:
                pass


def processar_emails_fatura():
    print("=" * 80)
    print("LEITURA DE FATURAS MAGGI MOBILITY")
    print("=" * 80)
    print(f"E-mail: {EMAIL_USER}")
    print(f"Pasta: {PASTA_EMAIL}")
    print(f"Assunto buscado: {ASSUNTO_ALVO}")
    print(f"Google Sheets: {GOOGLE_NOME_ABA}")
    print("=" * 80)

    totais = {
        "emails": 0,
        "emails_sem_pdf": 0,
        "emails_multiplos_pdfs": 0,
        "pdfs_encontrados": 0,
        "pdfs_lidos": 0,
        "pdfs_com_erro": 0,
        "emails_movidos": 0,
        "emails_mantidos": 0,
    }
    multas_extraidas = []
    emails_candidatos = []
    conexao = conectar_email()

    try:
        status, _ = conexao.select(PASTA_EMAIL)

        if status != "OK":
            raise RuntimeError(f"Não foi possível acessar a pasta {PASTA_EMAIL}.")

        status, resposta = conexao.uid("search", None, "ALL")

        if status != "OK":
            raise RuntimeError("Não foi possível pesquisar os e-mails.")

        for email_uid in resposta[0].split():
            status, dados = conexao.uid("fetch", email_uid, "(BODY.PEEK[])")

            if status != "OK" or not dados:
                continue

            conteudo = obter_conteudo_mensagem(dados)

            if not conteudo:
                continue

            mensagem = email.message_from_bytes(conteudo)
            assunto = decodificar_cabecalho(mensagem.get("Subject", ""))

            if not assunto_corresponde(assunto):
                continue

            totais["emails"] += 1
            anexos = obter_pdfs_fatura(mensagem)
            totais["pdfs_encontrados"] += len(anexos)

            print()
            print("-" * 80)
            print("E-MAIL ENCONTRADO")
            print(f"Assunto: {assunto}")
            print("-" * 80)

            if not anexos:
                totais["emails_sem_pdf"] += 1
                print("Nenhum PDF com 'Fatura' no nome foi encontrado.")
                continue

            if len(anexos) == 1:
                print("Validação: 1 PDF de fatura encontrado.")
            else:
                totais["emails_multiplos_pdfs"] += 1
                print(
                    f"ATENÇÃO: {len(anexos)} PDFs de fatura encontrados. "
                    "Todos serão validados."
                )

            multas_email = []
            email_com_erro = False

            for nome_arquivo, conteudo_pdf in anexos:
                try:
                    multas_pdf = processar_pdf(nome_arquivo, conteudo_pdf)
                    multas_extraidas.extend(multas_pdf)
                    multas_email.extend(multas_pdf)
                    totais["pdfs_lidos"] += 1
                except Exception as erro_pdf:
                    email_com_erro = True
                    totais["pdfs_com_erro"] += 1
                    print(f"Erro ao processar {nome_arquivo}: {erro_pdf}")

            if not email_com_erro and multas_email:
                emails_candidatos.append({
                    "uid": email_uid,
                    "aits": {multa["ait"] for multa in multas_email},
                })
    finally:
        try:
            conexao.logout()
        except Exception:
            pass

    multas_consolidadas, conflitos = consolidar_multas(multas_extraidas)
    resultado_google = atualizar_google_sheets(multas_consolidadas)
    aits_sem_taxa = [
        ait
        for ait, dados in multas_consolidadas.items()
        if not dados.get("taxa_adm")
    ]
    aits_pendentes = (
        set(resultado_google["nao_encontrados"])
        | set(aits_sem_taxa)
        | set(conflitos)
    )
    emails_para_mover = [
        email_processado["uid"]
        for email_processado in emails_candidatos
        if not email_processado["aits"].intersection(aits_pendentes)
    ]

    try:
        movidos, falhas_movimentacao = mover_emails_processados(
            emails_para_mover
        )
    except Exception as erro_movimentacao:
        movidos = 0
        falhas_movimentacao = len(emails_para_mover)
        print(
            "ATENÇÃO: não foi possível mover os e-mails processados: "
            f"{erro_movimentacao}"
        )

    totais["emails_movidos"] = movidos
    totais["emails_mantidos"] = totais["emails"] - movidos

    if falhas_movimentacao:
        print(
            "ATENÇÃO: e-mails que não puderam ser movidos: "
            f"{falhas_movimentacao}"
        )

    resumo_final = montar_resumo_final(
        totais,
        multas_extraidas,
        conflitos,
        resultado_google,
        aits_sem_taxa,
    )
    if multas_extraidas:
        linha_destinatarios = (
            "Resumo enviado para: "
            f"{', '.join(DESTINATARIOS_RESUMO)}"
        )
        resumo_enviado = f"{resumo_final}\n{linha_destinatarios}"

        try:
            enviar_resumo_email(resumo_enviado)
            print()
            print(resumo_enviado)
        except Exception as erro_email:
            print()
            print(resumo_final)
            print(
                "ATENÇÃO: não foi possível enviar o resumo por e-mail: "
                f"{erro_email}"
            )
    else:
        print()
        print(resumo_final)
        print("Resumo não enviado: nenhum e-mail com dados foi processado.")


if __name__ == "__main__":
    try:
        processar_emails_fatura()
    except Exception as erro:
        print()
        print("=" * 80)
        print("ERRO NO PROCESSAMENTO")
        print("=" * 80)
        print(erro)
        print("=" * 80)
        sys.exit(1)

    sys.exit(0)
