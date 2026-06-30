import os
import re
import imaplib
import smtplib
import email
import pdfplumber
import tempfile
import unicodedata
import sys
from io import StringIO
from datetime import date, datetime, timedelta
from contextlib import redirect_stdout
from email.header import decode_header
from email.message import EmailMessage
from email.utils import parsedate_to_datetime

from google.oauth2 import service_account
from googleapiclient.discovery import build
from openpyxl import load_workbook
from config import (
    ASSUNTO_ALVO,
    EMAIL_RELATORIO_DESTINO,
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


# PDFs que NÃO devem ser lidos
IGNORAR_PDF_COM_NOME = [
    "autuacao",
    "autuação",
    "fici"
]

CAMINHO_PLANILHA = r"S:\Recursos Humanos\Controle_Multas\Novo_Leitor_Emails_MultasMaggi.xlsx"
PASTA_EMAIL_PROCESSADOS = "Multas_RH_Processados"
CAMINHO_CREDENCIAIS_GOOGLE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "Credenciais",
    "credenciais.json",
)
GOOGLE_SPREADSHEET_ID = "1FWmDdPl6_Fa9hsusHrYVhG1prV9IIywIKSUQiTBHh5g"
GOOGLE_SPREADSHEET_ID_EMBARCADOR = "1-BoeN9ZzlW2kkxZh9J2138ZwPWbhcakvWPie-XFOfWo"
GOOGLE_NOME_ABA = "MULTAS_MAGGI"
GOOGLE_NOME_ABA_EMBARCADOR = "Tela Embarcador"
GOOGLE_SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
DIRETORIO_RELATORIOS = os.path.dirname(os.path.abspath(__file__))
DIAS_RETROATIVOS_EMBARCADOR = 10
VALOR_NAO_ENCONTRADO = "Não encontrado"

COLUNAS_PLANILHA = [
    "DataEmail",
    "DataAutuacao",
    "DataLimDefesa",
    "AIT",
    "Placa",
    "Valor",
    "Descricao",
]

COLUNAS_GOOGLE_MULTAS = COLUNAS_PLANILHA + [
    "operacao",
    "nome_motorista",
    "agencia",
    "data_expedicao_encontrada",
]


# ============================================================
# FUNÇÕES AUXILIARES
# ============================================================

def normalizar_texto(texto):
    if not texto:
        return ""

    try:
        texto = texto.encode("latin1").decode("utf-8")
    except UnicodeError:
        pass

    texto = texto.lower()
    texto = unicodedata.normalize("NFD", texto)
    texto = "".join(caractere for caractere in texto if unicodedata.category(caractere) != "Mn")
    return texto


def normalizar_chave(valor):
    valor = normalizar_texto(valor)
    valor = re.sub(r"[^a-z0-9_ ]", " ", valor)
    valor = re.sub(r"\s+", "_", valor)
    return valor.strip("_")


def normalizar_placa(placa):
    placa = limpar_texto(placa).upper()
    return re.sub(r"[^A-Z0-9]", "", placa)


def limpar_texto(texto):
    if texto is None:
        return ""

    texto = texto.replace("\xa0", " ")
    texto = re.sub(r"[ \t]+", " ", texto)
    texto = re.sub(r"\n{2,}", "\n", texto)
    return texto.strip()


def converter_data_generica(valor):
    if valor in (None, ""):
        return None

    if isinstance(valor, datetime):
        return valor.date()

    if isinstance(valor, date):
        return valor

    valor = limpar_texto(str(valor))
    if not valor:
        return None

    if "T" in valor:
        valor = valor.split("T")[0]

    formatos = [
        "%d/%m/%Y",
        "%d/%m/%y",
        "%Y-%m-%d",
        "%d-%m-%Y",
        "%m/%d/%Y",
    ]

    for formato in formatos:
        try:
            return datetime.strptime(valor, formato).date()
        except ValueError:
            pass

    resultado_br = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", valor)
    if resultado_br:
        try:
            return datetime(
                int(resultado_br.group(3)),
                int(resultado_br.group(2)),
                int(resultado_br.group(1)),
            ).date()
        except ValueError:
            return None

    resultado_iso = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", valor)
    if resultado_iso:
        try:
            return datetime(
                int(resultado_iso.group(1)),
                int(resultado_iso.group(2)),
                int(resultado_iso.group(3)),
            ).date()
        except ValueError:
            return None

    return None


def nome_coluna_google(numero_coluna):
    nome = ""

    while numero_coluna:
        numero_coluna, resto = divmod(numero_coluna - 1, 26)
        nome = chr(65 + resto) + nome

    return nome


def preparar_texto_extracao(texto):
    texto = limpar_texto(texto)
    texto = normalizar_texto(texto)
    texto = texto.upper()
    texto = re.sub(r"[ \t]+", " ", texto)
    return texto


def decodificar_texto_email(valor):
    if not valor:
        return ""

    partes = decode_header(valor)
    resultado = ""

    for texto, charset in partes:
        if isinstance(texto, bytes):
            try:
                resultado += texto.decode(charset or "utf-8", errors="ignore")
            except Exception:
                resultado += texto.decode("latin1", errors="ignore")
        else:
            resultado += texto

    return resultado.strip()


def conectar_email():
    validar_credenciais_email()

    mail = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT)
    mail.login(EMAIL_USER, EMAIL_PASS)
    return mail


def nome_pdf_deve_ser_ignorado(nome_arquivo):
    nome_normalizado = normalizar_texto(nome_arquivo)

    for termo in IGNORAR_PDF_COM_NOME:
        if normalizar_texto(termo) in nome_normalizado:
            return True

    return False


def extrair_texto_pdf(caminho_pdf):
    textos = []

    with pdfplumber.open(caminho_pdf) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text()
            if texto:
                textos.append(texto)

    return limpar_texto("\n".join(textos))


def regex_primeiro(texto, padrao, flags=re.IGNORECASE | re.DOTALL):
    resultado = re.search(padrao, texto, flags)
    if resultado:
        return limpar_texto(resultado.group(1))
    return ""


def extrair_ait_nome_arquivo(nome_arquivo):
    resultado = re.search(r"\b([A-Z0-9]{8,})[_\-. ]", nome_arquivo.upper())
    if resultado:
        return resultado.group(1)
    return ""


def limpar_descricao_infracao(descricao):
    descricao = re.sub(
        r"DATA LIMITE PARA (?:IDENTIFICACAO DO CONDUTOR INFRATOR|INTERPOSICAO DE DEFESA PREVIA)",
        "",
        descricao,
        flags=re.IGNORECASE,
    )
    descricao = re.sub(r"\b\d{2}/\d{2}/\d{4}\b", "", descricao)
    descricao = re.sub(r"^[\s:;|\-]+", "", descricao)
    descricao = re.sub(r"\s+", " ", descricao)
    return limpar_texto(descricao)


def extrair_dados_autuacao(texto_pdf, ait_fallback=""):
    texto = preparar_texto_extracao(texto_pdf)

    dados = {
        "ait": ait_fallback,
        "placa": "",
        "data_notificacao_autuacao": "",
        "data_limite_defesa_previa": "",
        "valor_multa": "",
        "descricao_infracao": ""
    }

    dados["ait"] = regex_primeiro(
        texto,
        r"IDENTIFICACAO DO AUTO DE INFRACAO.*?\n([A-Z0-9]{8,})"
    ) or ait_fallback

    dados["placa"] = regex_primeiro(
        texto,
        r"\bPLACA\b[\s\S]{0,120}?([A-Z]{3}[0-9][A-Z0-9][0-9]{2})"
    )

    dados["data_notificacao_autuacao"] = regex_primeiro(
        texto,
        r"DATA DA NOTIFICACAO DA AUTUACAO[\s\S]{0,120}?(\d{2}/\d{2}/\d{4})"
    )

    dados["data_limite_defesa_previa"] = regex_primeiro(
        texto,
        r"DATA LIMITE PARA INTERPOSICAO DE DEFESA PREVIA[\s\S]{0,120}?(\d{2}/\d{2}/\d{4})"
    )

    dados["valor_multa"] = regex_primeiro(
        texto,
        r"VALOR DA MULTA[\s\S]{0,80}?(R\$\s*[\d.,]+)"
    )

    dados["descricao_infracao"] = regex_primeiro(
        texto,
        r"DESCRICAO DA INFRACAO\s*:?\s*([\s\S]*?)"
        r"(?=MEDICAO REALIZADA|VALOR CONSIDERADO|LIMITE REGULAMENTADO|NUMERO RENAINF|$)"
    )

    dados["descricao_infracao"] = limpar_descricao_infracao(dados["descricao_infracao"])

    return dados


def salvar_anexo_pdf_temporario(parte, nome_arquivo):
    conteudo = parte.get_payload(decode=True)

    if not conteudo:
        return None

    nome_seguro = re.sub(r'[\\/*?:"<>|]', "_", nome_arquivo)

    caminho_pdf = os.path.join(
        tempfile.gettempdir(),
        nome_seguro
    )

    with open(caminho_pdf, "wb") as f:
        f.write(conteudo)

    return caminho_pdf


def converter_data_excel(valor):
    if not valor:
        return None

    try:
        return datetime.strptime(valor, "%d/%m/%Y").date()
    except ValueError:
        return valor


def extrair_data_email(msg):
    data_cabecalho = msg.get("Date", "")

    try:
        return parsedate_to_datetime(data_cabecalho).date()
    except (TypeError, ValueError, OverflowError):
        return None


def converter_valor_excel(valor):
    if not valor:
        return None

    valor_limpo = re.sub(r"[^\d,.-]", "", valor)

    if "," in valor_limpo:
        valor_limpo = valor_limpo.replace(".", "").replace(",", ".")

    try:
        return float(valor_limpo)
    except ValueError:
        return valor


def abrir_planilha():
    if not os.path.isfile(CAMINHO_PLANILHA):
        raise FileNotFoundError(f"Planilha não encontrada: {CAMINHO_PLANILHA}")

    workbook = load_workbook(CAMINHO_PLANILHA)
    planilha = next(
        (
            aba
            for aba in workbook.worksheets
            if [aba.cell(row=1, column=coluna).value for coluna in range(1, 8)]
            == COLUNAS_PLANILHA
        ),
        None,
    )

    if planilha is None:
        cabecalhos_por_aba = {
            aba.title: [aba.cell(row=1, column=coluna).value for coluna in range(1, 8)]
            for aba in workbook.worksheets
        }
        raise ValueError(
            "Nenhuma aba possui as sete colunas esperadas na primeira linha. "
            f"Encontrado: {cabecalhos_por_aba}"
        )

    aits_existentes = {
        str(planilha.cell(row=linha, column=4).value).strip().upper()
        for linha in range(2, planilha.max_row + 1)
        if planilha.cell(row=linha, column=4).value not in (None, "")
    }

    return workbook, planilha, aits_existentes


def adicionar_dados_planilha(planilha, dados_extraidos, data_email, aits_existentes):
    ait = dados_extraidos["ait"].strip().upper()

    if ait and ait in aits_existentes:
        return False

    valores = [
        data_email,
        converter_data_excel(dados_extraidos["data_notificacao_autuacao"]),
        converter_data_excel(dados_extraidos["data_limite_defesa_previa"]),
        ait,
        dados_extraidos["placa"],
        converter_valor_excel(dados_extraidos["valor_multa"]),
        dados_extraidos["descricao_infracao"],
    ]

    nova_linha = primeira_linha_vazia_excel(planilha)
    for coluna, valor in enumerate(valores, start=1):
        planilha.cell(row=nova_linha, column=coluna, value=valor)

    for coluna_data in (1, 2, 3):
        planilha.cell(row=nova_linha, column=coluna_data).number_format = "dd/mm/yyyy"
    planilha.cell(row=nova_linha, column=6).number_format = 'R$ #,##0.00'

    if ait:
        aits_existentes.add(ait)

    return True


def primeira_linha_vazia_excel(planilha):
    for linha in range(2, planilha.max_row + 1):
        if all(
            planilha.cell(row=linha, column=coluna).value in (None, "")
            for coluna in range(1, 8)
        ):
            return linha

    return max(2, planilha.max_row + 1)


def obter_aits_salvos_na_planilha():
    workbook, _, aits_salvos = abrir_planilha()
    workbook.close()
    return aits_salvos


def mover_email_processado(mail, email_uid):
    status, resposta = mail.uid(
        "MOVE",
        email_uid,
        PASTA_EMAIL_PROCESSADOS,
    )
    return status == "OK", resposta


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


def obter_linhas_google_sheets(servico_google):
    ultima_coluna = nome_coluna_google(len(COLUNAS_GOOGLE_MULTAS))
    intervalo = f"'{GOOGLE_NOME_ABA}'!A:{ultima_coluna}"
    resposta = (
        servico_google.spreadsheets()
        .values()
        .get(
            spreadsheetId=GOOGLE_SPREADSHEET_ID,
            range=intervalo,
            valueRenderOption="FORMULA",
        )
        .execute()
    )
    linhas = resposta.get("values", [])

    if not linhas:
        raise ValueError(f"A aba {GOOGLE_NOME_ABA} está vazia.")

    cabecalhos = (linhas[0] + [""] * len(COLUNAS_GOOGLE_MULTAS))[:len(COLUNAS_GOOGLE_MULTAS)]
    if cabecalhos[:len(COLUNAS_PLANILHA)] != COLUNAS_PLANILHA:
        raise ValueError(
            f"Os cabeçalhos iniciais da aba {GOOGLE_NOME_ABA} não correspondem ao esperado. "
            f"Encontrado: {cabecalhos[:len(COLUNAS_PLANILHA)]}"
        )

    if cabecalhos != COLUNAS_GOOGLE_MULTAS:
        intervalo_cabecalho = f"'{GOOGLE_NOME_ABA}'!A1:{ultima_coluna}1"
        (
            servico_google.spreadsheets()
            .values()
            .update(
                spreadsheetId=GOOGLE_SPREADSHEET_ID,
                range=intervalo_cabecalho,
                valueInputOption="RAW",
                body={"values": [COLUNAS_GOOGLE_MULTAS]},
            )
            .execute()
        )
        linhas[0] = COLUNAS_GOOGLE_MULTAS

    return linhas


def obter_aits_google_sheets(servico_google):
    linhas = obter_linhas_google_sheets(servico_google)
    return {
        str(linha[3]).strip().upper()
        for linha in linhas[1:]
        if len(linha) > 3 and str(linha[3]).strip()
    }


def primeira_linha_vazia_google(linhas):
    total_colunas = len(COLUNAS_GOOGLE_MULTAS)
    numero_linha = 2

    while True:
        indice = numero_linha - 1
        valores = linhas[indice] if indice < len(linhas) else []
        valores = (valores + [""] * total_colunas)[:total_colunas]

        if all(valor in (None, "") for valor in valores):
            return numero_linha

        numero_linha += 1


def formatar_data_google(valor):
    if not valor:
        return ""
    if hasattr(valor, "strftime"):
        return valor.strftime("%d/%m/%Y")
    return str(valor)


def montar_linha_google(data_email, dados_extraidos):
    valor_multa = converter_valor_excel(dados_extraidos["valor_multa"])
    dados_embarcador = dados_extraidos.get("dados_embarcador", {})
    return [
        formatar_data_google(data_email),
        dados_extraidos["data_notificacao_autuacao"],
        dados_extraidos["data_limite_defesa_previa"],
        dados_extraidos["ait"].strip().upper(),
        dados_extraidos["placa"],
        "" if valor_multa is None else valor_multa,
        dados_extraidos["descricao_infracao"],
        dados_embarcador.get("operacao", VALOR_NAO_ENCONTRADO),
        dados_embarcador.get("nome_motorista", VALOR_NAO_ENCONTRADO),
        dados_embarcador.get("agencia", VALOR_NAO_ENCONTRADO),
        dados_embarcador.get("data_expedicao_encontrada", VALOR_NAO_ENCONTRADO),
    ]


def obter_linhas_tela_embarcador(servico_google):
    intervalo = f"'{GOOGLE_NOME_ABA_EMBARCADOR}'!A:ZZ"
    resposta = (
        servico_google.spreadsheets()
        .values()
        .get(
            spreadsheetId=GOOGLE_SPREADSHEET_ID_EMBARCADOR,
            range=intervalo,
            valueRenderOption="FORMATTED_VALUE",
        )
        .execute()
    )
    linhas = resposta.get("values", [])

    if not linhas:
        return []

    cabecalhos = [normalizar_chave(cabecalho) for cabecalho in linhas[0]]
    registros = []

    for linha in linhas[1:]:
        registro = {}
        for indice, cabecalho in enumerate(cabecalhos):
            if cabecalho:
                registro[cabecalho] = linha[indice] if indice < len(linha) else ""
        registros.append(registro)

    return registros


def consultar_dados_embarcador(registros_embarcador, placa, data_autuacao):
    placa_procurada = normalizar_placa(placa)
    data_infracao = converter_data_generica(data_autuacao)

    retorno_nao_encontrado = {
        "operacao": VALOR_NAO_ENCONTRADO,
        "nome_motorista": VALOR_NAO_ENCONTRADO,
        "agencia": VALOR_NAO_ENCONTRADO,
        "data_expedicao_encontrada": VALOR_NAO_ENCONTRADO,
    }

    if not placa_procurada or not data_infracao:
        return retorno_nao_encontrado

    data_inicio = data_infracao - timedelta(days=DIAS_RETROATIVOS_EMBARCADOR)
    melhor_registro = None
    melhor_data_expedicao = None

    for registro in registros_embarcador:
        placa_registro = normalizar_placa(registro.get("placa", ""))

        if placa_registro != placa_procurada:
            continue

        data_expedicao = converter_data_generica(registro.get("data_expedicao", ""))

        if not data_expedicao:
            continue

        if not (data_inicio <= data_expedicao <= data_infracao):
            continue

        if melhor_data_expedicao is None or data_expedicao > melhor_data_expedicao:
            melhor_data_expedicao = data_expedicao
            melhor_registro = registro

    if not melhor_registro:
        return retorno_nao_encontrado

    return {
        "operacao": limpar_texto(melhor_registro.get("operacao")) or VALOR_NAO_ENCONTRADO,
        "nome_motorista": limpar_texto(melhor_registro.get("nome_motorista")) or VALOR_NAO_ENCONTRADO,
        "agencia": limpar_texto(melhor_registro.get("agencia")) or VALOR_NAO_ENCONTRADO,
        "data_expedicao_encontrada": formatar_data_google(melhor_data_expedicao),
    }


def adicionar_registros_google(servico_google, registros_por_ait, aits_existentes):
    registros_novos = [
        (ait, data_email, dados_extraidos)
        for ait, (data_email, dados_extraidos) in registros_por_ait.items()
        if ait not in aits_existentes
    ]

    if not registros_novos:
        return 0

    try:
        registros_embarcador = obter_linhas_tela_embarcador(servico_google)
    except Exception as erro:
        registros_embarcador = []
        print(
            f"Atenção: não foi possível consultar a aba {GOOGLE_NOME_ABA_EMBARCADOR}. "
            f"Os campos operacao, nome_motorista e agencia serão gravados como "
            f"{VALOR_NAO_ENCONTRADO}. Erro: {erro}"
        )

    for _, _, dados_extraidos in registros_novos:
        dados_extraidos["dados_embarcador"] = consultar_dados_embarcador(
            registros_embarcador,
            dados_extraidos["placa"],
            dados_extraidos["data_notificacao_autuacao"],
        )

    linhas_novas = [
        montar_linha_google(data_email, dados_extraidos)
        for _, data_email, dados_extraidos in registros_novos
    ]

    linhas_atuais = obter_linhas_google_sheets(servico_google)
    atualizacoes = []

    for valores in linhas_novas:
        numero_linha = primeira_linha_vazia_google(linhas_atuais)
        ultima_coluna = nome_coluna_google(len(COLUNAS_GOOGLE_MULTAS))
        atualizacoes.append({
            "range": f"'{GOOGLE_NOME_ABA}'!A{numero_linha}:{ultima_coluna}{numero_linha}",
            "majorDimension": "ROWS",
            "values": [valores],
        })

        while len(linhas_atuais) < numero_linha:
            linhas_atuais.append([])
        linhas_atuais[numero_linha - 1] = valores

    (
        servico_google.spreadsheets()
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
    return len(linhas_novas)


def criar_caminho_relatorio():
    os.makedirs(DIRETORIO_RELATORIOS, exist_ok=True)
    return os.path.join(DIRETORIO_RELATORIOS, "Historico_Leitura_Multas.txt")


def formatar_linha_dados(data_email, dados_extraidos):
    data_email_texto = formatar_data_google(data_email)
    return (
        "INFORMAÇÕES ENCONTRADAS | "
        f"DataEmail: {data_email_texto or '-'} | "
        f"DataAutuacao: {dados_extraidos['data_notificacao_autuacao'] or '-'} | "
        f"DataLimDefesa: {dados_extraidos['data_limite_defesa_previa'] or '-'} | "
        f"AIT: {dados_extraidos['ait'] or '-'} | "
        f"Placa: {dados_extraidos['placa'] or '-'} | "
        f"Valor: {dados_extraidos['valor_multa'] or '-'} | "
        f"Descricao: {dados_extraidos['descricao_infracao'] or '-'}"
    )


def obter_destinatarios_relatorio():
    destinatarios_fixos = ["douglas.lopes@smart.log.br"]
    destinatarios_configurados = re.split(r"[;,]", EMAIL_RELATORIO_DESTINO or "")
    destinatarios = []

    for destinatario in destinatarios_configurados + destinatarios_fixos:
        destinatario = limpar_texto(destinatario)

        if destinatario and destinatario.lower() not in [
            email_destino.lower() for email_destino in destinatarios
        ]:
            destinatarios.append(destinatario)

    return destinatarios


def enviar_relatorio_email(caminho_relatorio, conteudo_relatorio):
    validar_credenciais_email()
    destinatarios = obter_destinatarios_relatorio()

    mensagem = EmailMessage()
    mensagem["From"] = EMAIL_USER
    mensagem["To"] = ", ".join(destinatarios)
    mensagem["Subject"] = (
        f"Relatório de leitura de autuações - {datetime.now():%d/%m/%Y %H:%M}"
    )
    mensagem.set_content(conteudo_relatorio)

    with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, timeout=30) as smtp:
        smtp.login(EMAIL_USER, EMAIL_PASS)
        smtp.send_message(mensagem)


def montar_resumo_terminal(conteudo_relatorio):
    linhas = conteudo_relatorio.splitlines()

    try:
        indice_total = next(
            indice
            for indice, linha in enumerate(linhas)
            if linha.startswith("Total de e-mails encontrados na caixa:")
        )
        indice_divisor = next(
            indice
            for indice in range(indice_total + 1, len(linhas))
            if linhas[indice] == "-" * 80
        )
        indice_resumo = linhas.index("RESUMO FINAL")
    except (StopIteration, ValueError):
        return conteudo_relatorio.rstrip()

    cabecalho = linhas[:indice_divisor + 1]
    assuntos = [
        linha
        for linha in linhas[indice_divisor + 1:indice_resumo]
        if linha.startswith("Assunto: ")
    ]

    inicio_resumo = indice_resumo
    if indice_resumo > 0 and linhas[indice_resumo - 1] == "=" * 80:
        inicio_resumo -= 1

    resumo = [
        linha
        for linha in linhas[inicio_resumo:]
        if not linha.startswith("PDFs ignorados:")
    ]

    blocos = ["\n".join(cabecalho)]
    if assuntos:
        blocos.append("\n\n".join(assuntos))
    blocos.append("\n".join(resumo))
    return "\n\n".join(blocos)


def montar_historico_txt(conteudo_relatorio):
    padrao_bloco = (
        rf"(?ms)^-{{80}}\nE-MAIL ENCONTRADO - [^\n]+\n.*?"
        rf"(?=^-{{80}}\nE-MAIL ENCONTRADO - |^={{80}}\nRESUMO FINAL)"
    )
    blocos = [bloco.rstrip() for bloco in re.findall(padrao_bloco, conteudo_relatorio)]
    return "\n\n".join(blocos)


def limpar_formato_antigo_historico(caminho_relatorio):
    if not os.path.isfile(caminho_relatorio):
        return

    with open(caminho_relatorio, "r", encoding="utf-8") as arquivo:
        conteudo_antigo = arquivo.read()

    padrao_execucao = rf"(?ms)^={{80}}\nLEITURA .*?(?=^={{80}}\nLEITURA |\Z)"
    execucoes = re.findall(padrao_execucao, conteudo_antigo)

    if not execucoes:
        return

    blocos_limpos = []
    for execucao in execucoes:
        inicio = regex_primeiro(execucao, r"^In.cio:\s*(.+)$", flags=re.MULTILINE)
        padrao_email = (
            rf"(?ms)^-{{80}}\nE-MAIL ENCONTRADO(?: - [^\n]+)?\n.*?"
            rf"(?=^-{{80}}\nE-MAIL ENCONTRADO|^={{80}}\nRESUMO FINAL)"
        )

        for bloco in re.findall(padrao_email, execucao):
            if inicio and bloco.startswith("-" * 80 + "\nE-MAIL ENCONTRADO\n"):
                bloco = bloco.replace(
                    "E-MAIL ENCONTRADO\n",
                    f"E-MAIL ENCONTRADO - Início: {inicio}\n",
                    1,
                )
            blocos_limpos.append(bloco.rstrip())

    if blocos_limpos:
        with open(caminho_relatorio, "w", encoding="utf-8") as arquivo:
            arquivo.write("\n\n".join(blocos_limpos) + "\n")


# ============================================================
# PROCESSAMENTO PRINCIPAL
# ============================================================

def processar_teste():
    print("=" * 80)
    print("LEITURA DE AUTUAÇÕES NO E-MAIL")
    print("=" * 80)
    print(f"Início: {datetime.now():%d/%m/%Y %H:%M:%S}")
    print(f"E-mail: {EMAIL_USER}")
    print(f"Pasta: {PASTA_EMAIL}")
    print(f"Destino após processamento: {PASTA_EMAIL_PROCESSADOS}")
    print(f"Assunto buscado: {ASSUNTO_ALVO}")
    print(f"Google Sheets: {GOOGLE_NOME_ABA}")
    print("=" * 80)

    workbook, planilha, aits_existentes = abrir_planilha()
    servico_google = conectar_google_sheets()
    obter_aits_google_sheets(servico_google)
    mail = conectar_email()

    status, _ = mail.select(PASTA_EMAIL)

    if status != "OK":
        raise Exception(f"Não foi possível acessar a pasta: {PASTA_EMAIL}")

    status, dados = mail.uid("search", None, "ALL")

    if status != "OK":
        raise Exception("Não foi possível buscar os e-mails.")

    ids_emails = dados[0].split()

    print(f"Total de e-mails encontrados na caixa: {len(ids_emails)}")
    print("-" * 80)

    total_assunto_encontrado = 0
    total_pdfs_lidos = 0
    total_pdfs_ignorados = 0
    total_registros_salvos = 0
    total_registros_duplicados = 0
    total_emails_nao_movidos = 0
    emails_aguardando_confirmacao = []
    registros_por_ait = {}

    for email_uid in ids_emails:
        status, dados_msg = mail.uid("fetch", email_uid, "(RFC822)")

        if status != "OK":
            continue

        raw_email = dados_msg[0][1]
        msg = email.message_from_bytes(raw_email)

        assunto = decodificar_texto_email(msg.get("Subject", ""))
        remetente = decodificar_texto_email(msg.get("From", ""))
        data_email = extrair_data_email(msg)

        if normalizar_texto(ASSUNTO_ALVO) not in normalizar_texto(assunto):
            continue

        total_assunto_encontrado += 1

        print()
        print("-" * 80)
        print(f"E-MAIL ENCONTRADO - Início: {datetime.now():%d/%m/%Y %H:%M:%S}")
        print(f"Assunto: {assunto}")
        print("-" * 80)

        encontrou_pdf_valido = False
        email_processado_sem_erros = True
        aits_do_email = set()
        ait_fallback = ""

        for parte in msg.walk():
            content_disposition = str(parte.get("Content-Disposition", ""))

            if "attachment" not in content_disposition.lower():
                continue

            nome_arquivo = parte.get_filename()
            nome_arquivo = decodificar_texto_email(nome_arquivo)

            if not nome_arquivo:
                continue

            if not nome_arquivo.lower().endswith(".pdf"):
                continue

            ait_fallback = ait_fallback or extrair_ait_nome_arquivo(nome_arquivo)

            if nome_pdf_deve_ser_ignorado(nome_arquivo):
                total_pdfs_ignorados += 1
                continue

            encontrou_pdf_valido = True
            print(f"PDF encontrado: {nome_arquivo}")

            caminho_pdf = None
            try:
                caminho_pdf = salvar_anexo_pdf_temporario(parte, nome_arquivo)

                if not caminho_pdf:
                    print("Status: erro ao salvar PDF temporário")
                    email_processado_sem_erros = False
                    continue

                print("Status: PDF selecionado para leitura")
                texto_pdf = extrair_texto_pdf(caminho_pdf)

                if not texto_pdf:
                    print("Erro: PDF sem texto extraível. Pode ser PDF escaneado/imagem.")
                    email_processado_sem_erros = False
                    continue
            except Exception as erro_pdf:
                email_processado_sem_erros = False
                print(f"Erro ao processar o PDF: {erro_pdf}")
                continue
            finally:
                if caminho_pdf and os.path.exists(caminho_pdf):
                    try:
                        os.remove(caminho_pdf)
                    except OSError:
                        pass

            dados_extraidos = extrair_dados_autuacao(texto_pdf, ait_fallback)
            ait_extraido = dados_extraidos["ait"].strip().upper()

            if ait_extraido:
                aits_do_email.add(ait_extraido)
            else:
                email_processado_sem_erros = False
                print("Atenção: AIT não identificado; este e-mail não será movido.")

            total_pdfs_lidos += 1

            print(formatar_linha_dados(data_email, dados_extraidos))

            if not dados_extraidos["descricao_infracao"]:
                email_processado_sem_erros = False
                print(
                    "Atenção: descrição não identificada; os dados deste PDF não serão gravados."
                )
                continue

            if not ait_extraido:
                continue

            registros_por_ait.setdefault(
                ait_extraido,
                (data_email, dados_extraidos.copy()),
            )

            if adicionar_dados_planilha(
                planilha,
                dados_extraidos,
                data_email,
                aits_existentes,
            ):
                total_registros_salvos += 1
            else:
                total_registros_duplicados += 1

        if not encontrou_pdf_valido:
            print("Nenhum PDF válido encontrado neste e-mail.")
            total_emails_nao_movidos += 1

        if encontrou_pdf_valido and email_processado_sem_erros and aits_do_email:
            emails_aguardando_confirmacao.append((email_uid, aits_do_email, assunto))
        elif encontrou_pdf_valido:
            total_emails_nao_movidos += 1
            print("E-mail mantido na caixa de entrada devido a falha ou dado não confirmado.")

    if total_registros_salvos:
        try:
            workbook.save(CAMINHO_PLANILHA)
        except PermissionError as erro:
            workbook.close()
            mail.logout()
            raise PermissionError(
                "Não foi possível salvar a planilha. Verifique se ela está aberta no Excel."
            ) from erro

    workbook.close()

    aits_confirmados = obter_aits_salvos_na_planilha()
    aits_google_existentes = obter_aits_google_sheets(servico_google)
    total_registros_google = adicionar_registros_google(
        servico_google,
        registros_por_ait,
        aits_google_existentes,
    )
    aits_google_confirmados = obter_aits_google_sheets(servico_google)
    total_emails_movidos = 0

    for email_uid, aits_do_email, assunto in emails_aguardando_confirmacao:
        if not aits_do_email.issubset(aits_confirmados):
            total_emails_nao_movidos += 1
            print(
                f"E-mail não movido: os AITs não foram confirmados na planilha ({assunto})."
            )
            continue

        if not aits_do_email.issubset(aits_google_confirmados):
            total_emails_nao_movidos += 1
            print(
                f"E-mail não movido: os AITs não foram confirmados no Google Sheets ({assunto})."
            )
            continue

        movido, resposta = mover_email_processado(mail, email_uid)

        if movido:
            total_emails_movidos += 1
        else:
            total_emails_nao_movidos += 1
            print(f"Não foi possível mover o e-mail ({assunto}): {resposta}")

    mail.logout()
    servico_google.close()

    print()
    print("=" * 80)
    print("RESUMO FINAL")
    print("=" * 80)
    print(f"E-mails com assunto alvo: {total_assunto_encontrado}")
    print(f"PDFs lidos: {total_pdfs_lidos}")
    print(f"Registros salvos na planilha: {total_registros_salvos}")
    print(f"AITs já existentes (não duplicados): {total_registros_duplicados}")
    print(f"Registros enviados ao Google Sheets: {total_registros_google}")
    print(f"E-mails movidos para {PASTA_EMAIL_PROCESSADOS}: {total_emails_movidos}")
    print(f"E-mails mantidos por segurança: {total_emails_nao_movidos}")
    print(f"Término: {datetime.now():%d/%m/%Y %H:%M:%S}")
    print("=" * 80)

    return bool(registros_por_ait)


def executar_com_relatorio():
    caminho_relatorio = criar_caminho_relatorio()
    limpar_formato_antigo_historico(caminho_relatorio)
    erro_processamento = None
    houve_dados_processados = False
    saida_execucao = StringIO()

    with redirect_stdout(saida_execucao):
        try:
            houve_dados_processados = processar_teste()
        except Exception as erro:
            erro_processamento = erro
            print()
            print("=" * 80)
            print("ERRO NO PROCESSAMENTO")
            print("=" * 80)
            print(erro)
            print("=" * 80)

    conteudo_relatorio = saida_execucao.getvalue().rstrip() + "\n"
    conteudo_historico = montar_historico_txt(conteudo_relatorio)

    if conteudo_historico:
        arquivo_ja_possui_historico = (
            os.path.isfile(caminho_relatorio)
            and os.path.getsize(caminho_relatorio) > 0
        )
        with open(caminho_relatorio, "a", encoding="utf-8") as arquivo_relatorio:
            if arquivo_ja_possui_historico:
                arquivo_relatorio.write("\n\n")
            arquivo_relatorio.write(conteudo_historico + "\n")

    print(montar_resumo_terminal(conteudo_relatorio))
    print(f"Relatório TXT salvo em: {caminho_relatorio}")

    if houve_dados_processados:
        try:
            enviar_relatorio_email(caminho_relatorio, conteudo_relatorio)
            print(f"Relatório enviado para: {', '.join(obter_destinatarios_relatorio())}")
        except Exception as erro_email:
            print(f"Não foi possível enviar o relatório por e-mail: {erro_email}")
    else:
        print("Relatório não enviado: nenhum e-mail com dados foi processado.")

    return erro_processamento is None


if __name__ == "__main__":
    sucesso = executar_com_relatorio()
    sys.exit(0 if sucesso else 1)
