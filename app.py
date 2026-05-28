import os
import json
import logging
import urllib.parse
import urllib.request
import urllib.error

from datetime import datetime
from zoneinfo import ZoneInfo
from collections import defaultdict
from typing import Any

import boto3
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication


logger = logging.getLogger()
logger.setLevel(logging.INFO)


API_URL = os.environ.get(
    "API_URL",
    "https://sf9wrfitka.execute-api.us-east-1.amazonaws.com/api/v1/app/views/pedidos-resumo",
)

REPORT_SENDER = os.environ["REPORT_SENDER"]
REPORT_RECIPIENTS = os.environ["REPORT_RECIPIENTS"]

SES_REGION = os.environ.get("SES_REGION", "us-east-1")
REPORT_TIMEZONE = os.environ.get("REPORT_TIMEZONE", "America/Sao_Paulo")
REPORT_TITLE = os.environ.get("REPORT_TITLE", "CMX - Relatório diário de pedidos")
API_DATE_PARAM = os.environ.get("API_DATE_PARAM", "data_pedido")


COLUNAS_DADOS = [
    "numero_pedido",
    "empresa_id",
    "nome_empresa",
    "criado_em",
    "data_pedido",
    "status_pedido",
    "origem_pedido",
    "observacao_pedido",
    "usuario_id",
    "nome_usuario",
    "telefone_usuario",
    "cpf_usuario",
    "pedido_localidade_id",
    "forma_recebimento",
    "status_localidade",
    "previsao_entrega",
    "entregue_em",
    "localidade_cancelada_em",
    "motivo_cancelamento_localidade",
    "observacao_localidade",
    "localidade_id",
    "localidade",
    "cnpj_localidade",
    "cidade",
    "estado",
    "data_refeicao",
    "qtd_cafe",
    "ids_itens_cafe",
    "qtd_almoco",
    "ids_itens_almoco",
    "qtd_janta",
    "ids_itens_janta",
    "qtd_gelo",
    "ids_itens_gelo",
    "observacoes_itens",
]

def lambda_handler(event: dict[str, Any], context: Any) -> dict[str, Any]:
    logger.info("Evento recebido: %s", json.dumps(event, ensure_ascii=False))

    data_pedido = obter_data_pedido(event)

    logger.info("Buscando dados do endpoint para data_pedido=%s", data_pedido)

    dados_api = buscar_dados_api(data_pedido)
    dados = filtrar_por_data(dados_api, data_pedido)

    logger.info("Total de registros após filtro: %s", len(dados))

    resumo = gerar_resumo(dados)
    analises = gerar_analises(dados)

    arquivo_xlsx = gerar_xlsx(
        dados=dados,
        resumo=resumo,
        analises=analises,
        data_pedido=data_pedido,
    )

    assunto = f"{REPORT_TITLE} - {formatar_data_br(data_pedido)}"
    corpo = gerar_corpo_email(resumo, data_pedido)

    enviar_email(
        assunto=assunto,
        corpo=corpo,
        anexo_bytes=arquivo_xlsx,
        nome_arquivo=f"relatorio_pedidos_{data_pedido}.xlsx",
    )

    return {
        "statusCode": 200,
        "body": {
            "mensagem": "Relatório enviado com sucesso.",
            "data_pedido": data_pedido,
            "total_registros": len(dados),
            "total_pedidos": resumo["total_pedidos"],
        },
    }


def obter_data_pedido(event: dict[str, Any]) -> str:
    if event and event.get("data_pedido"):
        return str(event["data_pedido"])

    timezone = ZoneInfo(REPORT_TIMEZONE)
    return datetime.now(timezone).date().isoformat()


def buscar_dados_api(data_pedido: str) -> list[dict[str, Any]]:
    query_params = urllib.parse.urlencode({
        API_DATE_PARAM: data_pedido,
    })

    url = f"{API_URL}?{query_params}"

    request = urllib.request.Request(
        url=url,
        headers={
            "Accept": "application/json",
        },
        method="GET",
    )

    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            body = response.read().decode("utf-8")
            payload = json.loads(body)

    except urllib.error.HTTPError as erro:
        body = erro.read().decode("utf-8")
        logger.error("Erro HTTP ao chamar API. Status=%s Body=%s", erro.code, body)
        raise

    except urllib.error.URLError as erro:
        logger.error("Erro de conexão ao chamar API: %s", erro)
        raise

    except json.JSONDecodeError:
        logger.error("A API não retornou JSON válido.")
        raise

    return extrair_lista_do_payload(payload)


def extrair_lista_do_payload(payload: Any) -> list[dict[str, Any]]:
    if isinstance(payload, list):
        return payload

    if isinstance(payload, dict):
        for chave in ["data", "items", "results"]:
            if isinstance(payload.get(chave), list):
                return payload[chave]

    raise ValueError("Formato inesperado da API. Esperado lista ou objeto com data/items/results.")


def filtrar_por_data(dados: list[dict[str, Any]], data_pedido: str) -> list[dict[str, Any]]:
    filtrados = []

    for item in dados:
        valor_data = str(item.get("data_pedido", ""))[:10]

        if valor_data == data_pedido:
            filtrados.append(item)

    return filtrados


def gerar_resumo(dados: list[dict[str, Any]]) -> dict[str, Any]:
    pedidos = set()
    empresas = set()
    usuarios = set()
    localidades = set()

    qtd_cafe = 0
    qtd_almoco = 0
    qtd_janta = 0
    qtd_gelo = 0

    for item in dados:
        pedido_id = item.get("numero_pedido") or item.get("pedido_id")
        if pedido_id is not None:
            pedidos.add(pedido_id)

        empresa = obter_nome_empresa(item)
        if empresa:
            empresas.add(empresa)

        usuario = item.get("nome_usuario") or item.get("usuario_id")
        if usuario:
            usuarios.add(usuario)

        localidade = item.get("localidade") or item.get("localidade_id")
        if localidade:
            localidades.add(localidade)

        qtd_cafe += para_float(item.get("qtd_cafe"))
        qtd_almoco += para_float(item.get("qtd_almoco"))
        qtd_janta += para_float(item.get("qtd_janta"))
        qtd_gelo += para_float(item.get("qtd_gelo"))

    return {
        "total_pedidos": len(pedidos),
        "total_empresas": len(empresas),
        "total_usuarios": len(usuarios),
        "total_localidades": len(localidades),
        "qtd_cafe": qtd_cafe,
        "qtd_almoco": qtd_almoco,
        "qtd_janta": qtd_janta,
        "qtd_refeicoes": qtd_cafe + qtd_almoco + qtd_janta,
        "qtd_gelo": qtd_gelo,
    }


def gerar_analises(dados: list[dict[str, Any]]) -> dict[str, list[dict[str, Any]]]:
    por_empresa = defaultdict(lambda: novo_acumulador())
    por_usuario = defaultdict(lambda: novo_acumulador())
    por_status = defaultdict(lambda: {"total_pedidos": set()})
    por_localidade = defaultdict(lambda: novo_acumulador())

    for item in dados:
        pedido_id = item.get("numero_pedido") or item.get("pedido_id")

        empresa = obter_nome_empresa(item)
        usuario = item.get("nome_usuario") or "Sem usuário"
        status_pedido = item.get("status_pedido") or "Sem status"
        localidade = item.get("localidade") or "Sem localidade"

        chave_empresa = empresa
        chave_usuario = (empresa, usuario)
        chave_status = status_pedido
        chave_localidade = (
            empresa,
            localidade,
            item.get("cidade") or "",
            item.get("estado") or "",
        )

        acumular(por_empresa[chave_empresa], item, pedido_id)
        acumular(por_usuario[chave_usuario], item, pedido_id)
        acumular(por_localidade[chave_localidade], item, pedido_id)

        if pedido_id is not None:
            por_status[chave_status]["total_pedidos"].add(pedido_id)

    return {
        "por_empresa": montar_linhas_por_empresa(por_empresa),
        "por_usuario": montar_linhas_por_usuario(por_usuario),
        "por_status": montar_linhas_por_status(por_status),
        "por_localidade": montar_linhas_por_localidade(por_localidade),
    }


def novo_acumulador() -> dict[str, Any]:
    return {
        "pedidos": set(),
        "qtd_cafe": 0,
        "qtd_almoco": 0,
        "qtd_janta": 0,
        "qtd_refeicoes": 0,
        "qtd_gelo": 0,
    }


def acumular(acumulador: dict[str, Any], item: dict[str, Any], pedido_id: Any) -> None:
    if pedido_id is not None:
        acumulador["pedidos"].add(pedido_id)

    qtd_cafe = para_float(item.get("qtd_cafe"))
    qtd_almoco = para_float(item.get("qtd_almoco"))
    qtd_janta = para_float(item.get("qtd_janta"))
    qtd_gelo = para_float(item.get("qtd_gelo"))

    acumulador["qtd_cafe"] += qtd_cafe
    acumulador["qtd_almoco"] += qtd_almoco
    acumulador["qtd_janta"] += qtd_janta
    acumulador["qtd_refeicoes"] += qtd_cafe + qtd_almoco + qtd_janta
    acumulador["qtd_gelo"] += qtd_gelo


def montar_linhas_por_empresa(dados: dict[Any, dict[str, Any]]) -> list[dict[str, Any]]:
    linhas = []

    for empresa, valores in dados.items():
        linhas.append({
            "empresa": empresa,
            "total_pedidos": len(valores["pedidos"]),
            "qtd_cafe": valores["qtd_cafe"],
            "qtd_almoco": valores["qtd_almoco"],
            "qtd_janta": valores["qtd_janta"],
            "qtd_refeicoes": valores["qtd_refeicoes"],
            "qtd_gelo": valores["qtd_gelo"],
        })

    return sorted(linhas, key=lambda x: x["total_pedidos"], reverse=True)


def montar_linhas_por_usuario(dados: dict[Any, dict[str, Any]]) -> list[dict[str, Any]]:
    linhas = []

    for (empresa, usuario), valores in dados.items():
        linhas.append({
            "empresa": empresa,
            "usuario": usuario,
            "total_pedidos": len(valores["pedidos"]),
            "qtd_cafe": valores["qtd_cafe"],
            "qtd_almoco": valores["qtd_almoco"],
            "qtd_janta": valores["qtd_janta"],
            "qtd_refeicoes": valores["qtd_refeicoes"],
            "qtd_gelo": valores["qtd_gelo"],
        })

    return sorted(linhas, key=lambda x: (x["empresa"], -x["total_pedidos"]))


def montar_linhas_por_status(dados: dict[Any, dict[str, Any]]) -> list[dict[str, Any]]:
    linhas = []

    for status, valores in dados.items():
        linhas.append({
            "status_pedido": status,
            "total_pedidos": len(valores["total_pedidos"]),
        })

    return sorted(linhas, key=lambda x: x["total_pedidos"], reverse=True)


def montar_linhas_por_localidade(dados: dict[Any, dict[str, Any]]) -> list[dict[str, Any]]:
    linhas = []

    for (empresa, localidade, cidade, estado), valores in dados.items():
        linhas.append({
            "empresa": empresa,
            "localidade": localidade,
            "cidade": cidade,
            "estado": estado,
            "total_pedidos": len(valores["pedidos"]),
            "qtd_cafe": valores["qtd_cafe"],
            "qtd_almoco": valores["qtd_almoco"],
            "qtd_janta": valores["qtd_janta"],
            "qtd_refeicoes": valores["qtd_refeicoes"],
            "qtd_gelo": valores["qtd_gelo"],
        })

    return sorted(linhas, key=lambda x: (x["empresa"], -x["total_pedidos"]))


def gerar_xlsx(
    dados: list[dict[str, Any]],
    resumo: dict[str, Any],
    analises: dict[str, list[dict[str, Any]]],
    data_pedido: str,
) -> bytes:
    workbook = Workbook()

    # Aba 1: Resumo
    aba_resumo = workbook.active
    aba_resumo.title = "Resumo"

    escrever_linhas(
        aba_resumo,
        [
            {"indicador": "Data do relatório", "valor": formatar_data_br(data_pedido)},
            {"indicador": "Total de pedidos", "valor": resumo["total_pedidos"]},
            {"indicador": "Empresas com pedidos", "valor": resumo["total_empresas"]},
            {"indicador": "Usuários solicitantes", "valor": resumo["total_usuarios"]},
            {"indicador": "Localidades atendidas", "valor": resumo["total_localidades"]},
            {"indicador": "Quantidade café", "valor": resumo["qtd_cafe"]},
            {"indicador": "Quantidade almoço", "valor": resumo["qtd_almoco"]},
            {"indicador": "Quantidade janta", "valor": resumo["qtd_janta"]},
            {"indicador": "Total refeições", "valor": resumo["qtd_refeicoes"]},
            {"indicador": "Quantidade gelo", "valor": resumo["qtd_gelo"]},
        ],
    )

    # Aba 2: Detalhado igual ao retorno da API
    aba_detalhado = workbook.create_sheet("Detalhado API")

    if dados:
        dados_detalhados = []

        for item in dados:
            linha = {}

            for coluna in COLUNAS_DADOS:
                linha[coluna] = preparar_valor_excel(item.get(coluna))

            dados_detalhados.append(linha)

        escrever_linhas(aba_detalhado, dados_detalhados)

    else:
        escrever_linhas(
            aba_detalhado,
            [{"mensagem": "Nenhum pedido encontrado para a data informada."}],
        )

    # Aba 3: Por empresa
    escrever_linhas(
        workbook.create_sheet("Por empresa"),
        analises["por_empresa"],
    )

    # Aba 4: Por usuário
    escrever_linhas(
        workbook.create_sheet("Por usuario"),
        analises["por_usuario"],
    )

    # Aba 5: Por status
    escrever_linhas(
        workbook.create_sheet("Por status"),
        analises["por_status"],
    )

    # Aba 6: Por localidade
    escrever_linhas(
        workbook.create_sheet("Por localidade"),
        analises["por_localidade"],
    )

    for worksheet in workbook.worksheets:
        formatar_aba(worksheet)

    from io import BytesIO

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return output.read()


def escrever_linhas(worksheet, linhas: list[dict[str, Any]]) -> None:
    if not linhas:
        worksheet.append(["sem_dados"])
        worksheet.append(["Nenhum dado encontrado."])
        return

    cabecalhos = list(linhas[0].keys())
    worksheet.append(cabecalhos)

    for linha in linhas:
        worksheet.append([preparar_valor_excel(linha.get(campo)) for campo in cabecalhos])


def formatar_aba(worksheet) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    header_alignment = Alignment(horizontal="center", vertical="center")

    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment

    worksheet.freeze_panes = "A2"

    for column_cells in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column_cells[0].column)

        for cell in column_cells:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))

        worksheet.column_dimensions[column_letter].width = min(max_length + 2, 45)


def gerar_corpo_email(resumo: dict[str, Any], data_pedido: str) -> str:
    return f"""Olá,

Segue em anexo o relatório diário de pedidos da CMX referente a {formatar_data_br(data_pedido)}.

Resumo do dia:
Total de pedidos: {resumo["total_pedidos"]}
Empresas com pedidos: {resumo["total_empresas"]}
Usuários solicitantes: {resumo["total_usuarios"]}
Localidades atendidas: {resumo["total_localidades"]}
Café: {resumo["qtd_cafe"]}
Almoço: {resumo["qtd_almoco"]}
Janta: {resumo["qtd_janta"]}
Total de refeições: {resumo["qtd_refeicoes"]}
Gelo: {resumo["qtd_gelo"]}

Este email foi gerado automaticamente.
"""


def enviar_email(
    assunto: str,
    corpo: str,
    anexo_bytes: bytes,
    nome_arquivo: str,
) -> None:
    destinatarios = [
        email.strip()
        for email in REPORT_RECIPIENTS.split(",")
        if email.strip()
    ]

    if not destinatarios:
        raise ValueError("Nenhum destinatário informado em REPORT_RECIPIENTS.")

    mensagem = MIMEMultipart()
    mensagem["Subject"] = assunto
    mensagem["From"] = REPORT_SENDER
    mensagem["To"] = ", ".join(destinatarios)

    mensagem.attach(MIMEText(corpo, "plain", "utf-8"))

    anexo = MIMEApplication(
        anexo_bytes,
        _subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    anexo.add_header(
        "Content-Disposition",
        "attachment",
        filename=nome_arquivo,
    )

    mensagem.attach(anexo)

    ses = boto3.client("ses", region_name=SES_REGION)

    ses.send_raw_email(
        Source=REPORT_SENDER,
        Destinations=destinatarios,
        RawMessage={"Data": mensagem.as_string()},
    )


def obter_nome_empresa(item: dict[str, Any]) -> str:
    return str(
        item.get("nome_empresa")
        or item.get("empresa_nome")
        or item.get("empresa")
        or item.get("empresa_id")
        or "Sem empresa"
    )


def para_float(valor: Any) -> float:
    if valor is None:
        return 0

    try:
        return float(valor)
    except (TypeError, ValueError):
        return 0


def preparar_valor_excel(valor: Any) -> Any:
    if isinstance(valor, (dict, list, tuple, set)):
        return json.dumps(valor, ensure_ascii=False)

    return valor


def formatar_data_br(data_iso: str) -> str:
    return datetime.strptime(data_iso, "%Y-%m-%d").strftime("%d/%m/%Y")