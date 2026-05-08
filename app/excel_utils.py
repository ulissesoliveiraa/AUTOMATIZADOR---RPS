from app.hospital_map import hospital_map
from openpyxl import load_workbook
import os
import re
import pandas as pd
from rapidfuzz import fuzz

class CentroCustoNaoEncontradoException(Exception):
    def __init__(self, unidade_rps, unidade_effort):
        self.unidade_rps = unidade_rps
        self.unidade_effort = unidade_effort

        mensagem = (
            "Centro de custo mapeado, mas não encontrado no relatório Effort do mês.\n\n"
            f"Unidade identificada no RPS: {unidade_rps}\n"
            f"Centro de Custo esperado no Effort: {unidade_effort}\n\n"
            "Isso pode acontecer quando a unidade não veio no relatório mensal."
        )

        super().__init__(mensagem)


def limpar_texto(valor):
    if valor is None:
        return ""

    texto = str(valor).strip().upper()
    texto = texto.replace(":", "")
    texto = re.sub(r"\s+", " ", texto)

    return texto


import unicodedata
import re


def normalizar_texto(texto):

    if texto is None:
        return ""

    texto = str(texto)

    # remove acentos
    texto = unicodedata.normalize("NFKD", texto)
    texto = texto.encode("ASCII", "ignore").decode("ASCII")

    # maiúsculo
    texto = texto.upper()

    # remove espaços duplicados
    texto = re.sub(r"\s+", " ", texto)

    # remove espaços nas pontas
    texto = texto.strip()

    return texto


def formatar_data(valor):
    if pd.isna(valor):
        return ""

    try:
        return pd.to_datetime(valor).strftime("%d/%m/%Y")
    except Exception:
        return str(valor)


def identificar_unidade_pelo_nome_arquivo(rps_path):
    nome = os.path.basename(rps_path)
    nome = os.path.splitext(nome)[0]

    nome = nome.replace("RPS", "")
    nome = nome.replace("Rps", "")
    nome = nome.replace("rps", "")
    nome = nome.replace("-", " ")

    nome = re.sub(r"\s+", " ", nome).strip()

    if nome:
        return nome.upper(), "NOME_ARQUIVO"

    return None, None


def identificar_unidade_rps(rps_path):
    wb = load_workbook(rps_path, data_only=True)

    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                valor = limpar_texto(cell.value)

                if valor in [
                    "UNIDADE",
                    "UNIDADE DE SAÚDE",
                    "UNIDADE DE PRESTAÇÃO DE SERVIÇO"
                ]:
                    linha = cell.row
                    coluna = cell.column

                    for col in range(coluna + 1, min(coluna + 8, ws.max_column + 1)):
                        possivel_unidade = ws.cell(row=linha, column=col).value

                        if possivel_unidade:
                            unidade = str(possivel_unidade).strip()

                            if len(unidade) > 3:
                                return unidade.upper(), "CAMPO_UNIDADE"

                    for lin in range(linha + 1, min(linha + 4, ws.max_row + 1)):
                        for col in range(coluna, min(coluna + 8, ws.max_column + 1)):
                            possivel_unidade = ws.cell(row=lin, column=col).value

                            if possivel_unidade:
                                unidade = str(possivel_unidade).strip()

                                if len(unidade) > 3:
                                    return unidade.upper(), "CAMPO_UNIDADE"

    return identificar_unidade_pelo_nome_arquivo(rps_path)


def buscar_dados_controle(controle_path, unidade_rps):
    df = pd.read_excel(controle_path)

    df.columns = [
        str(col).strip().lower()
        for col in df.columns
    ]

    melhor_linha = None
    melhor_score = 0
    
    for _, row in df.iterrows():
        nome_unidade = str(row.get("arquivo", "")).strip().upper()

        score = fuzz.ratio(
            unidade_rps.upper(),
            nome_unidade
        )

        if score > melhor_score:
            melhor_score = score
            melhor_linha = row

    if melhor_linha is None:
        raise Exception(
            "Não foi possível localizar a unidade no arquivo Controle."
        )

    return {
        "arquivo": melhor_linha.get("arquivo", ""),
        "data": formatar_data(melhor_linha.get("data", "")),
        "ordem": melhor_linha.get("ordem", ""),
        "periodo": melhor_linha.get("periodo", ""),
        "score": melhor_score
    }

def extrair_periodo_datas(periodo):
    texto = str(periodo)

    partes = re.findall(r"\d{2}/\d{2}/\d{4}", texto)

    if len(partes) < 2:
        raise Exception(
            f"Não foi possível identificar início e fim do período: {periodo}"
        )

    data_inicio = pd.to_datetime(partes[0], dayfirst=True)
    data_fim = pd.to_datetime(partes[1], dayfirst=True)

    # Ajusta o fim do período para considerar o dia inteiro
    data_fim = data_fim + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)

    return data_inicio, data_fim


def data_dentro_periodo(valor, data_inicio, data_fim):
    if pd.isna(valor) or valor == "":
        return False

    try:
        data = pd.to_datetime(valor, dayfirst=True)
        return data_inicio <= data <= data_fim
    except Exception:
        return False


def contar_os_effort(relatorio_path, unidade_rps, periodo):

    df = pd.read_excel(relatorio_path)

    df.columns = [str(col).strip() for col in df.columns]

    coluna_tipo = None
    coluna_situacao = None
    coluna_centro = None
    coluna_data_abertura = None
    coluna_fechamento = None

    for coluna in df.columns:
        nome = normalizar_texto(coluna)

        if nome in ["TIPO DE MANUTENÇÃO", "TIPO DE MANUTENCAO"]:
            coluna_tipo = coluna

        elif nome in ["SITUAÇÃO DA OS", "SITUACAO DA OS"]:
            coluna_situacao = coluna

        elif nome in ["CENTROS DE CUSTO", "CENTRO DE CUSTO"]:
            coluna_centro = coluna

        elif nome in ["DATA DE ABERTURA", "ABERTURA"]:
            coluna_data_abertura = coluna

        elif nome in ["FECHAMENTO", "DATA DE FECHAMENTO"]:
            coluna_fechamento = coluna

    if not coluna_tipo:
        for coluna in df.columns:
            nome = normalizar_texto(coluna)
            if "TIPO" in nome and "MANUTEN" in nome:
                coluna_tipo = coluna
                break

    if not coluna_situacao:
        for coluna in df.columns:
            nome = normalizar_texto(coluna)
            if "SITUA" in nome and "OS" in nome:
                coluna_situacao = coluna
                break

    if not coluna_centro:
        for coluna in df.columns:
            nome = normalizar_texto(coluna)
            if "CENTRO" in nome and "CUSTO" in nome:
                coluna_centro = coluna
                break

    if not coluna_data_abertura:
        for coluna in df.columns:
            nome = normalizar_texto(coluna)
            if "ABERTURA" in nome:
                coluna_data_abertura = coluna
                break

    if not coluna_fechamento:
        for coluna in df.columns:
            nome = normalizar_texto(coluna)
            if "FECHAMENTO" in nome:
                coluna_fechamento = coluna
                break

    if not coluna_tipo:
        raise Exception("Coluna de Tipo de Manutenção não encontrada.")

    if not coluna_situacao:
        raise Exception("Coluna de Situação da OS não encontrada.")

    if not coluna_centro:
        raise Exception("Coluna de Centro de Custo não encontrada.")

    if not coluna_data_abertura:
        raise Exception("Coluna Data de Abertura não encontrada.")

    if not coluna_fechamento:
        raise Exception("Coluna Fechamento não encontrada.")

    data_inicio, data_fim = extrair_periodo_datas(periodo)

    tipos_manutencao = {
        "MANUTENÇÃO CORRETIVA": ["CORRETIVA", "MANUTENÇÃO CORRETIVA"],
        "MANUTENÇÃO PREVENTIVA": ["PREVENTIVA", "MANUTENÇÃO PREVENTIVA"],
        "SERVIÇO DE CALIBRAÇÃO": ["CALIBRAÇÃO", "SERVIÇO DE CALIBRAÇÃO"],
        "SERVIÇO DE SEGURANÇA ELÉTRICA": ["SEGURANÇA ELÉTRICA", "SERVIÇO DE SEGURANÇA ELÉTRICA"],
        "SERVIÇO DE METROLOGIA LEGAL": ["METROLOGIA LEGAL", "SERVIÇO DE METROLOGIA LEGAL"],
        "SERVIÇO DE QUALIFICAÇÃO E CERTIFICAÇÃO": [
            "QUALIFICAÇÃO E CERTIFICAÇÃO",
            "SERVIÇO DE QUALIFICAÇÃO E CERTIFICAÇÃO",
            "QUALIFICAÇÃO",
            "CERTIFICAÇÃO"
        ]
    }

    resultado = {}

    for tipo_rps in tipos_manutencao.keys():
        resultado[tipo_rps] = {
            "abertas": 0,
            "fechadas": 0
        }

    unidade_rps_normalizada = normalizar_texto(unidade_rps)

    centros_relatorio = set(
        df[coluna_centro]
        .dropna()
        .apply(normalizar_texto)
        .tolist()
    )
    unidade_effort = None
    melhor_score_mapa = 0

    unidade_mapeada = None
    melhor_score_unidade_mapeada = 0

    for nome_effort, nome_rps in hospital_map.items():

        score_mapa = fuzz.partial_ratio(
            normalizar_texto(nome_rps),
            unidade_rps_normalizada
        )

        if score_mapa > melhor_score_unidade_mapeada:
            melhor_score_unidade_mapeada = score_mapa
            unidade_mapeada = normalizar_texto(nome_effort)

    if melhor_score_unidade_mapeada >= 90:

        centro_existe_no_relatorio = False

        for centro_relatorio in centros_relatorio:

            score_centro = fuzz.token_set_ratio(
                unidade_mapeada,
                normalizar_texto(centro_relatorio)
            )

            if score_centro >= 98:
                centro_existe_no_relatorio = True
                unidade_effort = unidade_mapeada
                melhor_score_mapa = melhor_score_unidade_mapeada
                break

        if not centro_existe_no_relatorio:
            raise CentroCustoNaoEncontradoException(
                unidade_rps,
                unidade_mapeada
            )

    else:
        raise Exception(
            "Não foi possível encontrar uma unidade equivalente no hospital_map.py.\n\n"
            f"Unidade identificada no RPS: {unidade_rps}\n"
            "Revise o hospital_map.py."
        )

    unidade_effort = None
    melhor_score_mapa = 0

    unidade_mapeada = None
    melhor_score_unidade_mapeada = 0

    for nome_effort, nome_rps in hospital_map.items():

        score_mapa = fuzz.partial_ratio(
            normalizar_texto(nome_rps),
            unidade_rps_normalizada
        )

        if score_mapa > melhor_score_unidade_mapeada:
            melhor_score_unidade_mapeada = score_mapa
            unidade_mapeada = normalizar_texto(nome_effort)

    if melhor_score_unidade_mapeada >= 90:

        centro_existe_no_relatorio = False

        for centro_relatorio in centros_relatorio:

            score_centro = fuzz.token_set_ratio(
                unidade_mapeada,
                normalizar_texto(centro_relatorio)
            )

            if score_centro >= 98:
                centro_existe_no_relatorio = True
                unidade_effort = unidade_mapeada
                melhor_score_mapa = melhor_score_unidade_mapeada
                break

        if not centro_existe_no_relatorio:
            raise CentroCustoNaoEncontradoException(
                unidade_rps,
                unidade_mapeada
            )

    else:
        raise Exception(
            "Não foi possível encontrar uma unidade equivalente no hospital_map.py.\n\n"
            f"Unidade identificada no RPS: {unidade_rps}\n"
            "Revise o hospital_map.py."
        )

    linhas_encontradas = 0

    for _, row in df.iterrows():

        centro_custo = normalizar_texto(row[coluna_centro])
        tipo_manutencao = normalizar_texto(row[coluna_tipo])


        situacao = normalizar_texto(row[coluna_situacao])
        

        data_abertura = row[coluna_data_abertura]
        data_fechamento = row[coluna_fechamento]

        score_centro = fuzz.token_set_ratio(
            centro_custo,
            unidade_effort
        )

        if score_centro < 95:
            continue

        linhas_encontradas += 1

        for tipo_rps, aliases in tipos_manutencao.items():

            encontrou_tipo = False

            for alias in aliases:
                alias_normalizado = normalizar_texto(alias)

                if (
                    alias_normalizado in tipo_manutencao
                    or tipo_manutencao in alias_normalizado
                ):
                    encontrou_tipo = True
                    break

            if encontrou_tipo:

                if "CANCELADA" in situacao or "CANCELADO" in situacao:
                    break

                if data_dentro_periodo(data_abertura, data_inicio, data_fim):
                    resultado[tipo_rps]["abertas"] += 1

                if "FECHADA" in situacao:
                    if data_dentro_periodo(data_fechamento, data_inicio, data_fim):
                        resultado[tipo_rps]["fechadas"] += 1

                break

    if linhas_encontradas == 0:
        raise Exception(
            "O Centro de Custo foi encontrado/mapeado, mas nenhuma linha foi localizada para essa unidade.\n\n"
            f"Unidade Effort usada: {unidade_effort}"
        )

    return {
        "resultado": resultado,
        "unidade_effort": unidade_effort,
        "score_mapa": melhor_score_mapa
    }
        
from copy import copy
from pathlib import Path


def preencher_rps(rps_path, dados_controle, contagem_os, pasta_saida):
    wb = load_workbook(rps_path)
    ws = wb.active

    # 1. Preencher campos principais: DATA, ORDEM e PERÍODO
    for row in ws.iter_rows():
        for cell in row:
            valor = normalizar_texto(cell.value)

            if valor == "DATA":
                ws.cell(row=cell.row, column=cell.column + 1).value = dados_controle["data"]

            elif "ORDEM DE SERVIÇO" in valor:
                ws.cell(row=cell.row, column=cell.column + 1).value = dados_controle["ordem"]

            elif "PERIODO DA ATIVIDADE" in valor or "PERÍODO DA ATIVIDADE" in valor:
                ws.cell(row=cell.row, column=cell.column + 1).value = dados_controle["periodo"]

    # 2. Encontrar cabeçalhos da tabela de resultados
    linha_cabecalho = None
    col_descricao = None
    col_abertos = None
    col_fechados = None

    for row in ws.iter_rows():
        valores_linha = []

        for cell in row:
            valor = normalizar_texto(cell.value)
            valores_linha.append(valor)

        linha_texto = " ".join(valores_linha)

        if (
            "DESCRI" in linha_texto
            and "ABERTOS" in linha_texto
            and "FECHADOS" in linha_texto
        ):
            linha_cabecalho = row[0].row

            for cell in row:
                valor = normalizar_texto(cell.value)

                if "DESCRI" in valor:
                    col_descricao = cell.column

                elif "ABERTOS" in valor:
                    col_abertos = cell.column

                elif "FECHADOS" in valor:
                    col_fechados = cell.column

            break

    if not linha_cabecalho or not col_descricao or not col_abertos or not col_fechados:
        raise Exception(
            "Não foi possível localizar os cabeçalhos DESCRIÇÃO, OS/CHAMADOS ABERTOS e OS/CHAMADOS FECHADOS no RPS."
        )

    # 3. Preencher abertas e fechadas conforme descrição
    for row in range(linha_cabecalho + 1, ws.max_row + 1):
        descricao = normalizar_texto(
            ws.cell(row=row, column=col_descricao).value
        )

        if not descricao:
            continue

        for tipo, valores in contagem_os.items():
            if normalizar_texto(tipo) == descricao:
                ws.cell(row=row, column=col_abertos).value = valores["abertas"]
                ws.cell(row=row, column=col_fechados).value = valores["fechadas"]

    # 4. Salvar arquivo na pasta saida
    pasta_saida = Path(pasta_saida)
    pasta_saida.mkdir(exist_ok=True)

    nome_original = Path(rps_path).stem
    arquivo_saida = pasta_saida / f"{nome_original}_PREENCHIDO.xlsx"

    wb.save(arquivo_saida)

    return str(arquivo_saida)