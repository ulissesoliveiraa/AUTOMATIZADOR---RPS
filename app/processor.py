from app.excel_utils import (
    identificar_unidade_rps,
    buscar_dados_controle,
    contar_os_effort,
    preencher_rps,
    CentroCustoNaoEncontradoException
)


def gerar_contagem_zerada():
    tipos = [
        "MANUTENÇÃO CORRETIVA",
        "MANUTENÇÃO PREVENTIVA",
        "SERVIÇO DE CALIBRAÇÃO",
        "SERVIÇO DE SEGURANÇA ELÉTRICA",
        "SERVIÇO DE METROLOGIA LEGAL",
        "SERVIÇO DE QUALIFICAÇÃO E CERTIFICAÇÃO"
    ]

    return {
        tipo: {
            "abertas": 0,
            "fechadas": 0
        }
        for tipo in tipos
    }


def processar_rps(
    rps_path,
    controle_path,
    relatorio_path,
    pasta_saida,
    gerar_zerado=False
):

    unidade, metodo = identificar_unidade_rps(rps_path)

    if not unidade:
        raise Exception(
            "Não foi possível identificar a unidade do RPS."
        )

    dados_controle = buscar_dados_controle(
        controle_path,
        unidade
    )

    try:
        diagnostico = contar_os_effort(
            relatorio_path,
            unidade,
            dados_controle["periodo"]
        )

        contagem_os = diagnostico["resultado"]
        unidade_effort = diagnostico["unidade_effort"]
        score_mapa = diagnostico["score_mapa"]

    except CentroCustoNaoEncontradoException as e:

        if not gerar_zerado:
            raise e

        contagem_os = gerar_contagem_zerada()
        unidade_effort = e.unidade_effort
        score_mapa = "Centro não encontrado no relatório"

    arquivo_saida = preencher_rps(
        rps_path,
        dados_controle,
        contagem_os,
        pasta_saida
    )

    resumo_contagem = ""

    for tipo, valores in contagem_os.items():
        resumo_contagem += (
            f"{tipo}: "
            f"Abertas {valores['abertas']} | "
            f"Fechadas {valores['fechadas']}\n"
        )

    return (
        f"RPS preenchido com sucesso!\n\n"
        f"Unidade do RPS:\n{unidade}\n\n"
        f"Centro de Custo usado no Effort:\n{unidade_effort}\n\n"
        f"Similaridade do mapeamento: {score_mapa}\n\n"
        f"Data: {dados_controle['data']}\n"
        f"Ordem: {dados_controle['ordem']}\n"
        f"Período: {dados_controle['periodo']}\n\n"
        f"Contagem usada:\n{resumo_contagem}\n"
        f"Arquivo gerado:\n{arquivo_saida}"
    )