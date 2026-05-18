import sys

import pandas as pd
from tkinter import Tk
from tkinter.filedialog import askopenfilename, asksaveasfilename

""" Script para automatização de geração de relatorios personalizados, com base na marketing report """

COLUNAS = [
    "_id",
    "personPhoneNumber",
    "personFullName",
    "personEmail",
    "cnpj",
    "razao_social",
    "nome_fantasia",
    "brandDealer",
    "brandReseller",
    "transacoes",
    # PIX
    "PIX_Transacoes",
    "PIX_ValorTotal",
    "PIXBANRISUL_Transacoes",
    "PIXBANRISUL_ValorTotal",
    "PIXMERCADOPAGO_Transacoes",
    "PIXMERCADOPAGO_ValorTotal",
    "PIXMULTIBANCO_Transacoes",
    "PIXMULTIBANCO_ValorTotal",
    "PIXPAYER_Transacoes",
    "PIXPAYER_ValorTotal",
    # RECARGA
    "RECARGA_Transacoes",
    "RECARGA_ValorTotal",
    # IDENTIFICACAO / CONTA
    "accountId",
    "companyId",
    "storeId",
    # NEGOCIO
    "businessType",
    "operationTypes",
    "paymentMethods",
    "acquirers",
    "additionalPlans",
    # DATAS / CICLO DE VIDA
    "data_criacao",
    "data_gatilho",
    "data_ultima_transacao",
    "dias_em_uso",
    "dias_inativo",
    # FINANCEIRO
    "valor",
]


class PipelineError(Exception):
    """Erro controlado do pipeline para mensagens amigaveis."""


def selecionar_arquivo():
    root = Tk()
    root.withdraw()

    try:
        arquivo = askopenfilename(
            title="Selecione a planilha",
            filetypes=[("Planilhas Excel", "*.xls *.xlsx")],
        )
    finally:
        root.destroy()

    if not arquivo:
        raise PipelineError("Nenhum arquivo selecionado.")

    return arquivo


def carregar_planilha(caminho_arquivo):
    try:
        return pd.read_excel(caminho_arquivo, dtype=str)
    except FileNotFoundError as exc:
        raise PipelineError("O arquivo selecionado nao foi encontrado.") from exc
    except PermissionError as exc:
        raise PipelineError(
            "Sem permissao para abrir o arquivo. Feche a planilha se ela estiver em uso."
        ) from exc
    except ValueError as exc:
        raise PipelineError(
            "Nao foi possivel ler a planilha. Verifique se o arquivo e um Excel valido."
        ) from exc
    except Exception as exc:
        raise PipelineError(f"Erro ao carregar a planilha: {exc}") from exc


def selecionar_colunas(df, colunas):
    colunas_ausentes = [coluna for coluna in colunas if coluna not in df.columns]

    if colunas_ausentes:
        raise PipelineError(
            "A planilha nao contem todas as colunas esperadas. "
            f"Colunas ausentes: {', '.join(colunas_ausentes)}"
        )

    return df[colunas]


def limpar_texto(valor):
    if pd.isna(valor):
        return ""

    return str(valor).strip()


def limpar_colunas(df, colunas):
    for coluna in colunas:
        if coluna == "personPhoneNumber":
            df[coluna] = df[coluna].apply(formatar_telefone)
        else:
            df[coluna] = df[coluna].apply(limpar_texto)

    return df


def exportar_planilha(df, nome_arquivo, formato_arquivo):
    caminho_saida = selecionar_arquivo_saida(nome_arquivo, formato_arquivo)

    try:
        if formato_arquivo == "csv":
            df.to_csv(caminho_saida, index=False, encoding="utf-8-sig")
        else:
            df.to_excel(caminho_saida, index=False)
    except PermissionError as exc:
        raise PipelineError(
            "Nao foi possivel salvar o arquivo. Feche o arquivo se ele estiver aberto e tente novamente."
        ) from exc
    except Exception as exc:
        raise PipelineError(f"Erro ao exportar a planilha: {exc}") from exc


def selecionar_arquivo_saida(nome_arquivo, formato_arquivo):
    root = Tk()
    root.withdraw()

    if formato_arquivo == "csv":
        extensao_padrao = ".csv"
        tipos_arquivo = [("Arquivo CSV", "*.csv")]
    else:
        extensao_padrao = ".xlsx"
        tipos_arquivo = [("Planilhas Excel", "*.xlsx")]

    try:
        caminho_saida = asksaveasfilename(
            title="Salvar planilha tratada",
            defaultextension=extensao_padrao,
            initialfile=f"{nome_arquivo}{extensao_padrao}",
            filetypes=tipos_arquivo,
        )
    finally:
        root.destroy()

    if not caminho_saida:
        raise PipelineError("Salvamento cancelado pelo usuario.")

    return caminho_saida


def solicitar_nome_funil():
    try:
        return input("Digite o nome do funil: ").strip()
    except EOFError as exc:
        raise PipelineError("Nao foi possivel ler o nome do funil.") from exc


def adicionar_coluna_funil(df, nome_funil):
    df.insert(0, "funil", nome_funil)

    return df


def juntar_valores_unicos(series):
    valores = []
    vistos = set()

    for valor in filter(None, series):
        if valor in vistos:
            continue

        vistos.add(valor)
        valores.append(valor)

    return ", ".join(valores)


def formatar_telefone(valor):
    if pd.isna(valor):
        return ""

    telefone = "".join(filter(str.isdigit, str(valor)))

    if telefone.startswith("55") and len(telefone) in [12, 13]:
        telefone = telefone[2:]

    if len(telefone) < 10:
        return telefone

    ddd = telefone[:2]
    numero = telefone[2:]

    if len(numero) == 9:
        return f"+55 {ddd} {numero[:5]}-{numero[5:]}"

    if len(numero) == 8:
        return f"+55 {ddd} {numero[:4]}-{numero[4:]}"

    return telefone


def gerar_relatorio_clientes_sem_pix(df):
    """
    Gera um relatorio contendo apenas clientes sem qualquer movimentacao PIX.

    A funcao converte as colunas relacionadas a PIX para valores numericos
    e mantem somente as linhas onde todas essas colunas possuem valor 0.
    """

    colunas_pix = [
        "PIX_Transacoes",
        "PIX_ValorTotal",
        "PIXBANRISUL_Transacoes",
        "PIXBANRISUL_ValorTotal",
        "PIXMERCADOPAGO_Transacoes",
        "PIXMERCADOPAGO_ValorTotal",
        "PIXMULTIBANCO_Transacoes",
        "PIXMULTIBANCO_ValorTotal",
        "PIXPAYER_Transacoes",
        "PIXPAYER_ValorTotal",
    ]

    for coluna in colunas_pix:
        df[coluna] = pd.to_numeric(df[coluna], errors="coerce").fillna(0)

    filtro_sem_pix = (df[colunas_pix] == 0).all(axis=1)

    return df[filtro_sem_pix]


def gerar_relatorio_clientes_sem_pix_ultimos_30_dias(df):
    """
    Gera um relatorio de clientes sem PIX considerando apenas os
    ultimos 30 dias com base em data_ultima_transacao.
    """

    df = filtrar_ultimos_30_dias(df)

    return gerar_relatorio_clientes_sem_pix(df)


def gerar_relatorio_clientes_sem_link_pix(df):
    """
    Gera um relatorio contendo apenas clientes sem link PIX.

    Considera como clientes sem link PIX aqueles cuja coluna
    paymentMethods nao contem o metodo PIX_LINK no periodo analisado
    e que nao possuam uso de PIX com adquirentes que sinalizam link PIX.
    """

    adquirentes_link_pix = ["PAYER", "BANRISUL", "MERCADOPAGO"]

    tem_pix_link = df["paymentMethods"].str.contains("PIX_LINK", na=False)
    tem_pix = df["paymentMethods"].str.contains('"PIX"', na=False)
    tem_adquirente_link_pix = df["acquirers"].str.contains(
        "|".join(adquirentes_link_pix), na=False
    )

    filtro_exclusao = tem_pix_link | (tem_pix & tem_adquirente_link_pix)

    return df[~filtro_exclusao]


def filtrar_ultimos_30_dias(df):
    datas = pd.to_datetime(df["data_ultima_transacao"], errors="coerce", utc=True)

    if datas.notna().sum() == 0:
        raise PipelineError(
            "Nao foi possivel identificar datas validas em data_ultima_transacao."
        )

    data_referencia = datas.max()
    data_corte = data_referencia - pd.Timedelta(days=30)
    filtro_periodo = datas >= data_corte

    return df[filtro_periodo]


def gerar_relatorio_clientes_sem_link_pix_ultimos_30_dias(df):
    """
    Gera um relatorio de clientes sem link PIX considerando apenas os
    ultimos 30 dias com base em data_ultima_transacao.
    """

    df = filtrar_ultimos_30_dias(df)

    return gerar_relatorio_clientes_sem_link_pix(df)


def selecionar_relatorio():
    print("\nSelecione o relatorio desejado:")
    print("1 - Relatorio de clientes sem PIX")
    print("2 - Relatorio de clientes sem PIX (ultimos 30 dias)")
    print("3 - Relatorio de clientes sem link PIX")
    print("4 - Relatorio de clientes sem link PIX (ultimos 30 dias)")

    try:
        opcao = input("\nDigite a opcao: ").strip()
    except EOFError as exc:
        raise PipelineError("Nao foi possivel ler a opcao do relatorio.") from exc

    relatorios = {
        "1": ("clientes-sem-pix", gerar_relatorio_clientes_sem_pix),
        "2": (
            "clientes-sem-pix-30-dias",
            gerar_relatorio_clientes_sem_pix_ultimos_30_dias,
        ),
        "3": ("clientes-sem-link-pix", gerar_relatorio_clientes_sem_link_pix),
        "4": (
            "clientes-sem-link-pix-30-dias",
            gerar_relatorio_clientes_sem_link_pix_ultimos_30_dias,
        ),
    }

    if opcao not in relatorios:
        raise PipelineError("Opcao de relatorio invalida.")

    return relatorios[opcao]


def selecionar_formato_saida():
    print("\nSelecione o formato de saida:")
    print("1 - Kommo")
    print("2 - Padrao")
    print("3 - Wix")

    try:
        opcao = input("\nDigite a opcao: ").strip()
    except EOFError as exc:
        raise PipelineError(
            "Nao foi possivel ler a opcao do formato de saida."
        ) from exc

    formatos = {"1": "kommo", "2": "padrao", "3": "wix"}

    if opcao not in formatos:
        raise PipelineError("Formato de saida invalido.")

    return formatos[opcao]


def montar_nome_arquivo_saida(nome_base_relatorio, formato_saida):
    if formato_saida in {"kommo", "wix"}:
        return f"{nome_base_relatorio}-{formato_saida}"

    return nome_base_relatorio


def aplicar_formato_kommo(df):
    """Aplica formatacao que o Kommo espera para importar."""

    nome_funil = solicitar_nome_funil()

    resellers_desconsiderados = ["SAIPOS", "ALPINO"]
    telefones_desconsiderados = [
        "+55 00 00000-0000",
        "+55 51 00000-0000",
        "+55 11 00000-0000",
        "+55 00 9999-9999",
        "+55 51 99999-9999",
        "+55 11 99999-9999",
    ]

    df = df[~df["brandReseller"].isin(resellers_desconsiderados)]
    df = df[~df["personPhoneNumber"].isin(telefones_desconsiderados)]

    colunas_kommo = [
        "personPhoneNumber",
        "personFullName",
        "personEmail",
        "cnpj",
        "razao_social",
        "nome_fantasia",
        "brandReseller",
    ]

    df = df[colunas_kommo]

    df = (
        df.groupby("personPhoneNumber", dropna=False)
        .agg(
            {
                "personFullName": "first",
                "personEmail": juntar_valores_unicos,
                "cnpj": lambda x: ", ".join(filter(None, x)),
                "razao_social": lambda x: ", ".join(filter(None, x)),
                "nome_fantasia": lambda x: ", ".join(filter(None, x)),
                "brandReseller": juntar_valores_unicos,
            }
        )
        .reset_index()
    )
    df = adicionar_coluna_funil(df, nome_funil)
    df.insert(1, "tituloLead", df["personFullName"].str.upper())

    ordem_colunas = [
        "funil",
        "tituloLead",
        "personEmail",
        "personFullName",
        "cnpj",
        "razao_social",
        "nome_fantasia",
        "personPhoneNumber",
        "brandReseller",
    ]

    df = df[ordem_colunas]

    return df


def aplicar_formato_wix(df):
    """Aplica formatacao que o Wix espera para importar."""

    colunas_wix = [
        "razao_social",
        "personEmail",
        "nome_fantasia",
    ]

    return df[colunas_wix]


def obter_formato_arquivo(formato_saida):
    if formato_saida == "wix":
        return "csv"

    return "xlsx"


def main():
    try:
        nome_base_relatorio, relatorio = selecionar_relatorio()
        formato_saida = selecionar_formato_saida()
        arquivo_entrada = selecionar_arquivo()

        df = carregar_planilha(arquivo_entrada)
        df = selecionar_colunas(df, COLUNAS)
        df = limpar_colunas(df, COLUNAS)
        df = relatorio(df)

        if formato_saida == "kommo":
            df = aplicar_formato_kommo(df)
        elif formato_saida == "wix":
            df = aplicar_formato_wix(df)

        print(df.head())

        nome_arquivo_saida = montar_nome_arquivo_saida(
            nome_base_relatorio, formato_saida
        )
        formato_arquivo = obter_formato_arquivo(formato_saida)
        exportar_planilha(df, nome_arquivo_saida, formato_arquivo)
        print("Planilha gerada com sucesso.")
    except KeyboardInterrupt:
        print("\nProcesso cancelado pelo usuario.")
        sys.exit(1)
    except PipelineError as exc:
        print(f"\nErro: {exc}")
        sys.exit(1)
    except Exception as exc:
        print(f"\nErro inesperado durante o processamento: {exc}")
        sys.exit(1)


if __name__ == "__main__":
    main()
