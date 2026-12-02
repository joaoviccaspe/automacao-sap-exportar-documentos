import os
import time
import pythoncom
import win32com.client
from pathlib import Path
from openpyxl import load_workbook


# ============================================================
# CONFIGURACOES
# ============================================================

# Os valores reais NAO devem ser versionados.
# Defina-os por variaveis de ambiente antes de executar, por exemplo
# (PowerShell):
#   $env:SAP_CAMINHO_EXCEL   = "C:\caminho\para\documentos.xlsx"
#   $env:SAP_PASTA_DOWNLOAD  = "C:\caminho\para\saida"
#   $env:SAP_FORNECEDOR      = "0000000000"
#   $env:SAP_EMPRESA         = "XXXX"
#   $env:SAP_MENU_NODE       = "F00000"

CAMINHO_EXCEL = os.getenv(
    "SAP_CAMINHO_EXCEL",
    str(Path.cwd() / "exemplo" / "documentos.xlsx")
)

PASTA_DOWNLOAD = os.getenv(
    "SAP_PASTA_DOWNLOAD",
    str(Path.cwd() / "saida")
)

FORNECEDOR = os.getenv("SAP_FORNECEDOR", "0000000000")  # codigo do fornecedor
EMPRESA = os.getenv("SAP_EMPRESA", "XXXX")              # codigo da empresa (BUKRS)

# No da arvore de menu (Area de Trabalho SAP) que abre a transacao
MENU_NODE = os.getenv("SAP_MENU_NODE", "F00000")

NOME_ABA = os.getenv("SAP_NOME_ABA", "Planilha1")



# ============================================================
# FUNCOES AUXILIARES
# ============================================================

def esperar_sap(session, segundos=0.5):
    """Espera o SAP terminar de processar."""

    time.sleep(segundos)

    while session.Busy:
        time.sleep(0.2)


def conectar_sap():

    print("1 - Inicializando COM...")

    pythoncom.CoInitialize()

    print("2 - Procurando SAP GUI...")

    SapGuiAuto = win32com.client.GetObject("SAPGUI")

    print("3 - SAP GUI encontrado.")

    application = SapGuiAuto.GetScriptingEngine

    print("4 - Scripting Engine encontrado.")

    if application.Children.Count == 0:
        raise Exception(
            "SAP GUI esta aberto, mas nao existe nenhuma conexao ativa."
        )

    connection = application.Children(0)

    print("5 - Conexao SAP encontrada.")

    if connection.Children.Count == 0:
        raise Exception(
            "Existe uma conexao SAP, mas nenhuma sessao esta aberta."
        )

    session = connection.Children(0)

    print("6 - Sessao SAP encontrada.")
    print("SAP conectado com sucesso!")

    return session

def ler_documentos_excel():

    workbook = load_workbook(
        CAMINHO_EXCEL,
        data_only=True
    )

    planilha = workbook[NOME_ABA]

    documentos = []

    # E1 = cabecalho "Documento"
    # E2 = primeiro documento
    for linha in range(2, planilha.max_row + 1):

        valor = planilha[f"E{linha}"].value

        # Ignora células vazias
        if valor is None:
            continue

        # Evita 242 virar "242.0"
        if isinstance(valor, float) and valor.is_integer():
            valor = int(valor)

        documento = str(valor).strip()

        documentos.append(
            {
                "linha": linha,
                "documento": documento
            }
        )

    workbook.close()

    return documentos


# ============================================================
# AUTOMACAO SAP
# ============================================================

# ============================================================
# RETORNAR AO INICIO DO SAP
# ============================================================

def voltar_inicio_sap(session):

    print("")
    print("Retornando ao menu inicial do SAP...")

    while session.Children.Count > 1:
        try:
            session.findById("wnd[1]").close()
            time.sleep(0.5)
        except:
            break

    esperar_sap(session)

    campo_comando = session.findById(
        "wnd[0]/tbar[0]/okcd"
    )

    campo_comando.text = "/n"

    session.findById("wnd[0]").sendVKey(0)

    esperar_sap(session)

    print("Menu inicial do SAP carregado.")


# ============================================================
# AUTOMACAO SAP
# ============================================================


def executar_sap(session, documento):

    print("")
    print(f"Documento: {documento}")
    # --------------------------------------------------------
    # MAXIMIZAR
    # --------------------------------------------------------

    session.findById("wnd[0]").maximize

    # --------------------------------------------------------
    # MENU
    # --------------------------------------------------------

    menu = session.findById(
        "wnd[0]/usr/cntlIMAGE_CONTAINER/"
        "shellcont/shell/shellcont[0]/shell"
    )

    menu.selectedNode = MENU_NODE
    menu.doubleClickNode(MENU_NODE)

    esperar_sap(session)

    # --------------------------------------------------------
    # SELECAO
    # --------------------------------------------------------

    session.findById(
        "wnd[0]/usr/radX_AISEL"
    ).select()

    session.findById(
        "wnd[0]/usr/ctxtKD_LIFNR-LOW"
    ).text = FORNECEDOR

    session.findById(
        "wnd[0]/usr/ctxtKD_BUKRS-LOW"
    ).text = EMPRESA

    session.findById(
        "wnd[0]/usr/radX_AISEL"
    ).setFocus()

    # Executar
    session.findById(
        "wnd[0]/tbar[1]/btn[8]"
    ).press()

    esperar_sap(session)

    # --------------------------------------------------------
    # ABRIR ITEM
    # --------------------------------------------------------

    session.findById(
        "wnd[0]/usr/lbl[133,8]"
    ).setFocus()

    session.findById(
        "wnd[0]/usr/lbl[133,8]"
    ).caretPosition = 5

    session.findById(
        "wnd[0]"
    ).sendVKey(2)

    esperar_sap(session)

    # --------------------------------------------------------
    # FILTRO
    # --------------------------------------------------------

    session.findById(
        "wnd[0]/tbar[1]/btn[38]"
    ).press()

    esperar_sap(session)

    campo_documento = session.findById(
        "wnd[1]/usr/"
        "ssub%_SUBSCREEN_FREESEL:SAPLSSEL:1105/"
        "ctxt%%DYN001-LOW"
    )

    # Numero do documento lido da planilha
    campo_documento.text = documento
    campo_documento.caretPosition = len(documento)

    session.findById(
        "wnd[1]/tbar[0]/btn[0]"
    ).press()

    esperar_sap(session)

    # --------------------------------------------------------
    # ABRIR DOCUMENTO
    # --------------------------------------------------------

    session.findById(
        "wnd[0]/usr/lbl[122,10]"
    ).setFocus()

    session.findById(
        "wnd[0]/usr/lbl[122,10]"
    ).caretPosition = 5

    session.findById(
        "wnd[0]"
    ).sendVKey(2)

    esperar_sap(session)

    session.findById(
        "wnd[0]/usr/txtBSEG-AUGBL"
    ).setFocus()

    session.findById(
        "wnd[0]/usr/txtBSEG-AUGBL"
    ).caretPosition = 9

    session.findById(
        "wnd[0]"
    ).sendVKey(2)

    esperar_sap(session)

    # --------------------------------------------------------
    # GOS
    # --------------------------------------------------------

    gos = session.findById(
        "wnd[0]/titl/shellcont[1]/shell"
    )

    gos.pressContextButton("%GOS_TOOLBOX")

    gos.selectContextMenuItem(
        "%GOS_VIEW_ATTA"
    )

    esperar_sap(session)

    # --------------------------------------------------------
    # SELECIONAR PRIMEIRO ANEXO
    # --------------------------------------------------------

    anexos = session.findById(
        "wnd[1]/usr/"
        "cntlCONTAINER_0100/"
        "shellcont/shell"
    )

    anexos.currentCellColumn = "BITM_DESCR"
    anexos.selectedRows = "0"

    anexos.pressToolbarButton(
        "%ATTA_EXPORT"
    )

    esperar_sap(session)

    # --------------------------------------------------------
    # SALVAR ARQUIVO
    # --------------------------------------------------------

    Path(PASTA_DOWNLOAD).mkdir(
        parents=True,
        exist_ok=True
    )

    session.findById(
        "wnd[1]/usr/ctxtDY_PATH"
    ).text = PASTA_DOWNLOAD

    # Nome do arquivo = numero do documento
    session.findById(
        "wnd[1]/usr/ctxtDY_FILENAME"
    ).text = documento

    print(
        f"Salvando documento {documento} em:"
    )

    print(PASTA_DOWNLOAD)

    # Botao salvar
    session.findById(
        "wnd[1]/tbar[0]/btn[0]"
    ).press()

    esperar_sap(session)

    print(
        f"Documento {documento} processado com sucesso."
    )


# ============================================================
# MAIN
# ============================================================

def main():

    try:

        # Ler todos os documentos da coluna E
        documentos = ler_documentos_excel()

        if not documentos:
            print("Nenhum documento encontrado na coluna E.")
            return

        print("")
        print("=" * 50)
        print("DOCUMENTOS ENCONTRADOS")
        print("=" * 50)

        for item in documentos:
            print(
                f"E{item['linha']} = "
                f"{item['documento']}"
            )

        print("")
        print(
            f"Total: {len(documentos)} documentos"
        )

        # Conecta uma unica vez ao SAP
        session = conectar_sap()

        print("")
        print("SAP conectado.")

        # AGORA PROCESSA TODOS OS DOCUMENTOS
        documentos_teste = documentos

        for numero, item in enumerate(
            documentos_teste,
            start=1
        ):

            linha = item["linha"]
            documento = item["documento"]

            print("")
            print("=" * 50)

            print(
                f"[{numero}/{len(documentos_teste)}] "
                f"E{linha} -> Documento {documento}"
            )

            print("=" * 50)

            try:

                # Do segundo documento em diante,
                # volta ao menu inicial do SAP
                if numero > 1:
                    voltar_inicio_sap(session)

                executar_sap(
                    session,
                    documento
                )

                print("")
                print(
                    f"SUCESSO: {documento}"
                )

            except Exception as erro:

                print("")
                print(
                    f"ERRO NO DOCUMENTO {documento}:"
                )

                print(erro)

                # Continua para o proximo documento
                continue

        print("")
        print("=" * 50)
        print("PROCESSAMENTO FINALIZADO")
        print("=" * 50)

    except Exception as erro:

        print("")
        print("ERRO NA AUTOMACAO:")
        print(erro)

    input(
        "\nPressione ENTER para encerrar..."
    )


if __name__ == "__main__":
    main()