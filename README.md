# Automação SAP para Exportação de Documentos

Projeto de automação RPA desenvolvido em Python para automatizar
a localização e exportação de anexos de documentos no SAP GUI.

## 📌 Sobre o projeto

A automação lê números de documentos registrados em uma planilha
Excel e utiliza o SAP GUI Scripting para executar automaticamente
as etapas necessárias dentro do SAP.

O objetivo é reduzir atividades manuais e repetitivas relacionadas
à consulta e exportação de documentos.

## ⚙️ Como funciona

1. Leitura dos números dos documentos em uma planilha Excel
2. Conexão com uma sessão ativa do SAP GUI
3. Navegação automática pelo SAP
4. Aplicação dos filtros necessários
5. Localização do documento
6. Acesso aos anexos
7. Exportação do arquivo
8. Salvamento automático em uma pasta definida
9. Processamento dos próximos documentos da lista

## 🛠️ Tecnologias utilizadas

- Python
- SAP GUI Scripting
- PyWin32
- OpenPyXL
- Excel
- Automação RPA

## 📋 Pré-requisitos

- Windows
- Python instalado
- SAP GUI instalado
- SAP GUI Scripting habilitado
- Sessão do SAP previamente autenticada

## 📦 Instalação

Instale as dependências:

pip install -r requirements.txt

## 🔧 Configuração

As informações específicas do ambiente não são armazenadas
diretamente no código.

Elas podem ser configuradas através de variáveis de ambiente.

Exemplo no PowerShell:

$env:SAP_CAMINHO_EXCEL = "C:\caminho\documentos.xlsx"
$env:SAP_PASTA_DOWNLOAD = "C:\caminho\saida"
$env:SAP_FORNECEDOR = "0000000000"
$env:SAP_EMPRESA = "XXXX"
$env:SAP_MENU_NODE = "F00000"

Depois, execute:

python automacao_sap_exportar_documentos.py

## 🔒 Segurança e privacidade

Este repositório foi preparado exclusivamente para fins de
portfólio e demonstração técnica.

Dados corporativos, códigos internos, números de documentos,
caminhos de rede e demais informações específicas do ambiente
original foram removidos ou substituídos por valores genéricos.

O projeto não contém credenciais de acesso ao SAP.

## 🎯 Competências demonstradas

Este projeto demonstra conhecimentos práticos em:

- Automação de processos (RPA)
- Python
- Integração com SAP GUI
- Manipulação de planilhas Excel
- Automação via COM
- Tratamento de múltiplos documentos
- Organização e parametrização de scripts

## ⚠️ Observação

A automação depende da estrutura das telas e dos identificadores
dos elementos do SAP GUI utilizados no ambiente em que foi
desenvolvida.

Adaptações podem ser necessárias para utilização em outros
ambientes SAP.
