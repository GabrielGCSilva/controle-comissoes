<a id="top"></a>

<div align="center">

# Automatizador de Comissões

**🇧🇷** Automação local em Python para controle de comissões a partir de relatórios exportados do Applix.
<br>
**🇺🇸** Local Python automation for commission control based on reports exported from Applix.

![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-3.x-1F7244)
![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)
![Last commit](https://img.shields.io/github/last-commit/GabrielGCSilva/controle-comissoes)
![Repo size](https://img.shields.io/github/repo-size/GabrielGCSilva/controle-comissoes)

[🇧🇷 Português](#pt) · [🇺🇸 English](#en)

</div>

---

<a id="pt"></a>

## 🇧🇷 Português

### Índice

1. [Sobre o projeto](#pt-sobre)
2. [Screenshots](#pt-screenshots)
3. [Funcionalidades](#pt-funcionalidades)
4. [Regras de negócio](#pt-regras)
5. [Stack tecnológico](#pt-stack)
6. [Arquitetura](#pt-arquitetura)
7. [Estrutura do projeto](#pt-estrutura)
8. [Pré-requisitos](#pt-prerequisitos)
9. [Instalação](#pt-instalacao)
10. [Como usar](#pt-uso)
11. [Formato esperado dos arquivos](#pt-formato)
12. [Condições de pagamento suportadas](#pt-pagamentos)
13. [Segurança e integridade](#pt-seguranca)
14. [Limitações conhecidas](#pt-limitacoes)
15. [Roadmap](#pt-roadmap)
16. [Contribuição](#pt-contribuicao)
17. [Licença](#pt-licenca)
18. [Contato](#pt-contato)
19. [Agradecimentos](#pt-agradecimentos)

<a id="pt-sobre"></a>

### Sobre o projeto

O **Automatizador de Comissões** é uma aplicação desktop desenvolvida em Python que lê relatórios de produtos e serviços exportados do sistema Applix, valida os dados, faz uma prévia e insere os lançamentos automaticamente nas abas individuais dos vendedores em uma planilha mestre (`.xlsx`).

**Problema que resolve:** consolidar manualmente os relatórios de faturamento de produtos e serviços, calculando prazos de pagamento e parcelas pagas de forma repetitiva, é um processo demorado e sujeito a erros humanos.

**Objetivo:**

- Eliminar a digitação manual de notas, clientes e valores na planilha de comissões.
- Garantir a integridade das fórmulas e o layout das abas existentes.
- Calcular automaticamente a quantidade de parcelas vencidas com base na data de geração do relatório.
- Gerar um arquivo histórico de fechamento mensal seguro.

<a id="pt-screenshots"></a>

### Screenshots

<div align="center">
  <img src="docs/screenshots/interface-principal.png" alt="Interface do Automatizador de Comissões com campos de seleção de arquivos e regras de segurança" width="600"><br>
  <sub>Interface principal com seletores de arquivos e regras de segurança</sub>
</div>

<a id="pt-funcionalidades"></a>

### Funcionalidades

| Funcionalidade | Descrição |
| :--- | :--- |
| **Interface Gráfica (GUI)** | Interface amigável via Tkinter para seleção de arquivos, prévia e execução. |
| **Prévia de Lançamentos** | Simulação em memória que exibe o que será incluído, ignorado ou conflitado sem alterar nenhum arquivo. |
| **Aplicação Segura** | Gera um arquivo `*_MESTRE.xlsx` e nunca sobrescreve o arquivo modelo original. |
| **Detecção de Duplicatas** | Impede a inserção de notas (NF + Data + Cliente) que já existam na aba do vendedor. |
| **Cálculo de Parcelas Pagas** | Identifica automaticamente quantas parcelas já venceram com base na data do relatório. |
| **Backup Mensal** | Cria uma cópia automática na pasta `Fechamentos/AAAA-MM/` com timestamp de execução. |

<a id="pt-regras"></a>

### Regras de negócio

O script foi programado com travas rígidas para evitar erros na comissão:

1. **Abas Protegidas:** As abas `Geral` e `Pagamentos` jamais são editadas. O script verifica a assinatura das células antes e depois e aborta se detectar qualquer alteração indevida.
2. **Filtro "Sem duplicata":** Qualquer lançamento cuja condição de pagamento contenha "Sem duplicata" é sumariamente ignorado.
3. **Aliases de Vendedores:** Se o nome no relatório não bater com o nome da aba (ex: "Anderson Figueiredo" vs "Anderson"), um dicionário de `ALIASES` faz a correspondência. Se o vendedor não tiver aba, o lançamento fica pendente.
4. **Conflitos:** Se o script encontrar a mesma nota e data, mas com cliente diferente, o lançamento é bloqueado para conferência humana.
5. **Preservação de Fórmulas:** As fórmulas (colunas H:K e M:P) são copiadas e traduzidas automaticamente via `openpyxl.Translator`, mantendo o padrão da linha 19.
6. **Ordenação:** Os dados são sempre reordenados por data e depois por número da nota.

<a id="pt-stack"></a>

### Stack tecnológico

| Tecnologia | Versão | Uso |
| :--- | :--- | :--- |
| **Python** | 3.10+ | Linguagem base do projeto. |
| **Tkinter** | Nativo | Interface gráfica (GUI). |
| **openpyxl** | 3.x | Leitura, escrita e preservação de fórmulas em arquivos Excel. |
| **Bibliotecas padrão** | - | `pathlib`, `shutil`, `re`, `unicodedata`, `datetime`, `collections`. |

<a id="pt-arquitetura"></a>

### Arquitetura

O fluxo de execução do script é dividido em etapas claras, do recebimento dos arquivos até a gravação final:

- **App (Tkinter):** Interface que recebe os caminhos dos três arquivos.
- **process():** Orquestrador central que valida as regras de negócio.
- **read_product_rows() / read_service_rows():** Extração e limpeza dos dados dos relatórios.
- **parse_payment() / paid_installments():** Cálculo de parcelas e detecção de pendências.
- **append_and_sort():** Inserção segura nas abas dos vendedores, preservando as fórmulas originais.

<a id="pt-estrutura"></a>

### Estrutura do projeto

```text
AutomatizarComissoes/
├── automacao_comissoes.py     # Script principal (código único)
├── requirements.txt           # Dependências (openpyxl)
├── README.md                  # Documentação
├── docs/
│   └── screenshots/
│       └── interface-principal.png
├── Fechamentos/               # (Gerado automaticamente)
│   └── AAAA-MM/               # Cópias de fechamento mensal
└── *.xlsx                     # Planilhas modelo e mestre (não versionadas)
<a id="pt-prerequisitos"></a>

Pré-requisitos
Python 3.10 ou superior.

Sistema operacional com suporte a interface gráfica (Windows, Linux ou macOS).

pip para instalação da dependência.

<a id="pt-instalacao"></a>

Instalação
1. Clonar o repositório

bash
git clone https://github.com/GabrielGCSilva/controle-comissoes.git
cd controle-comissoes
2. Criar e ativar um ambiente virtual (recomendado)

powershell
# Windows (PowerShell)
python -m venv venv
.\venv\Scripts\Activate.ps1
bash
# Linux / macOS
python3 -m venv venv
source venv/bin/activate
3. Instalar dependências

bash
pip install openpyxl
<a id="pt-uso"></a>

Como usar
Execute o script: python automacao_comissoes.py (ou o nome do seu arquivo .py).

Na interface, clique em Procurar e selecione os três arquivos:

Planilha de comissões: O arquivo modelo original ou o último *_MESTRE.xlsx.

Relatório de Produtos: Exportação .xlsx do Applix.

Relatório de Serviços: Exportação .xlsx do Applix.

Clique em 1. Analisar / prévia. O painel inferior mostrará o que será incluído, duplicado, ignorado ou conflitado.

Se a prévia estiver correta, clique em 2. Atualizar planilha.

O script gerará o arquivo Controle_Comissoes_MESTRE.xlsx e salvará a cópia em Fechamentos/AAAA-MM/.

<a id="pt-formato"></a>

Formato esperado dos arquivos
Os arquivos exportados do Applix devem obrigatoriamente conter as seguintes colunas (o script detecta automaticamente se os nomes contiverem as palavras-chave):

Produtos:

Vendedor, Nota (ou NF), Cliente, Emissão, Cond. Pagto, Valor Total.

Serviços:

Vendedor, NFSe (ou Nota), Emissão, Cond. Pagto, Cliente, Desc. CNAE, Vl. Total Serviços.

A linha de dados da planilha modelo deve iniciar na linha 19 e ir até a linha 118. A linha 19 é usada como molde para as fórmulas.

<a id="pt-pagamentos"></a>

Condições de pagamento suportadas
O script interpreta os seguintes formatos textuais na coluna de condição:

Condição no Relatório	Parcelas	1º Vencimento
Quitado / À vista	1	Data da Emissão
Crédito Nx / 1x	N	Emissão + 30 dias
28/56 (ou outros com barra)	Nº de prazos	Emissão + 1º prazo
Entrada + Nx	N (entrada não conta)	Emissão + 30 dias
XX Dias	1	Emissão + XX dias
<a id="pt-seguranca"></a>

Segurança e integridade
O arquivo modelo nunca é sobrescrito. O script sempre gera um novo arquivo com o sufixo _MESTRE.

Antes de salvar, o script calcula o hash de células (estilos, fórmulas, etc.) das abas Geral e Pagamentos. Se qualquer célula for alterada inadvertidamente, a operação é cancelada.

A capacidade máxima de vendas por aba é validada antes da gravação para evitar estouro de layout.

<a id="pt-limitacoes"></a>

Limitações conhecidas
A planilha modelo precisa seguir o layout rígido (dados de A:G e L, linhas 19 a 118).

Depende da exportação manual prévia no sistema Applix.

Não realiza a baixa bancária real, apenas calcula parcelas vencidas pelo prazo.

<a id="pt-roadmap"></a>

Roadmap
Itens abaixo são sugestões, não compromissos.

□ Testes automatizados com pytest para as funções de parsing de pagamento.
□ Empacotamento em executável .exe (PyInstaller) para facilitar o uso por pessoas não técnicas.
□ Migração gradual para uma interface web simples (Streamlit ou Flask).
□ Leitura automática de exportações em PDF (OCR).
<a id="pt-contribuicao"></a>

Contribuição
Faça um fork do projeto.

Crie uma branch para sua alteração: git checkout -b feature/minha-feature.

Faça o commit: git commit -m "Descreve a alteração".

Envie a branch: git push origin feature/minha-feature.

Abra um Pull Request.

Padrões de código: PEP 8, type hints sempre que possível e docstrings explicativas nas funções de negócio.

<a id="pt-licenca"></a>

Licença
Distribuído sob a licença MIT. Consulte o arquivo LICENSE.

<a id="pt-contato"></a>

Contato
Gabriel Gimenes

E-mail: gabrielgimenes.vot@gmail.com

LinkedIn: Gabriel Gimenes

<a id="pt-agradecimentos"></a>

Agradecimentos
Python

openpyxl

Task: agradecimento especial à empresa Task, que utilizou este projeto.

⬆ Voltar ao topo

text

### 3. Cole a Parte 2 (Inglês) logo abaixo do que você colou
```markdown

---

<a id="en"></a>

## 🇺🇸 English

### Table of contents

1. [About the project](#en-about)
2. [Screenshots](#en-screenshots)
3. [Features](#en-features)
4. [Business rules](#en-rules)
5. [Tech stack](#en-stack)
6. [Architecture](#en-architecture)
7. [Project structure](#en-structure)
8. [Prerequisites](#en-prerequisites)
9. [Installation](#en-installation)
10. [How to use](#en-usage)
11. [Expected file format](#en-format)
12. [Supported payment terms](#en-payments)
13. [Security and integrity](#en-security)
14. [Known limitations](#en-limitations)
15. [Roadmap](#en-roadmap)
16. [Contributing](#en-contributing)
17. [License](#en-license)
18. [Contact](#en-contact)
19. [Acknowledgments](#en-acknowledgments)

<a id="en-about"></a>

### About the project

The **Commission Automator** is a desktop application built in Python that reads product and service reports exported from the Applix system, validates the data, provides a preview, and automatically inserts the records into the individual seller tabs within a master spreadsheet (`.xlsx`).

**Problem it addresses:** Manually consolidating product and service billing reports, calculating payment terms, and tracking paid installments is a repetitive and error-prone process.

**Goals:**

- Eliminate manual typing of invoices, clients, and amounts into the commission spreadsheet.
- Ensure the integrity of formulas and the layout of existing tabs.
- Automatically calculate the number of overdue installments based on the report generation date.
- Generate a secure monthly closing history file.

<a id="en-screenshots"></a>

### Screenshots

<div align="center">
  <img src="docs/screenshots/interface-principal.png" alt="Commission Automator interface with file selection fields and security rules" width="600"><br>
  <sub>Main interface with file selectors and security rules</sub>
</div>

<a id="en-features"></a>

### Features

| Feature | Description |
| :--- | :--- |
| **GUI Interface** | User-friendly Tkinter interface for file selection, preview, and execution. |
| **Record Preview** | In-memory simulation displaying what will be added, ignored, or flagged as conflicts without changing any files. |
| **Safe Application** | Generates a `*_MESTRE.xlsx` file and never overwrites the original template. |
| **Duplicate Detection** | Prevents insertion of invoices (Invoice + Date + Client) already existing in the seller's tab. |
| **Paid Installments Calc** | Automatically identifies how many installments are due based on the report date. |
| **Monthly Backup** | Automatically creates a copy in the `Fechamentos/YYYY-MM/` folder with an execution timestamp. |

<a id="en-rules"></a>

### Business rules

The script is programmed with strict safeguards to prevent commission errors:

1. **Protected Tabs:** The `Geral` (General) and `Pagamentos` (Payments) tabs are never edited. The script verifies the cell signatures before and after, aborting if any unauthorized change is detected.
2. **"Sem duplicata" (No duplicate) Filter:** Any record whose payment term contains "Sem duplicata" is automatically ignored.
3. **Seller Aliases:** If the name in the report does not match the tab name (e.g., "Anderson Figueiredo" vs "Anderson"), an `ALIASES` dictionary maps them. If the seller has no tab, the record is held as pending.
4. **Conflicts:** If the script finds the same invoice and date but with a different client, the record is blocked for human review.
5. **Formula Preservation:** Formulas (columns H:K and M:P) are copied and automatically translated via `openpyxl.Translator`, maintaining the pattern from row 19.
6. **Sorting:** Data is always re-sorted by date and then by invoice number.

<a id="en-stack"></a>

### Tech stack

| Technology | Version | Purpose |
| :--- | :--- | :--- |
| **Python** | 3.10+ | Project base language. |
| **Tkinter** | Native | Graphical User Interface (GUI). |
| **openpyxl** | 3.x | Reading, writing, and preserving Excel formulas. |
| **Standard Libraries** | - | `pathlib`, `shutil`, `re`, `unicodedata`, `datetime`, `collections`. |

<a id="en-architecture"></a>

### Architecture

The script's execution flow is divided into clear stages, from receiving files to the final save:

- **App (Tkinter):** Interface that receives the paths of the three files.
- **process():** Central orchestrator that validates business rules.
- **read_product_rows() / read_service_rows():** Extraction and cleaning of report data.
- **parse_payment() / paid_installments():** Calculation of installments and detection of pending items.
- **append_and_sort():** Safe insertion into seller tabs, preserving original formulas.

<a id="en-structure"></a>

### Project structure

```text
AutomatizarComissoes/
├── automacao_comissoes.py     # Main script (single file)
├── requirements.txt           # Dependencies (openpyxl)
├── README.md                  # Documentation
├── docs/
│   └── screenshots/
│       └── interface-principal.png
├── Fechamentos/               # (Generated automatically)
│   └── YYYY-MM/               # Monthly closing copies
└── *.xlsx                     # Template and master spreadsheets (not versioned)
<a id="en-prerequisites"></a>

Prerequisites
Python 3.10 or higher.

Operating system with GUI support (Windows, Linux, or macOS).

pip for dependency installation.

<a id="en-installation"></a>

Installation
1. Clone the repository

bash
git clone https://github.com/GabrielGCSilva/controle-comissoes.git
cd controle-comissoes
2. Create and activate a virtual environment (recommended)

powershell
# Windows (PowerShell)
python -m venv venv
.\venv\Scripts\Activate.ps1
bash
# Linux / macOS
python3 -m venv venv
source venv/bin/activate
3. Install dependencies

bash
pip install openpyxl
<a id="en-usage"></a>

How to use
Run the script: python automacao_comissoes.py (or your .py file name).

In the interface, click Procurar (Browse) and select the three files:

Commission spreadsheet: The original template or the latest *_MESTRE.xlsx.

Product Report: .xlsx export from Applix.

Service Report: .xlsx export from Applix.

Click 1. Analisar / prévia (Analyze / preview). The bottom panel will show what will be added, duplicated, ignored, or flagged as conflicts.

If the preview is correct, click 2. Atualizar planilha (Update spreadsheet).

The script will generate the Controle_Comissoes_MESTRE.xlsx file and save the copy in Fechamentos/YYYY-MM/.

<a id="en-format"></a>

Expected file format
Files exported from Applix must strictly contain the following columns (the script automatically detects them if the names contain the keywords):

Products:

Vendedor (Seller), Nota/NF (Invoice), Cliente (Client), Emissão (Issue Date), Cond. Pagto (Payment Term), Valor Total (Total Amount).

Services:

Vendedor (Seller), NFSe (Invoice), Emissão (Issue Date), Cond. Pagto (Payment Term), Cliente (Client), Desc. CNAE (Description), Vl. Total Serviços (Total Service Amount).

The data rows in the template spreadsheet must start at row 19 and go up to row 118. Row 19 is used as the formula template.

<a id="en-payments"></a>

Supported payment terms
The script interprets the following text formats in the payment term column:

Term in Report	Installments	1st Due Date
Quitado / À vista (Paid / Cash)	1	Issue Date
Crédito Nx / 1x (Credit Nx)	N	Issue Date + 30 days
28/56 (or others with slash)	Number of terms	Issue Date + 1st term
Entrada + Nx (Down payment + Nx)	N (down payment excluded)	Issue Date + 30 days
XX Dias (XX Days)	1	Issue Date + XX days
<a id="en-security"></a>

Security and integrity
The template file is never overwritten. The script always generates a new file with the _MESTRE suffix.

Before saving, the script calculates the cell hash (styles, formulas, etc.) of the Geral and Pagamentos tabs. If any cell is inadvertently changed, the operation is canceled.

The maximum sales capacity per tab is validated before writing to avoid layout overflow.

<a id="en-limitations"></a>

Known limitations
The template spreadsheet must strictly follow the layout (data from A:G and L, rows 19 to 118).

Depends on manual prior export from the Applix system.

Does not perform actual bank clearance; only calculates overdue installments based on terms.

<a id="en-roadmap"></a>

Roadmap
The items below are suggestions, not commitments.

□ Automated tests with pytest for the payment parsing functions.
□ Packaging into a .exe executable (PyInstaller) to ease use by non-technical users.
□ Gradual migration to a simple web interface (Streamlit or Flask).
□ Automatic reading of PDF exports (OCR).
<a id="en-contributing"></a>

Contributing
Fork the project.

Create a branch for your change: git checkout -b feature/my-feature.

Commit your changes: git commit -m "Describe the change".

Push the branch: git push origin feature/my-feature.

Open a Pull Request.

Code standards: PEP 8, type hints whenever possible, and explanatory docstrings for business functions.

<a id="en-license"></a>

License
Distributed under the MIT License. See the LICENSE file.

<a id="en-contact"></a>

Contact
Gabriel Gimenes

E-mail: gabrielgimenes.vot@gmail.com

LinkedIn: Gabriel Gimenes

<a id="en-acknowledgments"></a>

Acknowledgments
Python

openpyxl

Task: special thanks to Task, the company that used this project.

⬆ Back to top