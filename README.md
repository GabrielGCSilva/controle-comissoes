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

O fluxo de execução do script segue a seguinte lógica:

```text
┌──────────────┐       ┌──────────────┐       ┌───────────────────────┐
│  App (Tk)    │──────▶│  process()   │──────▶│ read_product_rows()   │
│  Interface   │       │  Orquestrador│       │ read_service_rows()   │
└──────────────┘       └──────────────┘       └───────────────────────┘
                              │
                              ▼
               ┌─────────────────────────────┐
               │ parse_payment()             │
               │ paid_installments()         │
               │ Validação de Aliases/Dups   │
               └─────────────────────────────┘
                              │
                              ▼
               ┌─────────────────────────────┐
               │ append_and_sort()           │
               │ Aplica na aba do Vendedor   │
               └─────────────────────────────┘