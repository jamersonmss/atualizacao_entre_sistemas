# 🔄 Atualização de Preços entre Sistemas (Origem ➔ Destino)

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-2.2%2B-150458?style=for-the-badge&logo=pandas&logoColor=white)
![OpenPyXL](https://img.shields.io/badge/Excel-OpenPyXL-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![ReportLab](https://img.shields.io/badge/PDF-ReportLab-D93025?style=for-the-badge&logo=adobeacrobatreader&logoColor=white)

Automação em Python para cruzar planilhas de produtos entre dois sistemas distintos, atualizar preços com precisão, sinalizar códigos aproximados em relatório PDF para revisão manual e preparar novos cadastros automaticamente para importação. 

---

## 🗺️ Fluxo de Funcionamento

```mermaid
flowchart TD
    A[📄 origem.xlsx<br/>Sistema A] --> C{⚙️ atualizar_precos.py<br/>Limpeza de códigos e preços}
    B[📄 destino.xlsx<br/>Sistema B] --> C

    C --> D{Código existe<br/>exatamente igual?}

    D -- ✅ Sim --> E[💰 Atualiza o Preço<br/>no registro existente]
    D -- ❌ Não --> F{Existe código<br/>aproximado?<br/>Zero à esq. / ≥ 80%}

    F -- ⚠️ Sim --> G[📑 Não altera automaticamente<br/>Registra no Relatório PDF]
    F -- ❌ Não --> H[🆕 Cria nova linha com ID vazio<br/>+ campos padrão preenchidos]

    E --> I[📊 saida/destino_atualizado.xlsx]
    H --> I
    G --> J[📕 saida/relatorio_codigos_aproximados.pdf]
```

---

## 🎯 Regras de Cruzamento

| Cenário | Critério de Detecção | Ação Executada | Arquivo de Saída |
| :--- | :--- | :--- | :--- |
| ✅ **Código Exato** | `Código` idêntico após remover espaços, `\t` e `.0` | Atualiza o `Preço` no padrão brasileiro (`0,00`) | `destino_atualizado.xlsx` |
| ⚠️ **Código Aproximado** | Diferença apenas em zeros à esquerda, pontuação ou similaridade $\ge 80\%$ | **Não altera** o destino; lista lado a lado para conferência | `relatorio_codigos_aproximados.pdf` |
| 🆕 **Produto Inexistente** | Nenhuma correspondência exata nem aproximada no destino | Insere nova linha no final com `ID` em branco e padrões preenchidos | `destino_atualizado.xlsx` |

> **💡 Por que o script trata espaços e vírgulas automaticamente?**
> - A planilha de **origem** traz preços numéricos com ponto (`3.85`).
> - A planilha de **destino** utiliza preços em texto com vírgula (`0,00`) e pode conter tabulações ocultas (`\t`) no campo `Código`.
> - O script sanitiza esses dados antes de comparar e devolve tudo no formato exato aceito na reimportação.

---

## 📁 Estrutura de Pastas

```text
atualizacao_entre_sistemas/
└── atualizar_precos_entre_sistemas/
    ├── 📂 .venv/                              # Ambiente virtual Python (criado na instalação)
    ├── 📄 origem.xlsx                         # Planilha exportada do Sistema A (entrada)
    ├── 📄 destino.xlsx                        # Planilha exportada do Sistema B (entrada)
    ├── 🐍 atualizar_precos.py                 # Script principal de cruzamento
    ├── 📋 requirements.txt                    # Bibliotecas necessárias
    ├── 📘 README.md                           # Esta documentação
    └── 📂 saida/                              # Criada automaticamente ao executar
        ├── 📊 destino_atualizado.xlsx         # Planilha final pronta para subir no Sistema B
        └── 📕 relatorio_codigos_aproximados.pdf  # Relatório visual para revisão manual
```

---

## ⚙️ Pré-requisitos

- **Python 3.10+** instalado ([python.org](https://www.python.org/downloads/)).
- As duas planilhas (`origem.xlsx` e `destino.xlsx`) salvas dentro da pasta `atualizar_precos_entre_sistemas/`.

---

## 🚀 Passo a Passo de Instalação e Execução

Abra o terminal dentro da pasta `atualizacao_entre_sistemas/atualizar_precos_entre_sistemas` e execute os comandos na ordem abaixo:

### 1️⃣ Criar o ambiente virtual
```bash
python -m venv .venv
```

### 2️⃣ Ativar o ambiente virtual

| Sistema Operacional / Terminal | Comando |
| :--- | :--- |
| **Windows (PowerShell)** | `.venv\Scripts\Activate.ps1` |
| **Windows (CMD)** | `.venv\Scripts\activate.bat` |
| **Linux / macOS** | `source .venv/bin/activate` |

> **⚠️ Dica para PowerShell:** caso apareça erro de permissão de execução de scripts na primeira vez, rode `Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned` e tente ativar novamente.

### 3️⃣ Instalar as dependências
```bash
pip install -r requirements.txt
```

### 4️⃣ Executar a automação
```bash
python atualizar_precos.py
```

---

## 🖥️ Exemplo de Saída no Terminal

Ao finalizar o processamento, o console exibirá o resumo completo da operação:

```text
Carregando planilhas...

Processamento concluído com sucesso!
- Itens lidos na origem:          1250
- Preços atualizados (exatos):    1140
- Códigos aproximados (PDF):        28
- Novos produtos adicionados:       82

Planilha gerada:  .../saida/destino_atualizado.xlsx
Relatório PDF:    .../saida/relatorio_codigos_aproximados.pdf
```

---

## 🧩 Como Expandir com Novas Colunas no Futuro

Caso novas colunas sejam enviadas em `origem.xlsx` (como **NCM**, **EAN**, **Preço de Custo** ou **Marca**), não é necessário reescrever a lógica do script:

1. Abra o arquivo `atualizar_precos.py`.
2. Localize o dicionário `MAPEAMENTO_COLUNAS_EXTRAS` no topo do arquivo.
3. Descomente ou adicione os pares `"Coluna na Origem": "Coluna no Destino"`:

```python
MAPEAMENTO_COLUNAS_EXTRAS: dict[str, str] = {
    "NCM": "NCM",
    "EAN": "GTIN/EAN",
    "Preço de Custo": "Preço de custo",
    "Marca": "Marca",
}
```

4. Para aplicar essas colunas extras **também nos produtos já existentes** (e não apenas nos novos), altere:

```python
ATUALIZAR_COLUNAS_EXTRAS_EM_EXISTENTES = True
```

---

## 🛠️ Ajustes Rápidos de Configuração

| Variável em `atualizar_precos.py` | Padrão | O que controla |
| :--- | :--- | :--- |
| `LIMIAR_SIMILARIDADE` | `0.80` | Percentual mínimo de semelhança (80%) para listar códigos no PDF |
| `VALORES_PADRAO_NOVO_PRODUTO` | `UN`, `Ativo`, `0,00`... | Valores preenchidos automaticamente nos produtos novos |
| `ARQUIVO_ORIGEM` / `ARQUIVO_DESTINO` | `origem.xlsx` / `destino.xlsx` | Nome dos arquivos de entrada |
