# 📊 JDOfx

> Converte extratos bancários no formato **OFX** em planilhas **Microsoft Excel (.xlsx)** ou arquivos **texto (.txt)**.

O programa lê um arquivo `.ofx`, extrai os **saldos** e as **transações** de todas as contas do arquivo e grava o resultado no formato escolhido.

---

## 📑 Sumário

- [Requisitos](#-requisitos)
- [Instalação](#-instalação)
- [Como usar](#-como-usar)
- [Formatos de saída](#-formatos-de-saída)
- [Tratamento de erros](#-tratamento-de-erros)
- [Recursos de compatibilidade](#-recursos-de-compatibilidade)
- [Gerando um executável](#-gerando-um-executável)
- [Autor](#-autor)

---

## 🧰 Requisitos

- **Python 3.10+** (o código usa `match/case`)

| Biblioteca | Para que serve | Documentação |
|---|---|---|
| `ofxparse` | Leitura e interpretação de arquivos OFX | [pypi.org/project/ofxparse](https://pypi.org/project/ofxparse/) |
| `openpyxl` | Criação de planilhas Excel | [openpyxl.readthedocs.io](https://openpyxl.readthedocs.io/en/stable/) |
| `pyinstaller` | Geração do executável (opcional) | [pyinstaller.org](https://pyinstaller.org/en/stable/) |

---

## ⚙️ Instalação

```bash
pip install ofxparse openpyxl pyinstaller
```

---

## 🚀 Como usar

```bash
python main.py <arquivo_ofx> <arquivo_saida> [formato]
```

### Parâmetros

| # | Parâmetro | Obrigatório | Descrição |
|---|---|:---:|---|
| 1 | `arquivo_ofx` | ✅ | Caminho do arquivo de entrada. Precisa ter extensão `.ofx` |
| 2 | `arquivo_saida` | ✅ | Caminho completo do arquivo que será gerado |
| 3 | `formato` | ❌ | `xlsx` ou `txt` (maiúsculas ou minúsculas). **Padrão: `xlsx`** |

> ⚠️ O formato é definido **apenas pelo 3º parâmetro**, não pela extensão do arquivo de saída.
> Para gerar um TXT, informe `txt` explicitamente.

### Exemplos

```bash
# Gera planilha Excel (formato padrão)
python main.py c:\extrato.ofx c:\extrato.xlsx

# Gera arquivo texto
python main.py c:\extrato.ofx c:\extrato.txt txt
```

---

## 📄 Formatos de saída

### Excel (`xlsx`)

A planilha tem duas abas:

**Aba `Transacoes`**

| ID | Banco | Conta | Data | Tipo | Valor | Descrição | Beneficiario | Cheque | Agencia |
|---|---|---|---|---|---|---|---|---|---|

**Aba `Saldos`**

| Banco | Agencia | Conta | Data | Saldo |
|---|---|---|---|---|

- Valores em formato monetário (`R$`), com negativos em vermelho.
- Datas no formato `AAAA/MM/DD`.
- **Tipo** é calculado pelo sinal do valor: `CRÉDITO` (≥ 0) ou `DÉBITO` (< 0).

### Texto (`txt`)

- Campos separados por **TAB**
- Codificação **Windows-1252 (cp1252)**, quebra de linha **CRLF**
- Datas em `AAAA/MM/DD`, valores com **vírgula** decimal (ex.: `-150,00`)
- Cada linha começa com um identificador de registro:

**Registro `S` – Saldo** (uma linha por conta)

| Pos. | Campo |
|:---:|---|
| 1 | `S` |
| 2 | Banco |
| 3 | Conta |
| 4 | Data do saldo |
| 5 | Saldo |
| 6 | Agência |

**Registro `T` – Transação**

| Pos. | Campo |
|:---:|---|
| 1 | `T` |
| 2 | ID (FITID) |
| 3 | Banco |
| 4 | Conta |
| 5 | Data |
| 6 | Tipo (`CRÉDITO` / `DÉBITO`) |
| 7 | Valor |
| 8 | Descrição |
| 9 | Beneficiário |
| 10 | Número do cheque |
| 11 | Agência |

Exemplo:

```text
S	341	12345-6	2026/11/30	1520,35	0001
T	20261105001	341	12345-6	2026/11/05	DÉBITO	-150,00	PIX ENVIADO	FULANO		0001
```

---

## 🚨 Tratamento de erros

Pensado para integração com outros sistemas:

| Código de saída | Significado |
|:---:|---|
| `0` | Processado com sucesso |
| `1` | Parâmetros inválidos (quantidade, formato ou extensão do arquivo) |
| `2` | Erro durante o processamento do OFX |

- Quando ocorre erro, é criado o arquivo **`<arquivo_saida>.erro`** com a mensagem.
  Ex.: `c:\extrato.xlsx.erro`
- O resultado é gravado primeiro como **`<arquivo_saida>.tmp`** e só é renomeado para o nome final quando está completo.
  Quem monitora a pasta **nunca lê um arquivo incompleto**.

---

## 🛠️ Recursos de compatibilidade

Arquivos OFX de bancos diferentes costumam ter variações. O programa trata automaticamente:

- **Codificação:** detecta `ENCODING`/`CHARSET` no cabeçalho (ASCII, UTF-8, ISO-8859-1, Windows-1252), com fallback caso a declaração esteja errada.
- **Cabeçalhos fora do padrão:** corrige casos como `ENCODING: UTF - 8` (Banco C6) e remove BOM.
- **FITID vazio:** gera um ID no formato `SEMID-<data>-<valor>-<sequência>`.
- **FITID duplicado:** acrescenta um sufixo (`-2`, `-3`, ...) para manter cada ID único.
- **Várias contas no mesmo arquivo:** todas as contas são processadas.
- **Tipo de conta** traduzido: Conta corrente, Poupança e Cartão de crédito.

---

## 📦 Gerando um executável

```bash
pyinstaller main.py -F -n JDOfx
```

| Opção | Descrição |
|---|---|
| `-F` | Gera **um único arquivo** executável, com todas as dependências incluídas |
| `-n` | Nome do executável. Se não for informado, usa o nome do script principal (`main.exe`) |

O executável fica na pasta `dist/`:

```bash
JDOfx.exe c:\extrato.ofx c:\extrato.xlsx
JDOfx.exe c:\extrato.ofx c:\extrato.txt txt
```

---

## 👤 Autor

- [@DuarteJD](https://github.com/DuarteJD)