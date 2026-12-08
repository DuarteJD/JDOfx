# 📊 JDOfx

> Converte extratos bancários no formato **OFX** em planilhas **Microsoft Excel (.xlsx)** ou arquivos **texto**.

O programa recebe o caminho de um arquivo `.ofx`, lê as transações e grava o resultado no arquivo de saída que você indicar.

---

## 📑 Sumário

- [Requisitos](#-requisitos)
- [Instalação](#-instalação)
- [Como usar](#-como-usar)
- [Gerando um executável](#-gerando-um-executável)
- [Autor](#-autor)

---

## 🧰 Requisitos

- Python 3.x
- Bibliotecas:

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
python main.py <arquivo_ofx> <arquivo_saida>
```

### Parâmetros

| # | Parâmetro | Descrição |
|---|---|---|
| 1 | `arquivo_ofx` | Caminho do arquivo `.ofx` de entrada |
| 2 | `arquivo_saida` | Caminho completo do arquivo que será criado com o resultado (`.xlsx` ou `.txt`) |

### Exemplo

```bash
python main.py c:\extrato.ofx c:\extrato.xlsx
```

---

## 📦 Gerando um executável

Para gerar um `.exe` que roda sem precisar do Python instalado:

```bash
pyinstaller main.py -F -n JDOfx
```

| Opção | Descrição |
|---|---|
| `-F` | Gera **um único arquivo** executável, com todas as dependências incluídas |
| `-n` | Nome do executável. Se não for informado, usa o nome do script principal (neste caso, `main.exe`) |

O executável fica na pasta `dist/`. Depois é só usar:

```bash
JDOfx.exe c:\extrato.ofx c:\extrato.xlsx
```

---

## 👤 Autor

- [@DuarteJD](https://github.com/DuarteJD)