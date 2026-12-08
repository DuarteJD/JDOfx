import sys
import os
import re
import io
import traceback
import warnings
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from ofxparse import OfxParser
from openpyxl import Workbook
from openpyxl.styles import Font

#Desabitando warnings de XML document, pois a biblioteca OfxParser está gerando um warning que não é relevante para o processamento do arquivo OFX.
warnings.filterwarnings("ignore", message=".*XML document.*")

CENTAVOS = Decimal("0.01")
SEM_ID = "__SEMFITID__"


def pegar_dados(lnkObjeto, lnkAtributo, lnkPadrao=None):
    return getattr(lnkObjeto, lnkAtributo, lnkPadrao) if lnkObjeto is not None else lnkPadrao

def formatar_data(lnkData):
    if not lnkData:
        return None
    try:
        return lnkData.strftime("%d-%m-%Y")
    except Exception:
        return str(lnkData)

def formatar_data_txt(lnkData):
    if not lnkData:
        return ""
    try:
        return lnkData.strftime("%Y/%m/%d")
    except Exception:
        return ""

def pegar_valor(lnkValor):
    return Decimal(str(lnkValor or 0)).quantize(CENTAVOS, rounding=ROUND_HALF_UP)

def formatar_valor_txt(lnkValor):
    return format(lnkValor, "f").replace(".", ",")

def limpar_texto(lnkTexto):
    if lnkTexto is None:
        return ""
    return re.sub(r"\s+", " ", str(lnkTexto)).strip()

def tipo_pelo_sinal(lnkValor):
    return "DÉBITO" if lnkValor < 0 else "CRÉDITO"

def pegar_totais(lnkObjeto):
    transacoes = pegar_dados(lnkObjeto, "transactions", []) or []
    totalCredito = Decimal("0")
    totalDebito = Decimal("0")

    for umaTransacao in transacoes:
        total = pegar_valor(pegar_dados(umaTransacao, "amount", 0))
        if total >= 0:
            totalCredito += total
        else:
            totalDebito += total
    
    return {
        "total_credito" : totalCredito,
        "total_debito" : totalDebito,
        "quantidade_transacoes" : len(transacoes),
    }

def pegar_dados_conta(lnkConta):
    instituicao = pegar_dados(lnkConta, "institution")
    declaracao = pegar_dados(lnkConta, "statement")

    # Bank_id quase nunca vem no OfxParser.
    banco = pegar_dados(lnkConta, "bank_id") or pegar_dados(lnkConta, "routing_number") or pegar_dados(instituicao, "fid") or pegar_dados(instituicao, "org")    
    agencia = pegar_dados(lnkConta, "branch_id") 
    numeroConta = pegar_dados(lnkConta, "account_id")
    tipoConta = pegar_dados(lnkConta, "account_type")

    match tipoConta:
        case "CHECKING":
            tipoConta = "Conta corrente"
        case "SAVINGS":
            tipoConta = "Poupança"
        case "CREDITCARD":
            tipoConta = "Cartão de crédito"
        
    dados = {
        "banco" : banco,
        "tipo" : tipoConta,
        "agencia" : agencia,        
        "conta" : numeroConta,
        "saldo" : pegar_dados(declaracao, "balance"),
        "saldo_disponivel" : pegar_dados(declaracao, "available_balance"),
        "data_inicial" : pegar_dados(declaracao, "start_date"),
        "data_final" : pegar_dados(declaracao, "end_date"),
        "data_saldo" : pegar_dados(declaracao, "balance_date"),
        "nome_banco" : pegar_dados(instituicao, "name"),
        "organizacao" : pegar_dados(instituicao, "org"),
    }

    dados.update(pegar_totais(declaracao))

    return dados


def normalizar_cabecalho(lnkTexto):
    """
    Corrige casos de erro de encoding, como por exemplo:
    Banco C6: UTF - 8
    """
    def _compactar(t):
        # Remove todos os espaços na parte capturada (UTF - 8 -> UTF-8)
        valor = re.sub(r"\s+", "", t.group(2))
        return t.group(1) + valor

    # Flags re.IGNORECASE para pegar variações
    lnkTexto = re.sub(r"(ENCODING:\s*)([^\r\n]+)", _compactar, lnkTexto, flags=re.IGNORECASE)
    lnkTexto = re.sub(r"(CHARSET:\s*)([^\r\n]+)", _compactar, lnkTexto, flags=re.IGNORECASE)
    return lnkTexto.lstrip("\ufeff")  # remove BOM se houver

def ler_arquivo(lnkArquivo):
    
    #Leitura do arquivo OFX
    conteudo = open(lnkArquivo, "rb").read()

    #Pegando só começo do arquivo
    cabecalho = conteudo[:4096].decode("ascii", errors="ignore")
    encodeDeclarado = re.search(r"ENCODING:\s*([^\r\n]+)", cabecalho, flags=re.I)
    charsetDeclarado = re.search(r"CHARSET:\s*([^\r\n]+)", cabecalho, flags=re.I)

    # Ajusta encoding conforme dados e cabeçalho
    encodeDeclarado = re.sub(r"\s+", "", encodeDeclarado.group(1)) if encodeDeclarado else None
    charsetDeclarado = re.sub(r"\s+", "", charsetDeclarado.group(1)) if charsetDeclarado else None

    isTemCaracterMaior = any(b >= 0x80 for b in conteudo)
    encode = "utf-8"
    
    if encodeDeclarado in ("USASCII", "ASCII"):
        encode = "cp1252" if isTemCaracterMaior else "ascii"
    elif encodeDeclarado in ("ISO-8859-1", "LATIN1", "LATIN-1"):
        encode = "latin-1"
    elif encodeDeclarado in ("UTF-8", "UTF8"):
        encode = "utf-8"
    elif charsetDeclarado == "1252":
        encode = "cp1252"

    #Decodificando o conteúdo
    for i in (encode, "utf-8-sig", "cp1252", "latin-1"):
        try:
            textoDecodificado = conteudo.decode(i)
            break
        except UnicodeDecodeError:
            continue
    else:
        textoDecodificado = conteudo.decode("utf-8", errors="ignore")
    
    #Alguns bancos estão retornando o encoding fora do padrão, como o banco C6 por exemplo, que retornou o enconding = UTF - 8    
    conteudoCorrigido = normalizar_cabecalho(textoDecodificado)

    #FITID vazio ou nulo, substituindo por um valor padrão para evitar erro na biblioteca OfxParser
    conteudoCorrigido = re.sub(r"<FITID>\s*(</FITID>)?(?=\s*<)", "<FITID>" + SEM_ID, conteudoCorrigido, flags=re.IGNORECASE)

    # Substitui caracteres especiais por referência XML
    conteudoCorrigido = conteudoCorrigido.encode("ascii", "xmlcharrefreplace").decode("ascii")  
    
    # Usa StringIO para forçar "arquivo de texto", pois a biblioteca OfxParser recebe um arquivo por parâmetro.
    #Como temos o conteúdo já todo tratado no formato string, simulamos a criação de um arquivo em memória de nossa string para enviá-lo a biblioteca
    return OfxParser.parse(io.StringIO(conteudoCorrigido))

def montar_registros(ofx):
    #Vamos devolver saldos e transações já normalizados
    saldos = []
    transacoes = []

    for conta in ofx.accounts:
        dados = pegar_dados_conta(conta)
        banco = limpar_texto(dados["banco"])
        agencia = limpar_texto(dados["agencia"])
        numeroConta = limpar_texto(dados["conta"])

        if dados["saldo"] is not None:
            saldos.append({
                "banco" : banco,
                "agencia" : agencia,
                "conta" : numeroConta,
                "data": dados["data_saldo"] or dados["data_final"],
                "saldo" : pegar_valor(dados["saldo"]),                
            })

        vistos = {}
        semId = 0
        for transacao in conta.statement.transactions:
            valor = pegar_valor(transacao.amount)
            fitid = limpar_texto(transacao.id) or SEM_ID
            if not fitid or fitid == SEM_ID:
                semId += 1
                fitid = "SEMID-%s-%s-%d" % (formatar_data_txt(transacao.date), formatar_valor_txt(valor), semId)

            vistos[fitid] = vistos.get(fitid, 0) + 1
            if vistos[fitid] > 1:
                fitid = "%s-%d" % (fitid, vistos[fitid])

            transacoes.append({
                "id" : fitid,
                "banco" : banco,
                "agencia" : agencia,
                "conta" : numeroConta,
                "data" : transacao.date,
                "tipo" : tipo_pelo_sinal(valor),
                "valor" : valor,
                "descricao" : limpar_texto(transacao.memo),
                "beneficiario" : limpar_texto(transacao.payee),
                "cheque" : limpar_texto(transacao.checknum),
            })
    
    return saldos, transacoes

def salvar_txt(lnkArquivo, saldos, transacoes):
    linhas = []
    for s in saldos:
        linhas.append("\t".join(["S", s["banco"], s["conta"], formatar_data_txt(s["data"]), formatar_valor_txt(s["saldo"]), s["agencia"]]))

    for t in transacoes:
        linhas.append("\t".join(["T", t["id"], t["banco"], t["conta"], formatar_data_txt(t["data"]), t["tipo"], formatar_valor_txt(t["valor"]), t["descricao"], t["beneficiario"], t["cheque"], t["agencia"]]))

    with open(lnkArquivo, "w", encoding="cp1252", errors="replace", newline="\r\n") as f:
        for linha in linhas:
            f.write(linha + "\n")

def salvar_excel(lnkArquivo, saldos, transacoes):

    formatoValor = 'R$ #,##0.00_);[Red]-R$ #,##0.00'

    #Criando uma planilha no formato Microsoft Excel
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Transacoes"
    cabecalho = ["ID","Banco","Conta", "Data", "Tipo", "Valor", "Descrição", "Beneficiario", "Cheque", "Agencia"]
    sheet.append(cabecalho)

    #Estilizando o cabeçalho
    for coluna in range(1, len(cabecalho) + 1 ):
        sheet.cell(row=1, column=coluna).font = Font(bold=True) 

    tamanhoMemo = tamanhoBeneficiario = tamanhoID = 0
    
    #Lendo as informações de transação
    for t in transacoes:
        sheet.append([t["id"], t["banco"], t["conta"], formatar_data_txt(t["data"]), t["tipo"], t["valor"], t["descricao"], t["beneficiario"], t["cheque"], t["agencia"]])
        sheet.cell(row=sheet.max_row, column=6).number_format = formatoValor
        tamanhoBeneficiario = max(tamanhoBeneficiario, len(t["beneficiario"]))
        tamanhoMemo = max(tamanhoMemo, len(t["descricao"]))
        tamanhoID = max(tamanhoID, len(t["id"]))
    
    #Ajustando o tamanho das colunas
    #A biblioteca openpyxl não possui um AutoFit, por isso precisamos deixar a coluna com uma largura pré-fixada
    tamanhoBeneficiario+= 2
    tamanhoMemo+= 2
    tamanhoID += 2

    tamanhoColunas = [tamanhoID,7,12,12,10,12,tamanhoMemo,tamanhoBeneficiario,20,12]
    for i, tamanhoDesejado in enumerate(tamanhoColunas, start=1):
        sheet.column_dimensions[chr(64 + i)].width = tamanhoDesejado

    #Vamos adicionar uma nova aba na planilha para colocar os saldos, caso haja mais de uma conta no arquivo OFX
    abaSaldo = wb.create_sheet(title="Saldos")
    abaSaldo.append(["Banco", "Agencia", "Conta", "Data", "Saldo"])

    for coluna in range(1, 6):
        abaSaldo.cell(row=1, column=coluna).font = Font(bold=True)

    for s in saldos:
        abaSaldo.append([s["banco"], s["agencia"], s["conta"], formatar_data_txt(s["data"]), s["saldo"]])
        abaSaldo.cell(row=abaSaldo.max_row, column=5).number_format = formatoValor

    ##Salvando o arquivo processado
    wb.save(lnkArquivo)

def processar_arquivo(lnkArquivoOfx, lnkArquivoSaida, lnkFormato):
    saldos, transacoes = montar_registros(ler_arquivo(lnkArquivoOfx))

    #grava o arquivo com outro nome e renomeia depois, para quem estiver esperando a saída não pegar o arquivo incompleto
    temporario = lnkArquivoSaida + ".tmp"
    if lnkFormato == "txt":
        salvar_txt(temporario, saldos, transacoes)
    else:
        salvar_excel(temporario, saldos, transacoes)

    # Renomeando o arquivo temporário para o nome final
    os.rename(temporario, lnkArquivoSaida)

def gravar_erro(lnkArquivo, lnkMensagem):
    try:
        with open(lnkArquivo + ".erro", "w", encoding="cp1252", errors="replace") as f:
            f.write(lnkMensagem)
    except Exception:
        pass

def main():
    if len(sys.argv) not in (3, 4):
        print("Este programa precisa de 02 ou 03 parâmetros para execução! \n" 
              "Parâmetro 01: arquivo ofx \n" 
              "Parâmetro 02: caminho completo para retorno do processamento. \n" 
              "Parâmetro 03 (opcional): formato de saída (txt ou xlsx). Padrão: xlsx")
        return 1
    
    #Captando as informações de entrada
    arquivo_ofx = sys.argv[1]
    arquivo_saida = sys.argv[2]    
    formato_saida = sys.argv[3].lower() if len(sys.argv) == 4 else "xlsx"

    if formato_saida not in ("txt", "xlsx"):
        mensagem = "Formato de saída inválido: Informe 'txt' ou 'xlsx'. Formato informado: ", formato_saida
        print(mensagem)
        gravar_erro(arquivo_saida, mensagem)
        return 1

    if not arquivo_ofx.lower().endswith(".ofx"):
        mensagem = "Extensão inválida, aguardando um arquivo com extensão OFX. Arquivo informado: ", arquivo_ofx
        print(mensagem)
        gravar_erro(arquivo_saida, mensagem)
        return 1

    try:
        processar_arquivo(arquivo_ofx, arquivo_saida, formato_saida)
    except Exception as erro:
        mensagem = "Erro ao processar o arquivo OFX %s: %s" % (arquivo_ofx, str(erro))
        print(mensagem)
        
        #o comando abaixo é para gravar o erro em um arquivo de log, caso seja necessário analisar o erro posteriormente
        traceback.print_exc()
        gravar_erro(arquivo_saida, mensagem)
        return 2  
    return 0

if __name__ == "__main__":
    sys.exit(main())

    