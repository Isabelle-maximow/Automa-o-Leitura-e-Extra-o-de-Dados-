import  os # biblioteca do sistema operacional
import openpyxl # biblioteca python X excel -  permite ler e escrever arquivos Excel (com extensão . xlsx)
from openpyxl import Workbook # o Workbook é a classe principal que representa um arquivo inteiro de planilha do Excel. - openpyxl
import pdfplumber # biblioeca para fazer a leitura dos pdfs
import re # regex - biblioteca usada principalmente para extrair determinada informação(valores) do arquivo 
from datetime import datetime # biblioteca para datas e horas


diretorio = 'pdf_invoices' # variavel especificando a pasta / diretorio
files = os.listdir(diretorio) # listar todos os arquivos que estiverem disponiveis no diretorio
files_quant = len(files) # contar a quantidade de arquivos

if files_quant == 0: # nenhum arquivo no diretorio 
    raise Exception("Nenhum arquivo encontrado") # raise lança uma exceção manualmente em seu código/interromper a execução do programa e sinalizar que algo deu errado,

wb = Workbook()
# worksheet - instancia do workbook:
ws = wb.active # active serve para acessar a planilha ativa
ws.title = "Invoice Imports" # titulo da planilha 

# print(ws.title)
# print(files_quant)

# criar 3 colunas para trazer os dados ja criados 
ws['A1'] = 'Invoice #' # coluna A linha 1 do excel 
ws['B1'] = 'Data'
ws['C1'] = 'Nome do File'
ws['D1'] = 'Status'

# headers do arquivo excel - fixos:
ultima_linha_vazia = 1 # n ha linha 0 no excel
while ws['A' + str(ultima_linha_vazia)].value is not None: # loop executando ate encontrar uma linha vazia 
    ultima_linha_vazia += 1

# loop resgatando as informações dos arquivos / leitura:
for file in files:
    with pdfplumber.open(diretorio + "/" + file) as pdf: # abrir o arquivo com a extensão dele (nome) e nomeiando ali no as como pdf
        # especificar/numerar paginas:
        primeira_pagina = pdf.pages[0] # primeira pagina
        # extrair o texto da pagina
        pdf_texto = primeira_pagina.extract_text()
    
    # REGEX:
    # padrões (são de acordo com o modelo dos arquivos):
    invoice_num_re_padrao = r'INVOICE #(\d+)' # parametros padrão para reconhcer o numero do invoice 
    invoice_data_re_padrao = r'DATE: (\d{2}/\d{2}/\d{4})'

    # encontrar com base nos padrões:
    encontra_num = re.search(invoice_num_re_padrao, pdf_texto)
    encontra_data = re.search(invoice_data_re_padrao, pdf_texto)

    # verificação e tabela no excel:
    if encontra_num:
        invoice_numero = encontra_num.group(1) # se encontrar, trazer o primeiro grupo
        ws ['A{}'.format(ultima_linha_vazia)] = invoice_numero # serve para preencher a célula correspondente
    else:
        ws ['A{}'.format(ultima_linha_vazia)] = "Não foi possivel encontrar o número" # erro no regex

    if encontra_data:
        invoice_data = encontra_data.group(1)
        ws ['B{}'.format(ultima_linha_vazia)] = invoice_data 
    else:
        ws ['B{}'.format(ultima_linha_vazia)] = "Não foi possivel encontrar a data"

    ws ['C{}'.format(ultima_linha_vazia)] = file 
    ws ['D{}'.format(ultima_linha_vazia)] = "Completo" 

    ultima_linha_vazia += 1 # incrementar a linha vazia para preencher a proxima linha

hoje = str(datetime.now()).replace(":", "-" ) # substituir o : por -
dot_index = hoje.index(".")
agora = hoje [:dot_index] # fatiar a string ate o ponto - para nao mostrar os mili

wb.save("Invoices - {}.xlsx".format(agora)) # criar o arquivo excel 