import openpyxl
import webbrowser
import time 
from urllib.parse import quote

# Carrega a planilha do Excel
# Certifique-se de que o nome do arquivo está correto
workbook = openpyxl.load_workbook('tabela.xlsx') 
sheet = workbook.active

for linha in sheet.iter_rows(min_row=1):
    nome = linha[0].value
    numero = linha[1].value

    if nome is None or numero is None:
        continue

    mensagem = f'Olá {nome}, tudo bem?'
    link_whatsapp = f'https://web.whatsapp.com/send?phone={numero}&text={quote(mensagem)}'

    # Abre o link no navegador
    webbrowser.open(link_whatsapp)

    
    print(f"Aguardando o envio para {nome}...")
    time.sleep(10)
    


print("Fim da lista. Todas as mensagens foram preparadas.")