import openpyxl
from urllib.parse import quote
import webbrowser
from time import sleep
import pyautogui
import os 

# Define uma pausa de 1 segundo entre os comandos do teclado/mouse para evitar erros
pyautogui.PAUSE = 1

print("Abrindo WhatsApp Web...")
webbrowser.open('https://web.whatsapp.com/')
# Aumentei o tempo inicial para garantir que o seu celular sincronize com o PC
sleep(15) 

# Ler planilha e guardar informações
workbook = openpyxl.load_workbook('clientes.xlsx')
pagina_clientes = workbook['Sheet1']

for linha in pagina_clientes.iter_rows(min_row=2):
    nome = linha[0].value
    telefone = linha[1].value
    vencimento = linha[2].value
    
    # Prevenção de erro: pula a linha se ela estiver totalmente vazia
    if not nome or not telefone or not vencimento:
        continue
    
    # CORREÇÃO 1: Uso de aspas duplas ("") por fora e simples ('') no strftime
    mensagem = f"Olá {nome} seu ragabundo discarrado paga o dinheiro do meu miojo {vencimento.strftime('%d/%m/%Y')} é a data limite. Favor pagar no link https://www.link_do_pagamento_do_caloteiro.com ou pague pelo pix: (94)991393708. ragabundo!"

    try:
        # Cria o link e abre uma nova aba
        link_mensagem_whatsapp = f'https://web.whatsapp.com/send?phone={telefone}&text={quote(mensagem)}'
        webbrowser.open(link_mensagem_whatsapp)
        
        # Aguarda a página e o chat carregarem
        sleep(10) 
        
        # CORREÇÃO 2: Aperta ENTER em vez de procurar a foto da seta
        pyautogui.press('enter')
        sleep(2)
        
        # Fecha a aba atual (Ctrl + W) para não acumular dezenas de abas abertas
        pyautogui.hotkey('ctrl', 'w')
        sleep(2)
        
    except Exception as erro:
        print(f'Não foi possível enviar mensagem para {nome}. Motivo: {erro}')
        # Registra o erro no CSV
        with open('erros.csv', 'a', newline='', encoding='utf-8') as arquivo:
            arquivo.write(f'{nome},{telefone}{os.linesep}')

print("Automação finalizada!")