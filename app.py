# -*- coding: utf-8 -*-
from datetime import datetime
from script import enviar_email_automatico

if __name__ == '__main__':
    # Configurações do e-mail
    caminho_planilha = 'relatorio.xlsx'
    email_destinatario = 'frontoffice@plequipamentos.com.br; csantos@plequipamentos.com.br; tfonseca@plequipamentos.com.br; mlima@plequipamentos.com.br;  mcosta@plequipamentos.com.br; fcarvalho@plequipamentos.com.br; amoraes@plequipamentos.com.br; rcorreia@plequipamentos.com.br; jgoncalves@plequipamentos.com.br; jsouza@plequipamentos.com.br; vmota@plequipamentos.com.br'  # <-- Altere aqui para o e-mail de destino
    
    # email_destinatario = 'mlima@plequipamentos.com.br'

    data_hoje = datetime.now().strftime('%d/%m')
    assunto_email = f'Relatório No Show {data_hoje}'

    print("==================================================")
    print(" AUTOMACÃO DE RELATÓRIO E ENVIO DE E-MAIL (OUTLOOK)")
    print("==================================================")
    
    # Executa a automação de envio
    enviar_email_automatico(
        caminho_excel=caminho_planilha,
        destinatario=email_destinatario,
        assunto=assunto_email
    )
