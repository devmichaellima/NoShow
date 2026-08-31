# ==========================================
# ETAPA 1: IMPORTAÇÃO DE BIBLIOTECAS
# ==========================================
import os
import win32com.client as win32
import pandas as pd
import plotly.express as px
from IPython.display import HTML, display


def gerar_assinatura_html(
    nome="Michael Moraes de Lima",
    cargo="Data Analytics in After Sales",
    unidade="Technogym Brazil",
    telefone="+55 (11) 95987-8735",
    site="www.technogym.com/br/",
    site_url="https://www.technogym.com/br/",
    email="mlima@plequipamentos.com.br",
    caminho_logo="logo_technogym_badge.png"
) -> str:
    """
    Gera o bloco HTML da assinatura Technogym formatada.
    """
    return f"""
    <div style="margin-top: 30px; font-family: Arial, Helvetica, sans-serif;">
        <p style="margin: 0 0 12px 0; color: #1a1a1a; font-size: 13px;">Att,</p>
        <table cellpadding="0" cellspacing="0" border="0" style="border-collapse: collapse !important; border: none !important; margin: 0 !important; padding: 0 !important; font-family: Arial, Helvetica, sans-serif; background: transparent !important; width: auto !important;">
            <tr style="border: none !important; background: transparent !important;">
                <td valign="middle" style="border: none !important; vertical-align: middle; padding: 0 15px 0 0 !important; background: transparent !important; width: 125px;">
                    <img src="{caminho_logo}" alt="Technogym" width="125" style="width: 125px; max-width: 125px; height: auto; display: block; border: 0;" />
                </td>
                <td valign="middle" style="border: none !important; border-left: 1.5px solid #888888 !important; padding: 2px 0 2px 15px !important; vertical-align: middle; line-height: 1.35; font-family: Arial, Helvetica, sans-serif; background: transparent !important; white-space: nowrap;">
                    <div style="font-weight: bold; font-size: 13px; color: #1a1a1a; margin-bottom: 2px; white-space: nowrap;">{nome}</div>
                    <div style="font-size: 11px; color: #444444; margin-bottom: 1px; white-space: nowrap;">{cargo}</div>
                    <div style="font-size: 11px; color: #444444; margin-bottom: 1px; white-space: nowrap;">{unidade}</div>
                    <div style="font-size: 11px; color: #444444; margin-bottom: 1px; white-space: nowrap;">Phone: {telefone}</div>
                    <div style="font-size: 11px; margin-bottom: 1px; white-space: nowrap;"><a href="{site_url}" style="color: #0284c7; text-decoration: underline;">{site}</a></div>
                    <div style="font-size: 11px; color: #444444; white-space: nowrap;">E-mail: <a href="mailto:{email}" style="color: #0284c7; text-decoration: underline;">{email}</a></div>
                </td>
            </tr>
        </table>
    </div>
    """


def gerar_relatorio(caminho_excel):
    """
    Função modular que carrega os dados de uma planilha,
    aplica filtros, calcula métricas e gera o e-mail em HTML e um gráfico do Plotly.
    
    Parâmetros:
        caminho_excel (str): Caminho do arquivo da planilha (ex: 'teste.xlsx')
        
    Retorna:
        tuple: (corpo_html, fig) contendo a string do corpo do e-mail e o objeto do gráfico.
    """
    # ==========================================
    # ETAPA 2: UPLOAD E CARREGAMENTO DOS DADOS
    # ==========================================
    # Carrega os dados da planilha Excel utilizando o pandas e o motor openpyxl
    df = pd.read_excel(caminho_excel)

    # ==========================================
    # ETAPA 3: FILTRAGEM E TRATAMENTO DOS DADOS
    # ==========================================
    # Tipos de OS a serem desconsiderados na análise (atualizado)
    tipos_excluidos = [
        'Revisão item fora da caixa',
        'Logistica - Instalação',
        'Logistica - Vistoria Instalação',
        'Faturamento Pendente',
        'Desmontagem',
        'Logística - Movimentação - PAY',
        'Logística - Movimentação - Cortesia',
        'Logistica - Vistoria Pré Venda',
        'Pós-Venda - Instalação',
        'VISTORIA | INSTALAÇÃO / LOGISTICA',
        'Vistoria Instalação',
        'Reforma - Montagem',
        'Reforma - Romaneio',
        'Canibalização / Reaproveitamento Técnico',
        'INSPEÇÃO DE AVARIA – Container'
    ]
    # Aplica o filtro de exclusão
    df_filtered = df[~df['Tipo de OS'].isin(tipos_excluidos)].copy()

    # ==========================================
    # ETAPA 4: CÁLCULO DAS MÉTRICAS DO RELATÓRIO
    # ==========================================
    # Agrupamento e contagem total de registros por Status
    relatorio = df_filtered.groupby('Status')['Status'].count()

    # Métricas consolidadas
    total_os = relatorio.sum()
    concluidas = relatorio.get('Concluída', 0)
    em_andamento = relatorio.get('Em andamento', 0)
    canceladas = relatorio.get('Cancelada', 0)
    impedidas = relatorio.get('Impedida', 0)
    agendadas = relatorio.get('Agendada', 0)

    # Formatação e extração das datas presentes no relatório (com formato explícito)
    datas_unicas = pd.to_datetime(df_filtered['Data agendada'], format='%d/%m/%Y').dt.strftime('%d/%m/%Y').unique()
    data_str = ", ".join(datas_unicas) if len(datas_unicas) > 0 else "N/A"

    # ==========================================
    # ETAPA 5: CRIAÇÃO DO GRÁFICO (PLOTLY)
    # ==========================================
    # Criamos um gráfico de rosca (donut chart) com estilo minimalista.
    # Usamos uma paleta de cores sequencial do amarelo forte ao preto.
    paleta_cores = ['#2ECC71', '#E74C3C', '#F1C40F', '#F26419', '#581845']
    
    fig = px.pie(
        names=relatorio.index,
        values=relatorio.values,
        hole=0.6,
        color_discrete_sequence=paleta_cores
    )

    # Posiciona os detalhes de quantidade externos ligados por linhas (ticks)
    fig.update_traces(
        textposition='outside',
        textinfo='label+value',
        textfont=dict(size=12, family="Arial")
    )

    # Configura o fundo cinza (#f2f4f4) para combinar com a caixa e remove a legenda redundante
    fig.update_layout(
        showlegend=False,
        paper_bgcolor='#f2f4f4',
        plot_bgcolor='#f2f4f4',
        margin=dict(t=20, b=20, l=20, r=20),
        height=320,
        width=700
    )

    # ==========================================
    # ETAPA 6: MONTAGEM DO HTML (RESUMO + TABELAS)
    # ==========================================
    # 6.1 Estilo CSS para garantir visibilidade no Modo Escuro e Modo Claro
    estilo_css = """
<style>
    .relatorio-box {
        font-family: Arial, sans-serif;
        line-height: 1.6;
        color: #1a1a1a !important;
        background-color: #ffffff !important;
        padding: 25px;
        border-radius: 8px;
        border: 1px solid #e0e0e0;
        box-shadow: 0 2px 5px rgba(0,0,0,0.05);
    }
    .relatorio-box h3 {
        color: #1a5276 !important;
        margin-top: 25px;
        margin-bottom: 10px;
        border-bottom: 2px solid #1a5276;
        padding-bottom: 5px;
    }
    .relatorio-box table {
        width: 100%;
        border-collapse: collapse;
        color: #1a1a1a !important;
        background-color: #ffffff !important;
        margin-bottom: 15px;
    }
    .relatorio-box th {
        background-color: #f2f4f4 !important;
        color: #1a1a1a !important;
        font-weight: bold;
        padding: 8px;
        border: 1px solid #ddd;
        text-align: left;
    }
    .relatorio-box td {
        padding: 8px;
        border: 1px solid #ddd;
        color: #1a1a1a !important;
    }
</style>
"""

    # 6.2 Estrutura inicial do e-mail com resumo quantitativo
    corpo_html = estilo_css + f"""
<div class="relatorio-box">
    <p>Bom dia!</p>
    <br>
    <p>Segue o relatório No Show referente a(s) data(s): <b>{data_str}</b></p>
    <p>Foram registradas <b>{total_os}</b> OS, sendo:</p>
    <ul>
        <li><b>{concluidas}</b> Concluídas</li>
        <li><b>{agendadas}</b> Agendadas</li>
        <li><b>{em_andamento}</b> Em Andamento</li>
        <li><b>{canceladas}</b> Canceladas</li>
        <li><b>{impedidas}</b> Impedidas</li>
    </ul>
    
    <div style="text-align: center; margin: 25px 0; background-color: #f2f4f4; padding: 20px; border-radius: 8px; border: 1px solid #e0e0e0;">
        <h4 style="margin: 0 0 15px 0; color: #1a5276; font-family: Arial, sans-serif; font-size: 15px; font-weight: bold; text-transform: uppercase; letter-spacing: 1px;">Distribuição de Status das OS</h4>
        <img src="grafico.png" alt="Distribuição de Status das OS" style="width: 100%; max-width: 700px; height: auto; border: none; display: block; margin: 0 auto;">
    </div>
    
    <hr style="border: 0; border-top: 1px solid #ccc; margin: 20px 0;">
"""

    # 6.3 Configuração e anexação das tabelas detalhadas por status
    status_desejados = ['Cancelada', 'Em andamento', 'Impedida', 'Agendada']
    colunas_detalhe = [
        'Identificador da OS',
        'Nome do cliente',
        'Status',
        'Tipo de OS',
        'Criador',
        'Colaborador'
    ]

    # Adiciona dinamicamente as tabelas para cada status selecionado
    for status in status_desejados:
        df_filtrado_status = df_filtered[df_filtered['Status'] == status]

        if not df_filtrado_status.empty:
            # Garante a seleção apenas das colunas existentes no dataset
            colunas_existentes = [col for col in colunas_detalhe if col in df_filtrado_status.columns]
            tabela_status = df_filtrado_status[colunas_existentes]

            # Define o título correto em português para a seção de cada status, evitando plural inadequado
            if status == 'Em andamento':
                titulo_status = "Ordens em andamento"
            else:
                titulo_status = f"Ordens {status.lower()}s"

            corpo_html += f"""
        <div>
            <h3>{titulo_status}</h3>
            {tabela_status.to_html(index=False, classes='table table-striped')}
        </div>
        """

    # Anexação da assinatura de e-mail padronizada da Technogym
    assinatura_html = gerar_assinatura_html()
    corpo_html += assinatura_html

    # Fechamento do contêiner principal
    corpo_html += "</div>"
    
    return corpo_html, fig


def enviar_email_automatico(caminho_excel, destinatario, assunto):
    """
    Gera o relatório de não comparecimento (No Show) a partir da planilha Excel
    e envia um e-mail formatado de forma automática usando a conexão local com o Outlook.
    
    Parâmetros:
        caminho_excel (str): Caminho local do arquivo Excel (ex: 'teste.xlsx')
        destinatario (str): Endereço de e-mail do destinatário
        assunto (str): Assunto do e-mail
    """
    print(f"[1/3] Iniciando processamento do arquivo '{caminho_excel}'...")
    try:
        # Gera o corpo do e-mail (HTML) e a figura a partir da planilha modularizada
        corpo_html, fig = gerar_relatorio(caminho_excel)
        print("[OK] Relatório gerado com sucesso.")
    except Exception as e:
        print(f"[Erro] Falha ao processar a planilha: {e}")
        return

    print("[2/3] Conectando ao Microsoft Outlook local...")
    try:
        # Cria a conexão COM com a aplicação Outlook instalada na máquina Windows
        outlook = win32.Dispatch('outlook.application')
        
        # Cria um novo item de e-mail (0 representa 'olMailItem')
        mail = outlook.CreateItem(0)
        
        # Define as propriedades iniciais do e-mail
        mail.To = destinatario
        mail.Subject = assunto
        
        # Salva o gráfico como imagem estática no diretório local
        caminho_imagem = os.path.abspath("grafico.png")
        fig.write_image(caminho_imagem)
        
        # Anexa a imagem do gráfico ao e-mail
        anexo_grafico = mail.Attachments.Add(caminho_imagem)
        
        # Define o Content-ID (CID) do anexo para que ele possa ser referenciado no HTML inline
        # O identificador MAPI 0x3712001F corresponde ao campo PR_ATTACH_CONTENT_ID_W (Unicode String)
        anexo_grafico.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F", "grafico_cid")
        
        # Anexa o logotipo inline com Content-ID (CID) se o arquivo existir
        caminho_logo = "logo_technogym_badge.png"
        caminho_logo_abs = os.path.abspath(caminho_logo)
        if os.path.exists(caminho_logo_abs):
            anexo_logo = mail.Attachments.Add(caminho_logo_abs)
            anexo_logo.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F", "logo_technogym_cid")
            corpo_html = corpo_html.replace(f'src="{caminho_logo}"', 'src="cid:logo_technogym_cid"')
        
        # Substitui a referência da imagem local 'grafico.png' no HTML pelo CID 'cid:grafico_cid'
        corpo_html_outlook = corpo_html.replace('src="grafico.png"', 'src="cid:grafico_cid"')
        mail.HTMLBody = corpo_html_outlook
        
        print("[3/3] Enviando e-mail...")
        
        # Envia o e-mail de forma automática
        mail.Send()
        
        print(f"\n[Sucesso] E-mail enviado automaticamente via Outlook para: {destinatario}")
        
    except Exception as e:
        print(f"\n[Erro] Falha na conexão ou automação com o Outlook: {e}")
        print("Verifique se:")
        print("  1. O Microsoft Outlook está instalado e configurado nesta máquina Windows.")
        print("  2. O Outlook está aberto ou pronto para receber conexões externas.")


# ==========================================
# EXECUÇÃO DE TESTE LOCAL DO SCRIPT
# ==========================================
if __name__ == '__main__':
    print("Executando geração de relatório local para teste...")
    caminho_arquivo_excel = 'relatorio.xlsx' if os.path.exists('relatorio.xlsx') else 'teste.xlsx'
    corpo_html, fig = gerar_relatorio(caminho_arquivo_excel)
    
    # Salva o gráfico como imagem estática local para que o HTML consiga exibí-lo
    try:
        fig.write_image("grafico.png")
        print("[OK] Gráfico salvo localmente como 'grafico.png'")
    except Exception as e:
        print(f"[Erro] Falha ao salvar a imagem do gráfico: {e}")
        
    # Para facilitar o uso, salvamos o e-mail completo em um arquivo HTML local.
    nome_arquivo_html = "relatorio_email.html"
    try:
        with open(nome_arquivo_html, "w", encoding="utf-8") as f:
            f.write(corpo_html)
        print(f"\n[OK] O corpo do e-mail em HTML foi gerado e salvo com sucesso em: {nome_arquivo_html}")
    except Exception as e:
        print(f"\n[Erro] Falha ao salvar o arquivo HTML: {e}")

    # Exibe o HTML completo no console/terminal para visualização e cópia direta.
    print("\n" + "="*50)
    print("CORPO DO E-MAIL EM HTML (COPIE O TEXTO ABAIXO):")
    print("="*50)
    print(corpo_html)
    print("="*50 + "\n")

    # Se o script estiver rodando dentro do Jupyter/IPython, renderizamos em tela de forma rica.
    # Caso contrário, tentamos exibir o gráfico interativo no navegador usando a função show().
    try:
        from IPython import get_ipython
        if get_ipython() is not None:
            display(HTML(corpo_html))
        fig.show()
    except Exception:
        fig.show()