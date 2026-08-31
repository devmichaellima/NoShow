# Guia de Integração: Assinatura de E-mail Technogym

Este documento contém todas as instruções, código HTML/CSS e implementações em Python (Outlook COM e SMTP) para integrar a assinatura padrão da **Technogym** em outros sistemas e automações de e-mail.

---

## 1. Visão Geral do Layout

A assinatura é composta por:
- **Saudação de encerramento**: `Att,`
- **Tabela em 2 colunas**:
  - **Coluna Esquerda**: Logotipo em badge amarelo da Technogym com fundo transparente.
  - **Divisor Central**: Borda vertical cinza (`1.5px solid #888888`).
  - **Coluna Direita**: Nome em destaque (negrito), cargo, unidade, telefone com DDD/DDI, website e e-mail com links clicáveis.

---

## 2. Imagem do Logotipo (`logo_technogym_badge.png`)

Para que o logotipo seja exibido corretamente:
- **Arquivo**: `logo_technogym_badge.png`
- **Dimensões recomendadas**: ~567x154 px (proporção ~3.68:1) exibido no HTML com `width: 125px` (garante alta densidade de pixels em telas Retina/HiDPI).
- **Fundo**: Transparente (formato PNG RGBA).

> **Dica**: Certifique-se de disponibilizar o arquivo `logo_technogym_badge.png` no diretório do projeto ou hospedá-lo em um servidor web público.

---

## 3. Código HTML / CSS (Compatível com Clientes de E-mail)

Este bloco HTML utiliza estilos inline e estrutura de tabelas, garantindo renderização perfeita em Microsoft Outlook (Desktop e Web), Gmail, Thunderbird, Apple Mail e navegadores móveis:

```html
<!-- Início da Assinatura Technogym -->
<div style="margin-top: 30px; font-family: Arial, Helvetica, sans-serif;">
    <p style="margin: 0 0 12px 0; color: #1a1a1a; font-size: 13px;">Att,</p>
    
    <table cellpadding="0" cellspacing="0" border="0" style="border-collapse: collapse !important; border: none !important; margin: 0 !important; padding: 0 !important; font-family: Arial, Helvetica, sans-serif; background: transparent !important; width: auto !important;">
        <tr style="border: none !important; background: transparent !important;">
            <!-- Coluna 1: Logotipo -->
            <td style="border: none !important; vertical-align: middle; padding: 0 15px 0 0 !important; background: transparent !important;">
                <img src="logo_technogym_badge.png" alt="Technogym" width="125" style="width: 125px; max-width: 125px; height: auto; display: block; border: 0;" />
            </td>
            
            <!-- Coluna 2: Dados de Contato com Divisor Vertical -->
            <td style="border: none !important; border-left: 1.5px solid #888888 !important; padding: 2px 0 2px 15px !important; vertical-align: middle; line-height: 1.35; font-family: Arial, Helvetica, sans-serif; background: transparent !important;">
                <div style="font-weight: bold; font-size: 13px; color: #1a1a1a; margin-bottom: 2px;">Maria Luiza Mariano</div>
                <div style="font-size: 11px; color: #444444; margin-bottom: 1px;">Technical Assistance Assistant After Sales</div>
                <div style="font-size: 11px; color: #444444; margin-bottom: 1px;">Technogym Brazil</div>
                <div style="font-size: 11px; color: #444444; margin-bottom: 1px;">Phone: +55 (11) 97492-1760</div>
                <div style="font-size: 11px; margin-bottom: 1px;">
                    <a href="https://www.technogym.com/br/" style="color: #0284c7; text-decoration: underline;">www.technogym.com/br/</a>
                </div>
                <div style="font-size: 11px; color: #444444;">
                    E-mail: <a href="mailto:mcosta@plequipamentos.com.br" style="color: #0284c7; text-decoration: underline;">mcosta@plequipamentos.com.br</a>
                </div>
            </td>
        </tr>
    </table>
</div>
<!-- Fim da Assinatura Technogym -->
```

---

## 4. Função Python para Gerar a Assinatura Dinâmica

Você pode reutilizar a função abaixo para gerar a assinatura dinamicamente para qualquer colaborador:

```python
def gerar_assinatura_html(
    nome="Maria Luiza Mariano",
    cargo="Technical Assistance Assistant After Sales",
    unidade="Technogym Brazil",
    telefone="+55 (11) 97492-1760",
    site="www.technogym.com/br/",
    site_url="https://www.technogym.com/br/",
    email="mcosta@plequipamentos.com.br",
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
                <td style="border: none !important; vertical-align: middle; padding: 0 15px 0 0 !important; background: transparent !important;">
                    <img src="{caminho_logo}" alt="Technogym" width="125" style="width: 125px; max-width: 125px; height: auto; display: block; border: 0;" />
                </td>
                <td style="border: none !important; border-left: 1.5px solid #888888 !important; padding: 2px 0 2px 15px !important; vertical-align: middle; line-height: 1.35; font-family: Arial, Helvetica, sans-serif; background: transparent !important;">
                    <div style="font-weight: bold; font-size: 13px; color: #1a1a1a; margin-bottom: 2px;">{nome}</div>
                    <div style="font-size: 11px; color: #444444; margin-bottom: 1px;">{cargo}</div>
                    <div style="font-size: 11px; color: #444444; margin-bottom: 1px;">{unidade}</div>
                    <div style="font-size: 11px; color: #444444; margin-bottom: 1px;">Phone: {telefone}</div>
                    <div style="font-size: 11px; margin-bottom: 1px;"><a href="{site_url}" style="color: #0284c7; text-decoration: underline;">{site}</a></div>
                    <div style="font-size: 11px; color: #444444;">E-mail: <a href="mailto:{email}" style="color: #0284c7; text-decoration: underline;">{email}</a></div>
                </td>
            </tr>
        </table>
    </div>
    """
```

---

## 5. Exemplos de Envio em Sistemas Externos

### 5.1 Envio via Microsoft Outlook Desktop (`pywin32`)

Para evitar bloqueio de imagem externa no Outlook corporativo, anexamos a imagem com `Content-ID (CID)`:

```python
import os
import win32com.client as win32

def enviar_email_outlook(destinatario, assunto, corpo_html, caminho_logo="logo_technogym_badge.png"):
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)  # 0 = olMailItem
    mail.To = destinatario
    mail.Subject = assunto
    
    # Anexa o logotipo inline com Content-ID (CID)
    caminho_logo_abs = os.path.abspath(caminho_logo)
    if os.path.exists(caminho_logo_abs):
        anexo_logo = mail.Attachments.Add(caminho_logo_abs)
        # 0x3712001F = PR_ATTACH_CONTENT_ID_W
        anexo_logo.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F", "logo_technogym_cid")
        corpo_html = corpo_html.replace(f'src="{caminho_logo}"', 'src="cid:logo_technogym_cid"')
    
    mail.HTMLBody = corpo_html
    mail.Send()
    print("E-mail enviado com sucesso via Outlook!")
```

---

### 5.2 Envio via Servidor SMTP (`smtplib` + `email.mime`)

Ideal para servidores Linux, APIs Web (FastAPI, Flask, Django) ou automações em nuvem:

```python
import smtplib
import os
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage

def enviar_email_smtp(servidor_smtp, porta, usuario, senha, destinatario, assunto, corpo_html, caminho_logo="logo_technogym_badge.png"):
    msg = MIMEMultipart('related')
    msg['Subject'] = assunto
    msg['From'] = usuario
    msg['To'] = destinatario

    # Substitui a referência da imagem por CID
    corpo_html_cid = corpo_html.replace(f'src="{caminho_logo}"', 'src="cid:logo_technogym_cid"')
    msg_alt = MIMEMultipart('alternative')
    msg.attach(msg_alt)
    msg_alt.attach(MIMEText(corpo_html_cid, 'html', 'utf-8'))

    # Anexa a imagem com Content-ID
    if os.path.exists(caminho_logo):
        with open(caminho_logo, 'rb') as img_file:
            img = MIMEImage(img_file.read())
            img.add_header('Content-ID', '<logo_technogym_cid>')
            img.add_header('Content-Disposition', 'inline', filename=os.path.basename(caminho_logo))
            msg.attach(img)

    # Conexão e envio
    with smtplib.SMTP(servidor_smtp, porta) as server:
        server.starttls()
        server.login(usuario, senha)
        server.sendmail(usuario, destinatario, msg.as_string())
    print("E-mail enviado com sucesso via SMTP!")
```

---

## 6. Cuidados e Boas Práticas

1. **Evitar seletores CSS genéricos**:
   Nunca use regras como `table { width: 100%; border: 1px solid #ddd; }` de forma global no e-mail, pois isso adicionará bordas na tabela da assinatura. Use sempre classes específicas nas tabelas de dados (ex: `.relatorio-box .table`).
2. **Propriedades `!important` na Assinatura**:
   A tabela da assinatura possui `border: none !important; width: auto !important; background: transparent !important;` para se manter imune a estilos herdados.
3. **Cores e Contraste**:
   Os links utilizam a cor `#0284c7` (azul institucional legível) e os textos secundários utilizam `#444444`, garantindo ótima legibilidade tanto no tema Claro quanto no tema Escuro (Dark Mode).
