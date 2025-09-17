import win32com.client as win32

def Conectar_outloook():
    try:
        outlook = win32.gencache.EnsureDispatch("Outlook.Application")
        print("✅ Consegui conectar ao Outlook!")
    except Exception as e:
        print("❌ Não consegui conectar ao Outlook.")
        print("Erro:", e)
    return outlook

def Enviar_email(outlook, destinatario, CC, CCO, assunto, corpo_html, anexos=[]):
    try:
        email = outlook.CreateItem(0)  # 0: olMailItem
        email.To = destinatario
        email.CC = CC
        email.BCC = CCO
        email.Subject = assunto
        email.HTMLBody = corpo_html

        for anexo in anexos:
            email.Attachments.Add(anexo)

        email.Send()
        print('Email enviado com sucesso!')
    except Exception as e:
        print("❌ Não consegui enviar o email.")
        print("Erro:", e)