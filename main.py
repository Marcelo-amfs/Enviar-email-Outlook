import win32com.client as win32
import outlook

outlook = win32.gencache.EnsureDispatch("Outlook.Application")
#outlook = win32.Dispatch('Outlook.Application')

email = outlook.CreateItem(0)

nome = 'Marcelo'
email.To = 'marcelo.amfs@gmail.com'
email.CC = 'marcelo.sistema.erp@gmail.com'
email.Subject = 'Teste Email automatico do Python'
email.HTMLBody = f"""
<h1> Email automatico do Python </h1>
<p> Teste de envio de email automatico para o {nome} </p>
"""

anexo1 = r"C:\Users\marce\Downloads\Teste importacao.xlsx"
email.Attachments.Add(anexo1)

email.Send()
print('Email enviado com sucesso!')