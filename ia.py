import outlook

conexao_outlook = outlook.Conectar_outloook()

destinatario = 'marcelo.amfs@gmail.com' # Para
CC = 'marcelo.sistema.erp@gmail.com' # Cópia
CCO = 'marcelo.league.pass.new@gmail.com' # Cópia oculta
assunto = 'Teste Email automatico do Python'
nome = 'Marcelo'
corpo_html = f"""
<h1> Email automatico do Python </h1>
<p> Teste de envio de email automatico para o {nome} </p>
"""
anexo1 = r"C:\Users\marce\Downloads\Teste importacao.xlsx"
anexos = [anexo1]

outlook.Enviar_email(conexao_outlook, destinatario, CC, CCO, assunto, corpo_html, anexos)
