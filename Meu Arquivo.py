import pandas as pd
import win32com.client as win32


tabela_vendas = pd.read_excel('vendas.xlsx')
pd.set_option('display.max_columns',None)
faturamento = tabela_vendas [['ID Loja','Valor Final']].groupby("ID Loja").sum()

print(faturamento)
print('-' * 50)
quantidade = tabela_vendas [['ID Loja','Quantidade']].groupby("ID Loja").sum()

print(quantidade)

ticket_medio = (faturamento['Valor Final'] /quantidade['Quantidade']).to_frame()
ticket_medio = ticket_medio .rename (columns={0:'Ticket Medio'})

print(ticket_medio)

outlook = win32.Dispatch('outlook.application')
mail = outlook.CreateItem(0)
mail.To = 'flavixaviernovais32@gmail.com'
mail.Subject = 'Message subject'
mail.HTMLBody =  f'''
prezados,
<p>segue o relatorio de vendas por cada loja.</p>

<p>Faturamento:</p>
{faturamento.to_html(formatters={'Valor Final': 'R${:,.2f}'.format})}

<p>Quantidade:</P>
{quantidade.to_html()}

<p>Ticket medio dos produtos por cada loja:<p>
{ticket_medio.to_html(formatters={'Ticket Medio': 'R${:,.2f}'.format})}
<p>Qualquer duvida estou a disposição:</p>
<p>att:Flavio</p>
'''

mail.Send()
print('Email Enviado')




#importar a base de dados

#visualizar a base de dados

#faturamento por loja

#Quantidades de produtos por loja

#Ticket medio por loja

#enviar o email com o relatorio

