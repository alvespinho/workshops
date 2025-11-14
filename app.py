'''
0 - Ler dados de qualquer planilha 
1 - Automatizar entrada de dados em planilha
2 - Inserir os dados de qualquer fonte (word, banco, etc)

'''


#0
from openpyxl import load_workbook, Workbook

planilha_vendas = load_workbook ('vendas_de_lanches.xlsx')
pagina_vendas = planilha_vendas ['Sheet']


#1
for linha in pagina_vendas.iter_rows(values_only=True):
    print (linha)

planilha_contas = Workbook()
pagina1 = planilha_contas.active

#2
with open ('anotacoes.txt', 'r', encoding='utf-8') as arquivo:
    for linha in arquivo:
        pagina1.append(linha.split (','))

planilha_contas.save('contas_a_pagar.xlsx')