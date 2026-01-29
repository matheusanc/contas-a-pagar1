from openpyxl import load_workbook, Workbook
#ler dados de qualquer planilha
planilha_vendas = load_workbook('vendas_de_lanches.xlsx')
pagina_vendas = planilha_vendas['Sheet']
for linha in pagina_vendas.iter_rows(values_only=True):
    print(linha)

#automatizar entrada de dados de qualquer planilha
#inserir dados de qualquer fonte
planilha_contas = Workbook()
pagina1 = planilha_contas.active

with open('anotações.txt.txt', 'r', encoding='utf-8') as arquivo:
    for linha in arquivo:
        linha.split('/')
        pagina1.append(linha.split('/'))

planilha_contas.save('contas_a_pagar.xlsx')

#enviar informações por e-mail, whatsapp ou telegram

