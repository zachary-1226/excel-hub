from django.shortcuts import render
import openpyxl
from openpyxl import load_workbook
import os
import zipfile
import xlwings as xw
import pandas as pd
import xlrd
from .models import Projeto
import sqlite3


def chave_matricula(matricula, nome_colaborador):
    
    if matricula == 0:

        chave_matricula = nome_colaborador.replace(' ', '')

    else:

        chave = str(matricula)
        chave_convertida = []
        
        for i in chave:
            if i == '0':
                chave_convertida.append('a')
            elif i == '1':
                chave_convertida.append('b')
            elif i == '2':
                chave_convertida.append('c')
            elif i == '3':
                chave_convertida.append('d')
            elif i == '4':
                chave_convertida.append('e')
            elif i == '5':
                chave_convertida.append('f')
            elif i == '6':
                chave_convertida.append('g')
            elif i == '7':
                chave_convertida.append('h')
            elif i == '8':
                chave_convertida.append('i')
            else:
                chave_convertida.append('j')
            
        chave_matricula = ''.join(chave_convertida)

    return chave_matricula


def banco_dados(nome_projeto, nome_cliente, status_projeto,
    mês_início_projeto, ano_início_projeto, duração_projeto, matricula_colaborador,
    chave_matricula,colaborador, função_colaborador, alocação_mensal, resumo):
    projeto = Projeto()
    projeto.nome_projeto = nome_projeto
    projeto.nome_cliente = nome_cliente
    projeto.status_projeto = status_projeto
    projeto.mês_início_projeto = mês_início_projeto
    projeto.ano_início_projeto = ano_início_projeto
    projeto.duração_projeto = duração_projeto
    projeto.matricula_colaborador = matricula_colaborador
    projeto.chave_matricula = chave_matricula
    projeto.colaborador = colaborador
    projeto.função_colaborador = função_colaborador
    projeto.alocação_mensal = alocação_mensal
    projeto.resumo = resumo
    projeto.save()

def lista_projetos():

    # projetos = list()
    # nProject = excel_data
    # nomeExiste = ""
    # for x in nProject:
    #     nome = x[0]
    #     if nome != nomeExiste:
    #         nomeExiste = nome
    #         projetos.append(nome)

    projetos = list()

    status_procurado = 'Em Andamento'

    connection = sqlite3.connect('db.sqlite3')
    c = connection.cursor()

    sql = 'SELECT * FROM myapp_projeto WHERE status_projeto = ?'

    for row in c.execute(sql, (status_procurado,)):
        converter_lista = eval(row[10])
        if converter_lista[0] not in projetos:
            projetos.append(converter_lista[0])
        
    connection.close()

    # for row in excel_data: 
    #     if row[0] not in projetos:
    #         projetos.append(row[0])

    return projetos


#################################################################################
#TESTE: def lista projetos em prospecção. Em 17.05.21 as 14:00h.

def projetos_prospeccao():

    projetos_prospeccao = list()

    status_procurado_1 = 'Em Negociação 1'
    status_procurado_2 = 'Em Negociação 2'

    connection = sqlite3.connect('db.sqlite3')
    c = connection.cursor()

    sql = 'SELECT * FROM myapp_projeto WHERE status_projeto = ? or status_projeto = ?'
    
    for row in c.execute(sql, (status_procurado_1, status_procurado_2,)):
        converter_lista = eval(row[10])
        if converter_lista[0] not in projetos_prospeccao:
            projetos_prospeccao.append(converter_lista[0])
        
    connection.close()

    return projetos_prospeccao

#################################################################################

def agrupar_alocacoes(excel_data_geral):
    
    excel_data = list()

    lista_matriculas = list()
    lista_colaboradores = list()

    # excel_data_banco = list()

    # for n in excel_data_geral:
    #     excel_data_banco.append(n)

    # print('---------- excel_data banco inicial ----------------------------------------------------')
    # print(excel_data_banco)

    # Selecionar os colaboradores não repetidos:

    for row1 in excel_data_geral:
        count = 0
        for row2 in excel_data_geral: 
            if row1[6] != 0 and row1[6] == row2[6]:
                count += 1
                row1[0] = 'Agrupado'
            if row1[6] == 0 and row1[8] == row2[8]:
                count += 1
                row1[0] = 'Agrupado'
            
        if count == 1:
            excel_data.append(row1)

    # print('---------- colaboradores não repetidos -----------')
    # print(excel_data)

    # Selecionar os colaboradores repetidos:

    excel_data_repetidos = list()

    for row1 in excel_data_geral:
        count = 0
        for row2 in excel_data_geral:
            if row1[6] != 0:
                if row1[6] == row2[6]:
                    count += 1
            if row1[6] == 0 and row1[8] == row2[8]:
                count += 1
        
        if count > 1:
            excel_data_repetidos.append(row1)

    # print('---------- colaboradores repetidos -----------')
    # print(excel_data_repetidos)

    # Agrupar as alocações dos colaboradores repetidos:

    count1 = 0
    for row1 in excel_data_repetidos:
        count = 0
        count2 = 0   
        for row2 in excel_data_repetidos:
            if row1[6] != 0 and row1[6] == row2[6]:
                #if row1 < row2:
                if count1 < count2:
                    count += 1
                    for posicao in range(10,22):
                        row1[posicao] += row2[posicao]
                    row1[0] = 'Agrupado'
            if row1[6] == 0 and row1[8] == row2[8]:
                if count1 < count2:
                    count += 1
                    for posicao in range(10,22):
                        row1[posicao] += row2[posicao]
                    row1[0] = 'Agrupado'

            count2 += 1
        count1 += 1
        
        if row1[6] != 0 and row1[6] not in lista_matriculas:
            excel_data.append(row1)
            lista_matriculas.append(row1[6])
        if row1[6] == 0 and row1[8] not in lista_colaboradores:
            excel_data.append(row1)
            lista_colaboradores.append(row1[8])

    # print('---------- excel_data agrupados -----------')
    # print(excel_data) OK


    #excel_data = excel_data_geral ERRO AQUI


    # print('---------- excel_data banco final ------------------------------------------------------')
    # print(excel_data_banco)

    # print('---------- excel_data geral ------------------------------------------------------------')
    # print(excel_data_geral)

    # excel_data = excel_data + excel_data_banco

    # print('---------- excel_data total ----------------------------------------------------------')
    # print(excel_data)

    #print(lista_colaboradores)
                
    return excel_data
        

def andamento(request):

    if "GET" == request.method:
        return render(request, 'myapp/index.html', {})
    else:
        #status_procurado = request.POST['status']
        status_procurado = 'Em Andamento'
        
        excel_data_geral = list()
        excel_data = list()
        
        
        connection = sqlite3.connect('db.sqlite3')
        c = connection.cursor()

        sql = 'SELECT * FROM myapp_projeto WHERE status_projeto = ?'

        for row in c.execute(sql, (status_procurado,)):
            converter_lista = eval(row[10])
            excel_data_geral.append(converter_lista)
            
        connection.close()

        # print(excel_data_geral)

        #projetos = lista_projetos(excel_data_geral)
        projetos = list()
        projetos = lista_projetos()
        #print(projetos)
        prospeccao = list()
        prospeccao = projetos_prospeccao()
        #print(prospeccao)

        # FUNÇÃO PARA AGRUPAR AS ALOCAÇÕES POR COLABORADOR:
        excel_data = agrupar_alocacoes(excel_data_geral)

        # print(excel_data) #OK
        
        #######################################################################
        #TESTE: Fazer outra consulta ao banco e acrescentar ao excel_data
        converter_lista_1 = list()

        connection = sqlite3.connect('db.sqlite3')
        c = connection.cursor()

        sql_1 = 'SELECT * FROM myapp_projeto WHERE status_projeto = ?'

        for row in c.execute(sql_1, (status_procurado,)):
            converter_lista_1 = eval(row[10])
            excel_data.append(converter_lista_1)
            
        connection.close()
        ########################################################################

        #print(excel_data)

        # projetos = lista_projetos(excel_data)
        #print(projetos)

        #return render(request, 'myapp/index.html', {"excel_data":excel_data, "projeto_names":projetos, "excel_data_geral":excel_data_geral})

        return render(request, 'myapp/index.html', {"excel_data":excel_data, "projetos":projetos, "projetos_prospeccao":prospeccao})


####################################################################################
#TESTE DA DEF NEGOCIAÇÃO: 16.05.21 as 14:00h.
#Alterar: Ver template index botão "negociação" (linha 108) e urls configuração "negociação" (linha 13).

def negociacao(request):

    if "GET" == request.method:
        return render(request, 'myapp/index.html', {})
    else:

        lista_proj_negociacao = list()
        lista_proj_negociacao = request.POST.getlist('projeto')

        #print('lista negociação: ', lista_proj_negociacao)

        #status_procurado = request.POST['status']
        status_procurado = 'Em Andamento'
        #status_procurado_1 = 'Em Negociação 1'
        #status_procurado_2 = 'Em Negociação 2'
        
        excel_data_geral = list()
        excel_data = list()
        #projetos = list()
        
        connection = sqlite3.connect('db.sqlite3')
        c = connection.cursor()

        #sql = 'SELECT * FROM myapp_projeto WHERE status_projeto = ? or status_projeto = ? or status_projeto = ?'

        #Trazer somente "Em Andamento":
        sql = 'SELECT * FROM myapp_projeto WHERE status_projeto = ?'
        for row in c.execute(sql, (status_procurado,)):
            converter_lista = eval(row[10])
            excel_data_geral.append(converter_lista)

        #Trazer somente "Em Negociação" conforme lista do botão:
        for row1 in lista_proj_negociacao:
            sql = 'SELECT * FROM myapp_projeto WHERE nome_projeto = ?'
            for row2 in c.execute(sql, (row1,)):
                converter_lista = eval(row2[10])
                excel_data_geral.append(converter_lista)
            
        connection.close()

        #print(excel_data_geral) #OK

        # FUNÇÃO PARA AGRUPAR AS ALOCAÇÕES POR COLABORADOR:
        excel_data = agrupar_alocacoes(excel_data_geral)

        #print(excel_data) #OK
        
        #######################################################################
        #Fazer outra consulta ao banco e acrescentar ao excel_data:
        converter_lista = list()

        connection = sqlite3.connect('db.sqlite3')
        c = connection.cursor()

        #Trazer somente "Em Andamento":
        sql = 'SELECT * FROM myapp_projeto WHERE status_projeto = ?'
        for row in c.execute(sql, (status_procurado,)):
            converter_lista = eval(row[10])
            excel_data.append(converter_lista)

        #Trazer somente "Em Negociação" conforme lista do botão:
        for row1 in lista_proj_negociacao:
            sql = 'SELECT * FROM myapp_projeto WHERE nome_projeto = ?'
            for row2 in c.execute(sql, (row1,)):
                converter_lista = eval(row2[10])
                excel_data.append(converter_lista)


        # sql_1 = 'SELECT * FROM myapp_projeto WHERE status_projeto = ? or status_projeto = ? or status_projeto = ?'

        # for row in c.execute(sql_1, (status_procurado, status_procurado_1, status_procurado_2,)):
        #     converter_lista_1 = eval(row[10])
        #     excel_data.append(converter_lista_1)
    
        connection.close()
        ########################################################################

        #print(excel_data) #OK

        projetos = lista_projetos()
        #print(projetos)

        #return render(request, 'myapp/index.html', {"excel_data":excel_data, "projeto_names":projetos, "excel_data_geral":excel_data_geral})
        return render(request, 'myapp/index.html', {"excel_data":excel_data, "projetos":projetos})

        #return render(request, 'myapp/index.html', {"excel_data":excel_data})

#FIM TESTE DA DEF NEGOCIAÇÃO:
####################################################################################

def colaborador(request):

    if "GET" == request.method:
        return render(request, 'myapp/index.html', {})
    else:
        colaborador_procurado = request.POST['colaborador']

        excel_data_geral = list()
        excel_data = list()
        
        connection = sqlite3.connect('db.sqlite3')
        c = connection.cursor()

        sql_1 = 'SELECT * FROM myapp_projeto WHERE colaborador = ?'

        for row in c.execute(sql_1, (colaborador_procurado,)):
            converter_lista = eval(row[10])
            matricula = converter_lista[6]

        if matricula != 0:

            sql_2 = 'SELECT * FROM myapp_projeto WHERE matricula_colaborador = ?'

            for row in c.execute(sql_2, (matricula,)):
                converter_lista = eval(row[10])
                excel_data_geral.append(converter_lista)

        else:

            sql_3 = 'SELECT * FROM myapp_projeto WHERE matricula_colaborador = ? and colaborador = ?'

            for row in c.execute(sql_3, (matricula, colaborador_procurado,)):
                converter_lista = eval(row[10])
                excel_data_geral.append(converter_lista)
            
        connection.close()

        #projetos = lista_projetos(excel_data_geral)
        projetos = lista_projetos()

        prospeccao = list()
        prospeccao = projetos_prospeccao()

        # FUNÇÃO PARA AGRUPAR AS ALOCAÇÕES POR COLABORADOR:
        excel_data = agrupar_alocacoes(excel_data_geral)
        #excel_data = excel_data_geral


        #######################################################################
        #TESTE: Fazer outra consulta ao banco e acrescentar ao excel_data
        converter_lista_1 = list()

        connection = sqlite3.connect('db.sqlite3')
        c = connection.cursor()

        if matricula != 0:

            sql_2 = 'SELECT * FROM myapp_projeto WHERE matricula_colaborador = ?'

            for row in c.execute(sql_2, (matricula,)):
                converter_lista_1 = eval(row[10])
                excel_data.append(converter_lista_1)

        else:

            sql_3 = 'SELECT * FROM myapp_projeto WHERE matricula_colaborador = ? and colaborador = ?'

            for row in c.execute(sql_3, (matricula, colaborador_procurado,)):
                converter_lista_1 = eval(row[10])
                excel_data.append(converter_lista_1)

        connection.close()
        
        ########################################################################

        #print(excel_data)
        
        
        #return render(request, 'myapp/detalheColaborador.html', {"excel_data":excel_data,"projeto_names":projetos})

        #return render(request, 'myapp/index.html', {"excel_data":excel_data})
        return render(request, 'myapp/detalheColaborador.html', {"excel_data":excel_data, "projetos":projetos, "projetos_prospeccao":prospeccao})

def index(request):

    if "GET" == request.method:
        return render(request, 'myapp/index.html', {})
    else:
        list_excel_file = request.FILES.getlist("excel_file")

        for planilha in list_excel_file:

            wb = pd.ExcelFile(planilha)

            worksheet1 = pd.read_excel(wb, sheet_name='Geral')

            worksheet2 = pd.read_excel(wb, sheet_name='RH CLT')
            worksheet2.fillna(0, inplace=True)
                
            excel_data_geral = list()
            
            row = 6
            count1 = 0

            while count1 < 12: 
                
                row_data = list()
                
                if worksheet2.loc[row][1] != 0 or worksheet2.loc[row][2] != 0 or worksheet2.loc[row][4] != 0:
                    
                    row_data.append(str(worksheet1.loc[5][4]))   #Nome do Projeto
                    row_data.append(str(worksheet1.loc[7][4]))   #Nome do Cliente
                    row_data.append(str(worksheet1.loc[15][9]))  #Status do Projeto
                    row_data.append(str(worksheet1.loc[24][4]))  #Mês de Início do Projeto
                    row_data.append(int(worksheet1.loc[24][10])) #Ano de Início do Projeto
                    row_data.append(int(worksheet1.loc[26][4]))  #Duração do Projeto
                    row_data.append(int(worksheet2.loc[row][1])) #Matrícula do Colaborador

                    chave = chave_matricula(worksheet2.loc[row][1], str(worksheet2.loc[row][2]))
                    row_data.append(chave) #Chave da Matrícula

                    row_data.append(str(worksheet2.loc[row][2])) #Colaborador
                    row_data.append(str(worksheet2.loc[row][4])) #Função do colaborador

                    col = 28
                    count2 = 0
                    alocação_mensal = list()                    

                    # Obs.: Considerar sempre um ano corrente
                    while count2 < 12:
                        row_data.append(int(worksheet2.loc[row][col]*100))
                        alocação_mensal.append(int(worksheet2.loc[row][col]*100)) #Alocação mensal
                        count2 += 1
                        col += 1

                    excel_data_geral.append(row_data)

                    # IMPORTANTE: NÃO APAGAR. ESTÁ COMENTADO PRA NÃO FICAR CARREGANDO A PLANILHA PRO BANCO DE DADOS.
                    banco_dados(
                        str(worksheet1.loc[5][4]),
                        str(worksheet1.loc[7][4]),
                        str(worksheet1.loc[15][9]),
                        str(worksheet1.loc[24][4]),
                        int(worksheet1.loc[24][10]),
                        int(worksheet1.loc[26][4]),
                        int(worksheet2.loc[row][1]),
                        chave,
                        str(worksheet2.loc[row][2]),
                        str(worksheet2.loc[row][4]),
                        alocação_mensal,
                        row_data)

                row += 1
                count1 += 1
            
            # FUNÇÃO PARA AGRUPAR AS ALOCAÇÕES POR COLABORADOR:
            excel_data = list()
            excel_data = agrupar_alocacoes(excel_data_geral)

        return render(request, 'myapp/index.html', {"excel_data":excel_data})


def pesquisar_projeto(request, nome_projeto):

    if "POST" == request.method:
        return render(request, 'myapp/index.html', {})
    else: 
        pesquisar_projeto = nome_projeto
        #pesquisar_projeto = request.POST['projeto_procurado']
        excel_data = list()

        connection = sqlite3.connect('db.sqlite3')
        c = connection.cursor()

        sql = 'SELECT * FROM myapp_projeto WHERE nome_projeto = ?'

        for row in c.execute(sql, (pesquisar_projeto,)):
            converter_lista = eval(row[10])
            excel_data.append(converter_lista)
            
        connection.close()

        projetos = lista_projetos()

        prospeccao = list()
        prospeccao = projetos_prospeccao()

            
        #return render(request, 'myapp/pesquisarProjeto.html', {"excel_data":excel_data,"projeto_names":projetos})
        return render(request, 'myapp/pesquisarProjeto.html', {"excel_data":excel_data, "projetos":projetos, "projetos_prospeccao":prospeccao})

def detalheColaborador(request, colaborador):

    if "POST" == request.method:
        return render(request, 'myapp/index.html', {})
    else:
        colaborador_procurado = colaborador

        excel_data_geral = list()
        
        connection = sqlite3.connect('db.sqlite3')
        c = connection.cursor()

        sql_1 = 'SELECT * FROM myapp_projeto WHERE colaborador = ?'

        for row in c.execute(sql_1, (colaborador_procurado,)):
            converter_lista = eval(row[10])
            matricula = converter_lista[6]

        if matricula != 0:

            sql_2 = 'SELECT * FROM myapp_projeto WHERE matricula_colaborador = ?'

            for row in c.execute(sql_2, (matricula,)):
                converter_lista = eval(row[10])
                excel_data_geral.append(converter_lista)

        else:

            sql_3 = 'SELECT * FROM myapp_projeto WHERE matricula_colaborador = ? and colaborador = ?'

            for row in c.execute(sql_3, (matricula, colaborador_procurado,)):
                converter_lista = eval(row[10])
                excel_data_geral.append(converter_lista)

        connection.close()

        # FUNÇÃO PARA AGRUPAR AS ALOCAÇÕES POR COLABORADOR:
        excel_data = list()
        excel_data = agrupar_alocacoes(excel_data_geral)

        #######################################################################
        #TESTE: Fazer outra consulta ao banco e acrescentar ao excel_data
        converter_lista_1 = list()

        connection = sqlite3.connect('db.sqlite3')
        c = connection.cursor()

        if matricula != 0:

            sql_2 = 'SELECT * FROM myapp_projeto WHERE matricula_colaborador = ?'

            for row in c.execute(sql_2, (matricula,)):
                converter_lista_1 = eval(row[10])
                excel_data.append(converter_lista_1)

        else:

            sql_3 = 'SELECT * FROM myapp_projeto WHERE matricula_colaborador = ? and colaborador = ?'

            for row in c.execute(sql_3, (matricula, colaborador_procurado,)):
                converter_lista_1 = eval(row[10])
                excel_data.append(converter_lista_1)

        connection.close()
        ########################################################################
        
        projetos = list()
        projetos = lista_projetos()

        prospeccao = list()
        prospeccao = projetos_prospeccao()

        #print(excel_data)

    #return render(request, 'myapp/detalheColaborador.html', {"excel_data":excel_data,"projeto_names":projetos})
    return render(request, 'myapp/detalheColaborador.html', {"excel_data":excel_data, "projetos":projetos, "projetos_prospeccao":prospeccao})

# def pesquisar_status_projeto(request):

#     if "GET" == request.method:
#         return render(request, 'myapp/index.html', {})
#     else:
#         status_procurado = request.
#         #'Em Andamento'
#         #excel_file = request.FILES["excel_file"]

#         excel_data = list()

#         connection = sqlite3.connect('db.sqlite3')
#         c = connection.cursor()

#         sql = 'SELECT * FROM myapp_projeto WHERE status_projeto = ?'

#         for row in c.execute(sql, (status_procurado,)):
#             excel_data.append(row)

#         connection.close()
        
#         #return excel_data
#         return render(request, 'myapp/index.html', {"excel_data":excel_data})


# PODEMOS FAZER UM TRATAMENTO PARA EVITAR ERRO SE A PLANILHA ESTIVER FECHADA NA IMPORTAÇÃO.
# except: excel_data = ['FAVOR ABRIR PLANILHA ANTES DE IMPORTAR']

# except:
#     print('NÃO EXECUTOU: Importar planilha')

# try:
#     if "GET" == request.method:
#         return render(request, 'myapp/index.html', {})
#     else:
#         colaborador_procurado = request.POST['colaborador']

#         print('EXECUTOU: Filtrar Colaborador')

#         excel_data = list()
        
#         connection = sqlite3.connect('db.sqlite3')
#         c = connection.cursor()

#         sql = 'SELECT * FROM myapp_projeto WHERE colaborador = ?'

#         for row in c.execute(sql, (colaborador_procurado,)):
#             converter_lista = eval(row[10])
#             excel_data.append(converter_lista)
        
#         connection.close()
        
#         #print(excel_data)

#         return render(request, 'myapp/index.html', {"excel_data":excel_data})

# except:
#     print('NÃO EXECUTOU: Filtrar Colaborador')

