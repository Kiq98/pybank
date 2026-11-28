# =================== IMPORTS ====================
import pdfplumber
import re
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill # fonte, alinhamento e cor de fundo
from openpyxl.worksheet.datavalidation import DataValidation
import logging
from datetime import datetime
from time import perf_counter # cronômetro de alta precisão pra medir duração
from pathlib import Path
import os
import shutil
import psycopg
from dotenv import load_dotenv
# ================================================

load_dotenv() # Carrega dados do .env

# Modo ensaio: quando True, roda o pipeline inteiro e gera o Excel normalmente, mas lê também as subpastas
# de Faturas/, não move os PDFs e desfaz os inserts no Postgres (rollback no lugar do commit) — dá pra rodar
# de novo sem arrumar nada
MODO_TESTE = False

Path('Logs').mkdir(exist_ok=True) # pasta onde se encontrará o log

CAMINHO_LOGS = Path('Logs') / 'Faturas.log' # Definindo o caminho certo para onde o log será guardado

# Configuração básica do logging
logging.basicConfig(level=logging.INFO,
                    format='%(asctime)s - %(levelname)s - %(message)s',
                    handlers=[
                        logging.FileHandler(CAMINHO_LOGS, encoding='utf-8'), # Salvando histórico em arquivo de log
                        logging.StreamHandler() # Exibindo Histórico ao vivo no terminal.
                    ])

# Separador de execuções
logging.info('=' * 50)
logging.info(f'EXECUÇÃO: {datetime.now().strftime("%d/%m/%Y %H:%M:%S")}') # strftime -> datetime vira str
logging.info('=' * 50)

# Marca no log que a rodada é ensaio — sem isso, quem ler depois pode achar que as faturas foram gravadas
if MODO_TESTE:
    logging.info('MODO ENSAIO ATIVO: lê Faturas/ e subpastas, gera o Excel, mas desfaz os inserts e não move PDFs')

# Marca o início da execução, pra cronometrar o run inteiro
inicio = perf_counter()

# Dicionário de referência para padronização de datas
MESES = {
    'JAN': '01', 'FEV': '02', 'MAR': '03', 'ABR': '04',
    'MAI': '05', 'JUN': '06', 'JUL': '07', 'AGO': '08',
    'SET': '09', 'OUT': '10', 'NOV': '11', 'DEZ': '12'
}

PASTA_FATURAS = Path('Faturas') # pasta onde se encontrará todos os arquivos de faturas a serem lidos

Path('Saidas').mkdir(exist_ok=True) # pasta de outputs (xlsx) para o usuário 

def identificador(arquivo):
    with pdfplumber.open(arquivo) as pdf:
        texto = pdf.pages[0].extract_text() or ''
        if 'vigente' in texto:
            return nubank, 'Nubank'
        elif 'Sicredi' in texto:
            return sicredi, 'Sicredi'
        elif 'OUROCARD' in texto:
            return banco_do_brasil, 'Banco do Brasil'
        elif 'A sua fatura chegou' in texto:
            return inter, 'Inter'
        else:
            return None, None

# ======================================= PARSERS =======================================

# Nubank
def nubank(arquivo):
    # Leitura da fatura em PDF
    def ler_nubank():
        texto = []
        transacoes = []
        estornos = []
        lixo = ('IOF', 'Juros', 'rotativo', 'Total de compras', 'Multa de atraso', 'Saldo em atraso')  # encargos, saldo em atraso (anulado pelo crédito de atraso) e a linha de total
        try:
            with pdfplumber.open(arquivo) as pdf:
                for pagina in pdf.pages:
                    texto += pagina.extract_text().splitlines() # Separando texto em linhas
            for linha in texto:
                credito = re.search(r'Crédito de "([^"]+)"\s*−R\$\s*([\d.]+,\d{2})', linha)
                if credito:
                    nome, valor = credito.group(1), credito.group(2)
                    estornos.append((nome, valor))
                    logging.info(f'Estorno: {nome} | R$ {valor}')
            for linha in texto:
                tem_data = re.search(r'\d{2}\s[A-Z]{3}', linha) # ex: 01 ABR
                tem_valor = re.search(r'R\$\s*[\d.]+,\d{2}', linha) # ex: R$ 100,00
                eh_negativo = re.search(r'[-\u2212]\s*R\$', linha) # pagamento/crédito
                eh_lixo = any(l in linha for l in lixo) # encargo ou total
                eh_estorno = any(nome in linha and f'R$ {valor}' in linha for nome, valor in estornos)
                if tem_data and tem_valor and not eh_negativo and not eh_lixo and not eh_estorno:
                    transacoes.append(linha)
        except FileNotFoundError as e:
            logging.error(f'Arquivo não encontrado: {e}')
        except Exception as e:
            logging.exception(f'Erro inesperado: {e}')
        return transacoes

    # Extração das transações usando Regex; passando para Dict e construindo lista de Dict
    def extrair_dados(leitura):
        dados_transacoes = []
        try:
            ano_emissao, mes_emissao = data_emissao_pdf(arquivo) # Ano e mês da emissão, lidos do metadado do PDF (uma vez, fora do loop)
            for compras in leitura:
                # Formato de data original extraída do arquivo
                data_compra = re.findall(r'\d{2}\s[A-Z]{3}', compras)[0] # Ex. 12 ABR

                # Separando
                dia, mes_abreviado = data_compra.split()
                mes_num = MESES[mes_abreviado]

                # Padronizando a data
                data_padronizada = montar_data(dia, mes_num, ano_emissao, mes_emissao)

                descricao_completa = re.sub(r'\d{2}\s[A-Z]{3}|••••\s\d{4}|Parcela\s\d+/\d+|R\$\s*[\d,.]+', '', compras).replace('-', '').strip()
                descricao_limpa = descricao_completa.split('\n')[0].strip()
                parcela_encontrada = re.findall(r'\d+/\d+', compras)
                parcela = parcela_encontrada[0] if parcela_encontrada else '1/1'
                valor_compras = re.findall(r'R\$\s*[\d,.]+', compras)[0]
                # Dict de compras
                dict_compras = {'Data': data_padronizada,
                                'Descrição': descricao_limpa,
                                'Parcela': parcela,
                                'Valor': valor_compras}
                dados_transacoes.append(dict_compras) # Lista de Dict de compras
        except IndexError as e:
            logging.error(f'Padrão não encontrado: {e}')
        except Exception as e:
            logging.exception(f'Erro inesperado: {e}')
        return dados_transacoes

    resultado_leitura = ler_nubank()
    dados_extraidos = extrair_dados(resultado_leitura)
    # Os dois números devem bater: extração menor que a leitura = alguma linha quebrou na extrair_dados()
    # (o try envolve o loop inteiro, então um erro corta as linhas seguintes). Fica antes de qualquer
    # append de encargos, pra comparar só leitura × extração
    logging.info(f'Leitura: {len(resultado_leitura)} linhas | Extração: {len(dados_extraidos)} transações')

    texto = texto_completo(arquivo_fatura=arquivo)
    
    saldo_f = extrair_valores(texto, 'Saldo financiado')
    juros = extrair_valores(texto, 'Juros de financiamento')
    iof_financiamento = extrair_valores(texto, 'IOF de financiamento')
    iof_internacional = extrair_valores(texto, 'IOF de compras internacionais')
    multa_atraso = extrair_valores(texto, 'Multa de atraso')
    iof_atraso = extrair_valores(texto, 'IOF de atraso')

    if saldo_f:
        dados_extraidos.append({'Data': None,
                                'Descrição': 'Saldo financiado',
                                'Parcela': '1/1',
                                'Valor': f'R$ {saldo_f}'})
    if juros:
        dados_extraidos.append({'Data': None,
                                'Descrição': 'Juros de financiamento',
                                'Parcela': '1/1',
                                'Valor': f'R$ {juros}'})
    if iof_financiamento:
        dados_extraidos.append({'Data': None,
                                'Descrição': 'IOF de financiamento',
                                'Parcela': '1/1',
                                'Valor': f'R$ {iof_financiamento}'})
    if iof_internacional:
        dados_extraidos.append({'Data': None,
                                'Descrição': 'IOF de compras internacionais',
                                'Parcela': '1/1',
                                'Valor': f'R$ {iof_internacional}'})

    if multa_atraso:
        dados_extraidos.append({'Data': None,
                                'Descrição': 'Multa de atraso',
                                'Parcela': '1/1',
                                'Valor': f'R$ {multa_atraso}'})

    if iof_atraso:
        dados_extraidos.append({'Data': None,
                                'Descrição': 'IOF de atraso',
                                'Parcela': '1/1',
                                'Valor': f'R$ {iof_atraso}'})
    # Total lido da pág. 0 ("fatura de {mês}, no valor de\nR$ X"), que não muda de layout.
    # "Total a pagar R$" não serve: a simulação de parcelamento repete esse texto em posição
    # imprevisível. O valor fica na linha de baixo, por isso re.search com \s+ e não extrair_valores()
    match = re.search(r'no valor de\s+R\$\s*([\d.]+,\d{2})', texto)
    if match:
        total_fatura = para_float(match.group(1))
    else:
        total_fatura = None # conferir() reporta "Impossível conferir"

    return dados_extraidos, total_fatura

# Inter
def inter(arquivo):
    # Leitura do arquivo PDF
    def ler_inter():
        transacoes = []
        try:
            with pdfplumber.open(arquivo) as pdf:
                for pagina in pdf.pages:
                    texto = pagina.extract_text().splitlines() # Separando texto em linhas
                    for linha in texto:
                        if re.search(r'\d{2}\sde\s[a-z]+\.\s\d{4}', linha) and '+' not in linha:
                            transacoes.append(linha)
        except FileNotFoundError as e:
            logging.error(f'Arquivo não encontrado: {e}')
        except Exception as e:
            logging.exception(f'Erro inesperado: {e}')
        return transacoes

    # Extração das transações usando Regex; passando para Dict e construindo lista de Dict
    def extrair_dados(leitura):
        dados_transacoes = []
        try:
            for compras in leitura:
                # Formato de data original extraída do arquivo
                data_compra = re.findall(r'\d{2}\sde\s[a-z]+\.\s\d{4}', compras)[0] # ex: 01 de jan. 2025

                # Usando regex de grupos para separar - forma alternativa ao split()
                match = re.search(r'(\d{2})\sde\s([a-z]+)\.\s(\d{4})', data_compra)
                dia = match.group(1)
                mes_abrevidado = match.group(2)
                ano = match.group(3)

                # Convertendo mês para upper - padrão do dicionário
                mes_num = MESES[mes_abrevidado.upper()]

                # Padronizando a data
                data_padronizada = datetime.strptime(f'{dia}/{mes_num}/{ano}', '%d/%m/%Y').date()

                descricao = re.sub(r'\d{2}\sde\s[a-z]+\.\s\d{4}|\(Parcela.*?\)|R\$\s*[\d,.]+', '', compras).replace('-', '').strip()
                parcela_encontrada = re.findall(r'\d+\sde\s\d+', compras)
                parcela = parcela_encontrada[0] if parcela_encontrada else '1/1'
                valor_compras = re.findall(r'R\$\s*[\d,.]+', compras)[0]
                # Dict de compras
                dict_compras = {'Data': data_padronizada,
                                'Descrição': descricao,
                                'Parcela': parcela.replace('de', '/').replace(' ', ''),
                                'Valor': valor_compras}
                dados_transacoes.append(dict_compras) # Lista de Dict de compras
        except IndexError as e:
            logging.error(f'Padrão não encontrado: {e}')
        except Exception as e:
            logging.exception(f'Erro inesperado: {e}')
        return dados_transacoes

    resultado_leitura = ler_inter()
    dados_extraidos = extrair_dados(resultado_leitura)
    # Os dois números devem bater: extração menor que a leitura = alguma linha quebrou na extrair_dados()
    # (o try envolve o loop inteiro, então um erro corta as linhas seguintes). Fica antes de qualquer
    # append de encargos, pra comparar só leitura × extração
    logging.info(f'Leitura: {len(resultado_leitura)} linhas | Extração: {len(dados_extraidos)} transações')

    texto = texto_completo(arquivo_fatura=arquivo)
    total_fatura = extrair_valores(texto, 'VALOR DO DOCUMENTO')
    if total_fatura is not None:
        total_fatura = para_float(total_fatura)
    return dados_extraidos, total_fatura

# Sicredi
def sicredi(arquivo):
    # Leitura da fatura em PDF
    def ler_sicredi():
        transacoes = []
        try:
            with pdfplumber.open(arquivo) as pdf:
                for pagina in pdf.pages:
                    tabelas = pagina.extract_tables() # Sicredi prioriza o uso de tabelas
                    # O pdfplumber só reconhece tabela pelos traços desenhados que fecham células. Página
                    # em que a tabela de um cartão transborda com poucas linhas pode vir sem tabela nenhuma
                    # (ex. 2026-11: uma transação sozinha na pág. 4) — nesse caso lê pelo texto, que não perde nada
                    if tabelas:
                        for tabela in tabelas:
                            for linha in tabela:
                                if linha[0] and re.search(r'\d{2}/[a-z]{3}\s\d{2}:\d{2}', linha[0]) and '-R$' not in linha[0]:
                                    transacoes.append(linha)
                    else:
                        texto = pagina.extract_text()
                        for linha in texto.splitlines(): # quebra o texto da página em linhas
                            # Mesmo filtro do caminho da tabela, mas testando a linha inteira (aqui não há células)
                            if re.search(r'\d{2}/[a-z]{3}\s\d{2}:\d{2}', linha) and '-R$' not in linha:
                                # Embrulha em lista pra ficar no mesmo formato da linha de tabela:
                                # a extrair_dados() lê compras[0] e assim recebe o texto inteiro, não o 1º caractere
                                transacoes.append([linha])
        except FileNotFoundError as e:
            logging.error(f'Arquivo não encontrado: {e}')
        except Exception as e:
            logging.exception(f'Erro inesperado {e}')
        return transacoes

    # Extração das transações usando Regex; passando para Dict e construindo lista de Dict
    def extrair_dados(leitura):
        dados_transacoes = []
        try:
            ano_emissao, mes_emissao = data_emissao_pdf(arquivo) # Ano e mês da emissão, lidos do metadado do PDF (uma vez, fora do loop)
            for compras in leitura:
                # Usando regex de grupos para separar - forma alternativa ao split()
                match = re.search(r'(\d{2})/([a-z]{3})', compras[0])
                dia = match.group(1)
                mes_abreviado = match.group(2)

                # Convertendo mês para upper - padrão do dicionário
                mes_num = MESES[mes_abreviado.upper()]

                # Padronizando a data
                data_padronizada = montar_data(dia, mes_num, ano_emissao, mes_emissao)

                partes = compras[0].splitlines()
                # divide a string nos \n -> lista de linhas
                if len(partes) > 1:  # tem \n -> é internacional
                    if partes[0].startswith('PYG'):  # começa com PYG?
                        # descrição está na segunda linha
                        linha_limpa = re.sub(r'\d{2}/[a-z]{3}\s\d{2}:\d{2}', '', partes[1])
                        descricao = linha_limpa.split('R$')[0].strip()
                    else:
                        # descrição está na primeira linha antes do PYG
                        descricao = partes[0].split('PYG')[0].strip()
                else:  # sem \n -> é nacional
                    linha_limpa = re.sub(r'\d{2}/[a-z]{3}\s\d{2}:\d{2}', '', partes[0])
                    descricao = linha_limpa.split('R$')[0].strip()
                parcela_encontrada = re.findall(r'\d+/\d+', compras[0])
                parcela = parcela_encontrada[0] if parcela_encontrada else '1/1'
                valor = re.findall(r'R\$\s*[\d,.]+', compras[0])[-1]
                # Dicionario de transações
                dict_compras = {'Data': data_padronizada,
                                'Descrição': descricao,
                                'Parcela': parcela,
                                'Valor': valor}
                dados_transacoes.append(dict_compras)
        except IndexError as e:
            logging.error(f'Padrão não encontrado: {e}')
        except Exception as e:
            logging.exception(f'Erro inesperado: {e}')
        return dados_transacoes

    resultado_leitura = ler_sicredi()
    dados_extraidos = extrair_dados(resultado_leitura)
    # Os dois números devem bater: extração menor que a leitura = alguma linha quebrou na extrair_dados()
    # (o try envolve o loop inteiro, então um erro corta as linhas seguintes). Fica antes de qualquer
    # append de encargos, pra comparar só leitura × extração
    logging.info(f'Leitura: {len(resultado_leitura)} linhas | Extração: {len(dados_extraidos)} transações')

    texto = texto_completo(arquivo_fatura=arquivo)
    encargo = extrair_valores(texto, 'Subtotal Encargos')

    if encargo:
        dados_extraidos.append({'Data': None,
                                'Descrição': 'Encargos',
                                'Parcela': '1/1',
                                'Valor': f'R$ {encargo}'})

    total_fatura = extrair_valores(texto, 'Total desta Fatura')
    if total_fatura is not None:
        total_fatura = para_float(total_fatura)
    return dados_extraidos, total_fatura

# Banco do Brasil
def banco_do_brasil(arquivo):
    # Leitura da fatura em PDF
    def ler_bb():
        transacoes = []
        try:
            with pdfplumber.open(arquivo) as pdf:
                for pagina in pdf.pages[1:]: # pula a página 0: ela tem uma linha em formato de data que o regex capturaria como transação falsa
                    texto = pagina.extract_text().splitlines() # Dividindo o texto em linhas
                    for linha in texto:
                        if re.search(r'^\d{2}/\d{2}', linha) and not re.search(r'R\$\s*-[\d,.]+', linha):
                            transacoes.append(linha)
        except FileNotFoundError as e:
            logging.error(f'Arquivo não encontrado: {e}')
        except Exception as e:
            logging.exception(f'Erro inesperado: {e}')
        return transacoes

    # Extração das transações usando Regex; passando para Dict e construindo lista de Dict
    def extrair_dados(leitura):
        dados_transacoes = []
        try:
            ano_emissao, mes_emissao = data_emissao_pdf(arquivo) # Ano e mês da emissão, lidos do metadado do PDF (uma vez, fora do loop)
            for compras in leitura:
                data_compra = re.findall(r'^\d{2}/\d{2}', compras)[0] # data original do PDF
                dia, mes = data_compra.split('/')
                data_padronizada = montar_data(dia, mes, ano_emissao, mes_emissao) # Data padronizada
                descricao = re.sub(r'^\d{2}/\d{2}|R\$\s*[\d,.]+|PARC\s\d+/\d+', '', compras).strip()
                linha_sem_data = re.sub(r'^\d{2}/\d{2}\s', '', compras)
                parcela_encontrada = re.findall(r'PARC\s(\d+/\d+)', linha_sem_data)
                parcela = parcela_encontrada[0] if parcela_encontrada else '1/1'
                valores = re.findall(r'R\$\s*[\d,.]+', compras)
                valor = valores[0] if valores else None
                dict_compras = {'Data':data_padronizada,
                                'Descrição': descricao,
                                'Parcela': parcela,
                                'Valor': valor}
                dados_transacoes.append(dict_compras)
        except IndexError as e:
            logging.error(f'Padrão não encontrado: {e}')
        except Exception as e:
            logging.exception(f'Erro inesperado: {e}')
        return  dados_transacoes

    resultado_leitura = ler_bb()
    dados_extraidos = extrair_dados(resultado_leitura)
    # Os dois números devem bater: extração menor que a leitura = alguma linha quebrou na extrair_dados()
    # (o try envolve o loop inteiro, então um erro corta as linhas seguintes). Fica antes de qualquer
    # append de encargos, pra comparar só leitura × extração
    logging.info(f'Leitura: {len(resultado_leitura)} linhas | Extração: {len(dados_extraidos)} transações')

    texto = texto_completo(arquivo_fatura=arquivo)
    total_fatura = extrair_valores(texto, 'Total da Fatura')
    if total_fatura is not None:
        total_fatura = para_float(total_fatura)
    return dados_extraidos, total_fatura

# ======================================= HELPERS =======================================

# Lê ano e mês da emissão da fatura no metadado do PDF (CreationDate). Se não houver, tenta
# extrair do próprio texto da fatura ("fatura de {mês}" + "Data de vencimento"); só usa o
# relógio (datetime.now()) como último recurso, quando nem o metadado nem o texto resolvem.
def data_emissao_pdf(arquivo_fatura):
    with pdfplumber.open(arquivo_fatura) as pdf:
        data_criacao_pdf = pdf.metadata.get('CreationDate')
        if data_criacao_pdf:
            return int(data_criacao_pdf[2:6]), int(data_criacao_pdf[6:8])

        texto = texto_completo(arquivo_fatura)
        # Regex para pegar o mês da fatura que o proprio pdf disponibiliza caso não exista CreationDate
        mes_fatura = re.search(r'fatura de\s+(\w+)', texto)
        if mes_fatura:
            mes_fatura_abreviado = mes_fatura.group(1)[:3].upper() # Pegando o mes, abreviando fatiando-o e deixando padrão do dicionario de referencia
            mes_fatura_num = MESES[mes_fatura_abreviado] # ex.: 'AGO' vira '08' (string)
            mes_fatura_num = int(mes_fatura_num) # converte pra int, mesmo padrão das outras saídas da função

            # Captura dia, mês abreviado e ano da "Data de vencimento" — só existe se a fatura
            # (mes_fatura) também existir, porque é o mes_fatura_num que entra na comparação abaixo
            data_vencimento = re.search(r'Data de vencimento:\s+(\d{2})\s([A-Z]{3})\s(\d{4})', texto)
            if data_vencimento:
                mes_vencimento_fatura = data_vencimento.group(2)[:3].upper() # Pegando o mes, abreviando fatiando-o e deixando padrão do dicionario
                mes_vencimento_fatura_num = MESES[mes_vencimento_fatura] # ex.: 'JAN' vira '01' (string)
                mes_vencimento_fatura_num = int(mes_vencimento_fatura_num) # converte pra int

                ano_vencimento = int(data_vencimento.group(3)) # ano que vem junto do vencimento — pode não ser o ano real da fatura

                # Mesma lógica da montar_data(): se o vencimento já "virou" pra um mês menor
                # que o da fatura (ex.: fatura de dezembro, vencimento em janeiro), o ano do
                # vencimento está um ano na frente do ano real da fatura
                if mes_fatura_num < mes_vencimento_fatura_num:
                    ano = ano_vencimento - 1
                else:
                    ano = ano_vencimento

                return ano, mes_fatura_num # mantém a ordem (ano, mes) igual às outras saídas da função

        agora = datetime.now()
        return agora.year, agora.month

# Monta a data da compra corrigindo o ano na virada: compra de mês posterior à emissão é do ano anterior
def montar_data(dia, mes_compra, ano_emissao, mes_emissao):
    if int(mes_compra) > int(mes_emissao):
        ano = ano_emissao - 1
    else:
        ano = ano_emissao
    return datetime.strptime(f'{dia}/{mes_compra}/{ano}', '%d/%m/%Y').date()


# Extrai o texto de todas as páginas do PDF (documento inteiro)
def texto_completo(arquivo_fatura):
    texto = ''
    with pdfplumber.open(arquivo_fatura) as pdf:
        for pagina in pdf.pages:
            texto += (pagina.extract_text() or '') + '\n' 
        return texto

# Extraindo valores
def extrair_valores(texto, ancora, inicio=False): # Ancora seria o texto que preciso. Ex.: "Encargos"
    for linha in texto.splitlines():
        if inicio:
            achou = linha.strip().startswith(ancora)
        else:
            achou = ancora in linha
        if achou:
            valores = re.findall(r'[\d.]+,\d{2}', linha) # Pegando valor que está na ancora que passei.
            if valores:
                return valores[-1]
    return None

# Converter para float
def para_float(valor):
    return float(valor.replace('R$', '').replace('.', '').replace(',', '.').strip())

# Confere a soma extraída pelo Python contra o valor real do arquivo
def conferir(soma_extraida, total_fatura, banco):

    if total_fatura is None:
        msg = 'Impossível conferir: Total não encontrado'
        logging.warning(f'{banco}: {msg}')
        return msg

    diferença = total_fatura - soma_extraida

    if abs(diferença) < 0.10:
        msg = (f'Tudo certo')
    elif soma_extraida < total_fatura:
        msg = (f'Falta R$ {diferença:.2f}')
    else:
        msg = (f'sobra R$ {-diferença:.2f}')

    logging.info(f'{banco}: {msg}')
    return msg

# Monta o DataFrame e acrescenta as colunas de preenchimento manual
def preparar_df(transacoes):
    try:

        logging.info('Criando DataFrame')

        df = pd.DataFrame(transacoes)
        # Coluna Titular
        df.insert(1, 'Titular', None) # Preenchimento manual
        # Capitaliza a descrição (1ª letra maiúscula) — padroniza o visual de todos os bancos
        df['Descrição'] = df['Descrição'].str.capitalize()
        # Conversão da coluna 'valor' de str para float para permitir operações numéricas.
        df['Valor'] = df['Valor'].apply(para_float)
        # Coluna valor pago
        df['Valor pago'] = None # Preenchimento manual
        # Coluna valor restante
        df['Valor restante'] = None # Preenchimento manual

        logging.info('DataFrame criado.')

        return df
    except KeyError as e:
        logging.error(f'Coluna não encontrada: {e}')
    except ValueError as e:
        logging.error(f'Erro na conversão de valor: {e}')
    except TypeError as e:
        logging.error(f'Tipo inválido: {e}')
    except Exception as e:
        logging.error(e)

# Exportar arquivo
def exportar_xlsx(fatura, workbook):
    try:
        logging.info('Exportando arquivo .xlsx')
        with pd.ExcelWriter(workbook) as writer:
            for df, feedback, total, sheet, _ in fatura:
                df.to_excel(writer, sheet_name=sheet, index=False)
                writer.sheets[sheet]['K1'] = feedback
        logging.info('Exportação concluída.')
    except PermissionError as e:
        logging.error(f'Feche o arquivo Excel antes de continuar: {e}')
    except ValueError as e:
        logging.error(f'Nome da sheet inválido. Caractéres especiais ou nome muito longo: {e}')
    except Exception as e:
        logging.error(e)

# Formatação
def manipular_xlsx(workbook):
    # Carrega o workbook (pasta de trabalho)
    try:
        logging.info('Iniciando formatação.')
        wb = openpyxl.load_workbook(workbook)

        # Adiciona a fórmula de cálculo na coluna "Valor restante"
        def adicionar_calculo():
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                for row in range(2, ws.max_row + 1):
                    ws[f'G{row}'] = f'=E{row}-F{row}'

        # Soma em L3 o valor gasto pelo titular digitado à mão em K3 (caixa de ajuda ao clicar na célula).
        # Fórmula em inglês e com vírgula: o .xlsx guarda assim, e o Excel traduz pra SOMASE ao abrir
        def somase():
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                dv = DataValidation(
                    showInputMessage=True,
                    promptTitle='Titular',
                    prompt='Digite o nome do titular'
                )
                ws.add_data_validation(dv)
                dv.add('K3')
                ws['L3'] = '=SUMIF(B:B,K3,E:E)'    

        # Formatar cabeçalho
        def formatar_cabecalho():
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                for cell in ws[1]:
                    cell.font = Font(size=13,
                                     name='Arial',
                                     bold=True)
                    cell.alignment = Alignment(horizontal='center',
                                               vertical='center')

        # Fonte e alinhamento das linhas de dados
        def fonte():
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                for row in ws.iter_rows(min_row=2):
                    for cell in row:
                        cell.font = Font(size=12,
                                         name='Arial')
                        cell.alignment = Alignment(horizontal='left',
                                                   vertical='center')
                # centralizando somente a coluna de parcelas
                for row in ws.iter_cols(min_col=4, max_col=4):
                    for cell in row:
                        cell.alignment = Alignment(horizontal='center',
                                                   vertical='center')

        # Destaca em amarelo a célula K3, onde o titular é preenchido à mão
        def colorir_fundo_celula():
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                ws['K3'].fill = PatternFill(fill_type='solid', start_color='CFC2A6')

        # Formatando campos de valores e passando para forma monetária R$
        def campos_monetarios():
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                for column in ws.iter_cols(min_col=5, max_col=8):
                    for cell in column:
                        cell.number_format = 'R$ #,##0.00'
                ws['L3'].number_format = 'R$ #,##0.00'

        # Formatando campos de datas e passando para formato visual no Brasil - DD/MM/YYYY -> dia/mês/ano
        def campos_data():
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                for column in ws.iter_cols(min_col=1, max_col=1, min_row=2):
                    for cell in column:
                        cell.number_format = 'DD/MM/YYYY'

        # Quantos caracteres a célula ocupa EXIBIDA — dinheiro e data formatados são mais longos que o valor cru
        def tamanho_celula(cell):
            if cell.value is None:
                return 0
            formato = cell.number_format
            if 'R$' in formato and isinstance(cell.value, (int, float)):
                return len(f'R$ {cell.value:,.2f}')
            if 'YYYY' in formato:
                return 12

            return len(str(cell.value))

        # Ajusta a largura de cada coluna ao maior conteúdo (openpyxl não tem autofit nativo; o +3 compensa a fonte)
        def auto_fit():
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                for coluna in ws.columns:
                    maior = max((tamanho_celula(cell) for cell in coluna), default=0) # defaul para coluna vazia
                    letra = coluna[0].column_letter
                    ws.column_dimensions[letra].width = maior + 3

        # Chamadas Internas
        adicionar_calculo()
        somase()
        formatar_cabecalho()
        fonte()
        colorir_fundo_celula()
        campos_monetarios()
        campos_data()
        auto_fit()

        # Salvando workbook(pasta de trabalho)
        wb.save(workbook)
        logging.info('Formatação concluída.')
    except PermissionError:
        logging.error('Feche o arquivo Excel antes de continuar.')
    except FileNotFoundError:
        logging.error('Arquivo não encontrado.')
    except KeyError:
        logging.error('Sheet não encontrada.')
    except Exception as e:
        logging.exception(f'Erro inesperado: {e}')

def conectar_bd():
    return psycopg.connect()

# Linha de montagem de uma fatura: lê o PDF, monta a tabela e confere o total.
# Entra: parser do banco, caminho do PDF, nome da aba. Sai: (df, feedback).
def processar(parser, arquivo, nome):
    dados, total = parser(arquivo)
    df = preparar_df(dados)
    soma = df['Valor'].sum()
    feedback = conferir(soma, total, nome)

    return df, feedback, total

# Insere a fatura em `faturas`, buscando o banco_id pelo nome; devolve o id gerado,
# que as transações precisam pra saber a qual fatura pertencem
def inserir_fatura(nome, ano, mes, total, feedback):
    with conn.cursor() as cur:
        cur.execute(
            "SELECT id FROM bancos WHERE nome = %s",
            (nome,)
        )

        banco_id = cur.fetchone()[0]

        cur.execute(
            "INSERT INTO faturas (banco_id, ano, mes, total, feedback) "
            "VALUES (%s, %s, %s, %s, %s) RETURNING id",
            (banco_id, ano, mes, total, feedback)
        )

        fatura_id = cur.fetchone()[0]

        return fatura_id

# Insere cada linha do DataFrame como uma transação ligada à fatura_id; titular é fixo
# aqui dentro, independente da coluna Titular do DataFrame (essa é preenchimento manual)
def inserir_transacoes(df, fatura_id):
    titular = os.getenv('TITULAR')
    with conn.cursor() as cur:
        for _, linha in df.iterrows():
            cur.execute(
                    "INSERT INTO transacoes (fatura_id, titular, data, descricao, valor, parcela) "
                    "VALUES (%s, %s, %s, %s, %s, %s)",
                    (fatura_id, titular, linha['Data'], linha['Descrição'], linha['Valor'], linha['Parcela'])
                )

# =================== CHAMADAS ====================

faturas = {} # Agrupa (df, feedback, nome, caminho_pdf) por (ano, mes) da emissão — uma lista de tuplas por grupo

# No ensaio lê a raiz e as subpastas (rglob) — os PDFs já organizados também entram, sem sair do lugar.
# Pra valer, só a raiz (glob): o que está nas subpastas já foi processado.
# sorted() fixa a ordem pelo caminho (o glob segue a ordem do sistema de arquivos) e varre a pasta
# inteira antes do for começar
pdfs = sorted(PASTA_FATURAS.rglob('*.pdf') if MODO_TESTE else PASTA_FATURAS.glob('*.pdf'))

# Identifica o banco de cada PDF, processa a fatura e agrupa o resultado pela emissão dele
for caminho_pdf in pdfs:
    parser, nome = identificador(caminho_pdf)
    if parser is None:
        logging.warning(f'Banco não reconhecido: {caminho_pdf.name}')
        continue
    data_emissao = data_emissao_pdf(caminho_pdf)
    # Cabeçalho de cada fatura no log: arquivo, banco e emissão — único ponto por onde passam todos os
    # PDFs, então vale pros 4 bancos sem repetir nada nos parsers. data_emissao é a tupla (ano, mes)
    logging.info(f'Processando: {caminho_pdf.name} ({nome}, emissão {data_emissao[0]}-{data_emissao[1]:02d})')
    df, feedback, total = processar(parser, caminho_pdf, nome)
    faturas.setdefault(data_emissao, []).append((df, feedback, total, nome, caminho_pdf))

# Falha de conexão não para o script: conn vira None, e o resto do pipeline (Excel,
# formatação, mover PDFs) continua rodando normal — só a parte do Postgres é pulada
try:
    logging.info('Tentando conexão...')
    conn = conectar_bd()
    logging.info('Conexão: Ok')
except psycopg.OperationalError as e:
    conn = None
    logging.error(f'Falha na conexão com o banco: {e}')
except Exception as e:
    conn = None
    logging.error(e)

# Uma subpasta e um Faturas.xlsx por grupo de emissão — a subpasta precisa existir antes do exportar_xlsx, que cria o arquivo
for (ano, mes), lista_grupo in faturas.items():
    for df, feedback, total, nome, caminho_pdf in lista_grupo:
        try:
            if conn: # pula o insert sem erro quando a conexão falhou (conn is None)
                fatura_id = inserir_fatura(nome, ano, mes, total, feedback)
                inserir_transacoes(df, fatura_id)
                # No ensaio o insert roda mesmo assim, de propósito: o Postgres valida tudo (NOT NULL,
                # tipos, banco existente) e o erro aparece no log; o rollback desfaz e o banco fica intacto
                if MODO_TESTE:
                    conn.rollback()
                else:
                    conn.commit()
        except psycopg.errors.UniqueViolation:
            conn.rollback()
            logging.info(f'Fatura já existe: {nome} {ano}-{mes:02d} — pulando')
        except Exception as e:
            conn.rollback()
            logging.info(f'Erro ao importar {nome} {ano}-{mes:02d}: {e}')

    subpastas_saidas = Path('Saidas') / f'{ano}-{mes:02d}'
    subpastas_saidas.mkdir(parents=True, exist_ok=True)
    caminho_saida = subpastas_saidas / 'Faturas.xlsx'
    # Exportar
    exportar_xlsx(lista_grupo, caminho_saida)
    # Formatar
    manipular_xlsx(caminho_saida)

    # Move os PDFs de entrada só depois de exportar e formatar: se algo falhar antes,
    # o PDF original continua em Faturas/ pra rodar de novo manualmente.
    # No ensaio, nada em Faturas/ é criado nem movido — os PDFs ficam onde estão pra próxima rodada
    if not MODO_TESTE:
        subpastas_entradas = Path('Faturas') / f'{ano}-{mes:02d}'
        subpastas_entradas.mkdir(parents=True, exist_ok=True)
        for df, feedback, total, nome, caminho_pdf in lista_grupo:
            shutil.move(caminho_pdf, subpastas_entradas / caminho_pdf.name)

# Fecha o cronômetro e loga o tempo total — referência pra comparar quando for otimizando
fim = perf_counter()
logging.info(f'Tempo total de execução: {fim - inicio:.2f}s')
