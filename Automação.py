import os
from openpyxl import load_workbook
from datetime import datetime

# Caminhos dos arquivos
USUARIO = os.environ['USERPROFILE']
PASTA_EXCEL_ORIGEM = os.path.join(

)
ARQUIVO_DESTINO = os.path.join(

)
# Encontra o primeiro arquivo da pasta de origem
arquivos = [f for f in os.listdir(PASTA_EXCEL_ORIGEM) if f.endswith(".xlsx")]
if not arquivos:
    raise FileNotFoundError("Nenhum arquivo Excel encontrado na pasta de origem.")
ARQUIVO_ORIGEM = os.path.join(PASTA_EXCEL_ORIGEM, arquivos[0])
# Carrega os workbooks
wb_origem = load_workbook(ARQUIVO_ORIGEM)
ws_origem = wb_origem.active
wb_destino = load_workbook(ARQUIVO_DESTINO)
ws_destino = wb_destino.active  # Se necessário, substitua por 'ws_destino = wb_destino['NomeDaAba']'
# Copia os dados da linha 2 até o final do arquivo de origem
print("Copiando dados da origem...")
# Para depuração: Imprime as linhas de dados para verificar o conteúdo
dados_origem = [row for row in ws_origem.iter_rows(min_row=2, values_only=True)]
print(dados_origem)
# Verifica se há dados para copiar e os formata
for idx, row in enumerate(dados_origem, start=2):
    # Formata os dados (caso seja necessário tratar datetime ou valores None)
    formatted_row = [
        value if value is not None else ''  # Substitui None por string vazia
        if not isinstance(value, datetime) else value.strftime('%Y-%m-%d %H:%M:%S')  # Formata datetime
        for value in row
    ]
    
    # Adiciona a linha no arquivo de destino
    ws_destino.append(formatted_row)
# Salva o arquivo de destino no caminho especificado
wb_destino.save("")
# Caso queira salvar no caminho original e garantir que o arquivo não esteja aberto
# wb_destino.save(ARQUIVO_DESTINO)
print("Dados colados no arquivo de destino com sucesso.")