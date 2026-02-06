import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os

# === CONFIGURAÇÕES ===
# Obter o diretório do script para garantir caminhos corretos
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_ENTRADA = os.path.join(SCRIPT_DIR, "AGENDAS (32).xlsx")
NOME_PLANILHA = "AGENDA ROSOLEN"       # nome da aba dentro do arquivo

# === LEITURA DA PLANILHA ===
# Ler a planilha sem header primeiro
df_temp = pd.read_excel(ARQUIVO_ENTRADA, sheet_name=NOME_PLANILHA, header=None)

# Encontrar a linha com os cabeçalhos reais (procurar por "LINHA")
header_row = None
for i in range(min(10, len(df_temp))):
    row_values = df_temp.iloc[i].tolist()
    if 'LINHA' in [str(v).strip() for v in row_values if pd.notna(v)]:
        header_row = i
        break

if header_row is None:
    raise ValueError("Não foi possível encontrar a linha de cabeçalho com 'LINHA'")

# Ler novamente com o header correto
df = pd.read_excel(ARQUIVO_ENTRADA, sheet_name=NOME_PLANILHA, header=header_row)

# Remove linhas completamente vazias
df = df.dropna(how='all')

# Ajuste de nomes das colunas (garante padronização)
df.columns = df.columns.str.strip()

# === NORMALIZAR HORÁRIO SAÍDA ===
# Converter todos os horários para formato HH:MM (sem segundos)
def normalizar_horario(horario):
    if pd.isna(horario):
        return horario
    
    from datetime import time
    # Se já é um objeto time
    if isinstance(horario, time):
        return horario.strftime("%H:%M")
    
    # Se é string
    horario_str = str(horario).strip()
    # Se tem formato HH:MM:SS, remover segundos
    if horario_str.count(':') == 2:
        partes = horario_str.split(':')
        return f"{partes[0]}:{partes[1]}"
    
    return horario_str

df['HORARIO SAIDA'] = df['HORARIO SAIDA'].apply(normalizar_horario)

# === VERIFICAR DIA DA SEMANA PARA CAMPINAS CENTRO ===
from datetime import datetime

# Pegar a primeira data disponível no DataFrame
primeira_data = None
if 'DATA' in df.columns:
    for data in df['DATA']:
        if pd.notna(data):
            primeira_data = data
            break

# Determinar o dia da semana (0=segunda, 1=terça, ..., 6=domingo)
if primeira_data:
    if isinstance(primeira_data, str):
        primeira_data = pd.to_datetime(primeira_data, dayfirst=True)
    dia_semana = primeira_data.weekday()
    # Segunda=0, Quarta=2, Sexta=4 ou Terça=1, Quinta=3, Sábado=5
    if dia_semana in [0, 2, 4]:  # Segunda, Quarta, Sexta
        dias_campinas = "Segunda x quarta x sexta"
    else:
        dias_campinas = "Terça x quinta x sábado"
else:
    dias_campinas = "Segunda x quarta x sexta"  # Padrão

# === GERAR NOME DO ARQUIVO DE SAÍDA ===
dias_semana_abrev = ['SEG', 'TER', 'QUA', 'QUI', 'SEX', 'SAB', 'DOM']
if primeira_data:
    data_formatada = primeira_data.strftime("%d-%m-%y")
    dia_abrev = dias_semana_abrev[primeira_data.weekday()]
    nome_arquivo_saida = f"{data_formatada} {dia_abrev} (ROSOLEN).xlsx"
else:
    nome_arquivo_saida = "AGENDAS_SEPARADAS.xlsx"

ARQUIVO_SAIDA = os.path.join(SCRIPT_DIR, nome_arquivo_saida)

# === CRIA NOVA PASTA DE TRABALHO ===
wb = Workbook()
wb.remove(wb.active)  # remove a aba padrão "Sheet"

# === TÍTULOS PERSONALIZADOS PARA AS PLANILHAS ===
titulos_personalizados = {
    'CAMPINAS CENTRO': f'CAMPINAS CENTRO- {dias_campinas}',
    'UNICAMP': 'UNICAMP / BOLDRINI / CAISM / FUNDAÇÃO SINDROME DE DOWN',
    'PUCC': 'PUCC / HOSP. OURO VERDE  / HOSPITAL MARIO GATTI',
    'SAO PAULO': 'SÃO PAULO',
    'VIAGENS': 'VIAGENS',
    'CADEIRANTE': 'CADEIRANTE'
}

# === CORES PARA AS ABAS ===
cores_abas = {
    'CADEIRANTE': '00B0F0',      # Azul claro
    'CAMPINAS CENTRO': 'FFC000',  # Laranja
    'PUCC': '00B050',             # Verde
    'SAO PAULO': 'FF0000',        # Vermelho
    'UNICAMP': 'FFFF00',          # Amarelo
    'VIAGENS': 'C000C0',          # Roxo
    'DIALISA SUMARE': '92D050',   # Verde claro
    'CDR HORTOLANDIA': '00B0F0'   # Azul claro
}

# === AGRUPAMENTO POR "LINHA" ===
for linha_nome, grupo_linha in df.groupby('LINHA'):
    ws = wb.create_sheet(title=str(linha_nome).strip()[:30])  # limita nome a 30 chars
    
    # === COLORIR ABA ===
    nome_aba = str(linha_nome).strip().upper()
    cor_aba = cores_abas.get(nome_aba, 'FFFFFF')  # Branco se não encontrar
    ws.sheet_properties.tabColor = cor_aba
    
    # === ADICIONAR NOME PERSONALIZADO DA PLANILHA NA PRIMEIRA LINHA ===
    titulo_personalizado = titulos_personalizados.get(nome_aba, str(linha_nome))
    ws.append([titulo_personalizado])
    # Formatar o título (primeira linha)
    titulo_cell = ws.cell(row=1, column=1)
    titulo_cell.font = Font(size=14, bold=True, italic=True)
    titulo_cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Mesclar células do título em toda a largura
    colunas = list(df.columns)
    inicio = colunas.index("IDADE")
    fim = colunas.index("TRATAMENTO") + 1
    cabecalho = colunas[inicio:fim]
    num_colunas = len(cabecalho)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_colunas)
    
    # Ordena pelo horário (coluna 'HORARIO SAIDA')
    grupo_linha = grupo_linha.sort_values(by='HORARIO SAIDA')

    # Estilos para formatação
    fill_azul = PatternFill(start_color="87CEFA", end_color="87CEFA", fill_type="solid")
    fill_cinza_claro = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    font_branca_bold = Font(size=12, bold=True, color="000000", underline="single", italic=True)
    font_horario = Font(size=12, bold=True, italic=True)
    font_dados = Font(size=11, italic=True)
    alignment_center = Alignment(horizontal='center', vertical='center')
    border_bottom = Border(bottom=Side(style='medium'))
    # Bordas leves para todas as células
    border_thin = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # === ADICIONAR CABEÇALHO LOGO APÓS O TÍTULO ===
    ws.append(cabecalho)
    linha_cabecalho = ws.max_row
    
    # Formatar cabeçalho (azul, negrito, sublinhado)
    for col_idx, col_name in enumerate(cabecalho, start=1):
        cell = ws.cell(row=linha_cabecalho, column=col_idx)
        cell.fill = fill_azul
        cell.font = font_branca_bold
        cell.alignment = alignment_center
        cell.border = border_thin

    # Agrupamento por HORARIO SAIDA
    for horario, grupo_horario in grupo_linha.groupby('HORARIO SAIDA'):
        # === LINHA DO HORÁRIO ===
        # Formatar horário: se for datetime.time, converter para HH:MM, senão manter como string
        from datetime import time
        if isinstance(horario, time):
            horario_formatado = horario.strftime("%H:%M")
        elif pd.notna(horario):
            horario_formatado = str(horario)
        else:
            horario_formatado = ""
        
        ws.append([horario_formatado])
        linha_horario = ws.max_row  # Pegar a linha APÓS o append
        
        # Formatar e mesclar a célula do horário
        horario_cell = ws.cell(row=linha_horario, column=1)
        horario_cell.font = font_horario
        horario_cell.alignment = alignment_center
        horario_cell.border = border_thin
        horario_cell.fill = fill_cinza_claro
        ws.merge_cells(start_row=linha_horario, start_column=1, end_row=linha_horario, end_column=num_colunas)
        
        # === LINHAS DE DADOS ===
        linha_inicio_dados = ws.max_row + 1
        for _, linha in grupo_horario.iterrows():
            ws.append([linha[c] for c in cabecalho])
        linha_fim_dados = ws.max_row
        
        # Aplicar bordas, centralização e itálico em todas as células de dados
        for row_idx in range(linha_inicio_dados, linha_fim_dados + 1):
            for col_idx in range(1, num_colunas + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.border = border_thin
                cell.alignment = alignment_center
                cell.font = font_dados
                
                # Formatar coluna HORA CONSULTA como HH:MM
                nome_coluna = cabecalho[col_idx - 1] if col_idx <= len(cabecalho) else ""
                if nome_coluna == "HORA CONSULTA" and cell.value:
                    from datetime import time
                    if isinstance(cell.value, time):
                        cell.value = cell.value.strftime("%H:%M")
                    elif isinstance(cell.value, str) and cell.value.count(':') == 2:
                        # Se for string no formato HH:MM:SS, remover os segundos
                        partes = cell.value.split(':')
                        if len(partes) == 3:
                            cell.value = f"{partes[0]}:{partes[1]}"
        
        # Linha em branco entre blocos
        ws.append([])
    
    # === ADICIONAR LINHA DE TOTAL DE VAGAS ===
    from openpyxl.utils import get_column_letter
    
    # Encontrar índice da coluna VAGAS
    try:
        idx_vagas = cabecalho.index("VAGAS")
        coluna_vagas = idx_vagas + 1  # +1 porque colunas começam em 1
        letra_coluna_vagas = get_column_letter(coluna_vagas)
        
        # Adicionar linha em branco
        linha_atual = ws.max_row
        
        # Adicionar linha com Total Vagas (pulando 2 linhas)
        linha_total = linha_atual + 3
        # Definir intervalo da soma: da linha 3 (após cabeçalho) até a linha atual (antes das linhas em branco)
        linha_fim_soma = linha_atual
        
        ws.cell(row=linha_total, column=coluna_vagas - 1).value = "TOTAL VAGAS:"
        ws.cell(row=linha_total, column=coluna_vagas).value = f"=SUMIF({letra_coluna_vagas}3:{letra_coluna_vagas}{linha_fim_soma},\">0\")"
        
        # Formatar células do total
        cell_label = ws.cell(row=linha_total, column=coluna_vagas - 1)
        cell_label.font = Font(size=12, bold=True, italic=True)
        cell_label.alignment = Alignment(horizontal='right', vertical='center')
        
        cell_total = ws.cell(row=linha_total, column=coluna_vagas)
        cell_total.font = Font(size=12, bold=True, italic=True)
        cell_total.alignment = alignment_center
        cell_total.fill = fill_azul
        cell_total.border = border_thin
    except ValueError:
        # Coluna VAGAS não encontrada
        pass
    
    # === AUTO-AJUSTAR LARGURA DAS COLUNAS ===
    
    # Larguras mínimas e máximas para algumas colunas
    config_colunas = {
        'IDADE': {'min': 8, 'max': 8},  # Fixo
        'VAGAS': {'min': 8, 'max': 8},  # Fixo
        'NOME': {'min': 25, 'max': 50},
        'ENDERECO': {'min': 30, 'max': 50},
        'BAIRRO': {'min': 15, 'max': 30},
        'TELEFONE': {'min': 15, 'max': 25},
        'DESTINO': {'min': 35, 'max': 60},
        'HORA CONSULTA': {'min': 12, 'max': 15},
        'TRATAMENTO': {'min': 15, 'max': 30},
    }
    
    for col_idx in range(1, num_colunas + 1):
        column_letter = get_column_letter(col_idx)
        nome_coluna = cabecalho[col_idx - 1] if col_idx <= len(cabecalho) else ""
        
        # Auto-ajuste baseado no conteúdo
        max_length = 0
        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx):
            for cell in row:
                try:
                    if cell.value:
                        cell_length = len(str(cell.value))
                        if cell_length > max_length:
                            max_length = cell_length
                except:
                    pass
        
        # Adicionar margem
        adjusted_width = max_length + 2
        
        # Aplicar limites específicos da coluna ou padrão
        if nome_coluna in config_colunas:
            config = config_colunas[nome_coluna]
            final_width = max(min(adjusted_width, config['max']), config['min'])
        else:
            # Para colunas não especificadas
            final_width = max(min(adjusted_width, 50), 10)
        
        ws.column_dimensions[column_letter].width = final_width
    
    # === CONFIGURAÇÕES DE IMPRESSÃO ===
    # Orientação paisagem
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    
    # Ajustar para caber em 1 página de largura e altura ilimitada
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0  # 0 = sem limite de altura
    
    # Margens estreitas (em polegadas)
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.25
    ws.page_margins.header = 0.0
    ws.page_margins.footer = 0.0
    
    # Tamanho do papel A4
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    
    # Definir área de impressão para todas as células com conteúdo
    ws.print_area = f'A1:{get_column_letter(num_colunas)}{ws.max_row}'

# === SALVAR RESULTADO ===
wb.save(ARQUIVO_SAIDA)
print(f"✅ Planilha '{ARQUIVO_SAIDA}' gerada com sucesso!")
