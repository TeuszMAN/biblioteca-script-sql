import pandas as pd
import os

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_ENTRADA = os.path.join(SCRIPT_DIR, "Teste - Agendas Central.xlsx")

# Ler a planilha sem header primeiro
df_temp = pd.read_excel(ARQUIVO_ENTRADA, sheet_name="AGENDA ROSOLEN", header=None)

# Encontrar a linha com os cabeçalhos reais (procurar por "LINHA")
header_row = None
for i in range(min(10, len(df_temp))):
    row_values = df_temp.iloc[i].tolist()
    if 'LINHA' in [str(v).strip() for v in row_values if pd.notna(v)]:
        header_row = i
        print(f"Header encontrado na linha {i}")
        break

# Ler novamente com o header correto
df = pd.read_excel(ARQUIVO_ENTRADA, sheet_name="AGENDA ROSOLEN", header=header_row)

print("\nColunas encontradas:")
for i, col in enumerate(df.columns):
    print(f"  {i}: '{col}'")

print(f"\nPrimeiras 5 linhas:")
print(df.head(10))

# Verificar colunas importantes
colunas_importantes = ['LINHA', 'HORARIO', 'HORARIO SAIDA', 'IDADE', 'TRATAMENTO']
print(f"\n--- Verificando colunas importantes ---")
for col in colunas_importantes:
    if col in df.columns:
        print(f"✅ '{col}' encontrada")
    else:
        print(f"❌ '{col}' NÃO encontrada")

