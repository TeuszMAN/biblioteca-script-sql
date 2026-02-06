import pandas as pd

arquivo = "/workspaces/biblioteca-script-sql/gerar planilha/Teste - Agendas Central.xlsx"

# Listar todas as abas
xls = pd.ExcelFile(arquivo)
print("Abas disponíveis:")
for aba in xls.sheet_names:
    print(f"  - {aba}")

    # Verificar colunas da aba AGENDA ROSOLEN
    print("\n" + "="*50)
    print("Analisando aba: AGENDA ROSOLEN")
    print("="*50)

    df = pd.read_excel(arquivo, sheet_name="AGENDA ROSOLEN")
    print(f"\nColunas encontradas:")
    for i, col in enumerate(df.columns):
        print(f"  {i}: '{col}'")

        print(f"\nPrimeiras 5 linhas:")
        print(df.head())

        print(f"\nDimensões: {df.shape}")
        