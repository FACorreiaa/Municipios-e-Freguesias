
import pandas as pd

try:
    # Read the downloaded Excel file
    df = pd.read_excel("contactos_freguesias.xlsx")

    # Select and rename columns as requested
    df_freguesias = df[['MUNICÍPIO', 'NOME', 'TELEFONE', 'EMAIL']].copy()
    df_freguesias.rename(columns={
        'MUNICÍPIO': 'Municipio',
        'NOME': 'Freguesia',
        'TELEFONE': 'Telefone',
        'EMAIL': 'Email'
    }, inplace=True)

    # Add the requested empty columns
    df_freguesias['Contacto para Compras/Aprovisionamento'] = ''
    df_freguesias['Contacto para Segurança no Trabalho'] = ''

    # Save to a new Excel file
    df_freguesias.to_excel("Freguesias.xlsx", index=False)

    print("Successfully created Freguesias.xlsx")

except FileNotFoundError:
    print("Error: 'contactos_freguesias.xlsx' not found. Please make sure the file is in the correct directory.")
except Exception as e:
    print(f"An error occurred: {e}")
