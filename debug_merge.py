
import pandas as pd

def debug_merge():
    freguesias_completa_path = "/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/freguesias_completa.xlsx"
    freguesias_path = "/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/Freguesias.xlsx"

    try:
        # Read the Excel files
        df_completa = pd.read_excel(freguesias_completa_path)
        df_freguesias = pd.read_excel(freguesias_path)

        print("--- df_completa info ---")
        df_completa.info()
        print("\n--- df_completa head ---")
        print(df_completa.head())

        print("\n--- df_freguesias info ---")
        df_freguesias.info()
        print("\n--- df_freguesias head ---")
        print(df_freguesias.head())

        # Clean the key columns
        for col in ['Distrito', 'Município', 'Freguesia']:
            df_completa[col] = df_completa[col].str.strip()
            df_freguesias[col] = df_freguesias[col].str.strip()

        # Attempt the merge again
        df_merged = pd.merge(
            df_completa,
            df_freguesias[['Distrito', 'Município', 'Freguesia', 'Contacto para Compras/Aprovisionamento', 'Contacto para Segurança no Trabalho']],
            on=['Distrito', 'Município', 'Freguesia'],
            how='left'
        )

        print("\n--- df_merged info ---")
        df_merged.info()
        print("\n--- df_merged head ---")
        print(df_merged.head())

        # Check how many rows have missing data after the merge
        missing_data_count = df_merged['Contacto para Compras/Aprovisionamento'].isnull().sum()
        print(f"\nNumber of rows with missing 'Contacto para Compras/Aprovisionamento' after merge: {missing_data_count}")
        
        total_rows = len(df_merged)
        print(f"Total rows: {total_rows}")


    except Exception as e:
        print(f"An error occurred: {e}")

if __name__ == "__main__":
    debug_merge()
