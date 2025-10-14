
import pandas as pd

def debug_keys():
    freguesias_completa_path = "/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/freguesias_completa.xlsx"
    freguesias_path = "/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/Freguesias.xlsx"

    try:
        # Read the Excel files
        df_completa = pd.read_excel(freguesias_completa_path)
        df_freguesias = pd.read_excel(freguesias_path)

        # Normalize 'Distrito' column
        df_completa['Distrito'] = df_completa['Distrito'].str.replace('Distrito ', '').str.strip()

        # Normalize the key columns (strip whitespace and convert to lowercase for robust matching)
        for col in ['Distrito', 'Município', 'Freguesia']:
            df_completa[col] = df_completa[col].str.strip().str.lower()
            df_freguesias[col] = df_freguesias[col].str.strip().str.lower()

        # Create unique keys
        df_completa['unique_key'] = df_completa['Distrito'] + '_' + df_completa['Município'] + '_' + df_completa['Freguesia']
        df_freguesias['unique_key'] = df_freguesias['Distrito'] + '_' + df_freguesias['Município'] + '_' + df_freguesias['Freguesia']

        print("--- Unique keys from df_completa ---")
        print(df_completa['unique_key'].head())

        print("\n--- Unique keys from df_freguesias ---")
        print(df_freguesias['unique_key'].head())
        
        # Check for duplicates in df_freguesias
        duplicates = df_freguesias[df_freguesias.duplicated(['Distrito', 'Município', 'Freguesia'], keep=False)]
        if not duplicates.empty:
            print("\n--- Duplicates found in df_freguesias ---")
            print(duplicates)


    except Exception as e:
        print(f"An error occurred: {e}")

if __name__ == "__main__":
    debug_keys()
