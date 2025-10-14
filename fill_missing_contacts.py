import pandas as pd
import re

def fill_missing_contacts():
    freguesias_completa_path = "/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/freguesias_completa.xlsx"
    freguesias_path = "/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/Freguesias.xlsx"

    try:
        # Read the Excel files
        df_completa = pd.read_excel(freguesias_completa_path)
        df_freguesias = pd.read_excel(freguesias_path)

        # Normalize 'Distrito' column
        df_completa['Distrito'] = df_completa['Distrito'].str.replace('Distrito ', '').str.strip()

        # Normalize 'Freguesia' column by removing text in parentheses
        df_completa['Freguesia'] = df_completa['Freguesia'].str.replace(r'\s*\([^)]*\)', '', regex=True).str.strip()

        # Normalize the key columns (strip whitespace and convert to lowercase for robust matching)
        for col in ['Distrito', 'Município', 'Freguesia']:
            df_completa[col] = df_completa[col].str.strip().str.lower()
            df_freguesias[col] = df_freguesias[col].str.strip().str.lower()

        # Drop the existing contact columns from df_completa to avoid conflicts
        df_completa = df_completa.drop(columns=['Contacto para Compras/Aprovisionamento', 'Contacto para Segurança no Trabalho'], errors='ignore')

        # Merge the dataframes
        df_merged = pd.merge(
            df_completa,
            df_freguesias[['Distrito', 'Município', 'Freguesia', 'Contacto para Compras/Aprovisionamento', 'Contacto para Segurança no Trabalho']],
            on=['Distrito', 'Município', 'Freguesia'],
            how='left'
        )

        # Save the updated dataframe to a new Excel file
        df_merged.to_excel("/Users/fernandocorreia/Documents/Projects/Municipios-e-Freguesias/Final Resume/freguesias_completa_updated.xlsx", index=False)
        print("Successfully updated 'freguesias_completa.xlsx'. The result is saved in 'freguesias_completa_updated.xlsx'")
        
        # Check how many rows have missing data after the merge
        missing_data_count = df_merged['Contacto para Compras/Aprovisionamento'].isnull().sum()
        print(f"\nNumber of rows with missing 'Contacto para Compras/Aprovisionamento' after merge: {missing_data_count}")
        
        total_rows = len(df_merged)
        print(f"Total rows: {total_rows}")


    except Exception as e:
        print(f"An error occurred: {e}")

if __name__ == "__main__":
    fill_missing_contacts()