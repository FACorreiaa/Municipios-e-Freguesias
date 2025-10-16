
import pandas as pd
import os
from unidecode import unidecode

def normalize_text(text):
    if not isinstance(text, str):
        return ''
    return unidecode(text).lower().strip()

def clean_zona_geografica(zona):
    if isinstance(zona, str):
        return zona.lstrip('0123456789. ').strip()
    return zona

def main():
    # --- File Paths ---
    freguesias_path = os.path.join('Final Resume', 'freguesias_com_pletas.xlsx')
    population_path = os.path.join('Final Resume', 'Q101.xlsx')
    output_path = os.path.join('Final Resume', 'freguesias_com_populacao.xlsx')
    debug_path = 'debug_ine_data.csv' # <-- Debug file

    # --- Load Population Data ---
    try:
        df_pop = pd.read_excel(population_path, header=None, skiprows=9)
    except FileNotFoundError:
        print(f"Erro: Ficheiro não encontrado em '{population_path}'")
        return

    df_pop = df_pop.iloc[:, [1, 2]]
    df_pop.columns = ['Zona Geografica', 'Populacao Residente']

    # --- Clean and Normalize Population Data ---
    df_pop.dropna(subset=['Zona Geografica'], inplace=True)
    df_pop = df_pop[~df_pop['Zona Geografica'].astype(str).str.contains('Total|Continente|Região|País|Distrito', na=False, case=False)]
    df_pop['Zona Geografica Limpa'] = df_pop['Zona Geografica'].apply(clean_zona_geografica)
    df_pop['join_key'] = df_pop['Zona Geografica Limpa'].apply(normalize_text)
    df_pop = df_pop[df_pop['join_key'] != '']
    
    # --- Save Debug File ---
    df_pop.to_csv(debug_path, index=False)
    print(f"Ficheiro de depuração guardado em: '{debug_path}'")
    
    # --- Load Freguesias Data ---
    try:
        df_freguesias = pd.read_excel(freguesias_path)
    except FileNotFoundError:
        print(f"Erro: Ficheiro não encontrado em '{freguesias_path}'")
        # Since we are debugging the population file, we can stop here.
        return

    df_freguesias['join_key'] = df_freguesias['Freguesia'].apply(normalize_text)

    # --- Merge Data ---
    df_merged = pd.merge(
        df_freguesias,
        df_pop[['join_key', 'Populacao Residente']],
        on='join_key',
        how='left'
    )
    df_merged.drop(columns=['join_key'], inplace=True)
    df_merged.to_excel(output_path, index=False)

    print(f"Processamento concluído. Os dados foram guardados em '{output_path}'")
    
    num_matched = df_merged['Populacao Residente'].notna().sum()
    total_freguesias = len(df_freguesias)
    print(f"Verificação: {num_matched} de {total_freguesias} freguesias foram correspondidas com sucesso.")

if __name__ == '__main__':
    main()
