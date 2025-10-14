#!/usr/bin/env python3
"""
Script to add missing municipalities and freguesias to Freguesias.xlsx
Adds 6 municipalities with 57 freguesias total
"""

import pandas as pd
from datetime import datetime

# Missing municipalities data
missing_data = {
    'Guarda': {
        'Mêda': [
            'Aveloso',
            'Barreira',
            'Coriscada',
            'Longroiva',
            'Marialva',
            'Mêda, Outeiro de Gatos e Fonte Longa',
            'Poço do Canto',
            'Prova e Casteição',
            'Rabaçal',
            'Ranhados',
            'Vale Flor, Carvalhal e Pai Penela'
        ]
    },
    'Santarém': {
        'Ourém': [
            'Alburitel',
            'Atouguia',
            'Caxarias',
            'Espite',
            'Fátima',
            'Freixianda, Ribeira do Fárrio e Formigais',
            'Gondemaria e Olival',
            'Matas e Cercal',
            'Nossa Senhora da Piedade',
            'Nossa Senhora das Misericórdias',
            'Rio de Couros e Casal dos Bernardos',
            'Seiça',
            'Urqueira'
        ]
    },
    'Setúbal': {
        'Sines': [
            'Porto Covo',
            'Sines'
        ]
    },
    'Viana do Castelo': {
        'Vila Nova de Cerveira': [
            'Campos e Vila Meã',
            'Candemil e Gondar',
            'Cornes',
            'Covas',
            'Gondarém',
            'Loivo',
            'Mentrestido',
            'Reboreda e Nogueira',
            'Sapardos',
            'Sopo',
            'Vila Nova de Cerveira e Lovelhe'
        ]
    },
    'Açores': {
        'Praia da Vitória': [
            'Agualva',
            'Biscoitos',
            'Cabo da Praia',
            'Fonte do Bastardo',
            'Fontinhas',
            'Lajes',
            'Porto Martins',
            'Praia da Vitória',
            'Quatro Ribeiras',
            'São Brás',
            'Vila Nova'
        ]
    },
    'Viseu': {
        'Vouzela': [
            'Alcofra',
            'Cambra e Carvalhal de Vermilhas',
            'Campia',
            'Fataunços e Figueiredo das Donas',
            'Fornelo do Monte',
            'Queirã',
            'São Miguel do Mato',
            'Ventosa',
            'Vouzela e Paços de Vilharigues'
        ]
    }
}

def main():
    # Read existing data
    print("Reading existing Freguesias.xlsx...")
    existing_df = pd.read_excel('Freguesias.xlsx')

    print(f"Current data: {len(existing_df)} rows, {existing_df['Município'].nunique()} municipalities")

    # Prepare new rows
    new_rows = []

    for distrito, municipios in missing_data.items():
        for municipio, freguesias in municipios.items():
            for freguesia in freguesias:
                new_rows.append({
                    'Distrito': distrito,
                    'Município': municipio,
                    'Freguesia': freguesia,
                    'Telefone': None,
                    'Email': None,
                    'Contacto para Compras/Aprovisionamento': None,
                    'Contacto para Segurança no Trabalho': None,
                    'Website': None
                })

    # Create DataFrame from new rows
    new_df = pd.DataFrame(new_rows)

    print(f"\nAdding {len(new_rows)} new freguesias from 6 municipalities:")
    for distrito, municipios in missing_data.items():
        for municipio, freguesias in municipios.items():
            print(f"  {distrito} > {municipio}: {len(freguesias)} freguesias")

    # Combine with existing data
    combined_df = pd.concat([existing_df, new_df], ignore_index=True)

    # Sort by Distrito, Município, Freguesia
    combined_df = combined_df.sort_values(['Distrito', 'Município', 'Freguesia'])

    # Save to new file
    output_file = 'Freguesias_updated.xlsx'
    print(f"\nSaving to {output_file}...")
    combined_df.to_excel(output_file, index=False)

    print(f"\nCompleted!")
    print(f"  Total rows: {len(combined_df)}")
    print(f"  Unique municipalities: {combined_df['Município'].nunique()}")
    print(f"  Unique freguesias: {combined_df['Freguesia'].nunique()}")

    # Show summary
    print(f"\nBefore: {existing_df['Município'].nunique()} municipalities, {existing_df['Freguesia'].nunique()} unique freguesias")
    print(f"After:  {combined_df['Município'].nunique()} municipalities, {combined_df['Freguesia'].nunique()} unique freguesias")
    print(f"Added:  {combined_df['Município'].nunique() - existing_df['Município'].nunique()} municipalities, {combined_df['Freguesia'].nunique() - existing_df['Freguesia'].nunique()} unique freguesias")

if __name__ == '__main__':
    main()
