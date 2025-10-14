#!/usr/bin/env python3
"""
Extract freguesia data from CAOP2024 GeoPackage files
Organizes data by District > Municipality > Freguesias
"""

import geopandas as gpd
import json
from collections import defaultdict

print("="*70)
print("EXTRACTING CAOP2024 DATA - OFFICIAL POST-2013 NAMES")
print("="*70)

# Load all data
print("\nLoading data...")
gdf_cont = gpd.read_file("Continente_CAOP2024_1.gpkg", layer="cont_freguesias")
gdf_acores1 = gpd.read_file("ArqAcores_GCentral_GOriental_CAOP2024_1.gpkg", layer="raa_cen_ori_freguesias")
gdf_acores2 = gpd.read_file("ArqAcores_GOcidental_CAOP2024_1.gpkg", layer="raa_oci_freguesias")
gdf_madeira = gpd.read_file("ArqMadeira_CAOP2024_1.gpkg", layer="ram_freguesias")

# Convert to regular DataFrames (drop geometry) and combine
import pandas as pd
df_cont = pd.DataFrame(gdf_cont.drop(columns='geometry'))
df_acores1 = pd.DataFrame(gdf_acores1.drop(columns='geometry'))
df_acores2 = pd.DataFrame(gdf_acores2.drop(columns='geometry'))
df_madeira = pd.DataFrame(gdf_madeira.drop(columns='geometry'))

all_data = pd.concat([df_cont, df_acores1, df_acores2, df_madeira], ignore_index=True)

print(f"Total freguesias loaded: {len(all_data)}")

# Organize by District > Municipality > Freguesias
data_structure = defaultdict(lambda: defaultdict(list))

for idx, row in all_data.iterrows():
    distrito = row['distrito_ilha']
    municipio = row['municipio']
    freguesia = row['freguesia']

    data_structure[distrito][municipio].append(freguesia)

# Sort everything
for distrito in data_structure:
    for municipio in data_structure[distrito]:
        data_structure[distrito][municipio].sort()

# Convert to regular dict
final_data = {k: dict(v) for k, v in sorted(data_structure.items())}

# Count totals
total_distritos = len(final_data)
total_municipios = sum(len(municipios) for municipios in final_data.values())
total_freguesias = sum(len(freguesias) for municipios in final_data.values() for freguesias in municipios.values())

print("\n" + "="*70)
print("EXTRACTION COMPLETE")
print("="*70)
print(f"Distritos: {total_distritos}")
print(f"Municípios: {total_municipios}")
print(f"Freguesias: {total_freguesias}")

# Save to JSON for inspection
with open('caop2024_data.json', 'w', encoding='utf-8') as f:
    json.dump(final_data, f, ensure_ascii=False, indent=2)

print("\n✅ Data saved to caop2024_data.json")

# Show sample
print("\nSample - First 3 municipalities:")
count = 0
for distrito, municipios in final_data.items():
    for municipio, freguesias in municipios.items():
        print(f"\n{distrito} > {municipio} ({len(freguesias)} freguesias):")
        for f in freguesias[:3]:
            print(f"  - {f}")
        if len(freguesias) > 3:
            print(f"  ... and {len(freguesias) - 3} more")
        count += 1
        if count >= 3:
            break
    if count >= 3:
        break

print("\n" + "="*70)
