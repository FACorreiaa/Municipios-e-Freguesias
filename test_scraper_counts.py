#!/usr/bin/env python3
"""
Test the updated complete_portugal_scraper.py to verify counts
"""

from complete_portugal_scraper import CompletePortugalScraper

scraper = CompletePortugalScraper()
data = scraper.get_all_municipalities_with_parishes()

# Count totals
total_distritos = len(data)
total_municipios = sum(len(municipios) for municipios in data.values())
total_freguesias = sum(
    len(freguesias)
    for municipios in data.values()
    for freguesias in municipios.values()
)

print("="*70)
print("COMPLETE_PORTUGAL_SCRAPER.PY - VERIFICATION")
print("="*70)
print(f"Distritos: {total_distritos}")
print(f"Municípios: {total_municipios}")
print(f"Freguesias: {total_freguesias}")
print()
print("Data source: CAOP2024.1 (official DGT data)")
print("Includes: All post-2013 consolidated names + 2024-2025 desegregations")
print("="*70)

# Show breakdown by region
print("\nBreakdown by region:")

# Identify island districts
acores_islands = ['Ilha Terceira', 'Ilha da Graciosa', 'Ilha das Flores',
                  'Ilha de Santa Maria', 'Ilha de São Jorge', 'Ilha de São Miguel',
                  'Ilha do Corvo', 'Ilha do Faial', 'Ilha do Pico']
madeira_islands = ['Ilha da Madeira', 'Ilha de Porto Santo']

continente_freguesias = sum(
    len(freguesias)
    for distrito, municipios in data.items()
    if distrito not in acores_islands + madeira_islands
    for freguesias in municipios.values()
)
acores_freguesias = sum(
    len(freguesias)
    for distrito, municipios in data.items()
    if distrito in acores_islands
    for freguesias in municipios.values()
)
madeira_freguesias = sum(
    len(freguesias)
    for distrito, municipios in data.items()
    if distrito in madeira_islands
    for freguesias in municipios.values()
)

print(f"  Continente: {continente_freguesias} freguesias")
print(f"  Açores: {acores_freguesias} freguesias")
print(f"  Madeira: {madeira_freguesias} freguesias")
print(f"  Total: {continente_freguesias + acores_freguesias + madeira_freguesias}")

# Compare with official target
print("\nComparison with official target:")
print(f"  Official 2013 consolidation: 3091 freguesias")
print(f"  CAOP2024.1 (with desegregations): {total_freguesias} freguesias")
print(f"  Difference: +{total_freguesias - 3091} (2024-2025 desegregations)")
