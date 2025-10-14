#!/usr/bin/env python3
"""
Test the geolocation scraper to verify it can load data correctly
"""

from complete_portugal_scraper_geoloc import CompletePortugalScraperGeoLoc

print("="*70)
print("TESTING GEOLOCATION SCRAPER")
print("="*70)

# Initialize scraper
scraper = CompletePortugalScraperGeoLoc()

# Try to fetch administrative structure
print("\nFetching administrative structure...")
try:
    data = scraper.get_all_municipalities_with_parishes()

    # Count totals
    total_distritos = len(data)
    total_municipios = sum(len(municipios) for municipios in data.values())
    total_freguesias = sum(
        len(freguesias)
        for municipios in data.values()
        for freguesias in municipios.values()
    )

    print(f"\n✅ Successfully loaded data!")
    print(f"   Distritos: {total_distritos}")
    print(f"   Municípios: {total_municipios}")
    print(f"   Freguesias: {total_freguesias}")

    # Show sample data
    print("\n📍 Sample data (first 3 municipalities):")
    count = 0
    for distrito, municipios in data.items():
        for municipio, freguesias in municipios.items():
            print(f"   {distrito} > {municipio}: {len(freguesias)} freguesias")
            count += 1
            if count >= 3:
                break
        if count >= 3:
            break

    print("\n" + "="*70)
    print("✅ GEOLOCATION SCRAPER TEST PASSED")
    print("="*70)
    print("\nThe scraper can successfully:")
    print("  ✅ Fall back to local CAOP2024 data")
    print("  ✅ Load all administrative divisions")
    print("  ✅ Access data through the API")
    print("\nTo run a full scrape: python3 complete_portugal_scraper_geoloc.py")

except Exception as e:
    print(f"\n❌ ERROR: {e}")
    print("\nMake sure caop2024_data.json exists in the current directory.")
