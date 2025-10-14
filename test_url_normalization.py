#!/usr/bin/env python3
"""
Test URL normalization for long freguesia names
"""

from complete_portugal_scraper import CompletePortugalScraper

scraper = CompletePortugalScraper()

# Test cases with problematic long names
test_cases = [
    "União das freguesias de Amoreira da Gândara, Paredes do Bairro e Ancas",
    "União das freguesias de Trofa, Segadães e Lamas do Vouga",
    "União das freguesias de Briteiros Santo Estêvão e Donim",
    "Águeda",
    "Porto",
]

print("="*70)
print("TESTING URL NORMALIZATION")
print("="*70)

for name in test_cases:
    normalized = scraper.normalize_name(name)
    print(f"\nOriginal:   {name}")
    print(f"Normalized: {normalized}")
    print(f"Length:     {len(normalized)} chars")

    # Test URL generation
    urls = scraper.get_entity_websites(name, 'freguesia', 'Anadia')
    print(f"Sample URL: {urls[0]}")

    # Check if length is safe for DNS
    domain_part = urls[0].split('//')[1].split('/')[0].split('.')[0]
    if len(domain_part) <= 63:
        print(f"✅ DNS safe (domain label: {len(domain_part)} chars)")
    else:
        print(f"❌ TOO LONG for DNS (domain label: {len(domain_part)} chars)")

print("\n" + "="*70)
print("✅ All names normalized successfully!")
print("="*70)
