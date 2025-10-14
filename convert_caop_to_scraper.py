#!/usr/bin/env python3
"""
Convert CAOP2024 data to complete_portugal_scraper.py format
"""

import json

print("Reading CAOP2024 data...")
with open('caop2024_data.json', 'r', encoding='utf-8') as f:
    caop_data = json.load(f)

print(f"Loaded data for {len(caop_data)} districts")

# Read the current scraper to get the template
with open('complete_portugal_scraper.py', 'r', encoding='utf-8') as f:
    scraper_content = f.read()

# Find where the data structure starts and ends
start_marker = "    def get_all_municipalities_with_parishes(self) -> Dict[str, Dict]:"
end_marker = "    def normalize_name(self, name: str) -> str:"

start_idx = scraper_content.find(start_marker)
end_idx = scraper_content.find(end_marker)

if start_idx == -1 or end_idx == -1:
    print("ERROR: Could not find method boundaries")
    exit(1)

# Generate the new method content
new_method = "    def get_all_municipalities_with_parishes(self) -> dict:\n"
new_method += "        \"\"\"Returns complete structure with CAOP2024 official post-2013 names\"\"\"\n"
new_method += "        return "

# Format the CAOP data as Python dict
new_method += json.dumps(caop_data, ensure_ascii=False, indent=12)
new_method += "\n\n    "

# Construct the new file
new_scraper = (
    scraper_content[:start_idx] +
    new_method +
    scraper_content[end_idx:]
)

# Save the updated scraper
output_file = 'complete_portugal_scraper.py'
print(f"\nWriting updated scraper to {output_file}...")
with open(output_file, 'w', encoding='utf-8') as f:
    f.write(new_scraper)

# Count totals
total_municipios = sum(len(municipios) for municipios in caop_data.values())
total_freguesias = sum(
    len(freguesias)
    for municipios in caop_data.values()
    for freguesias in municipios.values()
)

print(f"\n✅ Updated complete_portugal_scraper.py")
print(f"   Distritos: {len(caop_data)}")
print(f"   Municípios: {total_municipios}")
print(f"   Freguesias: {total_freguesias}")
print("\nThis includes all CAOP2024.1 data with 2024-2025 desegregations")
