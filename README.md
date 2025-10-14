# Freguesias Scraper Documentation

## Overview
This scraper collects contact information for **all 3000+ Portuguese freguesias** (civil parishes).

## What It Collects

For each freguesia, the scraper attempts to find:

1. **Distrito** - District where the freguesia is located
2. **Município** - Municipality (concelho) where the freguesia belongs
3. **Freguesia** - Parish name
4. **Telefone** - General phone number
5. **Email** - General email address
6. **Contacto para Compras/Aprovisionamento** - Procurement/purchasing department contact
7. **Contacto para Segurança no Trabalho** - Workplace safety department contact
8. **Website** - Official website URL

## Dataset Coverage

The scraper includes the complete dataset of Portuguese administrative divisions:

- **20 Districts/Regions**: Including all 18 continental districts plus Açores and Madeira
- **~308 Municípios**: All Portuguese municipalities
- **~3000+ Freguesias**: All civil parishes in Portugal

### Included Regions:
- Continental: Aveiro, Beja, Braga, Bragança, Castelo Branco, Coimbra, Évora, Faro, Guarda, Leiria, Lisboa, Portalegre, Porto, Santarém, Setúbal, Viana do Castelo, Vila Real, Viseu
- Autonomous: Açores, Madeira

## Installation

### Prerequisites
- Python 3.7 or higher
- pip (Python package manager)

### Install Dependencies

```bash
pip install -r requirements.txt
```

This will install:
- `requests` - For HTTP requests
- `pandas` - For data manipulation and Excel export
- `beautifulsoup4` - For HTML parsing
- `openpyxl` - For Excel file handling
- `lxml` - For faster HTML parsing

## Usage

### Basic Usage

Simply run the script:

```bash
python3 freguesias_scraper.py
```

### Output

The scraper will:
1. Create `Freguesias.xlsx` with all collected data
2. Save progress every 50 freguesias to `freguesias_progress_N.xlsx` files
3. Log progress to console

### Expected Runtime

⚠️ **IMPORTANT**: This scraper will take **MANY HOURS** to complete (potentially 10-20+ hours)

- ~3000 freguesias × 2-3 seconds per freguesia = 6000-9000 seconds (~1.5-2.5 hours minimum)
- With website lookups and page scraping, expect much longer
- The scraper includes delays to be respectful to servers

## Features

### Progress Saving
- Automatically saves progress every 50 freguesias
- If interrupted (Ctrl+C), partial results are saved to `Freguesias_partial.xlsx`
- On error, saves to `Freguesias_error.xlsx`

### Respectful Scraping
- 2-second delay between freguesias
- 1-second delay between pages on the same site
- Proper User-Agent headers
- Timeout handling (15s main page, 10s contact pages)
- Maximum 3 contact pages per freguesia

### Error Handling
- Continues on individual failures
- Logs errors without stopping execution
- Saves partial results on interruption

### Website Discovery
The scraper tries multiple URL patterns for each freguesia:
- `https://www.jf-{freguesia}.pt`
- `https://jf-{freguesia}.pt`
- `https://www.{freguesia}.pt`
- `https://www.junta-{freguesia}.pt`
- `https://www.cm-{municipio}.pt/freguesias/{freguesia}`
- And more...

## Output Format

### Excel Structure

The output file `Freguesias.xlsx` contains a single sheet with these columns:

| Column | Description | Example |
|--------|-------------|---------|
| Distrito | District name | Aveiro |
| Município | Municipality name | Águeda |
| Freguesia | Parish name | Águeda e Borralha |
| Telefone | Phone number | 234 123 456 |
| Email | General email | geral@jf-agueda.pt |
| Contacto para Compras/Aprovisionamento | Procurement contact | Email: compras@jf.pt \| Tel: 234 123 457 |
| Contacto para Segurança no Trabalho | Safety contact | Email: seguranca@jf.pt \| Tel: 234 123 458 |
| Website | Official website | https://www.jf-agueda.pt |

## Troubleshooting

### No websites found
Many freguesias don't have dedicated websites. The scraper will continue and mark these with empty values.

### Timeouts
If you experience many timeouts, you may want to increase the timeout values in the code (lines with `timeout=` parameter).

### Memory issues
If processing all freguesias causes memory issues, you can modify the script to process one district at a time.

### Missing dependencies
```bash
pip install -r requirements.txt
```

## Customization

### Modify search keywords
Edit the `procurement_keywords` and `safety_keywords` lists in the `scrape_freguesia_contacts` method:

```python
procurement_keywords = ['compras', 'aprovisionamento', 'aquisições', 'contratos']
safety_keywords = ['segurança', 'trabalho', 'saúde ocupacional', 'higiene']
```

### Change progress save frequency
Modify line in `scrape_all_freguesias` method:
```python
if count % 50 == 0:  # Change 50 to desired frequency
    self.save_progress(count)
```

### Adjust delays
Modify the `time.sleep()` values:
```python
time.sleep(2)  # Delay between freguesias (in seconds)
```

## Notes

- Not all freguesias have websites
- Contact information may be incomplete or outdated
- Department-specific contacts are often not publicly available
- Results depend on website structure and availability
- Some freguesias share websites with their municipality

## License

This is a data collection tool for research and informational purposes.
Please respect website terms of service and robots.txt files.

## Created

This scraper was created to collect comprehensive contact information for all Portuguese freguesias with complete fields including procurement and safety contacts.

---

**Last Updated**: 2025-10-08
**Total Freguesias**: ~3000+
**Total Municípios**: ~308
**Coverage**: All Portuguese continental districts + Açores + Madeira
