#!/usr/bin/env python3
"""
Portuguese Municipalities Contact Information Scraper

This script fetches contact information for all Portuguese municipalities including:
- General phone and email
- Procurement/Purchasing department contacts  
- Workplace Safety department contacts

Outputs to Excel file with proper formatting.
"""

import requests
import pandas as pd
from bs4 import BeautifulSoup
import time
import re
from urllib.parse import urljoin, urlparse
import logging
from typing import Dict, List, Optional
import json

# Set up logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class MunicipalityContactScraper:
    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Language': 'pt-PT,pt;q=0.9,en;q=0.8',
            'Accept-Encoding': 'gzip, deflate',
            'Connection': 'keep-alive',
            'Upgrade-Insecure-Requests': '1'
        })
        self.results = []
        self.dgal_contacts = {}
        
    def get_all_municipalities(self) -> List[str]:
        """Complete list of all 308 Portuguese municipalities"""
        return [
            # Aveiro District
            'Águeda', 'Albergaria-a-Velha', 'Anadia', 'Arouca', 'Aveiro', 'Castelo de Paiva',
            'Espinho', 'Estarreja', 'Ílhavo', 'Mealhada', 'Murtosa', 'Oliveira de Azeméis',
            'Oliveira do Bairro', 'Ovar', 'Santa Maria da Feira', 'São João da Madeira',
            'Sever do Vouga', 'Vagos', 'Vale de Cambra',
            
            # Beja District
            'Aljustrel', 'Almodôvar', 'Alvito', 'Barrancos', 'Beja', 'Castro Verde', 'Cuba',
            'Ferreira do Alentejo', 'Mértola', 'Moura', 'Odemira', 'Ourique', 'Serpa', 'Vidigueira',
            
            # Braga District
            'Amares', 'Barcelos', 'Braga', 'Cabeceiras de Basto', 'Celorico de Basto', 'Esposende',
            'Fafe', 'Guimarães', 'Póvoa de Lanhoso', 'Terras de Bouro', 'Vieira do Minho',
            'Vila Nova de Famalicão', 'Vila Verde', 'Vizela',
            
            # Bragança District
            'Alfândega da Fé', 'Bragança', 'Carrazeda de Ansiães', 'Freixo de Espada à Cinta',
            'Macedo de Cavaleiros', 'Miranda do Douro', 'Mirandela', 'Mogadouro',
            'Torre de Moncorvo', 'Vila Flor', 'Vimioso', 'Vinhais',
            
            # Castelo Branco District
            'Belmonte', 'Castelo Branco', 'Covilhã', 'Fundão', 'Idanha-a-Nova', 'Oleiros',
            'Penamacor', 'Proença-a-Nova', 'Sertã', 'Vila de Rei', 'Vila Velha de Ródão',
            
            # Coimbra District
            'Arganil', 'Cantanhede', 'Coimbra', 'Condeixa-a-Nova', 'Figueira da Foz', 'Góis',
            'Lousã', 'Mira', 'Miranda do Corvo', 'Montemor-o-Velho', 'Oliveira do Hospital',
            'Pampilhosa da Serra', 'Penacova', 'Penela', 'Soure', 'Tábua', 'Vila Nova de Poiares',
            
            # Évora District
            'Alandroal', 'Arraiolos', 'Borba', 'Estremoz', 'Évora', 'Montemor-o-Novo', 'Mora',
            'Mourão', 'Portel', 'Redondo', 'Reguengos de Monsaraz', 'Vendas Novas',
            'Viana do Alentejo', 'Vila Viçosa',
            
            # Faro District
            'Albufeira', 'Alcoutim', 'Aljezur', 'Castro Marim', 'Faro', 'Lagoa', 'Lagos',
            'Loulé', 'Monchique', 'Olhão', 'Portimão', 'São Brás de Alportel', 'Silves',
            'Tavira', 'Vila do Bispo', 'Vila Real de Santo António',
            
            # Guarda District
            'Aguiar da Beira', 'Almeida', 'Celorico da Beira', 'Figueira de Castelo Rodrigo',
            'Fornos de Algodres', 'Gouveia', 'Guarda', 'Manteigas', 'Mêda', 'Pinhel',
            'Sabugal', 'Seia', 'Trancoso', 'Vila Nova de Foz Côa',
            
            # Leiria District
            'Alcobaça', 'Alvaiázere', 'Ansião', 'Batalha', 'Bombarral', 'Caldas da Rainha',
            'Castanheira de Pêra', 'Figueiró dos Vinhos', 'Leiria', 'Marinha Grande', 'Nazaré',
            'Óbidos', 'Pedrógão Grande', 'Peniche', 'Pombal', 'Porto de Mós',
            
            # Lisboa District
            'Alenquer', 'Amadora', 'Arruda dos Vinhos', 'Azambuja', 'Cadaval', 'Cascais',
            'Lisboa', 'Loures', 'Lourinhã', 'Mafra', 'Odivelas', 'Oeiras', 'Sintra',
            'Sobral de Monte Agraço', 'Torres Vedras', 'Vila Franca de Xira',
            
            # Portalegre District
            'Alter do Chão', 'Arronches', 'Avis', 'Campo Maior', 'Castelo de Vide', 'Crato',
            'Elvas', 'Fronteira', 'Gavião', 'Marvão', 'Monforte', 'Nisa', 'Ponte de Sor',
            'Portalegre', 'Sousel',
            
            # Porto District
            'Amarante', 'Baião', 'Felgueiras', 'Gondomar', 'Lousada', 'Maia',
            'Marco de Canaveses', 'Matosinhos', 'Paços de Ferreira', 'Paredes', 'Penafiel',
            'Porto', 'Póvoa de Varzim', 'Santo Tirso', 'Valongo', 'Vila do Conde',
            'Vila Nova de Gaia', 'Trofa',
            
            # Santarém District
            'Abrantes', 'Alcanena', 'Almeirim', 'Alpiarça', 'Benavente', 'Cartaxo', 'Chamusca',
            'Constância', 'Coruche', 'Entroncamento', 'Ferreira do Zêzere', 'Golegã', 'Mação',
            'Rio Maior', 'Salvaterra de Magos', 'Santarém', 'Sardoal', 'Tomar', 'Torres Novas',
            'Vila Nova da Barquinha', 'Ourém',
            
            # Setúbal District
            'Alcácer do Sal', 'Alcochete', 'Almada', 'Barreiro', 'Grândola', 'Moita', 'Montijo',
            'Palmela', 'Santiago do Cacém', 'Seixal', 'Sesimbra', 'Setúbal', 'Sines',
            
            # Viana do Castelo District
            'Arcos de Valdevez', 'Caminha', 'Melgaço', 'Monção', 'Paredes de Coura',
            'Ponte da Barca', 'Ponte de Lima', 'Valença', 'Viana do Castelo', 'Vila Nova de Cerveira',
            
            # Vila Real District
            'Alijó', 'Boticas', 'Chaves', 'Mesão Frio', 'Mondim de Basto', 'Montalegre',
            'Murça', 'Peso da Régua', 'Ribeira de Pena', 'Sabrosa', 'Santa Marta de Penaguião',
            'Valpaços', 'Vila Pouca de Aguiar', 'Vila Real',
            
            # Viseu District
            'Armamar', 'Carregal do Sal', 'Castro Daire', 'Cinfães', 'Lamego', 'Mangualde',
            'Moimenta da Beira', 'Mortágua', 'Nelas', 'Oliveira de Frades', 'Penalva do Castelo',
            'Penedono', 'Resende', 'Santa Comba Dão', 'São João da Pesqueira', 'São Pedro do Sul',
            'Sátão', 'Sernancelhe', 'Tabuaço', 'Tarouca', 'Tondela', 'Vila Nova de Paiva',
            'Viseu', 'Vouzela',
            
            # Região Autónoma dos Açores
            'Angra do Heroísmo', 'Calheta (Açores)', 'Corvo', 'Horta', 'Lagoa (Açores)',
            'Lajes das Flores', 'Lajes do Pico', 'Madalena', 'Nordeste', 'Ponta Delgada',
            'Povoação', 'Praia da Vitória', 'Ribeira Grande', 'Santa Cruz da Graciosa',
            'Santa Cruz das Flores', 'São Roque do Pico', 'Velas', 'Vila do Porto',
            
            # Região Autónoma da Madeira
            'Calheta (Madeira)', 'Câmara de Lobos', 'Funchal', 'Machico', 'Ponta do Sol',
            'Porto Moniz', 'Porto Santo', 'Ribeira Brava', 'Santa Cruz (Madeira)', 'Santana',
            'São Vicente'
        ]
    
    def normalize_municipality_name(self, name: str) -> str:
        """Normalize municipality name for URL generation"""
        # Portuguese character replacements
        replacements = {
            'ã': 'a', 'á': 'a', 'à': 'a', 'â': 'a',
            'é': 'e', 'ê': 'e',
            'í': 'i', 'î': 'i',
            'ó': 'o', 'ô': 'o', 'õ': 'o',
            'ú': 'u', 'û': 'u',
            'ç': 'c',
            'ñ': 'n'
        }
        
        normalized = name.lower()
        for old, new in replacements.items():
            normalized = normalized.replace(old, new)
        
        # Remove special characters and replace spaces with hyphens
        normalized = re.sub(r'[^\w\s-]', '', normalized)
        normalized = re.sub(r'\s+', '-', normalized)
        
        return normalized
    
    def get_municipality_websites(self, municipality_name: str) -> List[str]:
        """Generate possible URLs for municipality website"""
        normalized = self.normalize_municipality_name(municipality_name)
        
        possible_urls = [
            f"https://www.cm-{normalized}.pt",
            f"https://cm-{normalized}.pt",
            f"https://www.{normalized}.pt",
            f"https://www.municipio-{normalized}.pt",
            f"https://municipio-{normalized}.pt",
            f"https://www.camara-{normalized}.pt",
            f"https://camara-{normalized}.pt"
        ]
        
        return possible_urls
    
    def test_website_url(self, url: str) -> bool:
        """Test if a website URL is accessible"""
        try:
            response = self.session.head(url, timeout=10, allow_redirects=True)
            return response.status_code == 200
        except requests.RequestException:
            return False
    
    def find_municipality_website(self, municipality_name: str) -> Optional[str]:
        """Find the correct website URL for a municipality"""
        possible_urls = self.get_municipality_websites(municipality_name)
        
        for url in possible_urls:
            if self.test_website_url(url):
                logger.info(f"Found website for {municipality_name}: {url}")
                return url
        
        logger.warning(f"Could not find website for {municipality_name}")
        return None
    
    def extract_emails(self, text: str) -> List[str]:
        """Extract email addresses from text"""
        email_pattern = r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b'
        emails = re.findall(email_pattern, text)
        
        # Filter out common non-contact emails
        filtered_emails = []
        skip_patterns = ['noreply', 'no-reply', 'webmaster', 'admin', 'postmaster']
        
        for email in emails:
            if not any(pattern in email.lower() for pattern in skip_patterns):
                filtered_emails.append(email)
        
        return list(set(filtered_emails))
    
    def extract_phones(self, text: str) -> List[str]:
        """Extract Portuguese phone numbers from text"""
        # Portuguese phone number patterns
        phone_patterns = [
            r'\+351\s*\d{3}\s*\d{3}\s*\d{3}',  # +351 253 123 456
            r'\b\d{3}\s*\d{3}\s*\d{3}\b',      # 253 123 456
            r'\b\d{9}\b',                       # 253123456
            r'\(\+351\)\s*\d{3}\s*\d{3}\s*\d{3}', # (+351) 253 123 456
        ]
        
        phones = []
        for pattern in phone_patterns:
            matches = re.findall(pattern, text)
            phones.extend(matches)
        
        # Clean and normalize phone numbers
        cleaned_phones = []
        for phone in phones:
            cleaned = re.sub(r'\s+', ' ', phone.strip())
            if len(re.sub(r'[^\d]', '', cleaned)) == 9 or '+351' in cleaned:
                cleaned_phones.append(cleaned)
        
        return list(set(cleaned_phones))
    
    def find_contact_pages(self, soup: BeautifulSoup, base_url: str) -> List[str]:
        """Find contact-related pages on the website"""
        contact_keywords = [
            'contacto', 'contactos', 'contact', 'telefone', 'email', 
            'morada', 'endereço', 'address', 'contacts'
        ]
        
        contact_urls = []
        for link in soup.find_all('a', href=True):
            href = link['href'].lower()
            text = link.get_text().lower()
            
            if any(keyword in href or keyword in text for keyword in contact_keywords):
                full_url = urljoin(base_url, link['href'])
                contact_urls.append(full_url)
        
        return list(set(contact_urls))
    
    def find_department_contacts(self, text: str, department_keywords: List[str]) -> Dict[str, List[str]]:
        """Find contact information for specific departments"""
        lines = text.split('\n')
        result = {'emails': [], 'phones': []}
        
        for i, line in enumerate(lines):
            if any(keyword.lower() in line.lower() for keyword in department_keywords):
                # Get context around the matching line
                start_idx = max(0, i - 5)
                end_idx = min(len(lines), i + 6)
                context_lines = lines[start_idx:end_idx]
                context_text = ' '.join(context_lines)
                
                # Extract contacts from context
                emails = self.extract_emails(context_text)
                phones = self.extract_phones(context_text)
                
                result['emails'].extend(emails)
                result['phones'].extend(phones)
        
        # Remove duplicates
        result['emails'] = list(set(result['emails']))
        result['phones'] = list(set(result['phones']))
        
        return result
    
    def scrape_municipality_contacts(self, municipality_name: str) -> Dict:
        """Main method to scrape contact information for a municipality"""
        website_url = self.find_municipality_website(municipality_name)
        
        result = {
            'municipality': municipality_name,
            'website': website_url,
            'general_emails': [],
            'general_phones': [],
            'procurement_contacts': {'emails': [], 'phones': []},
            'safety_contacts': {'emails': [], 'phones': []}
        }
        
        if not website_url:
            return result
        
        try:
            # Get main page
            response = self.session.get(website_url, timeout=15)
            if response.status_code != 200:
                return result
            
            soup = BeautifulSoup(response.content, 'html.parser')
            main_text = soup.get_text()
            
            # Extract general contacts from main page
            result['general_emails'] = self.extract_emails(main_text)
            result['general_phones'] = self.extract_phones(main_text)
            
            # Find and scrape contact pages
            contact_pages = self.find_contact_pages(soup, website_url)
            
            for contact_url in contact_pages[:5]:  # Limit to 5 contact pages
                try:
                    time.sleep(1)  # Be respectful
                    contact_response = self.session.get(contact_url, timeout=10)
                    if contact_response.status_code == 200:
                        contact_soup = BeautifulSoup(contact_response.content, 'html.parser')
                        contact_text = contact_soup.get_text()
                        
                        # Add to general contacts
                        result['general_emails'].extend(self.extract_emails(contact_text))
                        result['general_phones'].extend(self.extract_phones(contact_text))
                        
                        # Look for department-specific contacts
                        procurement_keywords = [
                            'compras', 'aprovisionamento', 'aquisições', 'contratos',
                            'procurement', 'purchasing', 'contratos públicos'
                        ]
                        safety_keywords = [
                            'segurança', 'trabalho', 'saúde ocupacional', 'higiene',
                            'safety', 'ocupacional', 'medicina trabalho'
                        ]
                        
                        procurement_contacts = self.find_department_contacts(contact_text, procurement_keywords)
                        safety_contacts = self.find_department_contacts(contact_text, safety_keywords)
                        
                        result['procurement_contacts']['emails'].extend(procurement_contacts['emails'])
                        result['procurement_contacts']['phones'].extend(procurement_contacts['phones'])
                        result['safety_contacts']['emails'].extend(safety_contacts['emails'])
                        result['safety_contacts']['phones'].extend(safety_contacts['phones'])
                        
                except requests.RequestException:
                    continue
            
            # Remove duplicates
            result['general_emails'] = list(set(result['general_emails']))
            result['general_phones'] = list(set(result['general_phones']))
            result['procurement_contacts']['emails'] = list(set(result['procurement_contacts']['emails']))
            result['procurement_contacts']['phones'] = list(set(result['procurement_contacts']['phones']))
            result['safety_contacts']['emails'] = list(set(result['safety_contacts']['emails']))
            result['safety_contacts']['phones'] = list(set(result['safety_contacts']['phones']))
            
        except Exception as e:
            logger.error(f"Error scraping {municipality_name}: {str(e)}")
        
        return result
    
    def format_contact_info(self, emails: List[str], phones: List[str]) -> str:
        """Format contact information for Excel output"""
        parts = []
        if emails:
            parts.append(f"Email: {emails[0]}")
        if phones:
            parts.append(f"Tel: {phones[0]}")
        return " | ".join(parts)
    
    def scrape_all_municipalities(self) -> List[Dict]:
        """Scrape contact information for all municipalities"""
        municipalities = self.get_all_municipalities()
        results = []
        
        total_count = len(municipalities)
        
        for i, municipality in enumerate(municipalities, 1):
            logger.info(f"Processing {i}/{total_count}: {municipality}")
            
            contact_info = self.scrape_municipality_contacts(municipality)
            
            # Format for Excel output
            excel_row = {
                'Município': municipality,
                'Telefone': contact_info['general_phones'][0] if contact_info['general_phones'] else '',
                'Email (Geral)': contact_info['general_emails'][0] if contact_info['general_emails'] else '',
                'Contacto para Compras/Aprovisionamento': self.format_contact_info(
                    contact_info['procurement_contacts']['emails'],
                    contact_info['procurement_contacts']['phones']
                ),
                'Contacto para Segurança no Trabalho': self.format_contact_info(
                    contact_info['safety_contacts']['emails'],
                    contact_info['safety_contacts']['phones']
                )
            }
            
            results.append(excel_row)
            
            # Save progress every 10 municipalities
            if i % 10 == 0:
                self.save_progress(results, f"municipios_contactos_progress_{i}.xlsx")
            
            # Be respectful - wait between requests
            time.sleep(2)
        
        return results
    
    def save_progress(self, results: List[Dict], filename: str):
        """Save progress to Excel file"""
        df = pd.DataFrame(results)
        df.to_excel(filename, index=False, engine='openpyxl')
        logger.info(f"Progress saved to {filename}")
    
    def save_to_excel(self, results: List[Dict], filename: str = 'municipios_contactos.xlsx') -> pd.DataFrame:
        """Save final results to Excel file with formatting"""
        df = pd.DataFrame(results)
        
        # Create Excel writer with formatting
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Contactos Municípios', index=False)
            
            # Get the workbook and worksheet
            workbook = writer.book
            worksheet = writer.sheets['Contactos Municípios']
            
            # Auto-adjust column widths
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                
                adjusted_width = min(max_length + 2, 50)  # Cap at 50 characters
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        logger.info(f"Final results saved to {filename}")
        return df

def main():
    """Main function to run the municipality contact scraper"""
    print("🇵🇹 Portuguese Municipalities Contact Information Scraper")
    print("=" * 60)
    print(f"This script will scrape contact information for all {len(MunicipalityContactScraper().get_all_municipalities())} Portuguese municipalities.")
    print("This process will take significant time to be respectful to the servers.")
    print("Progress will be saved every 10 municipalities.")
    print("=" * 60)
    
    # Initialize scraper
    scraper = MunicipalityContactScraper()
    
    try:
        # Start scraping
        print("\n🚀 Starting contact information collection...")
        results = scraper.scrape_all_municipalities()
        
        # Save final results
        print("\n💾 Saving final results...")
        df = scraper.save_to_excel(results)
        
        # Print summary
        print("\n✅ Scraping completed successfully!")
        print(f"📊 Total municipalities processed: {len(results)}")
        print(f"📧 Municipalities with email: {sum(1 for r in results if r['Email (Geral)'])}")
        print(f"📞 Municipalities with phone: {sum(1 for r in results if r['Telefone'])}")
        print(f"🏢 Municipalities with procurement contacts: {sum(1 for r in results if r['Contacto para Compras/Aprovisionamento'])}")
        print(f"🛡️ Municipalities with safety contacts: {sum(1 for r in results if r['Contacto para Segurança no Trabalho'])}")
        print(f"\n📁 Results saved to: municipios_contactos.xlsx")
        
        # Show sample results
        print("\n📋 Sample results:")
        print(df.head().to_string(index=False))
        
    except KeyboardInterrupt:
        print("\n⚠️ Script interrupted by user")
        if scraper.results:
            print("💾 Saving partial results...")
            scraper.save_to_excel(scraper.results, "municipios_contactos_partial.xlsx")
    except Exception as e:
        logger.error(f"Script failed with error: {str(e)}")
        if scraper.results:
            print("💾 Saving partial results...")
            scraper.save_to_excel(scraper.results, "municipios_contactos_error.xlsx")

if __name__ == "__main__":
    main()