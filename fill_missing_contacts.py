#!/usr/bin/env python3
"""
Portuguese Freguesias Contact Information Filler

This script reads an existing Excel file of Portuguese freguesias,
identifies rows with missing phone or email information, and then
scrapes the web to fill in the missing data.
"""

import requests
import pandas as pd
from bs4 import BeautifulSoup
import time
import re
from urllib.parse import urljoin
import logging
from typing import Dict, List, Optional

# Set up logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class FreguesiaContactFiller:
    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
            'Accept-Language': 'pt-PT,pt;q=0.9,en;q=0.8',
            'Connection': 'keep-alive'
        })

    def normalize_name(self, name: str) -> str:
        """Normalize names for URL generation"""
        if not isinstance(name, str):
            return ""
        replacements = {
            'ã': 'a', 'á': 'a', 'à': 'a', 'â': 'a',
            'é': 'e', 'ê': 'e', 'è': 'e',
            'í': 'i', 'î': 'i', 'ì': 'i',
            'ó': 'o', 'ô': 'o', 'õ': 'o', 'ò': 'o',
            'ú': 'u', 'û': 'u', 'ù': 'u',
            'ç': 'c', 'ñ': 'n'
        }

        normalized = name.lower()
        for old, new in replacements.items():
            normalized = normalized.replace(old, new)

        normalized = re.sub(r'[^\w\s-]', '', normalized)
        normalized = re.sub(r'[\s/]+', '-', normalized)
        normalized = re.sub(r'-+', '-', normalized)
        normalized = normalized.strip('-')

        if len(normalized) > 63:
            parts = name.split(',')
            if len(parts) > 1:
                first_part = parts[0].lower()
                for old, new in replacements.items():
                    first_part = first_part.replace(old, new)
                first_part = re.sub(r'[^\w\s-]', '', first_part)
                first_part = re.sub(r'[\s/]+', '-', first_part)
                first_part = re.sub(r'-+', '-', first_part)
                normalized = first_part.strip('-')
            else:
                normalized = normalized[:63].rstrip('-')

        return normalized

    def get_freguesia_websites(self, freguesia_name: str, municipio_name: str) -> List[str]:
        """Generate possible freguesia website URLs"""
        freguesia_norm = self.normalize_name(freguesia_name)
        municipio_norm = self.normalize_name(municipio_name)

        return [
            f"https://www.jf-{freguesia_norm}.pt",
            f"https://jf-{freguesia_norm}.pt",
            f"https://www.{freguesia_norm}.pt",
            f"https://www.junta-{freguesia_norm}.pt",
            f"https://www.jf{freguesia_norm}.pt",
            f"https://jf{freguesia_norm}.pt",
            f"https://www.cm-{municipio_norm}.pt/freguesias/{freguesia_norm}",
            f"https://www.{municipio_norm}.pt/freguesias/{freguesia_norm}",
            f"https://cm-{municipio_norm}.pt/freguesias/{freguesia_norm}"
        ]

    def find_working_website(self, possible_urls: List[str]) -> Optional[str]:
        """Find the first working website from a list of possibilities"""
        for url in possible_urls:
            try:
                response = self.session.head(url, timeout=8, allow_redirects=True)
                if response.status_code == 200:
                    logger.info(f"Found working website: {url}")
                    return url
            except (requests.RequestException, UnicodeError, ValueError):
                continue
        return None

    def extract_emails(self, text: str) -> List[str]:
        """Extract email addresses from text"""
        email_pattern = r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b'
        emails = re.findall(email_pattern, text)
        filtered_emails = []
        skip_patterns = ['noreply', 'no-reply', 'webmaster', 'admin@', 'postmaster']
        for email in emails:
            if not any(pattern in email.lower() for pattern in skip_patterns):
                filtered_emails.append(email)
        return list(set(filtered_emails))

    def extract_phones(self, text: str) -> List[str]:
        """Extract Portuguese phone numbers from text"""
        phone_patterns = [
            r'\+351\s*\d{3}\s*\d{3}\s*\d{3}',
            r'\b\d{3}\s*\d{3}\s*\d{3}\b',
            r'\b\d{9}\b',
            r'\(\+351\)\s*\d{3}\s*\d{3}\s*\d{3}',
        ]
        phones = []
        for pattern in phone_patterns:
            matches = re.findall(pattern, text)
            phones.extend(matches)
        cleaned_phones = []
        for phone in phones:
            cleaned = re.sub(r'\s+', ' ', phone.strip())
            if len(re.sub(r'[^\d]', '', cleaned)) == 9 or '+351' in cleaned:
                cleaned_phones.append(cleaned)
        return list(set(cleaned_phones))

    def find_department_contacts(self, text: str, department_keywords: List[str]) -> Dict[str, List[str]]:
        """Find department-specific contact information"""
        lines = text.split('\n')
        result = {'emails': [], 'phones': []}
        for i, line in enumerate(lines):
            if any(keyword.lower() in line.lower() for keyword in department_keywords):
                start_idx = max(0, i - 5)
                end_idx = min(len(lines), i + 6)
                context_lines = lines[start_idx:end_idx]
                context_text = ' '.join(context_lines)
                emails = self.extract_emails(context_text)
                phones = self.extract_phones(context_text)
                result['emails'].extend(emails)
                result['phones'].extend(phones)
        result['emails'] = list(set(result['emails']))
        result['phones'] = list(set(result['phones']))
        return result

    def scrape_freguesia_contacts(self, freguesia_name: str, municipio_name: str) -> Dict:
        """Scrape contact information for a freguesia"""
        possible_urls = self.get_freguesia_websites(freguesia_name, municipio_name)
        website_url = self.find_working_website(possible_urls)

        result = {
            'Telefone': '',
            'Email': '',
            'Contacto para Compras/Aprovisionamento': '',
            'Contacto para Segurança no Trabalho': '',
            'Website': website_url or ''
        }

        if not website_url:
            logger.warning(f"No website found for {freguesia_name}")
            return result

        try:
            response = self.session.get(website_url, timeout=15)
            if response.status_code != 200:
                return result

            soup = BeautifulSoup(response.content, 'html.parser')
            main_text = soup.get_text()

            general_emails = self.extract_emails(main_text)
            general_phones = self.extract_phones(main_text)

            result['Email'] = general_emails[0] if general_emails else ''
            result['Telefone'] = general_phones[0] if general_phones else ''

            contact_links = []
            for link in soup.find_all('a', href=True):
                href = link['href'].lower()
                text = link.get_text().lower()
                if any(word in href or word in text for word in ['contacto', 'contact', 'telefone', 'email']):
                    full_url = urljoin(website_url, link['href'])
                    contact_links.append(full_url)

            for contact_url in contact_links[:3]:
                try:
                    time.sleep(1)
                    contact_response = self.session.get(contact_url, timeout=10)
                    if contact_response.status_code == 200:
                        contact_soup = BeautifulSoup(contact_response.content, 'html.parser')
                        contact_text = contact_soup.get_text()

                        if not result['Email']:
                            emails = self.extract_emails(contact_text)
                            result['Email'] = emails[0] if emails else ''
                        if not result['Telefone']:
                            phones = self.extract_phones(contact_text)
                            result['Telefone'] = phones[0] if phones else ''

                        procurement_keywords = ['compras', 'aprovisionamento', 'aquisições', 'contratos']
                        procurement_contacts = self.find_department_contacts(contact_text, procurement_keywords)
                        if procurement_contacts['emails'] or procurement_contacts['phones']:
                            parts = []
                            if procurement_contacts['emails']:
                                parts.append(f"Email: {procurement_contacts['emails'][0]}")
                            if procurement_contacts['phones']:
                                parts.append(f"Tel: {procurement_contacts['phones'][0]}")
                            result['Contacto para Compras/Aprovisionamento'] = " | ".join(parts)

                        safety_keywords = ['segurança', 'trabalho', 'saúde ocupacional', 'higiene', 'medicina trabalho']
                        safety_contacts = self.find_department_contacts(contact_text, safety_keywords)
                        if safety_contacts['emails'] or safety_contacts['phones']:
                            parts = []
                            if safety_contacts['emails']:
                                parts.append(f"Email: {safety_contacts['emails'][0]}")
                            if safety_contacts['phones']:
                                parts.append(f"Tel: {safety_contacts['phones'][0]}")
                            result['Contacto para Segurança no Trabalho'] = " | ".join(parts)
                except requests.RequestException:
                    continue
        except Exception as e:
            logger.error(f"Error scraping {freguesia_name}: {str(e)}")

        return result

    def fill_missing_contacts(self, input_filename: str, output_filename: str):
        """Read an Excel file, find missing contacts, scrape them, and save to a new file."""
        try:
            df = pd.read_excel(input_filename)
        except FileNotFoundError:
            logger.error(f"Input file not found: {input_filename}")
            return

        missing_mask = df['Telefone'].isnull() | df['Email'].isnull()
        missing_df = df[missing_mask]

        if missing_df.empty:
            logger.info("No missing contacts to fill.")
            return

        logger.info(f"Found {len(missing_df)} freguesias with missing contacts.")

        for index, row in missing_df.iterrows():
            freguesia_name = row['Freguesia']
            municipio_name = row['Município']
            logger.info(f"Scraping {freguesia_name}, {municipio_name}...")

            scraped_data = self.scrape_freguesia_contacts(freguesia_name, municipio_name)

            df.loc[index, 'Telefone'] = scraped_data['Telefone']
            df.loc[index, 'Email'] = scraped_data['Email']
            df.loc[index, 'Website'] = scraped_data['Website']
            df.loc[index, 'Contacto para Compras/Aprovisionamento'] = scraped_data['Contacto para Compras/Aprovisionamento']
            df.loc[index, 'Contacto para Segurança no Trabalho'] = scraped_data['Contacto para Segurança no Trabalho']

            # Save progress periodically
            if index % 50 == 0:
                self.save_results(df, f"temp_{output_filename}")

            time.sleep(2) # Be respectful

        self.save_results(df, output_filename)

    def save_results(self, df: pd.DataFrame, filename: str):
        """Save the DataFrame to an Excel file."""
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Freguesias', index=False)
            worksheet = writer.sheets['Freguesias']
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 60)
                worksheet.column_dimensions[column_letter].width = adjusted_width
        logger.info(f"Results saved to {filename}")


def main():
    """Main function to run the contact filler script."""
    print("🇵🇹 Portuguese Freguesias Contact Information Filler")
    print("=" * 80)
    print("This script will fill missing contact information in 'Freguesias.xlsx'.")
    print("The process may take a long time depending on the number of missing contacts.")
    print("=" * 80)

    filler = FreguesiaContactFiller()
    filler.fill_missing_contacts('Freguesias.xlsx', 'Freguesias_completas.xlsx')

    print("\n✅ Script finished.")

if __name__ == "__main__":
    main()
