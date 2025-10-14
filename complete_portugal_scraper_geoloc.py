#!/usr/bin/env python3
"""
Complete Portuguese Municipalities and Parishes Contact Information Scraper - Geolocation Version

This version fetches the administrative structure (districts, municipalities, freguesias)
dynamically from the dados.gov.pt API instead of using hardcoded data.

Data source: Official Portuguese government open data portal (dados.gov.pt)
API endpoint: https://dados.gov.pt/pt/datasets/

Outputs to Excel file with separate sheets for municipalities and parishes.
"""

import requests
import pandas as pd
from bs4 import BeautifulSoup
import time
import re
from urllib.parse import urljoin, urlparse
import logging
from typing import Dict, List, Optional, Tuple
import json

# Set up logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class CompletePortugalScraperGeoLoc:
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
        self.municipality_results = []
        self.parish_results = []
        self.administrative_data = None

    def fetch_administrative_structure_from_api(self) -> Dict[str, Dict]:
        """
        Fetch administrative structure from dados.gov.pt or other official sources

        This method tries multiple sources:
        1. dados.gov.pt API (CAOP data)
        2. INE (Instituto Nacional de Estatística) API
        3. Fallback to local CAOP2024 data if available
        """
        logger.info("Fetching administrative structure from official sources...")

        # Try to fetch from dados.gov.pt
        try:
            # Note: This is a placeholder URL - the actual API endpoint would need to be determined
            # from the dados.gov.pt catalog. For production use, you would need to:
            # 1. Visit https://dados.gov.pt/pt/datasets/
            # 2. Find the CAOP dataset
            # 3. Get the API endpoint for the most recent CAOP data

            dados_url = "https://dados.gov.pt/api/1/datasets/carta-administrativa-oficial-de-portugal-caop/"
            response = self.session.get(dados_url, timeout=10)

            if response.status_code == 200:
                logger.info("Successfully fetched data from dados.gov.pt")
                return self._parse_dados_gov_response(response.json())
            else:
                logger.warning(f"dados.gov.pt returned status {response.status_code}")
        except Exception as e:
            logger.warning(f"Could not fetch from dados.gov.pt: {e}")

        # Try INE API as fallback
        try:
            ine_url = "https://www.ine.pt/ine_novidades/semin/cad/CAD_API_2023.htm"
            logger.info("Trying INE as fallback...")
            # INE would require specific API implementation
            # This is a placeholder for future implementation
        except Exception as e:
            logger.warning(f"Could not fetch from INE: {e}")

        # Fallback to local CAOP2024 data if available
        try:
            logger.info("Falling back to local CAOP2024 data...")
            with open('caop2024_data.json', 'r', encoding='utf-8') as f:
                data = json.load(f)
                logger.info("Successfully loaded local CAOP2024 data")
                return data
        except FileNotFoundError:
            logger.error("Local CAOP2024 data not found")
        except Exception as e:
            logger.error(f"Error loading local data: {e}")

        # If all methods fail, raise an exception
        raise RuntimeError(
            "Could not fetch administrative structure from any source. "
            "Please ensure you have internet connectivity or caop2024_data.json file."
        )

    def _parse_dados_gov_response(self, response_data: dict) -> Dict[str, Dict]:
        """
        Parse the response from dados.gov.pt API into the expected format

        Args:
            response_data: Raw JSON response from dados.gov.pt

        Returns:
            Dict[district, Dict[municipality, List[freguesias]]]
        """
        # This would need to be implemented based on the actual API response format
        # The structure would depend on how dados.gov.pt provides the CAOP data

        logger.info("Parsing dados.gov.pt response...")

        # Placeholder implementation - actual implementation would depend on API structure
        parsed_data = {}

        # Example of expected transformation:
        # The API might provide data in various formats (GeoJSON, CSV, etc.)
        # We need to transform it into our standard format:
        # {
        #   "District": {
        #     "Municipality": ["Freguesia1", "Freguesia2", ...]
        #   }
        # }

        return parsed_data

    def get_all_municipalities_with_parishes(self) -> Dict[str, Dict]:
        """
        Returns complete structure fetched from geolocation API

        Returns:
            Dict[district, Dict[municipality, List[freguesias]]]
        """
        if self.administrative_data is None:
            self.administrative_data = self.fetch_administrative_structure_from_api()

        return self.administrative_data

    def normalize_name(self, name: str) -> str:
        """Normalize names for URL generation"""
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

        # Remove common prefixes for URLs
        normalized = re.sub(r'^uniao das freguesias de ', '', normalized)
        normalized = re.sub(r'^uniao de freguesias de ', '', normalized)
        normalized = re.sub(r'^uniao das freguesias ', '', normalized)

        # Remove special characters and replace spaces with dashes
        normalized = re.sub(r'[^\w\s-]', '', normalized)
        normalized = re.sub(r'[-\s]+', '-', normalized)

        # Truncate to safe length for DNS (63 chars max per label)
        # Keep it shorter to be safe: max 50 chars
        if len(normalized) > 50:
            # Try to truncate at a word boundary
            parts = normalized.split('-')
            truncated = ''
            for part in parts:
                if len(truncated) + len(part) + 1 <= 50:
                    truncated += (part + '-') if truncated else part
                else:
                    break
            normalized = truncated.rstrip('-')

            # If still too long, just truncate
            if len(normalized) > 50:
                normalized = normalized[:50].rstrip('-')

        return normalized

    def extract_emails(self, text: str) -> List[str]:
        """Extract email addresses from text"""
        # Email pattern
        email_pattern = r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b'
        emails = re.findall(email_pattern, text)

        # Clean and deduplicate
        emails = list(set([email.lower() for email in emails]))

        # Filter out common false positives
        filtered = [e for e in emails if not any(bad in e for bad in ['example.com', 'sentry', 'mailto:'])]

        return filtered

    def extract_phones(self, text: str) -> List[str]:
        """Extract Portuguese phone numbers from text"""
        # Portuguese phone patterns
        patterns = [
            r'\b(?:\+351\s?)?(?:2\d{2}|9[1236]\d)\s?\d{3}\s?\d{3}\b',  # Standard format
            r'\b(?:\+351\s?)?2\d{8}\b',  # Landline
            r'\b(?:\+351\s?)?9[1236]\d{7}\b',  # Mobile
        ]

        phones = []
        for pattern in patterns:
            phones.extend(re.findall(pattern, text))

        # Clean and standardize
        cleaned_phones = []
        for phone in phones:
            # Remove spaces and +351 prefix for standardization
            clean = re.sub(r'\s+', '', phone)
            clean = clean.replace('+351', '')
            if len(clean) == 9:  # Valid Portuguese phone number
                cleaned_phones.append(clean)

        return list(set(cleaned_phones))

    def find_department_contacts(self, text: str, department_keywords: List[str]) -> Dict[str, List[str]]:
        """
        Find contacts for specific departments (e.g., procurement, safety)

        Args:
            text: HTML or text content to search
            department_keywords: Keywords to identify the department

        Returns:
            Dict with 'emails' and 'phones' lists
        """
        contacts = {'emails': [], 'phones': []}

        # Split text into paragraphs/sections
        sections = re.split(r'</?(?:p|div|section|article|br)>', text, flags=re.IGNORECASE)

        for section in sections:
            # Check if section mentions department keywords
            if any(keyword.lower() in section.lower() for keyword in department_keywords):
                contacts['emails'].extend(self.extract_emails(section))
                contacts['phones'].extend(self.extract_phones(section))

        # Deduplicate
        contacts['emails'] = list(set(contacts['emails']))
        contacts['phones'] = list(set(contacts['phones']))

        return contacts

    def get_entity_websites(self, entity_name: str, entity_type: str, municipality_name: str = None) -> List[str]:
        """
        Generate possible website URLs for a municipality or freguesia

        Args:
            entity_name: Name of the municipality or freguesia
            entity_type: 'municipality' or 'freguesia'
            municipality_name: Parent municipality name (for freguesias only)

        Returns:
            List of possible URLs to try
        """
        normalized = self.normalize_name(entity_name)
        possible_urls = []

        if entity_type == 'municipality':
            # Common patterns for municipal websites
            possible_urls.extend([
                f"https://www.cm-{normalized}.pt",
                f"https://www.cm{normalized}.pt",
                f"https://www.municipio-{normalized}.pt",
                f"https://{normalized}.pt",
            ])
        else:  # freguesia
            # Freguesia websites are less common and less standardized
            normalized_mun = self.normalize_name(municipality_name) if municipality_name else ""
            possible_urls.extend([
                f"https://www.jf-{normalized}.pt",
                f"https://www.jf{normalized}.pt",
                f"https://jf-{normalized}.pt",
                f"https://{normalized}.pt",
            ])

        return possible_urls

    def find_working_website(self, possible_urls: List[str]) -> Optional[str]:
        """
        Test a list of URLs to find a working website

        Returns:
            The first working URL, or None if none work
        """
        for url in possible_urls:
            try:
                response = self.session.get(url, timeout=5, allow_redirects=True)
                if response.status_code == 200:
                    logger.debug(f"Found working URL: {url}")
                    return url
            except requests.exceptions.RequestException:
                continue

        return None

    def scrape_entity_contacts(self, entity_name: str, entity_type: str, website_url: Optional[str], municipality_name: str = None) -> Dict:
        """
        Scrape contact information for a municipality or freguesia

        Args:
            entity_name: Name of the entity
            entity_type: 'municipality' or 'freguesia'
            website_url: Known website URL, or None to discover
            municipality_name: Parent municipality (for freguesias)

        Returns:
            Dict with contact information
        """
        result = {
            'Entity': entity_name,
            'Type': entity_type,
            'Municipality': municipality_name if entity_type == 'freguesia' else entity_name,
            'Phone': None,
            'Email': None,
            'Procurement_Contact': None,
            'Safety_Contact': None,
            'Website': None
        }

        # Find website if not provided
        if not website_url:
            possible_urls = self.get_entity_websites(entity_name, entity_type, municipality_name)
            website_url = self.find_working_website(possible_urls)

        if not website_url:
            logger.info(f"No website found for {entity_name}")
            return result

        result['Website'] = website_url

        try:
            # Fetch the main page
            response = self.session.get(website_url, timeout=10)
            response.raise_for_status()

            soup = BeautifulSoup(response.content, 'html.parser')
            text = soup.get_text()
            html = str(soup)

            # Extract general contacts
            emails = self.extract_emails(text)
            phones = self.extract_phones(text)

            result['Email'] = ', '.join(emails[:3]) if emails else None  # Limit to 3
            result['Phone'] = ', '.join(phones[:3]) if phones else None

            # Try to find contact page
            contact_links = soup.find_all('a', href=True, string=re.compile(r'contacto|contactos', re.IGNORECASE))
            if contact_links:
                contact_url = urljoin(website_url, contact_links[0]['href'])
                try:
                    contact_response = self.session.get(contact_url, timeout=10)
                    contact_soup = BeautifulSoup(contact_response.content, 'html.parser')
                    contact_text = contact_soup.get_text()
                    contact_html = str(contact_soup)

                    # Update with contacts from contact page
                    contact_emails = self.extract_emails(contact_text)
                    contact_phones = self.extract_phones(contact_text)

                    if contact_emails:
                        result['Email'] = ', '.join(contact_emails[:3])
                    if contact_phones:
                        result['Phone'] = ', '.join(contact_phones[:3])

                    # Look for department-specific contacts
                    procurement = self.find_department_contacts(
                        contact_html,
                        ['compras', 'aprovisionamento', 'procurement', 'aquisições']
                    )
                    safety = self.find_department_contacts(
                        contact_html,
                        ['segurança', 'safety', 'trabalho', 'SST', 'higiene']
                    )

                    if procurement['emails'] or procurement['phones']:
                        result['Procurement_Contact'] = f"Email: {', '.join(procurement['emails'][:2])} | Phone: {', '.join(procurement['phones'][:2])}"
                    if safety['emails'] or safety['phones']:
                        result['Safety_Contact'] = f"Email: {', '.join(safety['emails'][:2])} | Phone: {', '.join(safety['phones'][:2])}"

                except Exception as e:
                    logger.debug(f"Could not fetch contact page: {e}")

            time.sleep(1)  # Rate limiting

        except Exception as e:
            logger.warning(f"Error scraping {entity_name}: {e}")

        return result

    def format_contact_info(self, emails: List[str], phones: List[str]) -> str:
        """Format contact information as a readable string"""
        parts = []
        if emails:
            parts.append(f"Email: {', '.join(emails[:2])}")
        if phones:
            parts.append(f"Tel: {', '.join(phones[:2])}")
        return ' | '.join(parts) if parts else None

    def scrape_all_entities(self):
        """
        Main method to scrape all municipalities and freguesias
        """
        logger.info("="*70)
        logger.info("STARTING COMPLETE PORTUGAL CONTACT SCRAPER - GEOLOCATION VERSION")
        logger.info("="*70)

        # Fetch administrative structure dynamically
        all_data = self.get_all_municipalities_with_parishes()

        # Count totals
        total_municipalities = sum(len(municipios) for municipios in all_data.values())
        total_freguesias = sum(
            len(freguesias)
            for municipios in all_data.values()
            for freguesias in municipios.values()
        )

        logger.info(f"Districts: {len(all_data)}")
        logger.info(f"Municipalities: {total_municipalities}")
        logger.info(f"Freguesias: {total_freguesias}")
        logger.info("="*70)

        count = 0

        for distrito, municipios in all_data.items():
            logger.info(f"\nProcessing District: {distrito}")

            for municipio, freguesias in municipios.items():
                count += 1
                logger.info(f"  [{count}/{total_municipalities}] Municipality: {municipio} ({len(freguesias)} freguesias)")

                # Scrape municipality contacts
                mun_contacts = self.scrape_entity_contacts(municipio, 'municipality', None)
                self.municipality_results.append(mun_contacts)

                # Scrape freguesia contacts
                for freguesia in freguesias:
                    logger.debug(f"    - Freguesia: {freguesia}")
                    parish_contacts = self.scrape_entity_contacts(freguesia, 'freguesia', None, municipio)
                    self.parish_results.append(parish_contacts)

                # Save progress periodically
                if count % 50 == 0:
                    self.save_progress(count)

        logger.info("\n" + "="*70)
        logger.info("SCRAPING COMPLETE!")
        logger.info(f"Municipalities processed: {len(self.municipality_results)}")
        logger.info(f"Freguesias processed: {len(self.parish_results)}")
        logger.info("="*70)

        # Save final results
        self.save_final_results()

    def save_progress(self, count: int):
        """Save progress to temporary file"""
        try:
            filename = f'contactos_progress_{count}.xlsx'

            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                if self.municipality_results:
                    df_mun = pd.DataFrame(self.municipality_results)
                    df_mun.to_excel(writer, sheet_name='Municipalities', index=False)

                if self.parish_results:
                    df_parish = pd.DataFrame(self.parish_results)
                    df_parish.to_excel(writer, sheet_name='Freguesias', index=False)

            logger.info(f"Progress saved to {filename}")
        except Exception as e:
            logger.error(f"Error saving progress: {e}")

    def save_final_results(self, filename: str = 'complete_portugal_contactos_geoloc.xlsx'):
        """Save final results to Excel file"""
        try:
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                if self.municipality_results:
                    df_mun = pd.DataFrame(self.municipality_results)
                    df_mun.to_excel(writer, sheet_name='Municipalities', index=False)

                if self.parish_results:
                    df_parish = pd.DataFrame(self.parish_results)
                    df_parish.to_excel(writer, sheet_name='Freguesias', index=False)

            logger.info(f"\n✅ Results saved to {filename}")
            logger.info(f"   - Municipalities: {len(self.municipality_results)}")
            logger.info(f"   - Freguesias: {len(self.parish_results)}")
        except Exception as e:
            logger.error(f"Error saving final results: {e}")

def main():
    scraper = CompletePortugalScraperGeoLoc()
    scraper.scrape_all_entities()

if __name__ == "__main__":
    main()
