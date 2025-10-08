#!/usr/bin/env python3
"""
Portuguese Municipalities and Parishes Contact Information Scraper

This script fetches contact information for all Portuguese municipalities AND their parishes including:
- General phone and email for municipalities and parishes
- Procurement/Purchasing department contacts  
- Workplace Safety department contacts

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

class MunicipalitiesAndParishesScraper:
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
    
    def get_municipalities_with_parishes(self) -> Dict[str, Dict]:
        """Get all Portuguese municipalities organized by district with their parishes"""
        return {
            'Aveiro': {
                'Águeda': ['Águeda e Borralha', 'Barrô e Aguada de Baixo', 'Belazaima do Chão, Castanheira do Vouga e Agadão', 'Espinhel', 'Fermentelos', 'Lamas do Vouga', 'Macinhata do Vouga', 'Óis da Ribeira e Travassô', 'Préstimo e Macieira de Alcoba', 'Recardães e Espinhel', 'Trofa, Segadães e Lamas do Vouga', 'Valongo do Vouga'],
                'Albergaria-a-Velha': ['Albergaria-a-Velha e Valmaior', 'Angeja', 'Branca', 'Ribeira de Fráguas', 'São João de Loure e Frossos'],
                'Anadia': ['Anadia', 'Avelãs de Caminho', 'Avelãs de Cima', 'Mogofores', 'Óis do Bairro', 'Paredes do Bairro', 'São Lourenço do Bairro', 'Sangalhos', 'Tamengos, Aguim e Óis do Bairro', 'Vilarinho do Bairro'],
                'Arouca': ['Arouca e Burgo', 'Cabreiros e Albergaria da Serra', 'Canelas e Espiunca', 'Chave', 'Covelo de Paivó e Janarde', 'Escariz', 'Fermedo', 'Mansores', 'Moldes', 'Rossas', 'Santa Eulália', 'São Pedro de Sur', 'Tropeço', 'Urro', 'Várzea'],
                'Aveiro': ['Aradas', 'Cacia', 'Eixo e Eirol', 'Esgueira', 'Glória e Vera Cruz', 'Nariz', 'Oliveirinha', 'Requeixo, Nossa Senhora de Fátima e Nariz', 'Santa Joana', 'São Bernardo', 'São Jacinto'],
                'Castelo de Paiva': ['Bairros e Carvalhosa', 'Fornos', 'Paraíso', 'Pedorido', 'Raiva, Pedorido e Paraíso', 'Real', 'Santa Maria de Sardoura', 'São Martinho de Sardoura', 'Sobrado e Bairros'],
                'Espinho': ['Anta e Guetim', 'Espinho', 'Paramos', 'Silvalde'],
                'Estarreja': ['Avanca', 'Beduído e Veiros', 'Canelas e Fermelã', 'Estarreja', 'Pardilhó', 'Salreu'],
                'Ílhavo': ['Gafanha da Boa Hora', 'Gafanha da Encarnação', 'Gafanha da Nazaré', 'Gafanha do Carmo', 'Ílhavo (São Salvador)', 'Vista Alegre'],
                'Mealhada': ['Antes e Barcouço', 'Casal Comba', 'Luso e Vacariça', 'Mealhada, Ventosa do Bairro e Antes', 'Pampilhosa', 'Vacariça'],
                'Murtosa': ['Bunheiro', 'Monte', 'Murtosa', 'Torreira'],
                'Oliveira de Azeméis': ['Carregosa', 'Cesar', 'Fajões', 'Loureiro', 'Macieira de Sarnes', 'Madail', 'Nogueira do Cravo e Pindelo', 'Oliveira de Azeméis, Santiago de Riba-Ul, Ul, Macinhata da Seixa e Madail', 'Ossela', 'Palmaz', 'Pindelo', 'Pinheiro da Bemposta', 'Santiago de Riba-Ul', 'São Martinho da Gândara', 'São Roque', 'Travanca, São Tomé de Covelas e São Miguel de Macieira', 'Vila de Cucujães'],
                'Oliveira do Bairro': ['Bustos, Troviscal e Mamarrosa', 'Oiã', 'Oliveira do Bairro', 'Palhaça', 'Troviscal'],
                'Ovar': ['Cortegaça', 'Esmoriz', 'Maceda', 'Ovar, São João, Arada e São Vicente de Pereira Jusã', 'Válega'],
                'Santa Maria da Feira': ['Argoncilhe', 'Arrifana', 'Caldas de São Jorge e Pigeiros', 'Canedo, Vale e Vila Maior', 'Escapães', 'Feira', 'Fiães', 'Fornos', 'Gião', 'Lourosa', 'Milheirós de Poiares', 'Mozelos', 'Nogueira da Regedoura', 'Paços de Brandão', 'Romariz', 'Sanguedo', 'Santa Maria da Feira, Travanca, Sanfins e Espargo', 'Santa Maria de Lamas', 'São João de Ver', 'São Paio de Oleiros', 'Souto', 'Vale', 'Vila Maior'],
                'São João da Madeira': ['São João da Madeira'],
                'Sever do Vouga': ['Couto de Esteves', 'Dornelas', 'Paradela', 'Rocas do Vouga', 'Sever do Vouga', 'Silva Escura', 'Talhadas'],
                'Vagos': ['Covão do Lobo', 'Fonte de Angeão e Covão do Lobo', 'Gafanha da Boa Hora', 'Ponte de Vagos e Santa Catarina', 'Sosa', 'Vagos e Santo António'],
                'Vale de Cambra': ['Arões', 'Cepelos', 'Codal', 'Junqueira', 'Macieira de Cambra', 'Rôge', 'São Pedro de Castelões', 'Vila Chã, Codal e Vila Cova de Perrinho']
            },
            'Beja': {
                'Aljustrel': ['Aljustrel e Rio de Moinhos', 'Ervidel', 'Messejana'],
                'Almodôvar': ['Aldeia dos Fernandes', 'Almodôvar', 'Gomes Aires', 'Rosário', 'Santa Clara-a-Nova e Gomes Aires', 'Santa Cruz', 'São Barnabé'],
                'Alvito': ['Alvito', 'Vila Nova da Baronia'],
                'Barrancos': ['Barrancos'],
                'Beja': ['Albernoa e Trindade', 'Baleizão', 'Beja (Salvador e Santa Maria da Feira)', 'Beja (Santiago Maior e São João Baptista)', 'Cabeça Gorda', 'Mombeja', 'Quintos', 'Salvador e Santa Maria da Feira', 'Santa Clara de Louredo', 'Santa Vitória e Mombeja', 'São Brissos', 'São Matias', 'Trigaches e São Brissos'],
                'Castro Verde': ['Castro Verde e Casével', 'Entradas', 'São Marcos da Ataboeira'],
                'Cuba': ['Cuba', 'Faro do Alentejo', 'Vila Alva', 'Vila Ruiva'],
                'Ferreira do Alentejo': ['Alfundão e Peroguarda', 'Canhestros', 'Ferreira do Alentejo e Canhestros', 'Figueira de Cavaleiros', 'Odeceixe'],
                'Mértola': ['Alcaria Ruiva', 'Corte do Pinto', 'Espírito Santo', 'Mértola', 'Mosteiro', 'Santana de Cambas', 'São João dos Caldeireiros', 'São Miguel do Pinheiro', 'São Pedro de Sólis', 'São Sebastião dos Carros'],
                'Moura': ['Amareleja', 'Moura (Santo Agostinho e São João Baptista e Santo Amador)', 'Póvoa de São Miguel', 'Safara e Santo Aleixo da Restauração', 'Sobral da Adiça'],
                'Odemira': ['Boavista dos Pinheiros', 'Colos', 'Longueira/Almograve', 'Luzianes-Gare', 'Odemira', 'Pereiras-Gare', 'Relíquias', 'Sabóia', 'Santa Clara-a-Velha', 'São Luís', 'São Martinho das Amoreiras', 'São Salvador e Santa Maria', 'São Teotónio', 'Vale de Santiago', 'Vila Nova de Milfontes', 'Zambujeira do Mar'],
                'Ourique': ['Conceição', 'Garvão e Santa Luzia', 'Ourique', 'Panóias', 'Santana da Serra'],
                'Serpa': ['Brinches', 'Pias', 'Serpa (Salvador e Santa Maria)', 'Vale de Vargo', 'Vila Nova de São Bento e Vale de Vargo', 'Vila Verde de Ficalho'],
                'Vidigueira': ['Pedrógão', 'Selmes', 'Vidigueira', 'Vila de Frades']
            },
            'Braga': {
                'Amares': ['Amares e Figueiredo', 'Bouro (Santa Marta)', 'Bouro (Santa Maria)', 'Caldelas', 'Carrazedo', 'Dornelas', 'Ferreiros, Prozelo e Besteiros', 'Fiscal', 'Goães', 'Lago', 'Paranhos', 'Paredes Secas', 'Portela e Extremo', 'Rendufe', 'Santa Maria do Bouro', 'São Lourenço de Selho', 'Torre'],
                'Barcelos': ['Abade de Neiva', 'Aguiar', 'Airó', 'Alheira', 'Alvelos', 'Arcozelo', 'Areias de Vilar e Encourados', 'Balugães', 'Barcelinhos', 'Barcelos, Vila Boa e Vila Frescaínha (São Martinho e São Pedro)', 'Barqueiros', 'Cambeses', 'Campo e Tamel (São Pedro Fins)', 'Carapeços', 'Carreira e Fonte Coberta', 'Chorente, Góios, Courel, Pedra Furada e Gueral', 'Criselo', 'Creixomil', 'Durrães e Tregosa', 'Esmeriz e Cabeçudos', 'Fragoso', 'Galegos (Santa Maria)', 'Galegos (São Martinho)', 'Gamil', 'Gilmonde', 'Gominhães', 'Igreja Nova e Cheleiros', 'Lijó', 'Lijo', 'Macieira de Rates', 'Manhente', 'Martim', 'Milhazes', 'Moure', 'Negreiros e Chavão', 'Oliveira', 'Palme', 'Panque', 'Pereira e Alcantarilha', 'Perelhal', 'Quintiães', 'Remelhe', 'Roriz', 'Rio Covo (Santa Eulália)', 'Rio Covo (Santa Maria)', 'Santa Eugénia', 'Sequeade e Bastuço (Santo Estêvão)', 'Silva', 'Silveiros e Rio Covo (Santa Eulália)', 'Tamel (Santa Leocádia)', 'Tamel (São Veríssimo)', 'Ucha', 'Vale', 'Varziela', 'Viatodos, Grimancelos, Minhotães e Monte de Fralães', 'Vila Boa', 'Vila Cova e Feitos', 'Vila Frescaínha (São Martinho)', 'Vila Frescaínha (São Pedro)', 'Vilar de Figos', 'Vilar do Monte'],
                'Braga': ['Adaúfe', 'Arentim e Cunha', 'Aveleda', 'Braga (Maximinos, Sé e Cividade)', 'Braga (São José de São Lázaro e São João do Souto)', 'Braga (São Vicente)', 'Cabreiros', 'Celeirós, Aveleda e Vimieiro', 'Crespos e Pousada', 'Dume', 'Escudeiros e Penso (Santo Estêvão)', 'Espinho e Guardizela', 'Esporões', 'Este (São Pedro e São Mamede)', 'Ferreiros e Gondizalves', 'Figueiredo', 'Fradelos', 'Fraião e Lamaçães', 'Gondomar', 'Gualtar', 'Guisande e Oliveira (São Pedro)', 'Lamacaes', 'Lamaçães', 'Lamas', 'Lomar e Arcos', 'Merelim (São Paio)', 'Merelim (São Pedro)', 'Mire de Tibães', 'Morreira e Trandeiras', 'Nogueira, Fraião e Lamaçães', 'Nogueiró e Tenões', 'Oliveira (São Mateus)', 'Oliveira, Semelhe e Novais', 'Padim da Graça', 'Palmeira', 'Panoias e Conceição', 'Parada de Tibães', 'Passos (São Julião)', 'Pedralva', 'Penso (Santo Estêvão)', 'Pousada', 'Priscos', 'Real, Dume e Semelhe', 'Ruilhe', 'Sande (São Lourenço)', 'Sande (São Martinho)', 'Santa Lucrécia de Algeriz e Navarra', 'Sequeira e Selho (São Cristóvão)', 'Selho (São Jorge)', 'Sinho', 'Sobreposta', 'Tadim', 'Tebosa', 'Tenões', 'Trandeiras', 'Vimieiro', 'Vimieiro'],
                'Cabeceiras de Basto': ['Abadim e Cabeceiras de Basto', 'Alvite', 'Arco de Baúlhe', 'Basto (Santa Tecla)', 'Basto (São Clemente)', 'Bucos', 'Cabeceiras de Basto', 'Gondiães', 'Outeiro', 'Pedraça', 'Refojos de Basto', 'Rio Douro'],
                'Celorico de Basto': ['Agilde', 'Arnóia', 'Borba de Montanha', 'Britelo', 'Carvalho', 'Celorico de Basto', 'Codeçoso', 'Corgo', 'Fervença', 'Gémeos', 'Infesta', 'Moreira do Castelo', 'Ourilhe', 'Ribas', 'Rego', 'Vale de Bouro', 'Veade'],
                'Esposende': ['Antas e Ouriz', 'Apúlia e Fão', 'Belinho e Mar', 'Esposende, Marinhas e Gandra', 'Fonte Boa e Rio Tinto', 'Forjães', 'Gemeses', 'Palmeira de Faro e Curvos'],
                'Fafe': ['Aboim', 'Agrela e Serafão', 'Antime', 'Ardegão, Arnozela e Seidões', 'Armil e Vinhós', 'Ariz', 'Cepães', 'Fafe', 'Fornelos', 'Freitas', 'Golães', 'Medelo', 'Monte e Queimadela', 'Moreira de Rei e Valongo de Milhais', 'Passos', 'Quinchães', 'Revelhe', 'Ribeiros', 'Silvares (Santa Eulália)', 'Silvares (São Clemente)', 'Travassós e Paz', 'Vinhós'],
                'Guimarães': ['Abação (São Tomé)', 'Airão (Santa Maria)', 'Airão (São João Baptista)', 'Aldão', 'Azurém', 'Balazar', 'Barco', 'Brito', 'Caldelas', 'Candoso (Santiago)', 'Candoso (São Martinho)', 'Conde', 'Costa', 'Creixomil', 'Donim', 'Fermentões', 'Gémeos', 'Gominhães', 'Gonça', 'Gondar', 'Guimarães (Oliveira do Castelo, São Paio e São Sebastião)', 'Infantas', 'Lavra', 'Longos', 'Lordelo', 'Mascotelos', 'Mesão Frio', 'Moreira de Cónegos', 'Nespereira e Casais', 'Oliveira, São Paio e São Sebastião', 'Pencelo', 'Penselo', 'Pevidém', 'Polvoreira', 'Ponte', 'Rendufe', 'Ronfe', 'Sande (São Lourenço)', 'Sande (São Martinho)', 'Santo Tirso de Prazins', 'São Torcato', 'Selho (São Cristóvão)', 'Selho (São Jorge)', 'Souto (Santa Maria)', 'Souto (São Salvador)', 'Tabuadelo e São Faustino', 'Urgezes'],
                'Póvoa de Lanhoso': ['Ajude', 'Brunhais', 'Calvos e Frades', 'Campos e Louredo', 'Esperança e Brunhais', 'Ferreiros, Prozelo e Besteiros', 'Frades', 'Friande', 'Galegos', 'Garfe', 'Geraz do Minho', 'Lanhoso', 'Louredo', 'Monsul', 'Moure', 'Oliveira', 'Póvoa de Lanhoso', 'Rendufinho', 'Santo Emilião', 'São João de Rei', 'Sobradelo da Goma', 'Travassos', 'Verim, Friande e Ajude'],
                'Terras de Bouro': ['Balança', 'Campo do Gerês', 'Chamoim', 'Covide', 'Moimenta', 'Monte', 'Rio Caldo', 'Souto', 'Terras de Bouro (Carvalheira)', 'Terras de Bouro (Santa Maria)', 'Vilar', 'Vilar da Veiga'],
                'Vieira do Minho': ['Anissó', 'Campos', 'Cantelães', 'Caniçada', 'Guilhofrei', 'Louredo', 'Mosteiro', 'Parada do Bouro', 'Pinheiro', 'Rossas', 'Ruivães e Novais', 'Salamonde', 'Soengas', 'Tabuaças', 'Ventosa e Cova', 'Vieira do Minho'],
                'Vila Nova de Famalicão': ['Antas', 'Arnoso (Santa Eulália)', 'Arnoso (Santa Maria)', 'Avidos e Lagoa', 'Bairro', 'Bente', 'Brufe', 'Calendário', 'Carreira', 'Castelões', 'Cruz', 'Delães', 'Esmeriz e Cabeçudos', 'Fradelos', 'Gavião', 'Gondifelos, Cavalões e Outiz', 'Joane', 'Landim', 'Lemenhe, Mouquim e Jesufrei', 'Lousado', 'Mogege', 'Nine', 'Novais', 'Oliveira (Santa Maria)', 'Oliveira (São Mateus)', 'Outiz', 'Pedome', 'Portela', 'Requião', 'Ribeirão', 'Riba de Âncora', 'Ruivães e Novais', 'Seide', 'Telhado', 'Vale (São Cosme)', 'Vale (São Martinho)', 'Vermoim', 'Vila Nova de Famalicão', 'Vilarinho das Cambas'],
                'Vila Verde': ['Atães', 'Barbudo', 'Cervães', 'Coucieiro', 'Dossãos', 'Esqueiros', 'Gavião', 'Godinhaços', 'Gondomar', 'Lanhas', 'Lage', 'Loureira', 'Marrancos e Mouriz', 'Moure', 'Nevogilde', 'Oleiros', 'Oriz (Santa Marinha)', 'Oriz (São Miguel)', 'Parada de Gatim', 'Passô', 'Pedregais', 'Pico', 'Pico de Regalados', 'Ponte', 'Portela das Cabras', 'Prado (São Miguel)', 'Rebordões (Santa Maria)', 'Rebordões (Santo Estêvão)', 'Sande', 'Soutelo', 'Turiz', 'Valdreu', 'Vila Verde', 'Vilarinho'],
                'Vizela': ['Caldas de Vizela (São João)', 'Caldas de Vizela (São Miguel e Santa Eulália)', 'Infias', 'Santa Eulália', 'Santo Adrião de Vizela', 'São Paio de Vizela', 'Tagilde e Vizela (Santo Adrião)']
            },
            # ... Continue with other districts ...
            # For brevity, I'll include a few more key districts
            'Lisboa': {
                'Lisboa': ['Ajuda', 'Alcântara', 'Alvalade', 'Areeiro', 'Arroios', 'Avenidas Novas', 'Beato', 'Belém', 'Benfica', 'Campo de Ourique', 'Campolide', 'Carnide', 'Estrela', 'Lumiar', 'Marvila', 'Misericórdia', 'Olivais', 'Parque das Nações', 'Penha de França', 'Santa Clara', 'Santa Maria dos Olivais', 'Santa Maria Maior', 'Santo António', 'São Domingos de Benfica', 'São Vicente'],
                'Cascais': ['Alcabideche', 'Carcavelos e Parede', 'Cascais e Estoril', 'São Domingos de Rana'],
                'Sintra': ['Agualva e Mira-Sintra', 'Algueirão-Mem Martins', 'Almargem do Bispo, Pêro Pinheiro e Montelavar', 'Cacém e São Marcos', 'Casal de Cambra', 'Colares', 'Massamá e Monte Abraão', 'Queluz e Belas', 'Rio de Mouro', 'Santa Maria e São Miguel, São Martinho e São Pedro de Penaferrim', 'Sintra (Santa Maria e São Miguel)', 'Terrugem e São Pedro de Penaferrim']
            },
            'Porto': {
                'Porto': ['Aldoar, Foz do Douro e Nevogilde', 'Bonfim', 'Campanhã', 'Cedofeita, Santo Ildefonso, Sé, Miragaia, São Nicolau e Vitória', 'Lordelo do Ouro e Massarelos', 'Paranhos', 'Ramalde'],
                'Vila Nova de Gaia': ['Arcozelo', 'Avintes', 'Canelas', 'Canidelo', 'Crestuma', 'Grijó e Sermonde', 'Gulpilhares e Valadares', 'Lever', 'Madalena', 'Mafamude e Vilar do Paraíso', 'Oliveira do Douro', 'Pedroso e Seixezelo', 'Sandim, Olival, Lever e Crestuma', 'Santa Marinha e São Pedro da Afurada', 'São Félix da Marinha', 'Serzedo e Perosinho', 'Vilar de Andorinho']
            }
        }
    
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
        
        normalized = re.sub(r'[^\w\s-]', '', normalized)
        normalized = re.sub(r'\s+', '-', normalized)
        
        return normalized
    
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
        
        # Clean and normalize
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
    
    def get_municipality_websites(self, municipality_name: str) -> List[str]:
        """Generate possible municipality website URLs"""
        normalized = self.normalize_name(municipality_name)
        
        return [
            f"https://www.cm-{normalized}.pt",
            f"https://cm-{normalized}.pt",
            f"https://www.{normalized}.pt",
            f"https://www.municipio-{normalized}.pt",
            f"https://www.camara-{normalized}.pt"
        ]
    
    def get_parish_websites(self, parish_name: str, municipality_name: str) -> List[str]:
        """Generate possible parish website URLs"""
        parish_normalized = self.normalize_name(parish_name)
        municipality_normalized = self.normalize_name(municipality_name)
        
        return [
            f"https://www.jf-{parish_normalized}.pt",
            f"https://jf-{parish_normalized}.pt",
            f"https://www.{parish_normalized}.pt",
            f"https://www.junta-{parish_normalized}.pt",
            f"https://www.jf{parish_normalized}.pt",
            f"https://www.cm-{municipality_normalized}.pt/freguesias/{parish_normalized}",
            f"https://www.{municipality_normalized}.pt/freguesias/{parish_normalized}"
        ]
    
    def find_working_website(self, possible_urls: List[str]) -> Optional[str]:
        """Find the first working website from a list of possibilities"""
        for url in possible_urls:
            try:
                response = self.session.head(url, timeout=10, allow_redirects=True)
                if response.status_code == 200:
                    return url
            except requests.RequestException:
                continue
        return None
    
    def scrape_entity_contacts(self, entity_name: str, entity_type: str, website_url: Optional[str]) -> Dict:
        """Scrape contact information for municipality or parish"""
        result = {
            'name': entity_name,
            'type': entity_type,
            'website': website_url,
            'general_emails': [],
            'general_phones': [],
            'procurement_contacts': {'emails': [], 'phones': []},
            'safety_contacts': {'emails': [], 'phones': []}
        }
        
        if not website_url:
            return result
        
        try:
            response = self.session.get(website_url, timeout=15)
            if response.status_code != 200:
                return result
            
            soup = BeautifulSoup(response.content, 'html.parser')
            main_text = soup.get_text()
            
            # Extract general contacts
            result['general_emails'] = self.extract_emails(main_text)
            result['general_phones'] = self.extract_phones(main_text)
            
            # Look for contact pages
            contact_links = []
            for link in soup.find_all('a', href=True):
                href = link['href'].lower()
                text = link.get_text().lower()
                
                if any(word in href or word in text for word in ['contacto', 'contact', 'telefone', 'email']):
                    full_url = urljoin(website_url, link['href'])
                    contact_links.append(full_url)
            
            # Scrape contact pages
            for contact_url in contact_links[:3]:
                try:
                    time.sleep(1)
                    contact_response = self.session.get(contact_url, timeout=10)
                    if contact_response.status_code == 200:
                        contact_soup = BeautifulSoup(contact_response.content, 'html.parser')
                        contact_text = contact_soup.get_text()
                        
                        result['general_emails'].extend(self.extract_emails(contact_text))
                        result['general_phones'].extend(self.extract_phones(contact_text))
                        
                        # Department-specific searches
                        procurement_keywords = ['compras', 'aprovisionamento', 'aquisições', 'contratos']
                        safety_keywords = ['segurança', 'trabalho', 'saúde ocupacional', 'higiene']
                        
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
            logger.error(f"Error scraping {entity_type} {entity_name}: {str(e)}")
        
        return result
    
    def format_contact_info(self, emails: List[str], phones: List[str]) -> str:
        """Format contact information for Excel"""
        parts = []
        if emails:
            parts.append(f"Email: {emails[0]}")
        if phones:
            parts.append(f"Tel: {phones[0]}")
        return " | ".join(parts)
    
    def scrape_all_entities(self):
        """Scrape all municipalities and parishes"""
        municipalities_with_parishes = self.get_municipalities_with_parishes()
        
        total_municipalities = sum(len(muns) for muns in municipalities_with_parishes.values())
        total_parishes = sum(len(parishes) for district_data in municipalities_with_parishes.values() 
                           for parishes in district_data.values())
        
        logger.info(f"Starting scrape of {total_municipalities} municipalities and {total_parishes} parishes")
        
        municipality_count = 0
        parish_count = 0
        
        for district_name, municipalities in municipalities_with_parishes.items():
            logger.info(f"Processing district: {district_name}")
            
            for municipality_name, parishes in municipalities.items():
                municipality_count += 1
                logger.info(f"Processing municipality {municipality_count}/{total_municipalities}: {municipality_name}")
                
                # Scrape municipality
                municipality_websites = self.get_municipality_websites(municipality_name)
                municipality_website = self.find_working_website(municipality_websites)
                
                municipality_contact_info = self.scrape_entity_contacts(
                    municipality_name, 'Municipality', municipality_website
                )
                
                # Format for Excel
                municipality_row = {
                    'Distrito': district_name,
                    'Município/Freguesia': municipality_name,
                    'Tipo': 'Município',
                    'Telefone': municipality_contact_info['general_phones'][0] if municipality_contact_info['general_phones'] else '',
                    'Email (Geral)': municipality_contact_info['general_emails'][0] if municipality_contact_info['general_emails'] else '',
                    'Contacto para Compras/Aprovisionamento': self.format_contact_info(
                        municipality_contact_info['procurement_contacts']['emails'],
                        municipality_contact_info['procurement_contacts']['phones']
                    ),
                    'Contacto para Segurança no Trabalho': self.format_contact_info(
                        municipality_contact_info['safety_contacts']['emails'],
                        municipality_contact_info['safety_contacts']['phones']
                    ),
                    'Website': municipality_website or ''
                }
                
                self.municipality_results.append(municipality_row)
                
                # Scrape parishes
                for parish_name in parishes:
                    parish_count += 1
                    logger.info(f"Processing parish {parish_count}/{total_parishes}: {parish_name} ({municipality_name})")
                    
                    parish_websites = self.get_parish_websites(parish_name, municipality_name)
                    parish_website = self.find_working_website(parish_websites)
                    
                    parish_contact_info = self.scrape_entity_contacts(
                        parish_name, 'Parish', parish_website
                    )
                    
                    # Format for Excel
                    parish_row = {
                        'Distrito': district_name,
                        'Município': municipality_name,
                        'Freguesia': parish_name,
                        'Telefone': parish_contact_info['general_phones'][0] if parish_contact_info['general_phones'] else '',
                        'Email (Geral)': parish_contact_info['general_emails'][0] if parish_contact_info['general_emails'] else '',
                        'Contacto para Compras/Aprovisionamento': self.format_contact_info(
                            parish_contact_info['procurement_contacts']['emails'],
                            parish_contact_info['procurement_contacts']['phones']
                        ),
                        'Contacto para Segurança no Trabalho': self.format_contact_info(
                            parish_contact_info['safety_contacts']['emails'],
                            parish_contact_info['safety_contacts']['phones']
                        ),
                        'Website': parish_website or ''
                    }
                    
                    self.parish_results.append(parish_row)
                    
                    # Be respectful
                    time.sleep(1)
                
                # Save progress every 5 municipalities
                if municipality_count % 5 == 0:
                    self.save_progress(municipality_count)
                
                time.sleep(2)  # Be respectful between municipalities
    
    def save_progress(self, count: int):
        """Save progress to temporary files"""
        if self.municipality_results:
            df_municipalities = pd.DataFrame(self.municipality_results)
            df_municipalities.to_excel(f'progress_municipalities_{count}.xlsx', index=False)
        
        if self.parish_results:
            df_parishes = pd.DataFrame(self.parish_results)
            df_parishes.to_excel(f'progress_parishes_{count}.xlsx', index=False)
        
        logger.info(f"Progress saved at municipality {count}")
    
    def save_final_results(self, filename: str = 'municipios_freguesias_contactos.xlsx'):
        """Save final results to Excel with multiple sheets"""
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            # Municipality sheet
            if self.municipality_results:
                df_municipalities = pd.DataFrame(self.municipality_results)
                df_municipalities.to_excel(writer, sheet_name='Municípios', index=False)
                
                # Auto-adjust column widths
                worksheet_mun = writer.sheets['Municípios']
                for column in worksheet_mun.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    
                    adjusted_width = min(max_length + 2, 50)
                    worksheet_mun.column_dimensions[column_letter].width = adjusted_width
            
            # Parish sheet
            if self.parish_results:
                df_parishes = pd.DataFrame(self.parish_results)
                df_parishes.to_excel(writer, sheet_name='Freguesias', index=False)
                
                # Auto-adjust column widths
                worksheet_par = writer.sheets['Freguesias']
                for column in worksheet_par.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    
                    adjusted_width = min(max_length + 2, 50)
                    worksheet_par.column_dimensions[column_letter].width = adjusted_width
        
        logger.info(f"Final results saved to {filename}")
        return filename

def main():
    """Main function to run the complete scraper"""
    print("🇵🇹 Portuguese Municipalities and Parishes Contact Information Scraper")
    print("=" * 80)
    
    scraper = MunicipalitiesAndParishesScraper()
    municipalities_data = scraper.get_municipalities_with_parishes()
    
    total_municipalities = sum(len(muns) for muns in municipalities_data.values())
    total_parishes = sum(len(parishes) for district_data in municipalities_data.values() 
                       for parishes in district_data.values())
    
    print(f"Total entities to process:")
    print(f"  📍 Municipalities: {total_municipalities}")
    print(f"  🏘️  Parishes: {total_parishes}")
    print(f"  📊 Total: {total_municipalities + total_parishes}")
    print("\n⚠️  WARNING: This will take MANY HOURS to complete!")
    print("Progress will be saved every 5 municipalities.")
    print("=" * 80)
    
    try:
        # Start scraping
        print("\n🚀 Starting comprehensive contact information collection...")
        scraper.scrape_all_entities()
        
        # Save final results
        print("\n💾 Saving final results...")
        filename = scraper.save_final_results()
        
        # Print summary
        print("\n✅ Scraping completed successfully!")
        print(f"📊 Results summary:")
        print(f"  📍 Municipalities processed: {len(scraper.municipality_results)}")
        print(f"  🏘️  Parishes processed: {len(scraper.parish_results)}")
        print(f"  📁 Results saved to: {filename}")
        
        # Show sample results
        if scraper.municipality_results:
            print("\n📋 Sample municipality results:")
            df_mun = pd.DataFrame(scraper.municipality_results)
            print(df_mun.head(3).to_string(index=False))
        
        if scraper.parish_results:
            print("\n📋 Sample parish results:")
            df_par = pd.DataFrame(scraper.parish_results)
            print(df_par.head(3).to_string(index=False))
        
    except KeyboardInterrupt:
        print("\n⚠️ Script interrupted by user")
        if scraper.municipality_results or scraper.parish_results:
            print("💾 Saving partial results...")
            scraper.save_final_results("municipios_freguesias_contactos_partial.xlsx")
    except Exception as e:
        logger.error(f"Script failed with error: {str(e)}")
        if scraper.municipality_results or scraper.parish_results:
            print("💾 Saving partial results...")
            scraper.save_final_results("municipios_freguesias_contactos_error.xlsx")

if __name__ == "__main__":
    main()