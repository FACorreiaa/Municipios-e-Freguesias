# Freguesias e Municipios Scraper Documentation

## Overview
This scraper collects contact information for **all 3000+ Portuguese freguesias** (civil parishes).

Inside the folder "Final Resume" there is data of Municipals and Freguesias from Portugal. 
freguesias_completa.xlsx should be the final file for freguesias but its missing the Contacto para Compras/Aprovisionamento e Contacto para Segurança no Trabalho that others have. 
Is there a way you can either do a web search and fill data data or copy paste from the other files to the correct "Freguesias" column of reguesias_completa.xlsx?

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

The final file with all the correct data should be reguesias_completa.xlsx . Municipios.xlsx is already complete. 