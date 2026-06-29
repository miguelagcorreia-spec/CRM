import os
import csv
import openpyxl
import re
import requests
import json
import sys

EXCEL_FILE = os.path.join("..", "Psicologas", "planilha-psicologas.xlsx")
CSV_FILE = os.path.join("..", "Psicologas", "psicologas_ponta_grossa.csv")

def format_phone(phone_str):
    if not phone_str:
        return ""
    phone_str = phone_str.strip()
    # Extract only digits
    digits = re.sub(r'\D', '', phone_str)
    
    # Handle wa.me/55... or 55...
    if digits.startswith("55") and len(digits) > 10:
        digits = digits[2:]
        
    if len(digits) == 11:  # (XX) XXXXX-XXXX
        return f"({digits[0:2]}) {digits[2:7]}-{digits[7:11]}"
    elif len(digits) == 10:  # (XX) XXXX-XXXX
        return f"({digits[0:2]}) {digits[2:6]}-{digits[6:10]}"
    
    return phone_str

def check_website(url):
    """
    Checks if a website works.
    Returns (works_bool, final_url_or_reason)
    """
    if not url:
        return False, "Sem site"
    
    url = url.strip()
    if not url.startswith("http://") and not url.startswith("https://"):
        # Try to prepend https://
        test_url = "https://" + url
    else:
        test_url = url
        
    # Check if doctoralia
    if "doctoralia.com.br" in test_url.lower():
        return False, "Doctoralia"
        
    # Check if instagram
    if "instagram.com" in test_url.lower():
        return False, "Instagram"
        
    try:
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
        }
        # 5 seconds timeout
        r = requests.get(test_url, timeout=5, headers=headers, allow_redirects=True)
        if r.status_code < 400:
            return True, test_url
        else:
            return False, f"Erro HTTP {r.status_code}"
    except Exception as e:
        # Try http if https failed and wasn't originally http
        if not url.startswith("http://") and not url.startswith("https://"):
            try:
                test_url_http = "http://" + url
                r = requests.get(test_url_http, timeout=5, headers=headers, allow_redirects=True)
                if r.status_code < 400:
                    return True, test_url_http
            except Exception:
                pass
        return False, "Inacessível"

def run_import():
    if not os.path.exists(EXCEL_FILE):
        print(f"Error: {EXCEL_FILE} not found.")
        return

    if not os.path.exists(CSV_FILE):
        print(f"Error: {CSV_FILE} not found.")
        return

    print("Loading Excel file...")
    # Load CRM Excel
    wb = openpyxl.load_workbook(EXCEL_FILE)
    sheet = wb.active
    
    headers = [cell.value for cell in sheet[1]]
    header_indices = {h: i for i, h in enumerate(headers)}
    
    # Read existing names to avoid duplicates
    existing_names = set()
    name_col_idx = header_indices.get("Nome da Empresa")
    if name_col_idx is not None:
        for r in range(2, sheet.max_row + 1):
            val = sheet.cell(row=r, column=name_col_idx + 1).value
            if val:
                existing_names.add(str(val).strip().lower())

    added_count = 0
    skipped_count = 0

    print("Opening CSV file...")
    # Read CSV
    try:
        f = open(CSV_FILE, encoding='utf-8-sig', errors='ignore')
        reader = csv.DictReader(f)
    except Exception as e:
        print(f"Error opening CSV: {e}")
        return

    rows = list(reader)
    total_rows = len(rows)
    print(f"Total rows in CSV to process: {total_rows}")

    for idx, row in enumerate(rows):
        nome_val = row.get("qBF1Pd", "").strip()
        if not nome_val:
            continue
            
        if nome_val.lower() in existing_names:
            skipped_count += 1
            continue

        print(f"[{idx+1}/{total_rows}] Processing {nome_val}...")

        # Extract values
        address = row.get("W4Efsd 4", "").strip()
        rating_str = row.get("MW4etd", "").strip()
        reviews_str = row.get("UY7F9", "").strip()
        phone_raw = row.get("UsdlK", "").strip()
        site_raw = row.get("lcr4fd href", "").strip()
        business_type = row.get("W4Efsd", "").strip()

        # Parse Rating & Reviews
        rating = rating_str
        reviews = 0
        if reviews_str:
            # Extract digits from e.g. "(148)" or "148"
            match = re.search(r'\d+', reviews_str)
            if match:
                reviews = int(match.group())

        # Clean phone
        phone = format_phone(phone_raw)

        # Check website
        instagram = ""
        website_to_save = ""
        website_works = False
        website_status = "Não tem site"

        if site_raw:
            if "instagram.com" in site_raw.lower():
                instagram = site_raw
                website_status = "Não tem site"
                website_to_save = "Não tem site"
            elif "doctoralia.com.br" in site_raw.lower():
                website_status = "Não tem site"
                website_to_save = "Não tem site"
            else:
                # Test website
                print(f"  Testing site: {site_raw} ...")
                works, res_url = check_website(site_raw)
                if works:
                    website_works = True
                    website_to_save = res_url
                    website_status = "Bom"
                else:
                    website_to_save = site_raw
                    if res_url == "Doctoralia":
                        website_status = "Não tem site"
                        website_to_save = "Não tem site"
                    elif res_url == "Instagram":
                        instagram = site_raw
                        website_status = "Não tem site"
                        website_to_save = "Não tem site"
                    else:
                        website_status = "Fora do ar"

        # Classification
        # 1. Presença Digital
        if website_status == "Não tem site" or website_status == "Fora do ar":
            if reviews >= 20:
                presenca_digital = "Média - bom Google sem site"
            elif reviews > 0:
                presenca_digital = "Fraca - sem site"
            else:
                presenca_digital = "Fraca - sem site e sem avaliações"
        else:
            if reviews >= 100:
                presenca_digital = "Ótima - referência local"
            elif reviews >= 30:
                presenca_digital = "Boa - bom Google e site"
            elif reviews >= 10:
                presenca_digital = "Média - bom Google e site"
            else:
                presenca_digital = "Média - bom Google poucas avaliações"

        # 2. Perfil Google
        if not rating_str or rating_str == "Sem avaliação" or reviews == 0:
            perfil_google = "Abandonado"
        elif reviews < 15:
            perfil_google = "Fraco"
        elif reviews < 50:
            perfil_google = "Médio"
        else:
            perfil_google = "Excelente"

        # 3. Prioridade de Contato
        if (website_status == "Não tem site" or website_status == "Fora do ar") and reviews >= 15:
            prioridade = "Alta"
        elif rating_str and rating_str != "Sem avaliação" and float(rating_str.replace(',', '.')) < 4.5 and reviews >= 10:
            prioridade = "Alta"
        elif reviews < 10:
            prioridade = "Alta"
        elif not website_works:
            prioridade = "Alta"
        elif reviews < 80:
            prioridade = "Média"
        else:
            prioridade = "Baixa"

        # 4. Oportunidade de Melhoria
        if website_status == "Não tem site":
            if reviews >= 15:
                oportunidade = "Sem site próprio - perde pacientes que pesquisam antes de ligar"
            else:
                oportunidade = "Sem site próprio e pouca visibilidade online"
        elif website_status == "Fora do ar":
            oportunidade = "Site fora do ar - erro de carregamento prejudica reputação"
        else:
            if reviews >= 50:
                oportunidade = "Pode otimizar para IA e aumentar conversão do site"
            else:
                oportunidade = "Poucas avaliações; site precisa de SEO local"

        # 5. Sugestão de Mensagem
        sugestao = ""
        primeiro_nome = nome_val.split()[0] if nome_val else ""
        if website_status == "Não tem site":
            if reviews >= 15:
                sugestao = f"Oi {primeiro_nome}! Seu perfil no Google é ótimo com {reviews} avaliações, mas sem site você perde pacientes que querem saber mais antes de ligar. Posso criar sua página profissional!"
            else:
                sugestao = f"Olá {primeiro_nome}! Seu consultório tem muito potencial mas está pouco visível online. Uma página e estratégia de Google podem trazer muito mais pacientes. Quer saber mais?"
        elif website_status == "Fora do ar":
            sugestao = f"Oi {primeiro_nome}! Vi que o link do seu site no Google está fora do ar. Isso afasta pacientes que tentam agendar. Posso te ajudar a corrigir isso e criar uma página estável!"
        else:
            if reviews >= 50:
                sugestao = f"Olá {primeiro_nome}! Seu perfil ({rating} com {reviews} avaliações) é excelente! Para aparecer nas pesquisas de IA e converter ainda mais, posso otimizar sua presença digital. Vamos conversar?"
            else:
                sugestao = f"Oi {primeiro_nome}! Seu perfil está ótimo ({rating}⭐). Para atrair mais pacientes via Google e IA, posso melhorar sua presença digital e SEO local. Posso te apresentar uma proposta?"

        # Prepare new row mapping
        new_row_data = {
            "Nome da Empresa": nome_val,
            "Endereço": address,
            "Bairro": "",
            "Cidade": "Ponta Grossa",
            "Nota Google": rating,
            "Nº Avaliações": reviews,
            "Telefone/WhatsApp": phone,
            "Instagram": instagram if instagram else "Não encontrado",
            "Site": website_to_save if website_to_save else "Não tem site",
            "Tipo de Negócio": business_type if business_type else "Psicólogo",
            "Presença Digital": presenca_digital,
            "Qualidade do Site": website_status,
            "Perfil Google": perfil_google,
            "Oportunidade de Melhoria": oportunidade,
            "Prioridade de Contato": prioridade,
            "Sugestão de Mensagem": sugestao,
            "Prospectado": "Não",
            "Observações": "",
            "Objeções": "",
            "Data de Follow-up": "",
            "Tags": "",
            "Follow-up Realizado": ""
        }

        # Write to sheet
        next_row_idx = sheet.max_row + 1
        for h, val in new_row_data.items():
            if h in header_indices:
                col_idx = header_indices[h] + 1
                sheet.cell(row=next_row_idx, column=col_idx, value=val)

        existing_names.add(nome_val.lower())
        added_count += 1

    f.close()
    
    print("Saving Excel file...")
    wb.save(EXCEL_FILE)
    
    print(f"Import completed successfully!")
    print(f"Added: {added_count} new psychologists from Ponta Grossa")
    print(f"Skipped (Duplicates): {skipped_count}")
    print(f"Total in CRM: {sheet.max_row - 1}")

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding='utf-8')
    run_import()
