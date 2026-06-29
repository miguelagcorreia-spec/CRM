import os
import csv
import openpyxl
import re

EXCEL_FILE = "planilha-50-escritorios.xlsx"
CSV_FILE = "Leads Gizar - 2023_2024.xlsx - Prospeccao-Ativa.csv"

def format_phone(phone_str):
    phone_str = phone_str.strip()
    if not phone_str:
        return ""
    
    # Extract only digits
    digits = re.sub(r'\D', '', phone_str)
    
    # Handle wa.me/55... or 55...
    if digits.startswith("55") and len(digits) > 10:
        digits = digits[2:]
        
    if len(digits) == 11:  # (XX) XXXXX-XXXX
        return f"({digits[0:2]}) {digits[2:7]}-{digits[7:11]}"
    elif len(digits) == 10:  # (XX) XXXX-XXXX
        return f"({digits[0:2]}) {digits[2:6]}-{digits[6:10]}"
    
    # Fallback to original string if not matching standard format
    return phone_str

def clean_url(url_str):
    url_str = url_str.strip()
    if not url_str:
        return ""
    # Strip protocols and www.
    cleaned = re.sub(r'^https?://', '', url_str, flags=re.IGNORECASE)
    cleaned = re.sub(r'^www\.', '', cleaned, flags=re.IGNORECASE)
    return cleaned.rstrip('/')

def run_merge():
    if not os.path.exists(EXCEL_FILE):
        print(f"Error: {EXCEL_FILE} not found.")
        return

    if not os.path.exists(CSV_FILE):
        print(f"Error: {CSV_FILE} not found.")
        return

    # Load CRM Excel
    wb = openpyxl.load_workbook(EXCEL_FILE)
    sheet = wb.active
    
    headers = [cell.value for cell in sheet[1]]
    header_indices = {h: i for i, h in enumerate(headers)}
    
    # Read existing company names to avoid duplicates
    existing_names = set()
    name_col_idx = header_indices.get("Nome da Empresa")
    if name_col_idx is not None:
        for r in range(2, sheet.max_row + 1):
            val = sheet.cell(row=r, column=name_col_idx + 1).value
            if val:
                existing_names.add(str(val).strip().lower())

    added_count = 0
    skipped_count = 0
    non_lawyers_count = 0

    # Read CSV
    try:
        f = open(CSV_FILE, encoding='utf-8', errors='ignore')
        reader = csv.reader(f)
    except Exception as e:
        print(f"Error opening CSV: {e}")
        return

    csv_headers = next(reader)
    # The first column might have no header name (Date)
    
    for row_idx, row in enumerate(reader, start=2):
        if not row:
            continue
            
        # Ensure we have enough columns
        while len(row) < 13:
            row.append("")
            
        date_val = row[0].strip()
        nome_val = row[1].strip()
        nicho_val = row[2].strip()
        anotacoes_val = row[3].strip()
        whatsapp_val = row[4].strip()
        link_lp_val = row[5].strip()
        atendente_val = row[6].strip()
        site_ativo_val = row[7].strip()
        audio_video_val = row[8].strip()
        respondeu_val = row[9].strip()
        reuniao_val = row[10].strip()
        sugestao_lp_val = row[11].strip()
        obs_val = row[12].strip()

        # 1. Filter: Only Lawyers (Advogados)
        nicho_lower = nicho_val.lower()
        is_lawyer = any(k in nicho_lower for k in ['adv', 'jurid', 'juríd'])
        if not is_lawyer:
            non_lawyers_count += 1
            continue

        # Check name
        if not nome_val:
            continue
            
        # 2. Check for duplicates
        if nome_val.lower() in existing_names:
            skipped_count += 1
            continue

        # Determine if site is active
        is_site_active = site_ativo_val.upper() == "SIM"
        
        # Format Site field
        if is_site_active and link_lp_val:
            site_field_val = clean_url(link_lp_val)
            presenca_digital = "Site próprio ativo."
            qualidade_site = "🟢 Ativo"
            oportunidade = "Otimizar site e SEO para melhor conversão"
            prioridade = "🟡 MÉDIA"
            sugestao_msg = f"Olá {nome_val}, visitei o site do seu escritório e vi que podemos otimizar a velocidade e a conversão de leads dele. Vamos conversar?"
        else:
            site_field_val = "❌ Sem site"
            presenca_digital = "Sem site próprio ativo."
            qualidade_site = "🔴 Inexistente"
            oportunidade = "Criar site profissional de alta conversão para atrair mais clientes do Google"
            prioridade = "🔴 ALTA"
            sugestao_msg = f"Olá {nome_val}, vi que seu escritório não tem um site profissional ativo. Podemos desenvolver um site moderno e focado em captação de clientes para você?"

        # Gather leftovers (sobras) for Observações
        leftovers = []
        leftovers.append("[Origem: Leads Gizar]")
        if date_val:
            leftovers.append(f"Data de Captação: {date_val}")
        if nicho_val:
            leftovers.append(f"Nicho/Profissão: {nicho_val}")
        if anotacoes_val:
            leftovers.append(f"Anotações: {anotacoes_val}")
        if link_lp_val and not is_site_active:
            leftovers.append(f"Link da LP (Inativa): {link_lp_val}")
        if atendente_val:
            leftovers.append(f"Atendente: {atendente_val}")
        if audio_video_val:
            leftovers.append(f"Áudio/Vídeo Enviado: {audio_video_val}")
        if respondeu_val:
            leftovers.append(f"Respondeu: {respondeu_val}")
        if reuniao_val:
            leftovers.append(f"Reunião Marcada: {reuniao_val}")
        if sugestao_lp_val:
            leftovers.append(f"Sugestão de LP: {sugestao_lp_val}")
        if obs_val:
            leftovers.append(f"Observações Originais: {obs_val}")

        observacoes_crm_val = "\n".join(leftovers)

        # Prospectado status
        prospectado_val = "Sim" if audio_video_val.upper() == "SIM" or respondeu_val.upper() == "SIM" else "Não"

        # Build row dictionary mapped to Excel headers
        new_row_data = {
            "Nome da Empresa": nome_val,
            "Endereço": "",
            "Bairro": "",
            "Cidade": "",
            "Nota Google": "",
            "Nº Avaliações": "",
            "Telefone/WhatsApp": format_phone(whatsapp_val),
            "Instagram": "",
            "Site": site_field_val,
            "Tipo de Negócio": nicho_val,
            "Presença Digital": presenca_digital,
            "Qualidade do Site": qualidade_site,
            "Perfil Google": "",
            "Oportunidade de Melhoria": oportunidade,
            "Prioridade de Contato": prioridade,
            "Sugestão de Mensagem": sugestao_msg,
            "Prospectado": prospectado_val,
            "Observações": observacoes_crm_val,
            "Objeções": "",
            "Data de Follow-up": ""
        }

        # Write to sheet
        next_row_idx = sheet.max_row + 1
        for h, val in new_row_data.items():
            if h in header_indices:
                col_idx = header_indices[h] + 1
                sheet.cell(row=next_row_idx, column=col_idx, value=val)

        # Add to existing names to prevent duplicates within the same run
        existing_names.add(nome_val.lower())
        added_count += 1

    f.close()
    
    # Save the workbook
    wb.save(EXCEL_FILE)
    
    print(f"Merge completed successfully!")
    print(f"Added: {added_count} new lawyers")
    print(f"Skipped (Duplicates): {skipped_count}")
    print(f"Filtered out (Non-lawyers): {non_lawyers_count}")

if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    run_merge()
