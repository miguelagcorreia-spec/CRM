import os
import csv
import openpyxl
import re

EXCEL_FILE = "planilha-50-escritorios.xlsx"
CSV_FILE = "planilha-adv.csv"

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
    filtered_out_count = 0

    # Read CSV
    try:
        f = open(CSV_FILE, encoding='utf-8', errors='ignore')
        reader = csv.reader(f)
    except Exception as e:
        print(f"Error opening CSV: {e}")
        return

    csv_headers = next(reader)
    
    for row_idx, row in enumerate(reader, start=2):
        if not row:
            continue
            
        # Ensure we have enough columns
        if len(row) < 14:
            continue
            
        maps_link = row[0].strip()
        nome_empresa = row[1].strip()
        nota_google = row[2].strip()
        num_avaliacoes_raw = row[3].strip()
        tipo_negocio = row[4].strip()
        endereco = row[8].strip()
        horario_1 = row[9].strip()
        horario_2 = row[10].strip()
        horario_3 = row[11].strip()
        telefone = row[12].strip()
        site_raw = row[13].strip()
        
        comment_1 = row[19].strip() if len(row) > 19 else ""
        comment_2 = row[20].strip() if len(row) > 20 else ""
        comment_3 = row[21].strip() if len(row) > 21 else ""

        if not nome_empresa:
            continue

        # 1. Filter: Only Lawyers (Advogados)
        tipo_negocio_lower = tipo_negocio.lower()
        is_lawyer = any(k in tipo_negocio_lower for k in ['adv', 'jurid', 'juríd'])
        if not is_lawyer:
            filtered_out_count += 1
            continue

        # 2. Check for duplicates
        if nome_empresa.lower() in existing_names:
            skipped_count += 1
            continue

        # Parse Site status
        # If url has facebook, instagram, linktree, wix, etc. or is empty
        site_val = ""
        presenca_digital = ""
        qualidade_site = ""
        oportunidade = ""
        prioridade = ""
        sugestao_msg = ""
        
        site_lower = site_raw.lower()
        
        if not site_raw:
            site_val = "❌ Sem site"
            presenca_digital = "Sem site próprio ativo."
            qualidade_site = "🔴 Inexistente"
            oportunidade = "Criar site profissional de alta conversão para atrair mais clientes do Google"
            prioridade = "🔴 ALTA"
            sugestao_msg = f"Olá {nome_empresa}, vi que seu escritório não tem um site profissional ativo. Podemos desenvolver um site moderno e focado em captação de clientes para você?"
        elif "instagram.com" in site_lower:
            site_val = "❌ Sem site (só Instagram)"
            presenca_digital = "Apenas Instagram. Fragilidade digital."
            qualidade_site = "🔴 Inexistente"
            oportunidade = "Criar site profissional próprio para passar mais autoridade"
            prioridade = "🔴 ALTA"
            sugestao_msg = f"Olá {nome_empresa}, vejo que usam o Instagram, mas para advocacia um site próprio transmite muito mais segurança aos clientes. Quer ver um modelo pronto?"
        elif "facebook.com" in site_lower:
            site_val = "❌ Sem site (só Facebook)"
            presenca_digital = "Apenas Facebook. Presença digital fraca."
            qualidade_site = "🔴 Inexistente"
            oportunidade = "Criar site profissional focado em conversão"
            prioridade = "🔴 ALTA"
            sugestao_msg = f"Olá {nome_empresa}, a página do Facebook ajuda, mas um site profissional no Google atrai muito mais clientes qualificados. Vamos conversar?"
        elif "linktr.ee" in site_lower or "linktr" in site_lower:
            site_val = "❌ Linktree (sem site próprio)"
            presenca_digital = "Sem site próprio. Apenas Linktree."
            qualidade_site = "🔴 Fraco"
            oportunidade = "Substituir Linktree por site profissional de alta conversão"
            prioridade = "🔴 ALTA"
            sugestao_msg = f"Olá {nome_empresa}, vi que usam o Linktree no perfil. Um site profissional próprio passa muito mais autoridade para o escritório. Podemos criar um para vocês?"
        else:
            site_val = clean_url(site_raw)
            presenca_digital = "Site próprio ativo."
            qualidade_site = "🟢 Ativo"
            oportunidade = "Otimizar velocidade do site, SEO local e conversão de leads"
            prioridade = "🟡 MÉDIA"
            sugestao_msg = f"Olá {nome_empresa}, visitei o site do seu escritório e vi que podemos otimizar a velocidade e a conversão de leads dele. Vamos conversar?"

        # Clean number of reviews
        num_avaliacoes = re.sub(r'[^\d]', '', num_avaliacoes_raw)
        
        # Format Google rating (replacing dot with comma)
        rating = nota_google.replace('.', ',')

        # Gather leftovers (sobras) for Observações
        leftovers = []
        leftovers.append("[Origem: Planilha ADV]")
        if maps_link:
            leftovers.append(f"Link do Maps: {maps_link}")
        
        horarios = " ".join([horario_1, horario_2, horario_3]).strip()
        # Clean multiple spaces or dots
        horarios = re.sub(r'\s+', ' ', horarios)
        horarios = re.sub(r'·', '', horarios).strip()
        if horarios:
            leftovers.append(f"Horário: {horarios}")
            
        full_comment = " ".join([comment_1, comment_2, comment_3]).strip()
        # Clean comment quotes
        full_comment = full_comment.replace('""', '"').strip()
        if full_comment:
            leftovers.append(f"Comentário em Destaque: {full_comment}")
            
        if site_raw and site_val.startswith("❌"):
            leftovers.append(f"Link de Origem: {site_raw}")

        observacoes_crm_val = "\n".join(leftovers)

        # Build row data
        new_row_data = {
            "Nome da Empresa": nome_empresa,
            "Endereço": endereco,
            "Bairro": "",
            "Cidade": "Campinas",
            "Nota Google": rating,
            "Nº Avaliações": num_avaliacoes,
            "Telefone/WhatsApp": telefone,
            "Instagram": "",
            "Site": site_val,
            "Tipo de Negócio": tipo_negocio,
            "Presença Digital": presenca_digital,
            "Qualidade do Site": qualidade_site,
            "Perfil Google": "🟢 Ativo" if num_avaliacoes else "",
            "Oportunidade de Melhoria": oportunidade,
            "Prioridade de Contato": prioridade,
            "Sugestão de Mensagem": sugestao_msg,
            "Prospectado": "Não",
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

        existing_names.add(nome_empresa.lower())
        added_count += 1

    f.close()
    
    # Save the workbook
    wb.save(EXCEL_FILE)
    
    print(f"Merge completed successfully!")
    print(f"Added: {added_count} lawyers")
    print(f"Skipped (Duplicates): {skipped_count}")
    print(f"Filtered out (Non-lawyers): {filtered_out_count}")

if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    run_merge()
