import os
import csv
import openpyxl

EXCEL_FILE = "planilha-50-escritorios.xlsx"
CSV_FILE = "prospecção_advocacia_campinas_75.csv"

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

    # Read CSV
    try:
        f = open(CSV_FILE, encoding='utf-8', errors='ignore')
        reader = csv.reader(f)
    except Exception as e:
        print(f"Error opening CSV: {e}")
        return

    csv_headers = next(reader)
    # Map CSV headers to indices
    csv_header_map = {h.strip(): idx for idx, h in enumerate(csv_headers)}

    for row in reader:
        if not row:
            continue
            
        nome_empresa = row[csv_header_map["Nome da Empresa"]].strip()
        if not nome_empresa:
            continue
            
        # Check for duplicates
        if nome_empresa.lower() in existing_names:
            skipped_count += 1
            continue

        # Extract values
        endereco = row[csv_header_map["Endereço"]].strip()
        cidade = row[csv_header_map["Cidade"]].strip()
        nota_google = row[csv_header_map["Nota Google"]].strip()
        num_avaliacoes = row[csv_header_map["Nº Avaliações"]].strip()
        telefone = row[csv_header_map["Telefone/WhatsApp"]].strip()
        instagram = row[csv_header_map["Instagram"]].strip() if "Instagram" in csv_header_map else ""
        site_raw = row[csv_header_map["Site"]].strip()
        tipo_negocio = row[csv_header_map["Tipo de Negócio"]].strip()
        presenca_digital = row[csv_header_map["Presença Digital"]].strip()
        qualidade_site = row[csv_header_map["Qualidade do Site"]].strip()
        perfil_google = row[csv_header_map["Perfil Google"]].strip()
        oportunidade = row[csv_header_map["Oportunidade de Melhoria"]].strip()
        prioridade = row[csv_header_map["Prioridade de Contato"]].strip()
        sugestao_msg = row[csv_header_map["Sugestão de Mensagem"]].strip()

        # Format site based on status
        if "não" in site_raw.lower() or "nao" in site_raw.lower():
            site_val = "❌ Sem site"
        else:
            site_val = site_raw  # Keep "Sim (verificar URL)" or other values

        # Construct row
        new_row_data = {
            "Nome da Empresa": nome_empresa,
            "Endereço": endereco,
            "Bairro": "",
            "Cidade": cidade or "Campinas",
            "Nota Google": nota_google,
            "Nº Avaliações": num_avaliacoes,
            "Telefone/WhatsApp": telefone,
            "Instagram": instagram or "—",
            "Site": site_val,
            "Tipo de Negócio": tipo_negocio,
            "Presença Digital": presenca_digital,
            "Qualidade do Site": qualidade_site,
            "Perfil Google": perfil_google,
            "Oportunidade de Melhoria": oportunidade,
            "Prioridade de Contato": prioridade,
            "Sugestão de Mensagem": sugestao_msg,
            "Prospectado": "Não",
            "Observações": "[Origem: Campinas 75]",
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
    
    # Save workbook
    wb.save(EXCEL_FILE)
    
    print(f"Merge completed successfully!")
    print(f"Added: {added_count} leads")
    print(f"Skipped (Duplicates): {skipped_count}")

if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    run_merge()
