import os
import csv
import openpyxl
import re

EXCEL_FILE = os.path.join("..", "petshops", "planilha-petshops.xlsx")
CSV_FILE = os.path.join("..", "petshops", "prospecao_petshop_cambé.csv")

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

def run_import():
    # Ensure directory exists
    os.makedirs(os.path.dirname(EXCEL_FILE), exist_ok=True)
    
    # If Excel file does not exist, create a blank one with correct headers
    if not os.path.exists(EXCEL_FILE):
        print(f"Excel file not found, creating a new one: {EXCEL_FILE}")
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Prospects"
        headers = [
            "Nome da Empresa", "Endereço", "Bairro", "Cidade", "Nota Google", "Nº Avaliações",
            "Telefone/WhatsApp", "Instagram", "Site", "Tipo de Negócio", "Presença Digital",
            "Qualidade do Site", "Perfil Google", "Oportunidade de Melhoria", "Prioridade de Contato",
            "Sugestão de Mensagem", "Prospectado", "Observações", "Objeções", "Data de Follow-up",
            "Tags", "Follow-up Realizado"
        ]
        sheet.append(headers)
        wb.save(EXCEL_FILE)

    if not os.path.exists(CSV_FILE):
        print(f"Error: {CSV_FILE} not found.")
        return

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

    # Read CSV
    try:
        f = open(CSV_FILE, encoding='utf-8-sig', errors='ignore')
        reader = csv.DictReader(f)
    except Exception as e:
        print(f"Error opening CSV: {e}")
        return

    for row in reader:
        nome_val = row.get("Nome da Empresa", row.get("Nome", "")).strip()
        if not nome_val:
            continue
            
        if nome_val.lower() in existing_names:
            skipped_count += 1
            continue

        # Prepare new row mapping
        new_row_data = {
            "Nome da Empresa": nome_val,
            "Endereço": row.get("Endereço", ""),
            "Bairro": row.get("Bairro", ""),
            "Cidade": row.get("Cidade", "Cambé"), # Defaulting to Cambé since the file is Cambé
            "Nota Google": row.get("Nota Google", ""),
            "Nº Avaliações": row.get("Nº Avaliações", ""),
            "Telefone/WhatsApp": format_phone(row.get("Telefone/WhatsApp", "")),
            "Instagram": row.get("Instagram", ""),
            "Site": row.get("Site", ""),
            "Tipo de Negócio": row.get("Tipo de Negócio", ""),
            "Presença Digital": row.get("Presença Digital", ""),
            "Qualidade do Site": row.get("Qualidade do Site", row.get("Status do Site", "")),
            "Perfil Google": row.get("Perfil Google", ""),
            "Oportunidade de Melhoria": row.get("Oportunidade de Melhoria", ""),
            "Prioridade de Contato": row.get("Prioridade de Contato", row.get("Prioridade", "")),
            "Sugestão de Mensagem": row.get("Sugestão de Mensagem", ""),
            "Prospectado": "Não",
            "Observações": "",
            "Objeções": "",
            "Data de Follow-up": "",
            "Tags": "",
            "Follow-up Realizado": ""
        }

        # Write to sheet
        next_row_idx = sheet.max_row + 1
        for col_name, val in new_row_data.items():
            if col_name in header_indices:
                c_idx = header_indices[col_name] + 1
                sheet.cell(row=next_row_idx, column=c_idx, value=val)
        
        added_count += 1

    wb.save(EXCEL_FILE)
    print(f"Import complete: {added_count} leads added, {skipped_count} skipped.")

if __name__ == "__main__":
    run_import()
