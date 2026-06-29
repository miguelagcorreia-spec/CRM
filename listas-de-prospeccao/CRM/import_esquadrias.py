import os
import csv
import openpyxl
import re
import glob

EXCEL_FILE = os.path.join("..", "Esquadrias", "planilha-esquadrias.xlsx")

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

def get_city_name(filepath):
    basename = os.path.basename(filepath).lower()
    name_without_ext = os.path.splitext(basename)[0]
    
    if "maringa" in name_without_ext:
        return "Maringá"
    elif "barueri" in name_without_ext:
        return "Barueri"
    elif "cascavel" in name_without_ext:
        return "Cascavel"
    elif "londrina" in name_without_ext:
        return "Londrina"
    elif "ponta_grossa" in name_without_ext:
        return "Ponta Grossa"
    elif "sao_jose" in name_without_ext:
        return "São José dos Pinhais"
    elif "sorocaba" in name_without_ext:
        return "Sorocaba"
        
    # Fallback parsing
    parts = name_without_ext.split("_")
    if len(parts) >= 3:
        return " ".join(parts[2:]).title()
    return "Outra"

def run_import():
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
        try:
            wb.save(EXCEL_FILE)
        except PermissionError:
            print(f"Error: Cannot create/save Excel file. Please close {EXCEL_FILE} if it is open.")
            return
    
    # Load CRM Excel
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
    except PermissionError:
        print(f"Error: Cannot read Excel file. Please close {EXCEL_FILE} if it is open.")
        return
    except Exception as e:
        print(f"Error opening Excel file: {e}")
        return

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

    # Find all CSV files in Esquadrias directory
    esquadrias_dir = os.path.join("..", "Esquadrias")
    csv_pattern = os.path.join(esquadrias_dir, "prospec*.csv")
    csv_files = glob.glob(csv_pattern)
    
    if not csv_files:
        print(f"No CSV files found in {esquadrias_dir} matching prospec*.csv")
        return

    print(f"Found {len(csv_files)} CSV files to process.")
    total_added = 0
    total_skipped = 0

    for csv_file in csv_files:
        city = get_city_name(csv_file)
        print(f"Processing: {os.path.basename(csv_file)} (Resolved City: {city})")
        
        added_count = 0
        skipped_count = 0

        # Read CSV
        try:
            # First try utf-8-sig
            with open(csv_file, encoding='utf-8-sig', errors='ignore') as f:
                reader = list(csv.DictReader(f))
        except Exception as e:
            print(f"  Error reading CSV file {csv_file}: {e}")
            continue

        if not reader:
            print("  Empty file or cannot parse columns.")
            continue

        # Detect layout format by checking headers
        headers = reader[0].keys()
        is_scraped = "qBF1Pd" in headers

        for row in reader:
            if is_scraped:
                nome_val = row.get("qBF1Pd", "")
                if nome_val is None:
                    continue
                nome_val = nome_val.strip()
                if not nome_val:
                    continue
                
                if nome_val.lower() in existing_names:
                    skipped_count += 1
                    continue
                
                address = row.get("W4Efsd 4", "") or ""
                bairro = ""
                if address:
                    # Clean up and extract neighborhood if possible
                    parts = [p.strip() for p in address.split(",")]
                    if len(parts) >= 3:
                        bairro = parts[-2]
                
                reviews_raw = row.get("UY7F9", "") or ""
                reviews = re.sub(r'\D', '', reviews_raw) if reviews_raw else ""
                
                site_raw = row.get("lcr4fd href", "") or ""
                instagram = ""
                site = ""
                if site_raw:
                    if "instagram.com" in site_raw.lower():
                        instagram = site_raw
                    else:
                        site = site_raw
                
                tipo = row.get("W4Efsd", "") or ""
                presenca = "Média" if site else "Muito fraca"
                qualidade = "Médio" if site else "Inexistente"
                
                new_row_data = {
                    "Nome da Empresa": nome_val,
                    "Endereço": address,
                    "Bairro": bairro,
                    "Cidade": city,
                    "Nota Google": row.get("MW4etd", "") or "",
                    "Nº Avaliações": reviews,
                    "Telefone/WhatsApp": format_phone(row.get("UsdlK", "") or ""),
                    "Instagram": instagram,
                    "Site": site,
                    "Tipo de Negócio": tipo,
                    "Presença Digital": presenca,
                    "Qualidade do Site": qualidade,
                    "Perfil Google": "",
                    "Oportunidade de Melhoria": "",
                    "Prioridade de Contato": "Média",
                    "Sugestão de Mensagem": "",
                    "Prospectado": "Não",
                    "Observações": "",
                    "Objeções": "",
                    "Data de Follow-up": "",
                    "Tags": "",
                    "Follow-up Realizado": ""
                }
            else:
                nome_val = (row.get("Nome da Empresa") or row.get("Nome da empresa") or row.get("Nome") or "")
                if nome_val is None:
                    continue
                nome_val = nome_val.strip()
                if not nome_val:
                    continue
                    
                if nome_val.lower() in existing_names:
                    skipped_count += 1
                    continue

                nota = row.get("Nota Google") or row.get("Nota no Google") or row.get("Nota") or ""
                num_av = row.get("Nº Avaliações") or row.get("Nº de Avaliações") or row.get("Avaliações") or ""
                prioridade = row.get("Prioridade de Contato") or row.get("Prioridade") or ""
                qualidade = row.get("Qualidade do Site") or row.get("Status do Site") or ""

                # Prepare new row mapping
                new_row_data = {
                    "Nome da Empresa": nome_val,
                    "Endereço": row.get("Endereço", "") or "",
                    "Bairro": row.get("Bairro", "") or "",
                    "Cidade": city,
                    "Nota Google": nota,
                    "Nº Avaliações": num_av,
                    "Telefone/WhatsApp": format_phone(row.get("Telefone/WhatsApp") or row.get("Telefone") or row.get("WhatsApp") or ""),
                    "Instagram": row.get("Instagram", "") or "",
                    "Site": row.get("Site", "") or row.get("Website", "") or "",
                    "Tipo de Negócio": row.get("Tipo de Negócio") or row.get("Segmento") or row.get("Tipo") or "",
                    "Presença Digital": row.get("Presença Digital", "") or "",
                    "Qualidade do Site": qualidade,
                    "Perfil Google": row.get("Perfil Google", "") or "",
                    "Oportunidade de Melhoria": row.get("Oportunidade de Melhoria", "") or "",
                    "Prioridade de Contato": prioridade,
                    "Sugestão de Mensagem": row.get("Sugestão de Mensagem", "") or "",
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
            
            existing_names.add(nome_val.lower())
            added_count += 1

        print(f"  Result: {added_count} added, {skipped_count} skipped.")
        total_added += added_count
        total_skipped += skipped_count

    # Try saving
    try:
        wb.save(EXCEL_FILE)
        print(f"\nImport finished! Saved changes to {EXCEL_FILE}.")
        print(f"Total leads added: {total_added}, skipped: {total_skipped}.")
    except PermissionError:
        print(f"\nCRITICAL ERROR: Permission denied when saving to {EXCEL_FILE}.")
        print("Please CLOSE the Excel spreadsheet if you have it open and try running the script again.\n")
    except Exception as e:
        print(f"\nError saving Excel file: {e}")

if __name__ == "__main__":
    run_import()

