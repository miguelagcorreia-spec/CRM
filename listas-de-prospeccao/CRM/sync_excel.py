import sys
import os
import json
import openpyxl

EXCEL_FILE = ""

def load_data():
    if not os.path.exists(EXCEL_FILE):
        print(json.dumps({"error": f"File {EXCEL_FILE} not found."}))
        return

    wb = openpyxl.load_workbook(EXCEL_FILE)
    sheet = wb.active

    # Check and add columns if they don't exist
    headers = [cell.value for cell in sheet[1]]
    
    extra_headers = ["Prospectado", "Observações", "Objeções", "Data de Follow-up", "Tags", "Follow-up Realizado"]
    modified = False
    for eh in extra_headers:
        if eh not in headers:
            headers.append(eh)
            sheet.cell(row=1, column=len(headers), value=eh)
            modified = True
            
    if modified:
        try:
            wb.save(EXCEL_FILE)
        except PermissionError:
            pass # Keep going, even if we cannot save the added extra headers right now
        except Exception:
            pass


    data = []
    # Read rows
    for r in range(2, sheet.max_row + 1):
        row_data = {}
        empty_row = True
        for c in range(1, len(headers) + 1):
            val = sheet.cell(row=r, column=c).value
            if val is not None:
                empty_row = False
            # Stringify everything for simplicity except numbers if needed, but strings are fine
            row_data[headers[c-1]] = val if val is not None else ""
        if not empty_row:
            data.append(row_data)

    print(json.dumps(data, ensure_ascii=False))

def save_data(json_str):
    if not os.path.exists(EXCEL_FILE):
        print(json.dumps({"error": f"File {EXCEL_FILE} not found."}))
        return

    try:
        records = json.loads(json_str)
    except Exception as e:
        print(json.dumps({"error": f"Invalid JSON input: {str(e)}"}))
        return

    wb = openpyxl.load_workbook(EXCEL_FILE)
    sheet = wb.active

    headers = [cell.value for cell in sheet[1]]
    
    # Ensure headers are there
    extra_headers = ["Prospectado", "Observações", "Objeções", "Data de Follow-up", "Tags", "Follow-up Realizado"]
    modified = False
    for eh in extra_headers:
        if eh not in headers:
            headers.append(eh)
            sheet.cell(row=1, column=len(headers), value=eh)
            modified = True
            
    # Map headers to indices
    header_indices = {h: i+1 for i, h in enumerate(headers)}
    
    # Build dictionary of updates by "Nome da Empresa"
    updates_dict = {}
    for record in records:
        name = record.get("Nome da Empresa")
        if name:
            updates_dict[name.strip()] = record
 
    # Update sheet rows
    for r in range(2, sheet.max_row + 1):
        name_val = sheet.cell(row=r, column=header_indices["Nome da Empresa"]).value
        if name_val:
            name_clean = str(name_val).strip()
            if name_clean in updates_dict:
                up_data = updates_dict[name_clean]
                sheet.cell(row=r, column=header_indices["Prospectado"], value=up_data.get("Prospectado", ""))
                sheet.cell(row=r, column=header_indices["Observações"], value=up_data.get("Observações", ""))
                sheet.cell(row=r, column=header_indices["Objeções"], value=up_data.get("Objeções", ""))
                sheet.cell(row=r, column=header_indices["Data de Follow-up"], value=up_data.get("Data de Follow-up", ""))
                sheet.cell(row=r, column=header_indices["Tags"], value=up_data.get("Tags", ""))
                sheet.cell(row=r, column=header_indices["Follow-up Realizado"], value=up_data.get("Follow-up Realizado", ""))

    try:
        wb.save(EXCEL_FILE)
        print(json.dumps({"status": "success"}))
    except PermissionError:
        print(json.dumps({"error": "A planilha está aberta no Excel ou bloqueada. Feche o Excel e salve novamente no CRM."}))
    except Exception as e:
        print(json.dumps({"error": f"Erro de escrita no arquivo Excel: {str(e)}"}))

 
import base64
import io
import csv

def merge_file(base64_data, filename):
    try:
        file_bytes = base64.b64decode(base64_data)
        
        # Load main sheet
        if not os.path.exists(EXCEL_FILE):
            print(json.dumps({"error": f"Planilha principal {EXCEL_FILE} não encontrada."}))
            return

        wb = openpyxl.load_workbook(EXCEL_FILE)
        sheet = wb.active
        
        headers = [cell.value for cell in sheet[1]]
        header_indices = {h: i+1 for i, h in enumerate(headers)}
        
        # Get existing names to avoid duplicates
        existing_names = set()
        name_col_idx = header_indices.get("Nome da Empresa")
        if name_col_idx:
            for r in range(2, sheet.max_row + 1):
                val = sheet.cell(row=r, column=name_col_idx).value
                if val:
                    existing_names.add(str(val).strip().lower())
                    
        new_records = []
        
        # Parse uploaded file
        if filename.endswith('.xlsx'):
            # Load uploaded xlsx from bytes
            uploaded_wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
            uploaded_sheet = uploaded_wb.active
            uploaded_headers = [cell.value for cell in uploaded_sheet[1]]
            
            for r in range(2, uploaded_sheet.max_row + 1):
                row_record = {}
                empty = True
                for c in range(1, len(uploaded_headers) + 1):
                    val = uploaded_sheet.cell(row=r, column=c).value
                    if val is not None:
                        empty = False
                    row_record[uploaded_headers[c-1]] = val if val is not None else ""
                if not empty:
                    new_records.append(row_record)
                    
        elif filename.endswith('.csv'):
            # Load uploaded csv from bytes
            try:
                csv_text = file_bytes.decode('utf-8')
            except UnicodeDecodeError:
                csv_text = file_bytes.decode('latin1')
                
            # Handle delimiter
            delimiter = ';' if ';' in csv_text.split('\n')[0] else ','
            
            reader = csv.DictReader(io.StringIO(csv_text), delimiter=delimiter)
            for row in reader:
                clean_row = {k.strip() if k else "": v for k, v in row.items()}
                new_records.append(clean_row)
        else:
            print(json.dumps({"error": "Formato de arquivo não suportado. Use .csv ou .xlsx."}))
            return

        # Synonyms mapping (lower case)
        synonyms = {
            "Nome da Empresa": ["nome da empresa", "nome", "empresa", "escritório", "escritorio", "razão social", "razao social", "título", "titulo", "title", "name"],
            "Endereço": ["endereço", "endereco", "address", "rua", "logradouro"],
            "Bairro": ["bairro", "neighborhood", "distrito"],
            "Cidade": ["cidade", "city", "município", "municipio"],
            "Nota Google": ["nota google", "nota", "rating", "estrelas", "stars", "nota do google"],
            "Nº Avaliações": ["nº avaliações", "nº avaliacoes", "numero avaliacoes", "avaliações", "avaliacoes", "reviews", "review count", "nº avaliações google", "avaliações google"],
            "Telefone/WhatsApp": ["telefone/whatsapp", "telefone", "whatsapp", "celular", "contato", "phone", "whats", "tel"],
            "Instagram": ["instagram", "ig", "insta"],
            "Site": ["site", "website", "url", "web page", "página", "pagina"],
            "Tipo de Negócio": ["tipo de negócio", "tipo de negocio", "segmento", "ramo", "categoria", "category", "business type"],
            "Presença Digital": ["presença digital", "presenca digital"],
            "Qualidade do Site": ["qualidade do site", "qualidade site"],
            "Prioridade de Contato": ["prioridade de contato", "prioridade", "priority"],
            "Sugestão de Mensagem": ["sugestão de mensagem", "sugestao de mensagem", "mensagem", "pitch", "texto"]
        }

        # Merge new records into sheet
        added_count = 0
        for rec in new_records:
            # Map keys to match case-insensitively
            rec_lower = {str(k).lower().strip(): v for k, v in rec.items()}
            
            # Find the company name using synonyms
            name = None
            name_syns = synonyms.get("Nome da Empresa")
            for ns in name_syns:
                if ns in rec_lower:
                    name = rec_lower[ns]
                    break
                    
            if not name:
                continue
                
            name_clean = str(name).strip()
            if not name_clean or name_clean.lower() in existing_names:
                continue # Skip duplicate or empty
                
            # Append new row
            new_row_idx = sheet.max_row + 1
            for h in headers:
                # Find matching value in uploaded record using synonyms
                val = ""
                syns = synonyms.get(h, [h.lower().strip()])
                for syn in syns:
                    if syn in rec_lower:
                        val = rec_lower[syn]
                        break
                
                # Default "Cidade" to "Criciúma" if missing or empty
                if h == "Cidade" and not val:
                    val = "Criciúma"
                    
                col_idx = header_indices[h]
                sheet.cell(row=new_row_idx, column=col_idx, value=val)
                
            existing_names.add(name_clean.lower())
            added_count += 1
            
        try:
            wb.save(EXCEL_FILE)
            print(json.dumps({"status": "success", "added": added_count}))
        except PermissionError:
            print(json.dumps({"error": "A planilha está aberta no Excel ou bloqueada. Feche o Excel antes de importar."}))
        except Exception as e:
            print(json.dumps({"error": f"Erro de escrita ao mesclar: {str(e)}"}))

        
    except Exception as e:
        print(json.dumps({"error": f"Erro ao mesclar arquivo: {str(e)}"}))

if __name__ == "__main__":
    # Ensure stdout works correctly with UTF-8
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stdin.reconfigure(encoding='utf-8')
    
    if len(sys.argv) < 2:
        print(json.dumps({"error": "Planilha excel não especificada."}))
        sys.exit(1)
        
    EXCEL_FILE = sys.argv[1]
    
    if len(sys.argv) > 2 and sys.argv[2] == "save":
        input_data = sys.stdin.read()
        save_data(input_data)
    elif len(sys.argv) > 2 and sys.argv[2] == "merge":
        input_data = sys.stdin.read()
        try:
            req_obj = json.loads(input_data)
            merge_file(req_obj.get("fileData"), req_obj.get("filename"))
        except Exception as e:
            print(json.dumps({"error": f"Erro na leitura do JSON: {str(e)}"}))
    else:
        load_data()
