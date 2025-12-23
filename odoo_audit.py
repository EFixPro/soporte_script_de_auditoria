import xmlrpc.client
import ssl
import sys
import pandas as pd
from datetime import datetime

# ==========================================
# CONFIGURATION
# ==========================================
INPUT_FILE = 'list_db.xlsx'
OUTPUT_FILE = 'odoo_audit_results.xlsx'

SERVER_URL = 'http://192.168.50.84:8082'
USERNAME = 'contacto@efixpro.co'
PASSWORD = 'POS060320*client*'

# ==========================================
# SCRIPT
# ==========================================

def get_connection(url, db, username, password):
    """Establishes connection to Odoo and returns uid and models proxy."""
    try:
        # Create an SSL context that ignores certificate validation (optional, use with caution)
        # context = ssl._create_unverified_context()
        
        common = xmlrpc.client.ServerProxy(f'{url}/xmlrpc/2/common') #, context=context)
        uid = common.authenticate(db, username, password, {})
        if not uid:
            print(f"  [ERROR] Authentication failed for {db} @ {url}")
            return None, None
        
        models = xmlrpc.client.ServerProxy(f'{url}/xmlrpc/2/object') #, context=context)
        return uid, models
    except Exception as e:
        print(f"  [ERROR] Connection error for {db} @ {url}: {e}")
        return None, None

def get_pos_dates(models, db, uid, password):
    """Retrieves the first and last order date from pos.order."""
    try:
        # CHECK: Check if module exists/model is accessible
        # First order
        first_order_ids = models.execute_kw(db, uid, password, 'pos.order', 'search', [[['state', 'in', ['paid', 'done', 'invoiced']]]], {'limit': 1, 'order': 'date_order asc'})
        first_date = "N/A"
        if first_order_ids:
            first_order = models.execute_kw(db, uid, password, 'pos.order', 'read', [first_order_ids], {'fields': ['date_order']})
            if first_order:
                first_date = first_order[0].get('date_order', "N/A")

        # Last order
        last_order_ids = models.execute_kw(db, uid, password, 'pos.order', 'search', [[['state', 'in', ['paid', 'done', 'invoiced']]]], {'limit': 1, 'order': 'date_order desc'})
        last_date = "N/A"
        if last_order_ids:
            last_order = models.execute_kw(db, uid, password, 'pos.order', 'read', [last_order_ids], {'fields': ['date_order']})
            if last_order:
                last_date = last_order[0].get('date_order', "N/A")
                
        return first_date, last_date
    except Exception as e:
        # Model might not exist if POS is not installed
        # print(f"  [WARN] Could not fetch POS orders: {e}")
        return "N/A (Error/No POS)", "N/A (Error/No POS)"

def get_last_invoice_date(models, db, uid, password):
    """Retrieves the last posted invoice date (Customer Invoice)."""
    try:
        # Using account.move for Odoo 13+. For older versions, this might need fallback to account.invoice
        # type='out_invoice' is for Customer Invoices
        domain = [['state', '=', 'posted'], ['move_type', '=', 'out_invoice']]
        
        # Fallback check for older Odoo versions where field is 'type' instead of 'move_type'
        try:
             models.execute_kw(db, uid, password, 'account.move', 'search', [[['type', '=', 'out_invoice']]], {'limit': 1})
             domain = [['state', '=', 'posted'], ['type', '=', 'out_invoice']]
        except:
             pass # Stick to move_type

        ids = models.execute_kw(db, uid, password, 'account.move', 'search', [domain], {'limit': 1, 'order': 'invoice_date desc'})
        
        last_date = "N/A"
        if ids:
            record = models.execute_kw(db, uid, password, 'account.move', 'read', [ids], {'fields': ['invoice_date']})
            if record:
                last_date = record[0].get('invoice_date', "N/A")
        
        return last_date
    except Exception as e:
        # print(f"  [WARN] Could not fetch Invoice date: {e}")
        return f"N/A (Error: {e})"

def get_company_fe_info(models, db, uid, password):
    """Retrieves Electronic Invoicing info from validation company."""
    try:
        # Usually querying the user's company
        user = models.execute_kw(db, uid, password, 'res.users', 'read', [uid], {'fields': ['company_id']})
        if not user:
            return "N/A", "N/A"
            
        company_id = user[0]['company_id'][0] # (id, name)
        
        fields_to_read = ['fe_tipo_ambiente', 'fe_certificado']
        # Check if fields exist first could be good, but 'read' usually returns what it finds or errors if strict
        # We will try to read. If fields don't exist, Odoo might return nothing for them or error.
        
        company = models.execute_kw(db, uid, password, 'res.company', 'read', [[company_id]], {'fields': fields_to_read})
        
        if company:
            env = company[0].get('fe_tipo_ambiente', "N/A")
            # If it's a selection field, it might return key or false
        if company:
            env_val = company[0].get('fe_tipo_ambiente', "N/A")
            # User specifically requested 'fe_tipo_ambiente.name'
            # If it is a Many2one, XML-RPC returns [id, name]
            if isinstance(env_val, (list, tuple)) and len(env_val) > 1:
                env = env_val[1]
            else:
                # If it's just an ID or string, keep it. 
                # If the user insists on .name and it's not a tuple, it might be a direct string or issue.
                env = str(env_val) if env_val else "N/A"
            
            cert_val = company[0].get('fe_certificado', False)
            if cert_val:
                cert = "Establecido"
            else:
                cert = "No establecido"
                
            return env, cert
            
        return "N/A", "N/A"
    except Exception as e:
        return f"N/A (Error: {e})", "N/A"

import os

def main():
    print("Reading database list...")
    try:
        df_input = pd.read_excel(INPUT_FILE)
    except FileNotFoundError:
        print(f"Error: {INPUT_FILE} not found.")
        return

    # Clean column names
    df_input.columns = [c.strip() for c in df_input.columns]
    
    # Try to find the DB column
    db_col = None
    possible_cols = ['Nombre de la Base de Datos', 'Base de Datos', 'Database', 'db']
    
    for col in df_input.columns:
        if "Base de Datos" in col or "Database" in col:
            db_col = col
            break
            
    if not db_col:
        # Fallback to first column
        db_col = df_input.columns[0]
        print(f"Warning: Could not identify DB column. Using first column: '{db_col}'")

    print(f"Found {len(df_input)} databases in column '{db_col}'.")
    
    # Load existing results for Resume/Update Capability
    if os.path.exists(OUTPUT_FILE):
        try:
            df_results = pd.read_excel(OUTPUT_FILE)
            # Ensure columns exist to avoid KeyErrors during update
            if 'Database' not in df_results.columns:
                 df_results['Database'] = pd.Series(dtype='str')
            if 'URL' not in df_results.columns:
                 df_results['URL'] = pd.Series(dtype='str')
            
            print(f"Loaded existing results: {len(df_results)} records found.")
        except Exception as e:
            print(f"Warning: Could not read existing output file: {e}. Starting fresh.")
            df_results = pd.DataFrame()
    else:
        df_results = pd.DataFrame()
    
    for index, row in df_input.iterrows():
        db = str(row[db_col]).strip()
        if not db or db.lower() == 'nan':
            continue
        
        # Check if DB exists and if URL matches
        needs_processing = True
        existing_mask = pd.Series([False] * len(df_results))
        
        if not df_results.empty and 'Database' in df_results.columns:
            # We use a mask to find the index of the existing row
            existing_mask = df_results['Database'].astype(str).str.strip() == db
            
            if existing_mask.any():
                # DB exists. Check URL.
                existing_url = df_results.loc[existing_mask, 'URL'].iloc[0]
                if str(existing_url).strip() == SERVER_URL.strip():
                    print(f"Skipping {db} (already processed with same URL).")
                    needs_processing = False
                else:
                    print(f"Updating {db} (URL changed: {existing_url} -> {SERVER_URL})...")
                    needs_processing = True
            else:
                print(f"Processing {db} (New)...")
                needs_processing = True
        else:
            print(f"Processing {db}...")
            needs_processing = True

        if not needs_processing:
            continue
            
        url = SERVER_URL
        user = USERNAME
        pw = PASSWORD
        
        uid, models = get_connection(url, db, user, pw)
        
        result_row = {
            'Database': db,
            'URL': url,
            'First POS Order': "Connection Failed",
            'Last POS Order': "Connection Failed",
            'Last Invoice': "Connection Failed",
            'FE Environment': "Connection Failed",
            'FE Certificate': "Connection Failed"
        }

        if uid:
            first_pos, last_pos = get_pos_dates(models, db, uid, pw)
            last_invoice = get_last_invoice_date(models, db, uid, pw)
            fe_env, fe_cert = get_company_fe_info(models, db, uid, pw)
            
            result_row.update({
                'First POS Order': first_pos,
                'Last POS Order': last_pos,
                'Last Invoice': last_invoice,
                'FE Environment': fe_env,
                'FE Certificate': fe_cert
            })
            print("[DONE]")
        else:
            print("[FAILED]")
            
        # Update or Append
        if existing_mask.any():
            # Update existing row(s)
            for col, val in result_row.items():
                df_results.loc[existing_mask, col] = val
        else:
            # Append new row
            new_row_df = pd.DataFrame([result_row])
            df_results = pd.concat([df_results, new_row_df], ignore_index=True)
        
        saved = False
        import time
        while not saved:
            try:
                df_results.to_excel(OUTPUT_FILE, index=False)
                saved = True
            except PermissionError:
                print(f"  [!] ERROR: Could not save to '{OUTPUT_FILE}'. The file might be open in Excel.")
                print("      Please close the file. Retrying in 5 seconds...")
                time.sleep(5)
            except Exception as e:
                print(f"  [Error Saving] {e}")
                # Break to avoid infinite loop on other errors
                break

    print(f"\nAudit completed. Results saved to {OUTPUT_FILE}")

if __name__ == "__main__":
    main()
