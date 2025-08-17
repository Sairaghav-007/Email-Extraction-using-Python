import os
import base64
import io
import re
import pandas as pd
from bs4 import BeautifulSoup
from pypdf import PdfReader
from openpyxl import load_workbook
from datetime import datetime
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

SCOPES = ['https://www.googleapis.com/auth/gmail.readonly']
expected_fields = [
    'Order Number', 'Invoice Number', 'Order Date', 'Invoice Details', 'Invoice Date',
    'Sold By', 'PAN', 'GST No', 'FSSAI No', 'Billing Address', 'Shipping Address',
    'Qty', 'Unit Price', 'Total Amount', 'HSN', 'Discount', 'Tax Type',
    'Description', 'Tax Rate', 'Tax Amount', 'Shipping Charges'
]
all_data = []

def gmail_authenticate():
    creds = None
    if os.path.exists("token.json"):
        creds = Credentials.from_authorized_user_file("token.json", SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
            except Exception:
                os.remove("token.json")
                return gmail_authenticate()
        else:
            flow = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES)
            creds = flow.run_local_server(port=0)
        with open("token.json", "w") as token:
            token.write(creds.to_json())
    return build("gmail", "v1", credentials=creds)

def parse_flexible_date(date_str):
    formats = [
        "%d.%m.%Y", "%d.%m.%y",
        "%d/%m/%Y", "%d/%m/%y",
        "%d-%m-%Y", "%d-%m-%y",
        "%Y.%m.%d", "%Y/%m/%d", "%Y-%m-%d"
    ]
    for fmt in formats:
        try:
            return datetime.strptime(date_str.strip(), fmt)
        except ValueError:
            continue
    return "Invalid Date"

def extract_invoice_data_from_file(filepath):
    data_dict = {}
    abc = 0
    try:
        reader = PdfReader(filepath)
        page = reader.pages[0]
        text = page.extract_text()

        with open('temp_invoice.txt', 'w+', encoding='utf-8') as f:
            f.write(text)
            f.seek(0)
            con = f.readlines()

        for line in range(len(con)):
            if 'Sold By' in con[line]:
                SoldBy = []
                i = line + 1
                while i < len(con) and not re.search(r'^\s*IN\s*$', con[i]):
                    SoldBy.append(con[i])
                    i += 1
                data_dict['Sold By'] = " ".join(l.strip() for l in SoldBy).replace("*", "")

            if 'PAN No:' in con[line]:
                match = re.search(r'PAN\s+No[\S]\s([A-Z]{5}[0-9]{4}[A-Z])', con[line])
                if match:
                    data_dict['PAN'] = match.group(1)

            if 'Order Number' in con[line]:
                match = re.search(r'Order\s+Number\s*:\s*([\d]{3}-[\d]{7}-[\d]{7})', con[line])
                if match:
                    data_dict['Order Number'] = match.group(1)

            if 'Invoice Number' in con[line]:
                match = re.search(r'Invoice\s+Number\s*:\s*([A-Z0-9\-]+)', con[line])
                if match:
                    data_dict['Invoice Number'] = match.group(1)

            if 'Order Date' in con[line]:
                match = re.search(r'Order\s+Date\s*:\s*(\d{2}.\d{2}.\d{4})', con[line])
                if match:
                    valida = parse_flexible_date(match.group(1))
                    data_dict['Order Date'] = valida.strftime("%d.%m.%Y") if isinstance(valida, datetime) else "Invalid Date"

            if 'Invoice Details' in con[line]:
                match = re.search(r'([A-Z]{2}-(?:[A-Z0-9]{4}-)?[0-9]{9,10}-[0-9]{4})', con[line])
                if match:
                    data_dict['Invoice Details'] = match.group()

            if 'Invoice Date' in con[line]:
                match = re.search(r'Invoice\s+Date\s*:\s*(\d{2}.\d{2}.\d{4})', con[line])
                if match:
                    valida = parse_flexible_date(match.group(1))
                    data_dict['Invoice Date'] = valida.strftime("%d.%m.%Y") if isinstance(valida, datetime) else "Invalid Date"

            if 'GST Registration No' in con[line]:
                match = re.search(r'GST\s+Registration\s+No\s*:\s*(\d{2}[A-Z]{5}\d{4}[A-Z][A-Z0-9]{2})', con[line])
                if match:
                    data_dict['GST No'] = match.group(1)

            if 'FSSAI License No.' in con[line]:
                if line + 1 < len(con):
                    match = re.search(r'\d{14}', con[line + 1])
                    if match:
                        data_dict['FSSAI No'] = match.group()

            if 'Billing Address' in con[line]:
                b_a = []
                inc = line + 1
                while inc < len(con) and not re.match(r'^\s*IN\s*$', con[inc]):
                    b_a.append(con[inc])
                    inc += 1
                data_dict['Billing Address'] = " ".join(l.strip() for l in b_a)

            if 'Shipping Address' in con[line]:
                s_a = []
                ins = line + 1
                while ins < len(con) and not re.match(r'^\s*IN\s*$', con[ins]):
                    s_a.append(con[ins])
                    ins += 1
                data_dict['Shipping Address'] = " ".join(l.strip() for l in s_a)

            if 'Discount' in con[line]:
                abc = 1

            if 'Total' in con[line] and 'Amount' in con[line + 1]:
                i = line + 2
                des = []
                while i < len(con) and not re.match(r'^HSN\S*$', con[i]):
                    des.append(con[i])
                    i += 1
                data_dict['Description'] = " ".join(l.strip() for l in des)
                hsn = con[i].split(':')[-1].split('₹')[0]
                data_dict['HSN'] = hsn
                prices = con[i].split('₹')
                unit_p = prices[1].split(' ')[0].replace('-', '')
                data_dict['Unit Price'] = round(float(unit_p), 2)
                tax_type = prices[-3].split('%')[-1]
                data_dict['Tax Type'] = tax_type
                tax_r = prices[-3].split('%')[0]
                tax_rate = tax_r[len(str(round(float(tax_r), 2))):].rstrip('0')
                data_dict['Tax Rate'] = tax_rate
                data_dict['Tax Amount'] = prices[-2]

                if abc == 0:
                    qty_re = re.match(r'[\d]*\.[\d]*([\d]{1})', prices[1])
                    data_dict['Qty'] = qty_re.group(1) if qty_re else "1"
                    data_dict['Discount'] = 'Not Available'
                else:
                    qty_re = re.match(r'[\d]*\.[\d]*([\d]{1})', prices[2])
                    data_dict['Qty'] = qty_re.group(1) if qty_re else "1"
                    data_dict['Discount'] = prices[-4]

            if 'TOTAL' in con[line]:
                data_dict['Total Amount'] = con[line].split('₹')[-1].replace('\n', '')

            if 'Shipping Charges' in con[line]:
                data_dict['Shipping Charges'] = con[line].split('₹')[-1].replace('\n', '')

        for field in expected_fields:
            if field not in data_dict:
                data_dict[field] = "Not Available"

    except Exception as e:
        print(f"Error processing PDF: {e}")

    return data_dict

def extract_email_body_parts(payload):
    parts = []
    if 'parts' in payload:
        for part in payload['parts']:
            if part.get('mimeType') in ['text/plain', 'text/html']:
                parts.append(part)
            elif 'parts' in part:
                parts.extend(extract_email_body_parts(part))
    return parts


def extract_fields_from_body(body_text):
    data = {}
    patterns = {
        'Name': r'Name[:：]\s*(\w+)',
        'Date': r'Date[:：]\s*([\d\./\-]+)',
        'Address': r'Address[:：]\s*(.*?\b\d{6})',
        'Product Category': r'Product Category[:：]\s*(.+?)\s*(?:\n|$)'
    }

    for field, pattern in patterns.items():
        match = re.search(pattern, body_text, re.IGNORECASE | re.DOTALL)
        if match:
            value = match.group(1).strip()
            if field == 'Date':
                parsed_date = parse_flexible_date(value)
                data[field] = parsed_date.strftime("%d.%m.%Y") if isinstance(parsed_date, datetime) else "Invalid Date"
            else:
                data[field] = value
        else:
            data[field] = "Not Available"
    
    return data


def fetch_emails_with_pdf():
    service = gmail_authenticate()
    query = "label:Test has:attachment"
    results = service.users().messages().list(userId='me', q=query).execute()
    messages = results.get('messages', [])

    if not messages:
        print("No matching emails found.")
        return

    os.makedirs("downloaded_pdfs", exist_ok=True)

    for msg in messages:
        msg_data = service.users().messages().get(userId='me', id=msg['id'], format="full").execute()
        payload = msg_data.get("payload", {})

        body_data = extract_email_body_parts(payload)
        body_text = ""
        for part in body_data:
            body = part['body'].get('data')
            if body:
                decoded = base64.urlsafe_b64decode(body).decode("utf-8")
                if part.get('mimeType') == 'text/html':
                    soup = BeautifulSoup(decoded, "html.parser")
                    decoded = soup.get_text(separator="\n")
                body_text += decoded + "\n"

        body_fields = extract_fields_from_body(body_text)

        extracted_pdf_data = {}
        for part in payload.get("parts", []):
            if part.get("filename", "").endswith(".pdf"):
                attachment_id = part["body"].get("attachmentId")
                if attachment_id:
                    attach_data = service.users().messages().attachments().get(
                        userId="me", messageId=msg["id"], id=attachment_id).execute()

                    pdf_data = base64.urlsafe_b64decode(attach_data["data"])
                    file_path = os.path.join("downloaded_pdfs", f"invoice_{msg['id']}.pdf")
                    with open(file_path, "wb") as f:
                        f.write(pdf_data)
                    print(f"Saved PDF to {file_path}")

                    
                    extracted_pdf_data = extract_invoice_data_from_file(file_path)
                    break

        merged = {**body_fields, **extracted_pdf_data}
        all_data.append(merged)

def save_to_excel(filename="Final_Extraction_Intern.xlsx"):
    df = pd.DataFrame(all_data)
    df.to_excel(filename, index=False)
    wb = load_workbook(filename)
    ws = wb.active
    for column in ws.columns:
        max_len = max(len(str(cell.value)) if cell.value else 0 for cell in column)
        col_letter = column[0].column_letter
        ws.column_dimensions[col_letter].width = max_len + 2
    wb.save(filename)
    print("Excel columns auto-fit complete.")

if __name__ == "__main__":
    fetch_emails_with_pdf()
    if all_data:
        save_to_excel()
