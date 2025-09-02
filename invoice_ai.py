import pdfplumber
import pandas as pd
import ollama
import json
import re
from openpyxl import load_workbook


def extract_invoice_data(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        text = "\n".join(page.extract_text() for page in pdf.pages if page.extract_text())
    
    prompt = f"""
    STRICTLY follow these instructions:
    1. Extract data EXACTLY in this JSON format:
    {{
        "header": {{
            "vendor": "Vendor Name",
            "invoice_number": "Number",
            "date": "YYYY-MM-DD",
            "due_date": "YYYY-MM-DD",
            "currency": "USD",
            "total_amount": 0.00
        }},
        "items": [
            {{
                "description": "Item Name",
                "quantity": 1,
                "unit_price": 0.00,
                "total_price": 0.00
            }}
        ]
    }}
    2. Include ALL fields shown above.
    3. Return ONLY the JSON, no additional text or explanations.

    Invoice Text:
    {text}
    """
    
    response = ollama.chat(
        model='mistral',
        messages=[{'role': 'user', 'content': prompt}],
        format='json'
    )
    
    content = response['message']['content']
    json_match = re.search(r'\{.*\}', content, re.DOTALL)
    json_str = json_match.group(0) if json_match else content

    try:
        data = json.loads(json_str)
        # Validate structure
        if not all(k in data for k in ["header", "items"]):
            raise ValueError("Missing required keys in JSON")
        return data
    except (json.JSONDecodeError, ValueError) as e:
        print(f"Error: {e}\nRaw Response: {content}")
        return {"error": str(e), "raw_response": content}

def save_to_excel(data, filename="invoice_data.xlsx"):
    if "error" in data:
        print("Error in data, not saving to Excel.")
        return
    
    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        # Save header data
        header_df = pd.DataFrame([data['header']])
        header_df.to_excel(writer, sheet_name="Header", index=False)
        
        # Save items data
        items_df = pd.DataFrame(data['items'])
        items_df.to_excel(writer, sheet_name="Items", index=False)
         # Adjust column widths after saving

    wb = load_workbook(filename)
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        for col in ws.columns:
            max_length = max(len(str(cell.value)) for cell in col if cell.value is not None)
            adjusted_width = max_length + 2  # Add padding
            ws.column_dimensions[col[0].column_letter].width = adjusted_width
    wb.save(filename)

try:
    invoice_data = extract_invoice_data("complex_invoice.pdf")
    save_to_excel(invoice_data)
    print("Success! Data saved to invoice_data.xlsx with Header and Items sheets.")
except Exception as e:
    print(f"Error: {e}")