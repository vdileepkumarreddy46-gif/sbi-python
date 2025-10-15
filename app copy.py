from flask import Flask, render_template, request, send_file, make_response
import io
import pandas as pd
from datetime import datetime
from weasyprint import HTML

app = Flask(__name__)

# Editable account details dictionary
account_details = {
    "Account Name": "Mr. HEMANSHU SAINI",
    "Address": "MUMBAI-GOA HIGHWAY, POST NANDAON, MASHIK - 423208, MAHARASHTRA",
    "Statement Date": "21 Dec 2021",
    "Account Number": "0000003496270477",
    "Account Description": "SBCHQ-GEN-PUB-IND-RURAL",
    "Branch": "VARHANEPADA",
    "Drawing Power": "0.00",
    "Interest Rate(% p.a.)": "3.5",
    "MOD Balance": "0.00",
    "CIF No.": "852788922972",
    "IFSC Code": "SBIN0001196",
    "MICR Code": "481002514",
    "Nomination Registered": "Yes",
    "Balance as on 10 Dec 2021": "5,29,779.73"
}

# Path to Excel file (must be in same folder as app.py)
EXCEL_FILE = "transactions.xlsx"

# Helper: Load transactions from Excel with optional date filter
def load_transactions(start_date=None, end_date=None):
    df = pd.read_excel(EXCEL_FILE)

    # Normalize column names (lowercase, underscores)
    df.columns = df.columns.str.strip().str.lower().str.replace(" ", "_")

    # Convert txn_date to datetime
    if "txn_date" in df.columns:
        df["txn_date"] = pd.to_datetime(df["txn_date"], errors="coerce")
    else:
        raise KeyError("Expected column 'Txn Date' not found in Excel file")

    # Filter by date if provided
    if start_date and end_date:
        s_date = pd.to_datetime(start_date)
        e_date = pd.to_datetime(end_date)
        df = df[(df["txn_date"] >= s_date) & (df["txn_date"] <= e_date)]

    # Fill NaNs
    df = df.fillna("")

    # Convert to list of dicts
    transactions_list = df.to_dict(orient="records")
    return transactions_list


@app.route('/')
def home():
    return render_template('index.html')

@app.route('/statement', methods=['GET'])
def statement():
    transactions_data = load_transactions()
    return render_template('statement.html', transactions=transactions_data, account_details=account_details)

@app.route('/download', methods=['POST'])
def download():
    start_date = request.form.get('start_date')
    end_date = request.form.get('end_date')
    download_type = request.form.get('download')
    page_size = request.form.get('combonoOfRows', 'ALL')

    # Load and filter transactions from Excel
    filtered_transactions = load_transactions(start_date, end_date)

    if download_type == 'excel':
        output = io.BytesIO()
        df = pd.DataFrame(filtered_transactions)
        details_list = [[k, v] for k, v in account_details.items()]
        details_df = pd.DataFrame(details_list, columns=["Field", "Value"])

        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            details_df.to_excel(writer, index=False, header=False, startrow=0)
            df.to_excel(writer, index=False, startrow=len(details_list) + 2)

        output.seek(0)
        filename = f"Account_Statement_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx"
        return send_file(output, download_name=filename, as_attachment=True)

    elif download_type == 'pdf':
        rendered = render_template(
            'statementpdf.html',
            transactions=filtered_transactions,
            account_details=account_details,
            start_date=start_date,
            end_date=end_date
        )
        pdf = HTML(string=rendered).write_pdf()
        response = make_response(pdf)
        response.headers['Content-Type'] = 'application/pdf'
        filename = f"Account_Statement_{datetime.now().strftime('%Y%m%d%H%M%S')}.pdf"
        response.headers['Content-Disposition'] = f'attachment; filename={filename}'
        return response

    elif download_type == 'view':
        return render_template(
            'statement.html',
            transactions=filtered_transactions,
            account_details=account_details,
            start_date=start_date,
            end_date=end_date,
            page_size=page_size
        )

    else:
        return "Invalid download option selected.", 400

if __name__ == "__main__":
    app.run(debug=True)
