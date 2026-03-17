### Invoice Checker

A small Python tool that reads monthly invoice PDFs from OneDrive, extracts totals with Claude, compares the current month vs the previous three months, and sends a WhatsApp summary via Twilio.

### Setup

- **Create a virtualenv and install deps**

```bash
python -m venv .venv
source .venv/bin/activate  # on Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

- **Configure environment variables**

Create a `.env` file (or set these in your shell) with:

```bash
ANTHROPIC_API_KEY=your_anthropic_key
TWILIO_ACCOUNT_SID=your_twilio_sid
TWILIO_AUTH_TOKEN=your_twilio_auth_token
TWILIO_WHATSAPP_NUMBER=whatsapp:+1415xxxxxxx
TWILIO_TO_NUMBER=whatsapp:+9715xxxxxxx
MICROSOFT_CLIENT_ID=your_azure_app_client_id
MICROSOFT_CLIENT_SECRET=your_azure_app_client_secret
MICROSOFT_TENANT_ID=your_tenant_id
ONEDRIVE_FOLDER_PATH=Hadoota Supplier Invoices
ANTHROPIC_MODEL=claude-sonnet-4-6
```

Never commit real secrets into source control.

### OneDrive auth (device code flow)

On first run, the script will:

- Print a URL and code.
- You open the URL, sign in with your Microsoft account, and enter the code.
- A token is cached via MSAL; later runs will reuse it silently until it expires.

### How it works

- Lists month subfolders under `ONEDRIVE_FOLDER_PATH` on OneDrive (e.g. `January 2025`, `February 2025`, `March 2025`).
- Treats the most recent month as the **current** month and the previous three as comparison.
- For each month:
  - Reads all PDF invoices via Microsoft Graph.
  - Extracts text with `pdfplumber`.
  - Calls Claude to extract the AED total amount.
- Computes:
  - Current month total.
  - Average of last three months.
  - Percentage change.
- Sends a WhatsApp message via Twilio in the requested format.

### Run

```bash
python check_invoices.py
```

