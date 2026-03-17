import base64
import difflib
import os
import io
import json
import re
import time
import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from typing import List, Tuple

import msal
import requests
import pdfplumber
from anthropic import Anthropic
from twilio.rest import Client as TwilioClient
from dotenv import load_dotenv


load_dotenv()


GRAPH_CLIENT_ID = os.environ.get('MICROSOFT_CLIENT_ID')
GRAPH_CLIENT_SECRET = os.environ.get('MICROSOFT_CLIENT_SECRET')
GRAPH_AUTHORITY = 'https://login.microsoftonline.com/07f9e530-1c9d-41ab-9831-1ecaf592a437'
GRAPH_SCOPE = ['https://graph.microsoft.com/.default']

ONEDRIVE_FOLDER_PATH = os.environ.get("ONEDRIVE_FOLDER_PATH", "Desktop/Hadoota Supplier Invoices")

MONTH_NAMES = [
    "january", "february", "march", "april", "may", "june",
    "july", "august", "september", "october", "november", "december",
    "jan", "feb", "mar", "apr", "jun", "jul", "aug", "sep", "oct", "nov", "dec",
]


def parse_month_from_folder_name(name: str) -> Tuple[int, int] | None:
    """Return (year, month) if folder name contains a month, else None."""
    name_lower = name.lower()
    for i, month in enumerate(MONTH_NAMES):
        if month in name_lower:
            year_match = re.search(r"20\d{2}", name)
            year = int(year_match.group()) if year_match else 2025
            month_num = (i % 12) + 1  # full names 0-11, abbrevs 12-23 -> 1-12
            return (year, month_num)
    return None


ANTHROPIC_MODEL = os.environ.get("ANTHROPIC_MODEL", "claude-sonnet-4-6")


@dataclass
class InvoiceAmount:
    file_name: str
    amount: float
    supplier: str  # short name from Claude or filename


def get_fresh_token() -> str:
    """Acquire a fresh app-only access token for Microsoft Graph."""
    app = msal.ConfidentialClientApplication(
        GRAPH_CLIENT_ID,
        authority=GRAPH_AUTHORITY,
        client_credential=GRAPH_CLIENT_SECRET,
    )
    result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in result:
        raise RuntimeError(f"Token refresh failed: {result}")
    return result["access_token"]


def graph_get(url: str, token: str) -> dict:
    headers = {"Authorization": f"Bearer {token}"}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    return resp.json()


def graph_get_binary(url: str, token: str) -> bytes:
    headers = {"Authorization": f"Bearer {token}"}
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    return resp.content


def get_user_id(token: str) -> str:
    return '487573d7-84c4-4345-98a0-e8e7d9228e0a'


def resolve_onedrive_folder_id(root_path: str, token: str, user_id: str) -> str:
    # root_path like "Hadoota Supplier Invoices/January 2025"
    encoded_path = requests.utils.quote(root_path)
    url = f"https://graph.microsoft.com/v1.0/users/{user_id}/drive/root:/{encoded_path}"
    data = graph_get(url, token)
    return data["id"]


def list_child_folders(folder_path: str, token: str, user_id: str) -> List[str]:
    encoded = requests.utils.quote(folder_path)
    url = f"https://graph.microsoft.com/v1.0/users/{user_id}/drive/root:/{encoded}:/children?$select=name,folder"
    data = graph_get(url, token)
    folders = [item["name"] for item in data.get("value", []) if "folder" in item]
    return folders


def list_pdfs_in_folder(folder_path: str, token: str, user_id: str) -> List[dict]:
    encoded = requests.utils.quote(folder_path)
    url = f"https://graph.microsoft.com/v1.0/users/{user_id}/drive/root:/{encoded}:/children?$select=name,file,@microsoft.graph.downloadUrl"
    data = graph_get(url, token)
    pdfs = [
        item
        for item in data.get("value", [])
        if "file" in item and item["name"].lower().endswith(".pdf")
    ]
    return pdfs


def parse_month_folder_names(folder_names: List[str]) -> List[Tuple[datetime.date, str]]:
    """Detect month folders by month name anywhere in the name; sort by date."""
    parsed: List[Tuple[datetime.date, str]] = []
    for name in folder_names:
        result = parse_month_from_folder_name(name)
        if result is not None:
            year, month_num = result
            dt = datetime.date(year, month_num, 1)
            parsed.append((dt, name))
    parsed.sort(key=lambda x: x[0])
    return parsed


def extract_amount_from_pdf_bytes(pdf_bytes: bytes, anthropic_client: Anthropic) -> Tuple[float, str | None]:
    """Extract total amount and short supplier name from invoice. Returns (amount, supplier or None)."""
    # Small delay to avoid hammering the API; we also have per-call retries.
    time.sleep(5)

    json_instruction = (
        'Extract the total amount (AED) and a short supplier name (1-3 words, no LLC/Trading/Ltd). '
        'Return ONLY JSON: {"amount": 1234.56, "supplier": "Al Maeda"}'
    )

    # Step 1: Try pdfplumber to extract text
    text = ""
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page in pdf.pages:
                text += page.extract_text() or ""
    except Exception:
        text = ""
    text_stripped = text.strip()

    max_retries = 10
    response = None
    for attempt in range(max_retries):
        try:
            if text_stripped:
                # Send text only — much cheaper when we have real text
                response = anthropic_client.messages.create(
                    model=ANTHROPIC_MODEL,
                    max_tokens=256,
                    messages=[
                        {
                            "role": "user",
                            "content": f"{json_instruction}. Invoice text:\n\n{text_stripped[:3000]}",
                        }
                    ],
                )
            else:
                # Send as base64 PDF for scanned images (no extractable text)
                pdf_base64 = base64.standard_b64encode(pdf_bytes).decode("utf-8")
                response = anthropic_client.messages.create(
                    model=ANTHROPIC_MODEL,
                    max_tokens=256,
                    messages=[
                        {
                            "role": "user",
                            "content": [
                                {
                                    "type": "document",
                                    "source": {
                                        "type": "base64",
                                        "media_type": "application/pdf",
                                        "data": pdf_base64,
                                    },
                                },
                                {
                                    "type": "text",
                                    "text": f"{json_instruction}. Use the final total/grand total in AED.",
                                },
                            ],
                        }
                    ],
                )
            break
        except Exception as e:
            if "429" in str(e) or "rate_limit" in str(e).lower():
                print("Rate limit hit, waiting 90 seconds...")
                time.sleep(90)
            else:
                raise
    else:
        raise RuntimeError("Rate limited after max retries")

    content = "".join(block.text for block in response.content if hasattr(block, "text")).strip()
    match = re.search(r"\{.*?\}", content, re.DOTALL)
    if match:
        data = json.loads(match.group())
        amount = float(data.get("amount", 0))
        supplier = (data.get("supplier") or "").strip() or None
        return (amount, supplier)
    raise RuntimeError(f"Failed to parse amount: {content!r}")


def process_month_folder(month_folder_name: str, token: str, anthropic_client: Anthropic, user_id: str) -> List[InvoiceAmount]:
    folder_path = f"{ONEDRIVE_FOLDER_PATH}/{month_folder_name}"
    pdf_items = list_pdfs_in_folder(folder_path, token, user_id)

    # Also check subfolders (e.g. 'APPROVED')
    try:
        encoded = requests.utils.quote(folder_path)
        url_children = (
            f"https://graph.microsoft.com/v1.0/users/{user_id}/drive/root:/{encoded}:/children"
            "?$select=name,file,folder,@microsoft.graph.downloadUrl"
        )
        data = graph_get(url_children, token)
        all_items = data.get("value", [])
        for item in all_items:
            if item.get("folder"):
                sub_path = f"{folder_path}/{item['name']}"
                sub_encoded = requests.utils.quote(sub_path)
                sub_url = (
                    f"https://graph.microsoft.com/v1.0/users/{user_id}/drive/root:/{sub_encoded}:/children"
                    "?$select=name,file,@microsoft.graph.downloadUrl"
                )
                try:
                    sub_data = graph_get(sub_url, token)
                    for sub_item in sub_data.get("value", []):
                        if "file" in sub_item and sub_item["name"].lower().endswith(".pdf"):
                            # Tag with subfolder name so we can build correct download URL later
                            sub_item["__subfolder"] = item["name"]
                            pdf_items.append(sub_item)
                            print(f"Found in subfolder {item['name']}: {sub_item['name']}")
                except Exception as e:
                    print(f"Could not read subfolder {item['name']}: {e}")
    except Exception as e:
        print(f"Could not enumerate subfolders in {month_folder_name}: {e}")

    print(f"Found {len(pdf_items)} PDFs in {month_folder_name}")
    print("Starting to process...")

    # Step 1: download all PDFs first
    downloaded_pdfs: dict[str, bytes] = {}
    for item in pdf_items:
        file_name = item["name"]
        print(f"Downloading: {file_name}")
        download_url = item.get("@microsoft.graph.downloadUrl")
        if download_url:
            pdf_bytes = requests.get(download_url).content
        else:
            subfolder = item.get("__subfolder")
            if subfolder:
                file_path = f"{ONEDRIVE_FOLDER_PATH}/{month_folder_name}/{subfolder}/{file_name}"
            else:
                file_path = f"{ONEDRIVE_FOLDER_PATH}/{month_folder_name}/{file_name}"
            encoded_path = requests.utils.quote(file_path)
            url = f"https://graph.microsoft.com/v1.0/users/{user_id}/drive/root:/{encoded_path}:/content"
            pdf_bytes = graph_get_binary(url, token)
        downloaded_pdfs[file_name] = pdf_bytes

    # Step 2: process PDFs in parallel with Claude
    invoices: List[InvoiceAmount] = []
    if not downloaded_pdfs:
        return invoices

    with ThreadPoolExecutor(max_workers=1) as executor:
        futures = {
            executor.submit(extract_amount_from_pdf_bytes, pdf_bytes, anthropic_client): name
            for name, pdf_bytes in downloaded_pdfs.items()
        }
        for future in as_completed(futures):
            file_name = futures[future]
            try:
                amount, supplier = future.result()
                print(f"Extracted: {file_name} — AED {amount}")
                if not supplier:
                    supplier = supplier_from_filename(file_name)[0]
                invoices.append(InvoiceAmount(file_name=file_name, amount=amount, supplier=supplier))
            except Exception as e:
                print(f"Failed: {file_name} — {e}")

    return invoices


def calculate_totals(invoices: List[InvoiceAmount]) -> float:
    return sum(inv.amount for inv in invoices)


def format_amount(amount: float) -> str:
    return f"{amount:,.2f}"


def _cache_dir() -> str:
    path = os.path.join(os.path.dirname(__file__), "cache")
    os.makedirs(path, exist_ok=True)
    return path


def _cache_path_for_folder(folder_name: str) -> str:
    safe = folder_name.replace(" ", "_").upper()
    return os.path.join(_cache_dir(), f"{safe}.json")


def load_cached_invoices(folder_name: str) -> List[InvoiceAmount] | None:
    path = _cache_path_for_folder(folder_name)
    if not os.path.exists(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        invoices: List[InvoiceAmount] = []
        for item in data:
            invoices.append(
                InvoiceAmount(
                    file_name=item["file_name"],
                    amount=float(item["amount"]),
                    supplier=item.get("supplier", "") or "",
                )
            )
        print(f"Loaded cached results for {folder_name} from {path}")
        return invoices
    except Exception as e:
        print(f"Failed to load cache for {folder_name}: {e}")
        return None


def save_cached_invoices(folder_name: str, invoices: List[InvoiceAmount]) -> None:
    path = _cache_path_for_folder(folder_name)
    try:
        payload = [
            {"file_name": inv.file_name, "amount": inv.amount, "supplier": inv.supplier}
            for inv in invoices
        ]
        with open(path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        print(f"Saved cache for {folder_name} to {path}")
    except Exception as e:
        print(f"Failed to save cache for {folder_name}: {e}")


def supplier_from_filename(filename: str) -> Tuple[str, str]:
    """Return (display_name, key) for matching across months. Key is normalized for comparison."""
    stem = filename[:-4].strip() if filename.lower().endswith(".pdf") else filename.strip()
    display = stem
    key = re.sub(r"\s+", " ", stem).strip().lower() if stem else ""
    return (display, key)


def match_supplier(current_name: str, previous_names: List[str]) -> str | None:
    """Return the best matching previous name if similarity >= 60%, else None."""
    if not current_name or not previous_names:
        return None
    matches = difflib.get_close_matches(
        current_name.lower(),
        [n.lower() for n in previous_names],
        n=1,
        cutoff=0.6,
    )
    return matches[0] if matches else None


def send_whatsapp_message(
    body: str,
) -> None:
    account_sid = os.environ.get("TWILIO_ACCOUNT_SID", "")
    auth_token = os.environ.get("TWILIO_AUTH_TOKEN", "")
    from_number = os.environ.get("TWILIO_WHATSAPP_NUMBER", "")
    to_number = os.environ.get("TWILIO_TO_NUMBER", "")

    if not all([account_sid, auth_token, from_number, to_number]):
        raise RuntimeError("Twilio env vars must be set (SID, AUTH_TOKEN, WHATSAPP numbers).")

    client = TwilioClient(account_sid, auth_token)
    msg = client.messages.create(
        from_=from_number,
        to=to_number,
        body=body,
    )
    print("WhatsApp message SID:", msg.sid)


def main() -> None:
    token = get_fresh_token()
    user_id = get_user_id(token)
    print(f'Found user ID: {user_id}')

    # Debug: check if user has a drive
    drive_url = f'https://graph.microsoft.com/v1.0/users/{user_id}/drive'
    drive_info = graph_get(drive_url, token)
    print('Drive info:', drive_info)

    # Search all folders for the invoice folder
    root_url = f'https://graph.microsoft.com/v1.0/users/{user_id}/drive/root/children'
    root_info = graph_get(root_url, token)
    print('Root folders:', [item['name'] for item in root_info.get('value', [])])

    # Search inside each subfolder
    for item in root_info.get('value', []):
        if item.get('folder'):
            sub_url = f'https://graph.microsoft.com/v1.0/users/{user_id}/drive/root:/{item["name"]}:/children'
            try:
                sub_info = graph_get(sub_url, token)
                sub_names = [s['name'] for s in sub_info.get('value', [])]
                if any('invoice' in n.lower() or 'supplier' in n.lower() for n in sub_names):
                    print(f'Found in {item["name"]}:', sub_names)
            except Exception:
                pass

    # Debug: list contents of Hadoota Supplier Invoices
    invoice_url = f'https://graph.microsoft.com/v1.0/users/{user_id}/drive/root:/Desktop/Hadoota Supplier Invoices:/children'
    invoice_info = graph_get(invoice_url, token)
    print('Invoice folder contents:', [item['name'] for item in invoice_info.get('value', [])])

    anthropic_client = Anthropic(api_key=os.environ.get("ANTHROPIC_API_KEY", ""))
    if not anthropic_client.api_key:
        raise RuntimeError("ANTHROPIC_API_KEY must be set.")

    # List month subfolders under root OneDrive folder
    month_folders = list_child_folders(ONEDRIVE_FOLDER_PATH, token, user_id)
    parsed_months = parse_month_folder_names(month_folders)
    if len(parsed_months) < 1:
        raise RuntimeError("No month folders found under the OneDrive root folder.")

    # Current month is the most recent; previous three are comparison if available
    parsed_months_sorted = parsed_months
    current_dt, current_name = parsed_months_sorted[-1]
    prev_three = parsed_months_sorted[-4:-1]

    print(f"Current month folder: {current_name}")
    print(f"Previous comparison folders: {[name for _, name in prev_three]}")

    # Refresh token before processing each month folder to avoid expiry mid-run
    token = get_fresh_token()
    cached_current = load_cached_invoices(current_name)
    if cached_current is not None:
        current_invoices = cached_current
    else:
        current_invoices = process_month_folder(current_name, token, anthropic_client, user_id)
        save_cached_invoices(current_name, current_invoices)
    prev_invoices_by_month = []
    for _, name in prev_three:
        token = get_fresh_token()
        cached_prev = load_cached_invoices(name)
        if cached_prev is not None:
            prev_invoices_by_month.append(cached_prev)
        else:
            invs = process_month_folder(name, token, anthropic_client, user_id)
            save_cached_invoices(name, invs)
            prev_invoices_by_month.append(invs)

    # Aggregate current month by supplier (use Claude supplier name; key = normalized for dedup)
    current_by_supplier: dict[str, Tuple[str, float]] = {}
    for inv in current_invoices:
        display = (inv.supplier or supplier_from_filename(inv.file_name)[0]).strip()
        key = display.lower() if display else supplier_from_filename(inv.file_name)[1]
        if not key:
            continue
        if key not in current_by_supplier:
            current_by_supplier[key] = (display, 0.0)
        current_by_supplier[key] = (current_by_supplier[key][0], current_by_supplier[key][1] + inv.amount)

    # Flatten previous 3 months to (supplier_name, amount) for fuzzy matching
    prev_list: List[Tuple[str, float]] = []
    for month_invoices in prev_invoices_by_month:
        for inv in month_invoices:
            name = (inv.supplier or supplier_from_filename(inv.file_name)[0]).strip()
            if name:
                prev_list.append((name, inv.amount))

    # Categorize: within normal range vs flagged (>10% above 3-month avg); match previous by fuzzy name
    within_range: List[Tuple[str, float, float | None]] = []  # (display, amount, avg or None)
    flagged: List[Tuple[str, float, float, float]] = []  # (display, amount, avg, pct_change)
    prev_names = [n for n, _ in prev_list]
    for key, (display, current_amt) in current_by_supplier.items():
        prev_amounts = [amt for (name, amt) in prev_list if match_supplier(display, [name])]
        avg_prev = sum(prev_amounts) / len(prev_amounts) if prev_amounts else None
        if avg_prev is None:
            within_range.append((display, current_amt, None))
        elif current_amt > avg_prev * 1.1:
            pct = ((current_amt - avg_prev) / avg_prev) * 100.0
            flagged.append((display, current_amt, avg_prev, pct))
        else:
            within_range.append((display, current_amt, avg_prev))

    # Totals: this month, 3-month average total, overall change
    total_this_month = sum(inv.amount for inv in current_invoices)
    last3_totals = [calculate_totals(invs) for invs in prev_invoices_by_month]
    total_3month_avg = sum(last3_totals) / len(last3_totals) if last3_totals else total_this_month
    if total_3month_avg == 0:
        overall_pct = 0.0
    else:
        overall_pct = ((total_this_month - total_3month_avg) / total_3month_avg) * 100.0

    # Build WhatsApp messages (split into 2 to stay under length limits)
    month_title = current_dt.strftime("%b %Y").upper()

    # Message 1: flagged suppliers
    lines_flagged: List[str] = [f"📊 Invoice Review — {month_title}", ""]
    lines_flagged.append("⚠️ Flagged suppliers:")
    for display, amt, avg, pct in sorted(flagged, key=lambda x: -x[3]):
        lines_flagged.append(
            f"- {display}: AED {format_amount(amt)} (avg: AED {format_amount(avg)}) — UP {pct:.0f}%"
        )
    if not flagged:
        lines_flagged.append("- (none)")
    body_flagged = "\n".join(lines_flagged)

    # Message 2: within-range + summary stats
    lines_summary: List[str] = [f"📊 Invoice Review — {month_title}", ""]
    lines_summary.append("✅ Within normal range:")
    for display, amt, avg in sorted(within_range, key=lambda x: x[0]):
        avg_str = "N/A" if avg is None else f"AED {format_amount(avg)}"
        lines_summary.append(f"- {display}: AED {format_amount(amt)} (avg: {avg_str})")
    if not within_range:
        lines_summary.append("- (none)")
    lines_summary.append("")
    lines_summary.append(f"Total this month: AED {format_amount(total_this_month)}")
    lines_summary.append(f"3-month avg total: AED {format_amount(total_3month_avg)}")
    sign = "+" if overall_pct >= 0 else ""
    lines_summary.append(f"Overall change: {sign}{overall_pct:.1f}%")
    body_summary = "\n".join(lines_summary)

    print("Sending WhatsApp messages:")
    print("Message 1:\n", body_flagged)
    send_whatsapp_message(body_flagged)
    time.sleep(2)
    print("Message 2:\n", body_summary)
    send_whatsapp_message(body_summary)


if __name__ == "__main__":
    main()

