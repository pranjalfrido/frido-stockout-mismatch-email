"""
Frido Stock-Out Mismatch Report — Email Sender (Microsoft Graph API)
Sends SKUs where website = "Stock Out" but warehouse has sufficient inventory.

Sender : reports@myfrido.com
Usage  : python send_stockout_mismatch_email.py
"""

import base64
import json
import os
from datetime import datetime
from pathlib import Path

import msal
import requests

from generate_stockout_mismatch_report import main as generate_report

# ── Microsoft 365 OAuth credentials (from environment variables) ──────────────

CLIENT_ID     = os.environ["AZURE_CLIENT_ID"]
TENANT_ID     = os.environ["AZURE_TENANT_ID"]
CLIENT_SECRET = os.environ["AZURE_CLIENT_SECRET"]

SENDER_EMAIL = "reports@myfrido.com"

TO_EMAILS = [
    "pranjal.t@myfrido.com",
]

CC_EMAILS = []

GRAPH_SCOPE    = ["https://graph.microsoft.com/.default"]
GRAPH_SEND_URL = f"https://graph.microsoft.com/v1.0/users/{SENDER_EMAIL}/sendMail"

# ── Auth ──────────────────────────────────────────────────────────────────────

def get_access_token():
    app = msal.ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET,
    )
    result = app.acquire_token_for_client(scopes=GRAPH_SCOPE)
    if "access_token" not in result:
        raise RuntimeError(f"Failed to get token: {result.get('error_description', result)}")
    return result["access_token"]

# ── Email body ────────────────────────────────────────────────────────────────

def build_email_body(report_date_str, stats):
    sku_count        = stats.get("sku_count", "—")
    as_of            = stats.get("as_of", "")
    cat_summary_html = stats.get("cat_summary_html", "")

    return f"""
<html>
<body style="font-family: Arial, sans-serif; font-size: 13px; color: #222; padding: 20px;">

<p>Hi,</p>

<p>Please find attached the <strong>Stock-Out Mismatch Report for {report_date_str}</strong>.<br>
These are SKUs where the <strong>website status is "Stock Out"</strong> but the warehouse
has <strong>sufficient inventory available</strong>.</p>

<p style="font-size:12px; color:#666;">
  Thresholds: Mobility &amp; Ergo Furniture &gt; 10 qty &nbsp;|&nbsp; All other categories &gt; 30 qty<br>
  Data as of: {as_of}
</p>

<p><strong>Summary by Category</strong></p>

<table style="border-collapse:collapse; font-size:13px;">
  <tr style="background:#1A3A5C; color:#fff;">
    <th style="padding:6px 12px; border:1px solid #ccc; text-align:left;">Category</th>
    <th style="padding:6px 12px; border:1px solid #ccc; text-align:center;">SKUs</th>
    <th style="padding:6px 12px; border:1px solid #ccc; text-align:center;">Total Inventory</th>
    <th style="padding:6px 12px; border:1px solid #ccc; text-align:center;">Avg Sale (B2C)</th>
    <th style="padding:6px 12px; border:1px solid #ccc; text-align:center;">Threshold</th>
  </tr>
  {cat_summary_html}
</table>

<p style="margin-top:10px;">Total mismatched SKUs: <strong>{sku_count}</strong></p>

<p>Action needed: Please check Shopify and update the website stock status for these SKUs.</p>

<p>Thanks &amp; Regards,<br>
Data Analytics Team | Frido</p>

</body>
</html>
""".strip()

# ── Send via Microsoft Graph ──────────────────────────────────────────────────

def send_email(report_path: str, stats: dict):
    report_date_str = datetime.now().strftime("%d %b %Y")
    subject         = f"[Action Required] Stock-Out Mismatch Report - {report_date_str}"

    path = Path(report_path)
    with open(path, "rb") as f:
        attachment_b64 = base64.b64encode(f.read()).decode("utf-8")

    to_recipients = [{"emailAddress": {"address": e}} for e in TO_EMAILS]
    cc_recipients = [{"emailAddress": {"address": e}} for e in CC_EMAILS] if CC_EMAILS else []

    payload = {
        "message": {
            "subject": subject,
            "body": {
                "contentType": "HTML",
                "content": build_email_body(report_date_str, stats),
            },
            "toRecipients": to_recipients,
            **({"ccRecipients": cc_recipients} if cc_recipients else {}),
            "attachments": [
                {
                    "@odata.type": "#microsoft.graph.fileAttachment",
                    "name":        path.name,
                    "contentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "contentBytes": attachment_b64,
                }
            ],
        },
        "saveToSentItems": True,
    }

    print("\nAcquiring Microsoft 365 token...")
    token = get_access_token()

    print(f"Sending email to: {', '.join(TO_EMAILS)}")
    response = requests.post(
        GRAPH_SEND_URL,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type":  "application/json",
        },
        data=json.dumps(payload),
    )

    if response.status_code == 202:
        print("Email sent successfully!")
    else:
        raise RuntimeError(
            f"Graph API error {response.status_code}: {response.text}"
        )

# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    report_path, stats = generate_report()

    if report_path is None:
        print("No mismatches found — email not sent.")
        return

    send_email(report_path, stats)

if __name__ == "__main__":
    main()
