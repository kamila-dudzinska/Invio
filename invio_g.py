"""
Created on Sat Jun 27 18:02:37 2026
Extended on Wed Oct 21  13:59:20 2026
Extended on Wed Oct 29  21:50:34 2026
Extended on Sat Nov 28 18:45:12 2026

@author: Kamila Dudzińska

Invio - Price Mismatch automation (PO vs invoice)

Dataset: Procurement Department
Contain: Data from SAP Ariba - Material POs
Characteristics: 2500 records,
                 outliers 0,04%,
                 null values < 0,02%
Goal:   finds POs received in Ariba with invoices on hold, checks the net
        amount difference and asks the buyer to clarify it.
        Run dataset_mock_invio.py first to generate the input file.
"""

# IMPORT MODULE I
import os
from datetime import datetime
import pandas as pd
import requests
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

try:
    import win32com.client
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False   # no Outlook -> dry run


# SETTINGS
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FILE_PATH = os.path.join(BASE_DIR, "procurement_mock_dataset_inv.xlsx")
PDF_FILE = os.path.join(BASE_DIR, "Statistics.pdf")
ADMIN_EMAIL = "admin@test.com"
TOLERANCE_PCT = 0.05        # 5% of the PO amount
TOLERANCE_ABS = 200.0      # up to 200.0 EUR difference
DRY_RUN = True              # True = only MAX_PREVIEW email show, not sending
MAX_PREVIEW = 1             # preview window number

def divide_z(a: float, b: float) -> float:
    """Safe division - returns 0 instead of an error when b is 0."""
    return a / b if b else 0.0


# LOAD DATA II
df_ariba = pd.read_excel(FILE_PATH, 
                         sheet_name="Ariba")
df_invoices = pd.read_excel(FILE_PATH, 
                            sheet_name="Invoices")

# MERGE III
df = pd.merge(df_ariba, 
              df_invoices, 
              on="PO Number", 
              how="inner", 
              suffixes=("", "_inv"))
df.columns = df.columns.str.strip()

# DATA CLEANING IV
df['Requester Name'] = df['Requester Name'].astype(str)
df['PO Number'] = df['PO Number'].astype(str)
df['Order Status'] = df['Order Status'].astype(str)
df['Invoice Status'] = df['Invoice Status'].astype(str)
df['Invoice Amount'] = df['Invoice Amount'].astype(float)
df['Amount'] = df['Amount'].astype(float)

# API -currency rates - API FRANKFURTER
def get_fx_to_eur(dataload):
    """ Take the actual currency rates from API Frankfurter.
        In case of API or internet problems, the fixed rates will be used."""

    try: 
        r = requests.get("https://api.frankfurter.dev/v1/latest",
                         params={"base": "EUR", "symbols": "PLN,CHF,GBP"},
        timeout = 10)
        r.raise_for_status()
        data = r.json()
        rates = {cur: 1 / rate for cur, rate in data["rates"].items()}
        rates["EUR"] = 1.0
        return rates, f"Current ECB rates {data['date']}"
    except requests.RequestException as e:
        print(f'API not available ({e}) - fixed currency rates in use*')
        return dataload, "fixed rates"

# Fix currency rates (no API, no net*)
FX_TO_EUR = {
    "EUR": 1.00,
    "PLN": 0.23,
    "CHF": 1.07,
    "GBP": 1.17,
}

# All invoices in EUR - calculations by currency rate - API:
fx, fx_source = get_fx_to_eur(FX_TO_EUR)
df['Amount EUR'] = df['Amount'] * df['Currency'].map(fx)
df["Invoice Amount EUR"] = df["Invoice Amount"] * df["Currency"].map(fx)

# PRICE MISMATCH CHECK V (% and 200.0 EUR treshhold)
df['Difference'] = (df['Invoice Amount EUR'] - df['Amount EUR']).round(2)
df['Difference %'] = (df['Difference'].abs() / df['Amount EUR']).round(2)

on_hold = (df['Order Status'] == "received") & (df['Invoice Status'] == "hold")
out_of_tolerance = (df['Difference'].abs() > TOLERANCE_ABS) | \
                   (df['Difference %'] > TOLERANCE_PCT)
to_clarify = df[on_hold & out_of_tolerance]

# One email per requestor (as in Mobi, 28.11.2026)
requestors = to_clarify.groupby(['Requester Mail', 
                                 'Requester Name'])

# OUTLOOK VI
outlook = win32com.client.Dispatch("Outlook.Application") if OUTLOOK_AVAILABLE else None

emails_sent = 0     # number of prepared emails

# MAIN LOOP VII - one email per requestor (all his/her POs in one table)
for (email, name), pos in requestors:
    pos = pos.sort_values('Difference', 
                          key=abs, 
                          ascending=False)      # ORDER BY DESC - Love SQL <3

    # 1 html row for 1 PO
    rows_html = ""
    for _, po in pos.iterrows():
        rows_html += (
            f"<tr><td>{po['PO Number']}</td>"
            f"<td style='text-align:right'>{po['Amount']:,.2f} {po['Currency']}</td>"
            f"<td style='text-align:right'>{po['Invoice Amount']:,.2f} {po['Currency']}</td>"
            f"<td style='text-align:right'>{po['Difference']:,.2f} EUR</td>"
            f"<td style='text-align:right'>{po['Difference %']:.0%}</td></tr>"
        )

    subject = f"Price mismatch - {len(pos)} PO(s) to check"
    
    # header with colors - plum (śliwka)
    body = f"""
    <p>Hello {name},</p>
    <p>the invoices for the following PO(s) are on <b>hold</b>, because the invoice
    amount differs from the PO amount above the tolerance level
    ({TOLERANCE_ABS} EUR or {TOLERANCE_PCT:.0%}).
    Could you please check and clarify the differences?</p>
    <table border="1" cellpadding="5" style="border-collapse:collapse;font-family:Calibri">
    <tr style="background:#EBD7F0"><th>PO Number</th><th>PO Amount</th>
    <th>Invoice Amount</th><th>Difference</th><th>Difference %</th></tr>
    {rows_html}
    </table>
    <p>Thank you in advance!</p>
    <p>Have a great day! :)<br>Invio</p>
    """

    # DRY RUN - Test email creation
    if outlook and (not DRY_RUN or emails_sent < MAX_PREVIEW):
        mail_item = outlook.CreateItem(0)
        mail_item.To = email
        mail_item.Subject = subject
        mail_item.HTMLBody = body       # HTMLBody
        if DRY_RUN:
            mail_item.Display()     # test mode - not send!
        else:
            mail_item.Send()
        emails_sent += 1
        print(f"Email created for {email} ({len(pos)} PO)")
    else:
        print(f"[dry run] {email}: {len(pos)} PO")

# summary
print(f"Requestors to contact: {requestors.ngroups}, PO to clarify: {len(to_clarify)}")


# STATISTICS VIII
today = datetime.today()
po_matched = len(df)                          # POs with an invoice
po_on_hold = int(on_hold.sum())               # received + invoice on hold
po_to_clarify = len(to_clarify)               # on hold + out of tolerance
invoice_status_counts = df['Invoice Status'].value_counts()

# overbilling vs underbilling
invoice_above_po = int((to_clarify['Difference'] > 0).sum())
invoice_below_po = int((to_clarify['Difference'] < 0).sum())

# size of the difference (% of PO amount)
diff_size = pd.cut(to_clarify['Difference %'],
                   bins=[0, 0.05, 0.10, 0.25, float('inf')],
                   labels=["up to 5% above 200.0 EUR", "5-10%", "10-25%", "over 25%"])
diff_size_counts = diff_size.value_counts().sort_index()

# net difference to clarify per currency
difference_value = (to_clarify.assign(abs_diff=to_clarify['Difference'].abs())
                    .groupby('Currency')['abs_diff'].sum()
                    .sort_values(ascending=False))

# requestors with the most price mismatches
requestors_with_max_mismatches = (to_clarify.groupby('Requester Name').size()
                                  .sort_values(ascending=False)
                                  .head(5))

# ADMIN PART - PDF REPORT IX
# fonts: Calibri or Arial
FONT, FONT_BOLD = "Helvetica", "Helvetica-Bold"
for regular, bold in [(r"C:\Windows\Fonts\calibri.ttf", r"C:\Windows\Fonts\calibrib.ttf"),
                      (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf")]:
    #only if both fonts exists
    if os.path.exists(regular) and os.path.exists(bold):
        pdfmetrics.registerFont(TTFont("ReportFont", regular))
        pdfmetrics.registerFont(TTFont("ReportFont-Bold", bold))
        FONT, FONT_BOLD = "ReportFont", "ReportFont-Bold"
        break   # choose first font (opt.)

c = canvas.Canvas(PDF_FILE, pagesize=A4)
width, height = A4
PLUM = colors.HexColor("#5B1A5B")     # Invio colour - plum (Śliwka!) :)
LILAC = colors.HexColor("#EBD7F0")
GREY = colors.HexColor("#6B7280")


def section_title(y, title):
    c.setFillColor(PLUM)
    c.setFont(FONT_BOLD, 13)
    c.drawString(50, y, title)
    c.setStrokeColor(LILAC)
    c.setLineWidth(2)
    c.line(50, y - 6, width - 50, y - 6)


def draw_bar(y, label, count, share, bar_max=260):
    """One row: label, grey background bar, plum bar for the share, number."""
    c.setFont(FONT, 10)
    c.setFillColor(colors.black)
    c.drawString(50, y + 3, label)
    c.setFillColor(colors.HexColor("#E5E7EB"))
    c.rect(185, y, bar_max, 13, stroke=0, fill=1)
    c.setFillColor(PLUM)
    c.rect(185, y, bar_max * share / 100, 13, stroke=0, fill=1)
    c.setFillColor(colors.black)
    c.drawString(185 + bar_max + 10, y + 3, f"{count:,}  ({share:.1f}%)")


# header bar
c.setFillColor(PLUM)
c.rect(0, height - 90, width, 90, stroke=0, fill=1)
c.setFillColor(colors.white)
c.setFont(FONT_BOLD, 22)
c.drawString(50, height - 50, "Invio - Price Mismatch Report")
c.setFont(FONT, 11)
c.drawString(50, height - 72, f"Generated: {today:%Y-%m-%d %H:%M}")

# KPI tiles
tiles = [("PO with invoice", po_matched),
         ("Received, invoice on hold", po_on_hold),
         ("Out of tolerance", po_to_clarify),
         ("Emails created", emails_sent)]
tile_w, tile_h, gap = 115, 70, 12
y_tiles = height - 190
for i, (label, value) in enumerate(tiles):
    x = 50 + i * (tile_w + gap)
    c.setFillColor(LILAC)
    c.roundRect(x, y_tiles, tile_w, tile_h, 8, stroke=0, fill=1)
    c.setFillColor(PLUM)
    c.setFont(FONT_BOLD, 22)
    c.drawCentredString(x + tile_w / 2, y_tiles + 32, f"{value:,}")
    c.setFont(FONT, 8.5)
    c.setFillColor(GREY)
    c.drawCentredString(x + tile_w / 2, y_tiles + 14, label)

# 1. invoice status - all invoices
y = y_tiles - 40
section_title(y, "Invoice status (all invoices)")
y -= 10
for status, count in invoice_status_counts.items():
    y -= 19
    draw_bar(y, status.capitalize(), count, divide_z(int(count), po_matched) * 100)

# 2. overbilling vs underbilling + size of the difference
y -= 32
section_title(y, "Price mismatch - direction and size")
y -= 10
for label, count in [("Invoice above PO", invoice_above_po),
                     ("Invoice below PO", invoice_below_po)] + list(diff_size_counts.items()):
    y -= 19
    draw_bar(y, label, count, divide_z(int(count), po_to_clarify) * 100)

# 3. difference value per currency
y -= 32
section_title(y, "Net difference to clarify per currency")
y -= 10
for currency, amount in difference_value.items():
    y -= 17
    c.setFont(FONT, 10)
    c.setFillColor(colors.black)
    c.drawString(50, y, currency)
    c.drawRightString(260, y, f"{amount:,.2f}")

# 4. requestors with max mismatches
y -= 32
section_title(y, "Requestors with max mismatches")
y -= 10
for rank, (name, count) in enumerate(requestors_with_max_mismatches.items(), start=1):
    y -= 19
    draw_bar(y, 
             f"{rank}. {name}", 
             count, 
             divide_z(int(count), po_to_clarify) * 100)

# footer
c.setFont(FONT, 8)
c.setFillColor(GREY)
c.drawString(50, 
             30, 
             f"Rule: PO 'received', invoice 'hold', difference above {TOLERANCE_ABS:.1f} "
             f"or {TOLERANCE_PCT:.0%} of the PO amount. | Invio by Kamila Dudzińska")
c.save()

print(f"PDF report saved: {PDF_FILE}")

# email to admin
if outlook:
    report_mail = outlook.CreateItem(0)
    report_mail.To = ADMIN_EMAIL
    report_mail.Subject = "Daily price mismatch report"
    report_mail.Body = f"""Hello Admin,

here is today's price mismatch report.
Invio found {po_to_clarify} received PO(s) with an invoice on hold and a price
difference above tolerance, and asked {requestors.ngroups} requestor(s) to clarify them
(one email per requestor).
Details are in the attached PDF.

Invio wishes you a great day! :)
"""
    report_mail.Attachments.Add(PDF_FILE)
    if DRY_RUN:
        report_mail.Display()   # test mode: preview only
    else:
        report_mail.Send()
    print(f"Email to admin {ADMIN_EMAIL} prepared.")
else:
    print("Outlook not available - admin email not created.")
