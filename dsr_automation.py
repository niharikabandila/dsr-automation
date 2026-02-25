import os
import win32com.client
import pandas as pd
from datetime import datetime

# -----------------------------
# CONFIGURATION
# -----------------------------

# If using local OneDrive sync, use this path instead:
# FOLDER_PATH = r"C:\Users\BANDILANIHARIKA\OneDrive - BILVANTIS TECHNOLOGIES PRIVATE LIMITED\sites\BilvantisQATeam\Shared Documents\QA Team Daily Status"
# EXCEL_FILE = os.path.join(FOLDER_PATH, "QA Team DSR.xlsx")

# For web URL (requires authentication):
FOLDER_PATH = r"C:/Users/BANDILANIHARIKA/Downloads/QA Team DSR.xlsx"
EXCEL_FILE = FOLDER_PATH

TODAY_SHEET_NAME = datetime.today().strftime("%d-%b-%y")

# SharePoint link to include in email
DSR_LINK = r"https://bilvantis.sharepoint.com/:x:/r/sites/BilvantisQATeam/Shared%20Documents/QA%20Team%20Daily%20Status/QA%20Team%20DSR.xlsx?d=wbb720d7cc1a7498aab5beb1749317abc&csf=1&web=1&e=Ikkix0"

TO_EMAIL = "niharika.bandila@bilvantis.io"
CC_EMAIL = ""

# -----------------------------
# Excel Sheet → HTML Table
# -----------------------------

def get_table_html():

    try:
        df = pd.read_excel(
            EXCEL_FILE,
            sheet_name=TODAY_SHEET_NAME
        )

        # Clean the DataFrame - remove completely empty rows and columns
        df = df.dropna(how='all').dropna(axis=1, how='all')

        # Convert DataFrame to HTML table
        html_table = df.to_html(
            index=False,
            border=1,
            justify='left',
            classes='dataframe'
        )

        print("✅ Table HTML generated")
        return html_table

    except Exception as e:
        print("❌ Error reading Excel sheet:", e)
        return None

# -----------------------------
# Outlook Email Sender
# -----------------------------

def send_email():

    # Get the HTML table
    table_html = get_table_html()
    if table_html is None:
        print("❌ Cannot send email without table data")
        return

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)

    today_date = datetime.today().strftime("%d-%b-%Y")

    mail.To = TO_EMAIL
    mail.CC = CC_EMAIL

    print(f"📧 Sending email to: {TO_EMAIL}")
    print(f"📧 CC: {CC_EMAIL}")
    print(f"📧 Subject: Hi Everyone, DSR Report - {today_date}")

    mail.Subject = f"Hi Everyone, DSR Report - {today_date}"

    # Let Outlook automatically apply signature
    mail.Display()  # ⭐ Important step

    # Get Outlook default signature (auto loaded)
    signature = mail.HTMLBody

    mail.HTMLBody = f"""
    <p>Hi Everyone,</p>

    <p>Greetings of the day!</p>

    <p>Please find the DSR report for {today_date} below.</p>

    <p><strong>DSR Link:</strong> <a href="{DSR_LINK}">QA Team DSR.xlsx</a></p>

    <h3>DSR Report - {today_date}</h3>
    {table_html}

    <br>
    """ + signature

    try:
        mail.Send()
        print("✅ Email sent successfully")
        print("📧 If you don't see the email, check your Outlook Outbox and Sent folders")
    except Exception as e:
        print("❌ Error sending email:", e)
        print("📧 Opening email in Outlook for manual sending...")
        try:
            mail.Display()
        except:
            print("❌ Could not open email in Outlook either")

# -----------------------------
# MAIN EXECUTION
# -----------------------------

if __name__ == "__main__":

    send_email()
