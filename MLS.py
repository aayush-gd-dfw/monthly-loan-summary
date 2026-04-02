import os
import io
import base64
import requests
import pandas as pd
from datetime import datetime
from msal import ConfidentialClientApplication
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

GRAPH = "https://graph.microsoft.com/v1.0"

SUBJECT_PHRASE = "Monthly Loan Summary"
MAILBOX_UPN = "apatil@glassdoctordfw.com"

INPUT_SHEET_NAME = "Sheet1"
RETAIL_VALUES = {"Arlington", "Colleyville", "Carrollton", "Dallas", "Denton"}
BASE_OUTPUT_FILENAME = "Monthly_Loan_Analysis"

# ================= AUTH =================
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
# ================= SHAREPOINT CONFIG =================
# Example:
# SHAREPOINT_DRIVE_ID = "b!xxxxxxxxxxxxxxxxxxxx"
# SHAREPOINT_FOLDER_PATH = "Shared Documents/Reports/Loan Summary"
SHAREPOINT_DRIVE_ID = os.getenv("SHAREPOINT_DRIVE_ID")
SHAREPOINT_FOLDER_PATH = os.getenv("SHAREPOINT_FOLDER_PATH")

# ================= TOKEN =================
def get_token():
    app = ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET,
    )

    result = app.acquire_token_for_client(
        scopes=["https://graph.microsoft.com/.default"]
    )

    if "access_token" not in result:
        raise Exception(f"Token Error: {result}")

    return result["access_token"]


def graph_get(token, url, params=None):
    headers = {"Authorization": f"Bearer {token}"}
    r = requests.get(url, headers=headers, params=params)
    r.raise_for_status()
    return r.json()


def graph_put_bytes(token, url, file_bytes, content_type="application/octet-stream"):
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": content_type
    }
    r = requests.put(url, headers=headers, data=file_bytes)
    r.raise_for_status()
    return r.json()


# ================= EMAIL READ =================
def latest_email(token):
    url = f"{GRAPH}/users/{MAILBOX_UPN}/mailFolders/Inbox/messages"
    params = {
        "$top": "25",
        "$search": f"\"{SUBJECT_PHRASE}\"",
        "$select": "id,subject,receivedDateTime"
    }

    data = graph_get(token, url, params)
    msgs = data.get("value", [])

    msgs.sort(key=lambda x: x["receivedDateTime"], reverse=True)
    return msgs[0] if msgs else None


def get_attachment(token, message_id):
    url = f"{GRAPH}/users/{MAILBOX_UPN}/messages/{message_id}/attachments"
    data = graph_get(token, url)

    for att in data.get("value", []):
        if att.get("name", "").endswith(".xlsx") and "contentBytes" in att:
            return att["name"], base64.b64decode(att["contentBytes"])

    return None, None


# ================= HELPERS =================
def normalize(val):
    if pd.isna(val):
        return val
    val = str(val).strip()
    return "Retail" if val in RETAIL_VALUES else val


def autosize(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                cell_len = len(str(cell.value)) if cell.value is not None else 0
                if cell_len > max_len:
                    max_len = cell_len
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_len + 2, 35)


def apply_standard_borders(ws):
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border


def style_employee_summary(ws, data_row_count):
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    yellow_fill = PatternFill(fill_type="solid", fgColor="FFF200")
    bold_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")

    # Merge D1:H1 for Business Unit
    ws.merge_cells("D1:H1")
    ws["D1"] = "Business Unit"

    # First row
    ws["A1"] = "Employee Name"
    ws["B1"] = "Employee Business Unit"
    ws["C1"] = "Grand Tot"

    for cell_ref in ["A1", "B1", "C1"]:
        ws[cell_ref].font = bold_font
        ws[cell_ref].fill = header_fill
        ws[cell_ref].alignment = center

    ws["D1"].font = bold_font
    ws["D1"].fill = yellow_fill
    ws["D1"].alignment = center

    # Second row BU headers
    headers = ["Auto Glass", "Retail", "SpecOps Builder Division", "SpecOps Commercial Division", "SpecOps Multifamily Division"]
    for idx, header in enumerate(headers, start=4):
        cell = ws.cell(row=2, column=idx)
        cell.value = header
        cell.font = bold_font
        cell.fill = header_fill
        cell.alignment = center

    apply_standard_borders(ws)

    # Freeze panes below headers
    ws.freeze_panes = "A3"

    # Auto filter across actual table row 2 onward
    last_row = data_row_count + 2
    ws.auto_filter.ref = f"A2:H{last_row}"


def detect_month_from_date_column(df):
    if "Date" in df.columns:
        temp_dates = pd.to_datetime(df["Date"], errors="coerce")
        temp_dates = temp_dates.dropna()
        if not temp_dates.empty:
            return temp_dates.dt.strftime("%B").mode()[0]
    return datetime.now().strftime("%B")


# ================= CORE LOGIC =================
def process_file(input_bytes):
    df = pd.read_excel(io.BytesIO(input_bytes), sheet_name=INPUT_SHEET_NAME)

    # Detect month from Date column
    file_month = detect_month_from_date_column(df)

    # Normalize BUs
    df["Business Unit"] = df["Business Unit"].apply(normalize)
    df["Employee Business Unit"] = df["Employee Business Unit"].apply(normalize)

    # Clean
    df["Activity"] = df["Activity"].astype(str).str.strip().str.title()
    df["Paid Duration"] = pd.to_numeric(df["Paid Duration"], errors="coerce").fillna(0)

    df = df[df["Activity"].isin(["Idle", "Working", "Driving"])].copy()

    # =========================================================
    # LOAN SUMMARY (BU → BU)
    # =========================================================
    summary = (
        df.groupby(
            ["Employee Business Unit", "Business Unit", "Activity"]
        )["Paid Duration"]
        .sum()
        .reset_index()
    )

    pivot = summary.pivot_table(
        index=["Employee Business Unit", "Business Unit"],
        columns="Activity",
        values="Paid Duration",
        fill_value=0
    ).reset_index()

    for col in ["Idle", "Working", "Driving"]:
        if col not in pivot.columns:
            pivot[col] = 0

    pivot["Total"] = pivot["Idle"] + pivot["Working"] + pivot["Driving"]

    # =========================================================
    # NET CHARGES (ONLY LOANED HOURS)
    # =========================================================
    loan_df = pivot[pivot["Employee Business Unit"] != pivot["Business Unit"]].copy()

    outgoing = loan_df.groupby("Employee Business Unit")["Total"].sum()
    incoming = loan_df.groupby("Business Unit")["Total"].sum()

    all_bus = sorted(set(outgoing.index).union(set(incoming.index)))

    net_data = []
    for bu in all_bus:
        out_val = outgoing.get(bu, 0)
        in_val = incoming.get(bu, 0)
        net = in_val - out_val

        net_data.append({
            "Business Unit": bu,
            "Loaned Hours Received": round(in_val, 2),
            "Loaned Hours Given": round(out_val, 2),
            "Net (+credit / -charge)": round(net, 2)
        })

    net_df = pd.DataFrame(net_data)

# =========================================================
# EMPLOYEE SUMMARY TAB
# =========================================================
    employee_summary = (
        df.groupby(["Employee Name", "Employee Business Unit", "Business Unit"])["Paid Duration"]
        .sum()
        .reset_index()
    )
    
    employee_pivot = employee_summary.pivot_table(
        index=["Employee Name", "Employee Business Unit"],
        columns="Business Unit",
        values="Paid Duration",
        fill_value=0
    ).reset_index()
    
    expected_bus = [
        "Auto Glass",
        "Retail",
        "SpecOps Builder Division",
        "SpecOps Commercial Division",
        "SpecOps Multifamily Division"
    ]
    
    for col in expected_bus:
        if col not in employee_pivot.columns:
            employee_pivot[col] = 0
    
    employee_pivot["Grand Total"] = employee_pivot[expected_bus].sum(axis=1)
    
    employee_pivot = employee_pivot[
        ["Employee Name", "Employee Business Unit", "Grand Total"] + expected_bus
    ].copy()
    
    for col in ["Grand Total"] + expected_bus:
        employee_pivot[col] = employee_pivot[col].round(2)
    
    employee_pivot = employee_pivot.sort_values(
        by=["Employee Name", "Employee Business Unit"]
    ).reset_index(drop=True)
    
    grand_total_row = {
        "Employee Name": "Grand Total",
        "Employee Business Unit": "",
        "Grand Total": round(employee_pivot["Grand Total"].sum(), 2),
        "Auto Glass": round(employee_pivot["Auto Glass"].sum(), 2),
        "Retail": round(employee_pivot["Retail"].sum(), 2),
        "SpecOps Builder Division": round(employee_pivot["SpecOps Builder Division"].sum(), 2),
        "SpecOps Commercial Division": round(employee_pivot["SpecOps Commercial Division"].sum(), 2),
        "SpecOps Multifamily Division": round(employee_pivot["SpecOps Multifamily Division"].sum(), 2),
    }
    
    employee_pivot = pd.concat(
        [employee_pivot, pd.DataFrame([grand_total_row])],
        ignore_index=True
    )

    # =========================================================
    # WRITE FILE
    # =========================================================
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Detailed Raw", index=False)
        pivot.to_excel(writer, sheet_name="Loan Summary", index=False)
        net_df.to_excel(writer, sheet_name="Net Charges", index=False)

        # Write employee summary data starting row 3
        employee_pivot.to_excel(
            writer,
            sheet_name="Employee Summary",
            index=False,
            startrow=2,
            header=False
        )

        wb = writer.book

        # Standard sheets
        for sheet_name in ["Detailed Raw", "Loan Summary", "Net Charges"]:
            ws = wb[sheet_name]
            apply_standard_borders(ws)
            ws.freeze_panes = "A2"
            if ws.max_row >= 1 and ws.max_column >= 1:
                ws.auto_filter.ref = ws.dimensions

        # Employee Summary formatting
        emp_ws = wb["Employee Summary"]
        style_employee_summary(emp_ws, len(employee_pivot))

        # Number format
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "0.00"

        # Autosize all sheets
        for sheet in wb.sheetnames:
            autosize(wb[sheet])

    return output.getvalue(), file_month


# ================= SHAREPOINT UPLOAD =================
def upload_to_sharepoint(token, file_bytes, file_name):
    upload_url = (
        f"{GRAPH}/drives/{SHAREPOINT_DRIVE_ID}"
        f"/root:/{SHAREPOINT_FOLDER_PATH}/{file_name}:/content"
    )

    result = graph_put_bytes(
        token=token,
        url=upload_url,
        file_bytes=file_bytes,
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    return result


# ================= MAIN =================
def main():
    token = get_token()

    msg = latest_email(token)
    if not msg:
        print("No email found")
        return

    print(f"Using email: {msg['subject']} | {msg['receivedDateTime']}")

    file_name, file_bytes = get_attachment(token, msg["id"])
    if not file_bytes:
        print("No attachment found")
        return

    print(f"Attachment found: {file_name}")

    output_bytes, file_month = process_file(file_bytes)

    final_filename = f"{BASE_OUTPUT_FILENAME}-{file_month}.xlsx"

    with open(final_filename, "wb") as f:
        f.write(output_bytes)

    upload_result = upload_to_sharepoint(token, output_bytes, final_filename)

    print("Done. File uploaded to SharePoint.")
    print("Uploaded Name:", upload_result.get("name"))
    print("Uploaded Web URL:", upload_result.get("webUrl"))


if __name__ == "__main__":
    main()
