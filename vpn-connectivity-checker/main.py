import os
import re
import subprocess
from datetime import datetime
from pathlib import Path
from urllib.parse import urlencode

from openpyxl import Workbook, load_workbook
from playwright.sync_api import sync_playwright


# Set this environment variable to your own Zabbix base URL before running.
# Example: https://zabbix.example.com
ZABBIX_URL = os.getenv("ZABBIX_URL", "https://your-zabbix-server.example")
HOSTS_URL = f"{ZABBIX_URL.rstrip('/')}/zabbix.php"

# A separate local browser profile keeps this project's session data out of
# the source folder. Never commit this directory or its contents.
PROFILE_DIR = Path.home() / ".vpn-connectivity-checker" / "browser-profile"


# --------------------------------------------------
# INPUT
# --------------------------------------------------

def extract_old_hostnames(values):
    """Extract unique NAT hostnames from pasted text or a TXT file."""
    hosts = []

    for value in values:
        matches = re.findall(
            r"NAT-[A-Z0-9]+-\d{3,5}(?:-[A-Za-z0-9]+)?",
            str(value),
            re.IGNORECASE,
        )

        for host in matches:
            host = host.upper()
            if host not in hosts:
                hosts.append(host)

    return [
        {
            "Case Number": "",
            "Account Name": host,
            "Case Owner": "",
            "NAT Hostname": host,
        }
        for host in hosts
    ]


def format_case_number(value, cell):
    """Preserve leading zeros in Excel case numbers."""
    if value is None:
        return ""

    if isinstance(value, (int, float)) and float(value).is_integer():
        case_number = str(int(value))
        number_format = str(cell.number_format or "")

        if re.fullmatch(r"0+", number_format):
            case_number = case_number.zfill(len(number_format))
        else:
            case_number = case_number.zfill(8)

        return case_number

    return str(value).strip()


def read_excel_cases(path):
    """Read Case Number, Account Name and Case Owner from an Excel file."""
    workbook = load_workbook(path, read_only=True, data_only=True)

    try:
        worksheet = workbook.active
        rows = worksheet.iter_rows()
        header_row = next(rows, None)

        if not header_row:
            print("Excel file is empty.")
            return []

        headers = {}
        for index, cell in enumerate(header_row):
            if cell.value is not None:
                headers[str(cell.value).strip().lower()] = index

        required = ["case number", "account name", "case owner"]
        missing = [name for name in required if name not in headers]

        if missing:
            print("Missing Excel columns:", ", ".join(missing))
            print("Required columns: Case Number, Account Name, Case Owner")
            return []

        records = []

        for row in rows:
            account_cell = row[headers["account name"]]
            if account_cell.value is None:
                continue

            account_name = str(account_cell.value).strip()

            # Supports NATB-0043, NAT-T2-008-H, NAT-E1-0001,
            # and NAT-E3-0108-UPS-style hostnames.
            matches = re.findall(
                r"\bNAT(?:B|-[A-Z0-9]+)-\d{1,5}(?:-[A-Z0-9]+)?\b",
                account_name,
                re.IGNORECASE,
            )
            hostname = matches[0].upper() if matches else ""

            case_cell = row[headers["case number"]]
            owner_cell = row[headers["case owner"]]

            case_number = format_case_number(case_cell.value, case_cell)
            case_owner = (
                str(owner_cell.value).strip()
                if owner_cell.value is not None
                else ""
            )

            records.append(
                {
                    "Case Number": case_number,
                    "Account Name": account_name,
                    "Case Owner": case_owner,
                    "NAT Hostname": hostname,
                }
            )

        return records
    finally:
        workbook.close()


def get_input_records():
    print("\nVPN SITE CONNECTIVITY CHECKER")
    print("-----------------------------")
    print("1. Paste NAT hostnames")
    print("2. Select an Excel or TXT file by entering its full path")

    choice = input("\nSelect option (1 or 2): ").strip()

    if choice == "1":
        print("\nPaste NAT hostnames, one per line.")
        print("Press ENTER on an empty line when finished:\n")

        values = []
        while True:
            line = input().strip()
            if not line:
                break
            values.append(line)

        return extract_old_hostnames(values), False

    if choice == "2":
        path = input("\nEnter full file path: ").strip().strip('"')

        if not os.path.isfile(path):
            print("File not found:", path)
            return [], False

        if path.lower().endswith(".txt"):
            with open(path, "r", encoding="utf-8-sig") as file:
                return extract_old_hostnames(file.readlines()), False

        if path.lower().endswith(".xlsx"):
            return read_excel_cases(path), True

        print("Please use an Excel (.xlsx) or TXT file.")
        return [], False

    print("Invalid option.")
    return [], False


# --------------------------------------------------
# ZABBIX IP LOOKUP
# --------------------------------------------------

def get_zabbix_ip(page, hostname):
    params = {
        "name": hostname,
        "ip": "",
        "dns": "",
        "port": "",
        "status": "-1",
        "evaltype": "0",
        "maintenance_status": "1",
        "filter_name": "",
        "filter_show_counter": "0",
        "filter_custom_time": "0",
        "sort": "name",
        "sortorder": "ASC",
        "show_suppressed": "0",
        "page": "1",
        "action": "host.view",
    }

    url = HOSTS_URL + "?" + urlencode(params)
    page.goto(url, wait_until="domcontentloaded")
    page.wait_for_timeout(1800)

    if "login" in page.url.lower():
        print("\nZabbix login required.")
        input("Log in through the browser, then press ENTER here...")
        page.goto(url, wait_until="domcontentloaded")
        page.wait_for_timeout(1800)

    rows = page.locator("tr").all()

    for row in rows:
        try:
            row_text = row.inner_text(timeout=2000)
        except Exception:
            continue

        if hostname.lower() in row_text.lower():
            ip_match = re.search(
                r"\b10\.253\.\d{1,3}\.\d{1,3}\b",
                row_text,
            )
            if ip_match:
                return ip_match.group(0)

    return None


# --------------------------------------------------
# PING TEST
# --------------------------------------------------

def ping_ip(ip):
    try:
        result = subprocess.run(
            ["ping", "-n", "2", "-w", "1500", ip],
            capture_output=True,
            text=True,
            timeout=8,
        )

        output = result.stdout

        if "TTL=" not in output.upper():
            return "FAIL", ""

        times = re.findall(
            r"time[=<]\s*(\d+)\s*ms",
            output,
            re.IGNORECASE,
        )

        if "<1ms" in output.lower():
            response = "<1 ms"
        elif times:
            response = ", ".join(times) + " ms"
        else:
            response = "Reply received"

        return "PASS", response

    except Exception:
        return "FAIL", ""


# --------------------------------------------------
# MAIN
# --------------------------------------------------

def main():
    if ZABBIX_URL == "https://your-zabbix-server.example":
        print("Please set the ZABBIX_URL environment variable first.")
        return

    records, excel_mode = get_input_records()

    if not records:
        print("\nNo valid records found.")
        input("\nPress ENTER to exit...")
        return

    print(f"\nTotal records: {len(records)}")
    results = []

    PROFILE_DIR.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            user_data_dir=str(PROFILE_DIR),
            headless=False,
        )

        try:
            page = context.pages[0] if context.pages else context.new_page()

            for index, record in enumerate(records, start=1):
                hostname = record["NAT Hostname"]

                print(
                    f"\n[{index}/{len(records)}] Checking "
                    f"{hostname or record['Account Name']}"
                )

                base_result = {
                    "Case Number": record["Case Number"],
                    "Account Name": record["Account Name"],
                    "Case Owner": record["Case Owner"],
                    "NAT Hostname": hostname,
                    "253 IP": "",
                    "253 Ping": "NOT TESTED",
                    "253 Response": "",
                    "252 IP": "",
                    "252 Ping": "NOT TESTED",
                    "252 Response": "",
                    "Checked At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                }

                try:
                    if not hostname:
                        print("  INVALID NAT HOSTNAME")
                        base_result["253 IP"] = "INVALID NAT HOSTNAME"
                        results.append(base_result)
                        continue

                    ip253 = get_zabbix_ip(page, hostname)

                    if not ip253:
                        print("  IP NOT FOUND in Zabbix")
                        base_result["253 IP"] = "IP NOT FOUND"
                        results.append(base_result)
                        continue

                    ip252 = ip253.replace("10.253.", "10.252.", 1)

                    print("  253 IP:", ip253)
                    ping253, response253 = ping_ip(ip253)
                    print("  253 Ping:", ping253, response253)

                    print("  252 IP:", ip252)
                    ping252, response252 = ping_ip(ip252)
                    print("  252 Ping:", ping252, response252)

                    base_result.update(
                        {
                            "253 IP": ip253,
                            "253 Ping": ping253,
                            "253 Response": response253,
                            "252 IP": ip252,
                            "252 Ping": ping252,
                            "252 Response": response252,
                        }
                    )
                    results.append(base_result)

                except Exception as error:
                    print("  ERROR:", error)
                    base_result["253 IP"] = "ERROR"
                    base_result["253 Response"] = str(error)
                    results.append(base_result)

        finally:
            context.close()

    # --------------------------------------------------
    # EXCEL REPORT
    # --------------------------------------------------

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Connectivity Results"

    if excel_mode:
        headers = [
            "Case Number",
            "Account Name",
            "Case Owner",
            "253 IP",
            "253 Ping",
            "253 Response",
            "252 IP",
            "252 Ping",
            "252 Response",
            "Checked At",
        ]
    else:
        headers = [
            "NAT Hostname",
            "253 IP",
            "253 Ping",
            "253 Response",
            "252 IP",
            "252 Ping",
            "252 Response",
            "Checked At",
        ]

    worksheet.append(headers)

    for result in results:
        worksheet.append([result[header] for header in headers])

    for column in worksheet.columns:
        max_length = max(len(str(cell.value or "")) for cell in column)
        worksheet.column_dimensions[column[0].column_letter].width = min(
            max_length + 3, 35
        )

    filename = (
        "VPN_Connectivity_Report_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
        + ".xlsx"
    )
    output_path = os.path.join(os.getcwd(), filename)
    workbook.save(output_path)

    print("\n----------------------------------")
    print("CONNECTIVITY CHECK COMPLETED")
    print("----------------------------------")
    print("Total records:", len(records))
    print("Excel report:", output_path)
    print("----------------------------------")
    input("\nPress ENTER to close...")


if __name__ == "__main__":
    main()
