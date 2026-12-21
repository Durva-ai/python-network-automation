# VPN Connectivity Checker

## Overview

A Python-based network automation tool designed to check VPN connectivity across multiple network sites.

The script retrieves VPN IP addresses from Zabbix, performs ping tests against primary and secondary VPN addresses, and generates an Excel report containing the connectivity results.

## Features

- Accepts NAT hostnames through manual input or TXT files.
- Supports Excel input containing Case Number, Account Name and Case Owner.
- Retrieves VPN IP addresses from Zabbix using Playwright browser automation.
- Tests primary VPN connectivity using the 10.253.x.x address.
- Tests secondary VPN connectivity using the corresponding 10.252.x.x address.
- Records ping status and response times.
- Generates timestamped Excel connectivity reports.
- Preserves case numbers and case owner information in Excel-based reports.

## Technologies Used

- Python
- Playwright
- OpenPyXL
- Regular Expressions
- Windows Command Line Ping

## Project Structure

```text
vpn-connectivity-checker/
│
├── main.py
├── requirements.txt
└── README.md
```

## Requirements

- Python 3.x
- Access to a Zabbix environment
- Windows operating system
- Required Python packages listed in requirements.txt

## Installation

Install the required dependencies:

```bash
pip install -r requirements.txt
playwright install chromium
```

## Configuration

Configure the Zabbix server address using the `ZABBIX_URL` environment variable before running the script.

## Usage

Run the script:

```bash
python main.py
```

Follow the prompts to enter NAT hostnames or provide an Excel/TXT file path.

The script performs the VPN connectivity checks and generates an Excel report containing the results.

## Output

The generated report includes:

- NAT hostname
- Primary VPN IP and ping status
- Secondary VPN IP and ping status
- Ping response times
- Check timestamp
- Case details when Excel input is used

## Security

This project uses configurable server settings and local browser session storage. Do not commit credentials, authentication sessions, customer information or internal infrastructure details to the repository.

## Disclaimer

This project is intended as a network automation demonstration. Running it requires an authorised Zabbix environment and suitable network access.