
from datetime import datetime


def check_vpn_status():
    print("Checking VPN connectivity...")
    print("Primary VPN: NOT TESTED")
    print("Secondary VPN: NOT TESTED")


def main():
    print("=" * 40)
    print("VPN CONNECTIVITY CHECKER")
    print("=" * 40)
    print(f"Check started: {datetime.now()}")
    
    check_vpn_status()

    print("=" * 40)
    print("Check completed.")
    print("=" * 40)


if __name__ == "__main__":
    main()
