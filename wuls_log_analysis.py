import pandas as pd
import ipaddress

from pathlib import Path
from openpyxl.utils import get_column_letter


def get_timestamp(line):
    if line.startswith("["):
        end = line.find("]")
        return line[1:end]
    return ""


def get_mac_address(line):
    start = line.find("src:")
    if start == -1:
        return ""

    start += 4
    end = line.find(" ", start)
    if end == -1:
        end = len(line)

    mac = line[start:end]
    mac = mac.replace("\x1b[0m", "").strip()

    return mac


def get_ipv6_address(line):
    start = line.find("src=")
    if start == -1:
        return ""

    start += 4
    end = line.find(" ", start)
    if end == -1:
        end = len(line)

    ipv6 = line[start:end]
    ipv6 = ipv6.replace("\x1b[0m", "").strip()

    return ipv6


# ==================== EXCEL FORMATTING =====================
def auto_width(writer):
    for worksheet in writer.book.worksheets:
        worksheet.freeze_panes = "A2"

        for column_cells in worksheet.columns:
            max_length = 0
            column_letter = get_column_letter(column_cells[0].column)

            for cell in column_cells:
                value = "" if cell.value is None else str(cell.value)
                max_length = max(max_length, len(value))

            worksheet.column_dimensions[column_letter].width = min(max_length + 2, 45)


# ===========================================================
# ENTER YOUR LOG FILE NAMES HERE BEFORE RUNNING THE SCRIPT
# You can keep absolute paths, or place log files in the same
# folder as this Python script and use only the file names.
# ===========================================================
LOG_FILE_NAMES = [
    r"C:\\Users\\DivitKumar\\Documents\\wuls_log_analysis\\log_files\\wuls.log-29062026 2",
    r"C:\\Users\\DivitKumar\\Documents\\wuls_log_analysis\\log_files\\wuls.log-30062026 2",
    r"C:\\Users\\DivitKumar\\Documents\\wuls_log_analysis\\log_files\\wuls.log-03072026",
    r"C:\\Users\\DivitKumar\\Documents\\wuls_log_analysis\\log_files\\wuls.log-02072026 1",
    r"C:\\Users\\DivitKumar\\Documents\\wuls_log_analysis\\log_files\\wuls.log-01072026 1",
]

OUTPUT_FILE_NAME = "wuls_connectivity_report.xlsx"


def ipv6_to_mac(ipv6_address):
    try:
        last_8_bytes = bytearray(ipaddress.IPv6Address(ipv6_address).packed[-8:])
    except ValueError:
        return ""

    last_8_bytes[0] ^= 0x02

    mac = []

    for byte in last_8_bytes:
        mac.append(format(byte, "02x"))

    return ":".join(mac)


def new_meter_record(mac_address):
    meter = {}

    meter["MAC_Address"] = mac_address
    meter["Connectivity_Status"] = ""
    meter["State_Number"] = 0

    meter["adv_sol"] = "No"
    meter["tls_init"] = "No"
    meter["cfg_sol"] = "No"
    meter["rpl_dao_connected"] = "No"

    meter["adv_sol_Count"] = 0
    meter["tls_init_Count"] = 0
    meter["cfg_sol_Count"] = 0
    meter["rpl_dao_Count"] = 0

    meter["adv_sol_First_Timestamp"] = ""
    meter["tls_init_First_Timestamp"] = ""
    meter["cfg_sol_First_Timestamp"] = ""
    meter["rpl_dao_First_Timestamp"] = ""

    meter["adv_sol_Last_Timestamp"] = ""
    meter["tls_init_Last_Timestamp"] = ""
    meter["cfg_sol_Last_Timestamp"] = ""
    meter["rpl_dao_Last_Timestamp"] = ""

    return meter


def update_meter_state(meter, state, timestamp):

    # --------------STATE 1--------------
    if state == "adv-sol":
        meter["adv_sol"] = "Yes"
        meter["adv_sol_Count"] += 1
        if meter["adv_sol_First_Timestamp"] == "":
            meter["adv_sol_First_Timestamp"] = timestamp

        meter["adv_sol_Last_Timestamp"] = timestamp

        if meter["State_Number"] < 1:
            meter["State_Number"] = 1
            meter["Connectivity_Status"] = "State 1 - adv-sol"

    # --------------STATE 2--------------
    elif state == "tls-init":
        meter["tls_init"] = "Yes"
        meter["tls_init_Count"] += 1
        if meter["tls_init_First_Timestamp"] == "":
            meter["tls_init_First_Timestamp"] = timestamp
        meter["tls_init_Last_Timestamp"] = timestamp
        if meter["State_Number"] < 2:
            meter["State_Number"] = 2
            meter["Connectivity_Status"] = "State 2 - tls-init"

    # --------------STATE 3--------------
    elif state == "cfg-sol":
        meter["cfg_sol"] = "Yes"
        meter["cfg_sol_Count"] += 1
        if meter["cfg_sol_First_Timestamp"] == "":
            meter["cfg_sol_First_Timestamp"] = timestamp
        meter["cfg_sol_Last_Timestamp"] = timestamp
        if meter["State_Number"] < 3:
            meter["State_Number"] = 3
            meter["Connectivity_Status"] = "State 3 - cfg-sol"

    # --------------STATE 4--------------
    elif state == "rpl-dao":
        meter["rpl_dao_connected"] = "Yes"
        meter["rpl_dao_Count"] += 1
        if meter["rpl_dao_First_Timestamp"] == "":
            meter["rpl_dao_First_Timestamp"] = timestamp
        meter["rpl_dao_Last_Timestamp"] = timestamp
        if meter["State_Number"] < 4:
            meter["State_Number"] = 4
            meter["Connectivity_Status"] = "State 4 - Connected / rpl-dao"


def extract_connectivity_event(line):
    timestamp = get_timestamp(line)

    if not timestamp:
        return None

    if "rx-icmp rpl-dao" in line:
        ipv6_address = get_ipv6_address(line).strip()
        if ipv6_address != "":
            mac_address = ipv6_to_mac(ipv6_address)

            if mac_address:
                return {
                    "Timestamp": timestamp,
                    "State": "rpl-dao",
                    "MAC_Address": mac_address,
                }

    mac_address = get_mac_address(line)

    if mac_address == "":
        return None

    state = ""

    if "adv-sol" in line:
        state = "adv-sol"

    elif "tls-init" in line:
        state = "tls-init"

    elif "cfg-sol" in line:
        state = "cfg-sol"

    if state != "":
        return {
            "Timestamp": timestamp,
            "State": state,
            "MAC_Address": mac_address,
        }


def main():
    log_files = []

    for file_name in LOG_FILE_NAMES:
        log_files.append(Path(file_name))

    missing_files = []
    for log_file in log_files:
        if not log_file.exists():
            missing_files.append(log_file)

    if missing_files:
        print("One or more log files were not found:")

        for missing_file in missing_files:
            print(" " + str(missing_file))

        input("Press Enter to exit...")
        return

    output_file = Path(OUTPUT_FILE_NAME)

    meters = {}

    for log_file in log_files:
        print("Reading log file: " + str(log_file))

        with log_file.open("r", encoding="utf-8", errors="replace") as file:

            for line in file:
                event = extract_connectivity_event(line)

                if not event:
                    continue

                mac_address = event["MAC_Address"]
                state = event["State"]
                timestamp = event["Timestamp"]

                if mac_address not in meters:
                    meters[mac_address] = new_meter_record(mac_address)

                update_meter_state(meters[mac_address], state, timestamp)

    meter_rows = list(meters.values())

    meter_status_table = pd.DataFrame(
        meter_rows,
        columns=[
            "MAC_Address",
            "Connectivity_Status",
            "State_Number",
            "adv_sol",
            "tls_init",
            "cfg_sol",
            "rpl_dao_connected",
            "adv_sol_Count",
            "tls_init_Count",
            "cfg_sol_Count",
            "rpl_dao_Count",
            "adv_sol_First_Timestamp",
            "tls_init_First_Timestamp",
            "cfg_sol_First_Timestamp",
            "rpl_dao_First_Timestamp",
            "adv_sol_Last_Timestamp",
            "tls_init_Last_Timestamp",
            "cfg_sol_Last_Timestamp",
            "rpl_dao_Last_Timestamp",
        ],
    )

    if not meter_status_table.empty:
        meter_status_table = meter_status_table.sort_values(
            by=["State_Number", "MAC_Address"], ascending=[False, True]
        )

    state1_count = 0
    state2_count = 0
    state3_count = 0
    state4_count = 0

    for status in meter_status_table["Connectivity_Status"]:
        if status == "State 1 - adv-sol":
            state1_count += 1
        elif status == "State 2 - tls-init":
            state2_count += 1
        elif status == "State 3 - cfg-sol":
            state3_count += 1
        elif status == "State 4 - Connected / rpl-dao":
            state4_count += 1

    state_table = pd.DataFrame(
        [
            {
                "Connectivity State": "State 1 - adv-sol",
                "Meter_Count": state1_count,
            },
            {
                "Connectivity State": "State 2 - tls-init",
                "Meter_Count": state2_count,
            },
            {
                "Connectivity State": "State 3 - cfg-sol",
                "Meter_Count": state3_count,
            },
            {
                "Connectivity State": "State 4 - Connected / rpl-dao",
                "Meter_Count": state4_count,
            },
        ]
    )

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

        meter_status_table.to_excel(
            writer, index=False, sheet_name="Meter Connectivity Status"
        )

        state_table.to_excel(writer, index=False, sheet_name="Connectivity State Count")

        auto_width(writer)

    print("Excel report created: " + str(output_file))
    print("Unique MAC addresses found: " + str(len(meter_status_table)))


if __name__ == "__main__":
    main()
