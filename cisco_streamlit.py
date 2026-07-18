import os
import pandas as pd
import streamlit as st
from io import BytesIO


st.title("NXOS_T0_EXCEL")

show_run_file = st.file_uploader(
    "Upload show run output",
    type=["txt"],
    key="show_run"
)

show_int_status_file = st.file_uploader(
    "Upload show interface status output",
    type=["txt"],
    key="int_status"
)

show_cdp_file = st.file_uploader(
    "Upload show cdp neighbors detail output",
    type=["txt"],
    key="cdp"
)

def read_uploaded_txt(uploaded_file):
    raw = uploaded_file.getvalue()

    try:
        return raw.decode("utf-8").splitlines()
    except UnicodeDecodeError:
        return raw.decode("latin-1").splitlines()


if show_run_file and show_int_status_file and show_cdp_file:
    st.success("All files uploaded successfully")

    show_run_lines = read_uploaded_txt(show_run_file)
    show_int_status_lines = read_uploaded_txt(show_int_status_file)
    show_cdp_lines = read_uploaded_txt(show_cdp_file)

    def normalize_interface_name(if_name):  
        if not if_name:
            return if_name

        if if_name.startswith("Eth"):
            return if_name.replace("Eth", "Ethernet", 1)
        elif if_name.startswith("Gi"):
            return if_name.replace("Gi", "GigabitEthernet", 1)
        elif if_name.startswith("Te"):
            return if_name.replace("Te", "TenGigabitEthernet", 1)
        elif if_name.startswith("Po"):
            return if_name.replace("Po", "Port-channel", 1)
        else:
            return if_name
        
    

# ================== PARSE SHOW RUN ==================
    def parse_show_run(show_run_file):
        interfaces = {}
        current_interface = None

       
        for line in show_run_file:
            line = line.strip()

            if line.startswith("interface"):
                current_interface = line.split()[1]
                interfaces[current_interface] = {
                    "Description": "",
                    "VLANs": "",
                    "IP Address": "",
                    "Port Channel": ""
                }

            elif current_interface:
                if line.startswith("description"):
                    interfaces[current_interface]["Description"] = line.replace("description", "").strip()

                elif line == "shutdown":
                    interfaces[current_interface]["Shutdown"] = "down"

                elif line.startswith("ip address"):
                    interfaces[current_interface]["IP Address"] = " ".join(line.split()[2:])

                elif "switchport access vlan" in line:
                    interfaces[current_interface]["VLANs"] = line.split()[-1]

                elif "switchport trunk allowed vlan add" in line:
                    added_vlans = line.split()[-1]
                    existing = interfaces[current_interface].get("VLANs", "")
                    if existing:
                        interfaces[current_interface]["VLANs"] = f"{existing},{added_vlans}"
                    else:
                        interfaces[current_interface]["VLANs"] = added_vlans


                elif "switchport trunk allowed vlan" in line:
                    interfaces[current_interface]["VLANs"] = line.split()[-1]

                elif line.startswith("channel-group"):
                    channel_number = line.split()[1]
                    interfaces[current_interface]["Port Channel"] = f"Port-channel{channel_number}"

        return interfaces


# ================== PARSE SHOW INTERFACE STATUS ==================

    def parse_show_interface_status(nxos_status_file):
        """
        Parse NX-OS 'show interface status' fixed-width output into a dictionary:
        { interface_name: operational_status }
        """
        interface_status = {}

        
        for line in nxos_status_file:
            # Skip empty lines or headers/separators
            if not line.strip() or line.startswith('Port') or line.startswith('--'):
                continue

            # NX-OS fixed column positions (example typical widths):
            # Port(13), Name(19), Status(13), Vlan(10), Duplex(7), Speed(9), Type(20)
            interface_name = line[0:13].strip()
            status = line[32:43].strip()  # Status column

            # Normalize interface names
            interface_name = normalize_interface_name(interface_name)

            # Only include valid NX-OS states
            valid_states = ['connected', 'disabled', 'errDisabled']
            if status in valid_states:
                interface_status[interface_name] = status

        return interface_status



# ================== PARSE SHOW CDP NEIGHBORS ==================
    def parse_show_cdp_neighbors(show_cdp_file):
        """
        Parse NX-OS 'show cdp neighbors detail' output.
        Returns:
            {
                'Ethernet1/1': {
                    'Neighbour': 'DEVICE_NAME',
                    'Neighbour Interface': 'Ethernet2/11'
                },
                ...
            }
        """
        cdp_neighbors = {}
        current_device = None
        for line in show_cdp_file:
            line = line.strip()

            if not line:
                continue

            # NX-OS detail output uses either 'Device ID' or 'System Name'
            if line.startswith(("Device ID:", "System Name:")):
                current_device = line.split(":", 1)[1].strip()
                continue

            # Interface mapping line
            if line.startswith("Interface:") and "Port ID" in line:
                # Example:
                # Interface: mgmt0, Port ID (outgoing port): Eth2/11
                try:
                    left, right = line.split(", Port ID (outgoing port):", 1)

                    local_interface = left.replace("Interface:", "").strip()
                    neighbor_interface = right.strip()

                    cdp_neighbors[local_interface] = {
                        "Neighbour": current_device,
                        "Neighbour Interface": neighbor_interface
                    }

                except ValueError:
                    continue

        return cdp_neighbors



# ================== MAIN ==================

    show_run_data = parse_show_run(show_run_lines)
    interface_status_data = parse_show_interface_status(show_int_status_lines)
    cdp_neighbor_data = parse_show_cdp_neighbors(show_cdp_lines)

    rows = []

    for interface, data in show_run_data.items():
        row = {
            "Interface": interface,
            "Description": data["Description"],
            "Status": interface_status_data.get(interface),
            "VLANs": data["VLANs"],
            "IP Address": data["IP Address"],
            "Port Channel": data["Port Channel"],
            "Neighbour": cdp_neighbor_data.get(interface, {}).get("Neighbour", ""),
            "Neighbour Interface": cdp_neighbor_data.get(interface, {}).get("Neighbour Interface", "")
        }
        rows.append(row)

    df = pd.DataFrame(rows)
    st.dataframe(df)

    def dataframe_to_excel_bytes(df):
        output = BytesIO()
        df.to_excel(output, index=False, engine="openpyxl")
        output.seek(0)
        return output


    excel_file = dataframe_to_excel_bytes(df)

    st.download_button(
        "Download Excel",
        data=excel_file,
        file_name="switch_interfaces.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

#if __name__ == "__main__":
 #   main()





