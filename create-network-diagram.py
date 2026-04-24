import win32com.client
import os
from datetime import datetime


# ------------------------------------------------------------
# Helper functions
# ------------------------------------------------------------

def inches(value):
    """
    Visio coordinates are usually in inches.
    """
    return value


def add_rectangle(page, x1, y1, x2, y2, text, fill_rgb="RGB(240,240,240)", line_rgb="RGB(80,80,80)"):
    """
    Add a rectangle shape to the Visio page.
    """
    shape = page.DrawRectangle(
        inches(x1),
        inches(y1),
        inches(x2),
        inches(y2)
    )

    shape.Text = text

    shape.CellsU("FillForegnd").FormulaU = fill_rgb
    shape.CellsU("LineColor").FormulaU = line_rgb
    shape.CellsU("LineWeight").FormulaU = "1.25 pt"

    # Text formatting
    shape.CellsU("Char.Size").FormulaU = "9 pt"
    shape.CellsU("Para.HorzAlign").FormulaU = "1"  # Center

    return shape


def add_text(page, x1, y1, x2, y2, text, size="14 pt", bold=True):
    """
    Add a text-only box.
    """
    shape = page.DrawRectangle(
        inches(x1),
        inches(y1),
        inches(x2),
        inches(y2)
    )

    shape.Text = text

    shape.CellsU("FillPattern").FormulaU = "0"
    shape.CellsU("LinePattern").FormulaU = "0"
    shape.CellsU("Char.Size").FormulaU = size
    shape.CellsU("Char.Style").FormulaU = "1" if bold else "0"

    return shape


def add_vm(page, x, y, name, ip_address):
    """
    Add a VM-like shape.
    """
    vm = add_rectangle(
        page,
        x,
        y,
        x + 1.4,
        y + 0.55,
        f"{name}\n{ip_address}",
        fill_rgb="RGB(221,235,247)",
        line_rgb="RGB(47,84,150)"
    )

    vm.CellsU("Rounding").FormulaU = "0.08 in"
    return vm


def add_nsg(page, x, y, name, rules):
    """
    Add a Network Security Group shape.
    """
    rule_text = "\n".join([f"- {rule}" for rule in rules])

    nsg = add_rectangle(
        page,
        x,
        y,
        x + 2.2,
        y + 1.0,
        f"{name}\n{rule_text}",
        fill_rgb="RGB(252,228,214)",
        line_rgb="RGB(197,90,17)"
    )

    nsg.CellsU("Rounding").FormulaU = "0.08 in"
    shape_text = nsg.Characters
    shape_text.CharProps(7)  # just touches text object to avoid COM lazy issues

    return nsg


def connect_shapes(page, from_shape, to_shape, label=None):
    """
    Draw a dynamic connector between two shapes.
    """
    connector = page.Drop(
        page.Application.ConnectorToolDataObject,
        0,
        0
    )

    connector.CellsU("BeginX").GlueTo(from_shape.CellsU("PinX"))
    connector.CellsU("EndX").GlueTo(to_shape.CellsU("PinX"))

    connector.CellsU("LineColor").FormulaU = "RGB(100,100,100)"
    connector.CellsU("LineWeight").FormulaU = "1 pt"

    if label:
        connector.Text = label
        connector.CellsU("Char.Size").FormulaU = "8 pt"

    return connector


# ------------------------------------------------------------
# Main diagram generation
# ------------------------------------------------------------

def create_azure_network_visio(output_file):
    visio = win32com.client.Dispatch("Visio.Application")
    visio.Visible = True

    document = visio.Documents.Add("")
    page = visio.ActivePage

    # Page setup
    page.PageSheet.CellsU("PageWidth").FormulaU = "16 in"
    page.PageSheet.CellsU("PageHeight").FormulaU = "10 in"

    # Title
    add_text(
        page,
        0.5,
        9.35,
        15.5,
        9.85,
        "Azure Network Diagram - VNets, Subnets, NSGs and Virtual Machines",
        size="16 pt",
        bold=True
    )

    # --------------------------------------------------------
    # VNet 1
    # --------------------------------------------------------

    vnet1 = add_rectangle(
        page,
        0.75,
        5.1,
        7.6,
        9.0,
        "VNet: vnet-prod-eastasia\nAddress Space: 10.10.0.0/16",
        fill_rgb="RGB(226,239,218)",
        line_rgb="RGB(84,130,53)"
    )

    subnet1 = add_rectangle(
        page,
        1.1,
        7.0,
        4.0,
        8.45,
        "Subnet: snet-app\nCIDR: 10.10.1.0/24",
        fill_rgb="RGB(235,247,228)",
        line_rgb="RGB(112,173,71)"
    )

    subnet2 = add_rectangle(
        page,
        4.25,
        7.0,
        7.15,
        8.45,
        "Subnet: snet-db\nCIDR: 10.10.2.0/24",
        fill_rgb="RGB(235,247,228)",
        line_rgb="RGB(112,173,71)"
    )

    nsg_app = add_nsg(
        page,
        1.2,
        5.7,
        "NSG: nsg-app",
        [
            "Allow HTTPS 443",
            "Allow App Gateway",
            "Deny Internet Inbound"
        ]
    )

    nsg_db = add_nsg(
        page,
        4.45,
        5.7,
        "NSG: nsg-db",
        [
            "Allow SQL 1433 from app",
            "Deny Internet Inbound"
        ]
    )

    vm_app_1 = add_vm(page, 1.25, 7.65, "vm-app-01", "10.10.1.10")
    vm_app_2 = add_vm(page, 2.55, 7.65, "vm-app-02", "10.10.1.11")

    vm_db_1 = add_vm(page, 4.55, 7.65, "vm-db-01", "10.10.2.10")
    vm_db_2 = add_vm(page, 5.85, 7.65, "vm-db-02", "10.10.2.11")

    connect_shapes(page, nsg_app, subnet1, "associated")
    connect_shapes(page, nsg_db, subnet2, "associated")
    connect_shapes(page, vm_app_1, vm_db_1, "SQL traffic")
    connect_shapes(page, vm_app_2, vm_db_2, "SQL traffic")

    # --------------------------------------------------------
    # VNet 2
    # --------------------------------------------------------

    vnet2 = add_rectangle(
        page,
        8.25,
        5.1,
        15.1,
        9.0,
        "VNet: vnet-prod-southeastasia\nAddress Space: 10.20.0.0/16",
        fill_rgb="RGB(226,239,218)",
        line_rgb="RGB(84,130,53)"
    )

    subnet3 = add_rectangle(
        page,
        8.6,
        7.0,
        11.5,
        8.45,
        "Subnet: snet-web\nCIDR: 10.20.1.0/24",
        fill_rgb="RGB(235,247,228)",
        line_rgb="RGB(112,173,71)"
    )

    subnet4 = add_rectangle(
        page,
        11.75,
        7.0,
        14.65,
        8.45,
        "Subnet: snet-mgmt\nCIDR: 10.20.10.0/24",
        fill_rgb="RGB(235,247,228)",
        line_rgb="RGB(112,173,71)"
    )

    nsg_web = add_nsg(
        page,
        8.75,
        5.7,
        "NSG: nsg-web",
        [
            "Allow HTTP 80",
            "Allow HTTPS 443",
            "Deny RDP Internet"
        ]
    )

    nsg_mgmt = add_nsg(
        page,
        12.0,
        5.7,
        "NSG: nsg-mgmt",
        [
            "Allow RDP from VPN",
            "Allow SSH from VPN",
            "Deny Internet Inbound"
        ]
    )

    vm_web_1 = add_vm(page, 8.75, 7.65, "vm-web-01", "10.20.1.10")
    vm_web_2 = add_vm(page, 10.05, 7.65, "vm-web-02", "10.20.1.11")

    vm_jump = add_vm(page, 12.2, 7.65, "vm-jumpbox-01", "10.20.10.10")

    connect_shapes(page, nsg_web, subnet3, "associated")
    connect_shapes(page, nsg_mgmt, subnet4, "associated")

    # --------------------------------------------------------
    # VNet Peering
    # --------------------------------------------------------

    connect_shapes(page, vnet1, vnet2, "VNet peering")

    # --------------------------------------------------------
    # On-prem / VPN representation
    # --------------------------------------------------------

    on_prem = add_rectangle(
        page,
        0.75,
        1.0,
        4.3,
        3.0,
        "On-Premises Network\nCIDR: 172.16.0.0/16\nConnected via VPN / ExpressRoute",
        fill_rgb="RGB(217,225,242)",
        line_rgb="RGB(68,84,106)"
    )

    vpn_gateway = add_rectangle(
        page,
        5.1,
        1.25,
        7.5,
        2.75,
        "Azure VPN Gateway\nGatewaySubnet\n10.10.255.0/27",
        fill_rgb="RGB(255,242,204)",
        line_rgb="RGB(191,144,0)"
    )

    connect_shapes(page, on_prem, vpn_gateway, "IPsec tunnel")
    connect_shapes(page, vpn_gateway, vnet1, "gateway connection")

    # --------------------------------------------------------
    # Legend
    # --------------------------------------------------------

    add_text(
        page,
        9.0,
        3.25,
        14.8,
        4.5,
        "Legend:\nGreen = Virtual Network / Subnet\nOrange = Network Security Group\nBlue = Virtual Machine\nYellow = VPN Gateway",
        size="9 pt",
        bold=False
    )

    # Save the file
    document.SaveAs(output_file)

    print(f"Visio diagram created successfully: {output_file}")


# ------------------------------------------------------------
# Run
# ------------------------------------------------------------

if __name__ == "__main__":
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    output_path = os.path.join(
        os.getcwd(),
        f"azure_network_diagram_{timestamp}.vsdx"
    )

    create_azure_network_visio(output_path)