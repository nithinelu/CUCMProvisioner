"""Answer files for unattended (touchless) CUCM, IM&P and Unity Connection installs.

Reads the 'Install Settings' and 'Install Nodes' sheets and writes, per node, the
same platformConfig.xml that Cisco's Answer File Generator web page produces, plus
clusterConfig.xml for each publisher. Works offline.

Passwords are never read from or stored in the workbook; the caller passes them in.
The installer format only obfuscates them (fixed key), so treat the files as secret.
"""

import ipaddress
import os
import re
from xml.sax.saxutils import escape

from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes

try:                                            # moved in newer cryptography releases
    from cryptography.hazmat.decrepit.ciphers.algorithms import TripleDES
except ImportError:
    from cryptography.hazmat.primitives.ciphers.algorithms import TripleDES

SETTINGS_SHEET = "Install Settings"
NODES_SHEET = "Install Nodes"

VERSIONS = ["15", "14", "12.5.1", "12.0.1", "11.5.1", "11.0.1", "10.5.2", "10.0.1", "9.1.2",
            "9.1.1", "9.0.1"]

# role -> (cluster, product in the answer file, publisher?)
ROLES = {
    "CUCM Publisher": ("CUCM", "callmanager", True),
    "CUCM Subscriber": ("CUCM", "callmanager", False),
    "IM&P Node": ("CUCM", "cups", False),
    "Unity Connection Publisher": ("CUC", "connection", True),
    "Unity Connection Subscriber": ("CUC", "connection", False),
}

# (setting, default, note)
SETTINGS = [
    ("Version", "15", "CUCM / IM&P / Unity Connection release being installed"),
    ("OS Admin Username", "administrator", "Platform (CLI / OS Administration) user"),
    ("Application Username", "ccmadministrator", "CCMAdmin / CUCAdmin user"),
    ("Certificate Organization", "", "Required"),
    ("Certificate Unit", "", "Required"),
    ("Certificate Location", "", "Required, e.g. Muscat"),
    ("Certificate State", "", "Required, e.g. Muscat"),
    ("Certificate Country", "OM", "Required, two letters"),
    ("NTP Server 1", "", "Required - used by the publishers"),
    ("NTP Server 2", "", "optional"),
    ("NTP Server 3", "", "optional"),
    ("NTP Server 4", "", "optional"),
    ("NTP Server 5", "", "optional"),
    ("SMTP Server", "", "optional"),
    ("Dynamic Cluster Hours", "0", "0 = off, 1-24 = hours subscribers may auto-register"),
]

# (column, width, hint)
NODE_COLUMNS = [
    ("Role", 28, "one publisher per cluster"),
    ("Host Name", 20, "e.g. CUCM-PUB (no domain)"),
    ("IP Address", 16, ""),
    ("Subnet Mask", 16, "e.g. 255.255.255.0"),
    ("Gateway", 16, ""),
    ("Primary DNS", 16, "blank on other nodes = same as publisher"),
    ("Secondary DNS", 16, "optional"),
    ("Domain", 22, "blank on other nodes = same as publisher"),
    ("Time Zone", 22, "blank on other nodes = same as publisher"),
    ("IM&P Domain", 22, "first IM&P node only, e.g. example.om"),
    ("DHCP", 10, "Yes/No, default No"),
    ("MTU", 9, "optional, 552-1500"),
    ("NIC Speed", 11, "optional, default auto"),
    ("NIC Duplex", 11, "optional, default auto"),
]

SAMPLE_SETTINGS = {
    "Certificate Organization": "Example LLC", "Certificate Unit": "IT",
    "Certificate Location": "Muscat", "Certificate State": "Muscat",
    "NTP Server 1": "10.10.0.1",
}
SAMPLE_NODES = [
    {"Role": "CUCM Publisher", "Host Name": "CUCM-PUB", "IP Address": "10.10.0.5",
     "Subnet Mask": "255.255.255.0", "Gateway": "10.10.0.1", "Primary DNS": "10.10.0.2",
     "Secondary DNS": "10.10.0.3", "Domain": "example.om", "Time Zone": "Asia/Muscat"},
    {"Role": "CUCM Subscriber", "Host Name": "CUCM-SUB1", "IP Address": "10.10.0.6",
     "Subnet Mask": "255.255.255.0", "Gateway": "10.10.0.1"},
    {"Role": "IM&P Node", "Host Name": "IMP-PUB", "IP Address": "10.10.0.7",
     "Subnet Mask": "255.255.255.0", "Gateway": "10.10.0.1", "IM&P Domain": "example.om"},
    {"Role": "Unity Connection Publisher", "Host Name": "CUC-PUB", "IP Address": "10.10.0.8",
     "Subnet Mask": "255.255.255.0", "Gateway": "10.10.0.1", "Primary DNS": "10.10.0.2",
     "Domain": "example.om", "Time Zone": "Asia/Muscat"},
]

SYSTEM_USERS = {"root", "bin", "daemon", "adm", "lp", "sync", "shutdown", "halt", "mail", "news",
                "uucp", "operator", "games", "gopher", "ftp", "nobody", "vcsa"}


# --------------------------------------------------------------------------
# password encoding (fixed keys: the installer must be able to reverse it)
# --------------------------------------------------------------------------
_KEY = bytes.fromhex("EF00FF02FB00FF42")


def encode_password(password, version):
    raw = password.encode("latin-1")
    if len(raw) > 32:
        raise ValueError("Password is longer than 32 characters")
    if int(str(version).split(".")[0]) >= 15:
        if not raw:
            return ""
        # AES-256-CBC; key bytes are the first 32 *bits* of _KEY, one bit per byte
        bits = "".join(f"{b:08b}" for b in _KEY)[:32]
        key = bytes(int(b) for b in bits)
        cipher = Cipher(algorithms.AES(key), modes.CBC(key[:16]))
    else:
        cipher = Cipher(TripleDES(_KEY * 3), modes.ECB())       # K1=K2=K3 is single DES
    enc = cipher.encryptor()
    return (enc.update(raw.ljust(32, b"\0")) + enc.finalize()).hex().upper()


# --------------------------------------------------------------------------
# validation
# --------------------------------------------------------------------------
def _ip(text):
    try:
        return ipaddress.IPv4Address(text) != ipaddress.IPv4Address("0.0.0.0")
    except ValueError:
        return False


def _mask(text):
    try:
        ipaddress.IPv4Network(f"0.0.0.0/{text}")
        return "." in text and text != "0.0.0.0" and int(text.split(".")[0]) >= 128
    except ValueError:
        return False


def _hostname(text):
    return bool(re.fullmatch(r"[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?", text))


def _domain(text):
    return all(re.fullmatch(r"[A-Za-z](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?", p)
               for p in text.split("."))


def password_problem(password, version):
    """Why the installer would reject this password, or None."""
    if not password:
        return "is required"
    if " " in password:
        return "must not contain spaces"
    if not 6 <= len(password) <= 31:
        return "must be 6 to 31 characters"
    if not all(33 <= ord(c) <= 126 for c in password):
        return "may only contain printable ASCII characters"
    if not re.search(r"[A-Za-z0-9]", password):
        return "needs at least one letter or digit"
    if len(set(password)) < 5:
        return "needs at least 5 different characters"
    major, minor = (str(version).split(".") + ["0"])[:2]
    if (int(major), int(minor)) >= (12, 5):
        seq = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
        pos = [seq.find(c) for c in password]
        runs = sum(abs(b - a) == 1 for a, b in zip(pos, pos[1:]))
        if len(password) - runs < 6:
            return "is too simple (sequences such as abcd or 1234)"
    return None


def resolve_nodes(nodes):
    """Fill blank DNS / domain / time zone from the publisher of the same cluster."""
    pubs = {ROLES[n["Role"]][0]: n for n in nodes
            if n.get("Role") in ROLES and ROLES[n["Role"]][2]}
    out = []
    for n in nodes:
        n = dict(n)
        pub = pubs.get(ROLES.get(n.get("Role"), ("",))[0], {})
        if not n.get("Primary DNS"):
            for k in ("Primary DNS", "Secondary DNS"):
                n[k] = pub.get(k, "")
        for k in ("Domain", "Time Zone"):
            n[k] = n.get(k) or pub.get(k, "")
        out.append(n)
    return out


def validate(settings, nodes, time_zones=()):
    """-> list of problems as text (empty = ready to generate)."""
    bad = []
    s = settings
    if s.get("Version") not in VERSIONS:
        bad.append(f"{SETTINGS_SHEET}: Version must be one of {', '.join(VERSIONS)}")
    for k in ("OS Admin Username", "Application Username"):
        v = s.get(k, "")
        if not re.fullmatch(r"[A-Za-z][A-Za-z0-9_-]*", v) or v in SYSTEM_USERS:
            bad.append(f"{SETTINGS_SHEET}: {k} '{v}' is not allowed (start with a letter; "
                       "letters, digits, - and _ only; no system names)")
    for k, size in (("Organization", 64), ("Unit", 64), ("Location", 128), ("State", 128)):
        v = s.get(f"Certificate {k}", "")
        if not v or len(v) > size or "  " in v or \
                not re.fullmatch(r"[A-Za-z0-9 {}()\[\].,\-_:;]+", v):
            bad.append(f"{SETTINGS_SHEET}: Certificate {k} is required (max {size}; letters, "
                       "digits, spaces and . , - _ : ; ( ) only)")
    if not re.fullmatch(r"[A-Z]{2}", s.get("Certificate Country", "")):
        bad.append(f"{SETTINGS_SHEET}: Certificate Country must be a two-letter code, e.g. OM")
    ntp = [s.get(f"NTP Server {i}", "") for i in range(1, 6)]
    if not any(ntp):
        bad.append(f"{SETTINGS_SHEET}: at least one NTP server is required")
    for v in [x for x in ntp + [s.get("SMTP Server", "")] if x]:
        if not (_ip(v) or _domain(v)):
            bad.append(f"{SETTINGS_SHEET}: '{v}' is not a valid address or name")
    hours = s.get("Dynamic Cluster Hours") or "0"
    if not hours.isdigit() or int(hours) > 24:
        bad.append(f"{SETTINGS_SHEET}: Dynamic Cluster Hours must be 0 to 24")

    if not nodes:
        bad.append(f"{NODES_SHEET}: no nodes")
    hosts, ips = {}, {}
    for n in resolve_nodes(nodes):
        where = f"{NODES_SHEET} row {n.get('_row', '?')}"
        host, ip = n.get("Host Name", ""), n.get("IP Address", "")
        if n.get("Role") not in ROLES:
            bad.append(f"{where}: Role '{n.get('Role', '')}' is not valid")
            continue
        if not _hostname(host):
            bad.append(f"{where}: Host Name '{host}' is not valid (1-63 letters, digits, -)")
        for seen, value, what in ((hosts, host.lower(), "Host Name"), (ips, ip, "IP Address")):
            if value and value in seen:
                bad.append(f"{where}: {what} '{value}' is already used on row {seen[value]}")
            seen[value] = n.get("_row", "?")
        dhcp = _yes(n.get("DHCP"))
        if not dhcp or ip or ROLES[n["Role"]][2]:
            if not _ip(ip):
                bad.append(f"{where}: IP Address '{ip}' is not valid")
        if not dhcp:
            if not _mask(n.get("Subnet Mask", "")):
                bad.append(f"{where}: Subnet Mask '{n.get('Subnet Mask', '')}' is not valid")
            if not _ip(n.get("Gateway", "")):
                bad.append(f"{where}: Gateway '{n.get('Gateway', '')}' is not valid")
            elif _mask(n.get("Subnet Mask", "")) and _ip(ip) and ipaddress.IPv4Address(
                    n["Gateway"]) not in ipaddress.IPv4Network(f"{ip}/{n['Subnet Mask']}", False):
                bad.append(f"{where}: Gateway {n['Gateway']} is not in the node's subnet")
            if n.get("Primary DNS"):
                if not _ip(n["Primary DNS"]):
                    bad.append(f"{where}: Primary DNS '{n['Primary DNS']}' is not valid")
                if not n.get("Domain") or not _domain(n["Domain"]):
                    bad.append(f"{where}: Domain is required with DNS and must be valid")
            if n.get("Secondary DNS") and not _ip(n["Secondary DNS"]):
                bad.append(f"{where}: Secondary DNS '{n['Secondary DNS']}' is not valid")
            if not n.get("Primary DNS"):
                for v in ntp + [s.get("SMTP Server", "")]:
                    if v and not _ip(v):
                        bad.append(f"{where}: '{v}' is a name, but this node has no DNS")
        tz = n.get("Time Zone", "")
        if "/" not in tz or (time_zones and tz not in time_zones):
            bad.append(f"{where}: Time Zone '{tz}' is not valid, e.g. Asia/Muscat")
        if n.get("IM&P Domain") and not _domain(n["IM&P Domain"]):
            bad.append(f"{where}: IM&P Domain '{n['IM&P Domain']}' is not valid")
        mtu = n.get("MTU", "")
        if mtu and not (mtu.isdigit() and 552 <= int(mtu) <= 1500):
            bad.append(f"{where}: MTU must be 552 to 1500")
        speed, duplex = n.get("NIC Speed", ""), n.get("NIC Duplex", "").lower()
        if bool(speed) != bool(duplex) or speed not in ("", "10", "100") or \
                duplex not in ("", "half", "full"):
            bad.append(f"{where}: set NIC Speed (10/100) and NIC Duplex (Half/Full) together, "
                       "or leave both blank")
    for cluster, name in (("CUCM", "CUCM"), ("CUC", "Unity Connection")):
        members = [n for n in nodes if n.get("Role") in ROLES and ROLES[n["Role"]][0] == cluster]
        pubs = [n for n in members if ROLES[n["Role"]][2]]
        if members and len(pubs) != 1:
            bad.append(f"{NODES_SHEET}: the {name} cluster needs exactly one publisher "
                       f"(found {len(pubs)})")
    imp = [n for n in nodes if n.get("Role") == "IM&P Node"]
    if imp and not imp[0].get("IM&P Domain"):
        bad.append(f"{NODES_SHEET} row {imp[0].get('_row', '?')}: the first IM&P node needs an "
                   "IM&P Domain")
    return bad


def _yes(v):
    return str(v or "").strip().lower() in ("yes", "y", "true", "1")


# --------------------------------------------------------------------------
# XML
# --------------------------------------------------------------------------
def _leaf(tag, value, depth):
    pad = "  " * depth
    if value in ("", None):
        return f"{pad}<{tag}/>\n"
    return f"{pad}<{tag}>{escape(str(value), {chr(34): '&quot;'})}</{tag}>\n"


def _param(tag, name, default, value, depth=1):
    pad = "  " * depth
    out = f"{pad}<{tag}>\n" + _leaf("ParamNameText", name, depth + 1)
    if default is not None:
        out += _leaf("ParamDefaultValue", default, depth + 1)
    return out + _leaf("ParamValue", value, depth + 1) + f"{pad}</{tag}>\n"


def platform_config(node, publisher, settings, passwords, first_imp=False):
    """platformConfig.xml text for one (resolved) node."""
    s, version = settings, settings["Version"]
    product, is_pub = ROLES[node["Role"]][1:]
    first = "yes" if is_pub else "no"
    x = ['<?xml version="1.0"?>\n<PlatformData>\n', _leaf("Version", version, 1)]

    def p(*args, **kw):
        x.append(_param(*args, **kw))

    p("ProductDeployment", "Deployment", "CallManager", product)
    if first_imp:
        p("ImpDomainName", "First IMP node domain name", "none", node.get("IM&P Domain", ""))
    p("PlatformConfigurationDone", "Status of platform configuration", "no", "no")
    p("PreLoadedSoftware", "Create a pre loaded software node", "no", "yes")
    p("InstallType", "Install or upgrade type", "basic", "Basic Install")

    speed, mtu = node.get("NIC Speed", ""), node.get("MTU", "")
    nic, mtu_text = "Auto Configure speed and duplex", "MTU Size changed from OS default"
    p("LocalHostNICAuto", nic, "yes", "no" if speed else "yes")
    if speed:
        p("LocalHostNICSpeed", nic, "100", speed)
        p("LocalHostNICDuplex", nic, "Full", node["NIC Duplex"].lower())
        p("ChangeMTUSize", mtu_text, "no", "yes" if mtu else "no")
    if mtu:
        p("LocalHostMTUSize", "MTU Size", "1500", mtu)
        p("ChangeMTUSize", mtu_text, "no", "yes")

    dhcp = _yes(node.get("DHCP"))
    p("LocalHostName", "Host Name for this machine", "localhost", node["Host Name"])
    p("LocalHostDHCP", "Is DHCP enabled for this machine", "no", "yes" if dhcp else "no")
    if not dhcp:
        p("LocalHostIP0", "Host IP0 addr for this node", "127.0.0.1", node["IP Address"])
        p("LocalHostMask0", "Host IP0 mask for this node", "255.255.255.0", node["Subnet Mask"])
        p("LocalHostGW0", "Gateway for this node", "127.0.0.1", node["Gateway"])
        if node.get("Primary DNS"):
            p("LocalHostDnsPrimary", "Primary DNS server IP address", "0.0.0.0",
              node["Primary DNS"])
            p("LocalHostDnsSecondary", "Secondary DNS server IP address", "0.0.0.0",
              node.get("Secondary DNS", ""))
            p("LocalHostDomain", "Domain name for this machine", "cisco.com", node["Domain"])

    tz = node["Time Zone"].split("/")
    p("LocalHostTimezone", "Timezone for this node", "America/Los_Angeles", node["Time Zone"])
    p("LocalHostContinent", "Continent for this node", "America", tz[0])
    p("LocalHostCity", "City for this node", "Los_Angeles", tz[1])
    p("LocalHostAdminName", "Administrator name for this node", "administrator",
      s["OS Admin Username"])
    p("LocalHostAdminPwCrypt", "Admin PW for this node", "password",
      encode_password(passwords["os"], version))

    x.append("  <CertX509>\n")
    for tag, key in (("Org", "Organization"), ("Unit", "Unit"), ("Location", "Location"),
                     ("State", "State"), ("Country", "Country")):
        p(tag, f"Certification Signing Request {key}", "none", s[f"Certificate {key}"], depth=2)
    x.append("  </CertX509>\n")

    p("LocaleId", "Microsoft assigned locale identifier value", "00000409", "")
    p("RemoteServer", "Host name or IP address of remote SFTP server", "0.0.0.0", "")
    p("RemoteExportDirectory", "Directory for Export Data", "/tmp", "")
    p("RemoteServerLoginId", "Login id for remote server", "root", "")
    p("RemoteServerLoginPw", "Login PW for remote server", "password",
      encode_password("", version))
    p("CCMVersion", "CM version on the server backed up", "CCM ver 5.0", "")
    p("CcmFirstNode", "First CCM node in the cluster", "yes", first)
    if product == "callmanager" or product == "connection" and int(version.split(".")[0]) > 9:
        p("CallHomeDisable", "This tag will be present when SCH and ACH is disabled by the user",
          "Disable", "Disabled")

    security = encode_password(passwords["security"], version)
    p("SftpPwCrypt", "Security PW for this node", "password", security)
    p("IPSecFirstNode", "First IPSec node in the cluster", "yes", first)
    p("IPSecEnabled", "IPSec Configuration for this node", "no", "no")
    p("IPSecSecurityPwCrypt", "Security PW for this node", "password", security)
    if is_pub:
        for i in range(1, 6):
            if s.get(f"NTP Server {i}"):
                p("NtpServer", "Address Range for NTP server", "none", s[f"NTP Server {i}"])
        p("PostInstallAutoRegister", "Number of Hours to Enable Auto Register Post-Install on Pub",
          "24", s.get("Dynamic Cluster Hours") or "0")
    else:
        host, ip = publisher["Host Name"], publisher["IP Address"]
        p("CcmDBHost", "Host Name for DataBase", "none", host)
        p("CcmDBIpAddr", "Host IP Addr for DataBase", "none", ip)
        p("IPSecMasterHost", "Host name for IPSec", "none", host)
        p("IPSecMasterIpAddr", "Host IP Addr for IPSec", "none", ip)
        p("NTPServerHost", "Cluster NTP Server Host name", "none", host)
        p("NTPServerIpAddr", "Cluster NTP Server Host IP Addr", "none", ip)
    if s.get("SMTP Server"):
        p("SMTPHostName", "SMTP location for this node", "smtp.host", s["SMTP Server"])
    p("ApplUserUsername", "Application User Username", "CCMAdministrator",
      s["Application Username"])
    p("ApplUserPwCrypt", "Application User Password", "password",
      encode_password(passwords["app"], version))
    if product == "connection":
        p("DRSMasterHost", "DRSMasterHost", None, node["Host Name"])
    x.append("</PlatformData>\n")
    return "".join(x)


def cluster_config(publisher, others, version):
    """clusterConfig.xml text: the publisher and every other node of its cluster."""
    x = ['<?xml version="1.0"?>\n<ClusterData>\n', _leaf("Version", version, 1)]
    seen_imp = False
    for n in [publisher] + others:
        tag = "Publisher" if n is publisher else "Subscriber"
        imp = ROLES[n["Role"]][1] == "cups"
        first_imp = imp and not seen_imp
        seen_imp = seen_imp or imp
        x.append(f"  <{tag}>\n")
        x.append(_param("Hostname", "Host Name for this machine", "none", n["Host Name"], 2))
        x.append(_param("IpAddress", "Node Ip Address", "none", n.get("IP Address") or "none", 2))
        if first_imp:
            x.append(_param("ImpDomainName", "Domain Name", "none", n.get("IM&P Domain", ""), 2))
        x.append(_param("Role", "Node role", "none", "2" if imp else "1", 2))
        x.append(_param("Usage", "Node usage", "none",
                        "0" if n is publisher or first_imp else "1", 2))
        x.append(f"  </{tag}>\n")
    x.append("</ClusterData>\n")
    return "".join(x)


def build(settings, nodes, passwords):
    """-> [(relative path, xml text)], one folder per node."""
    files, seen_imp = [], False
    nodes = resolve_nodes(nodes)
    for cluster in ("CUCM", "CUC"):
        members = [n for n in nodes if ROLES[n["Role"]][0] == cluster]
        pub = next((n for n in members if ROLES[n["Role"]][2]), None)
        for n in members:
            first_imp = ROLES[n["Role"]][1] == "cups" and not seen_imp
            seen_imp = seen_imp or first_imp
            files.append((os.path.join(n["Host Name"], "platformConfig.xml"),
                          platform_config(n, pub, settings, passwords, first_imp)))
            if n is pub:
                files.append((os.path.join(n["Host Name"], "clusterConfig.xml"),
                              cluster_config(pub, [m for m in members if m is not pub],
                                             settings["Version"])))
    return files


def write(files, folder):
    for rel, text in files:
        path = os.path.join(folder, rel)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)
    return folder
