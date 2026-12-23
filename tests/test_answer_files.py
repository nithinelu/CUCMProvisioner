"""Answer files must be byte-identical to Cisco's Answer File Generator.

answer_files_expected.json holds "length sha256[:16]" of the files Cisco's page generated for the same
(made-up) input on 2026-12-23. No Cisco code or output is stored here.

    py tests/test_answer_files.py
"""

import hashlib
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, ".."))

from cucm_provisioner import answer_files as af      # noqa: E402

SETTINGS = {
    "OS Admin Username": "administrator", "Application Username": "ccmadministrator",
    "Certificate Organization": "Example LLC", "Certificate Unit": "IT",
    "Certificate Location": "Muscat", "Certificate State": "Muscat",
    "Certificate Country": "OM", "NTP Server 1": "10.10.0.1", "NTP Server 2": "ntp.example.om",
    "Dynamic Cluster Hours": "0",
}
PASSWORDS = {"os": 'Os&Pw<9>x"Q', "security": "Sec_Pw-2026z", "app": "App'Pw7#kLm"}
NET = {"Subnet Mask": "255.255.255.0", "Gateway": "10.10.0.1", "Primary DNS": "10.10.0.2",
       "Secondary DNS": "10.10.0.3", "Domain": "example.om", "Time Zone": "Asia/Muscat",
       "IM&P Domain": "im.example.om"}
VARIANTS = {"plain": ({}, {}),
            "nic": ({"SMTP Server": "10.10.0.9"},
                    {"NIC Speed": "100", "NIC Duplex": "Full", "MTU": "1400"})}
CASES = [("callmanager", "yes", "", "CUCM Publisher"), ("callmanager", "no", "", "CUCM Subscriber"),
         ("connection", "yes", "", "Unity Connection Publisher"),
         ("connection", "no", "", "Unity Connection Subscriber"),
         ("cups", "no", "0", "IM&P Node"), ("cups", "no", "1", "IM&P Node")]


def fingerprint(text):
    return f"{len(text)} {hashlib.sha256(text.encode()).hexdigest()[:16]}"


def node(role, host, ip, **extra):
    return {"Role": role, "Host Name": host, "IP Address": ip, **NET, **extra}


def generate():
    out = {}
    for version in ("15", "12.5.1"):
        for vname, (sett, extra) in VARIANTS.items():
            s = {**SETTINGS, **sett, "Version": version}
            for product, first, index, role in CASES:
                pub = node("CUCM Publisher", "PUB1", "10.10.0.5")
                me = node(role, *(("PUB1", "10.10.0.5") if first == "yes" else
                                  ("SUB1", "10.10.0.6")), **extra)
                out["|".join((version, vname, product, first, index))] = af.platform_config(
                    me, pub, s, PASSWORDS, first_imp=index == "0")
    for product, role in (("callmanager", "CUCM Subscriber"), ("cups", "IM&P Node"),
                          ("connection", "Unity Connection Subscriber")):
        out[f"C|{product}"] = af.cluster_config(
            node("CUCM Publisher", "PUB1", "10.10.0.5"),
            [node(role, "SUB1", "10.10.0.6"), node(role, "SUB2", "10.10.0.7")], "15")
    return out


def test_validation():
    s = {**dict((k, d) for k, d, _ in af.SETTINGS), **af.SAMPLE_SETTINGS}
    nodes = [dict(n, _row=i) for i, n in enumerate(af.SAMPLE_NODES, start=3)]
    assert af.validate(s, nodes) == [], af.validate(s, nodes)
    broken = [
        ({"Version": "13"}, {}, "Version"), ({"OS Admin Username": "root"}, {}, "OS Admin"),
        ({"Certificate Unit": ""}, {}, "Certificate Unit"), ({"NTP Server 1": ""}, {}, "NTP"),
        ({"Certificate Country": "Oman"}, {}, "two-letter"),
        ({"Dynamic Cluster Hours": "30"}, {}, "Dynamic"),
        ({}, {"IP Address": "10.10.0.300"}, "IP Address"), ({}, {"Host Name": "pub_1"}, "Host Name"),
        ({}, {"Subnet Mask": "255.0.255.0"}, "Subnet Mask"),
        ({}, {"Gateway": "10.99.0.1"}, "not in the node's subnet"),
        ({}, {"Host Name": "CUCM-SUB1"}, "already used"), ({}, {"Time Zone": "Muscat"}, "Time Zone"),
        ({}, {"Role": "CUCM Subscriber"}, "exactly one publisher"),
        ({}, {"NIC Speed": "100"}, "NIC Speed"), ({}, {"MTU": "9000"}, "MTU"),
    ]
    for sett, change, expect in broken:
        bad = af.validate({**s, **sett}, [{**nodes[0], **change}] + nodes[1:])
        assert any(expect in b for b in bad), (sett, change, bad)
    for pw, ok in (("Cisco-7xQ!", True), ("abc12", False), ("has space1", False),
                   ("aaaaaaa1", False), ("abcdefgh12", False), ("", False), ("x" * 32, False)):
        assert (af.password_problem(pw, "15") is None) is ok, pw


def main():
    with open(os.path.join(HERE, "answer_files_expected.json"), encoding="utf-8") as f:
        expected = json.load(f)
    got = {k: fingerprint(v) for k, v in generate().items()}
    wrong = [k for k in expected if got.get(k) != expected[k]]
    print(f"{len(expected) - len(wrong)}/{len(expected)} files identical to Cisco's generator")
    for k in wrong:
        print("  DIFFERENT", k, "expected", expected[k], "got", got.get(k))
    assert not wrong and set(got) == set(expected)
    test_validation()
    print("validation rules OK")


if __name__ == "__main__":
    main()
