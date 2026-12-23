"""CUCMProvisioner - command line (same engine as the dashboard app).

    py deploy_cli.py template  CUCMProvisioner.xlsx [--sample]
    py deploy_cli.py validate  CUCMProvisioner.xlsx [--version 12.5]
    py deploy_cli.py dry-run   CUCMProvisioner.xlsx [--version 12.5]
    py deploy_cli.py deploy    CUCMProvisioner.xlsx --host 10.1.1.10 --user axladmin
                               [--version auto] [--sheets "Partitions,Calling Search Spaces"]
                               [--stop-on-error] [--redo] [--in-place]
    py deploy_cli.py inventory --host 10.1.1.10 --user axladmin
    py deploy_cli.py answer-files CUCMProvisioner.xlsx [--out folder] [--add-sheets]
    py deploy_cli.py rollback  CUCMProvisioner_result_xxx.xlsx
"""

import argparse
import getpass
import os
import sys

from cucm_provisioner import CREDIT_ASCII, __version__, answer_files, workbook
from cucm_provisioner.axl_client import AXLClient, AXLError
from cucm_provisioner.engine import Deployer, results_for_workbook
from cucm_provisioner.sample import SAMPLE
from cucm_provisioner.schema import get_schema

HERE = os.path.dirname(os.path.abspath(__file__))
LOG_DIR = os.path.join(HERE, "logs")


def connect(args):
    if not args.host or not args.user:
        raise SystemExit("--host and --user are required to talk to CUCM")
    pwd = os.environ.get("CUCM_AXL_PASSWORD") or getpass.getpass(f"AXL password for {args.user}: ")
    client = AXLClient(args.host, args.user, pwd, verify_tls=args.verify_tls)
    axl, cucm = client.connect(args.version)
    print(f"Connected to {args.host}: CUCM {cucm}, AXL {axl}")
    return client


def make_answer_files(args):
    if args.add_sheets:
        workbook.add_install_sheets(args.workbook)
        print("Install sheets are in", args.workbook)
        return 0
    install = workbook.read_install(args.workbook)
    if install is None:
        print("No install sheets in this workbook - run again with --add-sheets first.")
        return 1
    settings, nodes = install
    problems = answer_files.validate(settings, nodes, get_schema().enums.get("XTimeZone") or ())
    for p in problems:
        print("[ERROR]", p)
    if problems:
        return 1
    passwords = {}
    for key, text in (("os", "OS administrator"), ("security", "Security"),
                      ("app", "Application user")):
        first = getpass.getpass(f"{text} password: ")
        problem = answer_files.password_problem(first, settings["Version"])
        if not problem and getpass.getpass("  confirm: ") != first:
            problem = "does not match its confirmation"
        if problem:
            print(f"{text} password {problem}.")
            return 1
        passwords[key] = first
    folder = args.out or os.path.splitext(args.workbook)[0] + "_answer_files"
    files = answer_files.build(settings, nodes, passwords)
    answer_files.write(files, folder)
    for rel, _ in files:
        print("  ", os.path.join(folder, rel))
    print("Keep these files private: the passwords in them can be reversed.")
    return 0


def main():
    ap = argparse.ArgumentParser(description="CUCMProvisioner - Excel-driven CUCM configuration over AXL",
                                 epilog=CREDIT_ASCII)
    ap.add_argument("--about", action="version", version=f"CUCMProvisioner {__version__}  {CREDIT_ASCII}")
    ap.add_argument("command", choices=["template", "validate", "dry-run", "deploy", "inventory",
                                        "answer-files", "rollback"])
    ap.add_argument("workbook", nargs="?")
    ap.add_argument("--host")
    ap.add_argument("--user")
    ap.add_argument("--version", default="auto", help="AXL version, e.g. 12.5 (default: auto-detect)")
    ap.add_argument("--sheets", help="comma separated sheet names (default: all)")
    ap.add_argument("--stop-on-error", action="store_true")
    ap.add_argument("--redo", action="store_true", help="also run rows already marked Success")
    ap.add_argument("--in-place", action="store_true", help="write results into the same workbook")
    ap.add_argument("--verify-tls", action="store_true")
    ap.add_argument("--sample", action="store_true", help="template: include the Oman example rows")
    ap.add_argument("--out", help="answer-files: output folder")
    ap.add_argument("--add-sheets", action="store_true",
                    help="answer-files: add the install sheets to an existing workbook")
    args = ap.parse_args()

    if args.command == "template":
        path = args.workbook or "CUCMProvisioner.xlsx"
        workbook.build_template(path, SAMPLE if args.sample else None)
        print("Template written:", path)
        return 0

    if args.command == "inventory":
        dep = Deployer(connect(args), log=print)
        for sheet, count in dep.inventory().items():
            print(f"  {sheet:<30} {count}")
        return 0

    if not args.workbook:
        ap.error("workbook path is required")
    if not os.path.exists(args.workbook):
        ap.error(f"workbook not found: {args.workbook}")

    if args.command == "answer-files":
        return make_answer_files(args)

    if args.command == "rollback":
        base, ext = os.path.splitext(args.workbook)
        out = f"{base}_ROLLBACK{ext}"
        n = workbook.make_rollback(args.workbook, out)
        print(f"{n} row(s) set to Delete -> {out}")
        return 0

    data = workbook.read_workbook(args.workbook)
    client = connect(args) if args.command == "deploy" else None
    version = client.version if client else ("12.5" if args.version == "auto" else args.version)
    dep = Deployer(client, version=version, log=print, log_dir=LOG_DIR)

    issues = dep.validate(data)
    for i in issues:
        print(i)
    errors = [i for i in issues if i.level == "ERROR"]
    print(f"{len(errors)} error(s), {len(issues) - len(errors)} warning/info(s)")
    if args.command == "validate":
        return 1 if errors else 0
    if errors and args.command == "deploy":
        print("Fix the errors first.")
        return 1

    sheets = [s.strip() for s in args.sheets.split(",")] if args.sheets else None
    tasks = dep.plan(data, sheets, skip_done=not args.redo)
    print(f"{len(tasks)} request(s) planned (AXL {version})")
    dep.run(tasks, dry_run=args.command == "dry-run", stop_on_error=args.stop_on_error)
    summary = {}
    for t in tasks:
        summary[t.status] = summary.get(t.status, 0) + 1
    print("Summary:", ", ".join(f"{k} {v}" for k, v in sorted(summary.items())))
    if args.command != "deploy":
        return 0
    out = None if args.in_place else workbook.default_output_path(args.workbook)
    try:
        written = workbook.write_results(args.workbook, results_for_workbook(tasks), out)
        print("Results written to", written)
    except PermissionError:
        print("Could not save results - close the workbook in Excel and run again.")
    return 1 if summary.get("Failed") else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except AXLError as e:
        print("AXL error:", e)
        sys.exit(2)
