#!/usr/bin/env python3
"""
compare_vsi.py - cross-check VSIs between the orchestrator, IBM Cloud and the IBM VNIs.

Inputs (defaults = these file names in the current folder):
  instances-orchestrator.csv   "name","subscription_id"
  instances-ibm.csv            IBM CLI listing of instances  (ID, Nom, Statut, IP réservée, ...)
  vni-ibm.csv                  IBM CLI listing of VNIs       (ID, Nom, Zone, VPC, IP réservée, ...)

Output: ONE csv, one row per VSI (or per VNI that has no VSI), with an `issue` column.
Columns: vsi_name, vni_name, subscription_id, orchestrator, ibm, vni, ip, issue
  - vni_name is always shown when a VNI exists (also for auto-named VNIs and VNIs of deleted VSIs)
  - vsi_name is "(unknown)" for a VNI whose VSI cannot be identified

Usage:
  python compare_vsi.py
  python compare_vsi.py --orchestrator a.csv --ibm b.csv --vni c.csv -o report.csv
  python compare_vsi.py --sep ";"        # if you open the report in a French Excel
"""
import argparse
import csv
import re
import sys
import unicodedata
from collections import defaultdict

IPV4 = re.compile(r"^\d{1,3}(\.\d{1,3}){3}$")
VNI_SUFFIX = "-vni"

# issue labels
NOT_IN_ORCH = "NOT IN ORCHESTRATOR"
NO_VNI = "NO VNI"
IP_MISMATCH = "IP MISMATCH"
NOT_ON_IBM = "NOT ON IBM"
DELETED_VNI_LEFT = "VSI DELETED - VNI STILL EXISTS"
STILL_IN_ORCH = "STILL IN ORCHESTRATOR"
VNI_NO_OWNER = "VNI WITHOUT VSI (OWNER UNKNOWN)"
OK = "OK"

UNKNOWN = "(unknown)"

FIELDS = ["vsi_name", "vni_name", "subscription_id", "orchestrator", "ibm", "vni",
          "ip", "issue"]


# ----------------------------------------------------------------- helpers
def norm(text):
    """lower-case, no accents, no surrounding spaces/quotes."""
    text = unicodedata.normalize("NFKD", str(text))
    text = "".join(c for c in text if not unicodedata.combining(c))
    return text.strip().strip('"').strip().lower()


def read_text(path):
    try:
        with open(path, encoding="utf-8-sig") as f:
            return f.read()
    except UnicodeDecodeError:
        with open(path, encoding="latin-1") as f:
            return f.read()
    except FileNotFoundError:
        sys.exit(f"File not found: {path}")


def detect_delim(line):
    """';' / tab / ',' if the line is a real delimited row, None if it is space-aligned."""
    for d in (";", "\t", ","):
        if line.count(d) >= 2:
            return d
    return None


def split_header(line, delim):
    if delim:
        return next(csv.reader([line], delimiter=delim))
    return re.split(r"\s{2,}", line.strip())      # "IP réservée" has a single space: kept whole


def split_row(line, delim):
    if delim:
        return next(csv.reader([line], delimiter=delim))
    return line.split()


# ----------------------------------------------------------------- readers
def read_orchestrator(path):
    text = read_text(path)
    lines = [l for l in text.splitlines() if l.strip()]
    if not lines:
        sys.exit(f"{path} is empty")
    delim = ";" if lines[0].count(";") > lines[0].count(",") else ","
    reader = csv.DictReader(lines, delimiter=delim)
    cols = {norm(h): h for h in reader.fieldnames or []}
    if "name" not in cols or "subscription_id" not in cols:
        sys.exit(f"{path}: expected columns 'name' and 'subscription_id', got {list(cols)}")
    out = {}
    for row in reader:
        name = row[cols["name"]].strip()
        if not name:
            continue
        key = norm(name)
        if key in out:
            print(f"warning: duplicate name in orchestrator: {name}", file=sys.stderr)
            continue
        out[key] = (name, row[cols["subscription_id"]].strip())
    return out


def read_ibm_table(path):
    """Return [(name, reserved_ip)] from an IBM CLI listing (aligned text or real csv).
    The title line above the header is skipped automatically."""
    lines = [l for l in read_text(path).splitlines() if l.strip()]
    header = None
    for i, line in enumerate(lines):
        delim = detect_delim(line)
        cols = split_header(line, delim)
        if any(norm(c) in ("nom", "name") for c in cols):
            header, header_i = [norm(c) for c in cols], i
            break
    if header is None:
        sys.exit(f"{path}: could not find the header line (a column named 'Nom' or 'Name')")

    name_idx = next(i for i, h in enumerate(header) if h in ("nom", "name"))
    ip_idx = next((i for i, h in enumerate(header)
                   if h.startswith("ip reserv") or h.startswith("reserved ip")), None)

    out = []
    for line in lines[header_i + 1:]:
        cells = [c.strip().strip('"') for c in split_row(line, delim)]
        if len(cells) < 3 or len(cells) <= name_idx:
            continue                                  # footer / junk line
        name = cells[name_idx]
        ip = cells[ip_idx] if ip_idx is not None and ip_idx < len(cells) else ""
        if not IPV4.match(ip):                        # fallback: first IPv4 found on the row
            ip = next((c for c in cells if IPV4.match(c)), "")
        if name:
            out.append((name, ip))
    return out


def read_ibm_instances(path):
    out = {}
    for name, ip in read_ibm_table(path):
        key = norm(name)
        if key in out:
            print(f"warning: duplicate instance on IBM: {name}", file=sys.stderr)
            continue
        out[key] = (name, ip)
    return out


# ----------------------------------------------------------------- main logic
def build_report(orch, ibm, vnis):
    ip_to_vsi = {ip: key for key, (_, ip) in ibm.items() if ip}

    vni_of = defaultdict(list)          # vsi key -> [(vni_name, ip)]  (VSI exists on IBM)
    deleted_vni = defaultdict(list)     # vsi key -> [(vni_name, ip)]  (<vsi>-vni, VSI gone)
    unknown_vni = []                    # (vni_name, ip)               (no VSI found at all)

    for vni_name, vni_ip in vnis:
        k = norm(vni_name)
        base = k[:-len(VNI_SUFFIX)] if k.endswith(VNI_SUFFIX) else None
        if base and base in ibm:                       # 1) name match: <vsi>-vni
            vni_of[base].append((vni_name, vni_ip))
        elif vni_ip and vni_ip in ip_to_vsi:           # 2) auto-named VNI: match on reserved IP
            vni_of[ip_to_vsi[vni_ip]].append((vni_name, vni_ip))
        elif base:                                     # 3) <vsi>-vni but VSI not on IBM
            deleted_vni[base].append((vni_name, vni_ip))
        else:                                          # 4) cannot tell who owns it
            unknown_vni.append((vni_name, vni_ip))

    rows = []
    for key in set(orch) | set(ibm) | set(deleted_vni):
        o, i = orch.get(key), ibm.get(key)
        in_orch, in_ibm = o is not None, i is not None
        vlist = vni_of.get(key) or deleted_vni.get(key) or []
        name = (i or o or (deleted_vni[key][0][0][:-len(VNI_SUFFIX)],))[0]

        issues = []
        if in_ibm:
            if not in_orch:
                issues.append(NOT_IN_ORCH)
            if not vlist:
                issues.append(NO_VNI)
            elif i[1] and i[1] not in {ip for _, ip in vlist}:
                issues.append(IP_MISMATCH)
        else:
            if vlist:
                issues.append(DELETED_VNI_LEFT)
                if in_orch:
                    issues.append(STILL_IN_ORCH)
            else:
                issues.append(NOT_ON_IBM)

        rows.append({
            "vsi_name": name,
            "subscription_id": o[1] if o else "",
            "orchestrator": "yes" if in_orch else "no",
            "ibm": "yes" if in_ibm else "no",
            "vni": "yes" if vlist else "no",
            "vni_name": " | ".join(n for n, _ in vlist),
            "ip": i[1] if in_ibm and i[1] else " | ".join(ip for _, ip in vlist),
            "_issues": issues or [OK],
        })

    for vni_name, vni_ip in unknown_vni:
        rows.append({
            "vsi_name": UNKNOWN, "subscription_id": "",
            "orchestrator": "no", "ibm": "no", "vni": "yes",
            "vni_name": vni_name, "ip": vni_ip,
            "_issues": [VNI_NO_OWNER],
        })

    for r in rows:
        r["issue"] = " + ".join(r["_issues"])
    # problems first (grouped by issue), OK rows last
    rows.sort(key=lambda r: (r["issue"] == OK, r["issue"],
                             (r["vni_name"] if r["vsi_name"] == UNKNOWN else r["vsi_name"]).lower()))
    return rows


def print_summary(orch, ibm, vnis, rows):
    def count(label):
        return sum(label in r["_issues"] for r in rows)

    print(f"Orchestrator VSIs : {len(orch)}")
    print(f"IBM instances     : {len(ibm)}")
    print(f"IBM VNIs          : {len(vnis)}")
    print()
    lines = [
        ("OK (orchestrator + IBM + VNI)", count(OK)),
        ("On IBM, not in orchestrator", count(NOT_IN_ORCH)),
        ("On IBM, no VNI", count(NO_VNI)),
        ("On IBM, VNI has a different IP", count(IP_MISMATCH)),
        ("In orchestrator, not on IBM, no VNI", count(NOT_ON_IBM)),
        ("VSI deleted, VNI still holds an IP", count(DELETED_VNI_LEFT)),
        ("VNI with unknown owner", count(VNI_NO_OWNER)),
    ]
    for label, n in lines:
        print(f"  {label:<40}{n:>4}")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--orchestrator", default="instances-orchestrator.csv")
    ap.add_argument("--ibm", default="instances-ibm.csv")
    ap.add_argument("--vni", default="vni-ibm.csv")
    ap.add_argument("-o", "--output", default="vsi-comparison.csv")
    ap.add_argument("--sep", default=",", help="output delimiter (default ',')")
    args = ap.parse_args()

    orch = read_orchestrator(args.orchestrator)
    ibm = read_ibm_instances(args.ibm)
    vnis = read_ibm_table(args.vni)

    rows = build_report(orch, ibm, vnis)

    with open(args.output, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS, delimiter=args.sep, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)

    print_summary(orch, ibm, vnis, rows)
    print(f"\nReport written to {args.output} ({len(rows)} rows)")


if __name__ == "__main__":
    main()
