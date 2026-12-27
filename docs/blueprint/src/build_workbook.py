#!/usr/bin/env python3
"""Generate ReVibe-Build-Backlog.xlsx from backlog_*.txt.

Re-running keeps the columns people edit (status, owner, notes) by matching IDs.
Usage: python3 docs/blueprint/src/build_workbook.py
"""
import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

SRC = Path(__file__).resolve().parent
ROOT = SRC.parents[2]
OUT = SRC.parent / "ReVibe-Build-Backlog.xlsx"

PREFIX = [("WC/", "apps/web/components/"), ("MB/", "apps/mobile/app/"), ("M/", "apps/api/src/modules/"),
          ("A/", "apps/api/src/"), ("W/", "apps/web/app/"), ("S/", "packages/shared/src/")]
PRIO = {"M": "Must", "S": "Should", "C": "Could"}
LAYER = {"d": "Data", "p": "API", "w": "Web", "m": "Mobile", "o": "DevOps"}
LAYER_DIR = {"Data": "apps/api/prisma/schema.prisma (+ migration)", "API": "apps/api/src/modules",
             "Web": "apps/web/app", "Mobile": "apps/mobile", "DevOps": "infra, .github",
             "Test": "apps/api/test, packages/shared/src"}
AC_TYPE = {"+": "Success", "-": "Failure / validation", "!": "Permission / security", "~": "Edge case"}
TASK_STATUS = ["To do", "In progress", "Code review", "Testing", "Blocked", "Done", "Deferred"]
TEST_STATUS = ["Not run", "Pass", "Fail", "Blocked"]
WAVES = {1: "1 Security and blockers", 2: "2 Hospital-collects money", 3: "3 R1 facilitator journey",
         4: "4 R1 remaining", 5: "5 R2", 6: "6 R3"}
# R1 features on the facilitator journey (built first within R1)
JOURNEY = {"assisted-patient", "consent-capture", "consent-scope", "invite", "agency-on-behalf-actions",
           "agency-workqueue", "lead-to-case", "claim-account", "doc-request", "wf-tasks",
           "hosp-confirm-booking", "quote-revisions", "quote-decline", "quote-expiry", "agency-kyb",
           "country-switch", "fx-rates", "quote-currency", "hosp-doctors", "provider-docs"}

# id, question, recommended default, needed for
DECISIONS = [
    ("DEC-001", "What is the baseline?", "Evolve ReVibe Care", "All", "Approved"),
    ("DEC-002", "Who collects treatment money?", "Hospital collects; platform invoices its fee", "027, 028", "Approved"),
    ("DEC-003", "Which destinations?", "IN, TH, SG, MY, TR, each with its own on/off switch", "045", "Approved"),
    ("DEC-004", "Lead customer?", "Facilitators", "007", "Approved"),
    ("DEC-005", "Platform fee model and rate?", "Percentage of final eligible bill, set per hospital agreement", "Fee invoices", "Open"),
    ("DEC-006", "How does a patient without an account consent, and who may act for them?", "OTP to the patient's phone; written proof for representatives (legal check)", "Assisted patient", "Open"),
    ("DEC-007", "Referral rules: who owns a patient, may doctors earn, keep multi-level?", "First valid lead; single level for treatment until counsel approves; doctor referral fees off", "Commission", "Open"),
    ("DEC-008", "Hosting location, retention periods and legal entity?", "Decide with counsel before production data", "Deployment, privacy", "Open"),
    ("DEC-009", "Second opinion price and turnaround?", "Specialist sets fee; 72 hours", "016", "Open"),
    ("DEC-010", "Video provider?", "LiveKit or a managed equivalent", "017", "Open"),
    ("DEC-011", "Who maintains visa rules?", "Operations, with source link and 90-day review", "021", "Open"),
    ("DEC-012", "Corporate sponsor model?", "Defer until after pilot", "024", "Open"),
    ("DEC-013", "Payment gateway for consultations and tests?", "SSLCommerz plus bKash", "027", "Open"),
    ("DEC-014", "Subscription plans and pricing?", "No subscriptions at launch", "029", "Open"),
    ("DEC-015", "SMS, email and WhatsApp providers?", "A local SMS aggregator, SMTP service, WhatsApp Business API", "030", "Open"),
    ("DEC-016", "Build partner CRM or use an existing one?", "Use an existing CRM", "031", "Open"),
    ("DEC-017", "May records be sent to an AI provider abroad?", "Simulated provider until counsel approves", "032", "Open"),
    ("DEC-018", "Dispute categories, deadlines and refund authority?", "Acknowledge in 1 day, resolve in 10", "038", "Open"),
    ("DEC-019", "Store accounts and app identifiers?", "Company-owned accounts", "041", "Open"),
    ("DEC-020", "SLA targets per stage?", "First quote 72 hours", "044", "Open"),
    ("DEC-021", "Launch languages?", "Bangla and English", "045", "Open"),
    ("DEC-022", "Who writes legal texts?", "Local counsel per market", "048", "Open"),
    ("DEC-023", "Loan disbursement route?", "Bank pays hospital directly", "050", "Open"),
    ("DEC-024", "Minimum verified hospitals before a country goes live?", "3", "045", "Open"),
    ("DEC-025", "Team size and target date?", "Needed before sprint planning", "Plan", "Open"),
]

NEW_ROLES = [
    ("travel_agency_owner / travel_agent", "R2", "Vendor requests of type travel; no medical data"),
    ("hotel_admin", "R2", "Own listings and accommodation requests; no medical data"),
    ("vendor", "R2", "Own service offers and bookings; no medical data"),
    ("corporate_admin", "R3", "Sponsored case stage and cost only"),
    ("family representative (not a global role)", "R1", "Scoped to one patient, set by consent"),
    ("hospital_finance", "R1", "Own hospital's final bills, invoices and receipts"),
    ("team_leader (agency)", "R2", "Own team's cases and leads"),
    ("auditor", "R2", "Read-only audit and access logs"),
]


def expand(paths):
    out = []
    for p in paths.split():
        for short, full in PREFIX:
            if p.startswith(short):
                p = full + p[len(short):]
                break
        out.append(p)
    return out


def parse():
    modules, features = [], []
    mod = feat = None
    for file in sorted(SRC.glob("backlog_*.txt")):
        for no, line in enumerate(file.read_text(encoding="utf-8").splitlines(), 1):
            if not line.strip():
                continue
            where = f"{file.name}:{no}"
            if line.startswith("## "):
                num, name, purpose, users, deps, release, owner = [x.strip() for x in line[3:].split("|")]
                mod = {"id": f"MOD-{num}", "num": num, "name": name, "purpose": purpose, "users": users,
                       "deps": ", ".join(f"MOD-{d.strip()}" for d in deps.split(",") if d.strip()),
                       "release": release, "owner": owner, "n": 0}
                modules.append(mod)
                continue
            if line[0] in "=+":
                parts = [x.strip() for x in line[1:].split("|")]
                mod["n"] += 1
                fid = f"FEAT-{mod['num']}-{mod['n']:03d}"
                if line[0] == "=":
                    name, code, note = parts
                    feat = {"id": fid, "mod": mod, "key": None, "name": name, "status": "Built",
                            "prio": "Must", "size": "", "deps": [], "dec": "", "tag": "",
                            "release": "Built", "rules": [note], "code": expand(code), "story": None,
                            "ac": [], "tasks": []}
                else:
                    parts += [""] * (9 - len(parts))
                    key, name, status, prio, size, deps, dec, tag, release = parts[:9]
                    feat = {"id": fid, "mod": mod, "key": key, "name": name, "status": status,
                            "prio": PRIO[prio], "size": size, "dec": dec, "tag": tag,
                            "deps": [d.strip() for d in deps.split(",") if d.strip()],
                            "release": release or mod["release"], "rules": [], "code": [],
                            "story": None, "ac": [], "tasks": []}
                features.append(feat)
                continue
            m = re.match(r"^(c|s|r|d|p|w|m|o|a[+\-!~]):\s*(.+)$", line)
            if not m:
                sys.exit(f"{where}: cannot parse: {line}")
            tag, body = m.groups()
            if tag == "c":
                feat["code"] = expand(body)
            elif tag == "s":
                feat["story"] = [x.strip() for x in body.split("|")]
            elif tag == "r":
                feat["rules"].append(body)
            elif tag.startswith("a"):
                gwt = [x.strip() for x in body.split(" ; ")]
                if len(gwt) != 3:
                    sys.exit(f"{where}: acceptance criterion needs 'given ; when ; then'")
                feat["ac"].append((AC_TYPE[tag[1]], *gwt))
            else:
                feat["tasks"].append((LAYER[tag], body))
    return modules, features


def wave(f):
    if f["tag"] == "security":
        return 1
    if f["tag"] == "money":
        return 2
    if f["release"] == "R1":
        return 3 if f["key"] in JOURNEY else 4
    return {"R2": 5, "R3": 6}[f["release"]]


def order(features):
    """Topological order; a dependency is pulled into the earliest wave that needs it."""
    gaps = {f["key"]: f for f in features if f["key"]}
    errors = []
    for f in gaps.values():
        for d in f["deps"]:
            if d not in gaps:
                errors.append(f"{f['key']}: unknown dependency {d}")
    if errors:
        sys.exit("\n".join(errors))
    for f in gaps.values():
        f["wave"] = wave(f)
    changed = True
    rounds = 0
    while changed:
        changed, rounds = False, rounds + 1
        if rounds > 50:
            sys.exit("dependency cycle")
        for f in gaps.values():
            for d in f["deps"]:
                if gaps[d]["wave"] > f["wave"]:
                    gaps[d]["wave"] = f["wave"]
                    changed = True
    for f in gaps.values():
        if f["wave"] <= 4 and f["release"] != "R1":
            print(f"note: {f['key']} moved {f['release']} -> R1 because an R1 feature needs it")
            f["release"] = "R1"
    done, seq = set(), []

    def visit(k, stack):
        if k in done:
            return
        if k in stack:
            sys.exit(f"dependency cycle at {k}")
        for d in gaps[k]["deps"]:
            visit(d, stack | {k})
        done.add(k)
        seq.append(gaps[k])

    rank = {"Must": 0, "Should": 1, "Could": 2}
    for f in sorted(gaps.values(), key=lambda x: (x["wave"], rank[x["prio"]], x["id"])):
        visit(f["key"], set())
    return seq, gaps


def validate(modules, features):
    errors = []
    if [m["num"] for m in modules] != [f"{i:03d}" for i in range(1, 51)]:
        errors.append("modules must be 001..050 in order")
    for m in modules:
        if not m["n"]:
            errors.append(f"{m['id']}: no features")
    keys = [f["key"] for f in features if f["key"]]
    errors += [f"duplicate key {k}" for k in {k for k in keys if keys.count(k) > 1}]
    dec_ids = {d[0] for d in DECISIONS}
    for f in features:
        for p in f["code"]:
            if not (ROOT / p).exists():
                errors.append(f"{f['id']}: missing code path {p}")
        if f["status"] == "Built":
            continue
        if f["status"] not in ("Partial", "Missing"):
            errors.append(f"{f['id']}: bad status {f['status']}")
        if f["status"] == "Partial" and not f["code"]:
            errors.append(f"{f['id']}: Partial needs a code path")
        if not f["story"] or len(f["story"]) != 3:
            errors.append(f"{f['id']}: needs a 'role | want | so that' story")
        if len(f["ac"]) < 2 and not f["id"].startswith("FEAT-013"):
            errors.append(f"{f['id']}: needs at least 2 acceptance criteria")
        if not f["tasks"]:
            errors.append(f"{f['id']}: needs a task")
        if f["size"] not in ("S", "M", "L"):
            errors.append(f"{f['id']}: bad size")
        if f["dec"] and f["dec"] not in dec_ids:
            errors.append(f"{f['id']}: unknown decision {f['dec']}")
    if errors:
        sys.exit("\n".join(errors))


def build_rows(features, seq, gaps):
    open_dec = {d[0] for d in DECISIONS if d[4] == "Open"}
    stories, acs, tasks, tests = [], [], [], []
    last_task = {}
    n = 0
    for f in seq:
        num = f["id"][5:]
        sid = f"US-{num}-001"
        f["sid"] = sid
        role, want, value = f["story"]
        article = "an" if role[0] in "aeio" else "a"
        stories.append([sid, f"EPIC-{f['mod']['num']}", f["mod"]["id"], f["id"],
                        f"As {article} {role}, I want to {want}, so that {value}.", role, value, f["prio"],
                        f["size"], f["release"], WAVES[f["wave"]],
                        ", ".join(gaps[d]["sid"] for d in f["deps"]), f["dec"], "To do", "", ""])
        ac_ids, tc_ids = [], []
        for i, (kind, given, when, then) in enumerate(f["ac"], 1):
            aid, tid = f"AC-{num}-{i:02d}", f"TC-{num}-{i:02d}"
            ac_ids.append(aid)
            tc_ids.append(tid)
            acs.append([aid, sid, f["id"], kind, given, when, then])
            tests.append([tid, aid, sid, f["id"], kind, f"Given {given}", f"When {when}", f"Then {then}",
                          "High" if kind == "Permission / security" else "Medium", "Not run", "", ""])
        layers = f["tasks"] + [("Test", f"Automate {tc_ids[0]}..{tc_ids[-1]} and run the full suite")]
        prev = [last_task[d] for d in f["deps"]]
        blocked = f"Confirm {f['dec']} (recommended default in Decisions)" if f["dec"] in open_dec else ""
        for i, (layer, text) in enumerate(layers, 1):
            n += 1
            task_id = f"TASK-{num}-{i:02d}"
            where = ", ".join(f["code"]) if f["code"] and layer in ("API", "Data") else LAYER_DIR[layer]
            tasks.append([n, task_id, sid, f["id"], f["mod"]["id"], layer, text, where, ", ".join(prev),
                          WAVES[f["wave"]], f["release"], f["prio"], blocked, "To do", "", "", ""])
            prev = [task_id]
        last_task[f["key"]] = prev[0]
    # built features: one reference story, no tasks
    for f in features:
        if f["status"] != "Built":
            continue
        sid = f"US-{f['id'][5:]}-001"
        f["sid"] = sid
        stories.append([sid, f"EPIC-{f['mod']['num']}", f["mod"]["id"], f["id"],
                        f"Already built: {f['name']}. Do not rebuild; keep its tests passing.", "", f["rules"][0],
                        f["prio"], "", "Built", "0 Built", "", "", "Done", "", ""])
    return stories, acs, tasks, tests


README = [
    ("What this is", "The build backlog for ReVibe Care, a medical-tourism platform (Bangladesh patients to India, Thailand, Singapore, Malaysia, Turkey). A working proof of concept already exists in this repository. Build only what is marked Partial or Missing."),
    ("How to work", "1. Open Tasks and take the lowest Order whose Depends On tasks are all Done.\n2. Read its Feature (rules, code paths), Story and Acceptance Criteria.\n3. Check the code first: if the behaviour already exists, note it and mark Done.\n4. If Needs Decision is filled, ask the product owner or use the recommended default and record that you did.\n5. Implement, write the tests, run the checks, then set Status and Evidence (commit or test name)."),
    ("Statuses", "Task: " + ", ".join(TASK_STATUS) + ". Test: " + ", ".join(TEST_STATUS) + "."),
    ("Stack", "pnpm + Turbo monorepo. apps/api NestJS 11 + Prisma 6 (PostgreSQL), REST under /v1. apps/web Next.js 15. apps/mobile Expo. packages/shared (roles, permissions, state machines, money rules), packages/api-client, packages/ui-tokens. Keep the modular monolith."),
    ("Run", "pnpm install\ndocker compose -f infra/docker-compose.yml up -d\ncp apps/api/.env.example apps/api/.env  (set real JWT secrets and PHI_ENCRYPTION_KEY)\npnpm db:migrate && pnpm db:seed\npnpm --filter \"./packages/*\" build\npnpm --filter @medtour/api dev    # :4000/v1\npnpm --filter @medtour/web dev    # :3000"),
    ("Checks", "pnpm typecheck\npnpm --filter @medtour/shared test\npnpm --filter @medtour/api test   (needs the database)"),
    ("Code conventions", "Money is integer minor units. Status changes go through state machines in packages/shared. Permissions are declared in packages/shared/src/permissions.ts and enforced with @RequirePerms. Validate input with zod (ZodPipe). Emit domain events through the outbox inside the same transaction. Every patient-data read goes through PolicyService. Audit sensitive writes. External systems sit behind IntegrationHub adapters; simulated ones stay labelled. Schema changes need a Prisma migration."),
    ("Safety rules", "Never give affiliates or vendors medical data. Never store card data. No AI agent diagnoses, signs, pays, approves a loan or decides travel. Commission only from paid services, never recruitment. Never disable a test or a permission check to pass. Legal points marked 'Regulatory validation required' need local counsel."),
    ("Definition of Done", "Acceptance criteria met; tests for them pass; typecheck passes; permission and tenant checks covered; migration included; web and mobile states (loading, empty, error) handled; docs updated; Evidence filled."),
    ("Build order", "Waves: " + "; ".join(WAVES.values()) + ". Tasks are already sorted and depend only on earlier tasks."),
    ("Limits of this backlog", "Built / Partial / Missing came from reading the code, not from running every screen. Sizes S/M/L are estimates, not commitments. No dates or velocity: they need your team. Wireframes and high-fidelity designs are not included."),
]


def sheet(wb, title, headers, rows, widths, keep=(), old=None, lists=None):
    ws = wb.create_sheet(title)
    ws.append(headers)
    idcol = 1 if headers[0] == "Order" else 0
    prior = {}
    if old is not None and title in old.sheetnames:
        o = old[title]
        h = [c.value for c in o[1]]
        if headers[idcol] in h:
            for r in o.iter_rows(min_row=2, values_only=True):
                prior[r[h.index(headers[idcol])]] = {k: r[h.index(k)] for k in keep if k in h}
    for row in rows:
        for k, v in prior.get(row[idcol], {}).items():
            if v not in (None, ""):
                row[headers.index(k)] = v
        ws.append(row)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for r in ws.iter_rows():
        for c in r:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if isinstance(c.value, str) and c.value.startswith("="):
                c.data_type = "s"
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="0A2342")
    ws.freeze_panes = "C2" if len(headers) > 3 else "A2"
    ws.auto_filter.ref = ws.dimensions
    for col, values in (lists or {}).items():
        letter = get_column_letter(headers.index(col) + 1)
        dv = DataValidation(type="list", formula1='"' + ",".join(values) + '"', allow_blank=True)
        dv.showErrorMessage = True
        ws.add_data_validation(dv)
        rng = f"{letter}2:{letter}{max(2, ws.max_row)}"
        dv.add(rng)
        for word, color in (("Done", "D1FAE5"), ("Pass", "D1FAE5"), ("Blocked", "FEE2E2"), ("Fail", "FEE2E2"), ("In progress", "FEF3C7")):
            if word in values:
                ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{letter}2="{word}"'], fill=PatternFill("solid", bgColor=color)))
    return ws


def roles_rows():
    text = (ROOT / "packages/shared/src/permissions.ts").read_text()
    roles = re.findall(r"'([a-z_]+)'", (ROOT / "packages/shared/src/roles.ts").read_text().split("] as const")[0])
    groups = {n: re.findall(r"'([a-z_.]+)'", body) for n, body in re.findall(r"const (\w+): Permission\[\] = \[(.*?)\];", text, re.S)}
    block = text.split("ROLE_PERMISSIONS: Record<Role, Permission[]> = {", 1)[1].split("\n};", 1)[0]
    rows = []
    for role in roles:
        m = re.search(rf"^  {role}: (.*?)(?=^  [a-z_]+:|\Z)", block, re.S | re.M)
        expr = m.group(1).strip().rstrip(",") if m else ""
        perms = []
        if role == "super_admin":
            perms = ["all permissions"]
        else:
            g = re.match(r"(?:\[\.\.\.)?([A-Z]+)", expr)
            if g:
                perms = list(groups.get(g.group(1), []))
                removed = re.findall(r"p !== '([a-z_.]+)'", expr)
                perms = [p for p in perms if p not in removed]
                perms += re.findall(r"'([a-z_.]+)'", re.sub(r"\.filter\(.*", "", expr))
            else:
                perms = re.findall(r"'([a-z_.]+)'", expr)
        rows.append([role, "Existing", "Built", ", ".join(perms)])
    for role, rel, scope in NEW_ROLES:
        rows.append([role, "New", rel, scope])
    return rows


def main():
    modules, features = parse()
    validate(modules, features)
    seq, gaps = order(features)
    stories, acs, tasks, tests = build_rows(features, seq, gaps)
    old = load_workbook(OUT) if OUT.exists() else None
    wb = Workbook()
    wb.remove(wb.active)

    sheet(wb, "Read Me", ["Topic", "Detail"], [list(x) for x in README], [24, 120])

    dash = wb.create_sheet("Dashboard")

    mrows = []
    for i, m in enumerate(modules, 2):
        mrows.append([m["id"], m["name"], m["purpose"], m["users"], m["deps"], m["release"], m["owner"],
                      f'=COUNTIF(Features!$B:$B,A{i})', f'=COUNTIF(Tasks!$E:$E,A{i})',
                      f'=COUNTIFS(Tasks!$E:$E,A{i},Tasks!$N:$N,"Done")', f'=IF(I{i}=0,"No open work",J{i}/I{i})'])
    ws = sheet(wb, "Modules", ["Module ID", "Module", "Purpose", "Primary users", "Depends on", "Release", "Accountable role",
                               "Features", "Tasks", "Tasks done", "Progress"], mrows, [11, 38, 48, 30, 22, 9, 22, 10, 8, 11, 14])
    for i, m in enumerate(modules, 2):  # formulas are stripped to text by sheet(); restore
        for col in "HIJK":
            ws[f"{col}{i}"].data_type = "f"
        ws[f"K{i}"].number_format = "0%"

    frows = [[f["id"], f["mod"]["id"], f["name"], f["status"], f["release"], f["prio"], f["size"],
              "\n".join(f["rules"]), "\n".join(f["code"]), f["sid"],
              ", ".join(gaps[d]["id"] for d in f["deps"]), f["dec"]] for f in features]
    sheet(wb, "Features", ["Feature ID", "Module ID", "Feature", "Code status", "Release", "Priority", "Size",
                           "Business rules and findings", "Existing code", "Story ID", "Depends on", "Decision"],
          frows, [15, 11, 46, 12, 9, 9, 6, 70, 52, 15, 30, 10])

    stories.sort(key=lambda r: r[0])
    sheet(wb, "User Stories", ["Story ID", "Epic ID", "Module ID", "Feature ID", "Story", "Role", "Business value", "Priority",
                               "Size", "Release", "Wave", "Depends on", "Decision", "Status", "Owner", "Notes"],
          stories, [14, 10, 11, 15, 70, 20, 36, 9, 6, 9, 24, 28, 10, 12, 14, 24],
          keep=("Status", "Owner", "Notes"), old=old, lists={"Status": TASK_STATUS})
    sheet(wb, "Acceptance Criteria", ["AC ID", "Story ID", "Feature ID", "Type", "Given", "When", "Then"],
          acs, [14, 14, 15, 22, 45, 40, 60])
    sheet(wb, "Tasks", ["Order", "Task ID", "Story ID", "Feature ID", "Module ID", "Layer", "Task", "Where", "Depends on",
                        "Wave", "Release", "Priority", "Needs decision", "Status", "Owner", "Evidence", "Notes"],
          tasks, [7, 16, 14, 15, 11, 8, 70, 44, 30, 24, 8, 9, 30, 12, 14, 28, 24],
          keep=("Status", "Owner", "Evidence", "Notes"), old=old, lists={"Status": TASK_STATUS})
    tests.sort(key=lambda r: r[0])
    sheet(wb, "Test Cases", ["Test ID", "AC ID", "Story ID", "Feature ID", "Type", "Preconditions", "Action", "Expected result",
                             "Severity", "Status", "Tester", "Evidence"],
          tests, [14, 14, 14, 15, 20, 45, 40, 60, 9, 10, 12, 28],
          keep=("Status", "Tester", "Evidence"), old=old, lists={"Status": TEST_STATUS})
    sheet(wb, "Roles", ["Role", "Kind", "Release", "Permissions / scope"], roles_rows(), [40, 10, 9, 130])
    data = [[r[1], r[3], r[5], r[6], r[10]] for r in tasks if r[5] in ("Data", "API")]
    sheet(wb, "Data & API", ["Task ID", "Feature ID", "Kind", "New or changed model / endpoint", "Release"], data, [16, 15, 8, 110, 9])
    sheet(wb, "Decisions", ["Decision ID", "Question", "Recommended default", "Affects", "Status", "Your answer"],
          [[*d, ""] for d in DECISIONS], [12, 70, 70, 24, 10, 36],
          keep=("Status", "Your answer"), old=old, lists={"Status": ["Open", "Approved", "Rejected"]})

    rows = [["Measure", "Value"],
            ["Modules", '=COUNTA(Modules!A:A)-1'],
            ["Features", '=COUNTA(Features!A:A)-1'],
            ["  Built", '=COUNTIF(Features!D:D,"Built")'],
            ["  Partial", '=COUNTIF(Features!D:D,"Partial")'],
            ["  Missing", '=COUNTIF(Features!D:D,"Missing")'],
            ["User stories to build", '=COUNTA(\'User Stories\'!A:A)-1-COUNTIF(\'User Stories\'!J:J,"Built")'],
            ["Acceptance criteria", "=COUNTA('Acceptance Criteria'!A:A)-1"],
            ["Tasks", '=COUNTA(Tasks!B:B)-1'],
            ["Tasks done", '=COUNTIF(Tasks!N:N,"Done")'],
            ["Tasks blocked", '=COUNTIF(Tasks!N:N,"Blocked")'],
            ["Task progress", '=IF(B9=0,0,B10/B9)'],
            ["Tests passed", "=COUNTIF('Test Cases'!J:J,\"Pass\")"],
            ["Tests failed", "=COUNTIF('Test Cases'!J:J,\"Fail\")"],
            ["Open decisions", '=COUNTIF(Decisions!E:E,"Open")'],
            [],
            ["Wave", "Tasks", "Done", "Remaining"]]
    for w in WAVES.values():
        r = len(rows) + 1
        rows.append([w, f'=COUNTIF(Tasks!J:J,A{r})', f'=COUNTIFS(Tasks!J:J,A{r},Tasks!N:N,"Done")', f'=B{r}-C{r}'])
    for row in rows:
        dash.append(row)
    dash["B12"].number_format = "0%"
    for col, w in zip("ABCD", (34, 12, 10, 12)):
        dash.column_dimensions[col].width = w
    for r in (1, 17):
        for c in dash[r]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="0A2342")

    wb.save(OUT)
    built = sum(f["status"] == "Built" for f in features)
    print(f"{OUT.name}: modules {len(modules)}, features {len(features)} (built {built}, gaps {len(seq)}), "
          f"stories {len(stories)}, criteria {len(acs)}, tasks {len(tasks)}, tests {len(tests)}")


if __name__ == "__main__":
    main()
