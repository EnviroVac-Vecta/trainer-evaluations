"""Build the trainer evaluations site.

Writes site/ with:
  index.html, forms.json, vendor/      (copied as-is)
  config.json   trainer list (trainers.txt) + where Save & Send goes (EVAL_SUBMIT_URL secret)
  data.json     employee list for the picker + cohort history (history.json, imported once
                from the Trainer Tracker). The employee list comes from the flow in the
                EVAL_DATA_URL secret when set, otherwise from the imported roster.

Local test with a file instead of the flow:
    python build.py "Employee file.xlsx"
"""
import io
import os
import datetime as dt
import re
import sys
import json
import shutil

import requests
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "site")
SECRETS = json.loads(os.environ.get("ALL_SECRETS") or "{}")


def secret(name):
    return SECRETS.get(name) or os.environ.get(name) or ""


def norm(text):
    return "".join(ch for ch in str(text or "").lower() if ch.isalnum())


# HSI system/test logins that aren't real employees.
SYSTEM_ACCOUNT = re.compile(r"donesafe|^test\b|\btest student\b|limited access", re.I)

ROSTER_COLUMNS = {
    "name": ["name", "employeename", "employee", "fullname", "trainee", "membername"],
    "first": ["firstname", "first"],
    "last": ["lastname", "last"],
    "id": ["employeeid", "empid", "id", "loginid", "eeid"],
    "office": ["office", "homeoffice", "location", "team", "teams", "branch"],
    "status": ["status", "employeestatus"],
}


def get_data_file():
    if len(sys.argv) > 1:
        with open(sys.argv[1], "rb") as f:
            return f.read()
    url = secret("EVAL_DATA_URL")
    if not url:
        print("No EVAL_DATA_URL secret yet: employee names will be typed in.")
        return None
    res = requests.post(url, json={}, timeout=180)
    if res.status_code != 200 or not res.content.startswith(b"PK"):
        raise SystemExit(f"The employee-file flow didn't send back an Excel file (status {res.status_code}).")
    return res.content


def read_roster(xlsx_bytes):
    wb = load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        for h, row in enumerate(rows[:15]):
            headers = [norm(c) for c in row]
            found = {}
            for key, names in ROSTER_COLUMNS.items():
                for want in names:
                    if want in headers:
                        found[key] = headers.index(want)
                        break
            if "name" in found or ("first" in found and "last" in found):
                people = {}
                for r in rows[h + 1:]:
                    get = lambda k: (str(r[found[k]]).strip() if k in found and found[k] < len(r) and r[found[k]] is not None else "")
                    if "status" in found and get("status").lower() not in ("active", ""):
                        continue  # HSI member list: only Active people
                    last, emp_id = get("last"), get("id")
                    if "," in last:  # HSI puts the employee ID after the last name: "Chase,F3IH3KEL"
                        last, tail = [x.strip() for x in last.split(",", 1)]
                        if re.fullmatch(r"[A-Z0-9]{6,12}", tail):
                            emp_id = emp_id if emp_id and "@" not in emp_id else tail
                    if "@" in emp_id:
                        emp_id = ""
                    name = get("name") or (get("first") + " " + last).strip()
                    if not name or SYSTEM_ACCOUNT.search(name):
                        continue
                    key = emp_id or name.lower()
                    people.setdefault(key, {"name": name, "id": emp_id, "office": get("office")})
                roster = sorted(people.values(), key=lambda p: p["name"].lower())
                print(f"Employee list: {len(roster)} people from sheet '{ws.title}'.")
                return roster
    raise SystemExit("Couldn't find a Name column (or First/Last Name) in the employee file.")


# ---------------- Cohort Daily Report (HSI Envirovac Cohort Status Report) ----------------
REQ_SUFFIX = re.compile(r"\s*\(\s*\d+\s*(m|mo|yr|y)\s*\)\s*$", re.I)
# When HSI lists the same training twice (someone in two cohort groups), the best status wins:
# a completion date, then still in its training window, then delinquent.
STATUS_RANK = {"complete": 3, "Incomplete": 2, "Delinquent": 1}
COHORT_ORDER = ["Tech I to Tech II", "Tech II to Tech III", "Tech III to Jr. Operator", "Jr. Operator to Sr. Operator",
                "Sr. Operator to Crew Leader", "Crew Leader to Supervisor"]


def get_cohort_file():
    path = os.environ.get("COHORT_FILE")
    if path:
        with open(path, "rb") as f:
            return f.read()
    url = secret("EVAL_COHORT_URL")
    if not url:
        print("No EVAL_COHORT_URL secret yet: cohort tabs use the imported history only.")
        return None
    res = requests.post(url, json={}, timeout=180)
    if res.status_code != 200 or not res.content.startswith(b"PK"):
        raise SystemExit(f"The cohort-report flow didn't send back an Excel file (status {res.status_code}).")
    return res.content


def name_key(n):
    n = str(n or "")
    if "," in n:
        last, first = n.split(",", 1)
        n = first + " " + last
    t = [x for x in re.sub(r"[^a-z ]", " ", n.lower()).split() if len(x) > 1]
    return f"{t[0]} {t[-1]}" if t else ""


def read_cohort_report(xlsx_bytes):
    """-> {key: {name, id, office, cohort, trainings{col: date|Incomplete|Delinquent}}}"""
    wb = load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    hi = next((i for i, r in enumerate(rows[:15]) if r and "First Name" in [str(v).strip() for v in r if v]), None)
    if hi is None:
        raise SystemExit("Cohort report: couldn't find the header row (First Name, Last Name, ...).")
    h = [str(v).strip() if v else "" for v in rows[hi]]
    # HSI has renamed some columns over time ("Groups" became "Assigning Group"), so accept either name.
    aliases = {"Groups": ("Groups", "Assigning Group", "Assigning Groups", "Group")}
    def find(c):
        for name in aliases.get(c, (c,)):
            if name in h:
                return h.index(name)
        raise ValueError(f"The Cohort report has no '{c}' column (columns: {', '.join(str(x) for x in h if x)})")
    col = {c: find(c) for c in ("First Name", "Last Name", "Teams", "Groups", "Requirement", "Compliance Status", "Last Completion Date")}
    # Optional: HSI member status (Active / Inactive), once the column is added to the saved report.
    sc = next((i for i, c in enumerate(h) if re.fullmatch(r"(member\s*)?(status|active\s*/\s*inactive)", c, re.I)), None)
    people = {}
    for r in rows[hi + 1:]:
        if not r or not r[col["First Name"]]:
            continue
        g = lambda c: r[col[c]] if col[c] < len(r) else None
        last, emp_id = str(g("Last Name") or ""), ""
        if "," in last:
            last, emp_id = [x.strip() for x in last.split(",", 1)]
        name = f"{str(g('First Name')).strip()} {last}".strip()
        key = emp_id or name_key(name)
        groups = [re.sub(r"^Envirovac Cohort\s*", "", x.strip()) for x in str(g("Groups") or "").split(",") if x.strip()]
        p = people.setdefault(key, {"name": name, "id": emp_id, "office": str(g("Teams") or ""), "groups": set(), "trainings": {}})
        p["groups"].update(groups)
        if sc is not None and sc < len(r) and r[sc]:
            p["memberStatus"] = "Inactive" if re.match(r"\s*in", str(r[sc]), re.I) else "Active"
        req = REQ_SUFFIX.sub("", str(g("Requirement") or "")).strip()
        status = str(g("Compliance Status") or "").strip().lower()
        done = g("Last Completion Date")
        if status == "current" and done:
            d = done if isinstance(done, (dt.date, dt.datetime)) else None
            val, rank = (d.strftime("%m/%d/%y") if d else str(done)[:10]), STATUS_RANK["complete"]
        elif status == "delinquent":
            val, rank = "Delinquent", STATUS_RANK["Delinquent"]
        else:
            val, rank = "Incomplete", STATUS_RANK["Incomplete"]
        old = p["trainings"].get(req)
        if old is None or rank > STATUS_RANK.get("complete" if re.match(r"\d", old) else old, 0):
            p["trainings"][req] = val
    for p in people.values():
        gs = sorted(p.pop("groups"), key=lambda c: COHORT_ORDER.index(c) if c in COHORT_ORDER else -1)
        p["cohorts"] = gs
        p["cohort"] = gs[-1] if gs else ""   # highest level, unless the history already knows which one
    print(f"Cohort report: {len(people)} people, {sum(len(p['trainings']) for p in people.values())} requirements.")
    return people


def merge_cohort_report(history, report):
    """Update the cohort history with today's HSI report. People stay in the history after they
    drop off the report, so past cohorts are kept."""
    by_id = {p["id"]: p for p in history["people"] if p.get("id")}
    by_name = {name_key(p["name"]): p for p in history["people"]}
    cols = history["trainings"]
    added, updated = [], 0
    for key, r in report.items():
        p = by_id.get(r["id"]) if r["id"] else None
        p = p or by_name.get(name_key(r["name"]))
        if p is None:
            p = {"name": r["name"], "id": r["id"], "office": r["office"], "jobTitle": "", "target": "",
                 "cohortDates": "", "start": None, "end": None, "period": "", "employed": True,
                 "notRecommended": False, "cohort": r["cohort"], "trainings": {}, "inHSIReport": True}
            history["people"].append(p)
            added.append(r["name"])
        for t in r["trainings"]:
            if t not in cols:
                cols.append(t)
        p["trainings"] = {t: r["trainings"].get(t, "N/A") for t in cols}
        p["inHSIReport"] = True
        p["employed"] = True
        if r.get("memberStatus"):
            p["memberStatus"] = r["memberStatus"]
            if r["memberStatus"] == "Inactive":
                p["employed"] = False
        else:
            p.pop("memberStatus", None)
        p["lastSeen"] = dt.date.today().isoformat()
        if r["cohort"] and p.get("cohort") not in r["cohorts"]:
            p["cohort"] = r["cohort"]
        if r["office"]:
            p["office"] = r["office"]
        if not p.get("id"):
            p["id"] = r["id"]
        updated += 1
    # Rebuild "which trainings each cohort requires" from the people HSI currently reports.
    req = {}
    for p in history["people"]:
        if p.get("inHSIReport") and p.get("cohort"):
            req.setdefault(p["cohort"], set()).update(t for t, v in p["trainings"].items() if v and v.upper() != "N/A")
    history["requiredByCohort"] = {c: [t for t in cols if t in v] for c, v in req.items()}
    history["cohortReportDate"] = dt.date.today().isoformat()
    print(f"Merged cohort report: {updated} people updated, {len(added)} new: {added[:10]}")
    print(f"::notice title=Cohort report::{updated} people updated from HSI, {len(added)} new to a cohort"
          + (f": {', '.join(added[:15])}" if added else ""))
    return history


def apply_member_status(history, xlsx_bytes):
    """Active / Inactive from the HSI member list (HSI Data.xlsx). Inactive = no longer employed: the site
    shows them only on the Terminated tab. Someone who goes back to Active returns to the cycle tabs."""
    ws = load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    hi = next((i for i, r in enumerate(rows[:15]) if {"firstname", "lastname", "status"} <= {norm(c) for c in r}), None)
    if hi is None:
        print("::warning title=Terminated tab not updated::The HSI member list has no First Name / Last Name / Status columns.")
        return
    h = [norm(c) for c in rows[hi]]
    fi, la, st = h.index("firstname"), h.index("lastname"), h.index("status")
    by_id, by_name, active = {}, {}, 0
    for r in rows[hi + 1:]:
        status = str(r[st] or "").strip().lower()
        if not r[fi] or status not in ("active", "inactive"):
            continue
        last, _, emp_id = [x.strip() for x in str(r[la] or "").partition(",")]
        is_active = status == "active"
        active += is_active
        # Listed twice (an old account and a rehire): any Active one counts as employed.
        if emp_id:
            by_id[emp_id] = by_id.get(emp_id, False) or is_active
        by_name.setdefault(name_key(f"{r[fi]} {last}"), []).append(is_active)
    if active < 50:   # a partial or broken export must not move everyone to Terminated
        print(f"::warning title=Terminated tab not updated::The HSI member list only has {active} Active people.")
        return
    gone, back = [], []
    for p in history["people"]:
        if p.get("id"):
            now = by_id.get(p["id"])
        else:   # no employee ID: use the name only when a single person has it
            same = by_name.get(name_key(p["name"]), [])
            now = same[0] if len(same) == 1 else None
        if now is None:
            continue
        was = p.get("employed", True)
        p["employed"], p["memberStatus"] = now, "Active" if now else "Inactive"
        if was and not now:
            gone.append(p["name"])
        elif now and not was:
            back.append(p["name"])
    total = sum(1 for p in history["people"] if not p.get("employed", True))
    print(f"::notice title=Terminated::{total} on the Terminated tab. Newly moved: {', '.join(gone) or 'none'}. Back to Active: {', '.join(back) or 'none'}.")


def send_trainer_report(history):
    """Trainer copy (colored Excel) to the "Trainer Report - Save file" flow -> Project Polarity, same name every day.
    Never published on the public site."""
    url = secret("TRAINER_REPORT_URL")
    if not url:
        print("No TRAINER_REPORT_URL secret yet: trainer copy of the Training Cycle report not sent.")
        return
    import base64
    from tools.trainer_report import build
    name = "Training Cycle Report.xlsx"
    body = {"fileName": name, "fileContent": base64.b64encode(build(history)).decode("ascii")}
    # The save fails while someone has the file open in Excel, so try a few times, 2 minutes apart.
    import time
    last = ""
    for attempt in range(1, 4):
        try:
            r = requests.post(url, json=body, timeout=120)
            if r.status_code in (200, 202):
                print(f"::notice title=Trainer report::Sent '{name}' to Project Polarity" + (f" (try {attempt})." if attempt > 1 else "."))
                return
            last = f"the flow answered {r.status_code}: {r.text[:200]}"
        except Exception as e:
            last = str(e)
        if attempt < 3:
            time.sleep(120)
    print(f"::warning title=Trainer report::Not saved after 3 tries ({last}). Usually the file is open in Excel; it updates on the next run.")


def check_read_flows():
    """Call the read flows the site uses and say on the run summary whether they answered."""
    import urllib.request
    for name, key in (("Evaluations - Read log", "EVAL_LOG_URL"), ("Comments - Read", "COMMENT_READ_URL")):
        url = secret(key)
        if not url:
            continue
        try:
            req = urllib.request.Request(url, data=b"{}", headers={"Content-Type": "application/json"}, method="POST")
            with urllib.request.urlopen(req, timeout=120) as r:
                body = r.read()
                try:
                    data = json.loads(body)
                    rows = data.get("value", data) if isinstance(data, dict) else data
                    n = len(rows)
                    if rows and isinstance(rows[0], dict):   # column names only, to check what the site reads
                        print(f"::notice title={name} columns::{', '.join(k for k in rows[0] if not k.startswith('@'))}")
                except Exception:
                    n = "?"
                print(f"::notice title={name} flow::OK (HTTP {r.status}, {n} rows)")
        except Exception as e:
            detail = ""
            if hasattr(e, "read"):
                try:
                    detail = e.read().decode("utf-8", "replace")[:600]
                except Exception:
                    pass
            detail = detail.replace(url, "[flow url]").replace("\n", " ")
            print(f"::warning title={name} flow failed::{e} {detail}")


def main():
    shutil.rmtree(OUT, ignore_errors=True)
    os.makedirs(OUT)
    for name in ("index.html", "forms.json"):
        shutil.copy(os.path.join(HERE, name), OUT)
    shutil.copytree(os.path.join(HERE, "vendor"), os.path.join(OUT, "vendor"))

    trainers = []
    path = os.path.join(HERE, "trainers.txt")
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            trainers = [l.strip() for l in f if l.strip() and not l.lstrip().startswith("#")]
    submit = secret("EVAL_SUBMIT_URL")
    if not submit:
        print("::warning title=Save & Send not connected::Add the EVAL_SUBMIT_URL secret; until then trainers can only download the PDF.")
    with open(os.path.join(OUT, "config.json"), "w") as f:
        json.dump({"trainers": trainers, "submitUrl": submit, "logUrl": secret("EVAL_LOG_URL"),
                   "commentSaveUrl": secret("COMMENT_SAVE_URL"), "commentReadUrl": secret("COMMENT_READ_URL")}, f)
    check_read_flows()

    with open(os.path.join(HERE, "history.json")) as f:
        history = json.load(f)
    cohort = get_cohort_file()
    if cohort:
        history = merge_cohort_report(history, read_cohort_report(cohort))
    data = get_data_file()
    if data:
        apply_member_status(history, data)
    if cohort or data:
        # Save the updated history so people are remembered after they leave the report.
        with open(os.path.join(HERE, "history.json"), "w") as f:
            json.dump(history, f, indent=1)
    send_trainer_report(history)
    roster = read_roster(data) if data else history.pop("roster", [])
    history.pop("roster", None)
    with open(os.path.join(OUT, "data.json"), "w") as f:
        json.dump({"roster": roster, "history": history}, f, separators=(",", ":"))
    with open(os.path.join(OUT, "robots.txt"), "w") as f:
        f.write("User-agent: *\nDisallow: /\n")
    print(f"::notice title=Trainer evaluations::{len(trainers)} trainers, Save & Send {'on' if submit else 'off'}, "
          f"{len(roster)} employees, {len(history['people'])} cohort members")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        import traceback
        tb = traceback.format_exc().replace("\n", " | ")
        print(f"::error title=Trainer site build stopped::{type(e).__name__}: {e} || {tb[-3000:]}")
        raise
