"""Weekly SA lead refresh: research with Claude + web search, rebuild workbook, email it.
Usage:  python weekly_leads.py            (live run)
        python weekly_leads.py --dry-run  (no API calls, no email; tests workbook + diff)
"""
import os, sys, json, re, smtplib
from datetime import datetime, timedelta, date
from zoneinfo import ZoneInfo
from email.message import EmailMessage
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).parent
DATA = ROOT / "leads.json"
OUT = ROOT / "output"
MODEL = os.getenv("MODEL", "claude-sonnet-5-5")
DRY = "--dry-run" in sys.argv
TODAY = datetime.now(ZoneInfo("Africa/Johannesburg")).date()

FIELDS = {
 "agencies": [("name","Agency"),("location","Province / City"),("size","Estimated size"),("clients","Named client base"),("focus","Core campaign focus"),("leadership","Key leadership"),("contact","Phone / email (public)"),("address","Physical address"),("pitch","Pitch angle"),("priority","Priority"),("source","Source"),("notes","Confidence / notes")],
 "accounts": [("company","Company"),("sector","Sector"),("location","Province / City"),("size","Estimated size"),("category","Cat."),("signal","Buying signal and date"),("pitch","Matched service pitch"),("contact","Decision-maker / contact (public)"),("priority","Priority"),("source","Source"),("notes","Confidence / notes")],
 "hiring": [("employer","Employer"),("role","Role"),("location","Location"),("posted","Posted / deadline"),("signal","What it signals"),("pitch","Matched pitch"),("priority","Priority"),("source","Source"),("notes","Confidence / notes")],
 "tenders": [("entity","Issuing entity"),("reference","Tender reference"),("scope","Scope summary"),("location","Province / city"),("briefing","Briefing"),("closing","Closing date"),("status","Status"),("contact","Procurement contact (public)"),("fit","Service fit"),("priority","Priority"),("source","Source"),("notes","Notes")],
}
TITLES = {"agencies": "1_Agencies", "accounts": "2_Accounts", "hiring": "2b_Hiring", "tenders": "3_Tenders"}

BRIEF = f"""You are a B2B market intelligence and channel-sales researcher for a South African IT, cybersecurity, compliance and martech partner. Today is {TODAY.isoformat()}.
SERVICES TO MATCH: managed SOC/MDR, MFA, threat detection, email security; data backup, restore and disaster recovery (M365 backup, BaaS, DRaaS); networking and infrastructure builds; cloud and modern collaboration; outsourced managed IT (SME and enterprise); white-label martech (WhatsApp/SMS engagement, promotions and competition platforms); built-in POPIA and CPA compliance technology.
SCOPE: Gauteng (Sandton, Johannesburg, Pretoria) first, plus North West and Mpumalanga; flag anything outside these. Window: last 90 days, except tenders (open now, or closed within the last 30 days). Use live web searches; never rely on memory for anything that changes.
SOURCES: ITWeb 'Top ICT tenders' bulletins, eTenders, Leads 2 Business, VUZA, SITA, Information Regulator statements, ITWeb, MyBroadband, TechCentral, Bizcommunity, MarketingLive, company sites and careers pages, PNet, CareerJunction, Careers24.
RULES: Use only business contacts the organisation or a public tender notice published; never guess or build email addresses or phone numbers; write 'Not found' if none. Ransomware leak-site claims are unverified unless the company confirmed them: say so and note Low confidence in notes. State a confidence (High/Medium/Low) at the start of notes. Never state a closing date you could not see: write 'Not visible, verify'. Priority is High, Medium or Low by fit and timing. Dates as YYYY-MM-DD where known.
OUTPUT: Return ONLY a JSON array of objects, no prose and no code fences, using exactly the field names given."""

TASKS = {
 "agencies": ("agencies", "Find marketing, retail and activation agencies running consumer promotions, competitions or WhatsApp/SMS campaigns that could use white-label martech and POPIA/CPA compliance. Fields: name, location, size, clients, focus, leadership, contact, address, pitch, priority, source, notes."),
 "accounts_B": ("accounts", "Find SME/enterprise organisations with cyber-incident or regulatory signals in the last 90 days: ransomware or breaches, Information Regulator enforcement notices or fines, audits. Set category to 'B'. Fields: company, sector, location, size, category, signal (with date), pitch, contact, priority, source, notes."),
 "accounts_A": ("accounts", "Find organisations with growth or change signals in the last 90 days: new offices, warehouses, retail branches, malls or data centres opening or under construction, and M&A or restructuring. Set category to 'A'. Fields: company, sector, location, size, category, signal (with date), pitch, contact, priority, source, notes."),
 "hiring": ("hiring", "Find hiring signals in the last 90 days for IT managers, heads of IT/infrastructure/technology, CISOs, Information Officers or network engineers. Name the employer where it is disclosed, otherwise say 'Undisclosed (recruiter)'. Fields: employer, role, location, posted, signal, pitch, priority, source, notes."),
 "tenders": ("tenders", "Find open tenders and RFQs, plus ones closed in the last 30 days (status 'Closed; award watch'), for managed IT, cybersecurity/SOC, networking, cloud hosting, data backup/restore/DR, and SMS/WhatsApp citizen engagement. Fields: entity, reference, scope, location, briefing, closing, status, contact, fit, priority, source, notes."),
}

def norm(s): return re.sub(r"\s+", " ", str(s or "").strip().lower())

def key(section, r):
    if section == "agencies": return norm(r.get("name"))
    if section == "accounts": return norm(r.get("company"))
    if section == "hiring": return norm(r.get("employer")) + "|" + norm(r.get("role"))
    ref = norm(r.get("reference"))
    if ref and "not captured" not in ref and "not visible" not in ref: return ref
    return norm(r.get("entity")) + "|" + norm(r.get("scope"))[:40]

def parse_date(s):
    try: return datetime.strptime(str(s)[:10], "%Y-%m-%d").date()
    except Exception: return None

def research(client, prompt):
    msgs = [{"role": "user", "content": prompt}]
    tools = [{"type": "web_search_20250305", "name": "web_search", "max_uses": int(os.getenv("MAX_SEARCHES", "12")),
              "user_location": {"type": "approximate", "country": "ZA", "timezone": "Africa/Johannesburg"}}]
    for _ in range(8):
        r = client.messages.create(model=MODEL, max_tokens=16000, system=BRIEF, messages=msgs, tools=tools)
        if r.stop_reason == "pause_turn":
            msgs.append({"role": "assistant", "content": [b.model_dump(exclude_none=True) for b in r.content]})
            continue
        text = "".join(b.text for b in r.content if b.type == "text")
        s, e = text.find("["), text.rfind("]")
        if s < 0 or e < 0: raise ValueError("no JSON array in reply")
        arr = json.loads(text[s:e + 1])
        if not isinstance(arr, list): raise ValueError("not a list")
        return [x for x in arr if isinstance(x, dict)]
    raise RuntimeError("too many pause_turn continuations")

def run_research(prev, warnings):
    new = {}
    if DRY:
        return {k: list(v) for k, v in prev.items() if k != "as_at"}
    import anthropic
    client = anthropic.Anthropic()
    parts = {}
    for name, (section, task) in TASKS.items():
        old = [x for x in prev.get(section, []) if section != "accounts" or (x.get("category") == "B") == (name == "accounts_B")]
        prompt = (f"{task}\n\nLAST WEEK'S LIST (keep items still valid, update status and dates, drop expired items, add new ones; "
                  f"return the complete current list):\n{json.dumps(old, ensure_ascii=False)}")
        try:
            parts[name] = research(client, prompt)
            print(f"{name}: {len(parts[name])} items")
        except Exception as ex:
            warnings.append(f"{name} failed ({ex}); last week's list carried over.")
            parts[name] = old
    new["agencies"] = parts["agencies"]; new["hiring"] = parts["hiring"]; new["tenders"] = parts["tenders"]
    new["accounts"] = parts["accounts_B"] + parts["accounts_A"]
    return new

def prune_tenders(rows):
    keep = []
    for r in rows:
        d = parse_date(r.get("closing"))
        if d and d < TODAY - timedelta(days=30): continue
        keep.append(r)
    return keep

def diff(prev, new):
    out = []
    for section in FIELDS:
        pm = {key(section, r): r for r in prev.get(section, [])}
        for r in new.get(section, []):
            k = key(section, r)
            label = r.get("name") or r.get("company") or r.get("employer") or r.get("entity")
            why = r.get("signal") or r.get("scope") or r.get("pitch") or ""
            if k not in pm:
                out.append((TITLES[section], label, "New", why[:250]))
            elif section == "tenders":
                o = pm[k]
                if norm(o.get("status")) != norm(r.get("status")) or norm(o.get("closing")) != norm(r.get("closing")):
                    out.append((TITLES[section], label, f"Changed: {o.get('status')} / {o.get('closing')} -> {r.get('status')} / {r.get('closing')}", why[:250]))
    return out

HDR = PatternFill("solid", fgColor="1F3864"); B = Side(style="thin", color="BFBFBF")
BORDER = Border(left=B, right=B, top=B, bottom=B)
PR = {"High": "C6EFCE", "Medium": "FFEB9C", "Low": "F2F2F2"}

def sheet(wb, name, headers, rows, widths):
    ws = wb.create_sheet(name)
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=i, value=h)
        c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF"); c.fill = HDR; c.border = BORDER
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(i)].width = widths[i - 1] if i <= len(widths) else 30
    for r, row in enumerate(rows, 2):
        for i, v in enumerate(row, 1):
            c = ws.cell(row=r, column=i, value=v)
            c.font = Font(name="Arial", size=9); c.border = BORDER
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "B2"
    if rows: ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"
    return ws

def build_workbook(data, changes, warnings, path):
    wb = Workbook(); ws = wb.active; ws.title = "ReadMe"
    ws["A1"] = "SA Lead Directory (weekly refresh)"; ws["A1"].font = Font(name="Arial", size=14, bold=True, color="1F3864")
    ws["A2"] = "As-at date"; ws["B2"] = TODAY; ws["B2"].number_format = "dd mmm yyyy"
    ws["A4"] = "Notes"
    notes = ["Contacts are those published by the organisation or in public tender notices. Nothing is guessed.",
             "Ransomware leak-site claims are unverified unless the company confirmed them.",
             "Confidence and priority are Claude's judgement. Confirm closing dates on the issuing entity's page before bidding.",
             "Tenders closed more than 30 days ago are dropped automatically."] + [f"WARNING: {w}" for w in warnings]
    for i, n in enumerate(notes, 5): ws.cell(row=i, column=1, value=n)
    ws.column_dimensions["A"].width = 120
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name="Arial", size=c.font.size or 10, bold=c.font.bold)
    sheet(wb, "This Week", ["Tab", "Item", "Change", "Why it matters"], changes or [("", "No changes detected", "", "")], [16, 40, 60, 80])
    wb.move_sheet("This Week", offset=-1)
    for section, fields in FIELDS.items():
        rows = []
        for r in data.get(section, []):
            row = [r.get(k, "") for k, _ in fields]
            if section == "tenders":
                d = parse_date(r.get("closing")); idx = [k for k, _ in fields].index("closing")
                row[idx] = d if d else row[idx]
            rows.append(row)
        w = sheet(wb, TITLES[section], [h for _, h in fields], rows, [28, 22, 26, 36, 30, 34, 36, 30, 40, 10, 40, 36])
        pc = [k for k, _ in fields].index("priority") + 1
        for r in range(2, len(rows) + 2):
            c = w.cell(row=r, column=pc); c.fill = PatternFill("solid", fgColor=PR.get(c.value, "F2F2F2")); c.alignment = Alignment(horizontal="center", vertical="top")
        if section == "tenders":
            ci = [k for k, _ in fields].index("closing") + 1; col = len(fields) + 1
            w.cell(row=1, column=col, value="Days to close").font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            w.cell(row=1, column=col).fill = HDR
            for r in range(2, len(rows) + 2):
                L = get_column_letter(ci)
                w.cell(row=r, column=ci).number_format = "dd mmm yyyy"
                c = w.cell(row=r, column=col, value=f'=IF(ISNUMBER({L}{r}),{L}{r}-ReadMe!$B$2,"n/a")'); c.font = Font(name="Arial", size=9)
    wb.save(path)

def top_actions(changes, closing_soon):
    if DRY or not changes: return ""
    import anthropic
    r = anthropic.Anthropic().messages.create(model=MODEL, max_tokens=700, messages=[{"role": "user", "content":
        "Write the top 5 actions for a South African IT/cybersecurity/martech partner this week, as five short plain lines starting with '- ', "
        "using only these items. Mention dates. No preamble.\nNEW OR CHANGED:\n" + json.dumps(changes[:40], ensure_ascii=False) +
        "\nCLOSING WITHIN 7 DAYS:\n" + json.dumps(closing_soon, ensure_ascii=False)}])
    return "".join(b.text for b in r.content if b.type == "text")

def send_email(path, body):
    msg = EmailMessage()
    msg["Subject"] = f"Weekly SA Lead Directory, {TODAY.isoformat()}"
    msg["From"] = os.environ["MAIL_FROM"]; msg["To"] = os.environ["MAIL_TO"]
    msg.set_content(body)
    msg.add_attachment(path.read_bytes(), maintype="application",
                       subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=path.name)
    host, port = os.environ["SMTP_HOST"], int(os.getenv("SMTP_PORT", "587"))
    with smtplib.SMTP(host, port) as s:
        s.starttls(); s.login(os.environ["SMTP_USER"], os.environ["SMTP_PASS"]); s.send_message(msg)

def main():
    prev = json.loads(DATA.read_text()) if DATA.exists() else {}
    warnings = []
    new = run_research(prev, warnings)
    new["tenders"] = prune_tenders(new.get("tenders", []))
    changes = diff(prev, new)
    OUT.mkdir(exist_ok=True)
    path = OUT / f"SA_Lead_Directory_{TODAY.isoformat()}.xlsx"
    build_workbook(new, changes, warnings, path)
    if not DRY:
        DATA.write_text(json.dumps({"as_at": TODAY.isoformat(), **new}, indent=1, ensure_ascii=False))
    soon = [{"entity": r.get("entity"), "scope": r.get("scope", "")[:80], "closing": r.get("closing")} for r in new["tenders"]
            if parse_date(r.get("closing")) and 0 <= (parse_date(r["closing"]) - TODAY).days <= 7]
    counts = {s: sum(1 for c in changes if c[0] == TITLES[s] and c[2] == "New") for s in FIELDS}
    body = (f"Weekly SA Lead Directory, {TODAY.isoformat()}\n\nNew items: " + ", ".join(f"{TITLES[s]} {n}" for s, n in counts.items()) +
            f"\nChanged tenders: {sum(1 for c in changes if c[2].startswith('Changed'))}\n\n"
            f"Top actions this week:\n{top_actions(changes, soon) or '(none)'}\n\nClosing within 7 days:\n" +
            ("\n".join(f"- {x['entity']}: {x['scope']} ({x['closing']})" for x in soon) or "- none") +
            ("\n\nNot verified or failed:\n" + "\n".join(f"- {w}" for w in warnings) if warnings else "") +
            "\n\nContacts are public business contacts only; confirm dates on the issuing entity's page.\n")
    print(body)
    if DRY: print("[dry run] workbook:", path); return
    send_email(path, body)

if __name__ == "__main__":
    main()
