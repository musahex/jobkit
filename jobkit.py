#!/usr/bin/env python3
"""
jobkit - job application automation CLI

Commands:
  apply     Tailor resume + cover letter + outreach drafts for a job ad
  contacts  Find and verify contact emails at a company (Hunter.io)
  status    Show application tracker and due follow-ups
  log       Manually add a note/status update to an application

Setup:
  1. cp .env.example .env  and add your ANTHROPIC_API_KEY (and HUNTER_API_KEY if you have one)
  2. Edit master_resume.md - this is the single source of truth. The tool
     NEVER invents experience; it only rewords and reorders what's in there.
  3. python jobkit.py apply job_ad.txt --company "Acme Corp"
"""

import argparse
import csv
import json
import os
import re
import sys
import urllib.request
import urllib.parse
from datetime import datetime, timedelta
from pathlib import Path

from dotenv import load_dotenv

ROOT = Path(__file__).parent
load_dotenv(ROOT / ".env")

ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY", "")
HUNTER_API_KEY = os.getenv("HUNTER_API_KEY", "")
MODEL = os.getenv("JOBKIT_MODEL", "claude-sonnet-4-6")
MASTER_RESUME = ROOT / "master_resume.md"
TRACKER = ROOT / "applications.csv"
OUT_DIR = ROOT / "out"

TRACKER_FIELDS = ["date", "company", "role", "status", "contact", "contact_email",
                  "channel", "follow_up_due", "notes"]


# ---------------------------------------------------------------- LLM call

TAILOR_PROMPT = """You are a resume tailoring assistant. You will receive a MASTER RESUME \
and a JOB AD. Produce tailored application materials.

HARD RULES:
- Never invent skills, employers, dates, metrics, or credentials not present in the master resume. \
You may reword, reorder, emphasise, and omit. Nothing new.
- Resume must be concise enough to fit one page: max 6 skill lines, max 4 bullets for the most \
relevant role, 1-3 for others, max 3 projects.
- Cover letter: under 300 words, plain human tone, no em dashes, no cliches like "I am writing to \
express", no "passionate about leveraging synergies". Australian English.
- Cold email: under 150 words. LinkedIn note: under 280 characters.
- Mirror keywords from the job ad where they honestly match the candidate's experience.

Respond with ONLY a JSON object, no markdown fences, matching this schema:
{
  "role_title": "exact role title from the ad",
  "profile": "3-4 sentence career profile tailored to this role",
  "skills": [{"label": "Category", "detail": "comma separated skills"}],
  "experience": [{"title": "", "org": "", "dates": "", "bullets": ["..."]}],
  "projects": [{"name": "", "detail": ""}],
  "education": {"line": "degree - institution", "dates": "", "detail": ""},
  "certifications": "single line, pipe separated",
  "cover_letter_paragraphs": ["para1", "para2", ...],
  "cold_email": {"subject": "", "body": ""},
  "linkedin_note": "",
  "match_notes": "2-3 sentences: how strong is the match, any gaps to be ready to address"
}

MASTER RESUME:
{master}

JOB AD:
{job}
"""


def call_claude(master: str, job: str) -> dict:
    if not ANTHROPIC_API_KEY:
        sys.exit("ANTHROPIC_API_KEY not set. Copy .env.example to .env and add your key.")
    prompt = TAILOR_PROMPT.replace("{master}", master).replace("{job}", job)
    payload = json.dumps({
        "model": MODEL,
        "max_tokens": 4000,
        "messages": [{"role": "user", "content": prompt}],
    }).encode()
    req = urllib.request.Request(
        "https://api.anthropic.com/v1/messages",
        data=payload,
        headers={
            "Content-Type": "application/json",
            "x-api-key": ANTHROPIC_API_KEY,
            "anthropic-version": "2023-06-01",
        },
    )
    with urllib.request.urlopen(req, timeout=120) as resp:
        data = json.loads(resp.read())
    text = "".join(b.get("text", "") for b in data.get("content", []) if b.get("type") == "text")
    text = re.sub(r"^```(json)?|```$", "", text.strip(), flags=re.MULTILINE).strip()
    return json.loads(text)


# ---------------------------------------------------------------- docx output

def build_resume_docx(t: dict, identity: dict, path: Path):
    from docx import Document
    from docx.shared import Pt, RGBColor, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT

    ACCENT = RGBColor(0x1F, 0x38, 0x64)
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(1.1)
        section.bottom_margin = Cm(1.1)
        section.left_margin = Cm(1.25)
        section.right_margin = Cm(1.25)

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)
    style.paragraph_format.space_after = Pt(2)

    def para(text="", size=10, bold=False, italic=False, color=None, center=False, before=0, after=2):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after = Pt(after)
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        if color:
            r.font.color.rgb = color
        return p

    def heading(text):
        p = para(text, size=11, bold=True, color=ACCENT, before=7, after=3)
        pr = p._p.get_or_add_pPr()
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        borders = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:color"), "1F3864")
        borders.append(bottom)
        pr.append(borders)

    def bullet(runs, size=10):
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2)
        for text, bold in runs:
            r = p.add_run(text)
            r.font.size = Pt(size)
            r.bold = bold

    def role_line(title, org, dates):
        p = para(before=5, after=1)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(18.2), WD_TAB_ALIGNMENT.RIGHT)
        r = p.add_run(title)
        r.bold = True
        p.add_run(f" - {org}")
        d = p.add_run(f"\t{dates}")
        d.italic = True

    para(identity["name"], size=17, bold=True, color=ACCENT, center=True, after=1)
    para(identity["contact_line"], size=9.5, center=True, after=4)

    heading("CAREER PROFILE")
    para(t["profile"])

    heading("TECHNICAL SKILLS")
    for s in t["skills"]:
        bullet([(s["label"] + ": ", True), (s["detail"], False)])

    heading("EXPERIENCE")
    for role in t["experience"]:
        role_line(role["title"], role["org"], role["dates"])
        for b in role["bullets"]:
            bullet([(b, False)])

    if t.get("projects"):
        heading("PROJECTS")
        for proj in t["projects"]:
            bullet([(proj["name"] + ": ", True), (proj["detail"], False)])

    heading("EDUCATION")
    edu = t["education"]
    role_line(edu["line"].split(" - ")[0], edu["line"].split(" - ")[-1], edu["dates"])
    if edu.get("detail"):
        bullet([(edu["detail"], False)])

    heading("CERTIFICATIONS")
    bullet([(t["certifications"], False)])

    para(identity.get("footer", ""), size=9.5, italic=True, before=5)
    doc.save(path)


def build_cover_letter_docx(t: dict, identity: dict, company: str, path: Path):
    from docx import Document
    from docx.shared import Pt, Cm

    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10.5)
    style.paragraph_format.space_after = Pt(8)

    def p(text, bold=False, after=8):
        pa = doc.add_paragraph()
        pa.paragraph_format.space_after = Pt(after)
        r = pa.add_run(text)
        r.bold = bold

    p(identity["name"], bold=True, after=1)
    p(identity["contact_line"], after=14)
    p(f"Re: {t['role_title']}", bold=True)
    p(f"Hi {company} team,")
    for paragraph in t["cover_letter_paragraphs"]:
        p(paragraph)
    p("Kind regards,", after=2)
    p(identity["name"])
    doc.save(path)


# ---------------------------------------------------------------- tracker

def tracker_rows():
    if not TRACKER.exists():
        return []
    with open(TRACKER, newline="") as f:
        return list(csv.DictReader(f))


def tracker_append(row: dict):
    exists = TRACKER.exists()
    with open(TRACKER, "a", newline="") as f:
        w = csv.DictWriter(f, fieldnames=TRACKER_FIELDS)
        if not exists:
            w.writeheader()
        w.writerow({k: row.get(k, "") for k in TRACKER_FIELDS})


# ---------------------------------------------------------------- hunter.io

def hunter_domain_search(domain: str):
    if not HUNTER_API_KEY:
        sys.exit("HUNTER_API_KEY not set - add it to .env (free tier: hunter.io)")
    url = ("https://api.hunter.io/v2/domain-search?domain="
           f"{urllib.parse.quote(domain)}&api_key={HUNTER_API_KEY}")
    with urllib.request.urlopen(url, timeout=30) as resp:
        return json.loads(resp.read())["data"]


def hunter_verify(email: str):
    url = ("https://api.hunter.io/v2/email-verifier?email="
           f"{urllib.parse.quote(email)}&api_key={HUNTER_API_KEY}")
    with urllib.request.urlopen(url, timeout=30) as resp:
        return json.loads(resp.read())["data"]


# ---------------------------------------------------------------- commands

def parse_identity(master: str) -> dict:
    """Reads the ## Identity block at the top of master_resume.md"""
    identity = {"name": "Your Name", "contact_line": "", "footer": ""}
    m = re.search(r"^name:\s*(.+)$", master, re.MULTILINE)
    if m:
        identity["name"] = m.group(1).strip()
    m = re.search(r"^contact:\s*(.+)$", master, re.MULTILINE)
    if m:
        identity["contact_line"] = m.group(1).strip()
    m = re.search(r"^footer:\s*(.+)$", master, re.MULTILINE)
    if m:
        identity["footer"] = m.group(1).strip()
    return identity


def cmd_apply(args):
    master = MASTER_RESUME.read_text()
    job = Path(args.job_file).read_text()
    identity = parse_identity(master)
    company = args.company or "the company"

    print(f"Tailoring application for {company} using {MODEL} ...")
    t = call_claude(master, job)

    slug = re.sub(r"[^a-z0-9]+", "_", company.lower()).strip("_")
    out = OUT_DIR / f"{datetime.now():%Y%m%d}_{slug}"
    out.mkdir(parents=True, exist_ok=True)

    resume_path = out / f"{identity['name'].replace(' ', '_')}_Resume.docx"
    cover_path = out / f"{identity['name'].replace(' ', '_')}_Cover_Letter.docx"
    build_resume_docx(t, identity, resume_path)
    build_cover_letter_docx(t, identity, company, cover_path)

    outreach = out / "outreach.md"
    outreach.write_text(
        f"# Outreach drafts - {company} - {t['role_title']}\n\n"
        f"## Cold email\n\nSubject: {t['cold_email']['subject']}\n\n{t['cold_email']['body']}\n\n"
        f"## LinkedIn note ({len(t['linkedin_note'])} chars)\n\n{t['linkedin_note']}\n\n"
        f"## Match notes\n\n{t['match_notes']}\n"
    )

    follow_up = (datetime.now() + timedelta(days=args.follow_up_days)).strftime("%Y-%m-%d")
    tracker_append({
        "date": datetime.now().strftime("%Y-%m-%d"),
        "company": company,
        "role": t["role_title"],
        "status": "materials_ready",
        "channel": "",
        "follow_up_due": follow_up,
        "notes": "",
    })

    print(f"\nDone. Files in {out}/")
    print(f"  {resume_path.name}")
    print(f"  {cover_path.name}")
    print(f"  outreach.md")
    print(f"\nMatch notes: {t['match_notes']}")
    print(f"\nReview everything before sending. Follow-up reminder set for {follow_up}.")


def cmd_contacts(args):
    data = hunter_domain_search(args.domain)
    pattern = data.get("pattern")
    print(f"\nDomain: {args.domain}")
    print(f"Email pattern: {pattern or 'unknown'}")
    emails = data.get("emails", [])
    if not emails:
        print("No published emails found.")
    for e in emails[:15]:
        name = f"{e.get('first_name') or ''} {e.get('last_name') or ''}".strip() or "?"
        print(f"  {e['value']:45} {name:25} {e.get('position') or ''} "
              f"(confidence {e.get('confidence')}%)")
    if args.guess and pattern:
        first, last = args.guess.lower().split(" ", 1)
        guess = (pattern.replace("{first}", first).replace("{last}", last)
                 .replace("{f}", first[0]).replace("{l}", last[0]) + "@" + args.domain)
        print(f"\nGuessed address for '{args.guess}': {guess}")
        v = hunter_verify(guess)
        print(f"Verification: {v['status']} (score {v['score']})")


def cmd_status(args):
    rows = tracker_rows()
    if not rows:
        print("No applications logged yet.")
        return
    today = datetime.now().strftime("%Y-%m-%d")
    print(f"\n{'DATE':<12}{'COMPANY':<26}{'ROLE':<38}{'STATUS':<18}FOLLOW-UP")
    for r in rows:
        due = r["follow_up_due"]
        flag = "  << DUE" if due and due <= today and r["status"] not in ("rejected", "offer", "closed") else ""
        print(f"{r['date']:<12}{r['company'][:24]:<26}{r['role'][:36]:<38}{r['status']:<18}{due}{flag}")


def cmd_log(args):
    rows = tracker_rows()
    matched = [r for r in rows if args.company.lower() in r["company"].lower()]
    if not matched:
        print(f"No application found matching '{args.company}'")
        return
    for r in matched:
        if args.status:
            r["status"] = args.status
        if args.note:
            r["notes"] = (r["notes"] + " | " if r["notes"] else "") + args.note
        if args.follow_up_days is not None:
            r["follow_up_due"] = (datetime.now() + timedelta(days=args.follow_up_days)).strftime("%Y-%m-%d")
    with open(TRACKER, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=TRACKER_FIELDS)
        w.writeheader()
        w.writerows(rows)
    print(f"Updated {len(matched)} entr{'y' if len(matched) == 1 else 'ies'}.")


def main():
    ap = argparse.ArgumentParser(prog="jobkit", description="Job application automation")
    sub = ap.add_subparsers(dest="cmd", required=True)

    a = sub.add_parser("apply", help="Generate tailored resume, cover letter, outreach drafts")
    a.add_argument("job_file", help="Text file containing the job ad")
    a.add_argument("--company", required=True)
    a.add_argument("--follow-up-days", type=int, default=5)
    a.set_defaults(func=cmd_apply)

    c = sub.add_parser("contacts", help="Find emails at a company domain (Hunter.io)")
    c.add_argument("domain", help="e.g. expedientsoftware.com.au")
    c.add_argument("--guess", help='Full name to construct + verify, e.g. "Scott Craven"')
    c.set_defaults(func=cmd_contacts)

    s = sub.add_parser("status", help="Show tracker and due follow-ups")
    s.set_defaults(func=cmd_status)

    l = sub.add_parser("log", help="Update an application's status/notes")
    l.add_argument("company")
    l.add_argument("--status", help="e.g. applied, emailed, interview, rejected, offer")
    l.add_argument("--note")
    l.add_argument("--follow-up-days", type=int)
    l.set_defaults(func=cmd_log)

    args = ap.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
