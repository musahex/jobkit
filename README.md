# jobkit

Job application automation. One master resume, one command per application.

## Setup

```bash
pip install -r requirements.txt
cp .env.example .env   # add your ANTHROPIC_API_KEY
```

Edit `master_resume.md` once. It is the single source of truth - the tool never
invents experience, it only rewords and reorders what you put there.

## Usage

```bash
# 1. Save the job ad to a text file, then:
python jobkit.py apply job_ad.txt --company "Expedient Software"
#    -> out/YYYYMMDD_expedient_software/
#       Resume.docx, Cover_Letter.docx, outreach.md (cold email + LinkedIn note + match notes)
#       + tracker entry with a follow-up date

# 2. Find contacts (needs HUNTER_API_KEY)
python jobkit.py contacts expedientsoftware.com.au --guess "Scott Craven"

# 3. Track everything
python jobkit.py status
python jobkit.py log "Expedient" --status emailed --note "sent to Rossi" --follow-up-days 5
```

## Rules baked in

- Nothing gets sent automatically. Emails and LinkedIn messages are drafts you
  copy-paste, so every send gets a human eye first.
- The tailoring prompt forbids fabricating skills, dates, or metrics.
- Always open the docx before sending - LLM output varies, you own the final cut.
