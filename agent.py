import os
from datetime import date
from pathlib import Path

import requests
from docx import Document
from dotenv import load_dotenv

load_dotenv()

URL = "https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent"

def ask(prompt):
    res = requests.post(
        URL,
        headers={"x-goog-api-key": os.environ["GEMINI_API_KEY"]},
        json={"contents": [{"parts": [{"text": prompt}]}]},
        timeout=60,
    )
    if not res.ok:
        raise SystemExit(f"Error {res.status_code}: {res.text}")
    reply = res.json()["candidates"][0]
    text = "".join(p.get("text", "") for p in reply["content"]["parts"])
    if reply.get("finishReason") != "STOP":
        print("Warning, reply ended early:", reply.get("finishReason"))
    return text

master = "\n".join(p.text for p in Document("master.docx").paragraphs if p.text.strip())
job = Path("job.txt").read_text()

facts = Path("facts.txt").read_text()
summary = ask(f"""List the 5 most important requirements in this job posting.
For each, say whether my resume or extra facts show it: yes, partly or no.
One line each, plain text.

RESUME:
{master}

EXTRA FACTS:
{facts}

JOB POSTING:
{job}""")

print("\n" + summary)
if input("\nContinue? (y/n) > ").strip().lower() != "y":
    raise SystemExit("Stopped. No resume created.")

questions = ask(f"""Compare my resume and extra facts with this job posting.
Ask up to 5 short questions about requirements they don't clearly show.
Never ask about a topic already answered in the extra facts, even if
the answer was no. One question per line, no other text.
If there is nothing left to ask, reply with only: NONE

RESUME:
{master}

EXTRA FACTS:
{facts}

JOB POSTING:
{job}""")

for q in questions.splitlines():
    if q.strip() and q.strip() != "NONE":
        print(f"\n{q}")
        a = input("(type your answer, 'no' if you don't have it, Return to skip) > ").strip()
        if a:
            facts += f"Q: {q}\nA: {a}\n"
Path("facts.txt").write_text(facts)

print("\nWriting your resume...")
resume = ask(f"""Tailor my resume to the job posting, about one page.
Use only facts from my resume and extra facts. Never invent skills,
numbers, titles or dates.
Plain text only. Start section headings with "# " and bullets with "- ".

RESUME:
{master}

EXTRA FACTS:
{facts}

JOB POSTING:
{job}""")
print("\nChecking the facts...")
check = ask(f"""You are a strict fact checker. Compare the DRAFT with the
RESUME and EXTRA FACTS. List each claim in the draft that they don't support,
including added skills, numbers, titles, dates or exaggerations.
An answer of "no" means I don't have that experience.
One line each, quoting the draft. If everything is supported, reply: No problems found.

RESUME:
{master}

EXTRA FACTS:
{facts}

DRAFT:
{resume}""")
print("\n" + check)
while True:
    print("\n--- DRAFT ---\n" + resume)
    change = input("\nWhat should change? (Return to save) > ").strip()
    if not change:
        break
    resume = ask(f"""Revise the DRAFT as requested. Use only facts from the
RESUME and EXTRA FACTS. Never invent anything. Keep the same format:
"# " for section headings and "- " for bullets. Reply with only the resume.

REQUEST:
{change}

FACT CHECK NOTES:
{check}

RESUME:
{master}

EXTRA FACTS:
{facts}

DRAFT:
{resume}""")
doc = Document()
doc.add_paragraph(Path("header.txt").read_text().strip())
for line in resume.splitlines():
    if line.startswith("# "):
        doc.add_heading(line[2:], level=1)
    elif line.startswith("- "):
        doc.add_paragraph(line[2:], style="List Bullet")
    elif line.strip():
        doc.add_paragraph(line)
company = input("\nCompany name: ").strip().lower()
company = company.replace(" ", "-").replace("/", "-") or "company"
filename = f"resume-{company}-{date.today()}.docx"
doc.save(filename)
print(f"Saved {filename}")