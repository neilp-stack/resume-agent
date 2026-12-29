# Resume Tailor
# Compares my master resume with a job posting, interviews me about the gaps,
# writes a tailored resume, checks it, lets me revise it and saves a Word file.

# ---------- Tools this script uses ----------
import os                        # reads environment variables (where the key ends up)
from datetime import date        # today's date, used in the file name
from pathlib import Path         # simple way to read and write text files

import requests                  # sends requests over the internet
from docx import Document        # reads and writes Word documents
from dotenv import load_dotenv   # loads settings from the .env file

# Load the API key from .env so it is never typed into the code
load_dotenv()

# The web address of the Gemini model that receives the prompts
URL = "https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent"


# ---------- Talking to Gemini ----------
# Every step below uses this one function: send a prompt, get text back.
def ask(prompt):
    res = requests.post(
        URL,
        headers={"x-goog-api-key": os.environ["GEMINI_API_KEY"]},  # proves who I am
        json={"contents": [{"parts": [{"text": prompt}]}]},        # the format Gemini expects
        timeout=60,                                                # give up after 60s of silence
    )
    # If Google reports a problem, stop and show it
    if not res.ok:
        raise SystemExit(f"Error {res.status_code}: {res.text}")
    reply = res.json()["candidates"][0]  # take the first answer
    # A reply can arrive in several pieces, so join them all
    text = "".join(p.get("text", "") for p in reply["content"]["parts"])
    # Warn me if the answer did not finish normally
    if reply.get("finishReason") != "STOP":
        print("Warning, reply ended early:", reply.get("finishReason"))
    return text


# ---------- Read my files ----------
# Join every non-empty paragraph of my resume into one block of text
master = "\n".join(p.text for p in Document("master.docx").paragraphs if p.text.strip())
job = Path("job.txt").read_text()      # the job posting
facts = Path("facts.txt").read_text()  # answers from earlier interviews


# ---------- Step 1: match summary ----------
# The f before the quotes drops my resume, facts and posting into the prompt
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
# Let me stop here if the job is not a good fit
if input("\nContinue? (y/n) > ").strip().lower() != "y":
    raise SystemExit("Stopped. No resume created.")


# ---------- Step 2: interview me about the gaps ----------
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

# Ask me each question, one at a time
for q in questions.splitlines():
    if q.strip() and q.strip() != "NONE":  # ignore blank lines and NONE
        print(f"\n{q}")
        a = input("(type your answer, 'no' if you don't have it, Return to skip) > ").strip()
        if a:  # only save real answers, including "no"
            facts += f"Q: {q}\nA: {a}\n"
# Save everything so it is remembered next time
Path("facts.txt").write_text(facts)


# ---------- Step 3: write the first draft ----------
# The rules tell the model not to make things up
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


# ---------- Step 4: fact check ----------
# A second request reviews the draft against what I really told it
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


# ---------- Step 5: revision loop ----------
# Keep revising until I press Return on an empty line
while True:
    print("\n--- DRAFT ---\n" + resume)
    change = input("\nWhat should change? (Return to save) > ").strip()
    if not change:
        break  # leave the loop and save
    # The new version replaces the old draft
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


# ---------- Step 6: build the Word document ----------
doc = Document()
# My contact details are added here, on my computer, and are never sent to Gemini
doc.add_paragraph(Path("header.txt").read_text().strip())
# Turn the simple "# " and "- " markers into Word formatting
for line in resume.splitlines():
    if line.startswith("# "):
        doc.add_heading(line[2:], level=1)                # section heading
    elif line.startswith("- "):
        doc.add_paragraph(line[2:], style="List Bullet")  # bullet point
    elif line.strip():
        doc.add_paragraph(line)                           # normal text


# ---------- Step 7: save it ----------
# Name the file after the company and date so older resumes are kept
company = input("\nCompany name: ").strip().lower()
company = company.replace(" ", "-").replace("/", "-") or "company"  # safe for file names
filename = f"resume-{company}-{date.today()}.docx"
doc.save(filename)
print(f"Saved {filename}")
