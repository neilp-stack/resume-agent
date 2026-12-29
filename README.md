# Resume Tailor

A Python command-line tool that tailors a resume to a job posting using Google's Gemini API.

## What it does
- Compares a master resume with a job posting
- Interviews you about gaps and remembers your answers
- Checks the first draft for unsupported claims
- Lets you request revisions, then saves a Word document

## Setup
1. Run: pip install -r requirements.txt
2. Add GEMINI_API_KEY=your_key to a file named .env
3. Add master.docx, header.txt, job.txt and an empty facts.txt
4. Run: python3 agent.py

## Privacy
Resume text, job postings and answers are sent to Google. Leave contact details out of master.docx.

## How I built it
Built step by step with help from an AI assistant (Claude).