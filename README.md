# Lecture Quiz

A self-hostable web app for lecture quizzes. Teachers upload TXT question banks, create quizzes, share a QR code, view submissions, and export Excel results.

## TXT question format

```text
Q: What is Java?
A) Programming language
B) Database
C) Operating system
D) Browser
ANSWER: A

Q: What is a class?
A) Blueprint for objects
B) Loop
C) Variable
D) Operator
ANSWER: A
```

`CORRECT: A` is also accepted. Each question must have exactly four options A-D and one correct answer.

## Run locally (Windows / macOS / Linux)

1. Install Python 3.11 or newer.
2. Open a terminal in this folder.
3. Create and activate a virtual environment:
   - Windows: `py -m venv .venv` then `.venv\\Scripts\\activate`
   - macOS/Linux: `python3 -m venv .venv` then `source .venv/bin/activate`
4. Install dependencies: `pip install -r requirements.txt`
5. Start: `python app.py`
6. Open `http://127.0.0.1:5000`

Initial teacher login:
- Username: `admin`
- Password: `ChangeMe123!`

Immediately change the password from the Password menu.

## Public deployment

This project is prepared for a Python WSGI host that supports persistent storage. Set these environment variables:

- `SECRET_KEY`: long random secret
- `DATABASE_PATH`: persistent path for SQLite database (or use a managed PostgreSQL migration for multi-instance production)
- `PORT`: provided by hosting provider

Start command: `gunicorn app:app`

**Important:** For public production use, configure HTTPS, persistent database/storage, regular backups, and a strong admin password. The included SQLite configuration is suitable for a single-instance deployment and a pilot; for a larger university rollout, migrate to managed PostgreSQL. Set `SECRET_KEY` before exposing the app publicly. QR codes use the host's public URL when generated.

## Current MVP behavior

- Teacher login and password change
- Group management
- TXT upload and validation
- Quiz creation with unique access code
- Student group + full-name entry
- Shuffled question order
- Automatic scoring; correct answers remain server-side
- Optional quiz timer
- Teacher can open/close a quiz
- Results dashboard and XLSX export (summary + answer details)

## Production hardening before institution-wide use

Add rate limiting, duplicate-attempt policy (student identity/session rules), CSRF protection, audit logs, PostgreSQL, and a defined personal-data retention policy. The current version does not enforce one attempt per student because identity is collected as a name and group only.
