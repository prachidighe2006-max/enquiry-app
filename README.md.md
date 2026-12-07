# Enquiry Manager (Flask + SQLite)

## Run
    pip install -r requirements.txt
    python app.py            # open http://127.0.0.1:5000
    python seed.py           # optional sample data

## Features
- Enquiry form: Name, Phone, Email, Gender, Location, Address (client + server validation)
- SQLite storage, parameterised SQL only (no SQL injection)
- Grid with Create / Read / Update / Delete
- Search (name, phone, email, address), gender + location filters, sortable columns, pagination
- Export to Excel (respects current search/filter)
- Email the filtered Excel report via SMTP; with no SMTP set, saves an .eml to `outbox/`
- CSRF protection, POST-only deletes with confirm dialog

## Enable real email (optional)
Copy `.env.example` to `.env` and fill in your details (port 465 also supported). Or set variables manually:
    export SMTP_HOST=smtp.gmail.com SMTP_PORT=587 SMTP_USER=you@gmail.com SMTP_PASS=<app-password> MAIL_FROM=you@gmail.com

## Structure
    app.py            routes, validation, DB, export, email
    templates/        base, index (grid), form (create/edit)
    seed.py           sample data
