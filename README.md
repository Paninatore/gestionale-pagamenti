# Interfaccia Pagamenti

## Contesto e descrizione

Questo progetto è stato sviluppato durante un’esperienza di stage formativo, con l’obiettivo di automatizzare e gestire i processi di pagamento e i dati dei dipendenti.

---

## Tecnologie utilizzate
- Python
- Django
- SQLite (locale)
- HTML / CSS
- JavaScript

---

## Funzionalità principali
- Gestione dipendenti (attivi/cessati, stato pagamenti, IBAN e dati anagrafici)
- Sistema di pagamenti (gestione priorità, importi e periodi con export Excel)
- Importazione dati (cedolini PDF e database dipendenti Excel)
- Storico pagamenti (export/import tramite Excel)
- Filtri e ricerca avanzata in tutte le sezioni

---

## Installazione

```bash
git clone https://github.com/Paninatore/gestionale-pagamenti.git
cd gestionale-pagamenti

python -m venv venv
venv\Scripts\activate  # Windows

pip install -r requirements.txt
python manage.py migrate
python manage.py createsuperuser
python manage.py runserver
