# Flight Management System

A desktop airline and fleet management application built with Python, Tkinter, and SQLite. It includes flight scheduling, passenger bookings, user accounts, and supporting reports and analytics.

## Features

- User registration and login, with separate user and administrator dashboards
- Flight search and management
- Passenger bookings, payment records, cancellations, and waiting lists
- Airport and aircraft management
- SQLite database stored in `airline.db`
- Excel flight schedule data in `flights_1year.xlsx`
- Optional PDF receipts and charts

## Requirements

- Python 3
- Tkinter (usually included with the standard Python installation on Windows)
- Packages listed in `requirements.txt`

## Setup on Windows

Open PowerShell in the project folder:

```powershell
cd "C:\path\to\Flight_Management-_System"
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

If PowerShell does not allow activating the virtual environment, you can skip activation and run its Python executable directly:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Run the application

From the project folder, with the virtual environment activated:

```powershell
python airline_system.py
```

Or without activating it:

```powershell
.\.venv\Scripts\python.exe airline_system.py
```

The application initializes the SQLite database when it starts. The database file is included in this repository, so the app will use its existing records.

## Administrator sign-in

For a newly initialized database, the seeded administrator account is:

- **Email:** `admin@airline.com`
- **Password:** `admin@123`

Change the default password before using the application with real or sensitive data. This is a local desktop project and is not configured for production security.

## Run tests

From the project folder:

```powershell
python test_assertions.py
python test_validations.py
```

## Project files

- `airline_system.py` - application and database initialization
- `airline.db` - SQLite database
- `flights_1year.xlsx` - flight schedule spreadsheet
- `requirements.txt` - Python package dependencies
- `test_assertions.py`, `test_validations.py` - validation tests
- `run_debug.py` - GUI debugging helper

The database is tracked in Git. Changes made to your local database are not reflected on GitHub until you commit and push them. Avoid storing real personal, payment, or other sensitive information in a publicly shared database.
