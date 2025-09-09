# Backend for SLA Remedy Dashboard

This directory will contain the Python backend (Flask or FastAPI) for processing uploaded Excel files and calculating SLA metrics.

## Setup

1. Create a virtual environment:
   ```bash
   python3 -m venv venv
   source venv/bin/activate
   ```
2. Install dependencies (to be added):
   ```bash
   pip install fastapi uvicorn pandas openpyxl
   ```
3. Add your API code in `main.py`.

## Running the server
```bash
uvicorn main:app --reload
```
