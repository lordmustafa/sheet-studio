# Contributing to SheetStudio

Contributions, bug reports, and feature requests are welcome!

## Development Setup

```bash
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python -m unittest discover -s tests -v
python app.py --reload
```

## Guidelines
- Keep the UI accessible in both **Arabic (RTL)** and **English (LTR)** (`frontend/js/i18n.js`).
- Ensure any new backend endpoint in `backend/main.py` also has a corresponding browser-mode handler in `frontend/js/browser_engine.js` so Zero-Install Cloud Mode remains 100% functional.
- Run `python -m unittest discover -s tests -v` before opening a Pull Request.
