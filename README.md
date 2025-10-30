# Royal Family Report Auto Generator

Automates monthly/YTD Royal Family Society reports:
- Reads transactions, members, attendance, and MMF interest (Excel)
- Allocates interest by cumulative balances
- Exports Word (.docx) and Web (.html)

## Quick start
```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py --year 2025 --through 2025-10
