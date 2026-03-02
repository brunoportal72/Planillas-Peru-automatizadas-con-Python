# Automated Payroll System - Peru 🇵🇪

Python-based payroll automation system designed for the Peruvian regulatory framework.

This project calculates monthly payroll for 100 employees from a structured database and automatically generates:

- Payroll summary
- Individual payslips
- Accounting journal entry (Debe = Haber validated)

---

## 🚀 What This System Does

From a structured employee database, the script calculates:

- AFP (11.61%) or ONP (13%) based on pension regime
- 5th Category Income Tax using SUNAT progressive scale (8%, 14%, 17%, 20%, 30%)
- 7 UIT annual deduction
- Proportional CTS and Gratification based on exact hire date
- ESSALUD (9%)
- Vacations (8.33%)
- Total employer cost

All tax logic is centralized around the current UIT value (5500), allowing easy regulatory updates.

---

## 📊 Output

The system generates a formatted Excel file with three sheets:

1. Payroll summary with PCGE accounts and dynamic totals  
2. 100 individual payslips in structured blocks  
3. Accounting journal entry with automatic balance validation  

---

## 🛠 Technologies Used

- Python
- pandas (data transformation)
- openpyxl (Excel generation and formatting)
- datetime (proportional date calculations)
- pathlib (cross-system compatibility)

---

## ▶ How to Run

1. Install dependencies:pip install -r requirements.txt
2. Run the main script:python EjercicioPlanillas001.py
3. 3. The Excel payroll file will be generated automatically.

---

## 📌 Technical Focus

This project was built with emphasis on:

- Tax accuracy under Peruvian regulation
- Clean data validation and normalization
- Reproducible financial logic
- Automation of accounting entries
- Structured and scalable design

---

## ⚠ Notes

- Data used in this repository is simulated.
- This project is for portfolio and educational purposes.

---

## 👤 Author

Finance & Python Automation  
Focused on financial process optimization and accounting automation.
