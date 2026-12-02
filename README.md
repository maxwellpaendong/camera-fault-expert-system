# Digital Camera Fault Diagnosis Expert System

Rule-based expert system for the **Artificial Intelligence** course (Universitas Udayana). It asks yes/no questions about symptoms and diagnoses the most likely fault in a digital camera using **forward chaining**.

## Features
- **Consultation mode:** answer each question with `y` (yes) or `t` (no) to get a diagnosis.
- **Testing mode:** runs every test case in the knowledge base and writes the results back to Excel.
- Knowledge base in Excel: symptoms, faults, rules, decision matrix and test cases.

## Files
| File | Description |
|---|---|
| `sistem_pakar_kamera.py` | Expert system program |
| `basis_pengetahuan_kamera.xlsx` | Knowledge base |
| `report.pdf` | Project report (Indonesian) |

## How to run
```bash
pip install openpyxl
python sistem_pakar_kamera.py        # consultation mode
python sistem_pakar_kamera.py --uji  # testing mode (close the Excel file first)
```

**Tech:** Python, openpyxl
