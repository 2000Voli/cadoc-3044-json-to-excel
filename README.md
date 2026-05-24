# CADOC 3044 JSON to Excel Analyzer

![Python](https://img.shields.io/badge/Python-3.11-blue)
![JSON](https://img.shields.io/badge/JSON-Batch%20Reader-yellow)
![Excel](https://img.shields.io/badge/Excel-Output-green)
![pandas](https://img.shields.io/badge/pandas-Data%20Analysis-purple)
![RegTech](https://img.shields.io/badge/RegTech-Financial%20Data-red)
![Status](https://img.shields.io/badge/Status-Active-success)

Python tool for batch reading CADOC 3044 JSON files and exporting analytical Excel reports.

---

# Overview

This project reads CADOC 3044 JSON files in batch and transforms hierarchical regulatory data into analytical Excel tables.

The solution extracts remittance information, operations and movements, supporting data analysis, reconciliation and validation workflows.

---

# Problem Solved

CADOC 3044 JSON files contain hierarchical information that is not easy to analyze directly.

This automation converts JSON files into structured Excel outputs, enabling operational review, reconciliation and data quality checks.

---

# Main Features

- Batch JSON file reading
- Encoding detection
- JSON sanitization
- Support for standard JSON and JSON Lines
- Remittance extraction
- Operation extraction
- Movement extraction
- Excel export
- Error report generation
- Automatic sheet splitting for large datasets

---

# Technical Stack

- Python
- pandas
- openpyxl
- chardet
- JSON processing
- Excel reporting
- Regulatory data analysis
- Financial data quality

---

# Project Structure

```text
cadoc-3044-json-to-excel/
│
├── README.md
├── requirements.txt
├── .gitignore
│
├── src/
│   └── json_3044_to_excel.py
│
├── docs/
├── samples/
└── outputs/
```

---

# Operational Impact

This project supports analytical review of CADOC 3044 JSON files by converting semi-structured regulatory data into Excel outputs.

It improves visibility over submitted data and supports reconciliation workflows.

---

# Security & Privacy

This repository does not contain real JSON files, customer information, IPOCs, contracts, CNPJs or sensitive regulatory data.

All examples must be anonymized before publication.

---

# Future Improvements

- Add CLI parameters
- Add anonymized JSON samples
- Add validation dashboard
- Add automated tests
- Add support for additional event types
- Add structured logging