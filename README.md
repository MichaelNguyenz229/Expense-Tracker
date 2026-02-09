# 📊 Automated Document Intelligence Pipeline (MET)
**A serverless JavaScript application for multi-modal data extraction from unstructured financial documents.**

---

## 🚀 Overview
This project automates the transition from raw, unstructured PDF bank statements to structured financial data within Google Workspace. It utilizes **Google Apps Script** as a serverless backend and is currently being upgraded to leverage **Gemini 1.5 Flash** for universal document parsing.

### Key Features
* **OCR Ingestion:** Automated ingestion of PDFs from Google Drive.
* **Universal Parsing (In-Progress):** Transitioning from rule-based Wells Fargo logic to LLM-powered "Zero-Shot" extraction for any bank format.
* **Data Validation:** Logic to clean, categorize, and verify transaction integrity before database entry.
* **Human-in-the-Loop (HITL):** Custom UI alerts for low-confidence data points.

---

## 🛠 Tech Stack
* **Language:** JavaScript (ES6+)
* **Environment:** Google Apps Script / Node.js
* **Tools:** `clasp` (CLI for Apps Script), VS Code, Git
* **AI/Vision:** Google Cloud Vision / Gemini 1.5 Flash (API Integration)

---

## 📂 Architecture
The system follows a classic three-tier architecture:
1.  **Storage:** Google Drive (Blob storage for PDFs).
2.  **Compute:** Google Apps Script (Serverless execution).
3.  **Database:** Google Sheets (Structured data warehouse).



---

## 🛠 Setup & Installation
This project uses **clasp** for local development.

1. **Clone the repo:**
   ```bash
   git clone [https://github.com/YOUR_USERNAME/Expense-Tracker.git](https://github.com/YOUR_USERNAME/monthly-expense-tracker.git)
   cd monthly-expense-tracker

2. **Install dependencies**
    npm install


3. **Link to your Script:**
    clasp login
    clasp clone "YOUR_SCRIPT_ID"
