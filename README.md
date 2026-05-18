# 🟩 Excel Agent — AI-Powered Excel Analyst for Windows

<div align="center">

![Excel Agent Banner](https://img.shields.io/badge/Excel%20Agent-AI%20Powered-1D6F42?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Python](https://img.shields.io/badge/Python-3.8%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Platform](https://img.shields.io/badge/Platform-Windows%2010%2F11-0078D6?style=for-the-badge&logo=windows&logoColor=white)
![Powered by Claude](https://img.shields.io/badge/AI-Anthropic%20Claude-D97706?style=for-the-badge&logo=anthropic&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green?style=for-the-badge)

**Upload any Excel file → Describe what you want → Download the result.**  
No coding. No formulas to memorize. Just plain English.

[🚀 Get Started](#installation) · [📖 Full Guide](#usage) · [💡 Examples](#example-commands) · [🐛 Issues](https://github.com/rahulmsingh337/excel_automation/issues)

</div>

---

## ✨ What is Excel Agent?

Excel Agent is a **Windows desktop application** that brings the power of AI directly into your Excel workflow. Instead of manually writing formulas, cleaning data, or restructuring spreadsheets — you just describe what you want in plain English and the agent does it.

```
You:    "Remove duplicate rows and sort by Revenue, highest first"
Agent:  ✅ Done. Removed 14 duplicates. Sorted 1,833 rows by Revenue descending.
        → Download your modified file
```

---

## 🎯 Key Features

| Feature | Details |
|---|---|
| 📂 **Upload any file** | `.xlsx`, `.xls`, `.csv` — all supported |
| 💬 **Plain English instructions** | No coding or formula knowledge needed |
| ⚡ **Instant processing** | AI generates & runs Python code on your file |
| 💾 **Download modified file** | Fully Excel-compatible output |
| 🔒 **Your data stays local** | File never leaves your PC — only your text instruction is sent to AI |
| 🖱️ **One-click setup** | `SETUP.bat` installs everything automatically |

---

## 🖥️ Screenshots

<div align="center">

### Main Interface
```
┌─────────────────────────────────────────────────────────────────┐
│  ⬛ Excel Agent          AI-powered Excel analyst for Windows    │
├──────────────────────────────────────────────────────────────────┤
│  Anthropic API Key: [sk-ant-api03-•••••••••••]  [Save Key] ✓   │
├────────────────┬────────────────────────────────────────────────┤
│  FILE          │  Chat & Output                                  │
│                │                                                 │
│  📂 Upload     │  Agent: File loaded: sales_data.xlsx           │
│     Excel/CSV  │         What would you like to do with it?     │
│                │                                                 │
│  ✅ sales.xlsx │  You: Remove duplicate rows                    │
│     24.3 KB    │                                                 │
│                │  Agent: ✅ Removed 14 duplicates.              │
│  💾 Download   │         1,847 → 1,833 rows remaining.          │
│     Result     │         Click Download Result to save.         │
│                │                                                 │
│  QUICK TASKS   │  > Type your instruction here...    [Send ▶]  │
│  ➕ Add totals │                                                 │
│  🔁 Remove dup │                                                 │
│  📊 % change   │                                                 │
│  ✨ Clean data │                                                 │
└────────────────┴────────────────────────────────────────────────┘
```

</div>

---

## 🚀 Installation

### Prerequisites

| Requirement | Download |
|---|---|
| Windows 10 or 11 | Already on your PC |
| Python 3.8+ | [python.org/downloads](https://python.org/downloads) ⚠️ Tick "Add Python to PATH" |
| Anthropic API Key | [console.anthropic.com](https://console.anthropic.com) |

### Setup (One time — takes ~3 minutes)

```bash
# 1. Clone this repo
git clone https://github.com/rahulmsingh337/excel_automation.git
cd excel_automation

# 2. Double-click SETUP.bat
#    It installs dependencies and creates a Desktop shortcut automatically
```

**Or manually:**
```bash
pip install pandas openpyxl xlrd
python excel_agent.py
```

### Getting your Anthropic API Key

1. Go to [console.anthropic.com](https://console.anthropic.com)
2. Sign up (free) → click **API Keys** in the sidebar
3. Click **Create Key** → copy the key (`sk-ant-api03-...`)
4. Paste it into the app's top bar → click **Save Key**

> 💡 **Cost:** Typically < $1/month for normal use. New accounts get free credits.

---

## 📖 Usage

1. **Launch** — double-click `Excel Agent` shortcut on your Desktop
2. **Upload** — click `📂 Upload Excel / CSV` → select your file
3. **Instruct** — type what you want done → press `Enter`
4. **Download** — click `💾 Download Result` when ready

---

## 💡 Example Commands

### 🧹 Data Cleaning
```
"Remove all duplicate rows"
"Trim whitespace and fix capitalisation in all columns"
"Delete rows where Revenue is 0 or empty"
"Split the Full Name column into First Name and Last Name"
"Convert the Date column from DD/MM/YYYY to YYYY-MM-DD"
```

### 📊 Formulas & Calculations
```
"Add a running total column next to Sales"
"Add a SUMIF column totalling Revenue by Region"
"Calculate % change between column B and column C"
"Flag rows: >10000 is High, >5000 is Medium, else Low"
"Add VLOOKUP to match Employee ID from Sheet2"
```

### 🔽 Sorting & Filtering
```
"Sort by Revenue descending, then by Name ascending"
"Keep only rows where Region = North"
"Show top 20 rows by Sales"
"Remove rows where Status = Cancelled"
```

### 🎨 Formatting
```
"Bold the header row, green background, white text"
"Format the Revenue column as Indian Rupees"
"Highlight cells where Profit is negative — red background"
"Auto-fit all column widths"
"Freeze the top row"
```

### 📋 Analysis & Reports
```
"Create a Summary sheet with totals grouped by Region"
"Add stats row: count, sum, average, min, max"
"Show top 10 customers by Revenue in a new sheet"
"Calculate month-by-month totals from the Date column"
```

---

## 🏗️ Project Structure

```
excel_automation/
│
├── excel_agent.py          # Main desktop app (Python + Tkinter)
├── SETUP.bat               # One-click Windows installer
├── Launch Excel Agent.bat  # Daily launcher shortcut
├── requirements.txt        # Python dependencies
├── README.md               # This file
└── docs/
    └── Excel_Agent_Complete_Guide.docx   # Full user guide (30+ pages)
```

---

## 🛠️ How it Works

```
User uploads .xlsx/.csv
        │
        ▼
User types instruction in plain English
        │
        ▼
App sends instruction → Anthropic Claude API
        │
        ▼
Claude generates Python code (pandas + openpyxl)
        │
        ▼
Code runs locally on user's PC
        │
        ▼
Modified file saved → user downloads it
```

**Tech stack:**
- `Python 3.8+` — runtime
- `Tkinter` — desktop GUI (built into Python, no install needed)
- `pandas` — data manipulation
- `openpyxl` — Excel read/write
- `Anthropic Claude API` — AI code generation

---

## 📦 Dependencies

```txt
pandas>=1.5.0
openpyxl>=3.0.0
xlrd>=2.0.0
```

Install with:
```bash
pip install -r requirements.txt
```

---

## ❓ FAQ

**Is my data safe?**
Your Excel file never leaves your computer. Only your text instruction is sent to Anthropic's API to generate code. The file processing happens entirely locally.

**What does it cost?**
Python and this app are free. Anthropic charges ~$0.001–$0.01 per instruction. Normal use (20–30 tasks/day) costs under $1/month.

**Does it work with large files?**
Yes. Files up to 50MB work well. For 100MB+ files, process in smaller batches.

**Can it handle multiple sheets?**
Yes — specify the sheet name: `"From Sheet2, total Revenue grouped by Category from Sheet1"`

**My original file is safe?**
Always. The app writes changes to `originalname_modified.xlsx` — your source file is never touched.

---

## 🗺️ Roadmap

- [x] Core Excel manipulation engine
- [x] Windows desktop GUI
- [x] Quick task shortcuts
- [x] Multi-step conversation support
- [ ] Batch file processing (multiple files at once)
- [ ] Chart/graph generation
- [ ] Google Sheets integration
- [ ] Mac/Linux support
- [ ] Scheduled automation (run tasks on a schedule)

---

## 🤝 Contributing

Contributions are welcome! Please:

1. Fork the repo
2. Create a feature branch: `git checkout -b feature/your-feature`
3. Commit changes: `git commit -m 'Add your feature'`
4. Push: `git push origin feature/your-feature`
5. Open a Pull Request

---

## 📄 License

MIT License — free to use, modify, and distribute.

---

## 👤 Author

**Rahul Singh**
- GitHub: [@rahulmsingh337](https://github.com/rahulmsingh337)

---

<div align="center">

**If this project helped you, please ⭐ star the repo!**

Built with ❤️ using Python + Anthropic Claude

</div>
