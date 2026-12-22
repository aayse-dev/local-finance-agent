# Local Finance Agent

A local personal finance analysis system that combines Python-based financial calculations, an interactive Streamlit dashboard, and a local AI agent powered by AnythingLLM and Ollama.

The project helps users understand their financial situation, track expenses, manage savings goals, and analyze future financial commitments — while keeping personal financial data locally on their own computer.

## Features

### Financial Analysis
- Analyze actual income and expenses from transaction data.
- Evaluate recurring income and fixed expenses.
- Calculate monthly financial summaries.
- Categorize expenses and identify spending patterns.
- Calculate available amounts after recurring costs and planned expense reserves.

### Planned Expenses
- Track upcoming financial commitments.
- Calculate monthly reserves for future expenses.
- Estimate upcoming payment dates.
- Consider different payment intervals.
- Display planned payments across a configurable forecast period.

### Savings Goals
- Track individual savings goals.
- Calculate remaining amounts and progress.
- Evaluate required monthly contributions.
- Monitor savings goals and emergency fund progress.

### Financial Forecast
- Generate 3-, 6-, and 12-month financial scenarios.
- Consider historical financial performance.
- Include recurring costs and planned monthly reserves.
- Estimate future available amounts based on historical data.

### Interactive Dashboard
- Visualize important financial metrics.
- Display income, expenses, and available amounts.
- Explore spending by category.
- Monitor savings goals and their progress.
- View planned expenses and upcoming payments.
- Explore historical financial trends and forecasts.

### Local AI Agent
- Connect the Python finance engine to AnythingLLM.
- Ask questions about financial data using natural language.
- Retrieve calculated results through a custom plugin.
- Use a locally running language model through Ollama.
- Separate financial calculations from natural-language interaction.



## Screenshots

### Dashboard Overview

The main dashboard displays monthly income, expenses, recurring costs, and the available amount after planned reserves.

![Dashboard Overview](screenshots/dashboard-overview.png)

### Expense Analysis

Visualizes transaction expenses by category and compares fixed costs with variable expenses.

![Expense Analysis](screenshots/expense-analysis.png)

### Savings Goals

Displays individual savings goals, current balances, target amounts, and progress.

![Savings Goals](screenshots/savings-goals.png)

### Planned Expenses and Financial Forecast

Shows upcoming payments, monthly reserves, and financial forecasts.

![Planned Expenses and Financial Forecast](screenshots/planned-expenses-forecast.png)



## Technologies

| Technology | Purpose |
|---|---|
| Python | Financial calculations and data processing |
| Pandas | Data analysis and Excel processing |
| SQLite | Local financial history storage |
| Streamlit | Interactive dashboard |
| Plotly | Data visualization |
| JavaScript (Node.js) | AnythingLLM plugin |
| AnythingLLM | Local AI agent integration |
| Ollama | Local language model execution |
| Excel | Financial transaction and planning data |

## Project Structure

```text
local-finance-agent/
│
├── dashboard/
│   └── app.py
│
├── engine/
│   └── finance_engine.py
│
├── anythingllm-plugin/
│   ├── handler.js
│   └── plugin.json
│
├── data/
│   └── .gitkeep
│
├── screenshots/
│   └── .gitkeep
│
├── .gitignore
├── requirements.txt
└── README.md
```

## Installation and Setup

### Requirements

- Python 3.12 or a compatible later version
- Node.js
- AnythingLLM Desktop
- Ollama
- A locally running language model supported by Ollama

### 1. Clone the Repository

```bash
git clone https://github.com/aayse-dev/local-finance-agent.git
cd local-finance-agent
```

### 2. Create a Virtual Environment

```bash
python -m venv .venv
```

Activate the environment on Windows:

```powershell
.venv\Scripts\activate
```

On macOS or Linux:

```bash
source .venv/bin/activate
```

### 3. Install Python Dependencies

```bash
pip install -r requirements.txt
```

### 4. Prepare the Financial Data

Place your Excel workbook in the `data/` directory and name it:

```text
finances.xlsx
```

The workbook must contain the following worksheets:

- `Transactions`
- `Recurring Costs`
- `Planned Expenses`
- `Savings Goals`

The finance engine also supports the corresponding German worksheet names.

The worksheets contain the following types of information:

| Worksheet | Data |
|---|---|
| Transactions | Actual income and expenses, categories, amounts, and months |
| Recurring Costs | Recurring income and fixed expenses |
| Planned Expenses | Future payments, intervals, and payment dates |
| Savings Goals | Savings targets, current balances, and monthly contributions |

The workbook must follow the column structure expected by the finance engine.

The financial history database is stored locally in:

```text
data/finance_history.db
```

It is created and updated by the finance engine.

**Important:** Personal financial workbooks and databases are intentionally excluded from this repository. Do not upload personal financial information to GitHub.

### 5. Start the Dashboard

Run the following command from the project directory:

```bash
python -m streamlit run dashboard/app.py
```

The dashboard will be available at:

```text
http://localhost:8501
```

### 6. Configure Ollama

Install Ollama and download the language model used by the project:

```bash
ollama pull qwen2.5:1.5b
```

Make sure Ollama is running and the model is available locally.

### 7. Configure the AnythingLLM Agent

The `anythingllm-plugin/` directory contains the custom plugin that connects AnythingLLM to the Python finance engine.

Configure the custom plugin in AnythingLLM Desktop and select your locally running Ollama model.

Make sure Python is accessible through your system PATH.

For a custom Python installation, the interpreter can be configured using the `FINANCE_PYTHON` environment variable.

The plugin supports two data sources:

- `real` – Uses the