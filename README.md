# Events Budget Management System

A **Google Sheets + Google Apps Script** financial management system for managing event budgets, actual transactions, financial reporting, and event performance.

> **Note:** This repository is an anonymized version intended for demonstration and portfolio purposes. Organization-specific names, logos, confidential information, and real financial data have been removed or replaced with sample data.

---

## Overview

The **Events Budget Management System** provides a centralized workflow for managing the financial lifecycle of multiple events.

It combines **budget planning**, **actual transaction tracking**, **financial analysis**, and **dashboard reporting** in a single Google Sheets-based system.

The system is designed to reduce manual work and provide a consistent structure for event-level and national-level financial reporting.

---

## Key Features

- 📊 Financial dashboard
- 💰 Income and expense tracking
- 📋 Budget planning
- 🔄 Plan vs Fact analysis
- 📈 ROI calculation
- 🎯 Event effectiveness analysis
- 📅 Month and Year filtering
- 🎪 Multi-event management
- 🏦 Multiple account support
- 💱 Multi-currency support
- 🔁 Account transfer tracking
- 📊 Income and expense category analysis
- ⚙️ Automated event creation
- 🔄 Dashboard refresh automation
- 🔐 System sheet protection
- 🧩 Centralized master/reference data

---

## System Structure

The Google Sheets workbook consists of five main functional areas:

| Sheet | Purpose |
|---|---|
| **Dashboard** | National/event-level financial overview and performance reporting |
| **Create Event** | Creates and initializes new event budget structures |
| **Main Data** | Stores master reference data such as months, years, accounts, categories, events, and FX rates |
| **PLAN** | Stores the planned budget for each event |
| **FACT** | Records actual financial transactions |

---

## Architecture

The Apps Script project is divided into modular files:

```text
src/
├── Code.gs
├── Config.gs
├── CreateEvent.gs
├── Dashboard.gs
├── Fact.gs
├── MainData.gs
├── Plan.gs
├── Utils.gs
└── appsscript.json
```

### Script Responsibilities

| File | Responsibility |
|---|---|
| `Code.gs` | Main entry points, menus, and system-level actions |
| `Config.gs` | System configuration, constants, sheet geometry, formats, and reference values |
| `CreateEvent.gs` | Event creation workflow and event initialization |
| `Dashboard.gs` | Dashboard calculations, filtering, aggregation, and reporting |
| `Fact.gs` | Actual transaction management and FACT-sheet logic |
| `MainData.gs` | Master/reference data and event registry |
| `Plan.gs` | Event budget planning and PLAN-sheet logic |
| `Utils.gs` | Shared utility and helper functions |
| `appsscript.json` | Google Apps Script project configuration |

---

## Financial Metrics

### ROI

ROI measures the return generated relative to the actual amount spent.

```text
ROI = (Fact Income − Fact Expense) / Fact Expense × 100%
```

Example:

```text
Fact Income  = ₽1,000,000
Fact Expense = ₽800,000
Net Return   = ₽200,000

ROI = 25%
```

If actual expenses are zero, ROI is treated as undefined rather than displaying an infinite value.

---

### Effectiveness

Effectiveness evaluates event performance against the original budget by considering both:

- Income achievement
- Expense discipline

The system uses these two dimensions to provide a more balanced assessment of event performance rather than relying only on final balance.

---

### Plan vs Fact

The dashboard compares planned and actual financial results.

**Income variance:**

```text
Fact Income − Plan Income
```

A positive value means income exceeded the plan.

**Expense variance:**

```text
Plan Expense − Fact Expense
```

A positive value means spending was below the planned budget.

Transfers between accounts are treated separately and excluded from income and expense performance calculations.

---

## Filtering

The system supports filtering by:

- **Event**
- **Month**
- **Year**
- **Transaction Type**

FACT transactions are associated with a year based on the **transaction's own date**.

The dashboard's Event Overview intentionally compares **all events** while respecting the selected Month and Year filters.

---

## Multi-Currency Support

The system supports multiple currencies and converts foreign-currency transactions into the base reporting currency using configured FX rates.

The account's currency is associated with the account itself, reducing the need for users to manually enter account currency for every transaction.

---

## Screenshots

### Dashboard

![Dashboard](screenshots/Dashboard.png)

The dashboard provides a national-level financial overview, including KPIs, Plan vs Fact analysis, balances, category breakdowns, ROI, effectiveness, and event comparison.

### Create Event

![Create Event](screenshots/Create%20Event.png)

The event creation interface initializes the required structures for a new event.

### Main Data

![Main Data](screenshots/Main%20Data.png)

The Main Data sheet contains centralized reference values used throughout the system.

### PLAN

![PLAN](screenshots/PLAN%20Test%20Budget%20%7C%2028'1.png)

The PLAN sheet contains the planned income and expenses for an event.

### FACT

![FACT](screenshots/FACT%20Test%20Budget%20%7C%2028'1.png)

The FACT sheet records actual transactions and provides transaction-level financial data.

---

## Design Principles

The system follows several principles:

### Centralized Reference Data

Reference values such as accounts, currencies, categories, months, years, and events are maintained centrally.

### Modular Automation

Apps Script functionality is separated into modules so that individual system components can be maintained independently.

### Plan vs Actual

Budget planning and actual financial performance are maintained separately, allowing meaningful comparison.

### Event-Based Architecture

Each event has its own planning and actual transaction structures while remaining connected to the national dashboard.

### Management-Oriented Reporting

The dashboard focuses on metrics that help answer:

- How much did we earn?
- How much did we spend?
- What was the net result?
- Did we meet the budget?
- How efficient was the spending?
- How effective was the event?
- Which events performed best?

---

## Technology Stack

- **Google Sheets**
- **Google Apps Script**
- **JavaScript**
- **Google Workspace**
- **Git / GitHub**

---

## Project Structure

```text
events-budget-management-system/
│
├── README.md
│
├── docs/
│
├── screenshots/
│   ├── Create Event.png
│   ├── Dashboard.png
│   ├── FACT Test Budget | 28'1.png
│   ├── Main Data.png
│   └── PLAN Test Budget | 28'1.png
│
└── src/
    ├── Code.gs
    ├── Config.gs
    ├── CreateEvent.gs
    ├── Dashboard.gs
    ├── Fact.gs
    ├── MainData.gs
    ├── Plan.gs
    ├── Utils.gs
    └── appsscript.json
```

---

## Privacy & Confidentiality

This repository is intentionally **anonymized**.

It does not contain:

- Organization logos
- Organization names
- Real event financial data
- Personal financial information
- Bank account information
- Private credentials
- API keys
- Access tokens
- Confidential identifiers

Any data shown in screenshots or examples should be considered **sample/demo data**.

---

## Disclaimer

This project is presented as a **portfolio and technical demonstration** of Google Sheets and Google Apps Script development.

It should not be interpreted as a public representation of any specific organization, event, or financial operation.

---

## Author

**Mohamed Ellithy**

Software Engineering Student | Google Apps Script | JavaScript | Data & Financial Systems