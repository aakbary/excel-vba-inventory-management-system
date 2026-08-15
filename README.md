# Excel VBA Inventory Management System

A macro-enabled inventory management system built in Microsoft Excel using VBA to automate inventory tracking, sales processing, validation, item splitting, and management reporting.

This project is a sanitized demonstration version of a system developed to support real-world inventory operations. All inventory records, vendor names, serial numbers, weights, and other business data included in this repository are fictional and are provided solely for demonstration purposes.

## Overview

The system manages inventory across multiple product categories while reducing repetitive manual work and maintaining consistent inventory records.

Rather than using Excel as a simple spreadsheet, the workbook uses VBA event-driven automation to handle inventory entry, sales, validation, specialized product workflows, worksheet protection, and management reporting.

The demo includes inventory categories such as:

- Mala
- Mangalsutra
- Necklace
- Rings
- Bracelets
- Pendants
- Chains
- Earrings
- Sets
- Pendant Sets
- Bangles
- Mix

## Key Features

### Automated Inventory Tracking

- Automatically records inventory input dates
- Automatically assigns and updates AVAILABLE/SOLD status
- Records sale dates when inventory is sold
- Calculates current inventory quantities and weights
- Maintains inventory records across multiple product categories

### Serial Number Validation

The system validates serial numbers to help prevent duplicate inventory records and maintain data integrity.

### Automated Sales Processing

When an item is marked as sold, VBA automatically handles applicable updates such as:

- Date sold
- Quantity sold
- Weight sold
- Remaining inventory
- Inventory status

### Set & Pendant Set Splitting

Sets and pendant sets can be sold as complete sets or as individual components.

When only part of a set is sold, the system can preserve the remaining component as inventory and generate the appropriate inventory record.

![Set and Pendant Set Splitting](screenshots/sets-and-pendentsets-splitting.png)

![Additional Set Splitting Example](screenshots/sets-and-pendentsets-splitting-2.png)

### Bangle Inventory Splitting

Bangle inventory supports multi-piece lots and partial sales.

The VBA logic tracks:

- Original number of pieces
- Original inventory weight
- Number of pieces sold
- Weight sold
- Remaining pieces
- Remaining inventory weight

This allows partial sales to be tracked while preserving accurate inventory quantities and weights.

![Bangle Splitting](screenshots/bangles-splitting.png)

### Mixed Inventory Processing

The Mix category supports specialized processing for different inventory types, including multi-piece inventory and anklet splitting.

For applicable inventory, the system can automatically create child inventory records for remaining pieces using generated serial-number suffixes.

![Mix Inventory Splitting](screenshots/mix-splitting.png)

## Inventory Example

The workbook provides structured inventory tables with automated fields for inventory status, dates, weights, serial numbers, and sales information.

![Inventory Example](screenshots/inventory_example.png)

## Management Dashboard

A VBA-powered management dashboard summarizes inventory activity across all supported categories.

The dashboard provides metrics including:

- Items added
- Weight added
- Items sold
- Weight sold
- Current inventory pieces
- Current inventory weight
- Monthly inventory activity
- Annual inventory activity

![Boss Dashboard](screenshots/Boss_dashboard.png)

## Historical Reporting

The system maintains historical reporting data for monthly and yearly inventory snapshots.

Historical records capture metrics such as:

- Reporting period
- Category
- Items added
- Weight added
- Items sold
- Weight sold
- Current pieces
- Current weight
- Snapshot creation time

This allows inventory activity to be reviewed across reporting periods rather than relying only on the workbook's current state.

## Worksheet Protection

The workbook includes VBA-based worksheet protection designed to reduce accidental modification of protected inventory information while still allowing authorized inventory workflows and macros to operate.

The system also contains time-based locking logic for key inventory fields.

For this public demonstration version, the worksheet password is:

`demo2026`

> This password is intentionally public and applies only to the sanitized demonstration workbook.

## Technologies Used

- Microsoft Excel
- Visual Basic for Applications (VBA)
- Excel formulas
- Excel event-driven macros
- Data validation
- Automated worksheet protection
- Inventory reporting and aggregation

## Project Structure

```text
excel-vba-inventory-management-system/
│
├── demo/
│   └── Jewelry_Inventory_Management_Demo.xlsm
│
├── screenshots/
│   ├── bangles-splitting.png
│   ├── Boss_dashboard.png
│   ├── inventory_example.png
│   ├── mix-splitting.png
│   ├── sets.png
│   ├── sets-and-pendentsets-splitting.png
│   └── sets-and-pendentsets-splitting-2.png
│
├── src/
│   └── vba/
│       ├── Bangles.cls
│       ├── BossDashboard.cls
│       ├── Mix.cls
│       ├── Module1.bas
│       ├── PendentSets.cls
│       ├── Sets.cls
│       └── ThisWorkbook.cls
│
└── README.md
```

## VBA Source Code

The VBA source has been exported from the workbook so the implementation can be reviewed directly without having to inspect the macro-enabled Excel file.

Key source files include:

- **Module1.bas** — shared inventory automation, validation, worksheet protection, reporting, and supporting functions
- **Sets.cls** — specialized set inventory processing
- **PendentSets.cls** — pendant set processing and splitting logic
- **Bangles.cls** — multi-piece bangle inventory and partial-sale logic
- **Mix.cls** — mixed inventory and specialized child-record processing
- **BossDashboard.cls** — management dashboard functionality
- **ThisWorkbook.cls** — workbook-level initialization and automation

## Running the Demo

1. Download `Jewelry_Inventory_Management_Demo.xlsm` from the `demo` folder.
2. Open the workbook using Microsoft Excel.
3. Enable macros if prompted.
4. Use the fictional inventory records to explore the different inventory categories.
5. Test inventory status changes, sales processing, and applicable splitting workflows.
6. Review the management dashboard and historical reporting functionality.

Because this project relies on VBA, Microsoft Excel is recommended for running the demo.

## Privacy & Demo Data

This repository does **not** contain the original production inventory data.

The public workbook was created specifically for portfolio demonstration purposes. Business inventory records were removed and replaced with fictional examples.

The following information shown in the demo is fictional:

- Vendor names
- Inventory serial numbers
- Product weights
- Quantities
- Sales records
- Historical inventory data

## Project Purpose

This project demonstrates the use of VBA and Excel automation to transform a manual inventory workflow into a structured inventory management system with automated validation, transaction processing, specialized inventory handling, and management reporting.
