# sinpas-dynasty-financial-automation
A PHP-based Excel reporting automation tool developed for Sinpas Dynasty sales reporting, financial calculations, and daily performance tracking.

A custom-built PHP application developed to automate food and beverage sales reporting and revenue tracking workflows for **Dynasty Restaurant at Sinpaş**.

The application transforms repetitive Excel-based reporting operations into an automated workflow, processing sales data, calculating daily and cumulative revenue, and generating downloadable reports.

**Real-world application:** Developed for an actual business requirement and used in operational workflows for approximately **3 months**.

---

## Overview

Restaurant operations require continuous tracking of guest counts, meal consumption, sales revenue, and payment collections.

Manually processing this information through spreadsheets can be time-consuming and prone to calculation inconsistencies.

This project addresses these challenges through a lightweight PHP application that reads Excel files, processes operational data, performs financial calculations, and generates structured reports automatically.

The primary objective was to reduce manual reporting efforts and make restaurant performance data easier to track and analyze.

## Features

- **Excel Automation:** Upload and process `.xlsx` files directly through a web interface.
- **Daily Sales Reporting:** Calculate sales and operational metrics for a selected date.
- **Cumulative Reporting:** Generate overall totals across imported records.
- **Restaurant Revenue Tracking:** Separate revenue calculations for breakfast, dinner, and half-board services.
- **Guest Statistics:** Calculate adult and child guest counts.
- **Meal Consumption Tracking:** Calculate total meal quantities.
- **Payment Collection Tracking:** Process mobile and manual payment records.
- **Outstanding Balance Calculation:** Automatically calculate remaining collection balances.
- **Excel Export:** Generate downloadable Excel-compatible `.xls` reports.
- **Date-Based Filtering:** Select reporting dates without manually filtering spreadsheets.
- **Lightweight Architecture:** No Composer dependencies or third-party PHP libraries required.

## Reporting Modules

| Module | Calculated Metrics |
|---|---|
| Breakfast | Guest count, meal count, revenue |
| Dinner | Guest count, meal count, revenue |
| Half Board | Guest count, meal count, revenue |
| Total Revenue | Combined restaurant revenue |
| Payment Collections | Mobile and manual collections |
| Outstanding Balances | Remaining collection amounts |
| Daily Performance | Selected-day statistics |
| Overall Performance | Cumulative statistics |

## Technologies

- PHP 7.4+
- HTML5
- CSS3
- XML / SpreadsheetML
- ZipArchive
- SimpleXML
- PHP Sessions

## Technical Highlights

- Direct `.xlsx` parsing using PHP's built-in ZIP and XML extensions.
- Excel column reference conversion and cell value extraction.
- Shared string and inline string processing.
- Excel date serial number normalization.
- Locale-aware numerical value parsing.
- Automated aggregation of daily and cumulative financial data.
- XML-based Excel-compatible report generation.
- Session-based result storage for report downloads.

## Installation

### Requirements

- PHP 7.4 or newer
- ZipArchive extension
- SimpleXML extension
- Apache or Nginx web server

### Setup

1. Clone the repository:

   ```bash
   git clone https://github.com/YOUR_USERNAME/sinpas-dynasty-restaurant-reporting.git
   ```

2. Place the project in your PHP web server directory.
3. Ensure that `ZipArchive` and `SimpleXML` extensions are enabled.
4. Open the application through your local or hosted PHP server.
5. Upload an `.xlsx` sales report.
6. Select the desired reporting date.
7. Generate and review the calculated results.
8. Download the report as an Excel-compatible file.

## Real-World Application

Developed for **Dynasty Restaurant at Sinpaş**, this application addressed an actual operational reporting requirement.

The solution was used in a real business environment for approximately **three months**, supporting recurring food and beverage sales reporting operations.

Rather than being a simple coding exercise or experimental script, this project demonstrates the practical application of PHP in automating real business processes.

## Project Goals

- Automate restaurant sales reporting.
- Reduce repetitive manual Excel operations.
- Improve reporting consistency.
- Simplify daily revenue and guest tracking.
- Streamline financial reporting workflows.
- Provide a lightweight PHP solution without external dependencies.

## Developer

Developed independently by **Burak Ege Kocabay**, currently working at Sinpaş.

Identifying operational challenges and developing practical software solutions to improve everyday business workflows.

This project reflects my interest in software development, process automation, and using technology to solve real-world business problems.

By combining hands-on business experience with PHP development, I transformed a recurring manual reporting task into an automated reporting solution.

**Bridging business operations and software development.**

## Keywords

PHP Excel Automation, Restaurant Management, Restaurant Sales Reporting, Food and Beverage Reporting, F&B Revenue Tracking, PHP XLSX Parser, Excel Report Generator, Business Process Automation, Financial Reporting, Sinpaş, Dynasty Restaurant.

---

**Disclaimer:** Company-specific data and confidential records are not included.
