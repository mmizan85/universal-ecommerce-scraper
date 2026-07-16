# 🚀 Universal E-Commerce Product Scraper v1 (Enterprise-Grade)

[![Python Version](https://img.shields.io/badge/python-3.8%2B-blue.svg?style=flat-square)](https://www.python.org/)
[![Framework](https://img.shields.io/badge/framework-BeautifulSoup4%20%7C%20Pandas-orange.svg?style=flat-square)](https://pandas.pydata.org/)
[![License](https://img.shields.io/badge/license-MIT-green.svg?style=flat-square)](LICENSE)
[![Anti-Detection](https://img.shields.io/badge/Anti--Detection-Ready-brightgreen.svg?style=flat-square)](#-anti-detection--stealth-mechanisms)

An advanced, highly optimized, and robust Python-based web scraping pipeline designed for massive scale data extraction from major e-commerce platforms. Built on **Object-Oriented Programming (OOP)** principles, this tool features production-ready error handling, smart proxy rotation with graceful fallbacks, custom browser profile mimicking, and dynamic deep-scraping support[cite: 5].

---

## 📌 Table of Contents
- [✨ Key Features](#-key-features)
- [🛡️ Anti-Detection & Stealth Mechanisms](#️-anti-detection--stealth-mechanisms)
- [🏗️ System Architecture](#️-system-architecture)
- [📦 Core Data Model](#-core-data-model)
- [🛠️ Prerequisites & Installation](#️-prerequisites--installation)
- [🚀 Usage & Command Line Interface](#-usage--command-line-interface)
- [📊 Data Pipeline & Exporter](#-data-pipeline--exporter)
- [📝 Logging & Error Management](#-logging--error-management)
- [⚖️ Disclaimer](#️-disclaimer)

---

## ✨ Key Features

*   **Universal Scraping Capability:** Capable of harvesting search metrics and product attributes from any major online retail category (Electronics, Apparel, Books, etc.) up to $N$ targets[cite: 5].
*   **Deep-Scrape Engine (Dynamic Specs):** When enabled, visits individual product detail pages to dynamically harvest ALL specification key-value pairs, automatically deduplicating keys case-insensitively[cite: 5].
*   **Multi-Format Concurrent Data Export:** Generates clean, auto-fitted, and styled **Excel Worksheets**, clean **CSVs**, and localized relational **SQLite Databases**[cite: 5].
*   **Smart Proxy Harvesting & Rotation:** Automatically falls back to local execution if the proxy pool is unavailable, and can dynamically update fresh proxies from remote repositories[cite: 5].
*   **Polite Scraper Blueprint:** Implements intelligent, randomized exponential backoffs and politeness delays to minimize server footprint and comply with high-frequency scraping mitigation thresholds[cite: 5].

---

## 🛡️ Anti-Detection & Stealth Mechanisms

To maintain high availability and prevent premature IP throttling or CAPTCHA mitigation, the engine leverages:
1.  **Client-Hints & User-Agent Synchronization:** Randomly rotates complete browser profiles (including specific `Sec-Ch-Ua` headers) matching real-world browser fingerprints[cite: 5].
2.  **Referer Mimicking:** Automatically constructs programmatic paths and maps navigation workflows to simulate legitimate consumer behavior[cite: 5].
3.  **Algorithmic Block Signatures:** Scans response data footprints for structural bot-detection signatures (`validatecaptcha`, `/errors/`, structural keywords), triggering instant fail-safes and backoffs[cite: 5].

---

## 🏗️ System Architecture

The project is segregated into modular components separating network, orchestration, parsing, and serialization layers:


```

[Target E-Commerce] <---> [BrowserProfileManager / ProxyManager]
│
▼
[AmazonScraperPipeline]
│
┌───────────────────┴───────────────────┐
▼                                       ▼
[Listing Search Page]                   [Product Detail Pages]
│                                       │
▼ (DataProcessor)                       ▼ (DetailParser)
Base Attributes                         Key-Value Specifications
│                                       │
└───────────────────┬───────────────────┘
▼
[DataExporter]
┌───────────────────┼───────────────────┐
▼                   ▼                   ▼
Styled Excel             CSV            SQLite Table

```

---

## 📦 Core Data Model

Every single captured item is systematically validated and mapped into a structured `Product` schema containing:

| Attribute Name | Data Type | Extraction Scope | Description |
| :--- | :--- | :--- | :--- |
| `asin` | `String` | Listing Page | Unique Identifier (Standard ID)[cite: 5] |
| `brand` | `String` | Computed (Title) | Algorithmic brand extraction[cite: 5] |
| `cleaned_title` | `String` | Listing Page | Title stripped of marketing fluff & tracking noise[cite: 5] |
| `price_usd` | `Float` | Listing Page | Current active purchasing price[cite: 5] |
| `list_price_usd` | `Float` | Listing Page | Original MSRP / Manufacturer Strike price[cite: 5] |
| `discount_percentage` | `Float` | Computed | Programmatically calculated savings margin[cite: 5] |
| `rating` | `Float` | Listing Page | Normalized customer review rating out of $5.0$[cite: 5] |
| `reviews_count` | `Integer` | Listing Page | Count of unique verified purchases reviewing[cite: 5] |
| `popularity_tier` | `String` | Computed | Metric separating High/Moderate demand categories[cite: 5] |
| `is_prime` / `bestseller_badge`| `Boolean` | Listing Page | Premium badges and search recognition states[cite: 5] |
| `detail_specs` | `Dictionary` | Deep Scrape Page | Unlimited dynamic attributes harvested from the subpage[cite: 5] |

---

## 🛠️ Prerequisites & Installation

### 1. Clone the Repository
```bash
git clone https://github.com/mmizan85/universal-ecommerce-scraper.git

cd universal-ecommerce-scraper
```

### 2. Set Up a Virtual Environment (Recommended)

```bash
python3 -m venv venv  # On Linux
source venv/bin/activate  

python -m venv venv
venv\Scripts\activate  # On Windows
```

### 3. Install Required Dependencies

The scraper relies heavily on `pandas` for structural optimization, `openpyxl` for high-end spreadsheet style manipulation, and `beautifulsoup4` paired with `lxml` for blindingly fast DOM parsing.

```bash
pip install -r requirements.txt
```

*(Alternatively: `pip install requests beautifulsoup4 lxml pandas openpyxl tqdm`)*
---

## 🚀 Usage & Command Line Interface

The scraper features an intuitive CLI built using Python's `argparse` engine.

### Standard Search Scraping

Extract base catalog attributes for a specific target index:

```bash
python amazon_scraper.py --category "Gaming Laptop" --target-count 50
```

### Advanced Deep Scraping (Dynamic Spec Harvesting)

Crawl deep inside every item's specific URL matrix to pull advanced multi-attribute technical data sheets:

```bash
python amazon_script.py --category "Mechanical Keyboard" --target-count 20 --deep-scrape

```

### CLI Parameter Overview

* `--category`, `-c` : Define search queries explicitly (e.g., `"Headphones"`).


* `--target-count`, `-n` : Cap out final unique output records (Default: `100`).


* `--output-dir`, `-o` : Specify serialization storage location (Default: `output`).


* `--deep-scrape` : Flag activating low-level subpage technical specifications harvesting.

---

## 📊 Data Pipeline & Exporter

### 🟢 Styled Excel Generation

The spreadsheet output module bypasses standard plain text writing, injecting clear enterprise visual design elements:

* **Theme Integration:** Header lines are generated with a curated Solid Light-Blue (`#ADD8E6`) palette paired with customized bold text styling.


* **Auto-Fit Width Geometry:** Computes text lengths continuously to self-adjust columns dynamically, enforcing a safe structural ceiling of $60$ width maximums.


* **Grid Lock Matrix:** Freezes structural row panes (`A2`) automatically so you never lose visibility of tracking indexes while scrolling.

### 🔵 SQLite Relational Export

* For standard scraping runs, database engine matrices map primitive indicators straight into highly indexed localized tables (`scraped_data`).


* Note: SQLite structural exports bypass deep-scraping tasks dynamically to prioritize schema structural stability against arbitrary/volatile custom product specification columns.

---

## 📝 Logging & Error Management

No more silent failures. The script deploys an internal structured production-ready logger using a `RotatingFileHandler` system:

* Logs are concurrently mirrored onto the active stdout terminal (enriched with telemetry progress bars via `tqdm`) and committed to a local tracking file `amazon_scraper.log`.

* Automated thresholds cycle the local log tracking files out safely whenever they hit maximum allocations ($5\text{ MB}$ sizes), retaining a historical catalog depth of up to 3 backup versions.

---

## ⚖️ Disclaimer

This software asset is engineered solely as an academic sandbox prototype testing data-extraction concepts, network request automation, and algorithmic data normalization pipeline processes. The author assumes no legal liability or structural compliance warranty for access operations violating target service boundaries or localized usage policies. Maintain ethical delay patterns and utilize verified, officially supported enterprise REST data APIs whenever processing production workloads.
