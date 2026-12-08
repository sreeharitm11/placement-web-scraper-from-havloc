# Campus Placement Intelligence & Analytics Pipeline (Batch 2027)

> **Institution:** Amrita School of Engineering (ASE), Bengaluru  
> **Target Batch:** B.Tech Class of 2027  
> **Target Departments:** Computer Science and Engineering (CSE), CSE - Artificial Intelligence (AIE), AI & Data Science (AID)  

---

## Architecture Overview

```mermaid
flowchart TD
    subgraph S1["Stage 1: Portal Ingestion & Web Scraping"]
        A1["login_helper.py / stage1_portal_scraper.py"] -->|Playwright + Session Persistence| B1["chrome_profile/"]
        B1 -->|Authenticated Session| C1["Haveloc Placement Portal"]
        C1 -->|Job Cards & Deadlines| D1["placement_jobs.csv / .xlsx"]
        C1 -->|JD Downloads| E1["jd_files/ (101 JDs: PDF, DOCX, TXT)"]
        C1 -->|Offer Snapshots| F1["oct7_export_*.xlsx (All, Unique, Unplaced)"]
    end

    subgraph S2["Stage 2: Master Placement Processing"]
        F1 & D1 --> G2["stage2_build_master.py"]
        G2 -->|Multi-offer detection & tier classification| H2["Placement_Master_Report_2027.xlsx (7 Sheets)"]
    end

    subgraph S3["Stage 3: Readiness Survey Reconciliation"]
        I3["Monthly Student Placement Readiness Form (Responses).xlsx"] & H2 --> J3["stage3_survey_reconciler.py"]
        J3 -->|Student Audit & Attrition Diagnostics| K3["placement_survey_vs_master_comparison.xlsx (4 Sheets)"]
    end

    subgraph S4["Stage 4: Visual Analytics Dashboard"]
        H2 & K3 --> L4["stage4_visualizer.py"]
        L4 -->|Matplotlib High-Res Canvas| M4["placement_analytics_dashboard.png"]
    end
```

---

## Pipeline Components

### 1. Zero-Dependency Core Engine (`pipeline/utils/`)
- `openxml_helper.py`: Native Python standard library (`zipfile`, `xml.etree.ElementTree`) OpenXML reader and writer. Enables multi-sheet Excel generation and reading without requiring `openpyxl` or `pandas`.
- `normalizer.py`: Standardizes roll numbers (e.g. `BL.EN.U4CSE23...`), canonicalizes department branches, and parses CTC/salary figures.

### 2. Stage 1: Haveloc Portal Scraper (`pipeline/stage1_portal_scraper.py`)
- Launches a Chromium session with persistent user data (`chrome_profile/`).
- Scrapes the 2027 batch filtered dashboard: `https://placements.haveloc.com/jobs`.
- Extracts active drive metadata (Company, Package, Stipend, Deadlines, Eligibility) into `placement_jobs.csv`.
- Downloads attached Job Descriptions into `jd_files/`.

### 3. Stage 2: Master Aggregator (`pipeline/stage2_build_master.py`)
- Ingests the latest portal exports (`oct7_export_*.xlsx`).
- Synthesizes 7 comprehensive sheets in `Placement_Master_Report_2027.xlsx`:
  1. `Placement_Summary`: Cohort headcounts, placement percentage (17.83%), offers, and drive counts.
  2. `Hiring_Funnel_Analytics`: Attrition metrics for 24 completed drives (Screening -> OA -> Tech -> HR -> Offers).
  3. `Multi_Offer_Students`: 7 dual-offer candidates classified into Marquee, Dream, Core, and IT Services.
  4. `Placement_Drives_2027`: 40 campus drives with packages and deadlines.
  5. `Unique_Offers`: 70 placed students roster with primary recruiter and CTC.
  6. `All_Offers`: 77 total offers released.
  7. `Unplaced_Students`: 319 unplaced candidates actively participating.

### 4. Stage 3: Survey vs. Master Reconciliation (`pipeline/stage3_survey_reconciler.py`)
- Ingests student responses from `Monthly Student Placement Information & Readiness Form (Responses) (1).xlsx`.
- Generates `placement_survey_vs_master_comparison.xlsx`:
  1. `Summary_Comparison`: Cohort scale, average CGPA (8.58 placed vs 7.84 unplaced), and arrears analysis.
  2. `Student_Reconciliation`: Discrepancy tracking (e.g., *Survey Lag* where students marked unplaced are officially placed on Haveloc).
  3. `Funnel_Bottlenecks_Analysis`: Qualitative assessment hurdles (OA time management, dynamic programming, interview anxiety).
  4. `Placement_Cell_Roadmap`: Operational action plan (P0, P1, P2 priorities).

### 5. Stage 4: Visual Dashboard Generator (`pipeline/stage4_visualizer.py`)
- Plots multi-panel infographic dashboard using `matplotlib`.
- Saves to `placement_analytics_dashboard.png`.

---

## Execution Guide

### Master Pipeline Orchestrator

```bash
# Run complete end-to-end pipeline (offline / dry-run with cached data)
python3 run_pipeline.py --dry-run

# Run specific stage
python3 run_pipeline.py --stage master
python3 run_pipeline.py --stage reconcile
python3 run_pipeline.py --stage visualize

# Run live portal scraper (requires Playwright & network)
python3 run_pipeline.py --stage scrape
```
