#!/usr/bin/env python3
"""
Campus Placement Intelligence & Analytics Pipeline Orchestrator.
Automates end-to-end extraction, normalization, reconciliation, and reporting.

Usage:
  python3 run_pipeline.py                  # Run complete pipeline (Stages 1 to 4)
  python3 run_pipeline.py --stage master   # Run only master report generation
  python3 run_pipeline.py --stage reconcile # Run survey reconciliation
  python3 run_pipeline.py --dry-run        # Run with cached offline data
"""

import os
import sys
import argparse
import time

from pipeline.stage1_portal_scraper import run_scraper
from pipeline.stage2_build_master import run_build_master
from pipeline.stage3_survey_reconciler import run_reconcile
from pipeline.stage4_visualizer import run_visualizer

def main():
    parser = argparse.ArgumentParser(
        description="Amrita ASE Bengaluru - Campus Placement Analytics Pipeline"
    )
    parser.add_argument(
        "--stage",
        choices=["all", "scrape", "master", "reconcile", "visualize"],
        default="all",
        help="Specify pipeline stage to execute (default: all)"
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run Playwright browser scraper in headless mode"
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Execute pipeline using existing cached snapshots (offline mode)"
    )

    args = parser.parse_args()

    print("=" * 70)
    print("  CAMPUS PLACEMENT INTELLIGENCE & ANALYTICS PIPELINE")
    print("  Amrita School of Engineering, Bengaluru • B.Tech Batch 2027")
    print("=" * 70)
    start_time = time.time()

    # Stage 1: Ingestion / Scraper
    if args.stage in ["all", "scrape"]:
        print("\n>>> [STAGE 1/4] Haveloc Portal Scraper & JD Harvester")
        try:
            run_scraper(headless=args.headless, dry_run=args.dry_run)
        except Exception as e:
            print(f"[Stage 1 Error] {e}")
            if args.stage != "all":
                sys.exit(1)

    # Stage 2: Master Aggregation
    if args.stage in ["all", "master"]:
        print("\n>>> [STAGE 2/4] Master Report & Funnel Analytics Engine")
        try:
            run_build_master()
        except Exception as e:
            print(f"[Stage 2 Error] {e}")
            sys.exit(1)

    # Stage 3: Survey vs Master Reconciliation
    if args.stage in ["all", "reconcile"]:
        print("\n>>> [STAGE 3/4] Student Readiness Survey Reconciliation")
        try:
            run_reconcile()
        except Exception as e:
            print(f"[Stage 3 Error] {e}")
            sys.exit(1)

    # Stage 4: Visual Dashboard
    if args.stage in ["all", "visualize"]:
        print("\n>>> [STAGE 4/4] Analytics Dashboard Visualizer")
        try:
            run_visualizer()
        except Exception as e:
            print(f"[Stage 4 Error] {e}")

    elapsed = time.time() - start_time
    print("\n" + "=" * 70)
    print(f"  PIPELINE EXECUTION COMPLETED ({elapsed:.2f}s)")
    print("=" * 70)

if __name__ == "__main__":
    main()
