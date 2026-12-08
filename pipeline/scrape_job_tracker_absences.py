"""
Async parallel scraper for individual student Job Tracker absenteeism & round attendance.
Visits https://placements.haveloc.com/students/{id}/{uuid}/job-tracker
for all 325 Enrolled & Eligible B.Tech 2027 students using 6 concurrent tabs.
Saves results to dec3_job_tracker_absences.json.
"""

import os
import json
import time
import asyncio
import argparse
from playwright.async_api import async_playwright

WORKSPACE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_STATS = os.path.join(WORKSPACE_DIR, "dec3_student_stats.json")
DEFAULT_UUIDS = os.path.join(WORKSPACE_DIR, "dec3_student_uuids.json")
DEFAULT_OUTPUT = os.path.join(WORKSPACE_DIR, "dec3_job_tracker_absences.json")
USER_DATA_DIR = os.path.join(WORKSPACE_DIR, "chrome_profile")

CONCURRENCY = 6


async def scrape_one_student(page, roll, info):
    url = f"https://placements.haveloc.com/students/{info['id']}/{info['uuid']}/job-tracker"
    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=20000)
        # Wait for Table button or "No applications found"
        try:
            await page.wait_for_selector("button:has-text('Table'), text='No applications found'", timeout=8000)
        except Exception:
            await page.wait_for_timeout(2000)

        tbl_btn = page.locator("button:has-text('Table')").first
        if await tbl_btn.count() > 0:
            await tbl_btn.click()
            try:
                await page.wait_for_selector("tbody tr", timeout=4000)
            except Exception:
                await page.wait_for_timeout(1000)

        rows = await page.eval_on_selector_all(
            "tbody tr",
            """els => els.map(tr => Array.from(tr.querySelectorAll('td')).map(td => td.innerText.trim()))"""
        )

        absent_details = []
        attended_rounds = 0
        skipped_rounds = 0
        for r in rows:
            if not r:
                continue
            lines = [ln.strip() for ln in r[0].split("\n") if ln.strip()]
            comp = lines[1] if len(lines) > 1 else (lines[0] if lines else "Unknown")
            for c_idx, cell in enumerate(r[3:], 1):
                low = cell.lower()
                if "absent" in low:
                    absent_details.append(f"{comp} (R{c_idx})")
                if "attended" in low:
                    attended_rounds += 1
                if "skipped" in low:
                    skipped_rounds += 1

        return roll, {
            "jt_apps": len(rows),
            "attended_rounds": attended_rounds,
            "absent_count": len(absent_details),
            "skipped_count": skipped_rounds,
            "absent_details": absent_details,
        }
    except Exception as e:
        return roll, {
            "jt_apps": 0,
            "attended_rounds": 0,
            "absent_count": 0,
            "skipped_count": 0,
            "absent_details": [],
            "error": str(e)[:120],
        }


async def main(stats_path=DEFAULT_STATS, uuids_path=DEFAULT_UUIDS, output_path=DEFAULT_OUTPUT):
    with open(stats_path, "r", encoding="utf-8") as f:
        stats = json.load(f)
    with open(uuids_path, "r", encoding="utf-8") as f:
        uuids = json.load(f)

    sh = stats["headers"]
    idx_roll = sh.index("Roll Number")
    idx_enr = sh.index("Enrolled")
    idx_elg = sh.index("Is Eligible")

    targets = []
    for r in stats["rows"]:
        if r[idx_enr] == "Yes" and r[idx_elg] == "Yes":
            roll = r[idx_roll].strip().upper()
            if roll in uuids:
                targets.append((roll, uuids[roll]))

    # Load existing progress if any
    results = {}
    if os.path.exists(output_path):
        try:
            with open(output_path, "r", encoding="utf-8") as f:
                results = json.load(f)
        except Exception:
            results = {}

    remaining = [(roll, info) for roll, info in targets if roll not in results or "error" in results[roll]]
    print(f"[JobTracker] Total eligible: {len(targets)} | Remaining to scrape: {len(remaining)}")

    start = time.time()
    async with async_playwright() as p:
        ctx = await p.chromium.launch_persistent_context(
            user_data_dir=USER_DATA_DIR,
            headless=True,
            viewport={"width": 1280, "height": 800},
        )
        pages = [await ctx.new_page() for _ in range(CONCURRENCY)]

        for i in range(0, len(remaining), CONCURRENCY):
            batch = remaining[i:i + CONCURRENCY]
            tasks = [
                scrape_one_student(pages[j], roll, info)
                for j, (roll, info) in enumerate(batch)
            ]
            batch_res = await asyncio.gather(*tasks)
            for roll, data in batch_res:
                results[roll] = data

            done_cnt = len(results)
            if (i // CONCURRENCY) % 5 == 0 or done_cnt == len(targets):
                with open(output_path, "w", encoding="utf-8") as f:
                    json.dump(results, f, indent=2)
                abs_so_far = sum(1 for v in results.values() if v.get("absent_count", 0) > 0)
                print(f"[JobTracker] Progress: {done_cnt}/{len(targets)} ({time.time()-start:.1f}s) | Students with absences: {abs_so_far}", flush=True)

        await ctx.close()

    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2)
    print(f"[JobTracker] Completed all {len(results)} students in {time.time()-start:.1f}s!")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--stats", default=DEFAULT_STATS)
    parser.add_argument("--uuids", default=DEFAULT_UUIDS)
    parser.add_argument("--output", default=DEFAULT_OUTPUT)
    args = parser.parse_args()
    asyncio.run(main(args.stats, args.uuids, args.output))
