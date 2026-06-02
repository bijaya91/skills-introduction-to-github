"""
SEO / Search Visibility Verifier
=================================
Reads test cases from test_cases.xlsx, searches each keyword on the specified
search engine(s), checks whether the target link appears in the results, and
writes a timestamped results file.

Usage:
    python seo_verifier.py                            # run all test cases
    python seo_verifier.py --headless                 # run without visible browser window
    python seo_verifier.py --pages 3                  # check up to 3 pages of results
    python seo_verifier.py --id TC-SEO-001,TC-SEO-003 # run only specific test case IDs

Requirements:
    pip install -r requirements.txt
    playwright install chromium
"""

from __future__ import annotations

import argparse
import asyncio
import re
import sys
from datetime import datetime
from pathlib import Path
from urllib.parse import quote_plus, urlparse

try:
    import pandas as pd
    from playwright.async_api import async_playwright, Page
except ImportError:
    print("Missing dependencies. Run: pip install -r requirements.txt && playwright install chromium")
    sys.exit(1)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

EXCEL_FILE = Path(__file__).parent / "test_cases.xlsx"
RESULTS_DIR = Path(__file__).parent / "results"

SEARCH_ENGINES: dict[str, str] = {
    "google": "https://www.google.com/search?q={query}",
    "brave": "https://search.brave.com/search?q={query}",
    "bing": "https://www.bing.com/search?q={query}",
    "duckduckgo": "https://duckduckgo.com/?q={query}",
}

# Selectors for "next page" button per engine
NEXT_PAGE_SELECTORS: dict[str, str] = {
    "google": "a#pnnext, a[aria-label='Next page']",
    "brave": "a.pagination-next, button.pagination-next",
    "bing": "a.sb_pagN, a[title='Next page']",
    "duckduckgo": "a.result--more__btn, button[class*='more-results']",
}

# ---------------------------------------------------------------------------
# Sample test data  (insurance / agencyheight.com domain)
# ---------------------------------------------------------------------------

SAMPLE_TEST_CASES = [
    {
        "Test Case ID": "TC-SEO-001",
        "Title": "Verify site appears in Google search using 'insurance agent near me US'",
        "Pre-Conditions": "Google.com is accessible. Site is indexed by Google.",
        "Test Steps": (
            "1. Open google.com\n"
            "2. Search: 'insurance agent near me US'\n"
            "3. Review the first 3 pages of results"
        ),
        "Expected Results": (
            "1. Search results load\n"
            "2. agencyheight.com appears within first 3 pages of results"
        ),
        "Priority": "P0",
        "Jira Story ID": "SEO-001",
        "Test Type": "Functional",
        "Test Category": "Smoke",
        "Automation": "Yes",
        "Estimated Effort (hrs)": 1,
        "Status": "Published",
        "Component": "SEO / Search Visibility",
        # Automation fields
        "Keyword": "insurance agent near me US",
        "Link": "agencyheight.com",
        "Search Engine": "Google",
        "Pages to Check": 3,
    },
    {
        "Test Case ID": "TC-SEO-002",
        "Title": "Verify site appears in Google search using 'independent insurance agent near me'",
        "Pre-Conditions": "Google.com is accessible. Site is indexed by Google.",
        "Test Steps": (
            "1. Open google.com\n"
            "2. Search: 'independent insurance agent near me'\n"
            "3. Review the first 3 pages of results"
        ),
        "Expected Results": (
            "1. Search results load\n"
            "2. agencyheight.com appears within first 3 pages of results"
        ),
        "Priority": "P0",
        "Jira Story ID": "SEO-002",
        "Test Type": "Functional",
        "Test Category": "Smoke",
        "Automation": "Yes",
        "Estimated Effort (hrs)": 1,
        "Status": "Published",
        "Component": "SEO / Search Visibility",
        "Keyword": "independent insurance agent near me",
        "Link": "agencyheight.com",
        "Search Engine": "Google, Bing",
        "Pages to Check": 3,
    },
    {
        "Test Case ID": "TC-SEO-003",
        "Title": "Verify site appears in Google search using 'home insurance agent near me'",
        "Pre-Conditions": "Google.com is accessible. Site is indexed by Google.",
        "Test Steps": (
            "1. Open google.com\n"
            "2. Search: 'home insurance agent near me'\n"
            "3. Review the first 2 pages of results"
        ),
        "Expected Results": (
            "1. Search results load\n"
            "2. agencyheight.com appears within first 2 pages of results"
        ),
        "Priority": "P1",
        "Jira Story ID": "SEO-003",
        "Test Type": "Functional",
        "Test Category": "Regression",
        "Automation": "Yes",
        "Estimated Effort (hrs)": 1,
        "Status": "Published",
        "Component": "SEO / Search Visibility",
        "Keyword": "home insurance agent near me",
        "Link": "agencyheight.com",
        "Search Engine": "Google",
        "Pages to Check": 2,
    },
    {
        "Test Case ID": "TC-SEO-004",
        "Title": "Verify site appears in Google search using 'auto insurance agent near me US'",
        "Pre-Conditions": "Google.com is accessible. Site is indexed by Google.",
        "Test Steps": (
            "1. Open google.com\n"
            "2. Search: 'auto insurance agent near me US'\n"
            "3. Review the first 2 pages of results"
        ),
        "Expected Results": (
            "1. Search results load\n"
            "2. agencyheight.com appears within first 2 pages of results"
        ),
        "Priority": "P1",
        "Jira Story ID": "SEO-004",
        "Test Type": "Functional",
        "Test Category": "Regression",
        "Automation": "Yes",
        "Estimated Effort (hrs)": 1,
        "Status": "Published",
        "Component": "SEO / Search Visibility",
        "Keyword": "auto insurance agent near me US",
        "Link": "agencyheight.com",
        "Search Engine": "Google",
        "Pages to Check": 2,
    },
    {
        "Test Case ID": "TC-SEO-005",
        "Title": "Verify site appears in Google and Brave search using 'best insurance agent near me'",
        "Pre-Conditions": "Google.com and Brave Search are accessible. Site is indexed by both engines.",
        "Test Steps": (
            "1. Open google.com and search.brave.com\n"
            "2. Search: 'best insurance agent near me'\n"
            "3. Review the first 3 pages of results on each engine"
        ),
        "Expected Results": (
            "1. Search results load on both engines\n"
            "2. agencyheight.com appears within first 3 pages of results on each engine"
        ),
        "Priority": "P1",
        "Jira Story ID": "SEO-005",
        "Test Type": "Functional",
        "Test Category": "Regression",
        "Automation": "Yes",
        "Estimated Effort (hrs)": 2,
        "Status": "Published",
        "Component": "SEO / Search Visibility",
        "Keyword": "best insurance agent near me",
        "Link": "agencyheight.com",
        "Search Engine": "Google, Brave",
        "Pages to Check": 3,
    },
    {
        "Test Case ID": "TC-SEO-006",
        "Title": "Verify site appears in Google search using 'life insurance agent near me'",
        "Pre-Conditions": "Google.com is accessible. Site is indexed by Google.",
        "Test Steps": (
            "1. Open google.com\n"
            "2. Search: 'life insurance agent near me'\n"
            "3. Review the first 2 pages of results"
        ),
        "Expected Results": (
            "1. Search results load\n"
            "2. agencyheight.com appears within first 2 pages of results"
        ),
        "Priority": "P2",
        "Jira Story ID": "SEO-006",
        "Test Type": "Functional",
        "Test Category": "Regression",
        "Automation": "Yes",
        "Estimated Effort (hrs)": 1,
        "Status": "Published",
        "Component": "SEO / Search Visibility",
        "Keyword": "life insurance agent near me",
        "Link": "agencyheight.com",
        "Search Engine": "Google",
        "Pages to Check": 2,
    },
    {
        "Test Case ID": "TC-SEO-007",
        "Title": "Verify site appears in Google search using 'business insurance agent near me'",
        "Pre-Conditions": "Google.com is accessible. Site is indexed by Google.",
        "Test Steps": (
            "1. Open google.com\n"
            "2. Search: 'business insurance agent near me'\n"
            "3. Review the first 2 pages of results"
        ),
        "Expected Results": (
            "1. Search results load\n"
            "2. agencyheight.com appears within first 2 pages of results"
        ),
        "Priority": "P2",
        "Jira Story ID": "SEO-007",
        "Test Type": "Functional",
        "Test Category": "Regression",
        "Automation": "Yes",
        "Estimated Effort (hrs)": 1,
        "Status": "Published",
        "Component": "SEO / Search Visibility",
        "Keyword": "business insurance agent near me",
        "Link": "agencyheight.com",
        "Search Engine": "Google",
        "Pages to Check": 2,
    },
]


# ---------------------------------------------------------------------------
# Test-text parsers  (extract automation fields from human-readable columns)
# ---------------------------------------------------------------------------

_ENGINE_MAP = {"google": "Google", "bing": "Bing", "brave": "Brave", "duckduckgo": "DuckDuckGo"}


def parse_link_from_expected(expected: str) -> str:
    """Extract the target domain from text like '…agencyheight.com appears within…'."""
    match = re.search(
        r'\b((?:[\w-]+\.)+(?:com|org|net|io|co|us|uk|edu|gov|info))\b',
        expected,
        re.IGNORECASE,
    )
    return match.group(1).lower() if match else ""


def parse_keyword_from_steps(steps: str) -> str:
    """Extract keyword from a step like \"Search: 'insurance agent near me US'\"."""
    match = re.search(r"[Ss]earch:\s*['\"]([^'\"]+)['\"]", steps)
    return match.group(1).strip() if match else ""


def parse_pages_from_steps(steps: str) -> int:
    """Extract page count from a step like 'Review the first 3 pages of results'."""
    match = re.search(r'(?:first|top)\s+(\d+)\s+pages?', steps, re.IGNORECASE)
    return int(match.group(1)) if match else 1


def parse_engine_from_steps(steps: str) -> str:
    """Extract search engine(s) from steps like 'Open google.com and bing.com'."""
    found = [label for key, label in _ENGINE_MAP.items() if key in steps.lower()]
    return ", ".join(found) if found else "Google"


def _col(tc: dict, key: str) -> str:
    """Return a clean string for a test-case column, treating NaN/empty as ''."""
    val = str(tc.get(key, "")).strip()
    return "" if val.lower() == "nan" else val


# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------


def create_sample_excel(force: bool = False) -> None:
    """Write SAMPLE_TEST_CASES to test_cases.xlsx. Skips if file exists unless force=True."""
    if EXCEL_FILE.exists() and not force:
        return
    if force and EXCEL_FILE.exists():
        EXCEL_FILE.unlink()
        print(f"Deleted existing file: {EXCEL_FILE}")
    df = pd.DataFrame(SAMPLE_TEST_CASES)
    # Column order: management columns first, then automation-specific columns
    ordered_cols = [
        "Test Case ID", "Title", "Pre-Conditions", "Test Steps", "Expected Results",
        "Priority", "Jira Story ID", "Test Type", "Test Category", "Automation",
        "Estimated Effort (hrs)", "Status", "Component",
        "Keyword", "Link", "Search Engine", "Pages to Check",
    ]
    df = df[ordered_cols]
    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Test Cases")
        ws = writer.sheets["Test Cases"]
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)
    print(f"Created sample test cases file: {EXCEL_FILE}")


def read_test_cases(filter_ids: list[str] | None = None) -> list[dict]:
    """Load test cases from Excel. Optionally filter by Test Case ID."""
    df = pd.read_excel(EXCEL_FILE, sheet_name="Test Cases")
    df.columns = df.columns.str.strip()
    records = df.to_dict("records")
    if filter_ids:
        records = [r for r in records if str(r.get("Test Case ID", "")).strip() in filter_ids]
    return records


def save_results(results: list[dict]) -> Path:
    """Write results to a timestamped Excel file and return the path."""
    RESULTS_DIR.mkdir(exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = RESULTS_DIR / f"results_{timestamp}.xlsx"

    df = pd.DataFrame(results)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Results")
        ws = writer.sheets["Results"]
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)
        # Colour-code Status column
        from openpyxl.styles import PatternFill
        green = PatternFill("solid", fgColor="C6EFCE")
        red = PatternFill("solid", fgColor="FFC7CE")
        yellow = PatternFill("solid", fgColor="FFEB9C")
        orange = PatternFill("solid", fgColor="FFDDB0")
        status_col = next(
            (c[0].column for c in ws.iter_cols(1, ws.max_column) if c[0].value == "Status"),
            None,
        )
        if status_col:
            for row in ws.iter_rows(min_row=2, min_col=status_col, max_col=status_col):
                for cell in row:
                    if cell.value == "PASS":
                        cell.fill = green
                    elif cell.value == "ERROR":
                        cell.fill = yellow
                    elif cell.value == "SKIPPED":
                        cell.fill = orange
                    else:
                        cell.fill = red

    return out_path


# ---------------------------------------------------------------------------
# Link matching
# ---------------------------------------------------------------------------


def extract_domain(link: str) -> str:
    """Return bare domain from any URL or domain string."""
    link = link.strip().lower()
    if not link.startswith(("http://", "https://")):
        link = "https://" + link
    parsed = urlparse(link)
    domain = parsed.netloc.lstrip("www.")
    return domain.split("/")[0]


def href_matches(href: str, target_domain: str) -> bool:
    """True if href contains the target domain. Returns False for empty domain."""
    if not target_domain:
        return False
    return target_domain in href.lower()


# ---------------------------------------------------------------------------
# Browser helpers
# ---------------------------------------------------------------------------


async def dismiss_consent(page: Page) -> None:
    """Try to dismiss GDPR / cookie consent overlays."""
    candidates = [
        "button:has-text('Accept all')",
        "button:has-text('Accept All')",
        "button:has-text('Accept')",
        "button:has-text('Agree')",
        "button:has-text('I agree')",
        "[id*='accept'][role='button']",
        "[class*='accept-btn']",
    ]
    for sel in candidates:
        try:
            btn = page.locator(sel).first
            if await btn.is_visible(timeout=1500):
                await btn.click()
                await page.wait_for_timeout(800)
                return
        except Exception:
            pass


async def search_one_engine(
    page: Page,
    engine_key: str,
    keyword: str,
    target_domain: str,
    pages_to_check: int,
) -> dict:
    """
    Navigate to <engine> and search <keyword>.
    Returns dict with found, page_number, position_on_page, matched_url, error.
    """
    template = SEARCH_ENGINES.get(engine_key)
    if not template:
        return {
            "found": False,
            "page_number": None,
            "position_on_page": None,
            "matched_url": None,
            "error": f"Unknown search engine '{engine_key}'",
        }

    url = template.format(query=quote_plus(keyword))

    try:
        await page.goto(url, timeout=30_000, wait_until="domcontentloaded")
        await dismiss_consent(page)
        await page.wait_for_timeout(1_500)
    except Exception as exc:
        return {
            "found": False, "page_number": None, "position_on_page": None,
            "matched_url": None, "error": str(exc),
        }

    for page_num in range(1, pages_to_check + 1):
        hrefs = await page.eval_on_selector_all(
            "a[href]",
            "els => els.map(e => e.href)",
        )
        for idx, href in enumerate(hrefs, start=1):
            if href_matches(href, target_domain):
                return {
                    "found": True,
                    "page_number": page_num,
                    "position_on_page": idx,
                    "matched_url": href,
                    "error": None,
                }

        if page_num < pages_to_check:
            next_sel = NEXT_PAGE_SELECTORS.get(engine_key, "")
            try:
                next_btn = page.locator(next_sel).first
                if await next_btn.is_visible(timeout=3_000):
                    await next_btn.click()
                    await page.wait_for_load_state("domcontentloaded")
                    await page.wait_for_timeout(1_500)
                else:
                    break
            except Exception:
                break

    return {
        "found": False, "page_number": None, "position_on_page": None,
        "matched_url": None, "error": None,
    }


# ---------------------------------------------------------------------------
# Main runner
# ---------------------------------------------------------------------------


async def run_tests(headless: bool, max_pages_override: int | None, filter_ids: list[str] | None, reset_excel: bool = False) -> None:
    create_sample_excel(force=reset_excel)
    test_cases = read_test_cases(filter_ids)

    if not test_cases:
        print("No test cases found (check your filter or the Excel file).")
        return

    results: list[dict] = []
    run_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(
            headless=headless,
            args=["--disable-blink-features=AutomationControlled"],
        )
        ctx = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1280, "height": 900},
            locale="en-US",
        )
        page = await ctx.new_page()

        for tc in test_cases:
            tc_id = str(tc.get("Test Case ID", "")).strip()
            title = str(tc.get("Title", "")).strip()
            pre_conditions = str(tc.get("Pre-Conditions", "")).strip()
            test_steps = str(tc.get("Test Steps", "")).strip()
            expected_results = str(tc.get("Expected Results", "")).strip()
            priority = str(tc.get("Priority", "")).strip()
            jira_id = str(tc.get("Jira Story ID", "")).strip()
            test_type = str(tc.get("Test Type", "")).strip()
            test_category = str(tc.get("Test Category", "")).strip()
            component = str(tc.get("Component", "")).strip()
            keyword   = _col(tc, "Keyword")   or parse_keyword_from_steps(test_steps)
            link      = _col(tc, "Link")      or parse_link_from_expected(expected_results)
            pages_raw = _col(tc, "Pages to Check")
            pages_to_check = int(pages_raw) if pages_raw.isdigit() else parse_pages_from_steps(test_steps)
            engines_raw = _col(tc, "Search Engine") or parse_engine_from_steps(test_steps)

            # Skip test cases missing required automation fields
            if not keyword or keyword == "nan" or not link or link == "nan":
                print(f"\n[{tc_id}] SKIPPED — 'Keyword' and 'Link' columns are empty in the Excel sheet.")
                results.append({
                    "Test Case ID": tc_id, "Title": title, "Priority": priority,
                    "Jira Story ID": jira_id, "Test Type": test_type,
                    "Test Category": test_category, "Component": component,
                    "Pre-Conditions": pre_conditions, "Keyword": keyword,
                    "Target Link": link, "Target Domain": "", "Search Engine": engines_raw,
                    "Pages Checked": pages_to_check, "Status": "SKIPPED",
                    "Found on Page": None, "Position on Page": None,
                    "Matched URL": None, "Error": "Keyword or Link not filled in Excel",
                    "Test Steps": test_steps, "Expected Results": expected_results,
                    "Run At": run_ts,
                })
                continue

            if max_pages_override:
                pages_to_check = max_pages_override

            engines = [e.strip().lower() for e in engines_raw.split(",") if e.strip()]
            target_domain = extract_domain(link)

            print(f"\n{'─' * 60}")
            print(f"[{tc_id}] {title}")
            print(f"  Priority  : {priority} | Jira: {jira_id} | Type: {test_type} | Category: {test_category}")
            print(f"  Component : {component}")
            print(f"  Keyword   : {keyword}")
            print(f"  Target    : {link}  (domain: {target_domain})")
            print(f"  Engines   : {', '.join(engines)} | Pages: {pages_to_check}")

            for engine in engines:
                print(f"  [{engine.upper()}] searching...", end=" ", flush=True)
                result = await search_one_engine(page, engine, keyword, target_domain, pages_to_check)

                if result["error"]:
                    status = "ERROR"
                    detail = result["error"]
                elif result["found"]:
                    status = "PASS"
                    detail = (
                        f"Found on page {result['page_number']}, "
                        f"link #{result['position_on_page']}: {result['matched_url']}"
                    )
                else:
                    status = "FAIL"
                    detail = f"Not found in {pages_to_check} page(s) of results"

                print(f"{status} — {detail}")

                results.append(
                    {
                        "Test Case ID": tc_id,
                        "Title": title,
                        "Priority": priority,
                        "Jira Story ID": jira_id,
                        "Test Type": test_type,
                        "Test Category": test_category,
                        "Component": component,
                        "Pre-Conditions": pre_conditions,
                        "Keyword": keyword,
                        "Target Link": link,
                        "Target Domain": target_domain,
                        "Search Engine": engine.capitalize(),
                        "Pages Checked": pages_to_check,
                        "Status": status,
                        "Found on Page": result["page_number"],
                        "Position on Page": result["position_on_page"],
                        "Matched URL": result["matched_url"],
                        "Error": result["error"],
                        "Test Steps": test_steps,
                        "Expected Results": expected_results,
                        "Run At": run_ts,
                    }
                )

                await page.wait_for_timeout(2_500)

        await browser.close()

    total = len(results)
    passed = sum(1 for r in results if r["Status"] == "PASS")
    failed = sum(1 for r in results if r["Status"] == "FAIL")
    errors = sum(1 for r in results if r["Status"] == "ERROR")
    skipped = sum(1 for r in results if r["Status"] == "SKIPPED")

    print(f"\n{'=' * 60}")
    print(f"SUMMARY:  PASS={passed}  FAIL={failed}  ERROR={errors}  SKIPPED={skipped}  TOTAL={total}")
    if skipped:
        print("  → Open test_cases.xlsx and fill in the 'Keyword', 'Link', 'Search Engine', and 'Pages to Check' columns for skipped rows.")

    out_path = save_results(results)
    print(f"Results saved → {out_path}")


# ---------------------------------------------------------------------------
# CLI entry point
# ---------------------------------------------------------------------------


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="SEO / Search Visibility Verifier")
    parser.add_argument(
        "--headless", action="store_true",
        help="Run browser in headless mode (no visible window)",
    )
    parser.add_argument(
        "--pages", type=int, default=None, metavar="N",
        help="Override 'Pages to Check' for all test cases",
    )
    parser.add_argument(
        "--id", dest="ids", default=None, metavar="TC-SEO-001,TC-SEO-002",
        help="Comma-separated list of Test Case IDs to run",
    )
    parser.add_argument(
        "--reset-excel", action="store_true",
        help="Delete and recreate test_cases.xlsx from built-in sample data, then exit",
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    if args.reset_excel:
        create_sample_excel(force=True)
        print("test_cases.xlsx has been reset. Open it, edit your test cases, then run without --reset-excel.")
        sys.exit(0)
    filter_ids = [i.strip() for i in args.ids.split(",")] if args.ids else None
    asyncio.run(run_tests(headless=args.headless, max_pages_override=args.pages, filter_ids=filter_ids, reset_excel=False))
