# job_search_agent.py
# Uses NVIDIA NIM via direct OpenAI SDK — only NVIDIA API key needed

import json
import re
import requests
import os
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime
from urllib.parse import urlparse
from ddgs import DDGS
from openai import OpenAI
from dotenv import load_dotenv

load_dotenv()

# ─────────────────────────────────────────────
# 1. STATIC INPUTS (change as needed)
# ─────────────────────────────────────────────

NVIDIA_API_KEY = os.getenv("NVIDIA_API_KEY")

RESUME = """
Name: Kiruthika
Skills: Python, Machine Learning, LLMs, FastAPI, SQL
Experience: 1.5 years as Business Analyst at Capchek Analytics.
Education: MBA Business Analytics
"""

JOB_PROMPT = "Find ML Engineer or AI Engineer jobs in Tamilnadu, India with 1-4 years experience"

# ─────────────────────────────────────────────
# 2. NVIDIA CLIENT SETUP
# ─────────────────────────────────────────────

client = OpenAI(
    base_url="https://integrate.api.nvidia.com/v1",
    api_key=NVIDIA_API_KEY,
)

MODEL = "meta/llama-3.3-70b-instruct"   # Best free-tier model on NVIDIA NIM


# ─────────────────────────────────────────────
# 3. SEARCH TOOL (DuckDuckGo, no API key needed)
# ─────────────────────────────────────────────

def duckduckgo_search(query: str, max_results: int = 7) -> list[dict]:
    """Search DuckDuckGo and return list of results."""
    print(f"\n🔎 Searching: {query}")
    results = []
    try:
        with DDGS() as ddgs:
            for r in ddgs.text(query, max_results=max_results):
                results.append({
                    "title":   r.get("title", ""),
                    "url":     r.get("href", ""),
                    "snippet": r.get("body", ""),
                })
    except Exception as e:
        print(f"  ⚠️ Search error: {e}")
    return results


# ─────────────────────────────────────────────
# 4. SCRAPER TOOL
# ─────────────────────────────────────────────

def scrape_job_page(url: str) -> str:
    """Scrape visible text from a job posting URL."""
    print(f"🌐 Scraping: {url}")
    try:
        headers = {"User-Agent": "Mozilla/5.0"}
        resp = requests.get(url, headers=headers, timeout=10)
        soup = BeautifulSoup(resp.text, "html.parser")
        for tag in soup(["script", "style", "nav", "footer", "header"]):
            tag.decompose()
        text = soup.get_text(separator="\n", strip=True)
        return text[:3000]
    except Exception as e:
        return f"Error scraping {url}: {e}"


# ─────────────────────────────────────────────
# 5. HR EMAIL GENERATOR
# ─────────────────────────────────────────────

def generate_hr_email(company_url: str) -> str:
    """Derives hr@domain.com from a company website URL."""
    try:
        if not company_url or not company_url.strip():
            return ""
        if not company_url.startswith("http"):
            company_url = "https://" + company_url
        parsed = urlparse(company_url)
        domain = (parsed.netloc or parsed.path).replace("www.", "").strip()
        return f"hr@{domain}" if domain else ""
    except Exception:
        return ""


# ─────────────────────────────────────────────
# 6. EXCEL WRITER (with styling)
# ─────────────────────────────────────────────

def save_to_excel(jobs: list[dict], filename: str = "job_results.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Jobs"

    headers = [
        "Job Title", "Company", "Location", "Job URL",
        "Match Score", "Key Skills", "Summary", "HR Email"
    ]

    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)

    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[1].height = 30

    col_widths = [25, 22, 18, 45, 14, 35, 55, 30]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = width

    alt_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")

    for row_num, job in enumerate(jobs, 2):
        company_site = job.get("company_url", "") or job.get("url", "")
        hr_email = generate_hr_email(company_site)

        row_data = [
            job.get("title", ""),
            job.get("company", ""),
            job.get("location", ""),
            job.get("url", ""),
            job.get("match_score", ""),
            job.get("skills", ""),
            job.get("summary", ""),
            hr_email,
        ]

        for col_num, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_num, column=col_num, value=value)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if row_num % 2 == 0:
                cell.fill = alt_fill

        ws.row_dimensions[row_num].height = 65

    wb.save(filename)
    print(f"\n✅ Saved {len(jobs)} jobs to '{filename}'")


# ─────────────────────────────────────────────
# 7. LLM CALL — Ask NVIDIA to extract job details
# ─────────────────────────────────────────────

def extract_jobs_with_llm(search_results: list[dict], scraped_data: list[dict]) -> list[dict]:
    """Send search + scraped data to LLM and get back structured JSON."""

    search_summary = "\n\n".join([
        f"Result {i+1}:\nTitle: {r['title']}\nURL: {r['url']}\nSnippet: {r['snippet']}"
        for i, r in enumerate(search_results)
    ])

    scraped_summary = "\n\n".join([
        f"--- Job Page {i+1} ({d['url']}) ---\n{d['content']}"
        for i, d in enumerate(scraped_data)
    ])

    prompt = f"""You are a job search assistant. Based on the search results and scraped job pages below, extract job listings for this candidate.

CANDIDATE RESUME:
{RESUME}

SEARCH RESULTS:
{search_summary}

SCRAPED JOB PAGES:
{scraped_summary}

Extract all valid job listings and return ONLY a valid JSON array with these exact fields per job:
- title        : Job title
- company      : Company name  
- company_url  : Company's official website (e.g. https://zoho.com) NOT the job board
- location     : Job location
- url          : Direct job posting URL
- skills       : Comma-separated required skills
- match_score  : Integer 1-10 how well the resume matches
- summary      : 1-2 sentence role description

Return ONLY the JSON array. No markdown, no explanation, no extra text.
Example: [{{"title": "ML Engineer", "company": "Zoho", "company_url": "https://zoho.com", "location": "Chennai, TN", "url": "https://jobs.zoho.com/job/123", "skills": "Python, ML, SQL", "match_score": 8, "summary": "Build and deploy ML models."}}]"""

    print("\n🤖 Sending data to LLM for extraction...")

    response = client.chat.completions.create(
        model=MODEL,
        messages=[{"role": "user", "content": prompt}],
        temperature=0.2,
        max_tokens=4096,
    )

    return response.choices[0].message.content


# ─────────────────────────────────────────────
# 8. MAIN ORCHESTRATOR
# ─────────────────────────────────────────────

def run_job_search():
    print("🔍 Starting Job Search Agent (NVIDIA NIM)\n")

    # Step 1: Search
    search_query = "ML Engineer AI Engineer jobs Tamilnadu India naukri"
    search_results = duckduckgo_search(search_query, max_results=7)

    if not search_results:
        print("❌ No search results found. Check your internet connection.")
        return

    print(f"✅ Found {len(search_results)} search results")

    # Step 2: Scrape top results
    scraped_data = []
    for r in search_results[:5]:   # scrape top 5
        content = scrape_job_page(r["url"])
        scraped_data.append({"url": r["url"], "content": content})

    # Step 3: LLM extraction
    raw = extract_jobs_with_llm(search_results, scraped_data)

    # Step 4: Parse JSON
    raw = re.sub(r"```(?:json)?", "", raw).strip().strip("`").strip()
    json_match = re.search(r'\[.*\]', raw, re.DOTALL)

    if json_match:
        try:
            jobs = json.loads(json_match.group())
            filename = f"jobs_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            save_to_excel(jobs, filename)
        except json.JSONDecodeError as e:
            print(f"JSON parse error: {e}")
            print("Raw LLM response:\n", raw)
    else:
        print("Could not find JSON in LLM response.")
        print("Raw LLM response:\n", raw)


if __name__ == "__main__":
    run_job_search()