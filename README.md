Freelancer Lead Miner

A Python-based scraper that extracts projects from Freelancer.com, discovers clients' direct contact details (emails and external websites), and exports the curated leads into a formatted Excel spreadsheet.
Features

    Keyword Search: Parses Freelancer.com job listings based on any search query.

    Deep Scraping: Visits each project page to extract budgets, skills, descriptions, and client details (name, rating, reviews, location).

    Contact Discovery: Scans project descriptions and raw HTML for emails and external URLs, automatically filtering out junk domains (social media, CDNs, common builders).

    Clean Excel Output: Generates a polished .xlsx file featuring alternating row colors, auto-filters, frozen headers, and clickable hyperlinks.

    Scraping Safety: Uses random User-Agent rotation and built-in delays to mimic human behavior.

Installation

Requires Python 3.8+ and the following dependencies:

    Clone or download this repository.

    Install the required packages via pip:
    pip install requests beautifulsoup4 openpyxl
    Usage

Run the script from your terminal using command-line arguments to configure your search:
python main.py --query "web scraping" --pages 5 --output leads_output.xlsx
rguments:

    --query, -q — The search term or niche (spaces are automatically handled for URL formatting). Default: python developer.

    --pages, -p — Number of search result pages to crawl. Default: 3.

    --output, -o — Name of the output Excel file. Default: freelancer_leads.xlsx.

Customization

You can fine-tune the filtering rules directly in the source code by modifying the sets at the top of the script:

    IGNORE_EMAIL_DOMAINS — Skips dummy or template emails (e.g., example.com, sentry.io).

    IGNORE_URL_HOSTS — Skips common platforms (social networks, Google, Microsoft, and Freelancer itself) ensuring that only actual corporate or personal client websites are saved.

Output Data Structure

The generated Excel sheet includes the following columns:

    Client Name & Freelancer Profile (Hyperlink)

    Location | Rating | Reviews

    Email (Semicolon-separated list of found addresses)

    Website (from description) (Direct link to the client's external site)

    Project Title | Project URL (Hyperlink) | Budget

    Skills | Description Snippet | Timestamp
