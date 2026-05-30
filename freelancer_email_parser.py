#!/usr/bin/env python3
"""
Freelancer.com Contact Scraper v2
Собирает проекты: заказчик, профиль, сайт, email, бюджет, навыки.
Сохраняет в красиво отформатированный .xlsx
 
Зависимости:
    pip install requests beautifulsoup4 openpyxl
 
Использование:
    python freelancer_parser_v2.py
    python freelancer_parser_v2.py --query "web design" --pages 5
    python freelancer_parser_v2.py --query "logo" --pages 10 --output leads.xlsx
"""
 
import re, time, json, random, argparse, logging
from datetime import datetime
from dataclasses import dataclass, field, asdict
from typing import Optional
 
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
 
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s", datefmt="%H:%M:%S")
log = logging.getLogger(__name__)
 
EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}", re.IGNORECASE)
URL_REGEX   = re.compile(r"https?://[^\s\"'<>]+", re.IGNORECASE)
 
IGNORE_EMAIL_DOMAINS = {
    "example.com","example.org","test.com","freelancer.com",
    "sentry.io","sampleemail.com","youremail.com","wixpress.com",
    "squarespace.com","amazonaws.com","cloudfront.net",
}
IGNORE_URL_HOSTS = {
    "freelancer.com","www.freelancer.com","cdn.freelancer.com",
    "static.freelancer.com","sentry.io","google.com","facebook.com",
    "twitter.com","linkedin.com","instagram.com","youtube.com",
    "apple.com","microsoft.com","amazonaws.com",
}
USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.4 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
]
 
@dataclass
class Lead:
    project_title: str
    project_url: str
    budget: str = ""
    client_name: str = ""
    client_profile_url: str = ""
    client_location: str = ""
    client_rating: str = ""
    client_reviews: str = ""
    emails: list = field(default_factory=list)
    external_urls: list = field(default_factory=list)
    description_snippet: str = ""
    skills: str = ""
    found_at: str = field(default_factory=lambda: datetime.now().isoformat(timespec="seconds"))
 
def build_session():
    s = requests.Session()
    s.headers.update({"Accept":"text/html,application/xhtml+xml,*/*;q=0.8","Accept-Language":"en-US,en;q=0.9","DNT":"1"})
    return s
 
def rnd_headers():
    return {"User-Agent": random.choice(USER_AGENTS)}
 
def sleep_(a=1.5, b=4.0):
    time.sleep(random.uniform(a, b))
 
def extract_emails(text):
    found, seen = [], set()
    for e in EMAIL_REGEX.findall(text):
        e = e.lower().strip(".,;:")
        domain = e.split("@")[-1]
        if domain not in IGNORE_EMAIL_DOMAINS and e not in seen:
            found.append(e); seen.add(e)
    return found
 
def extract_external_urls(text):
    from urllib.parse import urlparse
    found, seen = [], set()
    for url in URL_REGEX.findall(text):
        url = url.rstrip(".,;:)")
        try: host = urlparse(url).netloc.lower().lstrip("www.")
        except: continue
        if host and host not in IGNORE_URL_HOSTS and url not in seen:
            found.append(url); seen.add(url)
    return found[:5]
 
def fetch_project_list(session, query, page):
    url = f"https://www.freelancer.com/jobs/{requests.utils.quote(query.replace(' ','-'))}/{page}/"
    try:
        resp = session.get(url, headers=rnd_headers(), timeout=15)
        resp.raise_for_status()
    except requests.RequestException as e:
        log.warning(f"Ошибка страницы {page}: {e}"); return []
 
    soup = BeautifulSoup(resp.text, "html.parser")
    projects = []
    cards = soup.select("div.JobSearchCard-primary, article.JobSearchCard")
 
    if not cards:
        for link in soup.find_all("a", href=re.compile(r"/projects/")):
            href = link.get("href","")
            if href.startswith("/"): href = "https://www.freelancer.com" + href
            title = link.get_text(strip=True)
            if title and href not in [p["url"] for p in projects]:
                projects.append({"title":title,"url":href,"budget":""})
        log.info(f"  Страница {page}: найдено {len(projects)} проектов"); return projects
 
    for card in cards:
        title_tag = card.select_one("a.JobSearchCard-primary-heading-link, h2 a")
        budget_tag = card.select_one(".JobSearchCard-primary-price, .Budget")
        if not title_tag: continue
        href = title_tag.get("href","")
        if href.startswith("/"): href = "https://www.freelancer.com" + href
        projects.append({"title":title_tag.get_text(strip=True),"url":href,"budget":budget_tag.get_text(strip=True) if budget_tag else ""})
 
    log.info(f"  Страница {page}: найдено {len(projects)} проектов")
    return projects
 
def fetch_project_detail(session, proj):
    url = proj["url"]
    try:
        resp = session.get(url, headers=rnd_headers(), timeout=15)
        resp.raise_for_status()
    except requests.RequestException as e:
        log.warning(f"  Пропуск {url}: {e}"); return None
 
    soup = BeautifulSoup(resp.text, "html.parser")
 
    desc_tag = soup.select_one("p.ProjectDescription-text, div.ProjectDescription, [class*='project-description'], [data-cy='project-description']")
    description = desc_tag.get_text(" ", strip=True) if desc_tag else ""
    if not description:
        for sel in ["div.NDA-description","div.project-details","div[class*='description']"]:
            t = soup.select_one(sel)
            if t: description = t.get_text(" ", strip=True); break
 
    skills_tags = soup.select("a.JobSearchCard-primary-tag, span.skill-tag, [class*='skills'] a, [class*='tag']")
    skills = ", ".join(t.get_text(strip=True) for t in skills_tags[:15])
 
    client_name = client_profile_url = client_location = client_rating = client_reviews = ""
 
    for sel in ["a.employer-name","[class*='employer'] a","[class*='client-name']","div.project-employer a","a[href*='/u/']"]:
        tag = soup.select_one(sel)
        if tag:
            client_name = tag.get_text(strip=True)
            href = tag.get("href","")
            client_profile_url = ("https://www.freelancer.com"+href if href.startswith("/") else href)
            break
    if not client_profile_url:
        for a in soup.find_all("a", href=re.compile(r"/u/")):
            href = a.get("href",""); name = a.get_text(strip=True)
            if name and len(name) > 1:
                client_name = name
                client_profile_url = "https://www.freelancer.com"+href if href.startswith("/") else href
                break
 
    for sel in ["[class*='rating'] span","[class*='stars']","span.rating-value"]:
        tag = soup.select_one(sel)
        if tag: client_rating = tag.get_text(strip=True); break
    for sel in ["[class*='review-count']","[class*='reviews'] span","span.review"]:
        tag = soup.select_one(sel)
        if tag: client_reviews = tag.get_text(strip=True); break
    for sel in ["[class*='location']","[class*='country']","span.location"]:
        tag = soup.select_one(sel)
        if tag:
            txt = tag.get_text(strip=True)
            if txt and len(txt) < 60: client_location = txt; break
 
    emails = extract_emails(description) or extract_emails(resp.text)
    ext_urls = extract_external_urls(description)
 
    lead = Lead(
        project_title=proj["title"], project_url=url, budget=proj.get("budget",""),
        client_name=client_name, client_profile_url=client_profile_url,
        client_location=client_location, client_rating=client_rating, client_reviews=client_reviews,
        emails=emails, external_urls=ext_urls,
        description_snippet=description[:400].replace("\n"," "), skills=skills,
    )
    parts = []
    if client_name: parts.append(f"👤 {client_name}")
    if emails: parts.append(f"✉ {emails}")
    if ext_urls: parts.append(f"🌐 {ext_urls[0]}")
    if parts: log.info("  " + " | ".join(parts))
    return lead
 
# ─── Сохранение в xlsx ───────────────────────────────────────────────────────
 
def save_xlsx(leads: list, path: str):
    if not path.endswith(".xlsx"):
        path += ".xlsx"
 
    wb = Workbook()
    ws = wb.active
    ws.title = "Лиды"
 
    # Стили
    header_font   = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill   = PatternFill("solid", fgColor="1F4E79")
    header_align  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    link_font     = Font(name="Arial", color="0563C1", underline="single", size=10)
    normal_font   = Font(name="Arial", size=10)
    alt_fill      = PatternFill("solid", fgColor="EBF3FB")
    thin_border   = Border(
        left=Side(style="thin", color="D0D0D0"), right=Side(style="thin", color="D0D0D0"),
        top=Side(style="thin", color="D0D0D0"),  bottom=Side(style="thin", color="D0D0D0"),
    )
    center = Alignment(vertical="center", wrap_text=True)
 
    headers = [
        "Имя заказчика", "Профиль на Freelancer", "Локация", "Рейтинг", "Отзывы",
        "Email", "Сайт (из описания)",
        "Название проекта", "Ссылка на проект", "Бюджет",
        "Навыки", "Описание (фрагмент)", "Дата сбора",
    ]
    col_widths = [22, 35, 18, 10, 10, 30, 35, 40, 40, 14, 35, 50, 20]
 
    # Заголовки
    ws.row_dimensions[1].height = 30
    for col_idx, (header, width) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border
        ws.column_dimensions[get_column_letter(col_idx)].width = width
 
    # Данные
    for row_idx, lead in enumerate(leads, 2):
        is_alt = (row_idx % 2 == 0)
        bg = PatternFill("solid", fgColor="EBF3FB") if is_alt else PatternFill("solid", fgColor="FFFFFF")
        ws.row_dimensions[row_idx].height = 18
 
        row_data = [
            lead.client_name,
            lead.client_profile_url,
            lead.client_location,
            lead.client_rating,
            lead.client_reviews,
            "; ".join(lead.emails),
            "; ".join(lead.external_urls),
            lead.project_title,
            lead.project_url,
            lead.budget,
            lead.skills,
            lead.description_snippet,
            lead.found_at,
        ]
 
        for col_idx, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            cell.fill = bg
            cell.alignment = center
 
            # Ссылки — кликабельные гиперссылки
            if col_idx == 2 and lead.client_profile_url:  # Профиль
                cell.hyperlink = lead.client_profile_url
                cell.value = lead.client_name or lead.client_profile_url
                cell.font = link_font
            elif col_idx == 7 and lead.external_urls:  # Сайт
                cell.hyperlink = lead.external_urls[0]
                cell.value = lead.external_urls[0]
                cell.font = link_font
            elif col_idx == 9 and lead.project_url:  # Проект
                cell.hyperlink = lead.project_url
                cell.value = lead.project_title
                cell.font = link_font
            else:
                cell.font = normal_font
 
    # Фиксируем первую строку
    ws.freeze_panes = "A2"
 
    # Автофильтр
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
 
    wb.save(path)
    log.info(f"Сохранено в {path} ({len(leads)} строк)")
 
# ─── Главная функция ─────────────────────────────────────────────────────────
 
def run(query, pages, output):
    session = build_session()
    leads, seen = [], set()
 
    log.info(f"Поиск: «{query}» | Страниц: {pages}")
    log.info("=" * 65)
 
    for page in range(1, pages + 1):
        log.info(f"Страница {page}/{pages}...")
        projects = fetch_project_list(session, query, page)
        if not projects: log.info("Стоп."); break
        for proj in projects:
            if proj["url"] in seen: continue
            seen.add(proj["url"])
            sleep_(1.2, 3.5)
            lead = fetch_project_detail(session, proj)
            if lead: leads.append(lead)
        sleep_(2.0, 5.0)
 
    log.info("=" * 65)
    log.info(f"Проверено проектов : {len(seen)}")
    log.info(f"Заказчиков найдено : {sum(1 for l in leads if l.client_name)}")
    log.info(f"С email            : {sum(1 for l in leads if l.emails)}")
    log.info(f"С сайтом           : {sum(1 for l in leads if l.external_urls)}")
 
    if not leads: log.info("Ничего не собрано."); return
 
    if not output.endswith(".xlsx"):
        output = output.rsplit(".",1)[0] + ".xlsx" if "." in output else output + ".xlsx"
    save_xlsx(leads, output)
 
def main():
    p = argparse.ArgumentParser(description="Freelancer.com lead scraper v2")
    p.add_argument("--query",  "-q", default="python developer")
    p.add_argument("--pages",  "-p", type=int, default=3)
    p.add_argument("--output", "-o", default="freelancer_leads.xlsx")
    args = p.parse_args()
    run(query=args.query, pages=args.pages, output=args.output)
 
if __name__ == "__main__":
    main()