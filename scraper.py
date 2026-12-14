"""LinkedIn post scraper using Selenium with persistent Chrome session."""

from datetime import datetime
import hashlib
import re
import time
from typing import List, Optional, Set
from urllib.parse import quote

from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait

from config import DATE_FILTERS, DEFAULT_CHROME_PROFILE_DIR
from extractor_matcher import RawPost


CARD_CSS_SELECTOR = (
    "div[role='listitem'][componentkey*='update-card-focus'], "
    "[data-view-name='feed-full-update'], "
    "div[role='listitem'], "
    "li.artdeco-card, "
    "div.feed-shared-update-v2, "
    "div.search-results__cluster-content li, "
    "[data-urn*='activity:']"
)


def build_search_url(keyword: str, period: str = "daily") -> str:
    """Build LinkedIn Content Search URL filtered by datePosted and sorted by latest."""
    date_code = DATE_FILTERS.get(period, "past-24h")
    encoded_kw = quote(keyword)
    encoded_date = quote(f'"{date_code}"')
    encoded_sort = quote('"date_posted"')
    return (
        f"https://www.linkedin.com/search/results/content/"
        f"?keywords={encoded_kw}&datePosted={encoded_date}&sortBy={encoded_sort}&origin=FACET_SEARCH"
    )


def create_driver(
    profile_dir: str = DEFAULT_CHROME_PROFILE_DIR,
    headless: bool = False,
    debug_port: Optional[int] = None,
) -> webdriver.Chrome:
    """Create a Chrome WebDriver either attached to an existing debug port or with a persistent profile."""
    options = Options()
    if debug_port:
        options.add_experimental_option("debuggerAddress", f"127.0.0.1:{debug_port}")
    else:
        options.add_argument(f"--user-data-dir={profile_dir}")
        options.add_argument("--start-maximized")
        options.add_argument("--disable-notifications")
        options.add_argument("--disable-blink-features=AutomationControlled")
        if headless:
            options.add_argument("--headless=new")
    return webdriver.Chrome(options=options)


def _is_auth_or_challenge_page(driver: webdriver.Chrome) -> bool:
    url = (driver.current_url or "").lower()
    auth_markers = ("/login", "/uas/login", "/checkpoint", "/authwall", "signup")
    return any(marker in url for marker in auth_markers)


def ensure_logged_in(driver: webdriver.Chrome, headless: bool = False) -> None:
    """Open LinkedIn and let the user sign in manually if the session is not active."""
    driver.get("https://www.linkedin.com/feed/")
    time.sleep(3)

    if _is_auth_or_challenge_page(driver):
        if headless:
            raise RuntimeError(
                "LinkedIn requires login or verification. Run once without --headless to sign in manually."
            )
        print("\n[action required] LinkedIn login or verification detected in Chrome.")
        print("Please sign in / complete any verification in the Chrome window.")
        input("Press ENTER here once your LinkedIn feed is loaded... ")
        time.sleep(2)


def _expand_see_more_buttons(driver: webdriver.Chrome) -> None:
    """Click '...more' / 'see more' buttons inside visible post cards so full JDs load."""
    selectors = [
        "button[data-testid='expandable-text-button']",
        "button.feed-shared-inline-show-more-text__see-more-less-toggle",
        "button.see-more",
        "button[aria-label*='see more']",
        "button[aria-label*='See more']",
    ]
    for sel in selectors:
        buttons = driver.find_elements(By.CSS_SELECTOR, sel)
        for btn in buttons:
            try:
                if btn.is_displayed():
                    driver.execute_script("arguments[0].click();", btn)
                    time.sleep(0.15)
            except Exception:
                continue


def _clean_commentary_text(text_el) -> str:
    """Extract clean paragraph text from commentary element, preserving <br> line breaks."""
    for btn in text_el.select("button"):
        btn.decompose()
    for br in text_el.find_all("br"):
        br.replace_with("\n")
    raw = text_el.get_text("", strip=False)
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in raw.splitlines()]
    # Collapse excessive blank lines
    cleaned_lines: List[str] = []
    prev_blank = False
    for line in lines:
        if not line:
            if not prev_blank and cleaned_lines:
                cleaned_lines.append("")
            prev_blank = True
        else:
            cleaned_lines.append(line)
            prev_blank = False
    return "\n".join(cleaned_lines).strip()


def _extract_sdui_header(soup: BeautifulSoup) -> tuple[str, str, str]:
    """Extract (author, headline, posted_time) from LinkedIn's SDUI feed-full-update card."""
    author = "Unknown"
    headline = ""
    posted_time = ""

    header_texts: List[str] = []
    for p in soup.find_all("p"):
        if p.get("data-view-name") == "feed-commentary" or p.select_one("[data-testid='expandable-text-box']"):
            break
        txt = p.get_text(" ", strip=True)
        if txt:
            header_texts.append(txt)

    # Typical sequence: ['Abhijeet Y', '• 3rd+', 'US IT Recruiter at ...', '6m •']
    filtered = [
        t for t in header_texts
        if not re.match(r"^[•\s]*(1st|2nd|3rd\+?)\s*$", t, re.IGNORECASE)
        and t.lower() not in {"follow", "following", "promoted"}
    ]

    if filtered:
        author = filtered[0]
    for item in filtered[1:]:
        if re.match(r"^\d+\s*(?:m|h|d|w|mo|yr)\b", item, re.IGNORECASE):
            posted_time = item.split("•")[0].strip()
        elif not headline and "reaction" not in item.lower():
            headline = item

    return author, headline, posted_time


def _extract_post_from_card(
    card_html: str,
    keyword: str,
    scraped_date: str,
) -> Optional[RawPost]:
    """Parse a single LinkedIn search result card HTML (SDUI or classic) into a RawPost."""
    soup = BeautifulSoup(card_html, "html.parser")

    # Find post text container (SDUI first, then classic fallback)
    text_el = (
        soup.select_one("[data-view-name='feed-commentary']")
        or soup.select_one("[data-testid='expandable-text-box']")
        or soup.select_one(".update-components-text")
        or soup.select_one(".feed-shared-update-v2__description")
        or soup.select_one(".feed-shared-text")
    )
    if not text_el:
        return None

    text = _clean_commentary_text(text_el)
    if not text or len(text) < 20:
        return None

    # Author, headline, posted_time
    is_sdui = bool(
        soup.select_one(
            "[data-view-name='feed-full-update'], "
            "[data-view-name='feed-commentary'], "
            "[data-testid='expandable-text-box'], "
            "[componentkey*='update-card-focus']"
        )
    )
    if is_sdui:
        author, headline, posted_time = _extract_sdui_header(soup)
    else:
        author = "Unknown"
        author_el = (
            soup.select_one(".update-components-actor__name span[aria-hidden='true']")
            or soup.select_one(".update-components-actor__title span[aria-hidden='true']")
            or soup.select_one(".feed-shared-actor__name span[aria-hidden='true']")
            or soup.select_one(".update-components-actor__name")
        )
        if author_el:
            author = author_el.get_text(" ", strip=True)

        headline = ""
        headline_el = (
            soup.select_one(".update-components-actor__description span[aria-hidden='true']")
            or soup.select_one(".feed-shared-actor__description span[aria-hidden='true']")
            or soup.select_one(".update-components-actor__description")
        )
        if headline_el:
            headline = headline_el.get_text(" ", strip=True)

        posted_time = ""
        sub_desc_el = (
            soup.select_one(".update-components-actor__sub-description span[aria-hidden='true']")
            or soup.select_one(".feed-shared-actor__sub-description span[aria-hidden='true']")
        )
        if sub_desc_el:
            raw_time = sub_desc_el.get_text(" ", strip=True)
            posted_time = raw_time.split("•")[0].strip()

    # Post URL (prefer direct feed/update or posts link, else fallback to author profile link)
    post_url = ""
    urn_holder = soup.select_one("[data-urn*='activity:'], [data-urn*='ugcPost:']")
    if urn_holder and urn_holder.get("data-urn"):
        post_url = f"https://www.linkedin.com/feed/update/{urn_holder['data-urn']}/"
    else:
        for a in soup.select("a[href]"):
            href = a.get("href", "")
            if "/feed/update/" in href or "/posts/" in href:
                post_url = href.split("?")[0]
                if post_url.startswith("/"):
                    post_url = "https://www.linkedin.com" + post_url
                break
        if not post_url:
            actor_link = (
                soup.select_one("a[data-view-name='feed-actor'][href]")
                or soup.select_one("a[href*='linkedin.com/in/']")
                or soup.select_one("a[href*='linkedin.com/company/']")
            )
            if actor_link:
                post_url = actor_link.get("href", "").split("?")[0]

    return RawPost(
        author=author,
        author_headline=headline,
        posted_time=posted_time,
        post_url=post_url,
        text=text,
        search_keyword=keyword,
        scraped_date=scraped_date,
    )


def _wait_for_results(driver: webdriver.Chrome, timeout: int = 12) -> None:
    """Wait until search result cards render on the page."""
    try:
        WebDriverWait(driver, timeout).until(
            lambda d: len(d.find_elements(By.CSS_SELECTOR, CARD_CSS_SELECTOR)) > 0
        )
    except TimeoutException:
        pass


def scrape_linkedin_posts(
    keywords: List[str],
    period: str = "daily",
    max_posts_per_keyword: int = 25,
    profile_dir: str = DEFAULT_CHROME_PROFILE_DIR,
    headless: bool = False,
    debug_port: Optional[int] = None,
) -> List[RawPost]:
    """Scrape LinkedIn search posts across keywords and return deduplicated RawPost objects."""
    driver = create_driver(profile_dir=profile_dir, headless=headless, debug_port=debug_port)
    scraped_date = datetime.now().strftime("%Y-%m-%d")
    seen_keys: Set[str] = set()
    collected: List[RawPost] = []

    try:
        ensure_logged_in(driver, headless=headless)

        for kw in keywords:
            search_url = build_search_url(kw, period=period)
            print(f"[scrape] Searching '{kw}' ({period}) -> {search_url}")
            driver.get(search_url)
            _wait_for_results(driver, timeout=12)
            time.sleep(2)

            if _is_auth_or_challenge_page(driver):
                if headless:
                    raise RuntimeError("LinkedIn checkpoint/login triggered during search.")
                input("[action required] Complete LinkedIn verification in Chrome, then press ENTER... ")
                driver.get(search_url)
                _wait_for_results(driver, timeout=12)

            kw_count = 0
            scroll_rounds = 0
            max_scrolls = max(4, (max_posts_per_keyword // 4) + 2)
            last_height = 0

            while kw_count < max_posts_per_keyword and scroll_rounds < max_scrolls:
                _expand_see_more_buttons(driver)
                cards = driver.find_elements(By.CSS_SELECTOR, CARD_CSS_SELECTOR)

                for card in cards:
                    if kw_count >= max_posts_per_keyword:
                        break
                    try:
                        html = card.get_attribute("outerHTML")
                    except WebDriverException:
                        continue
                    post = _extract_post_from_card(html, keyword=kw, scraped_date=scraped_date)
                    if not post:
                        continue

                    # Deduplicate using normalized text + author so identical reposts or fallback actor URLs don't collide
                    text_sig = hashlib.sha256(post.text[:200].encode("utf-8")).hexdigest()[:16]
                    if post.post_url and ("/feed/update/" in post.post_url or "/posts/" in post.post_url):
                        dedup_key = f"{post.post_url}#{text_sig}"
                    else:
                        dedup_key = f"{post.author.lower()}#{text_sig}"

                    if dedup_key in seen_keys:
                        continue

                    seen_keys.add(dedup_key)
                    collected.append(post)
                    kw_count += 1

                # Scroll down to load more posts
                driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                time.sleep(2.5)
                new_height = driver.execute_script("return document.body.scrollHeight")
                scroll_rounds += 1
                if new_height == last_height:
                    break
                last_height = new_height

            print(f"[scrape] Collected {kw_count} unique posts for '{kw}'")

    finally:
        # Only close browser if we launched our own Chrome instance
        if not debug_port:
            try:
                driver.quit()
            except Exception:
                pass

    return collected
