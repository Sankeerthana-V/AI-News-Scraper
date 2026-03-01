import os
import json
import re
from urllib.parse import parse_qs, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openai import OpenAI


EXCEL_CANDIDATES = ["AI_News.xlsx", "AI_News_xlsx.xlsx", "AI_News_xlsx"]
URL_COLUMN = "Public URL"
SUMMARY_COLUMN = "Summary of News in 50 words"
MAX_ARTICLE_WORDS = 300
MIN_WORDS_FOR_ARTICLE_SUMMARY = 40
TITLE_COLUMN = "Title"
PUBLISHER_COLUMN = "Publisher"
BLOCKED_TEXT_MARKERS = (
    "403",
    "forbidden",
    "access denied",
    "captcha",
    "cloudflare",
    "enable javascript",
    "please make sure you are authorized",
    "temporarily unavailable",
)


def find_excel_file() -> str:
    for file_name in EXCEL_CANDIDATES:
        if os.path.exists(file_name):
            return file_name
    raise FileNotFoundError(
        "Could not find AI_News Excel file. Expected one of: "
        + ", ".join(EXCEL_CANDIDATES)
    )


def resolve_news_url(url: str) -> str:
    """
    If the URL is a Google News redirect wrapper, extract the real source URL.
    Otherwise return it as-is.
    """
    try:
        parsed = urlparse(url)
        query_params = parse_qs(parsed.query)
        if "url" in query_params and query_params["url"]:
            return query_params["url"][0]
        if "news.google.com" in parsed.netloc and "/rss/articles/" in parsed.path:
            decoded = decode_google_rss_article_url(url)
            if decoded:
                return decoded
    except Exception:
        pass
    return url


def fetch_article_text(url: str, timeout_seconds: int = 20) -> str:
    target_url = resolve_news_url(url)
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/122.0.0.0 Safari/537.36"
        )
    }
    def extract_text_from_html(html_text: str) -> str:
        soup = BeautifulSoup(html_text, "html.parser")
        for tag in soup(["script", "style", "noscript"]):
            tag.decompose()

        article_root = soup.find("article") or soup.find("main") or soup.body
        paragraphs = []
        if article_root:
            paragraphs = [p.get_text(" ", strip=True) for p in article_root.find_all("p")]
        if not paragraphs:
            paragraphs = [p.get_text(" ", strip=True) for p in soup.find_all("p")]

        return " ".join(p for p in paragraphs if p).strip()

    try:
        response = requests.get(target_url, headers=headers, timeout=timeout_seconds)
        response.raise_for_status()
        text = extract_text_from_html(response.text)
        if len(text.split()) >= MIN_WORDS_FOR_ARTICLE_SUMMARY:
            return " ".join(text.split()[:MAX_ARTICLE_WORDS])
    except Exception:
        pass

    mirror_url = "https://r.jina.ai/http://" + target_url.replace("https://", "").replace(
        "http://", ""
    )
    mirror_response = requests.get(mirror_url, headers=headers, timeout=timeout_seconds)
    mirror_response.raise_for_status()
    mirror_text = mirror_response.text
    if is_blocked_or_error_text(mirror_text):
        return ""
    mirror_words = mirror_text.split()
    return " ".join(mirror_words[:MAX_ARTICLE_WORDS])


def is_blocked_or_error_text(text: str) -> bool:
    normalized = (text or "").strip().lower()
    if not normalized:
        return True
    return any(marker in normalized for marker in BLOCKED_TEXT_MARKERS)


def decode_google_rss_article_url(google_url: str, timeout_seconds: int = 20) -> str | None:
    """
    Decode a Google News RSS article wrapper URL into the publisher URL.
    """
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/122.0.0.0 Safari/537.36"
        )
    }

    parsed = urlparse(google_url)
    token = parsed.path.rsplit("/", 1)[-1]
    if not token:
        return None

    article_page = requests.get(
        f"https://news.google.com/rss/articles/{token}?hl=en-US&gl=US&ceid=US:en",
        headers=headers,
        timeout=timeout_seconds,
    )
    article_page.raise_for_status()
    page_text = article_page.text

    ts_match = re.search(r'data-n-a-ts="(\d+)"', page_text)
    sg_match = re.search(r'data-n-a-sg="([^"]+)"', page_text)
    if not ts_match or not sg_match:
        return None

    ts_value = int(ts_match.group(1))
    sg_value = sg_match.group(1)

    # Google currently accepts this request context for article-url resolution.
    req_contexts = [
        [
            [
                "en-US",
                "US",
                ["FINANCE_TOP_INDICES", "GENESIS_PUBLISHER_SECTION", "WEB_TEST_1_0_0"],
                None,
                None,
                1,
                1,
                "US:en",
                None,
                None,
                None,
                None,
                None,
                None,
                None,
                False,
                5,
            ],
            "en-US",
            "US",
            True,
            [3, 5, 9, 19],
            1,
            True,
            "874863950",
            None,
            None,
            None,
            False,
        ],
        [
            [
                "en-US",
                "US",
                ["FINANCE_TOP_INDICES", "WEB_TEST_1_0_0"],
                None,
                None,
                1,
                1,
                "US:en",
                None,
                180,
                None,
                None,
                None,
                None,
                None,
                0,
                None,
                None,
                [1608992183, 723341000],
            ],
            "en-US",
            "US",
            1,
            [2, 3, 4, 8],
            1,
            0,
            "655000234",
            0,
            0,
            None,
            0,
        ],
    ]

    for req_context in req_contexts:
        request_payload = [
            [
                "Fbv4je",
                json.dumps(["garturlreq", req_context, token, ts_value, sg_value]),
                None,
                "generic",
            ]
        ]

        batch_response = requests.post(
            "https://news.google.com/_/DotsSplashUi/data/batchexecute?rpcids=Fbv4je",
            headers={
                **headers,
                "Content-Type": "application/x-www-form-urlencoded;charset=UTF-8",
                "Referer": "https://news.google.com/",
            },
            data={"f.req": json.dumps([request_payload])},
            timeout=timeout_seconds,
        )
        if batch_response.status_code != 200:
            continue

        candidate_urls = re.findall(r"https?://[^\\\"\s]+", batch_response.text)
        for candidate in candidate_urls:
            if "news.google.com" in candidate:
                continue
            return candidate.replace("\\u003d", "=").replace("\\/", "/")

    return None


def summarize_article(client: OpenAI, article_excerpt: str) -> str:
    if not article_excerpt.strip():
        return "Could not extract readable article text."

    prompt = (
        "Summarize the following AI news article excerpt in 50 words or fewer. "
        "Return only the summary text.\n\n"
        f"Article excerpt:\n{article_excerpt}"
    )

    result = client.responses.create(
        model="gpt-4.1-mini",
        input=prompt,
        max_output_tokens=120,
    )
    summary = result.output_text.strip()
    if not summary or is_blocked_or_error_text(summary):
        return ""
    return summary


def summarize_from_metadata(client: OpenAI, title: str, publisher: str) -> str:
    title = (title or "").strip()
    publisher = (publisher or "").strip()
    if not title:
        return local_summary_from_metadata(title, publisher)

    prompt = (
        "You could not access the full article body. Based only on this headline and "
        "publisher, write a cautious news summary in 50 words or fewer. "
        "Do not invent specific facts.\n\n"
        f"Headline: {title}\n"
        f"Publisher: {publisher or 'Unknown'}"
    )
    result = client.responses.create(
        model="gpt-4.1-mini",
        input=prompt,
        max_output_tokens=120,
    )
    summary = result.output_text.strip()
    if not summary:
        return local_summary_from_metadata(title, publisher)
    return summary


def local_summary_from_metadata(title: str, publisher: str, max_words: int = 50) -> str:
    clean_title = " ".join((title or "").split()).strip()
    clean_publisher = " ".join((publisher or "").split()).strip()

    if clean_title:
        base = (
            f"{clean_title} This summary is based on headline information"
            f"{' from ' + clean_publisher if clean_publisher else ''} because full article text was not accessible."
        )
    elif clean_publisher:
        base = (
            f"AI-related update reported by {clean_publisher}. "
            "Full article text was not accessible, so this summary is based on available metadata."
        )
    else:
        base = (
            "AI-related update identified, but the full article text was not accessible. "
            "This summary is based on limited metadata."
        )

    words = base.split()
    return " ".join(words[:max_words])


def local_summary_fallback(article_excerpt: str, max_words: int = 50) -> str:
    """
    Fallback summarizer when OpenAI is unavailable: keep the first meaningful words.
    """
    if is_blocked_or_error_text(article_excerpt):
        return ""
    words = " ".join(article_excerpt.split()).split()
    if not words:
        return ""
    return " ".join(words[:max_words])


def find_summary_column(df: pd.DataFrame) -> str:
    if SUMMARY_COLUMN in df.columns:
        return SUMMARY_COLUMN

    for column in df.columns:
        normalized = column.strip().lower()
        if "summary" in normalized and "50" in normalized:
            return column

    raise KeyError(
        f"Summary column not found. Expected '{SUMMARY_COLUMN}' or a similar name."
    )


def main() -> None:
    api_key = (os.getenv("OPENAI_API_KEY") or "").strip()
    client = OpenAI(api_key=api_key) if api_key else None
    excel_file = find_excel_file()
    df = pd.read_excel(excel_file)

    if URL_COLUMN not in df.columns:
        raise KeyError(f"URL column '{URL_COLUMN}' not found in {excel_file}.")

    summary_column = find_summary_column(df)
    df[summary_column] = df[summary_column].astype("object")

    for idx, raw_url in df[URL_COLUMN].items():
        if pd.isna(raw_url) or not str(raw_url).strip():
            df.at[idx, summary_column] = "No URL provided."
            continue

        url = str(raw_url).strip()
        print(f"Processing row {idx + 1}: {url}")
        article_excerpt = ""
        title = str(df.at[idx, TITLE_COLUMN]).strip() if TITLE_COLUMN in df.columns else ""
        publisher = (
            str(df.at[idx, PUBLISHER_COLUMN]).strip() if PUBLISHER_COLUMN in df.columns else ""
        )

        try:
            article_excerpt = fetch_article_text(url)
            if is_blocked_or_error_text(article_excerpt):
                article_excerpt = ""
            if len(article_excerpt.split()) >= MIN_WORDS_FOR_ARTICLE_SUMMARY and client:
                summary = summarize_article(client, article_excerpt)
                if not summary:
                    summary = summarize_from_metadata(client, title, publisher)
            elif len(article_excerpt.split()) >= MIN_WORDS_FOR_ARTICLE_SUMMARY:
                summary = local_summary_fallback(article_excerpt, 50)
            elif client:
                summary = summarize_from_metadata(client, title, publisher)
            else:
                summary = local_summary_from_metadata(title, publisher, 50)
        except Exception:
            try:
                if client:
                    summary = summarize_from_metadata(client, title, publisher)
                else:
                    summary = local_summary_from_metadata(title, publisher, 50)
            except Exception:
                summary = local_summary_from_metadata(title, publisher, 50)

        if not str(summary).strip():
            summary = local_summary_from_metadata(title, publisher, 50)
        df.at[idx, summary_column] = str(summary)

    df.to_excel(excel_file, index=False)
    print(f"Updated summaries written to {excel_file}")


if __name__ == "__main__":
    main()
