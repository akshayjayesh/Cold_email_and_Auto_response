import httpx
from bs4 import BeautifulSoup

async def fetch_site(url: str, timeout: int = 20) -> dict:
    if not url:
        return {"url": "", "title": "", "description": "", "h1": [], "text": ""}
    if not url.startswith(("http://", "https://")):
        url = "https://" + url
    try:
        async with httpx.AsyncClient(timeout=timeout, follow_redirects=True) as client:
            r = await client.get(url, headers={"User-Agent": "Mozilla/5.0"})
            r.raise_for_status()
        soup = BeautifulSoup(r.text, "html.parser")
        for tag in soup(["script", "style", "noscript"]): tag.decompose()
        title = (soup.title.string or "").strip() if soup.title else ""
        desc_el = soup.find("meta", attrs={"name": "description"}) or soup.find("meta", attrs={"property": "og:description"})
        description = (desc_el.get("content") or "").strip() if desc_el else ""
        h1 = [h.get_text(" ", strip=True) for h in soup.find_all("h1")]
        text = " ".join(soup.get_text(" ").split())
        return {"url": url, "title": title[:200], "description": description[:300], "h1": h1[:5], "text": text[:20000]}
    except Exception:
        return {"url": url, "title": "", "description": "", "h1": [], "text": ""}
