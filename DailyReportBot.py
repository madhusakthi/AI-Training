import webbrowser
import time
# requests and bs4 are imported inside the scraping function so the script can
# give a clear message if dependencies are missing.
import re
import urllib.parse
import tempfile
from pathlib import Path
from typing import Optional

# No GUI automation: we'll open the target URL directly and scrape it.



def scrape_weather_data(url: str, timeout: float = 10.0) -> dict:
    """Fetch the weather page and produce a short, human-readable report string.

    The function uses multiple fallbacks because the target site may render content
    dynamically. It extracts the page title, a temperature match (e.g. "28°"), a
    simple condition word, and the meta description if available.
    """
    # Import third-party libraries here so we can show a helpful message if
    # they are not installed in the user's environment.
    try:
        import requests
        from bs4 import BeautifulSoup
    except Exception:
        return {'error': "Missing dependency: this script requires 'requests' and 'beautifulsoup4'. Install with: pip install requests beautifulsoup4"}

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                      '(KHTML, like Gecko) Chrome/115.0 Safari/537.36'
    }
    try:
        resp = requests.get(url, headers=headers, timeout=timeout)
        # If the site blocks us with 403, try a fallback source below
        if resp.status_code == 403:
            # try a public fallback (wttr.in) using the inferred location
            loc = _infer_location_from_url(url)
            return _fetch_wttr(loc) or {'error': f"Failed to fetch {url}: 403 Forbidden"}
        resp.raise_for_status()
    except Exception as e:
        # On any error, try a friendly fallback (wttr.in) before returning an error
        try:
            loc = _infer_location_from_url(url)
            fb = _fetch_wttr(loc)
            if fb:
                return fb
        except Exception:
            pass
        return {'error': f"Failed to fetch {url}: {e}"}

    html = resp.text
    soup = BeautifulSoup(html, 'html.parser')

    # Title
    title = soup.title.string.strip() if soup.title and soup.title.string else None

    # Temperature: look for first occurrence of a number followed by degree symbol
    temp_match = re.search(r'(-?\d{1,2})\s?°', html)
    temperature = temp_match.group(0) if temp_match else None
    if not temperature:
        el = soup.select_one('.temp, .display-temp, .current-weather__temp, .temp-number')
        if el:
            temperature = el.get_text(strip=True)

    # Condition: try common selectors or keywords
    condition = None
    el = soup.select_one('.phrase, .current-weather__phrase, .cond, .current-status')
    if el:
        condition = el.get_text(strip=True)
    else:
        m = re.search(r'\b(Sunny|Cloudy|Overcast|Rain|Clear|Thunderstorm|Mist|Fog|Snow|Showers|Drizzle|Wind|Partly cloudy|Mostly sunny)\b', html, re.I)
        if m:
            condition = m.group(1)

    # Summary from meta description if present
    meta = soup.find('meta', attrs={'name': 'description'}) or soup.find('meta', attrs={'property': 'og:description'})
    summary = meta['content'].strip() if meta and meta.get('content') else None

    return {
        'title': title,
        'temperature': temperature or 'N/A',
        'condition': condition or 'N/A',
        'summary': summary,
        'source': url,
    }


def _infer_location_from_url(url: str) -> str:
    """Try to infer a location name from common weather page URL patterns.

    Example: https://www.accuweather.com/en/in/coimbatore/206673/... -> 'coimbatore'
    Falls back to the hostname if nothing obvious is found.
    """
    try:
        p = urllib.parse.urlparse(url)
        parts = [p for p in p.path.split('/') if p]
        # find a segment followed by a numeric id
        for i, seg in enumerate(parts[:-1]):
            if parts[i + 1].isdigit():
                return seg.replace('-', ' ')
        # otherwise pick the last non-numeric segment
        for seg in reversed(parts):
            if not seg.isdigit():
                return seg.replace('-', ' ')
        return p.hostname or 'weather'
    except Exception:
        return 'weather'


def _fetch_wttr(location: str, timeout: float = 8.0) -> Optional[dict]:
    """Fetch simple weather data from wttr.in as JSON.

    Returns a dict in the same shape as scrape_weather_data when successful,
    or None on failure.
    """
    try:
        import requests
    except Exception:
        return None

    # wttr.in accepts `?format=j1` to return JSON
    url = f"https://wttr.in/{urllib.parse.quote(location)}?format=j1"
    try:
        r = requests.get(url, timeout=timeout, headers={'User-Agent': 'Mozilla/5.0 (compatible; wttr/1.0)'})
        r.raise_for_status()
        j = r.json()
        # current_condition is a list with one element
        cur = j.get('current_condition', [{}])[0]
        temp_c = cur.get('temp_C')
        desc = ''
        wd = cur.get('weatherDesc')
        if isinstance(wd, list) and wd:
            desc = wd[0].get('value', '')
        summary = j.get('nearest_area', [{}])[0].get('areaName', [{}])[0].get('value', '')
        return {
            'title': f"{location.title()} (wttr.in)",
            'temperature': f"{temp_c}°C" if temp_c is not None else 'N/A',
            'condition': desc or 'N/A',
            'summary': summary or '',
            'source': url,
        }
    except Exception:
        return None


def write_report_to_excel(data: dict, filename: Optional[str] = None) -> Path:
    """Write the weather report dict to an Excel file and open it in Excel.

    Falls back to CSV if pandas/openpyxl are not available.
    Returns the path to the created file.
    """
    if 'error' in data:
        # create a simple error file
        text = data['error']
        if not filename:
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.txt', prefix='weather_')
            path = Path(tmp.name)
            tmp.close()
        else:
            path = Path(filename).resolve()
        path.write_text(text, encoding='utf-8')
        try:
            import os

            os.startfile(str(path))
        except Exception:
            pass
        return path

    # Prepare a single-row table for Excel
    record = {
        'Title': data.get('title') or '',
        'Temperature': data.get('temperature') or '',
        'Condition': data.get('condition') or '',
        'Summary': data.get('summary') or '',
        'Source': data.get('source') or '',
    }

    if not filename:
        out = Path(tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx', prefix='weather_').name)
    else:
        out = Path(filename).resolve()
        out.parent.mkdir(parents=True, exist_ok=True)

    # Try to use pandas -> Excel
    try:
        import pandas as pd

        df = pd.DataFrame([record])
        # prefer openpyxl engine if available
        try:
            df.to_excel(out, index=False, engine='openpyxl')
        except Exception:
            df.to_excel(out, index=False)
        try:
            import os

            os.startfile(str(out))
        except Exception:
            pass
        return out
    except Exception:
        # Fallback to CSV which Excel can open
        out_csv = out.with_suffix('.csv')
        import csv

        with out_csv.open('w', newline='', encoding='utf-8') as f:
            writer = csv.DictWriter(f, fieldnames=list(record.keys()))
            writer.writeheader()
            writer.writerow(record)
        try:
            import os

            os.startfile(str(out_csv))
        except Exception:
            pass
        return out_csv


def print_report_to_terminal(data: dict, use_rich: bool = True, width: int = 88) -> None:
    """Nicely print the scraped report to the terminal.

    - Uses `rich` if available and use_rich is True.
    - Falls back to a compact plain-text output otherwise.
    """
    import textwrap

    # Error handling
    if 'error' in data:
        err = data['error']
        if use_rich:
            try:
                from rich.console import Console
                from rich.panel import Panel

                Console().print(Panel(f"[bold red]Error[/bold red]\n{err}", title="Daily Report", expand=False))
                return
            except Exception:
                pass
        print("\n=== Daily Report: ERROR ===")
        print(err)
        print("==========================\n")
        return

    # Normalize fields
    title = data.get('title') or ''
    temperature = data.get('temperature') or ''
    condition = data.get('condition') or ''
    summary = data.get('summary') or ''
    source = data.get('source') or ''

    # Try rich output
    if use_rich:
        try:
            from rich.console import Console
            from rich.table import Table
            from rich.panel import Panel

            console = Console()
            table = Table(show_header=True, header_style="bold magenta")
            table.add_column("Field", style="dim", width=14, no_wrap=True)
            table.add_column("Value", overflow="fold")

            table.add_row("Title", title or "N/A")
            table.add_row("Temperature", temperature or "N/A")
            table.add_row("Condition", condition or "N/A")
            table.add_row("Summary", summary or "N/A")
            table.add_row("Source", source or "N/A")

            console.print(Panel(table, title="Weather — Daily Report", expand=False))
            return
        except Exception:
            # Fall back to plain text if rich isn't available
            pass

    # Plain-text fallback
    sep = "=" * width
    print(sep)
    print(" WEATHER — DAILY REPORT")
    print(sep)
    print(f"Title      : {title or 'N/A'}")
    print(f"Temperature: {temperature or 'N/A'}")
    print(f"Condition  : {condition or 'N/A'}")
    if summary:
        print("\nSummary:")
        print(textwrap.fill(summary, width=width))
    else:
        print("\nSummary: N/A")
    print(f"\nSource: {source or 'N/A'}")
    print(sep)


def scrape_and_display(url: str) -> None:
    data = scrape_weather_data(url)
    print_report_to_terminal(data)


if __name__ == '__main__':
    target_url = 'https://www.accuweather.com/en/in/coimbatore/206673/weather-forecast/206673'

    # Open the target URL directly (no GUI automation) and scrape it
    webbrowser.open(target_url)
    # give the browser a moment to load if needed
    time.sleep(2.0)
    scrape_and_display(target_url)
