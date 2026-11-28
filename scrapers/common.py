"""Shared helpers: polite HTTP session, dated output paths."""
import os, time, datetime as dt
from pathlib import Path
import requests
from dotenv import load_dotenv

load_dotenv()
ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
TODAY = dt.date.today().isoformat()

def out_path(source: str, name: str = None, ext: str = "csv") -> Path:
    d = DATA / source
    d.mkdir(parents=True, exist_ok=True)
    return d / f"{name or TODAY}.{ext}"

_session = requests.Session()
_session.headers.update({"User-Agent": "Mozilla/5.0 (academic research; contact: your_email@northeastern.edu)"})

CHALLENGE = ("Verifying your connection", "cf-challenge", "Just a moment...", "captcha-delivery")

class BlockedError(requests.RequestException):
    """Site served a bot-challenge page instead of content. Back off; don't try to bypass it."""

def get(url, params=None, pause=1.5, timeout=30, **kw):
    """GET with a polite pause and simple retry."""
    for attempt in range(3):
        try:
            r = _session.get(url, params=params, timeout=timeout, **kw)
            if r.status_code == 429:
                time.sleep(10 * (attempt + 1)); continue
            r.raise_for_status()
            if "html" in r.headers.get("content-type", "") and any(c in r.text[:5000] for c in CHALLENGE):
                raise BlockedError(f"Bot challenge served for {url}; wait a few hours and rerun (slower).")
            time.sleep(pause)
            return r
        except BlockedError:
            raise
        except requests.HTTPError as e:
            # 4xx (other than 429, handled above) won't fix itself: fail fast, after the polite pause
            if e.response is not None and 400 <= e.response.status_code < 500:
                time.sleep(pause); raise
            if attempt == 2: raise
            time.sleep(5 * (attempt + 1))
        except requests.RequestException:
            if attempt == 2: raise
            time.sleep(5 * (attempt + 1))
